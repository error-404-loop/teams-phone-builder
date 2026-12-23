/**
 * Teams Phone Builder — pure parsing, validation, and PowerShell generation.
 * Works in the browser (window.TeamsPhoneBuilder) and in Node (module.exports).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.TeamsPhoneBuilder = factory();
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  var ASSIGN_COLUMNS = [
    "UserPrincipalName",
    "PhoneNumber",
    "PhoneNumberType",
    "LocationId",
    "VoiceRoutingPolicy",
    "TeamsCallingPolicy",
  ];

  var REQUIRED_ASSIGN_COLUMNS = [
    "UserPrincipalName",
    "PhoneNumber",
    "PhoneNumberType",
  ];

  var PHONE_NUMBER_TYPES = {
    callingplan: "CallingPlan",
    operatorconnect: "OperatorConnect",
    directrouting: "DirectRouting",
  };

  var E164_RE = /^\+[1-9]\d{7,14}$/;
  var EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  var GUID_RE =
    /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;

  var PLACEHOLDER_LOCATION_ID = "00000000-0000-0000-0000-000000000001";

  var SAMPLE_ASSIGN_CSV = [
    "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId,VoiceRoutingPolicy,TeamsCallingPolicy",
    "alex.wilber@contoso.com,+15755550100,CallingPlan," +
      PLACEHOLDER_LOCATION_ID +
      ",,",
    "diego.siciliani@contoso.com,+15755550101,OperatorConnect,,,",
    "megan.bowen@contoso.com,+15755550102,DirectRouting,,US-DirectRouting,AllowCalling",
    "lynne.robbins@contoso.com,+15755550103,CallingPlan," +
      PLACEHOLDER_LOCATION_ID +
      ",,AllowCalling",
    "adele.vance@contoso.com,+15755550104,OperatorConnect,,,",
  ].join("\n");

  var SAMPLE_OFFBOARD_TEXT = [
    "UserPrincipalName",
    "alex.wilber@contoso.com",
    "diego.siciliani@contoso.com",
    "megan.bowen@contoso.com",
    "lynne.robbins@contoso.com",
    "adele.vance@contoso.com",
  ].join("\n");

  var CSV_TEMPLATE = [
    "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId,VoiceRoutingPolicy,TeamsCallingPolicy",
    "alex.wilber@contoso.com,+15755550100,CallingPlan," +
      PLACEHOLDER_LOCATION_ID +
      ",,",
    "diego.siciliani@contoso.com,+15755550101,OperatorConnect,,,",
    "megan.bowen@contoso.com,+15755550102,DirectRouting,,US-DirectRouting,AllowCalling",
  ].join("\n");

  function stripBom(text) {
    if (!text) return "";
    return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  }

  function normalizeNewlines(text) {
    return String(text || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  }

  function firstNonEmptyLine(text) {
    var lines = normalizeNewlines(text).split("\n");
    for (var i = 0; i < lines.length; i++) {
      if (lines[i].trim() !== "") return lines[i];
    }
    return "";
  }

  function detectDelimiter(text) {
    var line = firstNonEmptyLine(text);
    var tabs = (line.match(/\t/g) || []).length;
    var commas = (line.match(/,/g) || []).length;
    if (tabs > 0 && tabs >= commas) return "\t";
    return ",";
  }

  /**
   * RFC 4180-style parser. Supports quoted fields, escaped quotes (""),
   * commas or tabs inside quotes, and CRLF/LF line endings.
   */
  function parseDelimited(text, delimiter) {
    var input = normalizeNewlines(stripBom(text));
    var delim = delimiter || detectDelimiter(input);
    var rows = [];
    var row = [];
    var field = "";
    var inQuotes = false;
    var i = 0;

    function pushField() {
      row.push(field);
      field = "";
    }

    function pushRow() {
      // Skip completely empty trailing rows, but keep rows that had delimiters.
      var empty =
        row.length === 1 && row[0] === "" && field === "" && !inQuotes;
      if (!empty || rows.length === 0) {
        rows.push(row);
      } else if (!(row.length === 1 && row[0] === "")) {
        rows.push(row);
      }
      row = [];
    }

    while (i < input.length) {
      var ch = input.charAt(i);

      if (inQuotes) {
        if (ch === '"') {
          if (input.charAt(i + 1) === '"') {
            field += '"';
            i += 2;
            continue;
          }
          inQuotes = false;
          i += 1;
          continue;
        }
        field += ch;
        i += 1;
        continue;
      }

      if (ch === '"') {
        inQuotes = true;
        i += 1;
        continue;
      }

      if (ch === delim) {
        pushField();
        i += 1;
        continue;
      }

      if (ch === "\n") {
        pushField();
        pushRow();
        i += 1;
        continue;
      }

      field += ch;
      i += 1;
    }

    // Final field/row if the file does not end with a newline.
    if (field !== "" || row.length > 0 || inQuotes) {
      pushField();
      pushRow();
    }

    // Drop a single trailing empty row produced by a final newline.
    if (
      rows.length > 0 &&
      rows[rows.length - 1].length === 1 &&
      rows[rows.length - 1][0] === ""
    ) {
      rows.pop();
    }

    return { delimiter: delim, rows: rows };
  }

  function normalizeHeader(name) {
    return String(name || "")
      .trim()
      .replace(/^\uFEFF/, "")
      .toLowerCase();
  }

  function headerIndexMap(headerRow) {
    var map = {};
    for (var i = 0; i < headerRow.length; i++) {
      var key = normalizeHeader(headerRow[i]);
      if (key && map[key] === undefined) map[key] = i;
    }
    return map;
  }

  function cell(row, index) {
    if (index === undefined || index === null) return "";
    if (index < 0 || index >= row.length) return "";
    return String(row[index] == null ? "" : row[index]).trim();
  }

  function isBlankRow(row) {
    for (var i = 0; i < row.length; i++) {
      if (String(row[i] || "").trim() !== "") return false;
    }
    return true;
  }

  function looksLikeHeader(row, expected) {
    var map = headerIndexMap(row);
    for (var i = 0; i < expected.length; i++) {
      if (map[normalizeHeader(expected[i])] !== undefined) return true;
    }
    return false;
  }

  function escapePowerShellSingleQuoted(value) {
    return "'" + String(value == null ? "" : value).replace(/'/g, "''") + "'";
  }

  function normalizePhoneNumberType(value) {
    var key = String(value || "")
      .trim()
      .toLowerCase()
      .replace(/[\s_-]+/g, "");
    return PHONE_NUMBER_TYPES[key] || null;
  }

  function isValidUpn(value) {
    return EMAIL_RE.test(String(value || "").trim());
  }

  function isValidE164(value) {
    return E164_RE.test(String(value || "").trim());
  }

  function parseAssignInput(text) {
    var parsed = parseDelimited(text);
    var table = parsed.rows.filter(function (r) {
      return !isBlankRow(r);
    });

    if (table.length === 0) {
      return {
        ok: false,
        delimiter: parsed.delimiter,
        headers: [],
        records: [],
        parseErrors: ["No rows found. Paste CSV/TSV data or load a file."],
      };
    }

    var headerRow = table[0];
    var hasHeader = looksLikeHeader(headerRow, ASSIGN_COLUMNS);
    var headers;
    var dataRows;
    var parseErrors = [];

    if (hasHeader) {
      headers = headerRow.map(function (h) {
        return String(h || "").trim();
      });
      dataRows = table.slice(1);
    } else {
      parseErrors.push(
        "Could not find a header row. Expected columns such as UserPrincipalName, PhoneNumber, and PhoneNumberType."
      );
      return {
        ok: false,
        delimiter: parsed.delimiter,
        headers: [],
        records: [],
        parseErrors: parseErrors,
      };
    }

    var map = headerIndexMap(headers);
    REQUIRED_ASSIGN_COLUMNS.forEach(function (col) {
      if (map[normalizeHeader(col)] === undefined) {
        parseErrors.push("Missing required column: " + col);
      }
    });

    var records = dataRows.map(function (row, idx) {
      return {
        rowNumber: idx + 1,
        UserPrincipalName: cell(row, map.userprincipalname),
        PhoneNumber: cell(row, map.phonenumber),
        PhoneNumberType: cell(row, map.phonenumbertype),
        LocationId: cell(row, map.locationid),
        VoiceRoutingPolicy: cell(row, map.voiceroutingpolicy),
        TeamsCallingPolicy: cell(row, map.teamscallingpolicy),
      };
    });

    return {
      ok: parseErrors.length === 0,
      delimiter: parsed.delimiter,
      headers: headers,
      records: records,
      parseErrors: parseErrors,
    };
  }

  function parseOffboardInput(text) {
    var raw = normalizeNewlines(stripBom(text)).trim();
    if (!raw) {
      return {
        ok: false,
        delimiter: ",",
        headers: [],
        records: [],
        parseErrors: ["No rows found. Paste UPNs or load a file."],
      };
    }

    var parsed = parseDelimited(raw);
    var table = parsed.rows.filter(function (r) {
      return !isBlankRow(r);
    });

    if (table.length === 0) {
      return {
        ok: false,
        delimiter: parsed.delimiter,
        headers: [],
        records: [],
        parseErrors: ["No rows found. Paste UPNs or load a file."],
      };
    }

    var headerRow = table[0];
    var map = headerIndexMap(headerRow);
    var hasUpnHeader = map.userprincipalname !== undefined;
    var records = [];
    var i;

    if (hasUpnHeader) {
      for (i = 1; i < table.length; i++) {
        records.push({
          rowNumber: i,
          UserPrincipalName: cell(table[i], map.userprincipalname),
        });
      }
    } else {
      // Plain newline list, or a single-column CSV/TSV without a header.
      for (i = 0; i < table.length; i++) {
        var value = cell(table[i], 0);
        // If a line still has extra columns, take the first cell.
        records.push({
          rowNumber: i + 1,
          UserPrincipalName: value,
        });
      }
    }

    return {
      ok: true,
      delimiter: parsed.delimiter,
      headers: hasUpnHeader ? headerRow : ["UserPrincipalName"],
      records: records,
      parseErrors: [],
    };
  }

  function collectDuplicates(records, key, caseInsensitive) {
    var counts = {};
    records.forEach(function (rec) {
      var value = String(rec[key] || "").trim();
      if (!value) return;
      var id = caseInsensitive ? value.toLowerCase() : value;
      counts[id] = (counts[id] || 0) + 1;
    });
    return counts;
  }

  function validateAssignRecords(records) {
    var upnCounts = collectDuplicates(records, "UserPrincipalName", true);
    var phoneCounts = collectDuplicates(records, "PhoneNumber", false);

    return records.map(function (rec) {
      var errors = [];
      var warnings = [];
      var upn = rec.UserPrincipalName;
      var phone = rec.PhoneNumber;
      var typeRaw = rec.PhoneNumberType;
      var typeNorm = normalizePhoneNumberType(typeRaw);
      var locationId = rec.LocationId;

      if (!upn) {
        errors.push("Missing UserPrincipalName");
      } else if (!isValidUpn(upn)) {
        errors.push("UserPrincipalName is not a valid email-like address");
      } else if (upnCounts[upn.toLowerCase()] > 1) {
        errors.push("Duplicate UserPrincipalName");
      }

      if (!phone) {
        errors.push("Missing PhoneNumber");
      } else if (!isValidE164(phone)) {
        errors.push(
          "PhoneNumber must be E.164 (for example +15755550100)"
        );
      } else if (phoneCounts[phone] > 1) {
        errors.push("Duplicate PhoneNumber");
      }

      if (!typeRaw) {
        errors.push("Missing PhoneNumberType");
      } else if (!typeNorm) {
        errors.push(
          "Invalid PhoneNumberType (use CallingPlan, OperatorConnect, or DirectRouting)"
        );
      }

      if (typeNorm === "CallingPlan" && !locationId) {
        errors.push("LocationId is required when PhoneNumberType is CallingPlan");
      }

      if (locationId && !GUID_RE.test(locationId)) {
        warnings.push("LocationId is not a GUID");
      }

      if (typeNorm === "DirectRouting" && !rec.VoiceRoutingPolicy) {
        warnings.push(
          "DirectRouting typically needs a VoiceRoutingPolicy"
        );
      }

      return {
        rowNumber: rec.rowNumber,
        UserPrincipalName: upn,
        PhoneNumber: phone,
        PhoneNumberType: typeNorm || typeRaw,
        PhoneNumberTypeRaw: typeRaw,
        LocationId: locationId,
        VoiceRoutingPolicy: rec.VoiceRoutingPolicy,
        TeamsCallingPolicy: rec.TeamsCallingPolicy,
        errors: errors,
        warnings: warnings,
        valid: errors.length === 0,
      };
    });
  }

  function validateOffboardRecords(records) {
    var upnCounts = collectDuplicates(records, "UserPrincipalName", true);

    return records.map(function (rec) {
      var errors = [];
      var warnings = [];
      var upn = rec.UserPrincipalName;

      if (!upn) {
        errors.push("Missing UserPrincipalName");
      } else if (!isValidUpn(upn)) {
        errors.push("UserPrincipalName is not a valid email-like address");
      } else if (upnCounts[upn.toLowerCase()] > 1) {
        errors.push("Duplicate UserPrincipalName");
      }

      return {
        rowNumber: rec.rowNumber,
        UserPrincipalName: upn,
        errors: errors,
        warnings: warnings,
        valid: errors.length === 0,
      };
    });
  }

  function summarize(validated, parseErrors) {
    var total = validated.length;
    var valid = 0;
    var errorRows = 0;
    var warningRows = 0;
    validated.forEach(function (row) {
      if (row.valid) valid += 1;
      else errorRows += 1;
      if (row.warnings && row.warnings.length) warningRows += 1;
    });
    return {
      total: total,
      valid: valid,
      errors: errorRows + (parseErrors ? parseErrors.length : 0),
      warnings: warningRows,
      parseErrors: parseErrors || [],
    };
  }

  function selectUsersForOutput(validated, options) {
    var valid = validated.filter(function (row) {
      return row.valid;
    });
    var skipped = validated.length - valid.length;
    var pilot = !!(options && options.pilotMode);
    var selected = pilot ? valid.slice(0, 3) : valid;
    return {
      valid: valid,
      selected: selected,
      skipped: skipped,
      pilotApplied: pilot && valid.length > 3,
    };
  }

  function verificationLines(upns) {
    var lines = [
      "",
      "# --- Post-run verification ---",
      "# Snapshot of voice settings for the users processed above.",
    ];
    upns.forEach(function (upn) {
      lines.push(
        "Get-CsOnlineUser -Identity " +
          escapePowerShellSingleQuoted(upn) +
          " | Select-Object DisplayName, LineURI, EnterpriseVoiceEnabled, OnlineVoiceRoutingPolicy, TenantDialPlan, TeamsCallingPolicy"
      );
    });
    return lines;
  }

  function scriptPreamble(modeLabel, summary, selection, options) {
    var lines = [
      "# Teams Phone Builder",
      "# Generated locally in the browser. Review every command before you run it.",
      "# Mode: " + modeLabel,
      "# Rows: " +
        summary.total +
        " total, " +
        summary.valid +
        " valid, " +
        summary.errors +
        " error(s), " +
        summary.warnings +
        " warning(s)",
    ];

    if (selection.skipped > 0) {
      lines.push(
        "# Skipped " +
          selection.skipped +
          " row(s) due to validation errors. Fix those rows and regenerate."
      );
    }

    if (options && options.pilotMode) {
      lines.push(
        "# Pilot mode: emitting the first " +
          selection.selected.length +
          " valid user(s)" +
          (selection.pilotApplied
            ? " of " + selection.valid.length + "."
            : ".")
      );
    }

    if (options && options.includeConnectHeader) {
      lines.push("");
      lines.push("Connect-MicrosoftTeams");
      lines.push("Get-CsTenant | Select-Object DisplayName");
    }

    return lines;
  }

  function generateAssignScript(validated, options) {
    var opts = options || {};
    var summary = summarize(validated, opts.parseErrors);
    var selection = selectUsersForOutput(validated, opts);
    var lines = scriptPreamble("Bulk Assign", summary, selection, opts);

    if (selection.selected.length === 0) {
      lines.push("");
      lines.push("# No valid rows to emit.");
      return {
        text: lines.join("\n") + "\n",
        summary: summary,
        emitted: 0,
        skipped: selection.skipped,
      };
    }

    selection.selected.forEach(function (row) {
      var typeNorm = normalizePhoneNumberType(row.PhoneNumberType);
      lines.push("");
      lines.push("# --- " + row.UserPrincipalName + " ---");

      var assign =
        "Set-CsPhoneNumberAssignment -Identity " +
        escapePowerShellSingleQuoted(row.UserPrincipalName) +
        " -PhoneNumber " +
        escapePowerShellSingleQuoted(row.PhoneNumber) +
        " -PhoneNumberType " +
        typeNorm;

      if (row.LocationId) {
        assign +=
          " -LocationId " + escapePowerShellSingleQuoted(row.LocationId);
      }

      lines.push(assign);

      if (row.VoiceRoutingPolicy) {
        lines.push(
          "Grant-CsOnlineVoiceRoutingPolicy -Identity " +
            escapePowerShellSingleQuoted(row.UserPrincipalName) +
            " -PolicyName " +
            escapePowerShellSingleQuoted(row.VoiceRoutingPolicy)
        );
      }

      if (row.TeamsCallingPolicy) {
        lines.push(
          "Grant-CsTeamsCallingPolicy -Identity " +
            escapePowerShellSingleQuoted(row.UserPrincipalName) +
            " -PolicyName " +
            escapePowerShellSingleQuoted(row.TeamsCallingPolicy)
        );
      }
    });

    if (opts.includeVerification) {
      lines = lines.concat(
        verificationLines(
          selection.selected.map(function (row) {
            return row.UserPrincipalName;
          })
        )
      );
    }

    return {
      text: lines.join("\n") + "\n",
      summary: summary,
      emitted: selection.selected.length,
      skipped: selection.skipped,
    };
  }

  function generateOffboardScript(validated, options) {
    var opts = options || {};
    var summary = summarize(validated, opts.parseErrors);
    var selection = selectUsersForOutput(validated, opts);
    var lines = scriptPreamble(
      "Bulk Offboard (Remove Numbers)",
      summary,
      selection,
      opts
    );

    if (selection.selected.length === 0) {
      lines.push("");
      lines.push("# No valid rows to emit.");
      return {
        text: lines.join("\n") + "\n",
        summary: summary,
        emitted: 0,
        skipped: selection.skipped,
      };
    }

    selection.selected.forEach(function (row) {
      lines.push("");
      lines.push("# --- " + row.UserPrincipalName + " ---");
      lines.push(
        "Remove-CsPhoneNumberAssignment -Identity " +
          escapePowerShellSingleQuoted(row.UserPrincipalName) +
          " -RemoveAll"
      );
    });

    if (opts.includeVerification) {
      lines = lines.concat(
        verificationLines(
          selection.selected.map(function (row) {
            return row.UserPrincipalName;
          })
        )
      );
    }

    return {
      text: lines.join("\n") + "\n",
      summary: summary,
      emitted: selection.selected.length,
      skipped: selection.skipped,
    };
  }

  function processAssign(text, options) {
    var parsed = parseAssignInput(text);
    var validated = parsed.ok ? validateAssignRecords(parsed.records) : [];
    var summary = summarize(validated, parsed.parseErrors);
    var generated = generateAssignScript(
      validated,
      Object.assign({}, options || {}, { parseErrors: parsed.parseErrors })
    );
    return {
      mode: "assign",
      parsed: parsed,
      rows: validated,
      summary: summary,
      script: generated.text,
      emitted: generated.emitted,
      skipped: generated.skipped,
    };
  }

  function processOffboard(text, options) {
    var parsed = parseOffboardInput(text);
    var validated = parsed.ok ? validateOffboardRecords(parsed.records) : [];
    var summary = summarize(validated, parsed.parseErrors);
    var generated = generateOffboardScript(
      validated,
      Object.assign({}, options || {}, { parseErrors: parsed.parseErrors })
    );
    return {
      mode: "offboard",
      parsed: parsed,
      rows: validated,
      summary: summary,
      script: generated.text,
      emitted: generated.emitted,
      skipped: generated.skipped,
    };
  }

  return {
    ASSIGN_COLUMNS: ASSIGN_COLUMNS,
    REQUIRED_ASSIGN_COLUMNS: REQUIRED_ASSIGN_COLUMNS,
    SAMPLE_ASSIGN_CSV: SAMPLE_ASSIGN_CSV,
    SAMPLE_OFFBOARD_TEXT: SAMPLE_OFFBOARD_TEXT,
    CSV_TEMPLATE: CSV_TEMPLATE,
    PLACEHOLDER_LOCATION_ID: PLACEHOLDER_LOCATION_ID,
    E164_RE: E164_RE,
    stripBom: stripBom,
    detectDelimiter: detectDelimiter,
    parseDelimited: parseDelimited,
    parseAssignInput: parseAssignInput,
    parseOffboardInput: parseOffboardInput,
    validateAssignRecords: validateAssignRecords,
    validateOffboardRecords: validateOffboardRecords,
    escapePowerShellSingleQuoted: escapePowerShellSingleQuoted,
    normalizePhoneNumberType: normalizePhoneNumberType,
    isValidUpn: isValidUpn,
    isValidE164: isValidE164,
    generateAssignScript: generateAssignScript,
    generateOffboardScript: generateOffboardScript,
    processAssign: processAssign,
    processOffboard: processOffboard,
  };
});
