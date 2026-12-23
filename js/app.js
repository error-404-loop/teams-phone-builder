(function () {
  "use strict";

  var core = window.TeamsPhoneBuilder;
  if (!core) {
    document.body.insertAdjacentHTML(
      "afterbegin",
      '<p class="banner banner-error">Teams Phone Builder failed to load. Refresh the page and try again.</p>'
    );
    return;
  }

  var state = {
    mode: "assign",
    lastResult: null,
  };

  var els = {
    tabAssign: document.getElementById("tab-assign"),
    tabOffboard: document.getElementById("tab-offboard"),
    input: document.getElementById("csv-input"),
    inputLabel: document.getElementById("input-label"),
    inputHint: document.getElementById("input-hint"),
    dropzone: document.getElementById("dropzone"),
    fileInput: document.getElementById("file-input"),
    fileBtn: document.getElementById("file-btn"),
    sampleBtn: document.getElementById("sample-btn"),
    templateBtn: document.getElementById("template-btn"),
    clearBtn: document.getElementById("clear-btn"),
    optConnect: document.getElementById("opt-connect"),
    optPilot: document.getElementById("opt-pilot"),
    optVerify: document.getElementById("opt-verify"),
    badgeTotal: document.getElementById("badge-total"),
    badgeValid: document.getElementById("badge-valid"),
    badgeErrors: document.getElementById("badge-errors"),
    badgeWarnings: document.getElementById("badge-warnings"),
    parseErrors: document.getElementById("parse-errors"),
    tableWrap: document.getElementById("preview-wrap"),
    tableHead: document.getElementById("preview-head"),
    tableBody: document.getElementById("preview-body"),
    emptyPreview: document.getElementById("empty-preview"),
    output: document.getElementById("ps-output"),
    copyBtn: document.getElementById("copy-btn"),
    downloadBtn: document.getElementById("download-btn"),
    emittedNote: document.getElementById("emitted-note"),
  };

  function optionsFromUi() {
    return {
      includeConnectHeader: els.optConnect.checked,
      pilotMode: els.optPilot.checked,
      includeVerification: els.optVerify.checked,
    };
  }

  function setMode(mode) {
    state.mode = mode;
    var assign = mode === "assign";
    els.tabAssign.classList.toggle("is-active", assign);
    els.tabOffboard.classList.toggle("is-active", !assign);
    els.tabAssign.setAttribute("aria-selected", assign ? "true" : "false");
    els.tabOffboard.setAttribute("aria-selected", assign ? "false" : "true");
    els.inputLabel.textContent = assign
      ? "Paste CSV or tab-separated rows"
      : "Paste UPNs, CSV, or tab-separated rows";
    els.inputHint.textContent = assign
      ? "Excel paste works: copy cells including the header row. Required columns: UserPrincipalName, PhoneNumber, PhoneNumberType."
      : "One UserPrincipalName per line, or a CSV with a UserPrincipalName column.";
    els.input.placeholder = assign
      ? "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId,VoiceRoutingPolicy,TeamsCallingPolicy"
      : "alex.wilber@contoso.com\ndiego.siciliani@contoso.com";
    els.templateBtn.hidden = !assign;
    render();
  }

  function downloadText(filename, text, mime) {
    var blob = new Blob([text], { type: mime || "text/plain;charset=utf-8" });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () {
      URL.revokeObjectURL(url);
    }, 500);
  }

  function escapeHtml(value) {
    return String(value == null ? "" : value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function renderBadges(summary) {
    els.badgeTotal.textContent = String(summary.total);
    els.badgeValid.textContent = String(summary.valid);
    els.badgeErrors.textContent = String(summary.errors);
    els.badgeWarnings.textContent = String(summary.warnings);
  }

  function renderParseErrors(parseErrors) {
    if (!parseErrors || !parseErrors.length) {
      els.parseErrors.hidden = true;
      els.parseErrors.innerHTML = "";
      return;
    }
    els.parseErrors.hidden = false;
    els.parseErrors.innerHTML = parseErrors
      .map(function (msg) {
        return "<li>" + escapeHtml(msg) + "</li>";
      })
      .join("");
  }

  function statusPill(row) {
    if (row.valid && row.warnings && row.warnings.length) {
      return '<span class="pill pill-warn">Warning</span>';
    }
    if (row.valid) {
      return '<span class="pill pill-ok">Valid</span>';
    }
    return '<span class="pill pill-err">Error</span>';
  }

  function messagesCell(row) {
    var parts = [];
    (row.errors || []).forEach(function (msg) {
      parts.push('<span class="msg msg-err">' + escapeHtml(msg) + "</span>");
    });
    (row.warnings || []).forEach(function (msg) {
      parts.push('<span class="msg msg-warn">' + escapeHtml(msg) + "</span>");
    });
    if (!parts.length) {
      parts.push('<span class="msg msg-ok">Ready</span>');
    }
    return '<div class="messages-stack">' + parts.join("") + "</div>";
  }

  function renderAssignTable(rows) {
    els.tableHead.innerHTML =
      "<tr>" +
      "<th>#</th>" +
      "<th>Status</th>" +
      "<th>Messages</th>" +
      "<th>UserPrincipalName</th>" +
      "<th>PhoneNumber</th>" +
      "<th>PhoneNumberType</th>" +
      "<th>LocationId</th>" +
      "<th>VoiceRoutingPolicy</th>" +
      "<th>TeamsCallingPolicy</th>" +
      "</tr>";

    els.tableBody.innerHTML = rows
      .map(function (row) {
        var cls = row.valid
          ? row.warnings && row.warnings.length
            ? "row-warn"
            : "row-ok"
          : "row-err";
        return (
          '<tr class="' +
          cls +
          '">' +
          "<td>" +
          row.rowNumber +
          "</td>" +
          "<td>" +
          statusPill(row) +
          "</td>" +
          '<td class="messages">' +
          messagesCell(row) +
          "</td>" +
          "<td>" +
          escapeHtml(row.UserPrincipalName) +
          "</td>" +
          "<td>" +
          escapeHtml(row.PhoneNumber) +
          "</td>" +
          "<td>" +
          escapeHtml(row.PhoneNumberType) +
          "</td>" +
          '<td class="mono">' +
          escapeHtml(row.LocationId) +
          "</td>" +
          "<td>" +
          escapeHtml(row.VoiceRoutingPolicy) +
          "</td>" +
          "<td>" +
          escapeHtml(row.TeamsCallingPolicy) +
          "</td>" +
          "</tr>"
        );
      })
      .join("");
  }

  function renderOffboardTable(rows) {
    els.tableHead.innerHTML =
      "<tr>" +
      "<th>#</th>" +
      "<th>Status</th>" +
      "<th>Messages</th>" +
      "<th>UserPrincipalName</th>" +
      "</tr>";

    els.tableBody.innerHTML = rows
      .map(function (row) {
        var cls = row.valid ? "row-ok" : "row-err";
        return (
          '<tr class="' +
          cls +
          '">' +
          "<td>" +
          row.rowNumber +
          "</td>" +
          "<td>" +
          statusPill(row) +
          "</td>" +
          '<td class="messages">' +
          messagesCell(row) +
          "</td>" +
          "<td>" +
          escapeHtml(row.UserPrincipalName) +
          "</td>" +
          "</tr>"
        );
      })
      .join("");
  }

  function render() {
    var text = els.input.value;
    var hasInput = text.trim() !== "";
    var result;

    if (!hasInput) {
      state.lastResult = null;
      renderBadges({ total: 0, valid: 0, errors: 0, warnings: 0 });
      renderParseErrors([]);
      els.tableWrap.hidden = true;
      els.emptyPreview.hidden = false;
      els.output.value = "";
      els.emittedNote.textContent =
        "Generated PowerShell appears here after you add input.";
      els.copyBtn.disabled = true;
      els.downloadBtn.disabled = true;
      return;
    }

    result =
      state.mode === "assign"
        ? core.processAssign(text, optionsFromUi())
        : core.processOffboard(text, optionsFromUi());

    state.lastResult = result;
    renderBadges(result.summary);
    renderParseErrors(result.parsed.parseErrors);

    if (result.rows.length) {
      els.tableWrap.hidden = false;
      els.emptyPreview.hidden = true;
      if (state.mode === "assign") renderAssignTable(result.rows);
      else renderOffboardTable(result.rows);
    } else {
      els.tableWrap.hidden = true;
      els.emptyPreview.hidden = false;
    }

    els.output.value = result.script;
    els.copyBtn.disabled = !result.script;
    els.downloadBtn.disabled = !result.script;

    var note =
      result.emitted +
      " user" +
      (result.emitted === 1 ? "" : "s") +
      " in the generated script";
    if (result.skipped) {
      note +=
        ". " +
        result.skipped +
        " row" +
        (result.skipped === 1 ? "" : "s") +
        " skipped due to errors";
    }
    if (els.optPilot.checked) {
      note += ". Pilot mode is on";
    }
    els.emittedNote.textContent = note + ".";
  }

  function loadFile(file) {
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function () {
      els.input.value = String(reader.result || "");
      render();
    };
    reader.onerror = function () {
      els.parseErrors.hidden = false;
      els.parseErrors.innerHTML =
        "<li>Could not read that file. Try another .csv or paste the contents instead.</li>";
    };
    reader.readAsText(file);
  }

  function copyOutput() {
    var text = els.output.value;
    if (!text) return;

    function done() {
      var original = els.copyBtn.textContent;
      els.copyBtn.textContent = "Copied!";
      els.copyBtn.classList.add("is-copied");
      setTimeout(function () {
        els.copyBtn.textContent = original;
        els.copyBtn.classList.remove("is-copied");
      }, 1600);
    }

    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(done).catch(function () {
        fallbackCopy(text, done);
      });
    } else {
      fallbackCopy(text, done);
    }
  }

  function fallbackCopy(text, done) {
    els.output.focus();
    els.output.select();
    try {
      document.execCommand("copy");
      done();
    } catch (err) {
      els.emittedNote.textContent =
        "Copy failed. Select the PowerShell output and copy it manually.";
    }
  }

  els.tabAssign.addEventListener("click", function () {
    setMode("assign");
  });
  els.tabOffboard.addEventListener("click", function () {
    setMode("offboard");
  });

  els.input.addEventListener("input", render);
  els.optConnect.addEventListener("change", render);
  els.optPilot.addEventListener("change", render);
  els.optVerify.addEventListener("change", render);

  els.sampleBtn.addEventListener("click", function () {
    els.input.value =
      state.mode === "assign"
        ? core.SAMPLE_ASSIGN_CSV
        : core.SAMPLE_OFFBOARD_TEXT;
    render();
  });

  els.templateBtn.addEventListener("click", function () {
    downloadText(
      "teams-phone-builder-template.csv",
      core.CSV_TEMPLATE + "\n",
      "text/csv;charset=utf-8"
    );
  });

  els.clearBtn.addEventListener("click", function () {
    els.input.value = "";
    render();
    els.input.focus();
  });

  els.fileBtn.addEventListener("click", function () {
    els.fileInput.click();
  });

  els.fileInput.addEventListener("change", function () {
    loadFile(els.fileInput.files && els.fileInput.files[0]);
    els.fileInput.value = "";
  });

  ["dragenter", "dragover"].forEach(function (evt) {
    els.dropzone.addEventListener(evt, function (e) {
      e.preventDefault();
      e.stopPropagation();
      els.dropzone.classList.add("is-dragover");
    });
  });

  ["dragleave", "drop"].forEach(function (evt) {
    els.dropzone.addEventListener(evt, function (e) {
      e.preventDefault();
      e.stopPropagation();
      els.dropzone.classList.remove("is-dragover");
    });
  });

  els.dropzone.addEventListener("drop", function (e) {
    var file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    loadFile(file);
  });

  els.copyBtn.addEventListener("click", copyOutput);
  els.downloadBtn.addEventListener("click", function () {
    if (!els.output.value) return;
    var name =
      state.mode === "assign"
        ? "TeamsPhone-BulkAssign.ps1"
        : "TeamsPhone-BulkOffboard.ps1";
    downloadText(name, els.output.value, "text/plain;charset=utf-8");
  });

  setMode("assign");
})();
