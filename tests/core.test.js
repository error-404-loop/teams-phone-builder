"use strict";

const { describe, it } = require("node:test");
const assert = require("node:assert/strict");
const core = require("../js/core.js");

describe("CSV and TSV parsing", () => {
  it("parses comma-separated rows", () => {
    const parsed = core.parseDelimited(
      "UserPrincipalName,PhoneNumber\nalex.wilber@contoso.com,+15755550100\n"
    );
    assert.equal(parsed.delimiter, ",");
    assert.deepEqual(parsed.rows[0], ["UserPrincipalName", "PhoneNumber"]);
    assert.deepEqual(parsed.rows[1], ["alex.wilber@contoso.com", "+15755550100"]);
  });

  it("parses tab-separated Excel-style paste", () => {
    const tsv =
      "UserPrincipalName\tPhoneNumber\tPhoneNumberType\n" +
      "alex.wilber@contoso.com\t+15755550100\tCallingPlan\n";
    const parsed = core.parseDelimited(tsv);
    assert.equal(parsed.delimiter, "\t");
    assert.deepEqual(parsed.rows[1], [
      "alex.wilber@contoso.com",
      "+15755550100",
      "CallingPlan",
    ]);
  });

  it("parses quoted fields, escaped quotes, and commas inside quotes", () => {
    const csv =
      'UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId,VoiceRoutingPolicy,TeamsCallingPolicy\n' +
      '"alex.wilber@contoso.com","+15755550100","CallingPlan","00000000-0000-0000-0000-000000000001","Policy, West","Allow ""Calling"""\n';
    const parsed = core.parseAssignInput(csv);
    assert.equal(parsed.ok, true);
    assert.equal(parsed.records[0].VoiceRoutingPolicy, "Policy, West");
    assert.equal(parsed.records[0].TeamsCallingPolicy, 'Allow "Calling"');
  });

  it("strips a UTF-8 BOM and accepts CRLF", () => {
    const csv =
      "\uFEFFUserPrincipalName,PhoneNumber,PhoneNumberType\r\n" +
      "alex.wilber@contoso.com,+15755550100,OperatorConnect\r\n";
    const parsed = core.parseAssignInput(csv);
    assert.equal(parsed.ok, true);
    assert.equal(parsed.records.length, 1);
    assert.equal(parsed.records[0].UserPrincipalName, "alex.wilber@contoso.com");
  });
});

describe("Bulk Assign validation", () => {
  it("accepts the sample data as valid", () => {
    const result = core.processAssign(core.SAMPLE_ASSIGN_CSV, {
      includeConnectHeader: false,
    });
    assert.equal(result.summary.total, 5);
    assert.equal(result.summary.valid, 5);
    assert.equal(result.summary.errors, 0);
    assert.equal(result.emitted, 5);
  });

  it("flags missing or invalid UserPrincipalName", () => {
    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId",
      ",+15755550100,OperatorConnect,",
      "not-an-email,+15755550101,OperatorConnect,",
    ].join("\n");
    const result = core.processAssign(csv);
    assert.equal(result.rows[0].valid, false);
    assert.match(result.rows[0].errors.join(" "), /Missing UserPrincipalName/);
    assert.equal(result.rows[1].valid, false);
    assert.match(result.rows[1].errors.join(" "), /email-like/);
    assert.equal(result.emitted, 0);
  });

  it("flags duplicate UserPrincipalName values case-insensitively", () => {
    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType",
      "Alex.Wilber@contoso.com,+15755550100,OperatorConnect",
      "alex.wilber@contoso.com,+15755550101,OperatorConnect",
    ].join("\n");
    const result = core.processAssign(csv);
    assert.equal(result.rows[0].valid, false);
    assert.equal(result.rows[1].valid, false);
    assert.match(result.rows[0].errors.join(" "), /Duplicate UserPrincipalName/);
    assert.equal(result.emitted, 0);
  });

  it("requires E.164 phone numbers", () => {
    assert.equal(core.isValidE164("+15755550100"), true);
    assert.equal(core.isValidE164("15755550100"), false);
    assert.equal(core.isValidE164("+05755550100"), false);
    assert.equal(core.isValidE164("+1-575-555-0100"), false);
    assert.equal(core.isValidE164("+1234567"), false);

    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType",
      "alex.wilber@contoso.com,5755550100,OperatorConnect",
      "diego.siciliani@contoso.com,,OperatorConnect",
    ].join("\n");
    const result = core.processAssign(csv);
    assert.match(result.rows[0].errors.join(" "), /E.164/);
    assert.match(result.rows[1].errors.join(" "), /Missing PhoneNumber/);
  });

  it("flags duplicate PhoneNumber values", () => {
    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType",
      "alex.wilber@contoso.com,+15755550100,OperatorConnect",
      "diego.siciliani@contoso.com,+15755550100,OperatorConnect",
    ].join("\n");
    const result = core.processAssign(csv);
    assert.equal(result.rows[0].valid, false);
    assert.equal(result.rows[1].valid, false);
    assert.match(result.rows[0].errors.join(" "), /Duplicate PhoneNumber/);
  });

  it("normalizes PhoneNumberType case-insensitively and rejects unknown types", () => {
    assert.equal(core.normalizePhoneNumberType("callingplan"), "CallingPlan");
    assert.equal(core.normalizePhoneNumberType("OPERATORCONNECT"), "OperatorConnect");
    assert.equal(core.normalizePhoneNumberType("Direct Routing"), "DirectRouting");
    assert.equal(core.normalizePhoneNumberType("Skype"), null);

    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId",
      "alex.wilber@contoso.com,+15755550100,callingplan,00000000-0000-0000-0000-000000000001",
      "diego.siciliani@contoso.com,+15755550101,Skype,",
    ].join("\n");
    const result = core.processAssign(csv, { includeConnectHeader: false });
    assert.equal(result.rows[0].valid, true);
    assert.equal(result.rows[0].PhoneNumberType, "CallingPlan");
    assert.match(result.script, /-PhoneNumberType CallingPlan/);
    assert.equal(result.rows[1].valid, false);
    assert.match(result.rows[1].errors.join(" "), /Invalid PhoneNumberType/);
  });

  it("requires LocationId when PhoneNumberType is CallingPlan", () => {
    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId",
      "alex.wilber@contoso.com,+15755550100,CallingPlan,",
      "diego.siciliani@contoso.com,+15755550101,OperatorConnect,",
    ].join("\n");
    const result = core.processAssign(csv, { includeConnectHeader: false });
    assert.equal(result.rows[0].valid, false);
    assert.match(result.rows[0].errors.join(" "), /LocationId is required/);
    assert.equal(result.rows[1].valid, true);
    assert.equal(result.emitted, 1);
    assert.match(result.script, /Skipped 1 row/);
    assert.doesNotMatch(result.script, /alex\.wilber@contoso\.com/);
  });

  it("warns when DirectRouting has no VoiceRoutingPolicy", () => {
    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId,VoiceRoutingPolicy",
      "megan.bowen@contoso.com,+15755550102,DirectRouting,,",
    ].join("\n");
    const result = core.processAssign(csv);
    assert.equal(result.rows[0].valid, true);
    assert.equal(result.summary.warnings, 1);
    assert.match(result.rows[0].warnings.join(" "), /VoiceRoutingPolicy/);
    assert.equal(result.emitted, 1);
  });
});

describe("PowerShell generation", () => {
  it("escapes single quotes in PowerShell string arguments", () => {
    assert.equal(core.escapePowerShellSingleQuoted("O'Brien"), "'O''Brien'");
    const csv = [
      "UserPrincipalName,PhoneNumber,PhoneNumberType,LocationId,VoiceRoutingPolicy,TeamsCallingPolicy",
      "alex.wilber@contoso.com,+15755550100,OperatorConnect,,O'Brien Policy,AllowCalling",
    ].join("\n");
    const result = core.processAssign(csv, { includeConnectHeader: false });
    assert.match(
      result.script,
      /Grant-CsOnlineVoiceRoutingPolicy -Identity 'alex\.wilber@contoso\.com' -PolicyName 'O''Brien Policy'/
    );
  });

  it("emits assignment and optional grant commands for valid rows", () => {
    const result = core.processAssign(core.SAMPLE_ASSIGN_CSV, {
      includeConnectHeader: true,
      includeVerification: true,
    });
    assert.match(result.script, /Connect-MicrosoftTeams/);
    assert.match(result.script, /Get-CsTenant \| Select-Object DisplayName/);
    assert.match(
      result.script,
      /Set-CsPhoneNumberAssignment -Identity 'alex\.wilber@contoso\.com' -PhoneNumber '\+15755550100' -PhoneNumberType CallingPlan -LocationId '00000000-0000-0000-0000-000000000001'/
    );
    assert.match(
      result.script,
      /Set-CsPhoneNumberAssignment -Identity 'diego\.siciliani@contoso\.com' -PhoneNumber '\+15755550101' -PhoneNumberType OperatorConnect/
    );
    assert.match(
      result.script,
      /Grant-CsOnlineVoiceRoutingPolicy -Identity 'megan\.bowen@contoso\.com' -PolicyName 'US-DirectRouting'/
    );
    assert.match(
      result.script,
      /Grant-CsTeamsCallingPolicy -Identity 'megan\.bowen@contoso\.com' -PolicyName 'AllowCalling'/
    );
    assert.match(
      result.script,
      /Get-CsOnlineUser -Identity 'alex\.wilber@contoso\.com' \| Select-Object DisplayName, LineURI, EnterpriseVoiceEnabled, OnlineVoiceRoutingPolicy, TenantDialPlan, TeamsCallingPolicy/
    );
  });

  it("limits output to the first 3 valid users in pilot mode", () => {
    const result = core.processAssign(core.SAMPLE_ASSIGN_CSV, {
      includeConnectHeader: false,
      pilotMode: true,
    });
    assert.equal(result.emitted, 3);
    assert.match(result.script, /Pilot mode: emitting the first 3 valid user/);
    assert.match(result.script, /alex\.wilber@contoso\.com/);
    assert.match(result.script, /diego\.siciliani@contoso\.com/);
    assert.match(result.script, /megan\.bowen@contoso\.com/);
    assert.doesNotMatch(result.script, /lynne\.robbins@contoso\.com/);
    assert.doesNotMatch(result.script, /adele\.vance@contoso\.com/);
  });
});

describe("Bulk Offboard mode", () => {
  it("parses a newline list of UPNs", () => {
    const result = core.processOffboard(
      "alex.wilber@contoso.com\ndiego.siciliani@contoso.com\n",
      { includeConnectHeader: false }
    );
    assert.equal(result.summary.valid, 2);
    assert.match(
      result.script,
      /Remove-CsPhoneNumberAssignment -Identity 'alex\.wilber@contoso\.com' -RemoveAll/
    );
    assert.match(
      result.script,
      /Remove-CsPhoneNumberAssignment -Identity 'diego\.siciliani@contoso\.com' -RemoveAll/
    );
  });

  it("parses a CSV with a UserPrincipalName column", () => {
    const result = core.processOffboard(core.SAMPLE_OFFBOARD_TEXT, {
      includeConnectHeader: false,
      pilotMode: true,
    });
    assert.equal(result.summary.total, 5);
    assert.equal(result.emitted, 3);
    assert.match(result.script, /Remove-CsPhoneNumberAssignment/);
    assert.doesNotMatch(result.script, /adele\.vance@contoso\.com/);
  });

  it("flags invalid and duplicate offboard UPNs", () => {
    const result = core.processOffboard(
      "alex.wilber@contoso.com\nnot-an-email\nalex.wilber@contoso.com\n"
    );
    assert.equal(result.rows[0].valid, false);
    assert.equal(result.rows[1].valid, false);
    assert.equal(result.rows[2].valid, false);
    assert.equal(result.emitted, 0);
  });
});
