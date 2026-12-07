// ============================================================
// StackUp Nest — Sheet Setup Script  (SAFE / NON-DESTRUCTIVE)
// ============================================================
// Run setupSheets() ONCE to initialize the Google Sheet database.
//
// IMPORTANT SAFETY CHANGE:
//   The previous version called clearContents() on every sheet,
//   which WIPED existing data if it was ever run on a live sheet.
//   This version NEVER clears or deletes anything:
//     • If a sheet already has data (more than just a header row),
//       it is left completely untouched.
//     • Headers are only written onto brand-new or empty sheets.
//     • No sheet is ever deleted.
//   It is therefore safe to run at any time. To repair/extend an
//   existing database without touching data, use addNewFeatureSheets()
//   in Migration.gs instead.
// ============================================================

function setupSheets() {
  _assertPrivilegedContext_('setupSheets');
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // ── Helpers ─────────────────────────────────────────────
  function getOrCreate(name) {
    return ss.getSheetByName(name) || ss.insertSheet(name);
  }

  // Returns true if the sheet already holds real data (any row past row 1).
  function hasData(sheet) {
    return sheet.getLastRow() > 1;
  }

  // Writes headers ONLY when the sheet is empty (no data rows).
  // Never clears existing content.
  function setHeadersSafe(sheet, headers) {
    if (hasData(sheet)) return false;            // protect existing data
    var range = sheet.getRange(1, 1, 1, headers.length);
    range.setValues([headers]);
    range.setFontWeight("bold");
    range.setBackground("#1a1a2e");
    range.setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    return true;
  }

  var created = [], skipped = [];

  function build(name, headers, colCount, colWidth) {
    var sheet = getOrCreate(name);
    if (setHeadersSafe(sheet, headers)) {
      sheet.setColumnWidths(1, colCount, colWidth);
      created.push(name);
    } else {
      skipped.push(name);
    }
  }

  // ── MEMBERS ─────────────────────────────────────────────
  build("MEMBERS", [
    "Member ID", "Full Name", "Phone Number", "WhatsApp Number",
    "Email Address", "Join Date", "Total Contributions", "Loan Balance", "Status"
  ], 9, 140);

  // ── CONTRIBUTIONS ───────────────────────────────────────
  build("CONTRIBUTIONS", [
    "Contribution ID", "Date", "Member ID", "Member Name",
    "Amount", "Payment Method", "Notes", "Recorded By"
  ], 8, 145);

  // ── LOANS ───────────────────────────────────────────────
  build("LOANS", [
    "Loan ID", "Date Issued", "Member ID", "Member Name",
    "Principal Amount", "Interest Rate", "Interest Amount",
    "Total Repayable", "Amount Repaid", "Balance", "Due Date", "Status"
  ], 12, 130);

  // ── REPAYMENTS ──────────────────────────────────────────
  build("REPAYMENTS", [
    "Repayment ID", "Date", "Loan ID", "Member ID",
    "Member Name", "Amount Paid", "Payment Method", "Notes"
  ], 8, 145);

  // ── PENALTIES ───────────────────────────────────────────
  build("PENALTIES", [
    "Penalty ID", "Date", "Member ID", "Member Name",
    "Penalty Type", "Amount", "Status", "Notes"
  ], 8, 145);

  // ── LOAN APPLICATIONS ───────────────────────────────────
  build("LOAN APPLICATIONS", [
    "Application ID", "Date Applied", "Member ID", "Member Name",
    "Amount Requested", "Repayment Date", "Reason", "Status",
    "Reviewed By", "Review Date", "Disbursement", "Repayment Method",
    "Tenure Months", "Repayment Schedule", "Review Note"
  ], 10, 140);

  // ── SETTINGS ────────────────────────────────────────────
  var settings = getOrCreate("SETTINGS");
  if (!hasData(settings)) {
    var settingsHeader = settings.getRange(1, 1, 1, 2);
    settingsHeader.setValues([["Setting", "Value"]]);
    settingsHeader.setFontWeight("bold").setBackground("#1a1a2e").setFontColor("#ffffff");
    settings.setFrozenRows(1);

    var settingsData = [
      ["Group Name",                "StackUp Nest"],
      ["Admin Email",               "stackupnest@gmail.com"],
      ["Currency",                  "GHS"],
      ["Loan Limit %",              80],
      ["Penalty Rate %",            15],
      ["Late Contribution Rate %",  10],
      ["Interest Rate Default %",   10],
      ["Admin PIN",                 ""]   // legacy fallback only; admins live in the ADMINS sheet
    ];
    settings.getRange(2, 1, settingsData.length, 2).setValues(settingsData);
    settings.setColumnWidth(1, 220);
    settings.setColumnWidth(2, 200);
    created.push("SETTINGS");
  } else {
    skipped.push("SETTINGS");
  }

  // NOTE: We intentionally do NOT delete the default "Sheet1".
  // Deleting sheets is destructive; remove it manually if you wish.

  SpreadsheetApp.flush();
  Logger.log(
    "StackUp Nest setup complete (safe mode)\n\n" +
    "Initialized (were empty): " + (created.length ? created.join(", ") : "none") + "\n\n" +
    "Left untouched (already had data): " + (skipped.length ? skipped.join(", ") : "none") + "\n\n" +
    "No existing data was cleared or deleted."
  );
}