// StackUp Nest — Migration.gs (Main Project)
// Run addNewFeatureSheets() once to add new sheets/settings. Idempotent —
// safe to re-run, never deletes data.

function addNewFeatureSheets() {
  _assertPrivilegedContext_('addNewFeatureSheets');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var created = [];  // used only by the MONTHLY_SPLIT_PAYMENTS check below —
  var skipped = [];  // declared here since nothing else in this function had done so, which is what threw "skipped is not defined"

  function styleHeader(range) {
    range.setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
  }

  // ── LOGS sheet ─────────────────────────────────────────
  if (!ss.getSheetByName('LOGS')) {
    var logs = ss.insertSheet('LOGS');
    var lh = logs.getRange(1, 1, 1, 5);
    lh.setValues([['Log ID', 'Timestamp', 'Admin', 'Action', 'Details']]);
    styleHeader(lh);
    logs.setFrozenRows(1);
    logs.setColumnWidths(1, 5, 180);
  }

  // ── CASHOUTS sheet ──────────────────────────────────────
  if (!ss.getSheetByName('CASHOUTS')) {
    var co = ss.insertSheet('CASHOUTS');
    var ch = co.getRange(1, 1, 1, 11);
    ch.setValues([[
      'Cashout ID', 'Date', 'Year', 'Member ID', 'Member Name',
      'Year Contributions', 'Loan Deduction', 'Penalty Deduction',
      'Net Payout', 'Status', 'Notes'
    ]]);
    styleHeader(ch);
    co.setFrozenRows(1);
    co.setColumnWidths(1, 11, 150);
  }

  // ── ADMINS sheet ─────────────────────────────────────────
  // Each admin gets their own PIN — verifyAdminPin() looks up the name,
  // no shared PIN or free-text entry. Permissions are per-admin checkboxes
  // in columns E–L (see below); the old Role column (D) is legacy.
  if (!ss.getSheetByName('ADMINS')) {
    var admins = ss.insertSheet('ADMINS');
    var ah = admins.getRange(1, 1, 1, 4);
    ah.setValues([['Name', 'PIN', 'Status', 'Role']]);
    styleHeader(ah);
    admins.setFrozenRows(1);
    admins.setColumnWidths(1, 4, 160);

    // Seed with the original shared PIN as the first admin so existing
    // deployments keep working — rename/add more admins afterward.
    var existingPin = '';
    var settingsSheet = ss.getSheetByName('SETTINGS');
    if (settingsSheet) {
      var sVals = settingsSheet.getDataRange().getValues();
      for (var i = 1; i < sVals.length; i++) {
        if (String(sVals[i][0]).trim() === 'Admin PIN') { existingPin = String(sVals[i][1]).trim(); break; }
      }
    }
    admins.appendRow(['Admin', existingPin || '0000', 'Active', 'Full']);
  } else {
    // Existing ADMINS sheet from before the Role column existed — backfill
    // it here since the block above only runs for a brand-new sheet.
    var existingAdmins = ss.getSheetByName('ADMINS');
    var lastCol = existingAdmins.getLastColumn();
    if (lastCol < 4) {
      var roleHeader = existingAdmins.getRange(1, 4);
      roleHeader.setValue('Role');
      styleHeader(roleHeader);
      existingAdmins.setColumnWidth(4, 160);
    }
    var lastRow = existingAdmins.getLastRow();
    if (lastRow > 1) {
      var roleCol = existingAdmins.getRange(2, 4, lastRow - 1, 1).getValues();
      for (var r = 0; r < roleCol.length; r++) {
        if (!String(roleCol[r][0] || '').trim()) {
          existingAdmins.getRange(r + 2, 4).setValue('Full');
        }
      }
    }
  }

  // ── ADMINS permission columns (replaces Role with 8 independently
  // toggleable task permissions) ── Column D (Role) stays for reference
  // only. Real Sheets checkboxes applied via insertCheckboxes().
  var adminsForPerms = ss.getSheetByName('ADMINS');
  if (adminsForPerms) {
    var PERM_HEADERS = [
      'Can: Members',        // add/edit members, correct balances, clear member lockouts, decide member applications
      'Can: Loans',          // issue/void loans, void repayments, decide loan applications, apply overdue penalties
      'Can: Contributions',  // void a contribution
      'Can: Penalties',      // waive/void a penalty
      'Can: Cashouts',       // run and mark year-end cashouts as distributed
      'Can: Communications', // send bulk/custom email or SMS
      'Can: Admin Management', // add/deactivate admins, change permissions, reset PINs, clear admin PIN lockouts
      'Can: Data Export'     // CSV export, full backup
    ];
    var permsStartCol = 5; // E
    if (adminsForPerms.getLastColumn() < permsStartCol + PERM_HEADERS.length - 1) {
      var permsHeaderRange = adminsForPerms.getRange(1, permsStartCol, 1, PERM_HEADERS.length);
      permsHeaderRange.setValues([PERM_HEADERS]);
      styleHeader(permsHeaderRange);
      adminsForPerms.setColumnWidths(permsStartCol, PERM_HEADERS.length, 130);
    }
    var permsLastRow = adminsForPerms.getLastRow();
    if (permsLastRow > 1) {
      var permsRange = adminsForPerms.getRange(2, permsStartCol, permsLastRow - 1, PERM_HEADERS.length);
      // Read BEFORE inserting checkboxes — insertCheckboxes() turns blank
      // cells into FALSE, which would look like an intentional
      // all-unchecked row and skip backfill.
      var permsVals = permsRange.getValues();
      var roleVals  = adminsForPerms.getRange(2, 4, permsLastRow - 1, 1).getValues();
      var changed = false;
      for (var pr = 0; pr < permsVals.length; pr++) {
        var hasAnyValue = permsVals[pr].some(function(v){ return v === true || v === false; });
        if (!hasAnyValue) {
          // Backfill from the legacy Role column: 'Full'/blank → all on,
          // 'Restricted' → all off.
          var wasFull = String(roleVals[pr][0] || '').trim() !== 'Restricted';
          for (var pc = 0; pc < PERM_HEADERS.length; pc++) permsVals[pr][pc] = wasFull;
          changed = true;
        }
      }
      permsRange.insertCheckboxes(); // safe to call repeatedly — Sheets no-ops if already checkboxes
      if (changed) permsRange.setValues(permsVals);
    }
  }


  var members = ss.getSheetByName('MEMBERS');
  if (members) {
    var mLastCol = members.getLastColumn();
    if (mLastCol < 10) {
      var mh = members.getRange(1, 10);
      mh.setValue('Monthly Target');
      styleHeader(mh);
      members.setColumnWidth(10, 140);
    }
  }

  // ── Photo URL column on MEMBERS (col K = 11) ──────────
  if (members) {
    var mLastColPhoto = members.getLastColumn();
    if (mLastColPhoto < 11) {
      var ph = members.getRange(1, 11);
      ph.setValue('Photo URL');
      styleHeader(ph);
      members.setColumnWidth(11, 220);
    }
  }

  // ── Notes column on LOANS (col M = 13) ─────────────────
  var loans = ss.getSheetByName('LOANS');
  if (loans) {
    var lastCol = loans.getLastColumn();
    if (lastCol < 13) {
      var nh = loans.getRange(1, 13);
      nh.setValue('Notes');
      styleHeader(nh);
      loans.setColumnWidth(13, 220);
    }
  }

  // ── v6: Reminder-tracking columns on LOANS (cols O, P) ──
  // Used by runDailyLoanReminders() so each reminder sends exactly once
  // per loan, even if the trigger runs twice in a day.
  if (loans) {
    var lastCol2 = loans.getLastColumn();
    if (lastCol2 < 15) {
      var mrh = loans.getRange(1, 15);
      mrh.setValue('Midpoint Reminder Sent');
      styleHeader(mrh);
      loans.setColumnWidth(15, 170);
    }
    if (loans.getLastColumn() < 16) {
      var frh = loans.getRange(1, 16);
      frh.setValue('Final Reminder Sent');
      styleHeader(frh);
      loans.setColumnWidth(16, 170);
    }
  }

  // ── v7: Overdue-notice tracking column on LOANS (col Q) ──
  // Used by the grace-period/overdue SMS schedule so each stage fires
  // exactly once, even if the daily job runs twice.
  if (loans) {
    if (loans.getLastColumn() < 17) {
      var onh = loans.getRange(1, 17);
      onh.setValue('Last Overdue Notice Date');
      styleHeader(onh);
      loans.setColumnWidth(17, 170);
    }
  }

  // ── v2: Voided + Void Reason columns ────────────────────
  // CONTRIBUTIONS currently has 8 columns (A–H). Add Voided (I) + Void Reason (J).
  var contributions = ss.getSheetByName('CONTRIBUTIONS');
  if (contributions) {
    var cLastCol = contributions.getLastColumn();
    if (cLastCol < 9) {
      var cv = contributions.getRange(1, 9);
      cv.setValue('Voided');
      styleHeader(cv);
      contributions.setColumnWidth(9, 90);
    }
    if (contributions.getLastColumn() < 10) {
      var cvr = contributions.getRange(1, 10);
      cvr.setValue('Void Reason');
      styleHeader(cvr);
      contributions.setColumnWidth(10, 220);
    }
  }

  // REPAYMENTS currently has 8 columns (A–H). Add Voided (I) + Void Reason (J).
  var repayments = ss.getSheetByName('REPAYMENTS');
  if (repayments) {
    var rLastCol = repayments.getLastColumn();
    if (rLastCol < 9) {
      var rv = repayments.getRange(1, 9);
      rv.setValue('Voided');
      styleHeader(rv);
      repayments.setColumnWidth(9, 90);
    }
    if (repayments.getLastColumn() < 10) {
      var rvr = repayments.getRange(1, 10);
      rvr.setValue('Void Reason');
      styleHeader(rvr);
      repayments.setColumnWidth(10, 220);
    }
  }

  // PENALTIES: "Voided" becomes a valid Status value — no new column for
  // the flag, but adds Void Reason (I) so Notes (H) isn't overloaded.
  var penalties = ss.getSheetByName('PENALTIES');
  if (penalties) {
    if (penalties.getLastColumn() < 9) {
      var pvr = penalties.getRange(1, 9);
      pvr.setValue('Void Reason');
      styleHeader(pvr);
      penalties.setColumnWidth(9, 220);
    }
  }

  // LOANS: "Voided" becomes a valid Status value — adds Void Reason (N)
  // since Notes (M) already carries guarantor/non-member info.
  if (loans) {
    if (loans.getLastColumn() < 14) {
      var lvr = loans.getRange(1, 14);
      lvr.setValue('Void Reason');
      styleHeader(lvr);
      loans.setColumnWidth(14, 220);
    }
  }

  // LOAN APPLICATIONS currently has 14 columns (A–N: ...Repayment Schedule).
  // Add Review Note (O) so a rejection can carry a reason the member sees
  // in the Applications tab, instead of only "contact an admin".
  var loanApps = ss.getSheetByName('LOAN APPLICATIONS');
  if (loanApps) {
    if (loanApps.getLastColumn() < 15) {
      var lan = loanApps.getRange(1, 15);
      lan.setValue('Review Note');
      styleHeader(lan);
      loanApps.setColumnWidth(15, 240);
    }
  }

  // ── v2: EMAIL_FAILURES sheet ─────────────────────────────
  // Records swallowed email failures (already try/caught elsewhere) so
  // the dashboard can surface "N email(s) failed to send".
  if (!ss.getSheetByName('EMAIL_FAILURES')) {
    var ef = ss.insertSheet('EMAIL_FAILURES');
    var efh = ef.getRange(1, 1, 1, 5);
    efh.setValues([['Timestamp', 'Email Type', 'Recipient', 'Member ID', 'Error']]);
    styleHeader(efh);
    ef.setFrozenRows(1);
    ef.setColumnWidths(1, 5, 200);
  }

  // ── v2b: COMMUNICATIONS_LOG sheet ────────────────────────
  // Every successfully sent email/SMS (admin-triggered or member-portal-
  // triggered) is recorded here, so the Admin Dashboard's Recent Sends
  // section has a real, persistent history instead of nothing behind it.
  if (!ss.getSheetByName('COMMUNICATIONS_LOG')) {
    var cl = ss.insertSheet('COMMUNICATIONS_LOG');
    var clh = cl.getRange(1, 1, 1, 9);
    clh.setValues([['Timestamp', 'Channel', 'Recipient Name', 'Recipient Type', 'Recipient Contact', 'Subject', 'Content', 'Context', 'Sent By']]);
    styleHeader(clh);
    cl.setFrozenRows(1);
    cl.setColumnWidths(1, 9, 180);
    cl.setColumnWidth(7, 320); // Content column — full message body, needs room
  }

  // ── v3: LOGIN_LOCKOUTS sheet ──────────────────────────────
  // Lives in the spreadsheet, not CacheService — Admin Dashboard and
  // Member Portal are separate Apps Script projects with separate caches,
  // and the spreadsheet is the one resource both share.
  if (!ss.getSheetByName('LOGIN_LOCKOUTS')) {
    var ll = ss.insertSheet('LOGIN_LOCKOUTS');
    var llh = ll.getRange(1, 1, 1, 4);
    llh.setValues([['Member ID', 'Failed Attempts', 'Locked Until', 'Last Attempt']]);
    styleHeader(llh);
    ll.setFrozenRows(1);
    ll.setColumnWidths(1, 4, 170);
  }

  // ── v5: MEMBER_LOGS sheet ──────────────────────────────────
  // Member activity (login, logout, loan applications, MoMo payments),
  // shown in the Admin Dashboard's Logs tab alongside admin activity —
  // written here, read there, same cross-project sharing as LOGIN_LOCKOUTS.
  if (!ss.getSheetByName('MEMBER_LOGS')) {
    var ml = ss.insertSheet('MEMBER_LOGS');
    var mlh = ml.getRange(1, 1, 1, 5);
    mlh.setValues([['Timestamp', 'Member ID', 'Member Name', 'Action', 'Details']]);
    styleHeader(mlh);
    ml.setFrozenRows(1);
    ml.setColumnWidths(1, 5, 180);
  }

  // ── v6: MEMBER_PROFILES sheet ─────────────────────────────
  // Personal details members edit themselves on the portal's Profile tab.
  addMemberProfilesSheet_();

  // ── v4: APPLICATIONS sheet ────────────────────────────────
  // Member onboarding applications from the marketing site's "Apply Now"
  // section, distinct from LOAN APPLICATIONS. Approve runs addMember()
  // automatically.
  if (!ss.getSheetByName('APPLICATIONS')) {
    var apps = ss.insertSheet('APPLICATIONS');
    var appsH = apps.getRange(1, 1, 1, 11);
    appsH.setValues([[
      'App ID', 'Date Applied', 'Full Name', 'Phone', 'WhatsApp', 'Email',
      'Ghana Card', 'Status', 'Reviewed By', 'Review Date', 'Notes'
    ]]);
    styleHeader(appsH);
    apps.setFrozenRows(1);
    apps.setColumnWidths(1, 11, 150);
  }

  // ── v4: Ghana Card column on MEMBERS (col L) ─────────
  // Captured at application time for future use. Not surfaced in the
  // Admin Dashboard by default — access policy not yet decided.
  if (members) {
    var mLastColGhana = members.getLastColumn();
    if (mLastColGhana < 12) {
      var gh = members.getRange(1, 12);
      gh.setValue('Ghana Card');
      styleHeader(gh);
      members.setColumnWidth(12, 160);
    }
  }

  // ── v5: NON_MEMBERS sheet ──────────────────────────────────
  // Non-member borrowers previously existed only as free text in
  // LOANS.Notes. issueLoan() keeps this in sync by phone number, so one
  // person doesn't end up with duplicate NM- IDs. No Email column —
  // non-members are SMS-only.
  if (!ss.getSheetByName('NON_MEMBERS')) {
    var nm = ss.insertSheet('NON_MEMBERS');
    var nmh = nm.getRange(1, 1, 1, 8);
    nmh.setValues([[
      'NonMember ID', 'Name', 'Phone', 'Guarantor Name', 'Date Added', 'Added By', 'Status', 'Notes'
    ]]);
    styleHeader(nmh);
    nm.setFrozenRows(1);
    nm.setColumnWidths(1, 8, 150);
  }

  // ── New SETTINGS rows ───────────────────────────────────
  var settings = ss.getSheetByName('SETTINGS');
  if (settings) {
    var sData = settings.getDataRange().getValues().map(function(r){ return String(r[0]); });

    var newRows = [
      ['Monthly Contribution Target', 4270],
      ['Admin Dashboard URL',         ''],
      ['Last Cashout Year',           '']
    ];
    newRows.forEach(function(row) {
      if (sData.indexOf(row[0]) === -1) settings.appendRow(row);
    });

    // ── Projected Earnings settings ──────────────────────
    // Anchor Date is written once, here, and never touched again by mode
    // switches — the AUTO 3-day cycle is computed live from it
    // (see _projectedEarningsVisibleNow in AdminPortal.gs), so it keeps
    // running in the background even while overridden ON/OFF, and
    // switching back to AUTO just re-exposes wherever that cycle
    // currently is instead of restarting it.
    var peRows = [
      ['Projected Earnings Rate %',        10],
      ['Projected Earnings Visibility Mode', 'AUTO'],
      ['Projected Earnings Auto Anchor Date', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')],
      // Earnings compound every year up to this date, then freeze — no
      // further growth past it. Edit this cell directly in SETTINGS if the
      // cutoff needs to move (e.g. a year without a November freeze).
      ['Projected Earnings Stop Date', '2026-11-01']
    ];
    peRows.forEach(function(row) {
      if (sData.indexOf(row[0]) === -1) settings.appendRow(row);
    });
  }

  // ── Projected Earnings column on CASHOUTS ────────────────
  // Appended at the end (col 12) rather than inserted, so every existing
  // positional column read elsewhere (Status at col 10, Notes at col 11,
  // etc.) stays correct. Members receive their projected earnings together
  // with their savings at year-end cashout, so Net Payout now includes it —
  // this column keeps that breakdown auditable in the ledger. Historical
  // rows before this migration are left blank (they predate the feature).
  var cashoutSheet = ss.getSheetByName('CASHOUTS');
  if (cashoutSheet && cashoutSheet.getLastColumn() < 12) {
    cashoutSheet.getRange(1, 12).setValue('Projected Earnings');
    cashoutSheet.setColumnWidth(12, 150);
  }

  // ── v8: Monthly Split Payment installment schedules ──────
  // New MONTHLY_SPLIT_PAYMENTS sheet, separate from LOANS/REPAYMENTS,
  // plus tracking columns for which repayment method was chosen.
  if (!ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS')) {
    var msp = ss.insertSheet('MONTHLY_SPLIT_PAYMENTS');
    var msph = msp.getRange(1, 1, 1, 15);
    msph.setValues([[
      'Schedule ID', 'Loan ID', 'Member ID', 'Installment Number',
      'Period Start Date', 'Period End Date', 'Due Date',
      'Interest Amount', 'Principal Amount', 'Total Payable', 'Remaining Balance',
      'Payment Status', 'Date Paid', 'Reminder Sent', 'Reminder Date'
    ]]);
    styleHeader(msph);
    msp.setFrozenRows(1);
    msp.setColumnWidths(1, 15, 140);
    created.push('MONTHLY_SPLIT_PAYMENTS');
  } else {
    skipped.push('MONTHLY_SPLIT_PAYMENTS');
  }

  var loansForSplit = ss.getSheetByName('LOANS');
  if (loansForSplit) {
    // Checks the header CELL itself, not getLastColumn() — getLastColumn()
    // reflects the sheet's overall data extent, and R/S/T all get written
    // directly by app code (repayment method at loan issuance, tenure
    // months, the due-date reminder flag) with no header required first.
    // That data already pushed getLastColumn() past 18/19/20 before this
    // step ever got a chance to run, so the old `getLastColumn() < N`
    // guards silently skipped forever — even re-running migration didn't
    // help. Checking the cell directly fixes that regardless of how much
    // data already exists elsewhere in the row.
    if (!loansForSplit.getRange(1, 18).getValue()) {
      var rmh = loansForSplit.getRange(1, 18);
      rmh.setValue('Repayment Method');
      styleHeader(rmh);
      loansForSplit.setColumnWidth(18, 150);
    }
    if (!loansForSplit.getRange(1, 19).getValue()) {
      var tmh = loansForSplit.getRange(1, 19);
      tmh.setValue('Tenure Months');
      styleHeader(tmh);
      loansForSplit.setColumnWidth(19, 120);
    }
    // One-time loan reminders moved from two stages to three (7-day /
    // 3-day / due-date) — relabels the existing two columns, adds a third.
    // Existing values are left as-is.
    loansForSplit.getRange(1, 15).setValue('7-Day Reminder Sent');
    loansForSplit.getRange(1, 16).setValue('3-Day Reminder Sent');
    if (!loansForSplit.getRange(1, 20).getValue()) {
      var ddh = loansForSplit.getRange(1, 20);
      ddh.setValue('Due Date Reminder Sent');
      styleHeader(ddh);
      loansForSplit.setColumnWidth(20, 170);
    }
  }

  var appsForSplit = ss.getSheetByName('LOAN APPLICATIONS');
  if (appsForSplit) {
    if (!appsForSplit.getRange(1, 12).getValue()) {
      var armh = appsForSplit.getRange(1, 12);
      armh.setValue('Repayment Method');
      styleHeader(armh);
      appsForSplit.setColumnWidth(12, 150);
    }
    if (!appsForSplit.getRange(1, 13).getValue()) {
      var atmh = appsForSplit.getRange(1, 13);
      atmh.setValue('Tenure Months');
      styleHeader(atmh);
      appsForSplit.setColumnWidth(13, 120);
    }
    if (!appsForSplit.getRange(1, 14).getValue()) {
      var asjh = appsForSplit.getRange(1, 14);
      asjh.setValue('Schedule JSON');
      styleHeader(asjh);
      appsForSplit.setColumnWidth(14, 220);
    }
  }

  // getUi() only works when a script is opened from inside the Sheet's own
  // UI (Extensions > Apps Script from within the sheet, or a custom menu
  // item) — this project is a standalone web app (deployed via doGet/doPost),
  // not container-bound, so getUi() throws no matter how this is run.
  // Logger.log works everywhere: View > Logs (or Executions, for past runs)
  // in the Apps Script editor after running this function.
  Logger.log(
    'Migration complete!\n\n' +
    'Added: LOGS sheet, CASHOUTS sheet, ADMINS sheet, Notes column on LOANS, ' +
    'new SETTINGS rows, Voided/Void Reason columns on CONTRIBUTIONS, ' +
    'REPAYMENTS, PENALTIES and LOANS, an EMAIL_FAILURES sheet, a ' +
    'LOGIN_LOCKOUTS sheet, an APPLICATIONS sheet, a Ghana Card column ' +
    'on MEMBERS, a NON_MEMBERS sheet, a MEMBER_LOGS sheet and a MEMBER_PROFILES sheet.\n\n' +
    'The old shared "Admin PIN" was copied into the ADMINS sheet as the first ' +
    'admin (named "Admin") so login keeps working immediately. Go to the ' +
    'ADMINS sheet to rename that row and add a separate PIN for each real admin.\n\n' +
    'No existing data was changed. Safe to re-run any time — it only adds ' +
    'what is missing.'
  );
}

// ── MEMBER_PROFILES sheet ───────────────────────────────────────────────
// One row per member: the personal details they edit on the portal's Profile
// tab. Safe to run any time (also called by addNewFeatureSheets): creates the
// sheet if missing, adds any missing header columns, never touches data rows.
// Columns are formatted as plain text so phone numbers and ID numbers keep
// their leading zeros and dates are not reformatted by Sheets.
function addMemberProfilesSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var headers = ['Member ID', 'First Name', 'Other Name(s)', 'Last Name', 'Date of Birth',
    'Gender', 'Residential Address', 'Region', 'Nationality', 'Occupation', 'ID Type', 'ID Number',
    'Next of Kin Name', 'Next of Kin Relationship', 'Next of Kin Phone', 'Next of Kin Address', 'Last Updated'];
  var sheet = ss.getSheetByName('MEMBER_PROFILES') || ss.insertSheet('MEMBER_PROFILES');
  var hr = sheet.getRange(1, 1, 1, headers.length);
  hr.setValues([headers]);
  hr.setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, headers.length, 150);
  sheet.setColumnWidth(7, 240);
  sheet.setColumnWidth(16, 240);
  try { sheet.getRange(1, 1, sheet.getMaxRows(), headers.length).setNumberFormat('@'); } catch (e) { /* typed table columns refuse formats; fine */ }
  Logger.log('MEMBER_PROFILES sheet is ready (' + headers.length + ' columns).');
}

// ── One-time backfill: NON_MEMBERS from existing LOANS rows ─────────────
// Before NON_MEMBERS existed, non-member loans minted a fresh NM- ID with
// no dedup, and the phone number lived only in LOANS.Notes as free text.
// Walks every NM- loan and creates a contact row, pulling phone/guarantor
// out of the Notes text via regex.
//
// Safe to re-run — only adds rows for NM- IDs not already present. Run
// once, manually (Run ▶ backfillNonMemberContacts) after addNewFeatureSheets().
//
// Does NOT merge non-members who share a phone but got two different
// NM- IDs before this fix — flags them in Notes for manual review instead
// of risking misattributed loan history.
function backfillNonMemberContacts() {
  _assertPrivilegedContext_('backfillNonMemberContacts');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nmSheet = ss.getSheetByName('NON_MEMBERS');
  if (!nmSheet) {
    Logger.log('NON_MEMBERS sheet not found. Run addNewFeatureSheets() first.');
    return;
  }
  var loansSheet = ss.getSheetByName('LOANS');
  if (!loansSheet) {
    Logger.log('LOANS sheet not found.');
    return;
  }

  var existing = nmSheet.getDataRange().getValues();
  var knownIds = {};
  for (var e = 1; e < existing.length; e++) knownIds[String(existing[e][0])] = true;

  var loans = loansSheet.getDataRange().getValues();
  var found = {};      // NM-ID -> { name, phone, guarantorId, guarantorName, dateIssued, loanId }
  var phoneToIds = {}; // normalized phone -> [NM-ID, ...], for the duplicate-phone flag

  for (var i = 1; i < loans.length; i++) {
    var memberId = String(loans[i][2] || '');
    if (memberId.indexOf('NM-') !== 0) continue;
    if (knownIds[memberId]) continue; // already has a NON_MEMBERS row
    if (found[memberId])   continue; // already captured from an earlier loan row for the same ID

    var name  = loans[i][3] || '';
    var notes = String(loans[i][12] || '');
    var phoneMatch     = notes.match(/Phone:\s*([^.]+)\./i);
    var phone          = phoneMatch ? phoneMatch[1].trim() : '';
    var guarantorMatch = notes.match(/Guarantor:\s*(.+?)\s*\(([A-Z]{2}-\d+)\)/i);
    var guarantorName  = guarantorMatch ? guarantorMatch[1].trim() : '';
    var guarantorId    = guarantorMatch ? guarantorMatch[2].trim() : '';

    found[memberId] = {
      name: name, phone: phone, guarantorId: guarantorId, guarantorName: guarantorName,
      dateIssued: loans[i][1], loanId: loans[i][0]
    };

    if (phone) {
      var norm = phone.replace(/\D/g, '');
      if (norm) {
        if (!phoneToIds[norm]) phoneToIds[norm] = [];
        phoneToIds[norm].push(memberId);
      }
    }
  }

  var rows = [];
  Object.keys(found).forEach(function(id) {
    var f    = found[id];
    var norm = (f.phone || '').replace(/\D/g, '');
    var dupFlag = (norm && phoneToIds[norm] && phoneToIds[norm].length > 1)
      ? 'Possible duplicate — same phone also on: ' + phoneToIds[norm].filter(function(x){ return x !== id; }).join(', ')
      : '';
    rows.push([
      id, f.name, f.phone, f.guarantorName,
      _formatDate_(f.dateIssued), 'Backfill', 'Active',
      'Backfilled from ' + f.loanId + (dupFlag ? '. ' + dupFlag : '')
    ]);
  });

  if (!rows.length) {
    Logger.log('Nothing to backfill — every non-member loan already has a NON_MEMBERS contact.');
    return;
  }

  nmSheet.getRange(nmSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

  var dupCount = rows.filter(function(r){ return String(r[7]).indexOf('Possible duplicate') !== -1; }).length;
  Logger.log(
    'Backfill complete!\n\n' +
    'Added ' + rows.length + ' non-member contact(s) from existing loan records.' +
    (dupCount ? '\n\n ' + dupCount + ' of them share a phone number with another NM- ID — check the Notes column and merge by hand if they\'re the same person.' : '') +
    '\n\nSafe to re-run — it only adds contacts for NM- IDs not already in this sheet.'
  );
}

// ── One-time cleanup: drop Ghana Card and Guarantor ID from NON_MEMBERS ──
// Turned out not to be needed. Looks columns up by header text so it
// works regardless of when your sheet was created. Safe to re-run.
function removeNonMemberExtraColumns() {
  _assertPrivilegedContext_('removeNonMemberExtraColumns');
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('NON_MEMBERS');
  if (!sheet) {
    Logger.log('NON_MEMBERS sheet not found.');
    return;
  }
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var guarantorIdCol = headers.indexOf('Guarantor ID') + 1; // 0 if not found
  var ghanaCardCol   = headers.indexOf('Ghana Card') + 1;

  if (!guarantorIdCol && !ghanaCardCol) {
    Logger.log('Already cleaned up — no Ghana Card or Guarantor ID column found.');
    return;
  }
  // Delete the higher column index first so deleting one doesn't shift
  // the position of the other before it's removed.
  [guarantorIdCol, ghanaCardCol]
    .filter(function(c) { return c > 0; })
    .sort(function(a, b) { return b - a; })
    .forEach(function(col) { sheet.deleteColumn(col); });

  Logger.log('Removed the Ghana Card and Guarantor ID columns from NON_MEMBERS.');
}

// ── One-time fix: MEMBERS Total Contributions drifted from the real total ──
// _adjustMemberBalance() (Admin project) and _writeMomoContribution()
// (this project) used to update this column with "current value + delta"
// — safe only if nothing else could write the same cell at the same
// moment. A member's own MoMo contribution and an admin manually
// recording one for them could land close together (different Apps
// Script projects, no shared lock), and whichever write landed second
// silently overwrote the first's addition — so this column could drift
// below the true sum of that member's CONTRIBUTIONS rows over time. Both
// write paths now recompute the total from CONTRIBUTIONS directly instead
// of incrementing, which can't lose an update this way — but that only
// prevents new drift going forward. This recalculates every member's
// Total Contributions from scratch, once, to correct whatever's already
// drifted. Safe to re-run — always sets the mathematically correct value.
function fixMemberContributionTotals() {
  _assertPrivilegedContext_('fixMemberContributionTotals');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var membersSheet = ss.getSheetByName('MEMBERS');
  var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
  if (!membersSheet || !contribSheet) {
    Logger.log('MEMBERS or CONTRIBUTIONS sheet not found.');
    return;
  }
  var contribData = contribSheet.getDataRange().getValues();
  var totals = {};
  for (var i = 1; i < contribData.length; i++) {
    if (contribData[i][8] === true || contribData[i][8] === 'TRUE') continue; // skip voided
    var mid = String(contribData[i][2]).trim();
    var amt = parseFloat(contribData[i][4]) || 0;
    totals[mid] = (totals[mid] || 0) + amt;
  }

  var membersData = membersSheet.getDataRange().getValues();
  var fixed = 0;
  for (var m = 1; m < membersData.length; m++) {
    var memberId = String(membersData[m][0]).trim();
    if (!memberId) continue;
    var correctTotal = Math.round((totals[memberId] || 0) * 100) / 100;
    var currentTotal = Math.round((parseFloat(membersData[m][6]) || 0) * 100) / 100;
    if (correctTotal !== currentTotal) {
      membersSheet.getRange(m + 1, 7).setValue(correctTotal);
      fixed++;
    }
  }
  Logger.log(
    fixed
      ? 'Fixed ' + fixed + ' member(s) — Total Contributions now matches the sum of their non-voided CONTRIBUTIONS rows.'
      : 'Nothing to fix — every member\'s Total Contributions already matches their contribution history.'
  );
}

// ── One-time fix: loans stuck on "Active" despite a zero balance ────────
// Catches loans that reached zero some other way (manual correction,
// pre-fix repayment) and never flipped to "Paid". Skips already-Paid/
// Voided rows. Safe to re-run.
function fixLoanStatuses() {
  _assertPrivilegedContext_('fixLoanStatuses');
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('LOANS');
  if (!sheet) {
    Logger.log('LOANS sheet not found.');
    return;
  }
  var data  = sheet.getDataRange().getValues();
  var fixed = 0;
  for (var i = 1; i < data.length; i++) {
    var balance = parseFloat(data[i][9]) || 0;
    var status  = String(data[i][11] || '');
    if (balance <= 0 && status !== 'Paid' && status !== 'Voided') {
      sheet.getRange(i + 1, 12).setValue('Paid');
      fixed++;
    }
  }
  Logger.log(
    fixed
      ? 'Fixed ' + fixed + ' loan(s) — balance was 0 or less but the status wasn\'t "Paid". They\'re now marked "Paid".'
      : 'Nothing to fix — every loan\'s status already matches its balance.'
  );
}

// ── One-time fix: NON_MEMBERS.Status not reflecting loan status ─────────
// Catch-up for contacts created before _syncNonMemberContactStatus()
// existed — copies each contact's most recent loan status across. On a
// tie, prefers a non-Voided loan. Safe to re-run.
function syncNonMemberStatuses() {
  _assertPrivilegedContext_('syncNonMemberStatuses');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nmSheet = ss.getSheetByName('NON_MEMBERS');
  if (!nmSheet) {
    Logger.log('NON_MEMBERS sheet not found.');
    return;
  }
  var loansSheet = ss.getSheetByName('LOANS');
  if (!loansSheet) {
    Logger.log('LOANS sheet not found.');
    return;
  }

  var loans = loansSheet.getDataRange().getValues();
  var latestByMember = {}; // NM-ID -> { date, status }
  for (var i = 1; i < loans.length; i++) {
    var memberId = String(loans[i][2] || '');
    if (memberId.indexOf('NM-') !== 0) continue;
    var status = String(loans[i][11] || '');
    var raw = loans[i][1];
    var d = (raw instanceof Date) ? raw : new Date(raw);
    if (isNaN(d.getTime())) continue;

    var existing = latestByMember[memberId];
    if (!existing || d > existing.date || (d.getTime() === existing.date.getTime() && status !== 'Voided')) {
      latestByMember[memberId] = { date: d, status: status };
    }
  }

  var nmData  = nmSheet.getDataRange().getValues();
  var updated = 0;
  for (var r = 1; r < nmData.length; r++) {
    var id      = nmData[r][0];
    var current = nmData[r][6]; // Status column (G)
    var match   = latestByMember[id];
    if (match && match.status && match.status !== current) {
      nmSheet.getRange(r + 1, 7).setValue(match.status);
      updated++;
    }
  }

  Logger.log(
    updated
      ? 'Synced ' + updated + ' non-member contact status(es) to match their most recent loan.'
      : 'Nothing to sync — every contact\'s status already matches their most recent loan.'
  );
}

// ============================================================
// One-time: add the "Contribution Type" column to MEMBERS (column N)
// ============================================================
// Weekly contributors get the Sunday 8am reminder; monthly contributors get the
// 5th / 10th / 20th reminders (see Triggers.gs). This adds the column, fills
// it from each member's approved application (matched by phone) where one
// exists, and puts a Weekly / Monthly drop-down on the whole column.
// Safe to run more than once: it only fills cells that are still empty and
// never overwrites a value you have typed. Anyone left blank is treated as
// Monthly by the reminders; the log lists them so you can set them by hand.
function addContributionTypeColumn() {
  _assertPrivilegedContext_('addContributionTypeColumn');
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('MEMBERS');
  if (!sheet) throw new Error('MEMBERS sheet not found.');
  var COL = 14;
  if (sheet.getMaxColumns() < COL) sheet.insertColumnsAfter(sheet.getMaxColumns(), COL - sheet.getMaxColumns());

  // Header cells: only fill the empty ones, so any names you already use stay.
  var names = { 10: 'Monthly Target', 11: 'Photo URL', 12: 'Ghana Card', 13: 'Ghana Card Doc URL', 14: 'Contribution Type' };
  Object.keys(names).forEach(function(c) {
    var cell = sheet.getRange(1, parseInt(c, 10));
    if (!String(cell.getValue()).trim()) cell.setValue(names[c]);
  });

  // Type from the member's approved application, matched by phone.
  var byPhone = {};
  var apps = ss.getSheetByName('APPLICATIONS');
  if (apps) {
    apps.getDataRange().getValues().slice(1).forEach(function(r) {
      if (String(r[7]) !== 'Approved') return;
      var t = String(r[18] || '').trim().toLowerCase();
      if (t === 'weekly' || t === 'monthly') byPhone[_normalizePhone_(r[3])] = t === 'weekly' ? 'Weekly' : 'Monthly';
    });
  }

  var last = sheet.getLastRow();
  var filled = 0, blank = [];
  if (last >= 2) {
    var rows = sheet.getRange(2, 1, last - 1, COL).getValues();
    var out  = rows.map(function(r) { return [r[COL - 1]]; });
    rows.forEach(function(r, i) {
      if (!String(r[0]).trim()) return;
      var current = String(r[COL - 1] || '').trim();
      if (current) return;
      var t = byPhone[_normalizePhone_(r[2])];
      if (t) { out[i] = [t]; filled++; }
      else if (String(r[8]) === 'Active') blank.push(r[0] + ' ' + r[1]);
    });
    sheet.getRange(2, COL, out.length, 1).setValues(out);
  }

  // Weekly / Monthly drop-down for every row, including ones added later.
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['Weekly', 'Monthly'], true).setAllowInvalid(false).build();
  sheet.getRange(2, COL, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(rule);

  Logger.log('Contribution Type column ready. Filled from applications: ' + filled +
    '. Active members still blank (treated as Monthly): ' + blank.length + (blank.length ? ' -> ' + blank.join('; ') : '.'));
  return { filled: filled, stillBlank: blank };
}

// ============================================================
// One-time: add the LOAN_DEFAULT_INTEREST sheet.
// ============================================================
// Recurring default interest is a separate policy from the one-time
// "Loan Default" penalty in PENALTIES (applyOverdueLoanPenalties in the
// Admin Dashboard project) — that one still fires once, 4 days after a
// loan's due date, and is unaffected by this. This sheet instead tracks
// the recurring interest described in applyLoanDefaultInterest() /
// scheduledLoanDefaultInterestCheck() (Admin Dashboard project's
// AdminPortal.gs): every time a loan (or, for a Monthly Split loan, one
// of its installments) goes a further full cycle past its due date
// still unpaid, another charge is calculated at the loan's own original
// interest rate on whatever principal is still outstanding at that
// moment, and logged here as its own row — never mixed into PENALTIES.
// Safe to re-run — does nothing if the sheet already exists.
function addLoanDefaultInterestSheet() {
  _assertPrivilegedContext_('addLoanDefaultInterestSheet');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName('LOAN_DEFAULT_INTEREST')) {
    Logger.log('LOAN_DEFAULT_INTEREST already exists — nothing to do.');
    return 'Already exists.';
  }
  var sheet = ss.insertSheet('LOAN_DEFAULT_INTEREST');
  var header = sheet.getRange(1, 1, 1, 12);
  header.setValues([[
    'Charge ID', 'Date Applied', 'Loan ID', 'Member ID', 'Member Name',
    'Installment #', 'Cycle #', 'Principal Base (GHS)', 'Rate %', 'Amount (GHS)', 'Status', 'Notes'
  ]]);
  header.setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 12, 150);
  Logger.log('LOAN_DEFAULT_INTEREST sheet created.');
  return 'Sheet created.';
}

// ============================================================
// One-time: add the DEFAULT_INTEREST_REMINDER_LOG sheet.
// ============================================================
// Tracks the 7-day / 3-day advance-warning SMS sent ahead of each upcoming
// default-interest charge (see _sendDefaultInterestAdvanceReminders() in the
// Admin Dashboard project's AdminPortal.gs) -- the same "warn before the
// event" pattern runDailyLoanReminders() already uses for a loan's own due
// date, just keyed here to whichever cycle a loan/installment is heading
// toward next, so a re-run never sends the same warning twice but a NEW
// upcoming cycle always gets its own fresh pair of warnings.
// Safe to re-run -- does nothing if the sheet already exists.
function addDefaultInterestReminderLogSheet() {
  _assertPrivilegedContext_('addDefaultInterestReminderLogSheet');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName('DEFAULT_INTEREST_REMINDER_LOG')) {
    Logger.log('DEFAULT_INTEREST_REMINDER_LOG already exists — nothing to do.');
    return 'Already exists.';
  }
  var sheet = ss.insertSheet('DEFAULT_INTEREST_REMINDER_LOG');
  var header = sheet.getRange(1, 1, 1, 5);
  header.setValues([[
    'Loan ID', 'Installment #', 'Target Cycle #', 'Kind', 'Sent At'
  ]]);
  header.setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 5, 150);
  Logger.log('DEFAULT_INTEREST_REMINDER_LOG sheet created.');
  return 'Sheet created.';
}