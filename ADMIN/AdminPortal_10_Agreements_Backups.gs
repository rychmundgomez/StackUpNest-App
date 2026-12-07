// AdminPortal (part 10): Loan agreements archive, scheduled backup and penalties.
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── Loan agreements (archive) ─────────────────────────────────────────
// Every agreement the generator produces is saved here (LOAN_AGREEMENTS sheet,
// created on first use) so it can be reopened and re-downloaded later from the
// loan, the borrower's history, or the archive list. The full render-ready
// data is stored as JSON; PDF/DOCX are rebuilt from it on demand.
//   A Agreement ID | B Created At | C Loan ID | D Member/Borrower ID
//   E Borrower Name | F Principal | G Payload JSON | H Created By | I Agreement No
var LOAN_AGREEMENT_HEADERS = ['Agreement ID', 'Created At', 'Loan ID', 'Member/Borrower ID', 'Borrower Name', 'Principal', 'Payload JSON', 'Created By', 'Agreement No'];
function _agreementsSheet_() { return _ensureSheet_('LOAN_AGREEMENTS', LOAN_AGREEMENT_HEADERS); }

// Saves (or refreshes, when the same agreement number is generated again).
function saveLoanAgreement() { return _locked_(_saveLoanAgreement_unlocked_, arguments); }
function _saveLoanAgreement_unlocked_(sessionToken, agreement) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    if (!agreement || typeof agreement !== 'object') return { success: false, error: 'No agreement data supplied.' };
    var agNo = String(agreement.agreementNumber || (agreement.data && agreement.data.agreementNumber) || '').trim();
    if (!agNo) return { success: false, error: 'The agreement has no reference number.' };

    var sheet = _agreementsSheet_();
    var json = JSON.stringify(agreement.data || agreement);
    if (json.length > 45000) return { success: false, error: 'The agreement is too large to store.' };
    var principal = parseFloat(agreement.principal) || 0;
    var rows = sheet.getDataRange().getValues();
    // The number's daily sequence is counted per browser, so two devices can
    // produce the same number for different borrowers. Only overwrite when the
    // borrower matches; otherwise keep both.
    var newPhone = String((agreement.data && agreement.data.borrowerPhone) || '').replace(/\D/g, '');
    for (var i = 1; i < rows.length; i++) {
      var oldPhone = '';
      try { oldPhone = String(JSON.parse(rows[i][6]).borrowerPhone || '').replace(/\D/g, ''); } catch (e) {}
      if (String(rows[i][8]).trim() === agNo && (!newPhone || !oldPhone || newPhone === oldPhone)) {
        sheet.getRange(i + 1, 5, 1, 3).setValues([[
          String(agreement.borrowerName || rows[i][4] || ''), principal || rows[i][5], json ]]);
        return { success: true, agreementId: rows[i][0], updated: true };
      }
    }
    var agId = _autoId_('LOAN_AGREEMENTS', 'AG-', 1);
    sheet.appendRow([
      agId,
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
      String(agreement.loanId || ''),
      String(agreement.memberId || agreement.borrowerId || ''),
      String(agreement.borrowerName || ''),
      principal, json, _admin.name, agNo
    ]);
    _logAction_('LOAN_AGREEMENT_SAVED', agId + ' (' + agNo + ')', _admin.name);
    return { success: true, agreementId: agId };
  } catch (err) { return { success: false, error: err.message }; }
}

// Called when a loan is issued with an agreement attached: ties the saved
// agreement to the loan and borrower so it shows up in their history.
function _linkAgreementToLoan_(agreementNo, loanId, memberId, borrowerName) {
  try {
    if (!agreementNo) return;
    var sheet = _ss_().getSheetByName('LOAN_AGREEMENTS');
    if (!sheet) return;
    var rows = sheet.getDataRange().getValues();
    var hit = -1;
    for (var i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][8]).trim() !== String(agreementNo).trim()) continue;
      if (hit < 0) hit = i;
      if (borrowerName && String(rows[i][4]).trim().toLowerCase() === String(borrowerName).trim().toLowerCase()) { hit = i; break; }
    }
    if (hit > 0) sheet.getRange(hit + 1, 3, 1, 3).setValues([[loanId, memberId, borrowerName || rows[hit][4]]]);
  } catch (e) { Logger.log('_linkAgreementToLoan: ' + e.message); }
}

// filter: { loanId, memberId } (a bare loan ID string also works). No filter = all.
function getLoanAgreements(sessionToken, filter) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var f = (filter && typeof filter === 'object') ? filter : { loanId: filter };
    var sheet = _ss_().getSheetByName('LOAN_AGREEMENTS');
    if (!sheet) return { success: true, agreements: [] };
    var data = sheet.getDataRange().getValues();
    var out = [], sgMap = _sgSummaryMap_();
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (f.loanId && String(data[i][2]).trim() !== String(f.loanId).trim()) continue;
      if (f.memberId && String(data[i][3]).trim() !== String(f.memberId).trim()) continue;
      var payload = null;
      try { payload = JSON.parse(data[i][6]); } catch (e) { payload = null; }
      out.push({ agreementId:data[i][0], createdAt:_fmtDate_(data[i][1]), loanId:data[i][2],
                 memberId:data[i][3], borrowerName:data[i][4], agreementNo:data[i][8] || (payload && payload.agreementNumber) || '',
                 principal:parseFloat(data[i][5])||0, payload:payload, createdBy:data[i][7], signing:sgMap[data[i][0]] || sgMap['no:' + (data[i][8] || (payload && payload.agreementNumber) || '')] || null });
    }
    return { success: true, agreements: out.reverse().slice(0, 300) };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Scheduled Backup (automatic, time-driven) ──────────────────────────────
// Runs daily via a time-driven trigger (setupBackupTrigger() installs it
// once). Prunes automatic backups only; see _pruneOldBackups_ for what is kept.
// Unpaid auto-applied overdue penalty for one loan, from PENALTIES rows.
function _unpaidPenaltyFor_(penData, loanId) {
  var t = 0;
  for (var p = 1; p < penData.length; p++) {
    if (penData[p][4] === 'Loan Default' && penData[p][6] === 'Unpaid' &&
        String(penData[p][7]) === ('Auto-applied: Loan ' + loanId + ' overdue')) t += parseFloat(penData[p][5]) || 0;
  }
  return Math.round(t * 100) / 100;
}

// One spreadsheet copy in Drive/Backups, shared only with the owner and admin.
// Used by both the manual and the scheduled backup.
function _makeBackupCopy_(backupName) {
  var folder = _getOrCreateSubfolder_('Backups');
  var copiedFile = DriveApp.getFileById(_ss_().getId()).makeCopy(backupName, folder);
  // Was ANYONE_WITH_LINK: anyone holding the URL could open a full copy of the
  // member database, including Ghana Card numbers. Now locked to explicit
  // viewers; if Drive refuses PRIVATE (the parent folder is link-shared) we
  // fall back to domain-restricted rather than fully public.
  _restrictFileSharing_(copiedFile);
  try {
    var _viewers = (typeof ADMIN_EMAIL !== 'undefined' && ADMIN_EMAIL) ? [ADMIN_EMAIL] : [];
    var _owner = Session.getEffectiveUser().getEmail();
    if (_owner && _viewers.indexOf(_owner) === -1) _viewers.push(_owner);
    _viewers.forEach(function(em){ if (em) { try { copiedFile.addViewer(em); } catch (e) {} } });
  } catch (e) {}
  return { file: copiedFile, folder: folder };
}

var KEEP_BACKUPS_COUNT = 14; // keep the last 14 daily backups (~2 weeks)

function scheduledBackup(e) {
  _assertTriggerContext_(e, 'scheduledBackup');
  try {
    var ss = _ss_();
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HH-mm');
    var backupName = 'StackUp Nest Backup (Auto) — ' + timestamp;
    var _bk = _makeBackupCopy_(backupName);
    var folder = _bk.folder, copiedFile = _bk.file;

    _logAction_('BACKUP_EXPORTED_AUTO', backupName);
    _pruneOldBackups_(folder);

    return { success: true, url: copiedFile.getUrl(), name: backupName };
  } catch (err) {
    // If the scheduled backup itself fails, email the admin so it never
    // fails silently for weeks — this is the whole point of automating it.
    try {
      if (typeof ADMIN_EMAIL !== 'undefined' && ADMIN_EMAIL) {
        GmailApp.sendEmail(ADMIN_EMAIL, 'StackUp Nest — Automatic backup failed',
          'The scheduled backup failed with error:\n\n' + err.message +
            '\n\nPlease check the spreadsheet and Apps Script triggers, or run ' +
            '"Export Full Backup" manually from the Admin Dashboard as a fallback.',
          { name: 'StackUp Nest', from: 'stackupnest@gmail.com' }
        );
      }
    } catch (e2) {}
    Logger.log('scheduledBackup error: ' + err.message);
    return { success: false, error: err.message };
  }
}

// Member photos must stay link-readable: admins authenticate with a PIN, not a
// Google account, so the browser fetching drive.google.com/thumbnail?id=... has
// no Drive authorisation of its own. The URL is unguessable (33-char Drive ID)
// and only ever stored in the sheet, but this IS a residual exposure - anyone
// who obtains the link can view the photo indefinitely.
// Removing it properly requires routing images through an authenticated proxy
// endpoint rather than linking Drive directly; tracked as a follow-up.
function _shareMemberImage_(file) {
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file;
}

// Locks a Drive file down as tightly as Drive will allow in this folder.
function _restrictFileSharing_(file) {
  var attempts = [
    function(){ file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.VIEW); return 'PRIVATE'; },
    function(){ file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); return 'DOMAIN_WITH_LINK'; }
  ];
  for (var i = 0; i < attempts.length; i++) {
    try { return attempts[i](); } catch (e) { /* try the next, least-open option */ }
  }
  Logger.log('WARNING: could not restrict sharing on ' + file.getName() +
             '. The parent folder is link-shared - move backups to a folder that is not shared by link.');
  return 'UNCHANGED';
}

// Only automatic backups are ever deleted: manual exports and any other file
// in the folder are left alone. Of the automatic ones it keeps
//   - the newest KEEP_BACKUPS_COUNT (daily safety net),
//   - the newest backup of each of the last 24 months,
//   - the newest backup of every year, forever (year-end record).
function _backupsToTrash_(backups, now) {
  backups = backups.slice().sort(function (a, b) { return b.date - a.date; }); // newest first
  var keep = {}, seenMonth = {}, seenYear = {};
  var cutoff = new Date(now.getFullYear(), now.getMonth() - 23, 1);
  backups.forEach(function (bk, i) {
    var d = bk.date, ym = d.getFullYear() + '-' + d.getMonth(), y = String(d.getFullYear());
    if (i < KEEP_BACKUPS_COUNT) keep[i] = true;
    if (!seenMonth[ym]) { seenMonth[ym] = true; if (d >= cutoff) keep[i] = true; }
    if (!seenYear[y]) { seenYear[y] = true; keep[i] = true; }
  });
  return backups.filter(function (bk, i) { return !keep[i]; });
}

function _pruneOldBackups_(folder) {
  try {
    var files = folder.getFiles();
    var backups = [];
    while (files.hasNext()) {
      var f = files.next();
      if (String(f.getName()).indexOf('(Auto)') === -1) continue;
      backups.push({ file: f, date: f.getDateCreated() });
    }
    _backupsToTrash_(backups, new Date()).forEach(function (bk) { bk.file.setTrashed(true); });
  } catch (e) {
    Logger.log('_pruneOldBackups error: ' + e.message);
  }
}

// Run once from the editor. Installs a daily trigger for scheduledBackup().
// Safe to re-run — clears existing triggers first.
function setupBackupTrigger(sessionToken) {
  _assertPrivilegedContext_('setupBackupTrigger', sessionToken);
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'scheduledBackup') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('scheduledBackup')
    .timeBased()
    .everyDays(1)
    .atHour(2) // fires sometime between 2–3 AM in the script's timezone
    .create();
  Logger.log('Daily backup trigger installed — scheduledBackup() will run once per day around 2 AM.');
  return 'Trigger installed.';
}

// ── Scheduled Overdue Penalties (automatic, time-driven) ───────────────────
// Runs daily via a time-driven trigger (setupOverduePenaltyTrigger()
// installs it once), calling the same core logic as the manual button.
// No session check — a trigger has no session, and the core takes no
// user input.
function scheduledOverduePenaltyCheck(e) {
  _assertTriggerContext_(e, 'scheduledOverduePenaltyCheck');
  try {
    var result = _applyOverdueLoanPenaltiesCore_('System (Scheduled)');
    if (result.success) {
      Logger.log('scheduledOverduePenaltyCheck: ' + result.applied + ' penalties applied.');
    } else {
      throw new Error(result.error || 'Unknown error from applyOverdueLoanPenalties()');
    }
    return result;
  } catch (err) {
    try {
      if (typeof ADMIN_EMAIL !== 'undefined' && ADMIN_EMAIL) {
        GmailApp.sendEmail(ADMIN_EMAIL, 'StackUp Nest — Automatic overdue penalty check failed',
          'The scheduled overdue-penalty check failed with error:\n\n' + err.message +
            '\n\nPlease check the spreadsheet, or run "Apply Overdue Penalties" manually ' +
            'from the Admin Dashboard\'s Penalties tab as a fallback.',
          { name: 'StackUp Nest', from: 'stackupnest@gmail.com' }
        );
      }
    } catch (e2) {}
    Logger.log('scheduledOverduePenaltyCheck error: ' + err.message);
    return { success: false, error: err.message };
  }
}

// Run once from the editor. Installs a daily trigger for
// scheduledOverduePenaltyCheck(). Safe to re-run — clears existing first.
function setupOverduePenaltyTrigger(sessionToken) {
  _assertPrivilegedContext_('setupOverduePenaltyTrigger', sessionToken);
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'scheduledOverduePenaltyCheck') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('scheduledOverduePenaltyCheck')
    .timeBased()
    .everyDays(1)
    .atHour(6) // fires sometime between 6–7 AM in the script's timezone
    .create();
  Logger.log('Daily overdue-penalty trigger installed — runs once per day around 6 AM.');
  return 'Trigger installed.';
}

// ══════════════════════════════════════════════════════════════════════════
// Round 3 features: undo, duplicate guard, member trail, attendance,
// dividends, monthly summary, due-soon reminders, bulk list entry.
// ══════════════════════════════════════════════════════════════════════════

// Creates a sheet with a header row if it doesn't exist yet, so these
// features work without running a migration first.
function _ensureSheet_(name, headers) {
  var ss = _ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function _optSheetData_(name) {
  var sh = _ss_().getSheetByName(name);
  return sh ? sh.getDataRange().getValues() : [[]];
}
function _isoDayValue_(v) {
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v.trim())) return v.trim();
  var d = _safeDate_(v);
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v || '');
}
function _isVoidFlag_(v) { return v === true || v === 'TRUE'; }
