// StackUp Nest — AdminPortal.gs (Admin Project)
// Deployed as: Execute as Me, Access: Anyone

// SPREADSHEET_ID and MEMBER_PORTAL_URL live in Script Properties, not
// source. Run setupScriptProperties() once, or set them under Project
// Settings > Script Properties.
var _SP = PropertiesService.getScriptProperties();
var SPREADSHEET_ID    = _SP.getProperty('SPREADSHEET_ID')    || '';
// Always the public portal address, never the long Apps Script link (the old MEMBER_PORTAL_URL Script Property is ignored).
var MEMBER_PORTAL_URL = 'https://stackupnest-portal.pages.dev';
var LOGO_URL          = _SP.getProperty('LOGO_URL')          || '';

var ROOT_FOLDER_ID = _SP.getProperty('ROOT_FOLDER_ID') || '';

function _getRootFolder_() {
  if (!ROOT_FOLDER_ID) {
    throw new Error('ROOT_FOLDER_ID is not set. Add it under Project Settings Script Properties, pointing at a Drive folder ID.');
  }
  return DriveApp.getFolderById(ROOT_FOLDER_ID);
}

function _getOrCreateSubfolder_(name) {
  var root = _getRootFolder_();
  var it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

// ── Entry point ──────────────────────────────────────────────────────────────

function doGet(e) {
  if (e && e.parameter && /^[a-fA-F0-9]{32}$/.test(String(e.parameter.sign || ''))) {
    var t = HtmlService.createTemplateFromFile('Sign');
    t.token = String(e.parameter.sign).toLowerCase();
    return t.evaluate()
      .setTitle('Sign your agreement — StackUp Nest')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover');
  }
  if (e && e.parameter && e.parameter.view === 'generator') {
    return HtmlService.createHtmlOutputFromFile('LoanAgreementGenerator')
      .setTitle('Loan Agreement Generator')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover');
  }
  return HtmlService.createHtmlOutputFromFile('Admin')
    .setTitle('StackUp Nest — Admin Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover');
}

// ── Shared sheet access ──────────────────────────────────────────────────────

function _ss_() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID === 'YOUR_NEW_SPREADSHEET_ID') {
    throw new Error('SPREADSHEET_ID is not set. Run setupScriptProperties() once, or add it under Project Settings Script Properties.');
  }
  // Opened once per execution and reused: openById was running on every
  // sheet access (160+ call sites).
  if (_SS_HANDLE) return _SS_HANDLE;
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!ss) throw new Error('Could not open spreadsheet "' + SPREADSHEET_ID + '".');
  _SS_HANDLE = ss;
  return ss;
}
var _SS_HANDLE = null;

function _getSheet_(name) {
  var sheet = _ss_().getSheetByName(name);
  if (!sheet) {
    // Internal detail goes to the log; the client gets a neutral message. The
    // old text told any end user to "Run addNewFeatureSheets()".
    Logger.log('Missing sheet: "' + name + '". Run addNewFeatureSheets() if it is a new sheet.');
    throw new Error('A required data sheet ("' + name + '") is unavailable. Please contact your administrator.');
  }
  return sheet;
}

// Memoized per execution - this was re-reading the whole SETTINGS sheet on
// every call, and the loan/penalty paths call it repeatedly.
function _getSetting_(key) {
  if (!_SETTINGS_CACHE) {
    _SETTINGS_CACHE = {};
    var data = _getSheet_('SETTINGS').getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] !== '' && data[i][0] !== null) _SETTINGS_CACHE[String(data[i][0])] = data[i][1];
    }
  }
  return Object.prototype.hasOwnProperty.call(_SETTINGS_CACHE, key) ? _SETTINGS_CACHE[key] : null;
}

// Reads ONLY the ID column instead of getDataRange() (which pulled every
// column of every row). This is the hottest read in the app - _logAction calls
// it on every single admin action.
function _autoId_(sheetName, prefix, col) {
  var sheet = _ss_().getSheetByName(sheetName);
  if (!sheet) return prefix + '001';
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return prefix + '001';
  var data = sheet.getRange(2, col, lastRow - 1, 1).getValues();
  var max  = 0;
  for (var i = 0; i < data.length; i++) {
    var val = String(data[i][0]);
    if (val.indexOf(prefix) === 0) {
      var num = parseInt(val.substring(prefix.length), 10);
      if (!isNaN(num) && num > max) max = num;
    }
  }
  return prefix + String(max + 1).padStart(3, '0');
}

// Random (not sequential) so a member ID can't be guessed/enumerated —
// it's one of two login factors along with phone number.
function _generateRandomMemberId_() {
  var sheet = _getSheet_('MEMBERS');
  var data  = sheet.getDataRange().getValues();
  var existing = {};
  for (var i = 1; i < data.length; i++) {
    existing[String(data[i][0]).trim().toUpperCase()] = true;
  }

  // New IDs are SUN- plus 6 digits. The Member ID is also the first sign-in
  // credential, so 9,000 four-digit IDs were too easy to guess; existing
  // 4-digit IDs keep working. The loop still refuses to return a duplicate.
  var id = '', attempts = 0;
  do {
    id = 'SUN-' + Math.floor(100000 + Math.random() * 900000); // 100000-999999
    attempts++;
  } while (existing[id] && attempts < 500);

  if (existing[id]) {
    throw new Error('Could not allocate a unique member ID after 500 attempts. Contact support.');
  }
  return id;
}

function _fmtDate_(value) {
  if (!value) return '';
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return '';
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'dd MMM yyyy');
  }
  try {
    var d = new Date(value);
    if (isNaN(d.getTime())) return String(value);
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd MMM yyyy');
  }
  catch(e) { return String(value); }
}

function _normalizePhone_(phone) {
  var p = String(phone).replace(/\D/g, '');
  if (p.startsWith('233')) p = p.slice(3);
  if (p.startsWith('0'))   p = p.slice(1);
  return p;
}

function _safeDate_(value) {
  if (!value) return null;
  var d = (value instanceof Date) ? value : new Date(value);
  if (isNaN(d.getTime())) return null;
  return d;
}

// Safe column accessor — returns fallback when a column doesn't exist yet
// (e.g. rows written before addApplicationV2Columns() was run).
function _safeCol_(row, i, fallback) {
  if (fallback === undefined) fallback = '';
  var v = row[i];
  return (v === undefined || v === null || v === '') ? fallback : v;
}

// ── Money / input validation ───────────────────────────────────────────────
// Nothing downstream re-checks these values, so a bad parseFloat() used to be
// written straight into the ledger (NaN balances, negative contributions,
// "GHS NaN" SMS messages). _money() throws a user-readable error instead.
var _MAX_TXN_AMOUNT = 10000000; // GHS 10,000,000 sanity ceiling per transaction

function _money_(value, label, opts) {
  opts = opts || {};
  if (value === '' || value === null || value === undefined) {
    throw new Error(label + ' is required.');
  }
  var n = (typeof value === 'number') ? value : parseFloat(String(value).replace(/,/g, '').trim());
  if (isNaN(n) || !isFinite(n)) throw new Error(label + ' must be a valid number.');
  if (!opts.allowNegative && n < 0) throw new Error(label + ' cannot be negative.');
  if (!opts.allowZero && n === 0) throw new Error(label + ' must be greater than zero.');
  var max = opts.max || _MAX_TXN_AMOUNT;
  if (Math.abs(n) > max) throw new Error(label + ' looks wrong - it exceeds the GHS ' + max.toLocaleString() + ' limit. Check the figure.');
  return Math.round(n * 100) / 100;
}

// Rejects dates that are unparseable or implausible (used for ledger dates).
function _ledgerDate_(value, label, opts) {
  opts = opts || {};
  var d = _safeDate_(value);
  if (!d) throw new Error(label + ' is not a valid date.');
  var today = new Date(); today.setHours(23, 59, 59, 999);
  if (!opts.allowFuture && d > today) throw new Error(label + ' cannot be in the future.');
  if (d.getFullYear() < 2000) throw new Error(label + ' looks wrong (' + d.getFullYear() + '). Check the date.');
  return d;
}

// ── Per-execution caches ───────────────────────────────────────────────────
// The MEMBERS sheet was being re-read in full by _getMemberEmail,
// _getMemberPhone, _getMemberRowById and _getMemberNameById - and
// _mapApplication called _getMemberEmail once PER APPLICATION ROW, so rendering
// the dashboard did N full-sheet scans. These caches live for one execution.
var _MEMBER_INDEX_CACHE = null;
var _SETTINGS_CACHE = null;

function _memberIndex_() {
  if (_MEMBER_INDEX_CACHE) return _MEMBER_INDEX_CACHE;
  var idx = {};
  try {
    var data = _getSheet_('MEMBERS').getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var id = String(data[i][0] || '').trim();
      if (id) idx[id] = data[i];
    }
  } catch (e) { Logger.log('_memberIndex build failed: ' + e.message); }
  _MEMBER_INDEX_CACHE = idx;
  return idx;
}

function _invalidateMemberIndex_() { _MEMBER_INDEX_CACHE = null; }

// Single source of truth for adjusting a member's balance columns.
// field: 'totalContributions' (col G) or 'loanBalance' (col H)
// delta: signed amount (negative to subtract)
// floor: clamp result to 0 if true
// Returns the new balance, or null if the member wasn't found.
function _adjustMemberBalance_(memberId, field, delta, floorAtZero) {
  var sheet = _getSheet_('MEMBERS');
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === memberId) {
      var newValue;
      if (field === 'totalContributions') {
        // Recomputed from source (sum of this member's non-voided
        // CONTRIBUTIONS rows) instead of "current value + delta". An
        // incremental add is only safe if nothing else can write this same
        // cell concurrently — but a member's own MoMo contribution can
        // land (from the separate Member Portal Apps Script project, whose
        // lock doesn't cover this project) at the same moment an admin
        // records one manually here, and whichever write lands second
        // silently overwrites the first's addition. Recomputing from the
        // CONTRIBUTIONS sheet itself sidesteps that: appendRow() has no
        // such race, so the total is always correct regardless of timing.
        newValue = _sumMemberContributions_(memberId);
      } else {
        var col = 8; // loanBalance
        var current = parseFloat(data[i][col - 1]) || 0;
        newValue = current + delta;
        if (floorAtZero) newValue = Math.max(0, newValue);
        sheet.getRange(i + 1, col).setValue(newValue);
        return newValue;
      }
      sheet.getRange(i + 1, 7).setValue(newValue);
      return newValue;
    }
  }
  return null;
}

// Live total of a member's non-voided contributions — the source of truth
// for MEMBERS col G, recomputed rather than incrementally tracked (see
// _adjustMemberBalance above).
function _sumMemberContributions_(memberId) {
  var data = _getSheet_('CONTRIBUTIONS').getDataRange().getValues();
  var sum = 0;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim() === memberId && data[i][8] !== true && data[i][8] !== 'TRUE') {
      sum += parseFloat(data[i][4]) || 0;
    }
  }
  return Math.round(sum * 100) / 100;
}

// ── Concurrency safety ────────────────────────────────────────────────────────

// ── Execution-context guard ────────────────────────────────────────────────
// This project is deployed "Execute as Me / Access: Anyone", which means ANY
// anonymous visitor who loads the web app can invoke google.script.run against
// every global function in the project. Functions that take no sessionToken
// (the trigger handlers and the one-off setup helpers) were therefore fully
// unauthenticated - including scheduledBackup(), which copies the entire
// spreadsheet and returns its URL.
//
// Discriminator: for an anonymous web-app call, Session.getActiveUser()
// resolves to '' while getEffectiveUser() is the owner. For an editor run or
// an installable time-driven trigger, both resolve to the owner.
// sessionToken is an optional escape hatch: on some (notably consumer) accounts
// Session.getActiveUser() returns '' even for a legitimate editor run, which
// would otherwise lock the owner out of the setup helpers. A valid
// ADMIN_MANAGEMENT session is an equally strong authorisation.
function _assertPrivilegedContext_(label, sessionToken) {
  var active = '', effective = '';
  try { active    = Session.getActiveUser().getEmail()    || ''; } catch (e) {}
  try { effective = Session.getEffectiveUser().getEmail() || ''; } catch (e) {}
  if (active && effective && active === effective) return;

  if (sessionToken) {
    var session = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (session && session !== 'FORBIDDEN') return;
  }
  Logger.log('BLOCKED unauthorised call to ' + label + ' (active="' + active + '").');
  throw new Error('Not authorised: ' + label + ' must be run from the Apps Script editor, or called with an Admin Management session.');
}

// A browser can pass any object as `e`, so a triggerUid alone proves nothing.
// It is accepted only when it matches one of this project's installed triggers.
function _assertTriggerContext_(e, label) {
  // A real trigger's authMode is a ScriptApp enum object; JSON sent from a
  // browser can only carry the string "FULL", which fails this strict check.
  if (e && e.authMode && e.authMode === ScriptApp.AuthMode.FULL) return;
  if (e && e.triggerUid) {
    var uid = String(e.triggerUid), ok = false;
    try { ok = ScriptApp.getProjectTriggers().some(function(t) { return String(t.getUniqueId()) === uid; }); } catch (err) {}
    if (ok) return;
  }
  _assertPrivilegedContext_(label);
}

// One script lock for every money write. Re-entrant: a locked function that
// calls another locked function (e.g. bulk entry -> recordPenalty) just runs it.
// NOTE: ADMIN and PORTAL are separate projects, so their locks do not see each
// other; MoMo writes (PORTAL) and admin writes (ADMIN) are each serialised
// within their own project only.
var _lockHeld = false;
function _withLock_(fn, waitMs) {
  if (_lockHeld) return fn();
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(waitMs || 10000);
  if (!gotLock) {
    throw new Error('The system is busy processing another update — please try again in a moment.');
  }
  _lockHeld = true;
  try {
    return fn();
  } finally {
    _lockHeld = false;
    lock.releaseLock();
  }
}

// Public entry points that write data run through here. A busy lock comes back
// as a normal {success:false} reply instead of an uncaught error.
function _locked_(fn, args) {
  try {
    return _withLock_(function() { return fn.apply(null, args); });
  } catch (e) {
    if (String(e.message).indexOf('system is busy') !== -1) return { success: false, error: e.message };
    throw e;
  }
}

// ── Member Photo Upload ───────────────────────────────────────────────────────

function uploadMemberPhoto(sessionToken, memberId, base64Data, mimeType) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!memberId || !base64Data) {
      return { success: false, error: 'Missing member ID or image data.' };
    }
    // Validate the upload: mimeType was client-supplied and unchecked, so any
    // file type (including HTML) could be stored and served from Drive.
    var ALLOWED_IMAGE_TYPES = ['image/jpeg','image/jpg','image/png','image/webp','image/gif'];
    var cleanMime = String(mimeType || 'image/jpeg').toLowerCase().split(';')[0].trim();
    if (ALLOWED_IMAGE_TYPES.indexOf(cleanMime) === -1) {
      return { success: false, error: 'Only JPEG, PNG, WebP or GIF images can be uploaded.' };
    }
    var approxBytes = Math.floor(String(base64Data).length * 3 / 4);
    if (approxBytes > 5 * 1024 * 1024) {
      return { success: false, error: 'That image is larger than 5 MB. Please upload a smaller photo.' };
    }
    if (!_memberIndex_()[String(memberId).trim()]) {
      return { success: false, error: 'Member ' + memberId + ' was not found.' };
    }

    var blob = Utilities.newBlob(
      Utilities.base64Decode(base64Data),
      mimeType || 'image/jpeg',
      memberId + '_photo'
    );

    var folder = _getOrCreateSubfolder_('Member Photos');

    // Create the replacement BEFORE trashing the old one. The previous order
    // trashed first, so a failed upload left the member with no photo at all.
    var file = folder.createFile(blob);
    file.setName(memberId + '_photo');
    _shareMemberImage_(file);

    var newFileId = file.getId();
    var existing = folder.getFilesByName(memberId + '_photo');
    while (existing.hasNext()) {
      var old = existing.next();
      if (old.getId() !== newFileId) { try { old.setTrashed(true); } catch (e) {} }
    }

    var photoUrl = 'https://drive.google.com/thumbnail?id=' + newFileId + '&sz=w300';

    var sheet = _getSheet_('MEMBERS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === memberId) {
        sheet.getRange(i + 1, 11).setValue(photoUrl);
        break;
      }
    }

    _logAction_('MEMBER_PHOTO_UPLOADED', memberId + ' — photo updated', adminName);
    _invalidateDashboardCache_();
    return { success: true, photoUrl: photoUrl };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Activity Logging ─────────────────────────────────────────────────────────

// adminNameOverride: name from _requireAdminSession() for a specific admin
// action. Omit only for automated/system triggers.
function _logAction_(action, details, adminNameOverride) {
  try {
    var sheet = _ss_().getSheetByName('LOGS');
    if (!sheet) return;
    var logId     = _autoId_('LOGS', 'LOG-', 1);
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    var admin     = adminNameOverride || _getCurrentAdminName_();
    sheet.appendRow([logId, timestamp, admin, action, details]);
  } catch(e) {
    Logger.log('_logAction error: ' + e.message);
  }
}

function getRecentLogs(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var sheet = _ss_().getSheetByName('LOGS');
    if (!sheet) {
      return { success: true, logs: [], notice: 'LOGS sheet not found. Run Migration.gs addNewFeatureSheets() first.' };
    }
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, logs: [], notice: '' };
    }
    var rows = data.slice(1).reverse().slice(0, 150);
    return {
      success: true,
      notice: '',
      logs: rows.map(function(r) {
        return {
          logId:     r[0],
          timestamp: r[1] instanceof Date
            ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm:ss')
            : String(r[1]),
          admin:   r[2],
          action:  r[3],
          details: r[4]
        };
      })
    };
  } catch(err) {
    return { success: false, error: err.message };
  }
}

// Member activity — MEMBER_LOGS sheet, written by the Member Portal (a
// separate Apps Script project; the spreadsheet is the only thing both
// share). Shaped to match getRecentLogs()'s output exactly (same field
// names, `admin` repurposed to carry the member's display string) so the
// Logs tab's existing table/filter/search code needs no branching to
// handle either source.
function getMemberLogs(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var sheet = _ss_().getSheetByName('MEMBER_LOGS');
    if (!sheet) {
      return { success: true, logs: [], notice: 'MEMBER_LOGS sheet not found. Run the Member Portal\'s Migration.gs addNewFeatureSheets() first.' };
    }
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, logs: [], notice: '' };
    }
    var rows = data.slice(1).reverse().slice(0, 150);
    return {
      success: true,
      notice: '',
      logs: rows.map(function(r) {
        var memberId = r[1], memberName = r[2];
        return {
          timestamp: r[0] instanceof Date
            ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm:ss')
            : String(r[0]),
          admin:   memberName ? (memberName + ' (' + memberId + ')') : String(memberId || ''),
          action:  r[3],
          details: r[4]
        };
      })
    };
  } catch(err) {
    return { success: false, error: err.message };
  }
}

// Delivery tracking lives in three extra columns on COMMUNICATIONS_LOG:
// J Provider Ref, K Delivery Status, L Checked At. Added in place the first
// time they are needed, so existing sheets keep working with no migration.
function _commLogEnsureDeliveryCols_(sheet) {
  try {
    if (sheet.getLastColumn() >= 12 && String(sheet.getRange(1, 11).getValue()) === 'Delivery Status') return;
    sheet.getRange(1, 10, 1, 3).setValues([['Provider Ref', 'Delivery Status', 'Checked At']]);
    sheet.getRange(1, 10, 1, 3).setFontWeight('bold');
  } catch (e) { Logger.log('_commLogEnsureDeliveryCols: ' + e.message); }
}

// Maps whatever status word the provider returns onto four buckets.
function _normaliseDelivery_(raw) {
  var t = String(raw || '').toLowerCase();
  if (!t) return '';
  if (/deliver/.test(t) && !/undeliver|not/.test(t)) return 'Delivered';
  if (/fail|reject|undeliver|expired|invalid|blocked|error/.test(t)) return 'Failed';
  if (/pend|queue|submit|sent|accepted|process|enroute/.test(t)) return 'Pending';
  return 'Unknown';
}

// Asks the SMS provider about messages that are not yet Delivered/Failed and
// writes the answer back to the log. Capped per call to stay inside the
// Apps Script time limit; call again to continue.
function refreshSmsDelivery(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var props = PropertiesService.getScriptProperties();
    var apiKey = props.getProperty('ARKESEL_API_KEY');
    var moolreKey = props.getProperty('MOOLRE_VAS_KEY');
    if (!apiKey && !moolreKey) return { success: false, error: 'SMS is not configured (missing API key).' };
    var sheet = _ss_().getSheetByName('COMMUNICATIONS_LOG');
    if (!sheet) return { success: true, checked: 0, remaining: 0 };
    _commLogEnsureDeliveryCols_(sheet);
    var data = sheet.getDataRange().getValues();
    var cutoff = Date.now() - 14 * 86400000;
    var todo = [];
    for (var i = data.length - 1; i >= 1; i--) {
      var r = data[i];
      if (r[1] !== 'SMS' || !r[9]) continue;
      if (new Date(r[0]).getTime() < cutoff) continue;
      var st = String(r[10] || '');
      if (st === 'Delivered' || st === 'Failed') continue;
      todo.push(i);
    }
    var batch = todo.slice(0, 40), checked = 0, unavailable = 0;
    var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    // Moolre rows (our own MLR- refs) are looked up together in one call;
    // everything else is an Arkesel message id.
    var moolreRows = batch.filter(function(i) { return String(data[i][9]).indexOf(MOOLRE_REF_PREFIX) === 0; });
    var arkRows = batch.filter(function(i) { return String(data[i][9]).indexOf(MOOLRE_REF_PREFIX) !== 0; });
    if (moolreRows.length) {
      var found = {}, lookupOk = false;
      if (moolreKey) {
        try {
          var mr = UrlFetchApp.fetch(MOOLRE_SMS_STATUS_URL, {
            method: 'post', contentType: 'application/json', muteHttpExceptions: true,
            headers: { 'X-API-VASKEY': moolreKey },
            payload: JSON.stringify({ type: 5, ref: moolreRows.map(function(i) { return String(data[i][9]); }) })
          });
          if (mr.getResponseCode() === 200) {
            var mj = null; try { mj = JSON.parse(mr.getContentText()); } catch (e) {}
            if (mj && Number(mj.status) === 1 && Array.isArray(mj.data)) {
              lookupOk = true;
              mj.data.forEach(function(d) { found[String(d.ref)] = Number(d.status); });
            }
          }
        } catch (e) {}
      }
      moolreRows.forEach(function(i) {
        if (!lookupOk) { unavailable++; return; }
        var code = found[String(data[i][9])];
        // 0 pending, 1 sent (no report yet), 2 delivered, 3 failed. A ref
        // missing from the answer is left Unknown.
        var status = code === 2 ? 'Delivered' : code === 3 ? 'Failed' : (code === 0 || code === 1) ? 'Pending' : 'Unknown';
        sheet.getRange(i + 1, 11, 1, 2).setValues([[status, now]]);
        checked++;
      });
    }
    arkRows.forEach(function(i) {
      if (!apiKey) { unavailable++; return; }
      var ref = String(data[i][9]);
      var status = 'Unknown';
      try {
        var resp = UrlFetchApp.fetch('https://sms.arkesel.com/api/v2/sms/' + encodeURIComponent(ref), {
          method: 'get', muteHttpExceptions: true, headers: { 'api-key': apiKey }
        });
        if (resp.getResponseCode() === 200) {
          var j = null; try { j = JSON.parse(resp.getContentText()); } catch (e) {}
          var d = j && (Array.isArray(j.data) ? j.data[0] : j.data);
          var raw = (d && (d.status || d.delivery_status || d.deliveryStatus)) || (j && (j.delivery_status || j.status));
          // 'success' alone only means the lookup worked, not that the phone got it.
          if (String(raw).toLowerCase() === 'success' && !(d && (d.status || d.delivery_status))) raw = '';
          status = _normaliseDelivery_(raw) || 'Unknown';
        } else { unavailable++; }
      } catch (e) { unavailable++; }
      sheet.getRange(i + 1, 11, 1, 2).setValues([[status, now]]);
      checked++;
    });
    return { success: true, checked: checked, remaining: Math.max(0, todo.length - batch.length), unavailable: unavailable };
  } catch (err) { return { success: false, error: err.message }; }
}

// Per-reason totals so a campaign (Bulk SMS, Default Interest Notice, ...) can
// be judged at a glance: how many went out, how many reached the phone.
function getSmsDeliveryReport(sessionToken, days) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    days = Math.max(1, Math.min(365, parseInt(days, 10) || 30));
    var cutoff = Date.now() - days * 86400000;
    var by = {}, tot = { sent: 0, delivered: 0, failed: 0, pending: 0, unknown: 0, noRef: 0, providerFailed: 0 };
    function bucket(k) { return by[k] || (by[k] = { reason: k, sent: 0, delivered: 0, failed: 0, pending: 0, unknown: 0, noRef: 0, providerFailed: 0, last: 0 }); }
    var sheet = _ss_().getSheetByName('COMMUNICATIONS_LOG');
    if (sheet) {
      sheet.getDataRange().getValues().forEach(function(r, i) {
        if (!i || r[1] !== 'SMS' || !r[0]) return;
        var ts = new Date(r[0]).getTime(); if (ts < cutoff) return;
        var b = bucket(String(r[7] || 'Other'));
        var st = String(r[10] || '');
        b.sent++; tot.sent++;
        if (ts > b.last) b.last = ts;
        if (!r[9]) { b.noRef++; tot.noRef++; }
        else if (st === 'Delivered') { b.delivered++; tot.delivered++; }
        else if (st === 'Failed') { b.failed++; tot.failed++; }
        else if (st === 'Unknown') { b.unknown++; tot.unknown++; }
        else { b.pending++; tot.pending++; }
      });
    }
    var fs = _ss_().getSheetByName('EMAIL_FAILURES');
    var failures = [];
    if (fs) {
      fs.getDataRange().getValues().forEach(function(r, i) {
        if (!i || !r[0]) return;
        var kind = String(r[1] || '');
        if (kind.indexOf('SMS') !== 0) return;
        var ts = new Date(r[0]).getTime(); if (ts < cutoff) return;
        var reason = kind.replace(/^SMS\s*[—-]\s*/, '') || 'Other';
        var b = bucket(reason); b.providerFailed++; tot.providerFailed++;
        if (ts > b.last) b.last = ts;
      });
    }
    var rows = Object.keys(by).map(function(k) {
      var b = by[k];
      b.last = b.last ? Utilities.formatDate(new Date(b.last), Session.getScriptTimeZone(), 'dd MMM yyyy') : '';
      return b;
    }).sort(function(a, b) { return (b.sent + b.providerFailed) - (a.sent + a.providerFailed); });
    return { success: true, days: days, totals: tot, rows: rows };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Communications log (Recent Sends) ───────────────────────────────────────
// Powers the Email & SMS tab's Recent Sends section. Returns the most
// recent sends (newest first) across both channels — filtering by channel
// happens client-side against this same payload, so switching the
// All/Email/SMS tabs doesn't need another round-trip.
function getRecentCommunications(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };

    var sheet = _ss_().getSheetByName('COMMUNICATIONS_LOG');
    if (!sheet) return { success: true, items: [] };
    var data = sheet.getDataRange().getValues();
    var items = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      items.push({
        timestamp:         Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm'),
        _sortKey:          new Date(row[0]).getTime(),
        channel:           row[1],
        recipientName:     (/^[\d\s+()-]{7,}$/.test(String(row[2] || '')) ? ((_recipientByPhone_(row[4] || row[2]) || {}).name || row[2]) : row[2]),
        recipientType:     row[3],
        recipientContact:  row[4],
        subject:           row[5],
        content:           row[6],
        context:           row[7],
        sentBy:            row[8],
        providerRef:       row[9] || '',
        delivery:          row[1] === 'SMS' ? (row[10] || (row[9] ? 'Sent' : '')) : '',
        deliveryChecked:   row[11] ? Utilities.formatDate(new Date(row[11]), Session.getScriptTimeZone(), 'dd MMM, HH:mm') : ''
      });
    }
    items.sort(function(a, b) { return b._sortKey - a._sortKey; });
    items.forEach(function(it) { delete it._sortKey; });
    return { success: true, items: items.slice(0, 300) };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// Records every successfully sent email/SMS — admin-triggered or automated —
// so the Email & SMS tab's Recent Sends section has a real history instead
// of nothing behind it. Failures stay in EMAIL_FAILURES; this is sends only.
function _logCommunication_(channel, recipientName, recipientType, recipientContact, subject, content, context, sentBy, providerRef) {
  try {
    var sheet = _ss_().getSheetByName('COMMUNICATIONS_LOG');
    if (!sheet) return;
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    _commLogEnsureDeliveryCols_(sheet);
    sheet.appendRow([
      timestamp, channel, recipientName || 'Unknown', recipientType || 'Unknown',
      recipientContact || '', subject || '', String(content || ''), context || '', sentBy || 'System',
      providerRef || '', providerRef ? 'Sent' : '', ''
    ]);
  } catch (e) {
    Logger.log('_logCommunication error: ' + e.message);
  }
}

// Resolves a name/type for the communications log from whatever the call site
// has: a member / non-member ID when given, otherwise the contact itself.
// Called by _sendSms() in AdminEmailService.gs - do not remove.
function _resolveRecipientForLog_(memberId, fallbackContact, nameOverride) {
  if (memberId) {
    var info = _getLoanContactInfo_(memberId);
    if (info && info.name) {
      return { name: info.name, type: String(memberId).indexOf('NM-') === 0 ? 'Non-Member' : 'Member' };
    }
  }
  if (nameOverride) return { name: nameOverride, type: 'Unknown' };
  var hit = _recipientByPhone_(fallbackContact);
  if (hit) return hit;
  return { name: fallbackContact || 'Unknown', type: 'Unknown' };
}

// Finds a member / non-member by phone (matches on the last 9 digits, so
// 024..., 24..., +23324... all hit). Used when a send has no usable ID.
var _PHONE_NAME_CACHE = null;
function _recipientByPhone_(phone) {
  var key = String(phone || '').replace(/\D/g, '').slice(-9);
  if (key.length < 9) return null;
  if (!_PHONE_NAME_CACHE) {
    var map = {};
    function add(sheetName, type, cols) {
      try {
        var sh = _ss_().getSheetByName(sheetName);
        if (!sh) return;
        var d = sh.getDataRange().getValues();
        for (var i = 1; i < d.length; i++) {
          var nm = String(d[i][1] || '').trim();
          if (!nm) continue;
          cols.forEach(function(c) {
            var k = String(d[i][c] || '').replace(/\D/g, '').slice(-9);
            if (k.length === 9 && !map[k]) map[k] = { name: nm, type: type };
          });
        }
      } catch (e) {}
    }
    add('MEMBERS', 'Member', [2, 16]);
    add('NON_MEMBERS', 'Non-Member', [2]);
    _PHONE_NAME_CACHE = map;
  }
  return _PHONE_NAME_CACHE[key] || null;
}

// ── Email failure tracking ───────────────────────────────────────────────────

function _logEmailFailure_(emailType, recipient, memberId, errorMessage) {
  try {
    var sheet = _ss_().getSheetByName('EMAIL_FAILURES');
    if (!sheet) return;
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([timestamp, emailType, recipient || '', memberId || '', String(errorMessage || '')]);
  } catch (e) {
    Logger.log('_logEmailFailure error: ' + e.message);
  }
}

function _getEmailFailureStatusData_() {
  try {
    var sheet = _ss_().getSheetByName('EMAIL_FAILURES');
    if (!sheet) return { success: true, count: 0, recent: [] };
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, count: 0, recent: [] };
    var sevenDaysAgo = new Date(Date.now() - 7 * 86400000);
    var recent = data.slice(1).filter(function(r) {
      var d = _safeDate_(r[0]);
      return d && d >= sevenDaysAgo;
    });
    return {
      success: true,
      count: recent.length,
      recent: recent.slice(-5).reverse().map(function(r) {
        return {
          timestamp: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'dd MMM HH:mm') : String(r[0]),
          emailType: r[1],
          recipient: r[2],
          error:     r[4]
        };
      })
    };
  } catch (err) {
    return { success: false, error: err.message, count: 0, recent: [] };
  }
}

// Detail list for the Email Center's "Failed Emails" panel, plus MailApp's
// remaining daily quota (100/day, shared across admins) — failures are
// usually quota exhaustion, not a per-email problem.
function getEmailFailures(sessionToken) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };

    var quotaRemaining = null;
    try { quotaRemaining = MailApp.getRemainingDailyQuota(); } catch (e) {}

    var sheet = _ss_().getSheetByName('EMAIL_FAILURES');
    if (!sheet) return { success: true, failures: [], quotaRemaining: quotaRemaining };
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, failures: [], quotaRemaining: quotaRemaining };

    var failures = data.slice(1).reverse().slice(0, 50).map(function(r) {
      return {
        timestamp: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm') : String(r[0]),
        emailType: r[1],
        recipient: r[2],
        memberId:  r[3],
        error:     r[4]
      };
    });
    return { success: true, failures: failures, quotaRemaining: quotaRemaining };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── PIN verification ─────────────────────────────────────────────────────────

var _PIN_LOCKOUT_MAX_ATTEMPTS     = 5;
var _PIN_LOCKOUT_WINDOW_SECONDS   = 15 * 60;
var _PIN_LOCKOUT_DURATION_SECONDS = 15 * 60;

function _pinCacheKey_(pin) {
  var sum = 0;
  var s = String(pin);
  for (var i = 0; i < s.length; i++) sum = (sum * 31 + s.charCodeAt(i)) >>> 0;
  return 'PIN_ATTEMPTS_' + sum;
}

function _checkPinLockout_(pin) {
  var cache = CacheService.getScriptCache();
  var key = _pinCacheKey_(pin);
  var raw = cache.get(key);
  if (!raw) return { locked: false };
  var state;
  try { state = JSON.parse(raw); } catch (e) { return { locked: false }; }
  if (state.lockedUntil && Date.now() < state.lockedUntil) {
    var remainingSec = Math.ceil((state.lockedUntil - Date.now()) / 1000);
    return { locked: true, remainingSeconds: remainingSec };
  }
  return { locked: false, attempts: state.attempts || 0 };
}

function _recordPinFailure_(pin) {
  var cache = CacheService.getScriptCache();
  var key = _pinCacheKey_(pin);
  var raw = cache.get(key);
  var state = { attempts: 0, lockedUntil: 0 };
  if (raw) {
    try { state = JSON.parse(raw); } catch (e) {}
  }
  state.attempts = (state.attempts || 0) + 1;
  if (state.attempts >= _PIN_LOCKOUT_MAX_ATTEMPTS) {
    state.lockedUntil = Date.now() + (_PIN_LOCKOUT_DURATION_SECONDS * 1000);
  }
  cache.put(key, JSON.stringify(state), _PIN_LOCKOUT_WINDOW_SECONDS);
}

function _clearPinFailures_(pin) {
  CacheService.getScriptCache().remove(_pinCacheKey_(pin));
}

// ── Admin permissions ─────────────────────────────────────────────────────
// 8 independently toggleable task permissions (replaces the old Full/
// Restricted role), stored as checkboxes in ADMINS columns E–L. Every
// admin can still do routine data entry regardless — see _requireAdminSession().
var ADMIN_PERMISSIONS = ['MEMBERS', 'LOANS', 'CONTRIBUTIONS', 'PENALTIES', 'CASHOUTS', 'COMMUNICATIONS', 'ADMIN_MANAGEMENT', 'DATA_EXPORT',
                         'ATTENDANCE', 'DIVIDENDS', 'BULK_ENTRY', 'UNDO', 'REPORTS', 'EXPENSES'];
// Newer permissions. Until an admin's permissions are re-saved, a blank cell
// inherits from the older permission it grew out of, so nobody loses access
// they already had when these were added.
var _PERM_PARENT = { ATTENDANCE: 'PENALTIES', DIVIDENDS: 'CASHOUTS', BULK_ENTRY: 'CONTRIBUTIONS', UNDO: 'CONTRIBUTIONS', REPORTS: 'MEMBERS', EXPENSES: 'CASHOUTS' };
var ADMIN_PERMISSION_LABELS = {
  MEMBERS:          'Members (add/edit, correct balances, clear lockouts, decide applications)',
  LOANS:            'Loans (issue/void, void repayments, decide applications, apply overdue penalties)',
  CONTRIBUTIONS:    'Contributions (void)',
  PENALTIES:        'Penalties (waive/void)',
  CASHOUTS:         'Cashouts (run, mark distributed)',
  COMMUNICATIONS:   'Communications (bulk/custom email or SMS)',
  ADMIN_MANAGEMENT: 'Admin Management (add/deactivate admins, change permissions, reset PINs)',
  DATA_EXPORT:      'Data Export (CSV export, full backup)',
  ATTENDANCE:       'Attendance (record meetings, apply absence penalties)',
  DIVIDENDS:        'Dividends (record and void payouts)',
  BULK_ENTRY:       'Bulk entry (record many contributions at once)',
  UNDO:             'Undo (reverse your own recent entries)',
  REPORTS:          'Reports (monthly summary, member activity trail)',
  EXPENSES:         'Expenses (record and void group expenses)'
};
var ADMIN_PERMISSIONS_COL_START = 5; // column E

function _allPermissionsTrue_() {
  var p = {}; ADMIN_PERMISSIONS.forEach(function(k){ p[k] = true; }); return p;
}
function _allPermissionsFalse_() {
  var p = {}; ADMIN_PERMISSIONS.forEach(function(k){ p[k] = false; }); return p;
}
// Normalizes any permissions-ish input (object, array of checked keys, or
// nothing) into a clean {KEY: true/false, ...} object covering all 8 keys.
function _normalizePermissions_(input) {
  var p = _allPermissionsFalse_();
  if (!input) return p;
  if (Array.isArray(input)) {
    input.forEach(function(k){ if (ADMIN_PERMISSIONS.indexOf(k) !== -1) p[k] = true; });
  } else if (typeof input === 'object') {
    ADMIN_PERMISSIONS.forEach(function(k){ p[k] = !!input[k]; });
  }
  return p;
}

function verifyAdminPin(pin) {
  try {
    if (!SPREADSHEET_ID || SPREADSHEET_ID === 'YOUR_NEW_SPREADSHEET_ID') {
      return { success: false, error: 'SPREADSHEET_ID has not been set in AdminPortal.gs.' };
    }
    var pinTrimmed = String(pin).trim();
    if (!pinTrimmed) return { success: false };

    if (!/^\d{4,8}$/.test(pinTrimmed)) {
      _recordGlobalPinFailure_();
      return { success: false };
    }

    var globalLock = _checkGlobalPinLockout_();
    if (globalLock.locked) {
      var gMins = Math.ceil(globalLock.remainingSeconds / 60);
      return { success: false, lockedOut: true,
        error: 'Too many failed login attempts across the dashboard. Login is frozen for about ' + gMins + ' minute' + (gMins > 1 ? 's' : '') + '. If this wasn\'t you, tell an admin - someone may be guessing PINs.' };
    }

    var lockState = _checkPinLockout_(pinTrimmed);
    if (lockState.locked) {
      var mins = Math.ceil(lockState.remainingSeconds / 60);
      return { success: false, error: 'Too many failed attempts for this PIN. Try again in about ' + mins + ' minute' + (mins > 1 ? 's' : '') + '.', lockedOut: true };
    }

    var match = _findAdminByPin_(pinTrimmed);
    if (match) {
      if (match.status && String(match.status).trim().toLowerCase() === 'inactive') {
        return { success: false, error: 'This admin account has been deactivated. Contact another admin.' };
      }
      _clearPinFailures_(pinTrimmed);
      if (match.phone && String(match.phone).replace(/\D/g, '').length >= 9) {
        return _startAdminCodeChallenge_(match);
      }
      _clearGlobalPinFailures_();
      var token1 = _createAdminSession_(match.name, match.permissions);
      _logAction_('ADMIN_LOGIN', match.name + ' signed in (PIN only - no phone on file for a sign-in code)', match.name);
      return { success: true, adminName: match.name, adminPermissions: match.permissions, sessionToken: token1, noPhone: true };
    }

    if (!_ss_().getSheetByName('ADMINS')) {
      var storedPin = _getSetting_('Admin PIN');
      if (storedPin === null || storedPin === undefined || storedPin === '') {
        return { success: false, error: 'Admin PIN not found in SETTINGS sheet.' };
      }
      var ok = _pinMatches_(pinTrimmed, storedPin).ok;
      if (ok) {
        _clearPinFailures_(pinTrimmed);
        _clearGlobalPinFailures_();
        var token2 = _createAdminSession_('Admin', _allPermissionsTrue_());
        return { success: true, adminName: 'Admin', adminPermissions: _allPermissionsTrue_(), sessionToken: token2 };
      }
      _recordPinFailure_(pinTrimmed);
      _recordGlobalPinFailure_();
      return { success: false };
    }

    _recordPinFailure_(pinTrimmed);
    _recordGlobalPinFailure_();
    return { success: false };
  } catch (err) {
    return { success: false, error: 'Login failed: ' + err.message };
  }
}

function _findAdminByPin_(pin) {
  var sheet = _ss_().getSheetByName('ADMINS');
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  var cand = _pinCandidates_(pin); // hash once, compare many
  for (var i = 1; i < data.length; i++) {
    var rowPin = String(data[i][1]).trim();
    if (!rowPin) continue;
    var m = _pinMatches_(pin, rowPin, cand);
    if (!m.ok) continue;
    if (m.needsUpgrade) {
      // Transparently re-hash the legacy bare-SHA256 value into the peppered
      // format now that we know the plaintext is correct.
      try { sheet.getRange(i + 1, 2).setValue(_hashPinV2_(pin)); }
      catch (e) { Logger.log('PIN hash upgrade failed for row ' + (i + 1) + ': ' + e.message); }
    }
    var pc = _adminPhoneCol_(sheet, false);
    return { name: String(data[i][0]).trim() || 'Admin', status: data[i][2], permissions: _readAdminPermissionsFromRow_(data[i]),
             row: i + 1, phone: pc ? String(data[i][pc - 1] || '').trim() : '' };
  }
  return null;
}

// ADMINS "Phone" column (found by header; added after the last column when
// create is true). Returns the 1-based column, or 0 when absent.
function _adminPhoneCol_(sheet, create) {
  var lastCol = sheet.getLastColumn();
  var head = sheet.getRange(1, 1, 1, Math.max(1, lastCol)).getValues()[0];
  for (var c = 0; c < head.length; c++) if (String(head[c]).trim().toLowerCase() === 'phone') return c + 1;
  if (!create) return 0;
  sheet.getRange(1, lastCol + 1).setValue('Phone').setFontWeight('bold');
  return lastCol + 1;
}

// ── Admin sign-in code (second step) ──────────────────────────────────────
// An admin with a phone on file must also enter a 6-digit code sent by SMS,
// so a guessed or leaked PIN alone no longer opens the dashboard. Codes live
// 10 minutes, allow 5 tries and 3 sends, and are stored only as a hash.
var ADMIN_CODE_TTL_SECONDS = 600;

function _adminCodeHash_(challenge, code) {
  return _hexDigest_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, challenge + ':' + String(code).trim() + ':' + _pinPepper_()));
}

function _newAdminCode_() {
  var hex = Utilities.getUuid().replace(/-/g, '');
  return String(parseInt(hex.slice(0, 12), 16) % 1000000).padStart(6, '0');
}

function _startAdminCodeChallenge_(match) {
  var challenge = Utilities.getUuid().replace(/-/g, '');
  var code = _newAdminCode_();
  var rec = { hash: _adminCodeHash_(challenge, code), name: match.name, permissions: match.permissions,
              phone: match.phone, tries: 0, sends: 1 };
  CacheService.getScriptCache().put('ADMCODE_' + challenge, JSON.stringify(rec), ADMIN_CODE_TTL_SECONDS);
  _sendSms_(match.phone, sms_adminLoginCode_({ code: code }), 'Admin Sign-in Code', '', match.name, match.name, sms_adminLoginCode_({ code: '••••••' }));
  var digits = String(match.phone).replace(/\D/g, '');
  return { success: false, codeRequired: true, challenge: challenge, phoneHint: '•••' + digits.slice(-3) };
}

function verifyAdminLoginCode(challenge, code) {
  try {
    challenge = String(challenge || '').replace(/[^a-f0-9]/gi, '');
    if (!challenge) return { success: false, error: 'This sign-in has expired. Enter your PIN again.', restart: true };
    var cache = CacheService.getScriptCache(), key = 'ADMCODE_' + challenge;
    var raw = cache.get(key);
    if (!raw) return { success: false, error: 'This code has expired. Enter your PIN again.', restart: true };
    var rec = JSON.parse(raw);
    if (rec.tries >= 5) { cache.remove(key); return { success: false, error: 'Too many wrong codes. Enter your PIN again.', restart: true }; }
    if (!/^\d{6}$/.test(String(code || '').trim()) || !_safeEquals_(_adminCodeHash_(challenge, code), rec.hash)) {
      rec.tries++;
      cache.put(key, JSON.stringify(rec), ADMIN_CODE_TTL_SECONDS);
      _recordGlobalPinFailure_();
      return { success: false, error: 'That code is not right. ' + (5 - rec.tries) + ' tries left.' };
    }
    cache.remove(key);
    var token = _createAdminSession_(rec.name, rec.permissions);
    _logAction_('ADMIN_LOGIN', rec.name + ' signed in (PIN + SMS code)', rec.name);
    return { success: true, adminName: rec.name, adminPermissions: rec.permissions, sessionToken: token };
  } catch (err) { return { success: false, error: err.message }; }
}

function resendAdminLoginCode(challenge) {
  try {
    challenge = String(challenge || '').replace(/[^a-f0-9]/gi, '');
    var cache = CacheService.getScriptCache(), key = 'ADMCODE_' + challenge;
    var raw = challenge && cache.get(key);
    if (!raw) return { success: false, error: 'This sign-in has expired. Enter your PIN again.', restart: true };
    var rec = JSON.parse(raw);
    if (rec.sends >= 3) return { success: false, error: 'Code already sent 3 times. Enter your PIN again to restart.' };
    var code = _newAdminCode_();
    rec.hash = _adminCodeHash_(challenge, code); rec.sends++; rec.tries = 0;
    cache.put(key, JSON.stringify(rec), ADMIN_CODE_TTL_SECONDS);
    _sendSms_(rec.phone, sms_adminLoginCode_({ code: code }), 'Admin Sign-in Code (resent)', '', rec.name, rec.name, sms_adminLoginCode_({ code: '••••••' }));
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

function setAdminPhone(sessionToken, row, phone) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    var digits = String(phone || '').replace(/\D/g, '');
    if (digits && digits.length < 9) return { success: false, error: 'Enter a full phone number, e.g. 0241234567.' };
    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: false, error: 'ADMINS sheet not found.' };
    row = parseInt(row, 10);
    var name = sheet.getRange(row, 1).getValue();
    if (!name) return { success: false, error: 'Admin not found.' };
    var col = _adminPhoneCol_(sheet, true);
    sheet.getRange(row, col).setNumberFormat('@').setValue(String(phone || '').trim());
    _logAction_('ADMIN_PHONE_SET', name + (digits ? ' — sign-in codes on' : ' — sign-in codes off'), _admin.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// Reads permission columns E–L; falls back to the legacy Role column (D)
// for unmigrated rows ('Full'/blank → all on, 'Restricted' → all off).
function _readAdminPermissionsFromRow_(row) {
  var hasAnyPermValue = false;
  for (var i = 0; i < ADMIN_PERMISSIONS.length; i++) {
    var v = row[ADMIN_PERMISSIONS_COL_START - 1 + i];
    if (v === true || v === false) { hasAnyPermValue = true; break; }
  }
  if (!hasAnyPermValue) {
    // Legacy migration path only. A row with an explicit 'Full' role keeps
    // full access; anything else (including a completely blank row that was
    // hand-added straight into the sheet) gets NOTHING. Previously a blank
    // row silently received all 8 permissions.
    var legacyRole = String(row[3] || '').trim();
    if (legacyRole === 'Full') return _allPermissionsTrue_();
    if (legacyRole !== 'Restricted') {
      Logger.log('_readAdminPermissionsFromRow: row has no permission checkboxes and no legacy role - defaulting to no permissions.');
    }
    return _allPermissionsFalse_();
  }
  var p = {};
  ADMIN_PERMISSIONS.forEach(function(key, i) {
    p[key] = row[ADMIN_PERMISSIONS_COL_START - 1 + i] === true;
  });
  Object.keys(_PERM_PARENT).forEach(function(k) {
    var v = row[ADMIN_PERMISSIONS_COL_START - 1 + ADMIN_PERMISSIONS.indexOf(k)];
    if (v !== true && v !== false) p[k] = !!p[_PERM_PARENT[k]];
  });
  return p;
}

// The ADMINS sheet may only have columns up to L; make room for newer permissions.
function _ensureAdminColumns_(sheet) {
  var need = ADMIN_PERMISSIONS_COL_START + ADMIN_PERMISSIONS.length - 1;
  if (sheet.getMaxColumns() < need) sheet.insertColumnsAfter(sheet.getMaxColumns(), need - sheet.getMaxColumns());
  try {
    var hdr = sheet.getRange(1, ADMIN_PERMISSIONS_COL_START, 1, ADMIN_PERMISSIONS.length).getValues()[0];
    var changed = false;
    for (var i = 0; i < hdr.length; i++) if (!hdr[i]) { hdr[i] = ADMIN_PERMISSIONS[i]; changed = true; }
    if (changed) sheet.getRange(1, ADMIN_PERMISSIONS_COL_START, 1, ADMIN_PERMISSIONS.length).setValues([hdr]);
  } catch (e) {}
}
