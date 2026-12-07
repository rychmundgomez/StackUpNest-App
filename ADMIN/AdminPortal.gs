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
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!ss) throw new Error('Could not open spreadsheet "' + SPREADSHEET_ID + '".');
  return ss;
}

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
    var apiKey = PropertiesService.getScriptProperties().getProperty('ARKESEL_API_KEY');
    if (!apiKey) return { success: false, error: 'SMS is not configured (missing API key).' };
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
    batch.forEach(function(i) {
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

// ── Admin sessions ────────────────────────────────────────────────────────
// Per-login session tokens, not one shared "current admin" cache key (which
// let concurrent logins overwrite each other's identity). The client passes
// its token to every sensitive function via _requireAdminSession().
//
// Storage: PropertiesService, not CacheService. CacheService writes were
// silently not persisting in this deployment (put() didn't throw, but a
// read-back right after found nothing) — every login "succeeded" and then
// died on the very next call. PropertiesService is a separate service with
// strong read-after-write consistency; it has no built-in TTL, so expiry is
// tracked manually via an `exp` timestamp on each stored session.
var _ADMIN_SESSION_TTL_SECONDS = 21600; // 6 hours, unchanged

function _adminSessionProps_() {
  return _SP; // reuse the script's existing PropertiesService handle
}

function _createAdminSession_(adminName, permissions) {
  var name  = String(adminName || '').trim() || 'Admin (unspecified)';
  var perms = _normalizePermissions_(permissions);
  var token = Utilities.getUuid();
  var key = 'ADMIN_SESSION_' + token;
  var props = _adminSessionProps_();
  var payload = JSON.stringify({ name: name, permissions: perms, exp: Date.now() + (_ADMIN_SESSION_TTL_SECONDS * 1000) });
  props.setProperty(key, payload);
  // Read-back guard, same reasoning as before — cheap insurance against any
  // storage layer silently not persisting a write.
  if (props.getProperty(key) !== payload) {
    throw new Error('Could not start a session (storage unavailable). Please try again in a moment.');
  }
  _cleanupExpiredAdminSessions_(props);
  return token;
}

// PropertiesService has no auto-expiry, so stale session entries would
// otherwise accumulate forever. Runs opportunistically on every new login
// rather than on a timer — logins are infrequent enough that this is cheap,
// and it means no separate trigger to maintain.
function _cleanupExpiredAdminSessions_(props) {
  try {
    var all = props.getProperties();
    var now = Date.now();
    for (var key in all) {
      if (key.indexOf('ADMIN_SESSION_') !== 0) continue;
      try {
        var s = JSON.parse(all[key]);
        if (!s.exp || now > s.exp) props.deleteProperty(key);
      } catch (e) {
        props.deleteProperty(key); // unparseable — not a valid session, drop it
      }
    }
  } catch (e) {
    Logger.log('_cleanupExpiredAdminSessions: ' + e.message);
  }
}

// Returns { name, permissions } for a valid session, or null — callers
// should return { success:false, sessionExpired:true } on null.
function _requireAdminSession_(sessionToken) {
  if (!sessionToken) return null;
  try {
    var key = 'ADMIN_SESSION_' + sessionToken;
    var props = _adminSessionProps_();
    var raw = props.getProperty(key);
    if (!raw) return null;
    var session;
    try {
      session = JSON.parse(raw);
    } catch (e) {
      // FAIL CLOSED: an unparseable session entry is not a valid session.
      Logger.log('_requireAdminSession: unparseable session payload - rejecting.');
      return null;
    }
    if (!session || typeof session !== 'object' || !session.name) return null;
    if (session.exp && Date.now() > session.exp) {
      props.deleteProperty(key);
      return null;
    }
    if (!session.permissions) {
      // Old-format entries mid-deploy: honour an explicit legacy role,
      // otherwise grant nothing.
      session.permissions = (session.role === 'Full') ? _allPermissionsTrue_() : _allPermissionsFalse_();
    }
    // Sliding expiry — an active admin's session stays alive.
    session.exp = Date.now() + (_ADMIN_SESSION_TTL_SECONDS * 1000);
    props.setProperty(key, JSON.stringify(session));
    return session;
  } catch (e) {
    return null;
  }
}

// Like _requireAdminSession() but also requires one permission. Returns
// 'FORBIDDEN' if logged in but lacking it, null if not logged in at all.
function _requirePermission_(sessionToken, permKey) {
  var session = _requireAdminSession_(sessionToken);
  if (!session) return null;
  var has = session.permissions ? session.permissions[permKey] : false;
  if (has === undefined && session.permissions && _PERM_PARENT[permKey]) has = session.permissions[_PERM_PARENT[permKey]];
  if (!has) return 'FORBIDDEN';
  if (session.permissions && session.permissions[permKey] === undefined) session.permissions[permKey] = true;
  return session;
}
function _forbiddenMsg_(permKey) {
  return 'You don\'t have permission to do this — it needs the "' + (ADMIN_PERMISSION_LABELS[permKey] || permKey) + '" permission. Ask an admin with Admin Management access to grant it.';
}

function endAdminSession(sessionToken) {
  try {
    if (sessionToken) _adminSessionProps_().deleteProperty('ADMIN_SESSION_' + sessionToken);
  } catch (e) {}
  return { success: true };
}

// Fallback identity for scheduled/automated code with no admin session.
// Interactive functions should use _requireAdminSession() instead.
function _getCurrentAdminName_() {
  try {
    var email = Session.getActiveUser().getEmail();
    if (email) return email;
  } catch (e) {}
  return 'System';
}

// ── Dashboard data ───────────────────────────────────────────────────────────

// ── Dashboard caching ─────────────────────────────────────────────────────
// getAdminData() is cached briefly since it's called on every load/tab
// switch/refresh. Filtered views aren't cached (arbitrary date ranges,
// rarely reused). Cache is invalidated on every write.
var DASHBOARD_CACHE_KEY = 'ADMIN_DASHBOARD_DATA_V2'; // V2: payload shape changed
var DASHBOARD_CACHE_SECONDS = 45;
// How many recent ledger rows the dashboard ships to the client. Raised from a
// hard-coded 20 so the table pager and in-page search actually cover a useful
// window; the Export tab remains the route to complete history.
var DASHBOARD_ROW_CAP = 400;

function getAdminData(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };

  try {
    var cached = _bigCacheGet_(DASHBOARD_CACHE_KEY);
    if (cached) {
      var parsed = JSON.parse(cached);
      parsed._cached = true; // harmless debug marker, not used by the frontend
      return parsed;
    }
  } catch (e) {
    Logger.log('Dashboard cache read failed, falling back to live data: ' + e.message);
  }

  var data = _buildDashboardData_(null, null);

  try {
    if (data.success) {
      // CacheService caps a single value at 100KB, and once the group grew past
      // that the old code silently stopped caching, so every dashboard load
      // re-read all six sheets. The payload is now gzipped and split across
      // several keys, so caching keeps working as the data grows.
      _bigCachePut_(DASHBOARD_CACHE_KEY, JSON.stringify(data), DASHBOARD_CACHE_SECONDS);
    }
  } catch (e) {
    Logger.log('Dashboard cache write failed (non-fatal): ' + e.message);
  }

  return data;
}

function _invalidateDashboardCache_() {
  try { _bigCacheRemove_(DASHBOARD_CACHE_KEY); } catch (e) {}
}

// ── Large-value cache: gzip + base64, split into <=90KB chunks ────────────────
var _BIG_CACHE_CHUNK = 90000;
function _bigCachePut_(key, str, seconds) {
  var cache = CacheService.getScriptCache();
  var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(str, 'application/json', 'd.json')).getBytes());
  var n = Math.ceil(b64.length / _BIG_CACHE_CHUNK);
  if (n > 40) return; // absurdly large: don't cache
  var obj = {};
  for (var i = 0; i < n; i++) obj[key + '_' + i] = b64.substr(i * _BIG_CACHE_CHUNK, _BIG_CACHE_CHUNK);
  obj[key + '_n'] = String(n);
  cache.putAll(obj, seconds);
}
function _bigCacheGet_(key) {
  var cache = CacheService.getScriptCache();
  var n = parseInt(cache.get(key + '_n'), 10);
  if (!(n > 0)) return null;
  var keys = [];
  for (var i = 0; i < n; i++) keys.push(key + '_' + i);
  var got = cache.getAll(keys), b64 = '';
  for (var j = 0; j < n; j++) {
    var part = got[key + '_' + j];
    if (part == null) return null; // a chunk expired: treat as a miss
    b64 += part;
  }
  return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip', 'd.gz')).getDataAsString();
}
function _bigCacheRemove_(key) {
  var cache = CacheService.getScriptCache();
  var n = parseInt(cache.get(key + '_n'), 10) || 40;
  var keys = [key + '_n'];
  for (var i = 0; i < n; i++) keys.push(key + '_' + i);
  cache.removeAll(keys);
}

function _buildDashboardData_(fromDate, toDate) {
  try {
    var now   = new Date();
    var year  = now.getFullYear();
    var month = now.getMonth();

    var members      = _getSheet_('MEMBERS').getDataRange().getValues().slice(1);
    var contributions= _getSheet_('CONTRIBUTIONS').getDataRange().getValues().slice(1);
    var loans        = _getSheet_('LOANS').getDataRange().getValues().slice(1);
    var repayments   = _getSheet_('REPAYMENTS').getDataRange().getValues().slice(1);
    var penalties    = _getSheet_('PENALTIES').getDataRange().getValues().slice(1);
    var applications = _getSheet_('LOAN APPLICATIONS').getDataRange().getValues().slice(1);

    var activeContributions = contributions.filter(function(r){ return r[8] !== true && r[8] !== 'TRUE'; });
    var activeRepayments    = repayments.filter(function(r){ return r[8] !== true && r[8] !== 'TRUE'; });
    var activePenalties     = penalties.filter(function(r){ return r[6] !== 'Voided'; });
    var activeLoansAll      = loans.filter(function(r){ return r[11] !== 'Voided'; });

    function inRange(dateVal) {
      if (!fromDate && !toDate) return true;
      var d = _safeDate_(dateVal);
      if (!d) return false;
      if (fromDate && d < fromDate) return false;
      if (toDate) {
        var end = new Date(toDate); end.setHours(23,59,59);
        if (d > end) return false;
      }
      return true;
    }

    // Was keyed on `fromDate` alone, so a To-date-only range was accepted by the
    // UI and then silently ignored by the server.
    var hasRange = !!(fromDate || toDate);
    var filteredContribs  = hasRange ? activeContributions.filter(function(r){ return inRange(r[1]); }) : activeContributions;
    var filteredLoans     = hasRange ? activeLoansAll.filter(function(r){ return inRange(r[1]); }) : activeLoansAll;
    var filteredRepay     = hasRange ? activeRepayments.filter(function(r){ return inRange(r[1]); }) : activeRepayments;
    var filteredPenalties = hasRange ? activePenalties.filter(function(r){ return inRange(r[1]); }) : activePenalties;

    var activeMembers   = members.filter(function(r){ return r[8]==='Active'; }).length;
    var inactiveMembers = members.filter(function(r){ return r[8]!=='Active'; }).length;

    var yearContribs  = activeContributions.filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear()===year; });
    var monthContribs = activeContributions.filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear()===year&&d.getMonth()===month; });

    function sum(arr, col) { return arr.reduce(function(s,r){ return s+(parseFloat(r[col])||0); },0); }

    var totalSavingsYear = hasRange ? sum(filteredContribs, 4) : sum(yearContribs, 4);
    var thisMonth        = sum(monthContribs, 4);
    // All-time savings. netPosition previously subtracted ALL-TIME outstanding
    // principal from THIS-CALENDAR-YEAR contributions, so the headline "Overall
    // Financial Health" figure reset every 1 January and then read deeply
    // negative for the rest of the year. Net position must compare like with
    // like, so it now uses the all-time figure.
    var totalSavingsAllTime = sum(activeContributions, 4);

    var activeLoans      = activeLoansAll.filter(function(r){ return r[11]==='Active'||r[11]==='Partial'||r[11]==='Overdue'; });
    var loansOutstanding = sum(activeLoans, 9);
    var totalLoansIssued = sum(hasRange ? filteredLoans : activeLoansAll, 4);
    var interestCollected= activeLoansAll.filter(function(r){ return r[11]==='Paid'; }).reduce(function(s,r){ return s+(parseFloat(r[6])||0); },0);
    // Principal still unrecovered on active loans (repayments applied to
    // principal first) — used for Net Position / Financial Health instead
    // of loansOutstanding, which is principal + full interest and would
    // otherwise treat interest nobody has paid yet as cash already gone
    // from the pool, on top of the interest already excluded from
    // interestCollected until a loan is fully Paid off. loansOutstanding
    // itself (the card showing what members actually owe) is unaffected.
    var principalOutstanding = activeLoans.reduce(function(s, r) {
      var principal = parseFloat(r[4]) || 0;
      var amountRepaid = parseFloat(r[8]) || 0;
      return s + Math.max(0, principal - amountRepaid);
    }, 0);
    // How much has actually come back into the pool so far on loans that
    // are still outstanding — the flip side of "Loans Outstanding" (which
    // shows what's still owed): this shows what's already been repaid on
    // that same set of loans, for a direct read on real repayment progress.
    var actualOutstandingCollected = sum(activeLoans, 8);

    var penaltiesIssued      = sum(hasRange ? filteredPenalties : activePenalties, 5);
    var penaltiesPaid        = sum((hasRange?filteredPenalties:activePenalties).filter(function(r){ return r[6]==='Paid'; }), 5);
    var penaltiesOutstanding = sum(activePenalties.filter(function(r){ return r[6]==='Unpaid'; }), 5);
    // 'Waived' penalties were counted in Issued but in neither Paid nor
    // Outstanding, so the three cards never added up. Report waived explicitly.
    var penaltiesWaived = sum((hasRange?filteredPenalties:activePenalties).filter(function(r){ return r[6]==='Waived'; }), 5);

    var monthlyChart = [];
    for (var m = 0; m < 12; m++) {
      var mo = activeContributions.filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear()===year&&d.getMonth()===m; });
      monthlyChart.push(sum(mo, 4));
    }

    var monthlyTarget = members
      .filter(function(r){ return r[8]==='Active'; })
      .reduce(function(s,r){ return s + (parseFloat(r[9]) || 0); }, 0);

    var prevMonthDate = new Date(year, month - 1, 1);
    var prevMonth      = prevMonthDate.getMonth();
    var prevMonthYear  = prevMonthDate.getFullYear();
    var prevMonthContribs = activeContributions.filter(function(r) {
      var d = _safeDate_(r[1]);
      return d && d.getFullYear() === prevMonthYear && d.getMonth() === prevMonth;
    });
    var thisMonthLastPeriod = sum(prevMonthContribs, 4);

    var prevYearContribs = activeContributions.filter(function(r) {
      var d = _safeDate_(r[1]);
      return d && d.getFullYear() === (year - 1);
    });
    var totalSavingsYearLastPeriod = sum(prevYearContribs, 4);

    var thirtyDaysAgo = new Date(now.getTime() - 30 * 86400000);
    thirtyDaysAgo.setHours(23, 59, 59, 999);

    var repaidByLoanAsOf30 = {};
    activeRepayments.forEach(function(r) {
      var loanId = r[2];
      var repayDate = _safeDate_(r[1]);
      if (repayDate && repayDate <= thirtyDaysAgo) {
        repaidByLoanAsOf30[loanId] = (repaidByLoanAsOf30[loanId] || 0) + (parseFloat(r[5]) || 0);
      }
    });

    var loansOutstanding30dAgo = 0;
    activeLoansAll.forEach(function(l) {
      var loanId         = l[0];
      var dateIssued      = _safeDate_(l[1]);
      var totalRepayable = parseFloat(l[7]) || 0;
      if (!dateIssued || dateIssued > thirtyDaysAgo) return;
      var repaidAsOf30 = repaidByLoanAsOf30[loanId] || 0;
      var balanceAsOf30 = totalRepayable - repaidAsOf30;
      if (balanceAsOf30 > 0) {
        loansOutstanding30dAgo += balanceAsOf30;
      }
    });
    loansOutstanding30dAgo = Math.round(loansOutstanding30dAgo * 100) / 100;

    var sparklineDays = 14;
    var savingsSparkline = [];
    for (var d2 = sparklineDays - 1; d2 >= 0; d2--) {
      var dayDate = new Date(now.getTime() - d2 * 86400000);
      dayDate.setHours(23,59,59,999);
      var cumulative = activeContributions
        .filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear() === dayDate.getFullYear() && d <= dayDate; })
        .reduce(function(s,r){ return s + (parseFloat(r[4])||0); }, 0);
      savingsSparkline.push(Math.round(cumulative));
    }

    var paidLoanKeys = {};
    activeLoansAll.forEach(function(l){
      if (l[11]==='Paid') {
        paidLoanKeys[String(l[2]) + '_' + parseFloat(l[4]).toFixed(2)] = true;
      }
    });

    var emailStatus = _getEmailFailureStatusData_();

    var totalCollected = interestCollected + penaltiesPaid;
    // Money that has left the pool for good: distributed cashouts, dividends
    // and group expenses. Without this the position still counted savings
    // already paid back to members.
    var paidOut = 0;
    _optSheetData_('CASHOUTS').forEach(function(r, i) { if (i && String(r[9]) === 'Distributed') paidOut += Math.max(0, parseFloat(r[8]) || 0); });
    _optSheetData_('DIVIDENDS').forEach(function(r, i) { if (i && r[0] && !_isVoidFlag_(r[9])) paidOut += parseFloat(r[4]) || 0; });
    _optSheetData_('EXPENSES').forEach(function(r, i) { if (i && r[0] && !_isVoidFlag_(r[10])) paidOut += parseFloat(r[4]) || 0; });
    // Matches the card: savings + revenue - principal out - money paid out.
    var netPosition   = totalSavingsAllTime + totalCollected - principalOutstanding - paidOut;

    var _contribSet  = hasRange ? filteredContribs  : activeContributions;
    var _repaySet    = hasRange ? filteredRepay     : activeRepayments;
    var _penaltySet  = hasRange ? filteredPenalties : activePenalties;
    var _loanSet     = activeLoansAll.filter(function(r){ return r[11]!=='Paid'; });

    return {
      success:              true,
      isFiltered:           hasRange,
      activeMembers:        activeMembers,
      inactiveMembers:      inactiveMembers,
      totalSavingsYear:     totalSavingsYear,
      totalSavingsAllTime:  Math.round(totalSavingsAllTime * 100) / 100,
      thisMonth:            thisMonth,
      monthlyTarget:        monthlyTarget,
      loansOutstanding:     loansOutstanding,
      principalOutstanding: principalOutstanding,
      actualOutstandingCollected: actualOutstandingCollected,
      totalLoansIssued:     totalLoansIssued,
      interestCollected:    interestCollected,
      penaltiesIssued:      penaltiesIssued,
      penaltiesPaid:        penaltiesPaid,
      penaltiesWaived:      Math.round(penaltiesWaived * 100) / 100,
      penaltiesOutstanding: penaltiesOutstanding,
      monthlyChart:         monthlyChart,
      thisMonthLastPeriod:        thisMonthLastPeriod,
      totalSavingsYearLastPeriod: totalSavingsYearLastPeriod,
      loansOutstanding30dAgo:     loansOutstanding30dAgo,
      savingsSparkline:           savingsSparkline,
      emailFailureCount:    emailStatus.count || 0,
      netPosition:          netPosition,
      paidOut:              Math.round(paidOut * 100) / 100,
      totalCollected:       totalCollected,
      members:              members.map(_mapMember_),
      contributions:        _contribSet.slice(-DASHBOARD_ROW_CAP).reverse().map(_mapContribution_),
      loans:                _loanSet.map(_mapLoan_),
      repayments:           _repaySet.slice(-DASHBOARD_ROW_CAP).reverse().map(_mapRepayment_),
      penalties:            _penaltySet.slice(-DASHBOARD_ROW_CAP).reverse().map(_mapPenalty_),
      // The client paginates and searches only what it has been sent. The cap was
      // 20 rows while the client page size was 50, so the pager never rendered and
      // "no matches for your search" was reported for records that plainly exist.
      // These counts let the UI say what it actually holds.
      truncation: {
        rowCap:            DASHBOARD_ROW_CAP,
        contributionsShown: Math.min(_contribSet.length, DASHBOARD_ROW_CAP),
        contributionsTotal: _contribSet.length,
        repaymentsShown:    Math.min(_repaySet.length, DASHBOARD_ROW_CAP),
        repaymentsTotal:    _repaySet.length,
        penaltiesShown:     Math.min(_penaltySet.length, DASHBOARD_ROW_CAP),
        penaltiesTotal:     _penaltySet.length,
        loansShown:         _loanSet.length,
        loansTotal:         activeLoansAll.length,
        loansExcludePaid:   true
      },
      applications:         applications.map(function(r){ return _mapApplication_(r, paidLoanKeys); }).reverse()
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Row mappers ──────────────────────────────────────────────────────────────
// MEMBERS columns: A Member ID, B Name, C Phone, D WhatsApp, E Email,
// F Join Date, G Total Contributions, H Loan Balance, I Status,
// J Monthly Target, K Photo URL, L Ghana Card, M Ghana Card Doc URL,
// N Contribution Type (Weekly / Monthly - drives who gets which reminder SMS)

function _mapMember_(r) {
  return {
    memberId:           r[0],
    name:               r[1],
    phone:              r[2],
    whatsapp:           r[3],
    email:              r[4],
    joinDate:           _fmtDate_(r[5]),
    totalContributions: parseFloat(r[6]) || 0,
    loanBalance:        parseFloat(r[7]) || 0,
    status:             r[8],
    monthlyTarget:      parseFloat(r[9]) || 0,
    photoUrl:           r[10] || '',
    contribType:        String(r[13] || '')
    // Ghana Card number and its document URL are deliberately NOT included.
    // This mapper feeds the bulk dashboard payload, so every admin's browser was
    // receiving every member's national ID number and a link to a scan of it,
    // regardless of permissions. Fetch them per-member, behind a permission
    // check, via getMemberIdentityDocs() instead.
  };
}

// Permission-gated, single-member accessor for identity data.
function getMemberIdentityDocs(sessionToken, memberId) {
  var _admin = _requirePermission_(sessionToken, 'MEMBERS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
  if (!_admin) return { success: false, sessionExpired: true };
  var row = _memberIndex_()[String(memberId || '').trim()];
  if (!row) return { success: false, error: 'Member not found.' };
  _logAction_('MEMBER_ID_DOCS_VIEWED', memberId + ' — identity details opened', _admin.name);
  return { success: true, ghanaCard: row[11] || '', ghanaCardDocUrl: row[12] || '' };
}

function _mapContribution_(r) {
  return { contributionId:r[0], date:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    amount:parseFloat(r[4])||0, paymentMethod:r[5], notes:r[6], recordedBy:r[7],
    voided: r[8]===true || r[8]==='TRUE', voidReason: r[9]||'' };
}

function _mapLoan_(r) {
  // A loan is guaranteed once its notes name an actual guarantor — not just
  // the "Not yet added" placeholder that's set when a non-member loan is
  // issued without one.
  var _notesStr = String(r[12]||'');
  var isGuaranteed = /Guarantor(?:\s*\(not a group member\))?:\s/.test(_notesStr)
    && _notesStr.indexOf('Not yet added') === -1;
  return { loanId:r[0], dateIssued:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    principal:parseFloat(r[4])||0, interestRate:r[5], interestAmount:parseFloat(r[6])||0,
    totalRepayable:parseFloat(r[7])||0, amountRepaid:parseFloat(r[8])||0,
    balance:parseFloat(r[9])||0, dueDate:_fmtDate_(r[10]), status:r[11],
    notes:r[12] || '', hasGuarantor: isGuaranteed, voidReason: r[13]||'', method: r[17]||'' };
}

function _mapRepayment_(r) {
  return { repaymentId:r[0], date:_fmtDate_(r[1]), loanId:r[2], memberId:r[3],
    memberName:r[4], amountPaid:parseFloat(r[5])||0, paymentMethod:r[6], notes:r[7],
    voided: r[8]===true || r[8]==='TRUE', voidReason: r[9]||'' };
}

function _mapPenalty_(r) {
  return { penaltyId:r[0], date:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    penaltyType:r[4], amount:parseFloat(r[5])||0, status:r[6], notes:r[7], voidReason: r[8]||'' };
}

function _mapApplication_(r, paidLoanKeys) {
  var status = r[7];
  if (status === 'Approved' && paidLoanKeys) {
    var key = String(r[2]) + '_' + parseFloat(r[4]).toFixed(2);
    if (paidLoanKeys[key]) status = 'Paid';
  }
  var disbursement = null;
  if (r[10]) {
    try { disbursement = JSON.parse(r[10]); } catch(e) { disbursement = r[10]; }
  }
  return { appId:r[0], dateApplied:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    email:_getMemberEmail_(r[2]), // now an O(1) hit against the cached member index
    amount:parseFloat(r[4])||0, repaymentDate:_fmtDate_(r[5]),
    reason:r[6], status:status, reviewedBy:r[8], reviewDate:_fmtDate_(r[9]),
    disbursement:disbursement, repaymentMethod:r[11]||'One-Time', tenureMonths:r[12]?parseInt(r[12],10):0 };
}

// ── Bulk export (Export tab) ─────────────────────────────────────────────────
// Separate from the dashboard functions, which cap history for a small
// payload. Reads full history with no cap, including voided records, for
// AGM/audit exports.
// dataType: 'contributions' | 'loans' | 'repayments' | 'penalties' | 'members' | 'requests' | 'logs'
// fromDate/toDate: 'yyyy-MM-dd', or omit for all-time.
function exportData(sessionToken, dataType, fromDate, toDate, memberId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
    if (!_admin) return { success: false, sessionExpired: true };

    var from = fromDate ? new Date(fromDate) : null;
    var to   = toDate   ? new Date(toDate)   : null;
    if (to) to.setHours(23, 59, 59, 999);
    var mid  = memberId ? String(memberId).trim() : '';

    function inRange(dateVal) {
      if (!from && !to) return true;
      var d = _safeDate_(dateVal);
      if (!d) return false;
      if (from && d < from) return false;
      if (to   && d > to)   return false;
      return true;
    }

    var rows;
    if (dataType === 'contributions') {
      rows = _getSheet_('CONTRIBUTIONS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); }).map(_mapContribution_);
    } else if (dataType === 'loans') {
      rows = _getSheet_('LOANS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); }).map(_mapLoan_);
    } else if (dataType === 'repayments') {
      rows = _getSheet_('REPAYMENTS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[3] === mid); }).map(_mapRepayment_);
    } else if (dataType === 'penalties') {
      rows = _getSheet_('PENALTIES').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); }).map(_mapPenalty_);
    } else if (dataType === 'members') {
      rows = _getSheet_('MEMBERS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[5]) && (!mid || r[0] === mid); }).map(_mapMember_);
    } else if (dataType === 'requests') {
      var paidLoanKeys = {};
      _getSheet_('LOANS').getDataRange().getValues().slice(1).forEach(function(l){
        if (l[11] === 'Paid') paidLoanKeys[String(l[2]) + '_' + parseFloat(l[4]).toFixed(2)] = true;
      });
      rows = _getSheet_('LOAN APPLICATIONS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); })
        .map(function(r){ return _mapApplication_(r, paidLoanKeys); });
    } else if (dataType === 'logs') {
      var logSheet = _ss_().getSheetByName('LOGS');
      // LOGS has no memberId column — a member filter on this type is a no-op.
      rows = logSheet ? logSheet.getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]); })
        .map(function(r){ return { logId:r[0], timestamp:r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') : String(r[1]), admin:r[2], action:r[3], details:r[4] }; }) : [];
    } else {
      return { success: false, error: 'Unknown export type: ' + dataType };
    }

    _logAction_('DATA_EXPORTED', dataType + (mid ? ' — member ' + mid : ' — all members') + ' — ' + rows.length + ' rows' + (from||to ? ' (' + (fromDate||'…') + ' to ' + (toDate||'…') + ')' : ' (all time)'), _admin.name);
    return { success: true, rows: rows };
  } catch (err) { return { success: false, error: err.message }; }
}

function _getMemberEmail_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? row[4] : '';
}

function _getMemberPhone_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? row[2] : '';
}

// Loan contact info for a member or non-member ID. Non-members have no
// email, so email is always '' for them.
function _getLoanContactInfo_(memberId) {
  if (String(memberId).indexOf('NM-') === 0) {
    try {
      var data = _getSheet_('NON_MEMBERS').getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === memberId) return { name: data[i][1], phone: data[i][2], email: '' };
      }
    } catch (e) { /* NON_MEMBERS sheet not present yet — fall through to null */ }
    return null;
  }
  return _getMemberRowById_(memberId);
}

function _getMemberRowById_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? { name: row[1], email: row[4], phone: row[2] } : null;
}

function _getMemberNameById_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? row[1] : memberId;
}

// ── Members ──────────────────────────────────────────────────────────────────
// addMember() also accepts photoBase64/photoMime (uploaded to Drive first),
// monthlyTarget, ghanaCard, ghanaCardDocUrl, contribType, contribAmount,
// cashoutMethod — used when called from reviewMemberApplication() on approval.

function addMember() { return _locked_(_addMember_unlocked_, arguments); }
function _addMember_unlocked_(sessionToken, formData) {
  var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
  var adminName = _admin.name;
  return _addMemberCore_(formData, adminName);
}

// Core logic, reused by reviewMemberApplication() (already session-checked)
// with the resolved adminName instead of a token.

// ── Referral codes ───────────────────────────────────────────────────────────
// MEMBERS column O holds each member's code ("SN-" + 5 chars). An applicant enters
// it on the apply form (stored in APPLICATIONS column Z); the referrer earns 1 point
// when that application is approved. Points live in the REFERRALS sheet.
// Status: Pending (member approved, waiting for their first contribution),
// Awarded (counts toward the balance) or Void (blocked or revoked; see Note).
// Cols J-M were added later; _referralSheet() backfills the headers.
var REFERRAL_HEADERS = ['Referral ID', 'Date', 'Code', 'Referrer ID', 'Referrer Name', 'Application ID', 'Applicant Name', 'Status', 'Points', 'Applicant Phone', 'New Member ID', 'Awarded On', 'Note'];
function _referralSheet_() {
  var sh = _ensureSheet_('REFERRALS', REFERRAL_HEADERS);
  if (sh.getLastColumn() < REFERRAL_HEADERS.length) {
    sh.getRange(1, 1, 1, REFERRAL_HEADERS.length).setValues([REFERRAL_HEADERS]).setFontWeight('bold');
  }
  return sh;
}
var REFERRAL_POINTS_PER_MEMBER = 10;
var _REF_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
// Column O on the live sheet carries a leftover Weekly/Monthly dropdown rule that
// rejects referral codes; clear it before writing.
function _prepReferralColumn_(sh) {
  try { sh.getRange(2, 15, Math.max(sh.getMaxRows() - 1, 1), 1).clearDataValidations(); } catch (e) {}
}
function _takenReferralCodes_() {
  var sh = _getSheet_('MEMBERS'), taken = {};
  if (sh.getLastRow() > 1 && sh.getLastColumn() >= 15) {
    sh.getRange(2, 15, sh.getLastRow() - 1, 1).getValues().forEach(function(r) {
      var c = String(r[0] || '').trim().toUpperCase(); if (c) taken[c] = true;
    });
  }
  return taken;
}
function _newReferralCode_(taken) {
  for (var n = 0; n < 50; n++) {
    var c = '';
    for (var i = 0; i < 5; i++) c += _REF_ALPHABET.charAt(Math.floor(Math.random() * _REF_ALPHABET.length));
    c = 'SN-' + c;
    if (!taken[c]) { taken[c] = true; return c; }
  }
  throw new Error('Could not generate a unique referral code.');
}
// One-off: gives every existing member without a code one. Run from the editor
// (members also get one lazily the first time they open their portal).
// One-off: raises points already awarded (at the old 1 point) to the current value.
function backfillReferralPoints() {
  _assertPrivilegedContext_('backfillReferralPoints');
  var sh = _getSheet_('REFERRALS');
  if (!sh || sh.getLastRow() < 2) return 0;
  var rows = sh.getRange(2, 8, sh.getLastRow() - 1, 2).getValues(), n = 0;
  rows.forEach(function(r) { if (r[0] === 'Awarded' && Number(r[1]) !== REFERRAL_POINTS_PER_MEMBER) { r[1] = REFERRAL_POINTS_PER_MEMBER; n++; } });
  sh.getRange(2, 8, rows.length, 2).setValues(rows);
  Logger.log('Referral rows updated: ' + n);
  return n;
}
function backfillReferralCodes() {
  _assertPrivilegedContext_('backfillReferralCodes');
  return _withLock_(function() {
    var sh = _getSheet_('MEMBERS'), last = sh.getLastRow();
    if (last < 2) return 0;
    _prepReferralColumn_(sh);
    var taken = _takenReferralCodes_(), made = 0;
    var cur = sh.getRange(2, 15, last - 1, 1).getValues();
    var out = cur.map(function(r) {
      if (String(r[0] || '').trim()) return [r[0]];
      made++; return [_newReferralCode_(taken)];
    });
    sh.getRange(2, 15, out.length, 1).setValues(out);
    if (!String(sh.getRange(1, 15).getValue() || '')) sh.getRange(1, 15).setValue('Referral Code');
    Logger.log('Referral codes created: ' + made);
    return made;
  });
}
function _memberByReferralCode_(code) {
  code = String(code || '').trim().toUpperCase();
  if (!code) return null;
  var sh = _getSheet_('MEMBERS');
  if (sh.getLastRow() < 2 || sh.getLastColumn() < 15) return null;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][14]).trim().toUpperCase() === code) return { id: String(rows[i][0]).trim(), name: String(rows[i][1]) };
  }
  return null;
}
// Called when an application is approved. Files the referral as Pending; the
// points are awarded by _settleReferrals() once the new member's first
// contribution is recorded. Blocked cases are filed as Void with the reason.
// phones = every number the applicant gave (phone, WhatsApp, next of kin).
function _awardReferralPoint_(appId, applicantName, code, adminName, applicantPhone, newMemberId, phones) {
  var referrer = _memberByReferralCode_(code);
  if (!referrer) return null;
  var sh = _referralSheet_();
  var rows = sh.getDataRange().getValues();
  var normApplicant = _normalizePhone_(applicantPhone);
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][5]) === appId) return referrer; // already filed for this application
  }
  var status = 'Pending', note = '';
  var refPhone = _normalizePhone_(_memberPhoneById_(referrer.id));
  var mine = (phones || []).concat([applicantPhone]).map(_normalizePhone_);
  if (refPhone && mine.indexOf(refPhone) !== -1) {
    status = 'Void'; note = 'Blocked: applicant shares a phone number with the referrer';
  }
  if (status === 'Pending' && normApplicant) {
    for (var j = 1; j < rows.length; j++) {
      if (rows[j][7] !== 'Void' && _normalizePhone_(rows[j][9]) === normApplicant) {
        status = 'Void'; note = 'Blocked: this person was already referred (' + rows[j][0] + ')'; break;
      }
    }
  }
  var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  sh.appendRow([_autoId_('REFERRALS', 'REF-', 1), date, String(code).toUpperCase(), referrer.id, referrer.name, appId, applicantName,
    status, REFERRAL_POINTS_PER_MEMBER, normApplicant, newMemberId || '', '', note]);
  _logAction_(status === 'Void' ? 'REFERRAL_BLOCKED' : 'REFERRAL_PENDING',
    referrer.id + ' ' + referrer.name + ' / ' + applicantName + ' (' + appId + ')' + (note ? ' - ' + note : ''), adminName);
  return referrer;
}
function _memberPhoneById_(id) {
  var rows = _optSheetData_('MEMBERS');
  for (var i = 1; i < rows.length; i++) if (String(rows[i][0]).trim() === String(id).trim()) return rows[i][2];
  return '';
}
// Awards Pending referrals whose new member has made a first (non-voided)
// contribution and whose referrer is still Active. Call inside _withLock or
// before returning from one; it takes no lock itself. Returns how many.
function _settleReferrals_() {
  var sh = _ss_().getSheetByName('REFERRALS');
  if (!sh || sh.getLastRow() < 2) return 0;
  var width = Math.max(sh.getLastColumn(), REFERRAL_HEADERS.length);
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  var need = {};
  rows.forEach(function(r) { if (r[7] === 'Pending' && r[10]) need[String(r[10]).trim()] = false; });
  if (!Object.keys(need).length) return 0;
  _optSheetData_('CONTRIBUTIONS').forEach(function(c, i) {
    if (!i) return;
    var id = String(c[2]).trim();
    if (id in need && !_isVoidFlag_(c[8]) && (parseFloat(c[4]) || 0) > 0) need[id] = true;
  });
  var active = {};
  _optSheetData_('MEMBERS').forEach(function(m, i) { if (i) active[String(m[0]).trim()] = String(m[8]) === 'Active'; });
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), n = 0;
  rows.forEach(function(r, i) {
    if (r[7] !== 'Pending') return;
    if (need[String(r[10]).trim()] !== true || !active[String(r[3]).trim()]) return;
    sh.getRange(i + 2, 8).setValue('Awarded');
    sh.getRange(i + 2, 12).setValue(today);
    n++;
    _logAction_('REFERRAL_AWARDED', r[3] + ' ' + r[4] + ' +' + r[8] + ' points for ' + r[6] + ' (first contribution)', 'System');
  });
  return n;
}

// ── Admin: referral overview and corrections ────────────────────────────────
function getReferralOverview(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    _withLock_(function() { _settleReferrals_(); });
    var refs = _optSheetData_('REFERRALS'), apps = _optSheetData_('APPLICATIONS');
    var byApp = {}, items = [], top = {}, t = { applications: 0, applied: 0, waiting: 0, earned: 0, declined: 0, blocked: 0, issued: 0, pending: 0 };
    var nameOf = {};
    refs.forEach(function(r, i) {
      if (!i || !r[0]) return;
      if (r[5]) byApp[String(r[5])] = r;
      var pts = parseInt(r[8], 10) || 0, id = String(r[3]);
      if (!top[id]) top[id] = { id: id, name: String(r[4]), code: String(r[2]), referred: 0, points: 0, waiting: 0 };
      if (r[7] === 'Awarded') { top[id].points += pts; t.issued += pts; }
      if (r[7] === 'Pending') { top[id].waiting += 1; t.pending += pts; }
    });
    apps.forEach(function(a, i) {
      if (!i || !String(a[25] || '').trim()) return;
      var code = String(a[25]).trim().toUpperCase(), ref = byApp[String(a[0])] || null, m = _memberByReferralCode_(code);
      var st = String(a[7]), status;
      if (st === 'Pending') status = 'Applied';
      else if (st === 'Rejected') status = 'Declined';
      else if (!ref) status = 'Joined';
      else status = ref[7] === 'Awarded' ? 'Points earned' : ref[7] === 'Void' ? 'Blocked' : 'Waiting for first contribution';
      t.applications++;
      if (status === 'Applied') t.applied++; else if (status === 'Declined') t.declined++; else if (status === 'Blocked') t.blocked++;
      else if (status === 'Points earned') t.earned++; else t.waiting++;
      if (m) { if (!top[m.id]) top[m.id] = { id: m.id, name: m.name, code: code, referred: 0, points: 0, waiting: 0 }; top[m.id].referred++; }
      items.push({ date: String(a[1]).slice(0, 10), appId: String(a[0]), applicant: String(a[2]), referrer: m ? m.name : code, referrerId: m ? m.id : '',
        status: status, refId: ref ? String(ref[0]) : '', points: ref ? (parseInt(ref[8], 10) || 0) : 0, note: ref ? String(ref[12] || '') : '', refStatus: ref ? String(ref[7]) : '' });
    });
    var adjustments = [];
    refs.forEach(function(r, i) {
      if (!i || !r[0] || r[5]) return;
      var pts = parseInt(r[8], 10) || 0, id = String(r[3]);
      adjustments.push({ refId: String(r[0]), date: String(r[1]).slice(0, 10), memberId: id, member: String(r[4]), points: pts, note: String(r[12] || r[6] || ''), status: String(r[7]) });
    });
    items.reverse();
    var leaders = Object.keys(top).map(function(k) { return top[k]; }).filter(function(x) { return x.referred || x.points; })
      .sort(function(a, b) { return b.points - a.points || b.referred - a.referred; }).slice(0, 10);
    return { success: true, totals: t, leaders: leaders, items: items.slice(0, 200), adjustments: adjustments.reverse().slice(0, 50), pointsPerReferral: REFERRAL_POINTS_PER_MEMBER };
  } catch (err) { return { success: false, error: err.message }; }
}
// Void a filed referral (removes its points) or restore a voided one to Pending.
function setReferralVoid(sessionToken, refId, makeVoid, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    return _withLock_(function() {
      var sh = _referralSheet_(), rows = sh.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) !== String(refId)) continue;
        if (makeVoid) {
          sh.getRange(i + 1, 8).setValue('Void');
          sh.getRange(i + 1, 13).setValue('Voided by ' + _admin.name + (reason ? ': ' + String(reason).slice(0, 120) : ''));
        } else {
          sh.getRange(i + 1, 8).setValue(rows[i][5] ? 'Pending' : 'Awarded');
          sh.getRange(i + 1, 13).setValue('Restored by ' + _admin.name);
          _settleReferrals_();
        }
        _logAction_(makeVoid ? 'REFERRAL_VOIDED' : 'REFERRAL_RESTORED', refId + ' ' + rows[i][3] + ' / ' + rows[i][6], _admin.name);
        return { success: true };
      }
      return { success: false, error: 'Referral not found.' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}
// Manual +/- points for a member, kept as its own row so the history shows why.
function adjustReferralPoints(sessionToken, memberId, points, note) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    points = parseInt(points, 10);
    if (!points || Math.abs(points) > 1000) return { success: false, error: 'Enter points between -1000 and 1000 (not 0).' };
    note = String(note || '').trim().slice(0, 120);
    if (!note) return { success: false, error: 'Add a short reason.' };
    return _withLock_(function() {
      var rows = _optSheetData_('MEMBERS'), m = null;
      for (var i = 1; i < rows.length; i++) if (String(rows[i][0]).trim() === String(memberId).trim()) m = rows[i];
      if (!m) return { success: false, error: 'Member not found.' };
      var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      _referralSheet_().appendRow([_autoId_('REFERRALS', 'REF-', 1), date, String(m[14] || ''), String(m[0]).trim(), String(m[1]), '', 'Adjustment', 'Awarded', points, '', '', date, note + ' (by ' + _admin.name + ')']);
      _logAction_('REFERRAL_ADJUSTED', m[0] + ' ' + m[1] + ' ' + (points > 0 ? '+' : '') + points + ': ' + note, _admin.name);
      return { success: true };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function _addMemberCore_(formData, adminName) {
  try {
    var sheet    = _getSheet_('MEMBERS');
    var memberId = _generateRandomMemberId_();
    var joinDate = formData.joinDate
      || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

    // Upload photo if passed as base64 (manual Add Member form) — on
    // approval, reviewMemberApplication() passes an already-uploaded photoUrl.
    var photoUrl = formData.photoUrl || '';
    if (!photoUrl && formData.photoBase64 && formData.photoMime) {
      try {
        var photoBlob = Utilities.newBlob(
          Utilities.base64Decode(formData.photoBase64),
          formData.photoMime,
          memberId + '_photo'
        );
        var folder = _getOrCreateSubfolder_('Member Photos');
        var photoFile  = folder.createFile(photoBlob);
        photoFile.setName(memberId + '_photo');
        _shareMemberImage_(photoFile);
        photoUrl = 'https://drive.google.com/thumbnail?id=' + photoFile.getId() + '&sz=w300';
      } catch(photoErr) {
        Logger.log('addMember — photo upload error: ' + photoErr.message);
        // Non-fatal: member is still created, photo just won't be set
      }
    }

    _prepReferralColumn_(sheet);
    sheet.appendRow([
      memberId,                                       // A - Member ID
      formData.name,                                  // B - Name
      _normalizePhone_(formData.phone),                // C - Phone
      formData.whatsapp || '',                        // D - WhatsApp
      formData.email    || '',                        // E - Email
      joinDate,                                       // F - Join Date
      0,                                              // G - Total Contributions
      0,                                              // H - Loan Balance
      formData.status,                                // I - Status
      parseFloat(formData.monthlyTarget) || 0,        // J - Monthly Target
      photoUrl,                                       // K - Photo URL
      formData.ghanaCard    || '',                    // L - Ghana Card number
      formData.ghanaCardDocUrl || '',                 // M - Ghana Card Doc URL
      formData.contribType  || '',                    // N - Contribution Type (Weekly / Monthly)
      _newReferralCode_(_takenReferralCodes_())         // O - Referral Code
    ]);

    if (formData.status === 'Active' && formData.email) {
      try {
        sendOnboardingEmail_({
          name:          formData.name,
          memberId:      memberId,
          phone:         formData.phone,
          email:         formData.email,
          portalUrl:     MEMBER_PORTAL_URL,
          contribType:   formData.contribType   || '',
          contribAmount: formData.contribAmount  || 0,
          cashoutMethod: formData.cashoutMethod  || ''
        });
      } catch(e) { _logEmailFailure_('Onboarding', formData.email, memberId, e.message); }
    }
    if (formData.status === 'Active' && formData.phone) {
      _sendSms_(formData.phone, sms_welcome_({formData: formData, memberId: memberId}), 'Welcome SMS', memberId);
    }

    _logAction_('MEMBER_ADDED', memberId + ' — ' + formData.name + ' (' + formData.status + ')', adminName);
    _invalidateDashboardCache_();
    return { success: true, memberId: memberId };
  } catch (err) { return { success: false, error: err.message }; }
}

function updateMember() { return _locked_(_updateMember_unlocked_, arguments); }
function _updateMember_unlocked_(sessionToken, memberId, formData) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _getSheet_('MEMBERS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === memberId) {
        var row = i + 1;
        var wasActive = data[i][8] === 'Active';
        var before = { name: data[i][1], phone: data[i][2], whatsapp: data[i][3], email: data[i][4], status: data[i][8], type: data[i][13] };
        var after  = { name: formData.name, phone: _normalizePhone_(formData.phone), whatsapp: formData.whatsapp, email: formData.email, status: formData.status };
        sheet.getRange(row, 2, 1, 4).setValues([[after.name, after.phone, after.whatsapp, after.email]]);
        sheet.getRange(row, 9).setValue(after.status);
        if (formData.contribType === 'Weekly' || formData.contribType === 'Monthly' || formData.contribType === '') {
          sheet.getRange(row, 14).setValue(formData.contribType);   // N - Contribution Type
          after.type = formData.contribType;
        }
        // Record what changed, with the old value: phone is a sign-in factor,
        // so a changed number must be traceable.
        var changes = [];
        Object.keys(after).forEach(function(k) {
          if (String(before[k] == null ? '' : before[k]) !== String(after[k] == null ? '' : after[k])) changes.push(k + ': "' + before[k] + '" -> "' + after[k] + '"');
        });
        if (!wasActive && formData.status === 'Active' && formData.email) {
          try {
            sendOnboardingEmail_({ name:formData.name, memberId:memberId,
              phone:formData.phone, email:formData.email, portalUrl:MEMBER_PORTAL_URL });
          } catch(e) { _logEmailFailure_('Onboarding', formData.email, memberId, e.message); }
        }
        _logAction_('MEMBER_UPDATED', memberId + ' — ' + formData.name + (changes.length ? ' | ' + changes.join('; ') : ' | no changes'), adminName);
        _invalidateDashboardCache_();
        return { success: true };
      }
    }
    return { success: false, error: 'Member not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function correctMemberBalance(sessionToken, memberId, field, newValue, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    // This is the most destructive routine operation in the app - it overwrites a
    // balance outright. It now demands the same justification the void flows do.
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to correct a balance.' };
    }
    if (field !== 'totalContributions' && field !== 'loanBalance') {
      return { success: false, error: 'Unknown balance field.' };
    }
    // MEMBERS col G is DERIVED: _adjustMemberBalance() recomputes it from the
    // CONTRIBUTIONS sheet on the next contribution or void, so a manual
    // correction here silently reverted itself days later.
    if (field === 'totalContributions') {
      return { success: false, error: 'Total Contributions is calculated from the CONTRIBUTIONS ledger, so editing it directly would be overwritten automatically. To change it, void the incorrect contribution and record the correct one - that keeps the audit trail intact.' };
    }
    var corrected = _money_(newValue, 'Corrected balance', { allowZero: true, allowNegative: false });

    return _withLock_(function() {
      var sheet = _getSheet_('MEMBERS');
      var data  = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === memberId) {
          var col      = 8; // loanBalance
          var oldValue = parseFloat(data[i][col - 1]) || 0;
          sheet.getRange(i + 1, col).setValue(corrected);
          _invalidateMemberIndex_();
          _invalidateDashboardCache_();
          _logAction_('BALANCE_CORRECTED',
            memberId + ' (' + data[i][1] + ') ' + field + ': GHS ' + oldValue.toFixed(2) +
            ' -> GHS ' + corrected.toFixed(2) + ' | Reason: ' + String(reason).trim(), adminName);
          return { success: true };
        }
      }
      return { success: false, error: 'Member not found.' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// ── General Statement (group-wide cash book) ────────────────────────────────
// One chronological statement of every recorded money movement in the group,
// with the fund balance before and after each one. Built only from the existing
// ledgers - nothing here writes to a sheet.
//
// Money IN : contributions, loan repayments, penalties marked Paid, default
//            interest marked Paid.
// Money OUT: loans issued, loan top-ups, dividends, year-end cashouts marked
//            Distributed.
// "Memo" rows carry no cash: penalties/default interest still unpaid or
// waived, cashouts still pending, and anything voided. They are listed for the
// audit trail but never touch the balance.
//
// Penalties, default interest and cashouts only store the date they were
// CHARGED, not the date they were settled, so the settlement date is read back
// from the activity log (and the settle note for default interest); if that is
// missing the charge date is used.
var _GS_KINDS = {
  contribution: { label: 'Contribution',     order: 1, dir: 'in'  },
  repayment:    { label: 'Loan repayment',   order: 2, dir: 'in'  },
  penalty:      { label: 'Penalty',          order: 3, dir: 'in'  },
  defint:       { label: 'Default interest', order: 4, dir: 'in'  },
  loan:         { label: 'Loan issued',      order: 5, dir: 'out' },
  topup:        { label: 'Loan top-up',      order: 6, dir: 'out' },
  dividend:     { label: 'Dividend',         order: 7, dir: 'out' },
  cashout:      { label: 'Year-end cashout', order: 8, dir: 'out' },
  expense:      { label: 'Group expense',    order: 9, dir: 'out' }
};

function _gsR2_(n) { return Math.round((parseFloat(n) || 0) * 100) / 100; }

function _gsBuild_() {
  var ev = [], seq = 0;
  function add(kind, date, id, memberId, name, desc, method, amount, status, cash, extra) {
    var e = { kind: kind, date: date || '', id: String(id || ''), memberId: String(memberId || ''), name: String(name || ''),
              desc: String(desc || ''), method: String(method || ''), amount: _gsR2_(amount), status: String(status || ''),
              cash: !!cash, seq: seq++, prin: 0, intr: 0, before: null, after: null };
    if (extra) { for (var k in extra) e[k] = extra[k]; }
    ev.push(e);
  }
  var pos = { loansOutstanding: 0, unpaidPenalties: 0, unpaidDefaultInterest: 0, pendingCashouts: 0 };

  // Settlement dates that the ledgers themselves don't keep.
  var penPaidOn = {}, topups = {}, cashoutOn = {};
  _optSheetData_('LOGS').forEach(function(r, i) {
    if (!i) return;
    var action = String(r[3] || ''), det = String(r[4] || ''), day = _isoDayValue_(r[1]);
    if (action === 'PENALTY_PAID') {
      var pid = det.split(/\s/)[0]; if (pid) penPaidOn[pid] = day;
    } else if (action === 'LOAN_TOPUP') {
      var m = det.match(/^(\S+)\s+\S+\s+\+GHS\s+([\d,.]+)/);
      if (m) { (topups[m[1]] = topups[m[1]] || []).push({ date: day, amount: _gsR2_(String(m[2]).replace(/,/g, '')) }); }
    } else if (action === 'CASHOUT_DISTRIBUTED') {
      var ym = det.match(/^(\d{4})/); if (ym) cashoutOn[ym[1]] = day;
    }
  });

  // Contributions
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    var v = _isVoidFlag_(r[8]);
    add('contribution', _isoDayValue_(r[1]), r[0], r[2], r[3], r[6], r[5], r[4], v ? 'Voided' : 'Paid', !v);
  });

  // Loans (the opening principal excludes any later top-ups, which are their own rows)
  var loanPrincipal = {};
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    var id = String(r[0]).trim(), status = String(r[11] || ''), v = status === 'Voided';
    var tu = topups[id] || [], tuSum = 0;
    tu.forEach(function(t) { tuSum += t.amount; });
    var principal = _gsR2_(r[4]);
    var base = Math.max(0, _gsR2_(principal - tuSum));
    var desc = 'Interest ' + (parseFloat(r[5]) || 0) + '% (GHS ' + _gsR2_(r[6]).toFixed(2) + ') · repayable GHS ' +
      _gsR2_(r[7]).toFixed(2) + ' · due ' + _fmtDate_(r[10]);
    add('loan', _isoDayValue_(r[1]), id, r[2], r[3], desc, r[17] || '', base, status, !v);
    tu.forEach(function(t) { add('topup', t.date, id, r[2], r[3], 'Added to loan ' + id, '', t.amount, status, !v); });
    loanPrincipal[id] = v ? null : principal;
    if (status === 'Active' || status === 'Partial' || status === 'Overdue') pos.loansOutstanding += _gsR2_(r[9]);
  });

  // Repayments. Each payment is split principal-first (the same rule the
  // dashboard uses), so the statement can show how much was interest earned.
  var repList = [];
  _getSheet_('REPAYMENTS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    repList.push({ i: i, r: r, date: _isoDayValue_(r[1]), voided: _isVoidFlag_(r[8]), prin: 0, intr: 0 });
  });
  var remain = {};
  repList.filter(function(x) { return !x.voided; })
    .sort(function(a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.i - b.i; })
    .forEach(function(x) {
      var lid = String(x.r[2]).trim(), amt = _gsR2_(x.r[5]);
      if (remain[lid] === undefined) remain[lid] = (loanPrincipal[lid] === undefined || loanPrincipal[lid] === null) ? Infinity : loanPrincipal[lid];
      var p = Math.min(amt, remain[lid]);
      x.prin = _gsR2_(p); x.intr = _gsR2_(amt - p);
      if (remain[lid] !== Infinity) remain[lid] = Math.max(0, remain[lid] - p);
    });
  repList.forEach(function(x) {
    var r = x.r, note = String(r[7] || '').trim();
    add('repayment', x.date, r[0], r[3], r[4], 'Payment on loan ' + r[2] + (note ? ' · ' + note : ''), r[6], r[5],
      x.voided ? 'Voided' : 'Paid', !x.voided, { prin: x.voided ? 0 : x.prin, intr: x.voided ? 0 : x.intr });
  });

  // Penalties: cash only once marked Paid.
  _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    var s = String(r[6] || 'Unpaid'), note = String(r[7] || '').trim();
    var desc = String(r[4] || 'Penalty') + (note ? ' · ' + note : '');
    if (s === 'Paid') {
      var day = penPaidOn[r[0]] || _isoDayValue_(r[1]);
      if (day !== _isoDayValue_(r[1])) desc += ' (charged ' + _fmtDate_(r[1]) + ')';
      add('penalty', day, r[0], r[2], r[3], desc, '', r[5], 'Paid', true);
    } else {
      if (s === 'Unpaid') pos.unpaidPenalties += _gsR2_(r[5]);
      add('penalty', _isoDayValue_(r[1]), r[0], r[2], r[3], desc, '', r[5], s, false);
    }
  });

  // Default interest: cash only once marked Paid.
  _optSheetData_('LOAN_DEFAULT_INTEREST').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var desc = 'Cycle ' + r[6] + ' on loan ' + r[2] + (r[5] ? ' (installment ' + r[5] + ')' : '');
    if (String(r[10]) === 'Paid') {
      var sm = String(r[11] || '').match(/settled .*?by .* on (\d{4}-\d{2}-\d{2})/);
      add('defint', sm ? sm[1] : _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', r[9], 'Paid', true);
    } else if (String(r[10]) === 'Voided') {
      add('defint', _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', r[9], 'Voided', false);
    } else {
      pos.unpaidDefaultInterest += _gsR2_(r[9]);
      add('defint', _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', r[9], String(r[10] || 'Unpaid'), false);
    }
  });

  // Dividends
  _optSheetData_('DIVIDENDS').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var v = _isVoidFlag_(r[9]), note = String(r[7] || '').trim();
    add('dividend', _isoDayValue_(r[1]), r[0], r[2], r[3], 'Dividend ' + (r[5] || '') + (note ? ' · ' + note : ''), r[6], r[4], v ? 'Voided' : 'Paid', !v);
  });

  // Year-end cashouts: cash only once distributed.
  _optSheetData_('CASHOUTS').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var s = String(r[9] || 'Pending');
    var desc = r[2] + ' payout (savings GHS ' + _gsR2_(r[5]).toFixed(2) + ', loan GHS ' + _gsR2_(r[6]).toFixed(2) +
      ', penalties GHS ' + _gsR2_(r[7]).toFixed(2) + ', earnings GHS ' + _gsR2_(r[11]).toFixed(2) + ')';
    // A negative net payout means the member owed more than they had saved;
    // no cash leaves the pool for them, so it counts as zero, never as cash in.
    var paidOut = Math.max(0, _gsR2_(r[8]));
    if (s === 'Distributed') {
      add('cashout', cashoutOn[String(r[2])] || _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', paidOut, 'Distributed', true);
    } else {
      if (s === 'Pending') pos.pendingCashouts += paidOut;
      add('cashout', _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', paidOut, s, false);
    }
  });

  // Group expenses are money out of the pool too.
  _optSheetData_('EXPENSES').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var v = _isVoidFlag_(r[10]);
    add('expense', _isoDayValue_(r[1]), r[0], '', String(r[5] || ''), String(r[2] || '') + (r[3] ? ' · ' + r[3] : ''), r[6], r[4], v ? 'Voided' : 'Paid', !v);
  });

  // Chronological order; on the same day money in is listed before money out.
  ev.sort(function(a, b) {
    if (a.date !== b.date) return a.date < b.date ? -1 : 1;
    var oa = _GS_KINDS[a.kind].order, ob = _GS_KINDS[b.kind].order;
    return oa !== ob ? oa - ob : a.seq - b.seq;
  });
  var bal = 0;
  ev.forEach(function(e) {
    if (!e.cash) return;
    e.before = _gsR2_(bal);
    bal = _gsR2_(bal + (_GS_KINDS[e.kind].dir === 'in' ? e.amount : -e.amount));
    e.after = bal;
  });
  pos.cashBalance = bal;
  pos.loansOutstanding = _gsR2_(pos.loansOutstanding);
  pos.unpaidPenalties = _gsR2_(pos.unpaidPenalties);
  pos.unpaidDefaultInterest = _gsR2_(pos.unpaidDefaultInterest);
  pos.pendingCashouts = _gsR2_(pos.pendingCashouts);
  return { events: ev, position: pos };
}

// from/to are 'yyyy-MM-dd' (either may be blank = open ended).
function _gsCompute_(from, to) {
  var b = _gsBuild_(), all = b.events;
  var opening = 0, closing = 0, seenCash = false;
  var rows = [];
  var by = {};
  Object.keys(_GS_KINDS).forEach(function(k) { by[k] = { kind: k, label: _GS_KINDS[k].label, dir: _GS_KINDS[k].dir, count: 0, amount: 0, _m: {} }; });
  var memo = { unpaidPenalties: { count: 0, amount: 0 }, unpaidDefaultInterest: { count: 0, amount: 0 },
               pendingCashouts: { count: 0, amount: 0 }, voided: 0, waived: 0 };
  var totIn = 0, totOut = 0, prin = 0, intr = 0, endBal = 0;
  all.forEach(function(e) {
    var inRange = (!from || e.date >= from) && (!to || e.date <= to);
    if (e.cash) {
      if (!from || e.date < from) opening = e.after;      // balance after the last entry before the range
      if (!to || e.date <= to) closing = e.after;         // balance after the last entry inside it
      seenCash = true;
    }
    if (!inRange) return;
    rows.push(e);
    if (e.cash) {
      var s = by[e.kind]; s.count++; s.amount += e.amount; if (e.memberId) s._m[e.memberId] = 1;
      if (_GS_KINDS[e.kind].dir === 'in') totIn += e.amount; else totOut += e.amount;
      prin += e.prin; intr += e.intr;
    } else if (e.status === 'Voided') memo.voided++;
    else if (e.status === 'Waived') memo.waived++;
    else if (e.kind === 'penalty') { memo.unpaidPenalties.count++; memo.unpaidPenalties.amount += e.amount; }
    else if (e.kind === 'defint') { memo.unpaidDefaultInterest.count++; memo.unpaidDefaultInterest.amount += e.amount; }
    else if (e.kind === 'cashout') { memo.pendingCashouts.count++; memo.pendingCashouts.amount += e.amount; }
  });
  var cats = Object.keys(by).map(function(k) {
    var s = by[k];
    return { kind: k, label: s.label, dir: s.dir, count: s.count, members: Object.keys(s._m).length, amount: _gsR2_(s.amount) };
  });
  ['unpaidPenalties', 'unpaidDefaultInterest', 'pendingCashouts'].forEach(function(k) { memo[k].amount = _gsR2_(memo[k].amount); });
  return {
    rows: rows, position: b.position, categories: cats, memo: memo,
    opening: _gsR2_(opening), closing: _gsR2_(closing),
    totalIn: _gsR2_(totIn), totalOut: _gsR2_(totOut), net: _gsR2_(totIn - totOut),
    principalRecovered: _gsR2_(prin), interestEarned: _gsR2_(intr)
  };
}

function getGeneralStatement(sessionToken, fromDate, toDate) {
  var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var from = fromDate ? _isoDayValue_(fromDate) : '', to = toDate ? _isoDayValue_(toDate) : '';
    if (from && to && from > to) return { success: false, error: 'The "From" date is after the "To" date.' };
    var c = _gsCompute_(from, to);
    var MAX_ROWS = 15000, rows = c.rows, truncated = false;
    if (rows.length > MAX_ROWS) { rows = rows.slice(rows.length - MAX_ROWS); truncated = true; }
    return {
      success: true, from: from, to: to, truncated: truncated, totalRows: c.rows.length,
      generatedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm'),
      opening: c.opening, closing: c.closing, totalIn: c.totalIn, totalOut: c.totalOut, net: c.net,
      principalRecovered: c.principalRecovered, interestEarned: c.interestEarned,
      categories: c.categories, memo: c.memo, position: c.position,
      // [date, kind, ref, memberId, name, details, method, amount, status, cash(1/0), before, after, principalPart, interestPart]
      rows: rows.map(function(e) {
        return [e.date, e.kind, e.id, e.memberId, e.name, e.desc, e.method, e.amount, e.status, e.cash ? 1 : 0, e.before, e.after, e.prin, e.intr];
      })
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// PDF copy of the statement (cash movements only). Document tables are slow, so
// this is capped; use the CSV for anything bigger.
function generateGeneralStatementPDF(sessionToken, fromDate, toDate) {
  var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var from = fromDate ? _isoDayValue_(fromDate) : '', to = toDate ? _isoDayValue_(toDate) : '';
    if (from && to && from > to) return { success: false, error: 'The "From" date is after the "To" date.' };
    var c = _gsCompute_(from, to);
    var cashRows = c.rows.filter(function(e) { return e.cash; });
    var PDF_MAX = 800;
    if (cashRows.length > PDF_MAX) {
      return { success: false, error: 'That period has ' + cashRows.length + ' entries, which is too many for a PDF (limit ' + PDF_MAX + '). Pick a shorter period, or download the CSV.' };
    }
    function g(n) { var v = _gsR2_(n), neg = v < 0; var p = Math.abs(v).toFixed(2).split('.'); p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ','); return (neg ? '-' : '') + 'GHS ' + p.join('.'); }
    function d(iso) { return iso ? _fmtDate_(iso) : ''; }
    var period = (from ? d(from) : 'the start') + ' to ' + (to ? d(to) : 'today');
    var title = 'StackUp Nest General Statement ' + (from || 'start') + ' to ' + (to || 'today');
    var cat = [];
    c.categories.forEach(function(k) { if (k.count) cat.push([k.label, k.dir === 'in' ? 'In' : 'Out', String(k.count), String(k.members), g(k.amount)]); });
    var ent = cashRows.map(function(e) {
      var isIn = _GS_KINDS[e.kind].dir === 'in';
      return [d(e.date), _GS_KINDS[e.kind].label, e.id, (e.name || '') + (e.memberId ? ' (' + e.memberId + ')' : ''),
        isIn ? g(e.amount) : '', isIn ? '' : g(e.amount), g(e.before), g(e.after)];
    });
    var blob = _docPdf_({
      kind: 'OFFICIAL STATEMENT', title: 'General Statement', small: true, ref: 'GS-' + (from || 'start') + '-' + (to || 'today'),
      meta: [['Period', period], ['Prepared by', _admin.name]],
      stats: [['Opening balance', g(c.opening)], ['Money in', g(c.totalIn)], ['Money out', g(c.totalOut), c.totalOut > 0], ['Closing balance', g(c.closing)]],
      sections: [
        { title: 'By type', headers: ['Type', 'Direction', 'Entries paid', 'Members', 'Amount'], align: ['l', 'l', 'r', 'r', 'r'], rows: cat, empty: 'No money moved in this period.',
          note: 'Of the loan repayments, ' + g(c.principalRecovered) + ' was principal and ' + g(c.interestEarned) + ' was interest.' },
        { title: 'Entries', headers: ['Date', 'Type', 'Ref', 'Member', 'In', 'Out', 'Balance before', 'Balance after'], align: ['l', 'l', 'l', 'l', 'r', 'r', 'r', 'r'], rows: ent,
          empty: 'No money moved in this period.', note: 'Built from the recorded ledgers. Voided entries and items not yet paid carry no cash and are left out of this PDF.' }
      ]
    }).setName(title + '.pdf');
    _logAction_('GENERAL_STATEMENT_PDF', period + ' — ' + cashRows.length + ' entries', _admin.name);
    return { success: true, base64: Utilities.base64Encode(blob.getBytes()), filename: 'StackUpNest_General_Statement_' + (from || 'start') + '_to_' + (to || 'today') + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}

function generateMemberStatementAdmin(sessionToken, memberId, fromDate, toDate) {
  // This exports a member's complete financial history as a PDF, so it needs the
  // same DATA_EXPORT permission exportData() requires - otherwise it was a
  // straight bypass of the export gate.
  var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var membersData = _getSheet_('MEMBERS').getDataRange().getValues();
    var memberRow   = null;
    for (var m = 1; m < membersData.length; m++) {
      if (membersData[m][0] === memberId) { memberRow = membersData[m]; break; }
    }
    if (!memberRow) return { success: false, error: 'Member not found.' };
    var from = new Date(fromDate); var to = new Date(toDate); to.setHours(23,59,59);
    function inRange(v) { var d = _safeDate_(v); return d && d >= from && d <= to; }
    function filter(name, mCol, dCol) {
      var d = _getSheet_(name).getDataRange().getValues();
      return d.slice(1).filter(function(r){ return String(r[mCol-1])===memberId && inRange(r[dCol-1]); });
    }
    var pdfBlob = generateMemberStatementPDF_(
      { name:memberRow[1], memberId:memberRow[0], phone:memberRow[2], status:memberRow[8] },
      filter('CONTRIBUTIONS',3,2), filter('LOANS',3,2),
      filter('REPAYMENTS',4,2),   filter('PENALTIES',3,2),
      _fmtDate_(fromDate), _fmtDate_(toDate)
    );
    return { success:true, base64:Utilities.base64Encode(pdfBlob.getBytes()),
             filename:'StackUp_Statement_' + _refTag_(memberId) + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Contributions ────────────────────────────────────────────────────────────

function recordContribution(sessionToken, formData) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  var adminName = _admin.name;
  // The duplicate check runs inside the lock, so a double-click cannot slip a
  // second copy past it while the first is still being written.
  return _locked_(function() {
    if (!formData.confirmDuplicate) {
      var dup = _findDuplicate_('contribution', formData);
      if (dup) return { success: false, duplicate: true, error: dup.text };
    }
    var r = _recordContributionCore_(formData, adminName);
    if (r.success) _pushUndo_(adminName, 'contribution', [r.contributionId],
      'Contribution of GHS ' + (parseFloat(formData.amount) || 0).toFixed(2) + ' for ' + (formData.memberName || formData.memberId));
    return r;
  }, []);
}

// Core logic, reused by recordContributionList() per member without
// re-checking the session token each time.
function _recordContributionCore_(formData, adminName) {
  try {
    // Validate BEFORE writing anything. Previously parseFloat() ran unchecked,
    // so a blank or non-numeric amount wrote NaN into the ledger and into the
    // member's savings balance, and texted the member "GHS NaN".
    var amount   = _money_(formData.amount, 'Contribution amount');
    var memberId = String(formData.memberId || '').trim();
    if (!memberId) return { success: false, error: 'Select a member.' };
    if (!_memberIndex_()[memberId]) return { success: false, error: 'Member ' + memberId + ' was not found.' };
    _ledgerDate_(formData.date, 'Contribution date');
    var memberName = _getMemberNameById_(memberId) || formData.memberName || memberId;

    return _withLock_(function() {
      var contribId = _autoId_('CONTRIBUTIONS', 'CON-', 1);
      _getSheet_('CONTRIBUTIONS').appendRow([
        contribId, formData.date, memberId, memberName,
        amount, formData.paymentMethod, formData.notes || '',
        adminName, false, ''
      ]);
      _invalidateMemberIndex_();
      _adjustMemberBalance_(memberId, 'totalContributions', amount, false);
      var email = _getMemberEmail_(memberId);
      if (email) {
        try {
          sendContributionReceiptEmail_({ email:email, name:memberName,
            memberId:memberId, contributionId:contribId, date:_fmtDate_(formData.date),
            amount:amount, paymentMethod:formData.paymentMethod, notes:formData.notes });
        } catch(e) { _logEmailFailure_('Contribution Receipt', email, memberId, e.message); }
      }
      var contribPhone = _getMemberPhone_(memberId);
      if (contribPhone) {
        _sendSms_(contribPhone, sms_contributionReceipt_({amount: amount, contribId: contribId, formData: formData}), 'Contribution Receipt', memberId, adminName);
      }
      _logAction_('CONTRIBUTION', contribId + ' — ' + memberName + ' GHS ' + amount.toFixed(2), adminName);
      try { _settleReferrals_(); } catch (re) { Logger.log('Referral settle error: ' + re.message); }
      _invalidateDashboardCache_();
      return { success: true, contributionId: contribId };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function voidContribution(sessionToken, contributionId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'CONTRIBUTIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CONTRIBUTIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a contribution.' };
    }
    return _withLock_(function() {
      var sheet = _getSheet_('CONTRIBUTIONS');
      var data  = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === contributionId) {
          if (data[i][8] === true || data[i][8] === 'TRUE') {
            return { success: false, error: 'This contribution has already been voided.' };
          }
          var memberId = data[i][2];
          var amount   = parseFloat(data[i][4]) || 0;

          sheet.getRange(i + 1, 9).setValue(true);
          sheet.getRange(i + 1, 10).setValue(reason);

          _adjustMemberBalance_(memberId, 'totalContributions', -amount, true);

          _logAction_('CONTRIBUTION_VOIDED', contributionId + ' — ' + data[i][3] +
            ' GHS ' + amount.toFixed(2) + ' | Reason: ' + reason, adminName);
          _invalidateDashboardCache_();
          return { success: true };
        }
      }
      return { success: false, error: 'Contribution not found.' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function sendCustomEmail(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var subject    = payload.subject || '';
    var body       = payload.body   || '';
    var recipients = payload.recipients || [];

    if (!subject || !body || !recipients.length) {
      return { success: false, error: 'Missing subject, body or recipients.' };
    }

    var groupName = _getSetting_('Group Name') || 'StackUp Nest';
    var sent = 0, failed = 0;

    // Rate limit: max 50 per call (Gmail quota protection)
    var batch = recipients.slice(0, 50);

    batch.forEach(function(r) {
      if (!r.email) { failed++; return; }
      try {
        var firstName = String(r.name || '').split(' ')[0] || 'Member';
        var htmlBody = _wrapEmail_(
          '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;">Hi ' +
          firstName + ',</p>' +
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
          body +
          '</div>' +
          _emailDivider_()
        );

        GmailApp.sendEmail(r.email, subject, '', {
          name:     'StackUp Nest',
          htmlBody: htmlBody,
          from:     'stackupnest@gmail.com'
        });
        sent++;
        _logCommunication_('Email', r.name || r.email, String(r.id||'').indexOf('NM-') === 0 ? 'Non-Member' : 'Member',
          r.email, subject, body, 'Custom Email', adminName);
      } catch(e) {
        failed++;
        _logEmailFailure_('Custom Email', r.email, r.id, e.message);
      }
    });

    _logAction_('CUSTOM_EMAIL_SENT',
      'Subject: "' + subject + '" · ' + sent + ' sent, ' + failed + ' failed · Recipients: ' +
      batch.map(function(r){ return r.name + ' (' + r.id + ')'; }).join(', '), adminName);

    return { success: true, sent: sent, failed: failed };
  } catch(err) {
    return { success: false, error: err.message };
  }
}

// ── Loans ────────────────────────────────────────────────────────────────────
// Equal principal installments, interest on the declining balance each
// period, last installment absorbs rounding. Mirrored in the Member Portal
// project's MemberPortal.gs (separate projects — keep both in sync).
// Adds whole months, clamping to the last day of the target month, so a loan
// issued on 31 Jan falls due on 28/29 Feb rather than rolling into March.
function _addMonths_(start, n) {
  var d = new Date(start), day = d.getDate();
  d.setDate(1);
  d.setMonth(d.getMonth() + n);
  var last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
  d.setDate(Math.min(day, last));
  return d;
}

function _buildRepaymentSchedule_(principal, tenureMonths, startDate) {
  principal    = _money_(principal, 'Loan principal');
  tenureMonths = parseInt(tenureMonths, 10);
  if (!tenureMonths || tenureMonths < 1) throw new Error('Tenure must be at least 1 month.'); // guards a divide-by-zero below
  if (!_safeDate_(startDate)) throw new Error('The loan start date is not valid.');
  var rateSetting = parseFloat(_getSetting_('Interest Rate Default %'));
  var monthlyRate = (isNaN(rateSetting) ? 10 : rateSetting) / 100;
  var balance = principal;
  var principalPerInstallment = Math.round((principal / tenureMonths) * 100) / 100;
  var schedule = [];
  var totalInterest = 0, totalPrincipal = 0;
  var tz = Session.getScriptTimeZone();

  for (var n = 1; n <= tenureMonths; n++) {
    var periodStart = _addMonths_(startDate, n - 1);
    var dueDate      = _addMonths_(startDate, n);
    var periodEnd    = new Date(dueDate); periodEnd.setDate(periodEnd.getDate() - 1);

    var interest = Math.round(balance * monthlyRate * 100) / 100;
    var principalPay = (n === tenureMonths) ? Math.round(balance * 100) / 100 : principalPerInstallment;
    var totalPayable = Math.round((interest + principalPay) * 100) / 100;
    balance = Math.round((balance - principalPay) * 100) / 100;
    if (n === tenureMonths) balance = 0;

    totalInterest += interest;
    totalPrincipal += principalPay;

    schedule.push({
      installment:      n,
      periodStart:      Utilities.formatDate(periodStart, tz, 'yyyy-MM-dd'),
      periodEnd:        Utilities.formatDate(periodEnd, tz, 'yyyy-MM-dd'),
      dueDate:          Utilities.formatDate(dueDate, tz, 'yyyy-MM-dd'),
      interest:         interest,
      principal:        principalPay,
      totalPayable:     totalPayable,
      remainingBalance: balance
    });
  }

  return {
    principal:      principal,
    monthlyRate:    monthlyRate * 100,
    tenureMonths:   tenureMonths,
    schedule:       schedule,
    totalInterest:  Math.round(totalInterest * 100) / 100,
    totalPrincipal: Math.round(totalPrincipal * 100) / 100,
    totalRepayment: Math.round((principal + totalInterest) * 100) / 100
  };
}

// Client-facing "Generate Payment Schedule" for the Issue Loan form.
function calculateRepaymentScheduleAdmin(sessionToken, principal, tenureMonths, startDate) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  var p = parseFloat(principal) || 0;
  var t = parseInt(tenureMonths, 10) || 0;
  if (p <= 0) return { success: false, error: 'Enter a loan amount first.' };
  if (t < 1 || t > 5) return { success: false, error: 'Tenure must be between 1 and 5 months.' };
  return { success: true, data: _buildRepaymentSchedule_(p, t, _safeDate_(startDate) || new Date()) };
}

function issueLoan(sessionToken, formData) {
  var _a = _requireAdminSession_(sessionToken);
  var r = _issueLoanImpl_(sessionToken, formData);
  if (_a && r && r.success && r.loanId) _pushUndo_(_a.name, 'loan', [r.loanId],
    'Loan ' + r.loanId + ' of GHS ' + (parseFloat(formData.principal || formData.amount) || 0).toFixed(2));
  return r;
}

function _issueLoanImpl_(sessionToken, formData) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    return _withLock_(function() {
      var loanId         = _autoId_('LOANS', 'LN-', 1);
      // Unvalidated parseFloat() here used to let NaN reach the LOANS row, the
      // member's loanBalance and the disbursement SMS ("loan for GHS NaN").
      var principal      = _money_(formData.principal, 'Loan principal');
      var interestRate   = _money_(formData.interestRate, 'Interest rate', { allowZero: true, max: 100 });
      var repaymentMethod= (formData.repaymentMethod === 'Monthly Split') ? 'Monthly Split' : 'One-Time';
      var tenureMonths   = repaymentMethod === 'Monthly Split' ? (parseInt(formData.tenureMonths,10)||0) : 0;
      var schedule       = null;
      if (repaymentMethod === 'Monthly Split') {
        if (tenureMonths < 1 || tenureMonths > 5) {
          return { success: false, error: 'Monthly Split tenure must be between 1 and 5 months.' };
        }
        schedule = _buildRepaymentSchedule_(principal, tenureMonths, _safeDate_(formData.dateIssued) || new Date());
      }
      var interestAmt    = schedule ? schedule.totalInterest  : Math.round(principal * (interestRate / 100) * 100) / 100;
      var totalRepayable = schedule ? schedule.totalRepayment : principal + interestAmt;
      var dueDate         = schedule ? schedule.schedule[schedule.schedule.length-1].dueDate : formData.dueDate;
      // For a Monthly Split loan the schedule is built from the SETTINGS rate,
      // not the rate posted by the client - persist the rate actually used so
      // the stored rate and stored interest can never disagree, and so
      // regenerating the schedule later can't drift from the signed agreement.
      if (schedule) interestRate = schedule.monthlyRate;
      if (!schedule) {
        var dueCheck = _safeDate_(formData.dueDate);
        if (!dueCheck) return { success: false, error: 'A valid due date is required for a One-Time loan.' };
        var issuedCheck = _safeDate_(formData.dateIssued) || new Date();
        if (dueCheck < issuedCheck) return { success: false, error: 'The due date cannot be before the date issued.' };
      }
      var isNonMember    = formData.isNonMember === true || formData.isNonMember === 'true';
      var memberId       = isNonMember ? _upsertNonMemberContact_(formData, adminName) : formData.memberId;
      var memberName     = isNonMember ? formData.nonMemberName : formData.memberName;
      var notes;
      if (isNonMember) {
        var guarantorNote;
        if (formData.guarantorType === 'member' && formData.guarantorId) {
          guarantorNote = 'Guarantor: ' + _getMemberNameById_(formData.guarantorId) + ' (' + formData.guarantorId + ').';
        } else if (formData.guarantorType === 'custom' && formData.guarantorName) {
          guarantorNote = 'Guarantor (not a group member): ' + formData.guarantorName + ', Phone: ' + (formData.guarantorPhone || 'N/A') + '.';
        } else {
          guarantorNote = 'Guarantor: Not yet added — use "Add Guarantor" on this loan in the Loans tab to set one.';
        }
        notes = 'Non-Member Loan. Phone: ' + (formData.nonMemberPhone || 'N/A') + '. ' + guarantorNote;
      } else {
        notes = formData.notes || '';
      }
      if (formData.agreementRef) {
        notes += (notes ? ' ' : '') + 'Agreement Ref: ' + formData.agreementRef + '.';
      }

      {
        // Runs for members AND non-members now - previously non-member loans
        // skipped this entirely, so one contact could stack unlimited loans.
        var loansData = _getSheet_('LOANS').getDataRange().getValues();
        for (var li = 1; li < loansData.length; li++) {
          if (String(loansData[li][2]).trim() === String(memberId).trim()) {
            var loanStatus = String(loansData[li][11] || '');
            if (loanStatus === 'Active' || loanStatus === 'Partial' || loanStatus === 'Overdue') {
              return { success: false,
                error: 'This borrower already has an outstanding loan (' + loansData[li][0] +
                  ', balance: GHS ' + (parseFloat(loansData[li][9]) || 0).toFixed(2) +
                  '). The existing loan must be fully repaid before a new one can be issued.' };
            }
          }
        }
      }

      if (!isNonMember) {
        var _mRow = _memberIndex_()[String(formData.memberId || '').trim()];
        if (!_mRow) return { success: false, error: 'Member ' + formData.memberId + ' was not found.' };
        var memberContrib = _heldSavings_(formData.memberId);
        var _rawLimitPct = parseFloat(_getSetting_('Loan Limit %'));
        var limitPct     = isNaN(_rawLimitPct) ? 0.8 : _rawLimitPct / 100;
        var loanLimit  = memberContrib * limitPct;
        // Was `if (loanLimit > 0 && ...)`, which SKIPPED the check entirely for
        // members with zero contributions - the least eligible borrowers faced
        // no limit at all. Now the limit always applies when one is configured.
        if (limitPct > 0 && totalRepayable > loanLimit) {
          return { success: false,
            error: 'Total repayable (GHS ' + totalRepayable.toFixed(2) + ') exceeds the ' +
              (limitPct * 100) + '% loan limit of GHS ' + loanLimit.toFixed(2) +
              ' for this member (savings held: GHS ' + memberContrib.toFixed(2) + ').' +
              (memberContrib <= 0 ? ' This member has no recorded contributions yet, so they have no borrowing capacity.' : '') };
        }
      }

      _getSheet_('LOANS').appendRow([
        loanId, formData.dateIssued, memberId, memberName,
        principal, interestRate, interestAmt, totalRepayable, 0, totalRepayable,
        dueDate, 'Active', notes, '', '', '', '', repaymentMethod, tenureMonths || ''
      ]);
      if (formData.agreementRef) _linkAgreementToLoan_(formData.agreementRef, loanId, memberId, memberName);

      if (schedule) {
        // One ID scan + one batched write, instead of _autoId() (a sheet read)
        // and appendRow() (a round-trip) per installment.
        var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
        var schedBase = parseInt(String(_autoId_('MONTHLY_SPLIT_PAYMENTS', 'SCH-', 1)).substring(4), 10) || 1;
        var mspRows = schedule.schedule.map(function(inst, k) {
          return [
            'SCH-' + String(schedBase + k).padStart(3, '0'), loanId, memberId, inst.installment,
            inst.periodStart, inst.periodEnd, inst.dueDate,
            inst.interest, inst.principal, inst.totalPayable, inst.remainingBalance,
            'Pending', '', '', ''
          ];
        });
        if (mspRows.length) {
          mspSheet.getRange(mspSheet.getLastRow() + 1, 1, mspRows.length, mspRows[0].length).setValues(mspRows);
        }
      }

      // Mark the source application as Issued. Prefer the explicit appId
      // (set via the "Issue Loan" quick-link); fall back to the member's
      // most recent Approved application with a matching principal.
      if (!isNonMember) {
        try {
          var laSheet = _getSheet_('LOAN APPLICATIONS');
          var laData  = laSheet.getDataRange().getValues();
          var matchedRow = -1;
          var appIdWasGiven = !!formData.appId;

          // Only trust an appId that belongs to this member and is still
          // Approved — guards against a stale appId marking the wrong
          // application as Issued.
          if (appIdWasGiven) {
            for (var ai = 1; ai < laData.length; ai++) {
              if (String(laData[ai][0]) === String(formData.appId) &&
                  String(laData[ai][2]) === String(formData.memberId) &&
                  laData[ai][7] === 'Approved') { matchedRow = ai; break; }
            }
          }

          // Only guess by member+amount when no appId was given at all.
          // A given-but-invalid appId leaves applications untouched.
          if (matchedRow === -1 && !appIdWasGiven) {
            var bestDate = null;
            for (var aj = 1; aj < laData.length; aj++) {
              var rowMemberId = String(laData[aj][2]);
              var rowStatus   = laData[aj][7];
              var rowAmount   = parseFloat(laData[aj][4]) || 0;
              if (rowMemberId !== formData.memberId) continue;
              if (rowStatus !== 'Approved') continue;
              if (Math.abs(rowAmount - principal) > 0.01) continue;
              var rowDate = _safeDate_(laData[aj][1]);
              if (!bestDate || (rowDate && rowDate > bestDate)) {
                bestDate = rowDate;
                matchedRow = aj;
              }
            }
          }

          if (matchedRow !== -1) {
            laSheet.getRange(matchedRow + 1, 8).setValue('Issued');
          }
        } catch(e) { Logger.log('Could not update loan application status: ' + e.message); }
      }

      if (!isNonMember) {
        _invalidateMemberIndex_();
        _adjustMemberBalance_(formData.memberId, 'loanBalance', totalRepayable, false);
        var email2 = _getMemberEmail_(formData.memberId);
        if (email2) {
          try {
            sendLoanDisbursementEmail_({ email:email2, name:formData.memberName,
              memberId:formData.memberId, loanId:loanId, principal:principal,
              interestRate:interestRate, interestAmount:interestAmt,
              totalRepayable:totalRepayable, dueDate:_fmtDate_(formData.dueDate) });
          } catch(e) { _logEmailFailure_('Loan Disbursement', email2, formData.memberId, e.message); }
        }
      }
      // SMS goes out for both members and non-members — it's the only
      // channel a non-member has on file.
      var loanContact = _getLoanContactInfo_(memberId);
      if (loanContact && loanContact.phone) {
        _sendSms_(loanContact.phone, sms_loanIssued_({formData: formData, loanId: loanId, memberName: memberName, principal: principal, totalRepayable: totalRepayable}), 'Loan Disbursement', memberId, adminName);
      }
      _logAction_('LOAN_ISSUED', loanId + ' — ' + memberName + ' GHS ' + principal.toFixed(2) +
        (isNonMember ? ' (Non-Member)' : ''), adminName);
      _invalidateDashboardCache_();
      return { success: true, loanId: loanId, memberId: memberId };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// Attaches a guarantor to a non-member loan issued with "Add Later".
// Replaces the placeholder Notes text with the same guarantor format
// (and "contact of record only" language) issueLoan() uses.
// ── Loan rescheduling and top-up ─────────────────────────────────────────────
// Both act on an existing outstanding One-Time loan, keep the loan row, the
// member's loanBalance and the audit trail in step, and need the LOANS
// permission. Monthly Split loans have an installment ledger and are refused.
function _loanForChange_(data, loanId) {
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(loanId || '').trim()) return i;
  }
  return -1;
}
function _loanChangeCheck_(row) {
  var st = String(row[11] || '');
  if (st !== 'Active' && st !== 'Partial' && st !== 'Overdue') return 'Only an outstanding loan can be changed (this one is ' + (st || 'unknown') + ').';
  if (String(row[17] || '') === 'Monthly Split') return 'This is a Monthly Split loan. Its installments are fixed by the agreement, so it cannot be rescheduled or topped up here.';
  return '';
}
function _isoDay_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function _noteAppend_(old, line) { return (old ? String(old) + ' ' : '') + line; }

function rescheduleLoan(sessionToken, loanId, newDueDate, reason) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    return _withLock_(function() {
      var sheet = _getSheet_('LOANS'), data = sheet.getDataRange().getValues();
      var i = _loanForChange_(data, loanId);
      if (i === -1) return { success: false, error: 'Loan ' + loanId + ' was not found.' };
      var row = data[i], bad = _loanChangeCheck_(row);
      if (bad) return { success: false, error: bad };
      var nd = _safeDate_(newDueDate);
      if (!nd) return { success: false, error: 'Pick a valid new due date.' };
      var issued = _safeDate_(row[1]), oldDue = _safeDate_(row[10]);
      if (issued && nd < issued) return { success: false, error: 'The new due date cannot be before the date the loan was issued.' };
      if (oldDue && _isoDay_(nd) === _isoDay_(oldDue)) return { success: false, error: 'That is already the due date.' };
      var why = String(reason || '').replace(/\s+/g, ' ').trim().slice(0, 140);
      if (!why) return { success: false, error: 'Give a short reason for the change.' };
      var today = new Date(); today.setHours(0, 0, 0, 0);
      var paid = parseFloat(row[8]) || 0;
      var oldStatus = String(row[11]);
      var newStatus = oldStatus;
      if (oldStatus === 'Overdue' && nd >= today) newStatus = paid > 0 ? 'Partial' : 'Active';
      var oldTxt = _fmtDate_(row[10]), newTxt = _fmtDate_(nd);
      sheet.getRange(i + 1, 11).setValue(_isoDay_(nd));
      if (newStatus !== oldStatus) sheet.getRange(i + 1, 12).setValue(newStatus);
      // Restart the overdue-notice schedule from the new due date.
      if (nd >= today) sheet.getRange(i + 1, 17).setValue('');
      sheet.getRange(i + 1, 13).setValue(_noteAppend_(row[12], 'Rescheduled ' + _fmtDate_(new Date()) + ': due ' + oldTxt + ' to ' + newTxt + ' (' + why + ') by ' + _admin.name + '.'));
      var contact = _getLoanContactInfo_(String(row[2]).trim());
      if (contact && contact.phone) {
        var rsBal = (parseFloat(row[9]) || 0).toFixed(2), rsName = row[3] || '';
        _sendSms_(contact.phone, sms_loanRescheduled_({loanId: loanId, newTxt: newTxt, oldTxt: oldTxt, rsBal: rsBal, rsName: rsName}), 'Loan Rescheduled', row[2], _admin.name);
      }
      _logAction_('LOAN_RESCHEDULED', loanId + ' — due ' + oldTxt + ' to ' + newTxt + ' (' + why + ')', _admin.name);
      _invalidateDashboardCache_();
      return { success: true, loanId: loanId, dueDate: newTxt, status: newStatus,
        note: (parseFloat(row[9]) > 0 && oldStatus === 'Overdue') ? 'Penalties and default interest already charged are kept; use Penalties to waive them if needed.' : '' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function topUpLoan(sessionToken, loanId, amount, interestRate, newDueDate, reason) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    return _withLock_(function() {
      var sheet = _getSheet_('LOANS'), data = sheet.getDataRange().getValues();
      var i = _loanForChange_(data, loanId);
      if (i === -1) return { success: false, error: 'Loan ' + loanId + ' was not found.' };
      var row = data[i], bad = _loanChangeCheck_(row);
      if (bad) return { success: false, error: bad };
      var add = _money_(amount, 'Top-up amount');
      var rate = (interestRate === '' || interestRate === null || interestRate === undefined)
        ? (parseFloat(row[5]) || 0) : _money_(interestRate, 'Interest rate', { allowZero: true, max: 100 });
      var why = String(reason || '').replace(/\s+/g, ' ').trim().slice(0, 140);
      if (!why) return { success: false, error: 'Give a short reason for the top-up.' };
      var today = new Date(); today.setHours(0, 0, 0, 0);
      var nd = null;
      if (newDueDate) {
        nd = _safeDate_(newDueDate);
        if (!nd) return { success: false, error: 'The new due date is not valid.' };
        if (nd < today) return { success: false, error: 'The new due date cannot be in the past.' };
      }
      var oldStatus = String(row[11]);
      if (oldStatus === 'Overdue' && !nd) return { success: false, error: 'This loan is overdue. Set a new due date with the top-up (or reschedule it first).' };

      var principal = parseFloat(row[4]) || 0, interest = parseFloat(row[6]) || 0;
      var total = parseFloat(row[7]) || 0, paid = parseFloat(row[8]) || 0, bal = parseFloat(row[9]) || 0;
      var addInterest = Math.round(add * rate) / 100;
      var addTotal = Math.round((add + addInterest) * 100) / 100;
      var nPrincipal = Math.round((principal + add) * 100) / 100;
      var nInterest = Math.round((interest + addInterest) * 100) / 100;
      var nTotal = Math.round((total + addTotal) * 100) / 100;
      var nBal = Math.round((bal + addTotal) * 100) / 100;
      var nRate = nPrincipal > 0 ? Math.round(nInterest / nPrincipal * 10000) / 100 : rate;

      var memberId = String(row[2]).trim(), isNM = memberId.indexOf('NM-') === 0;
      if (!isNM) {
        var m = _memberIndex_()[memberId];
        if (!m) return { success: false, error: 'Member ' + memberId + ' was not found.' };
        var contrib = _heldSavings_(memberId);
        var rawPct = parseFloat(_getSetting_('Loan Limit %'));
        var limitPct = isNaN(rawPct) ? 0.8 : rawPct / 100;
        var limit = contrib * limitPct;
        if (limitPct > 0 && nTotal > limit) {
          return { success: false, error: 'After the top-up the total repayable would be GHS ' + nTotal.toFixed(2) +
            ', above this member\'s ' + (limitPct * 100) + '% loan limit of GHS ' + limit.toFixed(2) + '.' };
        }
      }

      sheet.getRange(i + 1, 5, 1, 6).setValues([[nPrincipal, nRate, nInterest, nTotal, paid, nBal]]);
      var newStatus = oldStatus;
      if (nd) {
        sheet.getRange(i + 1, 11).setValue(_isoDay_(nd));
        sheet.getRange(i + 1, 17).setValue('');
        if (oldStatus === 'Overdue') newStatus = paid > 0 ? 'Partial' : 'Active';
      }
      if (newStatus !== oldStatus) sheet.getRange(i + 1, 12).setValue(newStatus);
      sheet.getRange(i + 1, 13).setValue(_noteAppend_(row[12], 'Top-up ' + _fmtDate_(new Date()) + ': +GHS ' + add.toFixed(2) + ' principal at ' + rate + '% (+GHS ' + addTotal.toFixed(2) + ' repayable)' + (nd ? ', new due date ' + _fmtDate_(nd) : '') + ' (' + why + ') by ' + _admin.name + '.'));
      if (!isNM) {
        _invalidateMemberIndex_();
        _adjustMemberBalance_(memberId, 'loanBalance', addTotal, false);
      }
      var contact = _getLoanContactInfo_(memberId);
      if (contact && contact.phone) {
        var tuName = row[3] || '', tuDue = nd ? _fmtDate_(nd) : _fmtDate_(row[10]);
        _sendSms_(contact.phone, sms_loanTopUp_({add: add, loanId: loanId, nBal: nBal, tuDue: tuDue, tuName: tuName}), 'Loan Top-up', memberId, _admin.name);
      }
      _logAction_('LOAN_TOPUP', loanId + ' — +GHS ' + add.toFixed(2) + ' at ' + rate + '% (' + why + ')', _admin.name);
      _invalidateDashboardCache_();
      return { success: true, loanId: loanId, added: add, addedRepayable: addTotal, newBalance: nBal, newTotal: nTotal, status: newStatus };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function setLoanGuarantor() { return _locked_(_setLoanGuarantor_unlocked_, arguments); }
function _setLoanGuarantor_unlocked_(sessionToken, loanId, guarantorType, guarantorIdOrName, guarantorPhone) {
  // Changes the recorded guarantor on a loan - a lending decision, not data entry.
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var sheet = _getSheet_('LOANS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === loanId) {
        var guarantorNote;
        if (guarantorType === 'member') {
          if (!guarantorIdOrName) return { success: false, error: 'Please select a guarantor.' };
          guarantorNote = 'Guarantor: ' + _getMemberNameById_(guarantorIdOrName) + ' (' + guarantorIdOrName + ').';
        } else if (guarantorType === 'custom') {
          if (!guarantorIdOrName || !guarantorPhone) return { success: false, error: 'Guarantor name and phone are required.' };
          guarantorNote = 'Guarantor (not a group member): ' + guarantorIdOrName + ', Phone: ' + guarantorPhone + '.';
        } else {
          return { success: false, error: 'Unknown guarantor type.' };
        }

        var notes = String(data[i][12] || '');
        var placeholder = /Guarantor: Not yet added[^.]*\./;
        notes = placeholder.test(notes) ? notes.replace(placeholder, guarantorNote) : (notes ? notes + ' ' : '') + guarantorNote;
        sheet.getRange(i + 1, 13).setValue(notes);

        // Refresh the NON_MEMBERS contact's Guarantor Name directly by ID
        // (not via _upsertNonMemberContact, which matches by phone).
        var memberId = data[i][2];
        if (String(memberId).indexOf('NM-') === 0) {
          try {
            var nmSheet = _getSheet_('NON_MEMBERS');
            var nmData  = nmSheet.getDataRange().getValues();
            for (var j = 1; j < nmData.length; j++) {
              if (nmData[j][0] === memberId) {
                var gName = guarantorType === 'member' ? _getMemberNameById_(guarantorIdOrName) : guarantorIdOrName + ' (custom)';
                nmSheet.getRange(j + 1, 4).setValue(gName);
                break;
              }
            }
          } catch (e) { /* NON_MEMBERS sheet not present — non-fatal */ }
        }

        _logAction_('GUARANTOR_SET', 'Loan ' + loanId + ': ' + guarantorNote, _admin.name);
        return { success: true };
      }
    }
    return { success: false, error: 'Loan not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function voidLoan(sessionToken, loanId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a loan.' };
    }
    return _withLock_(function() {
      var sheet = _getSheet_('LOANS');
      var data  = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === loanId) {
          if (data[i][11] === 'Voided') {
            return { success: false, error: 'This loan has already been voided.' };
          }
          var amountRepaid = parseFloat(data[i][8]) || 0;
          if (amountRepaid > 0) {
            return { success: false, error: 'This loan already has repayments recorded against it, ' +
              'so it can\'t be safely voided automatically. Use Balance Correction on the member ' +
              'instead, and adjust the loan\'s notes manually to record what happened.' };
          }
          var memberId       = data[i][2];
          var totalRepayable = parseFloat(data[i][7]) || 0;
          var isNonMember     = String(memberId).indexOf('NM-') === 0;

          sheet.getRange(i + 1, 12).setValue('Voided');
          sheet.getRange(i + 1, 14).setValue(reason);

          // Voiding a Monthly Split loan used to leave its MONTHLY_SPLIT_PAYMENTS
          // rows on 'Pending', so the installments kept showing in the tab and
          // resendInstallmentReminder() kept chasing a cancelled loan.
          try {
            var mspS = _ss_().getSheetByName('MONTHLY_SPLIT_PAYMENTS');
            if (mspS && mspS.getLastRow() > 1) {
              var mspD = mspS.getDataRange().getValues();
              for (var mi2 = 1; mi2 < mspD.length; mi2++) {
                if (String(mspD[mi2][1]).trim() === String(loanId).trim() && mspD[mi2][11] !== 'Paid') {
                  mspS.getRange(mi2 + 1, 12).setValue('Voided');
                }
              }
            }
          } catch (e) { Logger.log('Could not void installment rows for ' + loanId + ': ' + e.message); }

          // The loan never existed, so its unpaid auto "Loan Default" penalty
          // and unpaid default-interest charges go with it. Paid ones are kept:
          // that money was received and is handled case by case.
          try {
            var penS = _getSheet_('PENALTIES'), penD = penS.getDataRange().getValues();
            for (var pv = 1; pv < penD.length; pv++) {
              if (penD[pv][4] === 'Loan Default' && penD[pv][6] === 'Unpaid' &&
                  String(penD[pv][7]) === ('Auto-applied: Loan ' + loanId + ' overdue')) {
                penS.getRange(pv + 1, 7).setValue('Voided');
                penS.getRange(pv + 1, 9).setValue('Loan ' + loanId + ' voided: ' + reason);
              }
            }
            var diS = _ss_().getSheetByName('LOAN_DEFAULT_INTEREST');
            if (diS && diS.getLastRow() > 1) {
              var diD = diS.getDataRange().getValues();
              for (var dv = 1; dv < diD.length; dv++) {
                if (String(diD[dv][2]) === String(loanId) && diD[dv][10] !== 'Paid' && diD[dv][10] !== 'Voided') {
                  diS.getRange(dv + 1, 11).setValue('Voided');
                }
              }
            }
          } catch (e) { Logger.log('Could not void charges for ' + loanId + ': ' + e.message); }

          if (isNonMember) {
            _syncNonMemberContactStatus_(memberId, 'Voided');
          }

          if (!isNonMember) {
            _adjustMemberBalance_(memberId, 'loanBalance', -totalRepayable, true);

            // Revert the source application back to Approved so it isn't
            // stuck at "Issued" for a voided loan. Same match logic as issueLoan().
            try {
              var laSheet = _getSheet_('LOAN APPLICATIONS');
              var laData  = laSheet.getDataRange().getValues();
              var principalAtVoid = parseFloat(data[i][4]) || 0;
              var matchedRow = -1;
              var bestDate = null;
              for (var ak = 1; ak < laData.length; ak++) {
                if (String(laData[ak][2]) !== memberId) continue;
                if (laData[ak][7] !== 'Issued') continue;
                if (Math.abs((parseFloat(laData[ak][4]) || 0) - principalAtVoid) > 0.01) continue;
                var rowDate = _safeDate_(laData[ak][1]);
                if (!bestDate || (rowDate && rowDate > bestDate)) {
                  bestDate = rowDate;
                  matchedRow = ak;
                }
              }
              if (matchedRow !== -1) {
                laSheet.getRange(matchedRow + 1, 8).setValue('Approved');
                laSheet.getRange(matchedRow + 1, 11).setValue(
                  (laData[matchedRow][10] ? laData[matchedRow][10] + ' | ' : '') +
                  'Loan ' + loanId + ' was voided: ' + reason
                );
              }
            } catch (e) { Logger.log('Could not revert application status on void: ' + e.message); }
          }

          _logAction_('LOAN_VOIDED', loanId + ' — ' + data[i][3] +
            ' GHS ' + totalRepayable.toFixed(2) + ' | Reason: ' + reason, adminName);
          _invalidateDashboardCache_();
          return { success: true };
        }
      }
      return { success: false, error: 'Loan not found.' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function _autoNonMemberId_() {
  var max = 0;
  function scan(sheetName, col) {
    var sheet = _ss_().getSheetByName(sheetName);
    if (!sheet) return;
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var v = String(data[i][col]);
      if (v.indexOf('NM-') === 0) {
        var n = parseInt(v.replace('NM-',''),10);
        if (!isNaN(n) && n > max) max = n;
      }
    }
  }
  scan('LOANS', 2);       // Member ID column on existing loan rows
  scan('NON_MEMBERS', 0); // NonMember ID column, in case a contact was added with no loan yet
  return 'NM-' + String(max + 1).padStart(3, '0');
}

// Looks up a NON_MEMBERS contact by phone, refreshing details if found or
// creating a new row otherwise — called from issueLoan() so NON_MEMBERS
// stays in sync automatically.
// Syncs NON_MEMBERS.Status with their loan's status — called from every
// place a loan's status changes. No-op (never throws) if there's no
// matching non-member row.
function _syncNonMemberContactStatus_(memberId, status) {
  try {
    if (String(memberId).indexOf('NM-') !== 0) return;
    var sheet = _getSheet_('NON_MEMBERS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === memberId) {
        sheet.getRange(i + 1, 7).setValue(status); // column G = Status
        return;
      }
    }
  } catch (e) {
    Logger.log('_syncNonMemberContactStatus failed for ' + memberId + ': ' + e.message);
  }
}

function _upsertNonMemberContact_(formData, adminName) {
  var sheet = _getSheet_('NON_MEMBERS');
  var data  = sheet.getDataRange().getValues();
  var phone = _normalizePhone_(formData.nonMemberPhone || '');
  var name  = formData.nonMemberName || '';
  var guarantorName = '';
  if (formData.guarantorType === 'member' && formData.guarantorId) {
    guarantorName = _getMemberNameById_(formData.guarantorId);
  } else if (formData.guarantorType === 'custom' && formData.guarantorName) {
    guarantorName = formData.guarantorName + ' (custom)';
  }
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  if (phone) {
    for (var i = 1; i < data.length; i++) {
      if (_normalizePhone_(String(data[i][2])) === phone) {
        var rowNum = i + 1;
        // Refresh name/guarantor on each new loan — a changed detail is
        // more likely a correction than a different person.
        sheet.getRange(rowNum, 2).setValue(name);
        if (guarantorName) sheet.getRange(rowNum, 4).setValue(guarantorName);
        sheet.getRange(rowNum, 7).setValue('Active');
        return data[i][0];
      }
    }
  }

  var nonMemberId = _autoNonMemberId_();
  sheet.appendRow([
    nonMemberId, name, formData.nonMemberPhone || '', guarantorName, today, adminName, 'Active', ''
  ]);
  return nonMemberId;
}

// Non-member contacts for the SMS Center recipient picker — no email,
// non-members are SMS-only.
function getNonMemberContacts(sessionToken) {
  // Full name + phone list of non-member borrowers.
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('NON_MEMBERS').getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        id:     data[i][0],
        name:   data[i][1],
        phone:  data[i][2],
        status: data[i][6] || 'Active'
      });
    }
    return { success: true, contacts: out };
  } catch (err) { return { success: false, error: err.message }; }
}

// Bulk SMS to non-member contacts, mirroring sendCustomEmail()'s shape.
function sendCustomSms(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;

    var message    = (payload.message || '').trim();
    var recipients = payload.recipients || [];

    if (!message) return { success: false, error: 'Please write a message.' };
    if (!recipients.length) return { success: false, error: 'Please select at least one recipient.' };
    if (message.length > 459) return { success: false, error: 'Message is too long (max ~3 SMS segments, 459 characters).' };

    // Same rate-limit reasoning as sendCustomEmail: cap a single click so
    // it can't silently burn through the whole Arkesel SMS balance.
    var batch = recipients.slice(0, 50);
    var sent = 0, failed = 0;
    batch.forEach(function(r) {
      if (!r.phone) { failed++; return; }
      var res = _sendSms_(r.phone, message, 'Bulk SMS', r.id, adminName);
      if (res.success) sent++; else failed++;
    });

    _logAction_('CUSTOM_SMS_SENT',
      sent + ' sent, ' + failed + ' failed. "' + message.substring(0, 60) + (message.length > 60 ? '…' : '') + '"', adminName);

    return { success: true, sent: sent, failed: failed };
  } catch (err) { return { success: false, error: err.message }; }
}

function getDefaultInterestRate(sessionToken) {
  if (!_requireAdminSession_(sessionToken)) return { success: false, sessionExpired: true };
  return _getDefaultInterestRateCore_();
}
function _getDefaultInterestRateCore_() {
  var raw = parseFloat(_getSetting_('Interest Rate Default %'));
  return { rate: isNaN(raw) ? 10 : raw };
}

function getDefaultPenaltyRate(sessionToken) {
  if (!_requireAdminSession_(sessionToken)) return { success: false, sessionExpired: true };
  return _getDefaultPenaltyRateCore_();
}
function _getDefaultPenaltyRateCore_() {
  var raw = parseFloat(_getSetting_('Penalty Rate %'));
  return { rate: isNaN(raw) ? 15 : raw };
}

// ── Projected Earnings settings ──────────────────────────────────────────────
// The calculation itself lives in the Member Portal project (MemberPortal.gs)
// since that's what has the member session to compute a single member's
// figures for. This side only owns the ON/OFF/AUTO visibility switch — the
// AUTO cycle logic below is duplicated there (_peVisibleNow) since the two
// are separate Apps Script projects with no shared library. Keep both in
// sync if this ever changes.
function _projectedEarningsAutoVisibleNow_() {
  var anchorRaw = _getSetting_('Projected Earnings Auto Anchor Date');
  var anchor = anchorRaw ? new Date(anchorRaw) : new Date();
  anchor.setHours(0, 0, 0, 0);
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var daysSinceAnchor = Math.floor((today - anchor) / 86400000);
  if (daysSinceAnchor < 0) return true;
  return (Math.floor(daysSinceAnchor / 3) % 2) === 0; // 3 days on, 3 days off, repeating
}
function _projectedEarningsVisibleNow_() {
  var mode = String(_getSetting_('Projected Earnings Visibility Mode') || 'AUTO').toUpperCase();
  if (mode === 'ON') return true;
  if (mode === 'OFF') return false;
  return _projectedEarningsAutoVisibleNow_();
}

function getProjectedEarningsSettings(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
  if (!_admin) return { success: false, sessionExpired: true };
  var raw = parseFloat(_getSetting_('Projected Earnings Rate %'));
  return {
    success:    true,
    mode:       String(_getSetting_('Projected Earnings Visibility Mode') || 'AUTO').toUpperCase(),
    rate:       isNaN(raw) ? 10 : raw,
    visibleNow: _projectedEarningsVisibleNow_()
  };
}

// Compounding-freeze date only — never touches Rate %, Visibility Mode, or
// the Auto Anchor Date. Empty string clears the cutoff (compounding never
// freezes).
// ── Projected Earnings liability report ──────────────────────────────────
// Revenue sharing by savings. Duplicates the model in MemberPortal.gs
// (_peRevenue / _peSavingsByMember) - separate Apps Script projects, no shared
// library - keep both in sync if the rules ever change:
//   total revenue = interest on fully repaid loans + penalties paid
//   revenue is split in two equal halves: one kept for other purposes, one
//   shared among members
//   member earnings = (member savings / total savings of all members) x shared half
var PE_SHARE_OF_REVENUE = 0.5;

function _peModelAdmin_(ss, year) {
  // Earnings belong to one year: that year's revenue shared by that year's
  // savings. An all-time model paid the same revenue out again every year,
  // and again through dividends. Revenue counts when it is received:
  // a loan's interest in the year its final repayment landed, a penalty in
  // the year it was charged (paid ones only).
  year = parseInt(year, 10) || new Date().getFullYear();
  function yr(v) { var d = _safeDate_(v); return d ? d.getFullYear() : null; }
  var lastPay = {};
  var repSheet = ss.getSheetByName('REPAYMENTS');
  var reps = repSheet ? repSheet.getDataRange().getValues() : [];
  for (var r = 1; r < reps.length; r++) {
    if (reps[r][8] === true || reps[r][8] === 'TRUE') continue;
    var d = _safeDate_(reps[r][1]), lid = String(reps[r][2]).trim();
    if (d && (!lastPay[lid] || d > lastPay[lid])) lastPay[lid] = d;
  }
  var interest = 0, penalties = 0;
  var loanSheet = ss.getSheetByName('LOANS');
  var loans = loanSheet ? loanSheet.getDataRange().getValues() : [];
  for (var i = 1; i < loans.length; i++) {
    if (loans[i][11] !== 'Paid') continue;
    var settled = lastPay[String(loans[i][0]).trim()] || _safeDate_(loans[i][1]);
    if (settled && settled.getFullYear() === year) interest += parseFloat(loans[i][6]) || 0;
  }
  var penSheet = ss.getSheetByName('PENALTIES');
  var pens = penSheet ? penSheet.getDataRange().getValues() : [];
  for (var p = 1; p < pens.length; p++) {
    if (pens[p][6] === 'Paid' && yr(pens[p][1]) === year) penalties += parseFloat(pens[p][5]) || 0;
  }
  var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
  var data = contribSheet ? contribSheet.getDataRange().getValues() : [];
  var byMember = {}, totalSavings = 0;
  for (var c = 1; c < data.length; c++) {
    var row = data[c];
    if (row[8] === true || row[8] === 'TRUE') continue; // voided
    if (yr(row[1]) !== year) continue;
    var amount = parseFloat(row[4]) || 0;
    var mid = String(row[2]).trim();
    if (amount <= 0 || !mid) continue;
    byMember[mid] = (byMember[mid] || 0) + amount;
    totalSavings += amount;
  }
  // Dividends already paid out of this year's earnings.
  var divPaid = {};
  var divSheet = ss.getSheetByName('DIVIDENDS');
  var divs = divSheet ? divSheet.getDataRange().getValues() : [];
  for (var v = 1; v < divs.length; v++) {
    if (_isVoidFlag_(divs[v][9]) || parseInt(divs[v][5], 10) !== year) continue;
    var dm = String(divs[v][2]).trim();
    divPaid[dm] = (divPaid[dm] || 0) + (parseFloat(divs[v][4]) || 0);
  }
  var revenue = Math.round((interest + penalties) * 100) / 100;
  return { year: year, revenue: revenue, sharedPool: revenue * PE_SHARE_OF_REVENUE, byMember: byMember,
           totalSavings: totalSavings, dividendsPaid: divPaid };
}

// A member's full share of the year's earnings, before any dividend.
function _peGrossFor_(model, memberId) {
  var mine = model.byMember[memberId] || 0;
  if (model.totalSavings <= 0) return 0;
  return Math.round(model.sharedPool * (mine / model.totalSavings) * 100) / 100;
}

// What is still owed: the share minus dividends already paid from it.
function _peEarningFor_(model, memberId) {
  var paid = (model.dividendsPaid && model.dividendsPaid[memberId]) || 0;
  return Math.max(0, Math.round((_peGrossFor_(model, memberId) - paid) * 100) / 100);
}


// Same visibility gate as the Overview tab — any logged-in admin, no extra
// permission — since this is informational and non-destructive.
function getProjectedEarningsLiabilityReport(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var ss = _ss_();
    var model = _peModelAdmin_(ss);

    var membersSheet = ss.getSheetByName('MEMBERS');
    var mData = membersSheet ? membersSheet.getDataRange().getValues() : [];
    var nameById = {};
    for (var i = 1; i < mData.length; i++) nameById[String(mData[i][0]).trim()] = mData[i][1];

    var rows = [];
    var totalLiability = 0;
    Object.keys(model.byMember).forEach(function(mid) {
      var earnings = _peEarningFor_(model, mid);
      totalLiability += earnings;
      rows.push({
        memberId: mid,
        name: nameById[mid] || mid,
        totalContributions: Math.round(model.byMember[mid] * 100) / 100,
        sharePct: model.totalSavings > 0 ? Math.round(model.byMember[mid] / model.totalSavings * 1000) / 10 : 0,
        accruedEarnings: earnings
      });
    });
    rows.sort(function(a, b) { return b.accruedEarnings - a.accruedEarnings; });

    return {
      success:             true,
      totalLiability:      Math.round(totalLiability * 100) / 100,
      totalContributions:  Math.round(model.totalSavings * 100) / 100,
      totalRevenue:        Math.round(model.revenue * 100) / 100,
      sharedPool:          Math.round(model.sharedPool * 100) / 100,
      year:                model.year,
      keptBack:            Math.round((model.revenue - model.sharedPool) * 100) / 100,
      memberCount:         rows.length,
      members:             rows,
      trend:               []
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// Admin-facing switch only — never touches the Anchor Date, so the
// underlying 3-day cycle keeps running in the background the whole time
// a mode override is in effect. Switching back to AUTO just re-reads
// wherever that cycle currently sits rather than restarting it.
function updateProjectedEarningsMode(sessionToken, mode) {
  var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
  if (!_admin) return { success: false, sessionExpired: true };
  mode = String(mode || '').toUpperCase();
  if (['ON', 'OFF', 'AUTO'].indexOf(mode) === -1) return { success: false, error: 'Invalid mode.' };

  var sheet = _getSheet_('SETTINGS');
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'Projected Earnings Visibility Mode') {
      sheet.getRange(i + 1, 2).setValue(mode);
      _SETTINGS_CACHE = null; // this execution's cache only; each request gets a fresh one anyway
      _logAction_('Set Projected Earnings visibility', mode, _admin.name);
      return { success: true, mode: mode, visibleNow: _projectedEarningsVisibleNow_() };
    }
  }
  return { success: false, error: '"Projected Earnings Visibility Mode" not found in SETTINGS — run addNewFeatureSheets() once.' };
}

function getPortalUrl(sessionToken) {
  if (!_requireAdminSession_(sessionToken)) return { success: false, sessionExpired: true };
  return { url: MEMBER_PORTAL_URL };
}

// ── Overdue penalties ────────────────────────────────────────────────────────

// Manual entry point (the Admin Dashboard's "Apply Overdue Penalties"
// button) — requires a valid admin session.
function applyOverdueLoanPenalties(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
  var adminName = _admin.name;
  return _applyOverdueLoanPenaltiesCore_(adminName);
}

// Automated entry point for the daily trigger (no admin session to check).
//
// Overdue schedule: day 1 & 4 = grace-period warning SMS, no penalty yet.
// Day 5 = grace over — one-time "Loan Default" penalty applied plus the
// first escalation SMS. Every 3 days after = another escalation SMS.
// Column Q (Last Overdue Notice Date) makes every stage idempotent.
function _applyOverdueLoanPenaltiesCore_(adminNameForLog) {
  // Wrapped in the script lock: the daily trigger and the manual "Apply Overdue
  // Penalties" button could previously run concurrently, and because the
  // duplicate check reads a snapshot of PENALTIES taken before the loop, both
  // runs could apply the same penalty twice.
  return _withLock_(function() { return _applyOverdueLoanPenaltiesUnlocked_(adminNameForLog); });
}

function _applyOverdueLoanPenaltiesUnlocked_(adminNameForLog) {
  try {
    var loansSheet = _getSheet_('LOANS');
    var penSheet   = _getSheet_('PENALTIES');
    var today      = new Date(); today.setHours(0,0,0,0);
    var todayStr   = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var _rawPenRate= parseFloat(_getSetting_('Penalty Rate %'));
    var penRate    = isNaN(_rawPenRate) ? 0.15 : _rawPenRate / 100;
    var GRACE_DAYS = 4;
    var loansData  = loansSheet.getDataRange().getValues();
    var penData    = penSheet.getDataRange().getValues();
    var applied    = 0;
    var penaltyRunTruncated = false;
    var PENALTY_TIME_BUDGET_MS = 240000;
    var penStartedAt = Date.now();

    // Default-interest picture for the escalation SMS: what interest is still
    // unpaid per loan, and when the next charge lands. Built once per run from
    // the same traversal the charging engine uses, so the figures can't drift.
    // If the default-interest sheets aren't set up, the SMS simply omits them.
    var escDiData = null, escTargets = [];
    try {
      var _escDiSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
      var _escMspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
      if (_escDiSheet && _escMspSheet) {
        escDiData = _escDiSheet.getDataRange().getValues();
        escTargets = _collectDefaultInterestTargets_(loansData, _escMspSheet.getDataRange().getValues(), escDiData, today);
      }
    } catch (escErr) { escDiData = null; escTargets = []; }

    // No dedicated LOANS column for this — every column A-T is already
    // claimed by something (two collisions found doing this the column-FK
    // way: column P turned out to be the Member Portal's reminder flag, and
    // the column S replacement turned out to be tenureMonths, written at
    // loan issuance). Matching by the penalty's own notes text instead
    // needs no shared column at all, so it can't collide with anything
    // either project adds later. penData is already loaded once per run;
    // matching by notes is a linear scan over it per overdue loan, which is
    // trivial at this scale.
    function _findAutoPenaltyForLoan(loanId) {
      for (var pk = 1; pk < penData.length; pk++) {
        if (penData[pk][4] === 'Loan Default' && penData[pk][6] !== 'Voided' &&
            String(penData[pk][7]) === ('Auto-applied: Loan ' + loanId + ' overdue')) {
          return penData[pk];
        }
      }
      return null;
    }

    for (var i = 1; i < loansData.length; i++) {
      var row = loansData[i];
      if (row[11] === 'Paid' || row[11] === 'Voided') continue;
      var due = _safeDate_(row[10]);
      if (!due) continue;
      due.setHours(0,0,0,0);
      if (due >= today) continue;
      var loanId  = row[0]; var balance = parseFloat(row[9]) || 0;
      if (balance <= 0) continue;
      // Each loan here can trigger an SMS (UrlFetch) and an email; with a large
      // overdue book this loop would hit the 6-minute ceiling and die partway
      // with no record of where it stopped. Stop cleanly instead - column Q makes
      // the next run resume exactly where this one left off.
      if (Date.now() - penStartedAt > PENALTY_TIME_BUDGET_MS) { penaltyRunTruncated = true; break; }

      var daysOverdue    = Math.round((today.getTime() - due.getTime()) / 86400000);
      var lastNoticeDate = row[16] ? String(row[16]) : '';
      if (lastNoticeDate === todayStr) continue; // already handled today

      var mi = _getLoanContactInfo_(row[2]);

      // ── Days 1-4: grace-period warnings, no penalty yet ──
      // These were gated on an EXACT day match (=== 1 or === GRACE_DAYS), so a
      // single missed trigger run (quota, error, deploy) permanently skipped the
      // notice and a member could be penalised having never been warned. Now any
      // run inside the grace window that hasn't already notified today sends the
      // appropriate warning, so a missed day self-heals.
      if (daysOverdue >= 1 && daysOverdue <= GRACE_DAYS) {
        if (mi && mi.phone) {
          var graceMsg = sms_graceWarning_({graceDays: GRACE_DAYS, mi: mi, loanId: loanId, balance: balance, row: row, daysOverdue: daysOverdue, due: due});
          _sendSms_(mi.phone, graceMsg, 'Grace Period Warning', row[2]);
        }
        loansSheet.getRange(i + 1, 17).setValue(todayStr);
        continue;
      }


      // Day 5+: grace period over.
      // Dedupe matches the penalty's own notes text — see the note above
      // _findAutoPenaltyForLoan for why this doesn't use a dedicated LOANS
      // column. Editing that exact notes string in the sheet would let a
      // second penalty through, but that's an unlikely, deliberate edit,
      // versus the column approach which broke on its own twice.
      var already = !!_findAutoPenaltyForLoan(loanId);
      if (already && row[11] !== 'Overdue') {
        // A partial payment used to reset the status to Partial; restore it.
        loansSheet.getRange(i + 1, 12).setValue('Overdue');
        if (String(row[2]).indexOf('NM-') === 0) _syncNonMemberContactStatus_(row[2], 'Overdue');
      }

      if (!already) {
        // First day past the grace period: apply the one-time penalty.
        var penAmt = Math.round(balance * penRate * 100) / 100;
        var penId  = _autoId_('PENALTIES','PEN-',1);
        penSheet.appendRow([penId, todayStr, row[2], mi?mi.name:row[3],
          'Loan Default', penAmt, 'Unpaid', 'Auto-applied: Loan '+loanId+' overdue', '']);
        penData.push([penId, todayStr, row[2], mi?mi.name:row[3], 'Loan Default', penAmt, 'Unpaid', 'Auto-applied: Loan '+loanId+' overdue', '']);
        loansSheet.getRange(i+1,12).setValue('Overdue');
        if (String(row[2]).indexOf('NM-') === 0) _syncNonMemberContactStatus_(row[2], 'Overdue');
        if (mi && mi.email) {
          try {
            sendPenaltyNotificationEmail_({ email:mi.email, name:mi.name, memberId:row[2],
              penaltyId:penId, date:todayStr, penaltyType:'Loan Default', amount:penAmt,
              notes:'Loan '+loanId+' is overdue' });
          } catch(e) { _logEmailFailure_('Penalty Notification', mi.email, row[2], e.message); }
        }
        if (mi && mi.phone) {
          _sendSms_(mi.phone, sms_autoPenalty_({graceDays: GRACE_DAYS, balance: balance, loanId: loanId, penAmt: penAmt, row: row}), 'Auto Penalty Applied', row[2]);
        }
        loansSheet.getRange(i + 1, 17).setValue(todayStr);
        applied++;
        continue;
      }

      // Escalation: every 3 days after grace, no further penalty added —
      // just a firmer reminder, rotating variants. States the loan balance
      // and the penalty already charged separately, looked up by notes
      // match (see _findAutoPenaltyForLoan above) instead of a vague
      // "plus applicable penalties" — the borrower sees exactly what they
      // owe and why.
      // Escalation was also exact-day (`% 3 === 0`), so a missed run skipped that
      // reminder entirely. Now driven by days since the LAST notice actually sent.
      var daysSinceNotice = lastNoticeDate ? Math.round((today.getTime() - (_safeDate_(lastNoticeDate) || today).getTime()) / 86400000) : 99;
      if (daysOverdue > GRACE_DAYS + 1 && daysSinceNotice >= 3) {
        if (mi && mi.phone) {
          var escPen = _findAutoPenaltyForLoan(loanId);
          var escPenAmt = (escPen && escPen[6] !== 'Paid') ? (parseFloat(escPen[5]) || 0) : 0; // unpaid penalty only

          // Unpaid default interest: charges already posted (and not marked
          // Paid) plus any cycle that has fallen due but isn't posted yet.
          var escInt = 0, escNextDate = null, escNextAmt = 0, escRate = 0, escPrincipal = 0;
          if (escDiData) {
            escInt = _sumLoanDefaultInterest_(escDiData, loanId, null);
            for (var et = 0; et < escTargets.length; et++) {
              var etg = escTargets[et];
              if (String(etg.loanId) !== String(loanId)) continue;
              var pendingCycles = Math.max(0, etg.cyclesElapsed - etg.cyclesCharged);
              escInt += pendingCycles * Math.round(etg.principal * (etg.rate / 100) * 100) / 100;
              // Next charge = the first cycle boundary still ahead of today.
              var nd = new Date(etg.dueDate.getTime() + (Math.max(etg.cyclesElapsed, etg.cyclesCharged) + 1) * etg.cycleDays * 86400000);
              if (!escNextDate || nd < escNextDate) {
                escNextDate = nd; escRate = etg.rate; escPrincipal = etg.principal;
                escNextAmt = Math.round(etg.principal * (etg.rate / 100) * 100) / 100;
              }
            }
            escInt = Math.round(escInt * 100) / 100;
          }
          var escTotal = Math.round((balance + escPenAmt + escInt) * 100) / 100;

          var escMsg = sms_overdueEscalation_({loanId: loanId, daysOverdue: daysOverdue, balance: balance, escPenAmt: escPenAmt, escInt: escInt, escTotal: escTotal, escRate: escRate, escNextAmt: escNextAmt, escPrincipal: escPrincipal, escNextDate: escNextDate});
          _sendSms_(mi.phone, escMsg, 'Overdue Escalation Reminder', row[2]);
        }
        loansSheet.getRange(i + 1, 17).setValue(todayStr);
      }
    }
    _logAction_('OVERDUE_PENALTIES_APPLIED', applied + ' penalties applied' +
      (penaltyRunTruncated ? ' (run stopped early at the time limit - re-run to continue)' : ''), adminNameForLog);
    _invalidateDashboardCache_();
    return { success: true, applied: applied, truncated: penaltyRunTruncated };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Recurring Default Interest ───────────────────────────────────────────────
// A separate policy from the one-time "Loan Default" penalty above (that one
// still fires once, PENALTY_GRACE_DAYS after the due date, into PENALTIES,
// completely unaffected by any of this).
//
// This one instead re-charges for as long as a loan (or, for a Monthly Split
// loan, one of its installments) stays unpaid past its own due date:
//   - "Cycle length" = the number of days between when it was issued/became
//     due and its own due date. One-time loan: dateIssued -> dueDate. A
//     Monthly Split installment: the PREVIOUS installment's due date (or the
//     loan's dateIssued for installment #1) -> that installment's own due date.
//     Every loan/installment can have a different cycle length.
//   - The first charge lands exactly one cycle length AFTER the due date. If
//     still unpaid, another charge lands a further cycle length after that,
//     and so on for as long as it stays unpaid — this does not stop after
//     one or two cycles.
//   - Each charge = the loan's OWN original interest rate, applied to
//     whatever principal is still outstanding at that moment — never the
//     loan's total balance, and never compounded on top of interest already
//     charged (simple interest: always original-rate% of principal-only,
//     recalculated fresh each cycle).
//     - One-time loan: outstanding principal is taken pro-rata to the
//       loan's remaining balance (principal x balance/totalRepayable),
//       since repayments here aren't split into a principal portion and an
//       interest portion — so a partial payment shrinks every future charge.
//     - Monthly Split installment: installments are only ever fully paid or
//       not (no partial-installment payments in this system), so its own
//       fixed principal slice is charged in full for every missed cycle
//       until that installment is marked Paid, and then never again.
//   - Every charge is its own row in LOAN_DEFAULT_INTEREST (never PENALTIES),
//     so it never touches a loan's Balance/Amount Repaid columns — the
//     amount a member actually owes on a defaulting loan is its own balance
//     plus the running total from this sheet (getLoanDefaultInterestTotal
//     below adds the two together).
//
// addLoanDefaultInterestSheet() in Migration.gs must be run once first.

var LOAN_DEFAULT_INTEREST_TIME_BUDGET_MS = 240000;

// Sums LOAN_DEFAULT_INTEREST rows for one loan. Pass installment to total
// just that installment's own charges (Monthly Split); omit it for every
// charge on the loan, across all its installments.
function _sumLoanDefaultInterest_(diData, loanId, installment) {
  var total = 0;
  for (var i = 1; i < diData.length; i++) {
    if (String(diData[i][2]) !== String(loanId)) continue;
    if (installment != null && String(diData[i][5]) !== String(installment)) continue;
    if (diData[i][10] === 'Paid' || diData[i][10] === 'Voided') continue; // already settled by the admin -- not part of what's still owed
    total += parseFloat(diData[i][9]) || 0;
  }
  return Math.round(total * 100) / 100;
}

// Balance still owed on a loan including every default-interest charge
// logged against it so far — what a member actually needs to pay to clear
// an overdue loan, not just its LOANS-sheet balance.
function getLoanDefaultInterestTotal(sessionToken, loanId) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
  if (!diSheet) return 0;
  return _sumLoanDefaultInterest_(diSheet.getDataRange().getValues(), loanId, null);
}

// Manual entry point (an "Apply Default Interest" button, mirroring "Apply
// Overdue Penalties").
function applyLoanDefaultInterest(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _applyLoanDefaultInterestCore_(_admin.name, false, false); // manual run: charges only, never SMS
}

// Dry run — reports what would be charged without writing anything or
// sending any SMS. Exposes every overdue member's name, loan ID, and
// balance, so it's gated the same as the live run.
// To test from the script editor instead, call
// _applyLoanDefaultInterestCore('Preview', true) directly.
function previewLoanDefaultInterest(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _applyLoanDefaultInterestCore_('Preview', true);
}

function _applyLoanDefaultInterestCore_(adminNameForLog, dryRun, sendSms) {
  return _withLock_(function() { return _applyLoanDefaultInterestUnlocked_(adminNameForLog, dryRun, sendSms); });
}

// ── Shared: everyone currently overdue, one entry per loan (or, for Monthly
// Split, per missed installment) ─────────────────────────────────────────────
// This is the single traversal all three consumers below build on -- the
// charging engine, the live "Current Defaulters" list, and the advance-
// reminder check -- so their cycle math can never drift apart from each
// other again (that drift is exactly what caused the last two bugs).
function _lastChargedDefaultInterestCycles_(diData) {
  var lastCycle = {};
  for (var d = 1; d < diData.length; d++) {
    var key = String(diData[d][2]) + '|' + String(diData[d][5] || '');
    var cyc = parseInt(diData[d][6], 10) || 0;
    if (!lastCycle[key] || cyc > lastCycle[key]) lastCycle[key] = cyc;
  }
  return lastCycle;
}

function _collectDefaultInterestTargets_(loansData, mspData, diData, today) {
  var lastCycle = _lastChargedDefaultInterestCycles_(diData);
  var out = [];

  function add(loanId, memberId, memberName, installment, cycleDays, dueDate, principal, rate, baseInterest) {
    if (!(cycleDays > 0) || !(rate > 0) || !(principal > 0.005)) return;
    var cyclesElapsed = Math.max(0, Math.floor((today.getTime() - dueDate.getTime()) / (cycleDays * 86400000)));
    var key = loanId + '|' + String(installment || '');
    var cyclesCharged = lastCycle[key] || 0;
    var nextChargeDate = new Date(dueDate.getTime() + (cyclesCharged + 1) * cycleDays * 86400000);
    var firstDefaultDate = new Date(dueDate.getTime() + 1 * cycleDays * 86400000);
    out.push({
      loanId: loanId, memberId: memberId, memberName: memberName, installment: installment || null,
      cycleDays: cycleDays, dueDate: dueDate, principal: principal, rate: rate,
      cyclesElapsed: cyclesElapsed, cyclesCharged: cyclesCharged,
      chargePending: cyclesElapsed > cyclesCharged,
      nextChargeDate: nextChargeDate, firstDefaultDate: firstDefaultDate,
      totalAccrued: _sumLoanDefaultInterest_(diData, loanId, installment || null),
      baseInterest: Math.round((parseFloat(baseInterest) || 0) * 100) / 100
    });
  }

  // One-time loans
  for (var i = 1; i < loansData.length; i++) {
    var row = loansData[i];
    if (row[11] === 'Paid' || row[11] === 'Voided') continue;
    if (row[17] === 'Monthly Split') continue; // handled per-installment below
    var due = _safeDate_(row[10]);
    var issued = _safeDate_(row[1]);
    if (!due || !issued || due >= today) continue;
    var cycleDays = Math.round((due.getTime() - issued.getTime()) / 86400000);
    var rate = parseFloat(row[5]) || 0;
    var principal0 = parseFloat(row[4]) || 0;
    var totalRepayable = parseFloat(row[7]) || 0;
    var balance = parseFloat(row[9]) || 0;
    // Pro-rata: repayments here aren't split into principal vs interest, so
    // principal outstanding shrinks in the same proportion as balance.
    var principalNow = totalRepayable > 0 ? principal0 * (balance / totalRepayable) : 0;
    var mi = _getLoanContactInfo_(row[2]);
    add(row[0], row[2], mi ? mi.name : row[3], null, cycleDays, due, principalNow, rate, parseFloat(row[6]) || 0);
  }

  // Monthly Split installments -- grouped by loan, in installment order, so
  // each installment's "previous due date" (or the loan's issue date, for
  // installment #1) is known.
  var byLoan = {};
  for (var m = 1; m < mspData.length; m++) {
    var mrow = mspData[m];
    if (mrow[11] === 'Voided') continue;
    (byLoan[mrow[1]] = byLoan[mrow[1]] || []).push(mrow);
  }
  var loanById = {};
  for (var li = 1; li < loansData.length; li++) loanById[loansData[li][0]] = loansData[li];

  for (var loanKey in byLoan) {
    var loanRow = loanById[loanKey];
    if (!loanRow || loanRow[11] === 'Voided') continue;
    var issuedDate = _safeDate_(loanRow[1]);
    var rate2 = parseFloat(loanRow[5]) || 0;
    var mi2 = _getLoanContactInfo_(loanRow[2]);
    var installments = byLoan[loanKey].slice().sort(function(a, b) { return (parseInt(a[3], 10) || 0) - (parseInt(b[3], 10) || 0); });
    var prevDue = issuedDate;
    for (var k = 0; k < installments.length; k++) {
      var inst = installments[k];
      var instDue = _safeDate_(inst[6]);
      if (!instDue) continue;
      var cycleDays2 = prevDue ? Math.round((instDue.getTime() - prevDue.getTime()) / 86400000) : 0;
      prevDue = instDue; // next installment's "previous due date", regardless of this one's status
      if (inst[11] === 'Paid' || instDue >= today) continue;
      add(loanKey, loanRow[2], mi2 ? mi2.name : loanRow[3], inst[3], cycleDays2, instDue, parseFloat(inst[8]) || 0, rate2, parseFloat(inst[7]) || 0);
    }
  }

  return out;
}

function _applyLoanDefaultInterestUnlocked_(adminNameForLog, dryRun, sendSms) {
  try {
    var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
    var loansSheet = _getSheet_('LOANS');
    var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
    var today = new Date(); today.setHours(0, 0, 0, 0);
    var loansData = loansSheet.getDataRange().getValues();
    var mspData = mspSheet.getDataRange().getValues();
    var diData = diSheet.getDataRange().getValues();
    var targets = _collectDefaultInterestTargets_(loansData, mspData, diData, today);

    var newRows = [];              // rows to append to LOAN_DEFAULT_INTEREST
    var perLoanNewTotal = {};      // loanId -> sum of new charges this run
    var perLoanInfo = {};          // loanId -> { memberId, memberName }
    var truncated = false;
    var startedAt = Date.now();
    function overBudget() { return Date.now() - startedAt > LOAN_DEFAULT_INTEREST_TIME_BUDGET_MS; }

    for (var t = 0; t < targets.length; t++) {
      if (overBudget()) { truncated = true; break; }
      var tg = targets[t];
      if (!tg.chargePending) continue;
      for (var c = tg.cyclesCharged + 1; c <= tg.cyclesElapsed; c++) {
        var amount = Math.round(tg.principal * (tg.rate / 100) * 100) / 100;
        // This cycle's OWN calendar date -- dueDate + c cycles -- not the date
        // the job happens to run. A loan caught up on 3 missed cycles in one
        // run still gets 3 different, correctly-dated rows, starting from its
        // first default (dueDate + 1 cycle) and stepping forward from there.
        var cycleDate = new Date(tg.dueDate.getTime() + c * tg.cycleDays * 86400000);
        var cycleDateStr = Utilities.formatDate(cycleDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        newRows.push([
          '', cycleDateStr, tg.loanId, tg.memberId, tg.memberName, tg.installment || '', c,
          Math.round(tg.principal * 100) / 100, tg.rate, amount, 'Unpaid',
          'Cycle ' + c + ' (' + tg.cycleDays + '-day cycle) on ' + (tg.installment ? ('installment ' + tg.installment) : 'loan') + ' ' + tg.loanId
        ]);
        perLoanNewTotal[tg.loanId] = Math.round(((perLoanNewTotal[tg.loanId] || 0) + amount) * 100) / 100;
        perLoanInfo[tg.loanId] = { memberId: tg.memberId, memberName: tg.memberName };
      }
      // Bring this target's own cyclesCharged/nextChargeDate up to date for
      // the advance-reminder pass below -- otherwise it would still be
      // pointing at the cycle that was JUST charged (already in the past),
      // and the member would never get warned about the one after it.
      if (tg.cyclesElapsed > tg.cyclesCharged) {
        tg.cyclesCharged = tg.cyclesElapsed;
        tg.chargePending = false;
        tg.nextChargeDate = new Date(tg.dueDate.getTime() + (tg.cyclesCharged + 1) * tg.cycleDays * 86400000);
      }
    }

    if (!dryRun && newRows.length) {
      // Charge IDs assigned right before writing, so a truncated run never
      // burns IDs it didn't use.
      var startNum = _autoId_('LOAN_DEFAULT_INTEREST', 'DI-', 1);
      var startSeq = parseInt(String(startNum).replace(/\D/g, ''), 10) || 1;
      for (var r = 0; r < newRows.length; r++) {
        newRows[r][0] = 'DI-' + String(startSeq + r).padStart(4, '0');
      }
      diSheet.getRange(diSheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    }

    // The scheduled run (sendSms) texts the borrower once when a new charge is
    // posted, members and non-members alike. Manual runs never send SMS.
    var noticesSent = 0;
    if (!dryRun) {
      if (newRows.length) {
        _logAction_('LOAN_DEFAULT_INTEREST_APPLIED', newRows.length + ' charge(s) applied across ' + Object.keys(perLoanNewTotal).length + ' loan(s)' +
          (truncated ? ' (run stopped early at the time limit — re-run to continue)' : ''), adminNameForLog);
        _invalidateDashboardCache_();
        if (sendSms) {
          try { noticesSent = _sendDefaultInterestChargeNotices_(perLoanNewTotal, perLoanInfo, targets, adminNameForLog); }
          catch (eN) { Logger.log('Default interest charge notices failed: ' + eN.message); }
        }
      }
    }

    // Advance warnings (7-day / 3-day before the NEXT charge on anyone still
    // overdue) -- the same "warn ahead of the event" pattern as the loan
    // reminders sent when a loan is issued, just aimed at each loan/
    // installment's next default-interest cycle instead of its due date.
    var reminderResult = { sent: 0 };
    if (!dryRun && sendSms) {
      reminderResult = _sendDefaultInterestAdvanceReminders_(targets, today, adminNameForLog);
    }

    return {
      success: true, dryRun: !!dryRun, charged: newRows.length,
      loans: Object.keys(perLoanNewTotal).length, truncated: truncated,
      remindersSent: reminderResult.sent, noticesSent: noticesSent,
      preview: dryRun ? newRows.map(function(r) { return { loanId: r[2], installment: r[5], cycle: r[6], principalBase: r[7], rate: r[8], amount: r[9] }; }) : undefined
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// One text per loan when new default interest has just been posted: what was
// added, the total now outstanding and when the next charge lands. Works for
// members and non-members (non-members are looked up in NON_MEMBERS). A loan
// with no usable phone number shows up in the Failed list instead of being
// skipped silently.
function _sendDefaultInterestChargeNotices_(perLoanNew, perLoanInfo, targets, adminNameForLog) {
  var tz = Session.getScriptTimeZone();
  var loanById = {};
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, ix) { if (ix) loanById[r[0]] = r; });
  var penData = _getSheet_('PENALTIES').getDataRange().getValues();
  var diAll = _getSheet_('LOAN_DEFAULT_INTEREST').getDataRange().getValues();
  var sent = 0;
  Object.keys(perLoanNew).forEach(function(loanId) {
    var info = perLoanInfo[loanId] || {};
    var mi = _getLoanContactInfo_(info.memberId);
    if (!mi || !mi.phone) {
      _recordSmsFailure_('Default Interest Notice', mi ? mi.phone : '', info.memberId, 'No phone number on file for ' + (info.memberName || info.memberId));
      return;
    }
    var lr = loanById[loanId] || [];
    var balance = parseFloat(lr[9]) || 0;
    var penalty = _unpaidPenaltyFor_(penData, loanId);
    var accrued = _sumLoanDefaultInterest_(diAll, loanId, null);
    var totalDue = Math.round((balance + penalty + accrued) * 100) / 100;
    var next = null, rate = 0;
    targets.forEach(function(tg) {
      if (tg.loanId !== loanId) return;
      rate = tg.rate;
      if (!next || tg.nextChargeDate < next) next = tg.nextChargeDate;
    });
    var first = String(mi.name || '').split(' ')[0] || 'there';
    var msg = sms_defaultInterestNotice_({first: first, loanId: loanId, added: perLoanNew[loanId], rate: rate, accrued: accrued, totalDue: totalDue, balance: balance, penalty: penalty, next: next, tz: tz});
    try {
      var res = _sendSms_(mi.phone, msg, 'Default Interest Notice', info.memberId, adminNameForLog);
      if (res && res.success) sent++;
    } catch (e) { Logger.log('Default interest notice failed for ' + info.memberId + ': ' + e.message); }
  });
  return sent;
}

// Warns a defaulter 7 days and 3 days before their NEXT default-interest
// charge lands (including before the very first one) -- mirroring
// runDailyLoanReminders()'s 7-day/3-day-before-due pattern in Triggers.gs,
// just aimed at the next cycle boundary instead of the due date. Idempotent
// via DEFAULT_INTEREST_REMINDER_LOG, keyed to the SPECIFIC cycle being
// warned about, so once that cycle posts (or the member repays and it's no
// longer a target), the next cycle gets its own fresh pair of warnings.
// addDefaultInterestReminderLogSheet() in Migration.gs must be run once first.
function _sendDefaultInterestAdvanceReminders_(targets, today, adminNameForLog) {
  var logSheet = _getSheet_('DEFAULT_INTEREST_REMINDER_LOG');
  var logData = logSheet.getDataRange().getValues();
  var sent = {}; // "loanId|installment|targetCycle|kind" -> true
  for (var i = 1; i < logData.length; i++) {
    sent[String(logData[i][0]) + '|' + String(logData[i][1] || '') + '|' + String(logData[i][2]) + '|' + String(logData[i][3])] = true;
  }

  var toAppend = [];
  var count = 0;
  var tz = Session.getScriptTimeZone();
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  // Loan balance/repaid come from LOANS; the one-time overdue penalty from PENALTIES.
  var loanById = {};
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, ix) { if (ix) loanById[r[0]] = r; });
  var penData = _getSheet_('PENALTIES').getDataRange().getValues();
  var diAll = _getSheet_('LOAN_DEFAULT_INTEREST').getDataRange().getValues();
  function unpaidPenalty(loanId) { return _unpaidPenaltyFor_(penData, loanId); }

  targets.forEach(function(tg) {
    var mi = _getLoanContactInfo_(tg.memberId);
    if (!mi || !mi.phone) return;
    var lr = loanById[tg.loanId] || [];
    var balance = parseFloat(lr[9]) || 0;
    var penalty = unpaidPenalty(tg.loanId);
    var accrued = _sumLoanDefaultInterest_(diAll, tg.loanId, null); // whole loan, not just this installment
    var totalDue = Math.round((balance + penalty + accrued) * 100) / 100;
    var figures = ' Default interest accrued so far: GHS ' + accrued.toFixed(2) + '. Total outstanding: GHS ' + totalDue.toFixed(2) +
      ' (loan balance GHS ' + balance.toFixed(2) + ' + penalty GHS ' + penalty.toFixed(2) + ' + default interest GHS ' + accrued.toFixed(2) + ').';
    var targetCycle = tg.cyclesCharged + 1; // the specific upcoming cycle these warnings are about
    var key = tg.loanId + '|' + String(tg.installment || '') + '|' + targetCycle;
    var sevenDate = new Date(tg.nextChargeDate.getTime() - 7 * 86400000);
    var threeDate = new Date(tg.nextChargeDate.getTime() - 3 * 86400000);
    var nextChargeStr = Utilities.formatDate(tg.nextChargeDate, tz, 'dd MMM yyyy');
    var who = tg.installment ? ('installment ' + tg.installment + ' of loan ' + tg.loanId) : ('loan ' + tg.loanId);
    var first = mi.name.split(' ')[0] || 'Member';

    // >= rather than === , same as the loan-issuance reminders: a skipped
    // day self-heals on the next run instead of silently losing the warning.
    if (!sent[key + '|seven'] && today.getTime() >= sevenDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) {
      var msg7 = sms_defaultInterestReminder7_({first: first, who: who, tg: tg, nextChargeStr: nextChargeStr, figures: figures});
      try {
        var r7 = _sendSms_(mi.phone, msg7, 'Default Interest Reminder (7-day)', tg.memberId, adminNameForLog);
        // Only log it as sent when it really went; a failed text is retried on the next run.
        if (r7 && r7.success) { toAppend.push([tg.loanId, tg.installment || '', targetCycle, 'seven', nowStr]); count++; }
      } catch (e) { Logger.log('Default interest 7-day reminder failed for ' + tg.memberId + ': ' + e.message); }
    }
    if (!sent[key + '|three'] && today.getTime() >= threeDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) {
      var msg3 = sms_defaultInterestReminder3_({first: first, who: who, tg: tg, nextChargeStr: nextChargeStr, figures: figures});
      try {
        var r3 = _sendSms_(mi.phone, msg3, 'Default Interest Reminder (3-day)', tg.memberId, adminNameForLog);
        if (r3 && r3.success) { toAppend.push([tg.loanId, tg.installment || '', targetCycle, 'three', nowStr]); count++; }
      } catch (e) { Logger.log('Default interest 3-day reminder failed for ' + tg.memberId + ': ' + e.message); }
    }
  });

  if (toAppend.length) {
    logSheet.getRange(logSheet.getLastRow() + 1, 1, toAppend.length, 5).setValues(toAppend);
  }
  return { sent: count };
}

// Dry run for the advance reminders alone -- logs who would be warned
// without sending anything or writing to the log.
function previewDefaultInterestReminders() {
  _assertPrivilegedContext_('previewDefaultInterestReminders');
  var loansSheet = _getSheet_('LOANS');
  var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
  var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
  var logSheet = _getSheet_('DEFAULT_INTEREST_REMINDER_LOG');
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var targets = _collectDefaultInterestTargets_(loansSheet.getDataRange().getValues(), mspSheet.getDataRange().getValues(), diSheet.getDataRange().getValues(), today);
  var logData = logSheet.getDataRange().getValues();
  var sent = {};
  for (var i = 1; i < logData.length; i++) {
    sent[String(logData[i][0]) + '|' + String(logData[i][1] || '') + '|' + String(logData[i][2]) + '|' + String(logData[i][3])] = true;
  }
  var would = [];
  targets.forEach(function(tg) {
    var targetCycle = tg.cyclesCharged + 1;
    var key = tg.loanId + '|' + String(tg.installment || '') + '|' + targetCycle;
    var sevenDate = new Date(tg.nextChargeDate.getTime() - 7 * 86400000);
    var threeDate = new Date(tg.nextChargeDate.getTime() - 3 * 86400000);
    if (!sent[key + '|seven'] && today.getTime() >= sevenDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) would.push(tg.loanId + ' (installment ' + (tg.installment || '-') + ') — 7-day warning, next charge ' + _fmtDate_(tg.nextChargeDate));
    if (!sent[key + '|three'] && today.getTime() >= threeDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) would.push(tg.loanId + ' (installment ' + (tg.installment || '-') + ') — 3-day warning, next charge ' + _fmtDate_(tg.nextChargeDate));
  });
  Logger.log(would.length ? would.join('\n') : 'No advance reminders due today.');
  return would;
}

// ── Attention report: who needs chasing ─────────────────────────────────────
// One call feeding the admin "Attention" tab:
//   - overdue: every overdue loan with the same total the escalation SMS uses
//     (balance + unpaid penalty + unpaid default interest, including cycles
//     that have fallen due but are not posted yet) and the next interest date.
//   - inactive: active members with no contribution for 60+ days.
//   - profiles: how many active members have completed their profile.
function getAttentionReport(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var today = new Date(); today.setHours(0, 0, 0, 0);
    var tz = Session.getScriptTimeZone();
    var loansData = _getSheet_('LOANS').getDataRange().getValues();
    var penData = _getSheet_('PENALTIES').getDataRange().getValues();
    function optSheet(n) { try { return _getSheet_(n); } catch (e) { return null; } } // optional sheets: missing = treat as empty
    var diSheet = optSheet('LOAN_DEFAULT_INTEREST');
    var mspSheet = optSheet('MONTHLY_SPLIT_PAYMENTS');
    var diData = diSheet ? diSheet.getDataRange().getValues() : [['h']];
    var targets = [];
    var mspData = mspSheet ? mspSheet.getDataRange().getValues() : [['h']];
    try { if (diSheet && mspSheet) targets = _collectDefaultInterestTargets_(loansData, mspData, diData, today); } catch (e0) { targets = []; }

    // Monthly Split loans: the LOANS due date is the LAST installment, so a
    // missed installment never made the loan look overdue. Collect every
    // unpaid installment that has already fallen due, per loan.
    var splitOverdue = {};
    for (var mi0 = 1; mi0 < mspData.length; mi0++) {
      var mr0 = mspData[mi0];
      if (!mr0[1] || mr0[11] === 'Paid' || mr0[11] === 'Voided') continue;
      var idue = _safeDate_(mr0[6]); if (!idue) continue;
      idue.setHours(0, 0, 0, 0);
      if (idue >= today) continue;
      (splitOverdue[mr0[1]] = splitOverdue[mr0[1]] || []).push({ n: parseInt(mr0[3], 10) || 0, due: idue, amount: parseFloat(mr0[9]) || 0 });
    }
    function incurredAll(loanId, inst) {
      var t = 0;
      for (var q = 1; q < diData.length; q++) {
        if (String(diData[q][2]) !== String(loanId) || diData[q][10] === 'Voided') continue;
        if (inst != null && String(diData[q][5]) !== String(inst)) continue;
        t += parseFloat(diData[q][9]) || 0;
      }
      return t;
    }

    function unpaidPenalty(loanId) { return _unpaidPenaltyFor_(penData, loanId); }

    var overdue = [];
    for (var i = 1; i < loansData.length; i++) {
      var row = loansData[i];
      if (row[11] === 'Paid' || row[11] === 'Voided') continue;
      var loanId = row[0];
      var isSplit = row[17] === 'Monthly Split' || !!splitOverdue[loanId];
      var due, dueNow = 0, instList = [];
      if (isSplit) {
        var od = (splitOverdue[loanId] || []).slice().sort(function(a, b) { return a.n - b.n; });
        if (!od.length) continue;
        due = od[0].due;
        od.forEach(function(x) { dueNow += x.amount; });
        instList = od;
      } else {
        due = _safeDate_(row[10]);
        if (!due) continue;
        due.setHours(0, 0, 0, 0);
        if (due >= today) continue;
      }
      var balance = parseFloat(row[9]) || 0;
      if (balance <= 0) continue;
      var interest = _sumLoanDefaultInterest_(diData, loanId, null);
      var pendingInterest = 0;
      var nextDate = null, nextAmt = 0, byInst = {};
      for (var t = 0; t < targets.length; t++) {
        var tg = targets[t];
        if (String(tg.loanId) !== String(loanId)) continue;
        var pending = Math.max(0, tg.cyclesElapsed - tg.cyclesCharged);
        var chargeEach = Math.round(tg.principal * (tg.rate / 100) * 100) / 100;
        interest += pending * chargeEach;
        pendingInterest += pending * chargeEach;
        if (tg.installment) byInst[tg.installment] = { cycles: tg.cyclesCharged + pending, interest: Math.round((incurredAll(loanId, tg.installment) + pending * chargeEach) * 100) / 100 };
        var nd = new Date(tg.dueDate.getTime() + (Math.max(tg.cyclesElapsed, tg.cyclesCharged) + 1) * tg.cycleDays * 86400000);
        if (!nextDate || nd < nextDate) { nextDate = nd; nextAmt = chargeEach; }
      }
      interest = Math.round(interest * 100) / 100;
      var incurred = Math.round((incurredAll(loanId) + pendingInterest) * 100) / 100;
      var pen = unpaidPenalty(loanId);
      var mi = _getLoanContactInfo_(row[2]);
      var owedBase = isSplit ? dueNow : balance;
      overdue.push({
        loanId: loanId, memberId: row[2], memberName: mi ? mi.name : row[3], phone: mi ? mi.phone : '',
        isSplit: isSplit, balance: balance, dueNow: Math.round(dueNow * 100) / 100,
        installments: instList.map(function(x) {
          var bi = byInst[x.n] || { cycles: 0, interest: 0 };
          return { n: x.n, due: Utilities.formatDate(x.due, tz, 'dd MMM yyyy'), amount: x.amount, cycles: bi.cycles, interest: bi.interest };
        }),
        penalty: pen, interest: interest, interestIncurred: incurred,
        total: Math.round((owedBase + pen + interest) * 100) / 100,
        dueDate: Utilities.formatDate(due, tz, 'dd MMM yyyy'),
        daysOverdue: Math.round((today.getTime() - due.getTime()) / 86400000),
        nextInterestDate: nextDate ? Utilities.formatDate(nextDate, tz, 'dd MMM yyyy') : '',
        nextInterestAmount: nextAmt
      });
    }
    overdue.sort(function(a, b) { return b.total - a.total; });

    // Members + last contribution
    var memData = _getSheet_('MEMBERS').getDataRange().getValues();
    var conData = _getSheet_('CONTRIBUTIONS').getDataRange().getValues();
    var lastContribution = {};
    for (var c = 1; c < conData.length; c++) {
      if (conData[c][8] === true || conData[c][8] === 'TRUE') continue;
      var cd = _safeDate_(conData[c][1]);
      if (!cd) continue;
      var mid = String(conData[c][2]).trim();
      if (!lastContribution[mid] || cd > lastContribution[mid]) lastContribution[mid] = cd;
    }
    var inactive = [];
    var activeMembers = [];
    for (var m = 1; m < memData.length; m++) {
      var mr = memData[m];
      if (mr[8] !== 'Active') continue;
      var id = String(mr[0]).trim();
      activeMembers.push({ id: id, name: mr[1], email: mr[4] });
      var joined = _safeDate_(mr[5]);
      var last = lastContribution[id] || null;
      var ref = last || joined;
      if (!ref) continue;
      var days = Math.round((today.getTime() - ref.getTime()) / 86400000);
      if (days >= 60) {
        inactive.push({ memberId: id, memberName: mr[1], phone: mr[2],
          lastContribution: last ? Utilities.formatDate(last, tz, 'dd MMM yyyy') : 'Never',
          daysSince: days });
      }
    }
    inactive.sort(function(a, b) { return b.daysSince - a.daysSince; });

    // Profile completion (MEMBER_PROFILES; email lives in MEMBERS)
    var profSheet = optSheet('MEMBER_PROFILES');
    var profData = profSheet ? profSheet.getDataRange().getValues() : [['h']];
    var profById = {};
    for (var pr = 1; pr < profData.length; pr++) profById[String(profData[pr][0]).trim()] = profData[pr];
    var requiredIdx = [1, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]; // every field except Other Name(s) and Last Updated
    var incomplete = [], completeCount = 0;
    activeMembers.forEach(function(am) {
      var rowP = profById[am.id];
      var missing = 0;
      requiredIdx.forEach(function(ix) { if (!rowP || String(rowP[ix] == null ? '' : rowP[ix]).trim() === '') missing++; });
      if (!am.email || String(am.email).trim() === '') missing++;
      if (missing === 0) completeCount++; else incomplete.push({ memberId: am.id, memberName: am.name, missing: missing });
    });
    incomplete.sort(function(a, b) { return b.missing - a.missing; });

    return {
      success: true,
      overdue: overdue,
      overdueTotal: Math.round(overdue.reduce(function(s, o) { return s + o.total; }, 0) * 100) / 100,
      interestIncurredTotal: Math.round(overdue.reduce(function(s, o) { return s + o.interestIncurred; }, 0) * 100) / 100,
      inactive: inactive,
      profiles: { complete: completeCount, total: activeMembers.length, incomplete: incomplete }
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// Automated entry point for the daily trigger — no admin session to check.
function scheduledLoanDefaultInterestCheck(e) {
  _assertTriggerContext_(e, 'scheduledLoanDefaultInterestCheck');
  try {
    try { var dr = _runDueReminders_(false, 'System (Scheduled)'); Logger.log('Due-soon reminders sent: ' + dr.sent); } catch (eDr) { Logger.log('Due reminders failed: ' + eDr.message); }
    var result = _applyLoanDefaultInterestCore_('System (Scheduled)', false, true); // only the scheduled run sends SMS reminders
    if (result.success) {
      Logger.log('scheduledLoanDefaultInterestCheck: ' + result.charged + ' charge(s) applied across ' + result.loans + ' loan(s), ' + result.noticesSent + ' charge notice(s) and ' + result.remindersSent + ' advance reminder(s) sent.');
    } else {
      throw new Error(result.error || 'Unknown error from applyLoanDefaultInterest()');
    }
    return result;
  } catch (err) {
    try {
      if (typeof ADMIN_EMAIL !== 'undefined' && ADMIN_EMAIL) {
        GmailApp.sendEmail(ADMIN_EMAIL, 'StackUp Nest — Automatic default interest check failed',
          'The scheduled default-interest check failed with error:\n\n' + err.message +
            '\n\nPlease check the spreadsheet, or run "Apply Default Interest" manually ' +
            'from the Admin Dashboard as a fallback.',
          { name: 'StackUp Nest', from: 'stackupnest@gmail.com' }
        );
      }
    } catch (e2) {}
    Logger.log('scheduledLoanDefaultInterestCheck error: ' + err.message);
    return { success: false, error: err.message };
  }
}

// Run once from the editor. Installs a daily trigger for
// scheduledLoanDefaultInterestCheck(). Safe to re-run — clears existing first.
function setupLoanDefaultInterestTrigger(sessionToken) {
  _assertPrivilegedContext_('setupLoanDefaultInterestTrigger', sessionToken);
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'scheduledLoanDefaultInterestCheck') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('scheduledLoanDefaultInterestCheck')
    .timeBased()
    .everyDays(1)
    .atHour(6) // fires sometime between 6-7 AM in the script's timezone
    .create();
  Logger.log('Daily default-interest trigger installed — runs once per day around 6 AM. It applies any overdue charges and sends the 7-day/3-day advance warnings in the same run.');
  return 'Trigger installed.';
}

// For the new "Default Interest" tab — every charge, newest first, with the
// same optional filters as the other list endpoints.
// Recurring default interest is a separate ledger from a loan's own balance
// (recordRepayment never touches it), so settling it is its own explicit
// step -- mark every currently-unpaid charge on this loan as Paid once the
// member has actually settled it (in person, by MoMo, however).
function markLoanDefaultInterestPaid(sessionToken, loanId, method) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _withLock_(function() {
    try {
      var sheet = _getSheet_('LOAN_DEFAULT_INTEREST');
      var data = sheet.getDataRange().getValues();
      var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      var count = 0, settled = 0, how = String(method || '').trim() || 'not stated';
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][2]) !== String(loanId) || data[i][10] === 'Paid' || data[i][10] === 'Voided') continue;
        var amt = Math.round((parseFloat(data[i][9]) || 0) * 100) / 100;
        sheet.getRange(i + 1, 11, 1, 2).setValues([['Paid', (data[i][11] || '') + ' -- settled GHS ' + amt.toFixed(2) + ' (' + how + ') by ' + _admin.name + ' on ' + today]]);
        settled += amt; count++;
      }
      settled = Math.round(settled * 100) / 100;
      if (count) { _logAction_('LOAN_DEFAULT_INTEREST_SETTLED', count + ' charge(s) on loan ' + loanId + ' settled, GHS ' + settled.toFixed(2) + ' (' + how + ')', _admin.name); _invalidateDashboardCache_(); }
      return { success: true, updated: count, amount: settled };
    } catch (err) { return { success: false, error: err.message }; }
  });
}


// Single chronological ledger for the Default Interest tab: every posted
// charge (Unpaid/Paid) for a loan or installment, plus one trailing row
// projecting its next charge -- 'Pending' if a cycle has already elapsed
// and is just waiting for the next "Apply Default Interest" run, or
// 'Upcoming' if the next cycle boundary hasn't been reached yet. Rows are
// grouped by loan/installment (so a loan's own history reads top to bottom,
// first default to upcoming) and groups are ordered by loan ID.
// Replaces the old separate getLoanDefaulters + getLoanDefaultInterestCharges
// split, which showed the same underlying data as two disconnected tables.
function getLoanDefaultInterestLedger(sessionToken, filters) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    filters = filters || {};
    var loansSheet = _getSheet_('LOANS');
    var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
    var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
    var diData = diSheet.getDataRange().getValues();
    var today = new Date(); today.setHours(0, 0, 0, 0);
    var targets = _collectDefaultInterestTargets_(loansSheet.getDataRange().getValues(), mspSheet.getDataRange().getValues(), diData, today);

    function passesFilters(row) {
      if (filters.memberId && String(row.memberId) !== String(filters.memberId)) return false;
      if (filters.loanId && String(row.loanId) !== String(filters.loanId)) return false;
      if (filters.date && row.date !== filters.date) return false;
      if (filters.status && row.status !== filters.status) return false;
      return true;
    }

    var out = [];
    for (var i = 1; i < diData.length; i++) {
      var r = diData[i];
      if (!r[0]) continue;
      var d = _safeDate_(r[1]);
      var row = {
        chargeId: r[0], date: d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
        loanId: r[2], memberId: r[3], memberName: r[4], installment: r[5] || '', cycle: parseInt(r[6], 10) || 0,
        principalBase: parseFloat(r[7]) || 0, rate: parseFloat(r[8]) || 0,
        amount: parseFloat(r[9]) || 0, status: r[10] || 'Unpaid', notes: r[11] || ''
      };
      if (passesFilters(row)) { row.date = _fmtDate_(d); out.push(row); }
    }

    targets.forEach(function(tg) {
      // The loan's own original interest (its first cycle, issue date to due
      // date) is where the interest trail starts, before any default cycle.
      if (tg.baseInterest > 0) {
        var baseRow = {
          chargeId: '', date: Utilities.formatDate(tg.dueDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
          loanId: tg.loanId, memberId: tg.memberId, memberName: tg.memberName, installment: tg.installment || '',
          cycle: 0, principalBase: Math.round(tg.principal * 100) / 100, rate: tg.rate,
          amount: tg.baseInterest, status: 'Unpaid', notes: 'Original loan interest', base: true
        };
        if (passesFilters(baseRow)) { baseRow.date = _fmtDate_(tg.dueDate); out.push(baseRow); }
      }
      var projected = {
        chargeId: '', date: Utilities.formatDate(tg.nextChargeDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        loanId: tg.loanId, memberId: tg.memberId, memberName: tg.memberName, installment: tg.installment || '',
        cycle: tg.cyclesCharged + 1, principalBase: Math.round(tg.principal * 100) / 100, rate: tg.rate,
        amount: Math.round(tg.principal * (tg.rate / 100) * 100) / 100,
        status: tg.chargePending ? 'Pending' : 'Upcoming', notes: '', projected: true
      };
      if (passesFilters(projected)) { projected.date = _fmtDate_(tg.nextChargeDate); out.push(projected); }
    });

    out.sort(function(a, b) {
      if (a.loanId !== b.loanId) return String(a.loanId).localeCompare(String(b.loanId));
      if (a.installment !== b.installment) return String(a.installment).localeCompare(String(b.installment));
      return a.cycle - b.cycle;
    });

    var totalAccrued = out.reduce(function(s, r) { return (!r.projected && !r.base && r.status === 'Unpaid') ? s + r.amount : s; }, 0);
    return { success: true, charges: out, totalAccrued: Math.round(totalAccrued * 100) / 100 };
  } catch (err) { return { success: false, error: err.message, charges: [], totalAccrued: 0 }; }
}

// ── Repayments ───────────────────────────────────────────────────────────────

function getMemberActiveLoans(sessionToken, memberId) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('LOANS').getDataRange().getValues();
    var result = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][2]===memberId &&
          (data[i][11]==='Active'||data[i][11]==='Partial'||data[i][11]==='Overdue')) {
        result.push({ loanId:data[i][0], balance:parseFloat(data[i][9])||0,
          dueDate:_fmtDate_(data[i][10]), status:data[i][11] });
      }
    }
    return { success: true, loans: result };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Non-member borrower history ──────────────────────────────────────────────
// One place per borrower: every loan they have taken (any status), how they
// repaid, default interest, penalties, agreements and texts sent.
function _nmBorrowerStats_(nmId, loans, repays, dis) {
  var st = { loans: 0, borrowed: 0, repaid: 0, outstanding: 0, active: 0, paid: 0, paidOnTime: 0, paidLate: 0, overdueNow: 0, defaultInterest: 0 };
  var lastRepay = {};
  repays.forEach(function(r) {
    if (r[8] === true || r[8] === 'TRUE') return;
    var d = new Date(r[1]).getTime(); if (isNaN(d)) return;
    if (!lastRepay[r[2]] || d > lastRepay[r[2]]) lastRepay[r[2]] = d;
  });
  var today = new Date(); today.setHours(0, 0, 0, 0);
  loans.forEach(function(l) {
    if (l[11] === 'Voided') return;
    st.loans++; st.borrowed += parseFloat(l[4]) || 0; st.repaid += parseFloat(l[8]) || 0;
    var bal = parseFloat(l[9]) || 0, due = new Date(l[10]);
    if (l[11] === 'Paid') {
      st.paid++;
      var lr = lastRepay[l[0]];
      if (lr && !isNaN(due.getTime())) { if (lr <= due.getTime() + 86400000 - 1) st.paidOnTime++; else st.paidLate++; }
    } else {
      st.active++; st.outstanding += bal;
      if (!isNaN(due.getTime()) && due < today && bal > 0) st.overdueNow++;
    }
  });
  dis.forEach(function(d) { if (String(d[10]) !== 'Voided') st.defaultInterest += parseFloat(d[9]) || 0; });
  ['borrowed', 'repaid', 'outstanding', 'defaultInterest'].forEach(function(k) { st[k] = Math.round(st[k] * 100) / 100; });
  return st;
}

function _nmReadSheetSafe_(name) { try { return _getSheet_(name).getDataRange().getValues(); } catch (e) { return [[]]; } }

// List of every non-member with headline numbers.
function getNonMemberBorrowers(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var nm = _nmReadSheetSafe_('NON_MEMBERS');
    var loans = _nmReadSheetSafe_('LOANS'), repays = _nmReadSheetSafe_('REPAYMENTS'), dis = _nmReadSheetSafe_('LOAN_DEFAULT_INTEREST');
    var out = [];
    for (var i = 1; i < nm.length; i++) {
      var id = String(nm[i][0] || ''); if (!id) continue;
      var myLoans = loans.filter(function(r, k) { return k && String(r[2]) === id; });
      var ids = {}; myLoans.forEach(function(r) { ids[r[0]] = true; });
      var st = _nmBorrowerStats_(id,
        myLoans,
        repays.filter(function(r, k) { return k && ids[r[2]]; }),
        dis.filter(function(r, k) { return k && String(r[3]) === id; }));
      out.push({ id: id, name: nm[i][1], phone: nm[i][2], guarantor: nm[i][3], status: nm[i][6] || '', stats: st });
    }
    out.sort(function(a, b) { return (b.stats.outstanding - a.stats.outstanding) || String(a.name).localeCompare(String(b.name)); });
    return { success: true, borrowers: out };
  } catch (err) { return { success: false, error: err.message }; }
}

function getNonMemberHistory(sessionToken, nmId) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    nmId = String(nmId || '').trim();
    if (nmId.indexOf('NM-') !== 0) return { success: false, error: 'Not a non-member ID.' };
    var nm = _nmReadSheetSafe_('NON_MEMBERS'), contact = null;
    for (var i = 1; i < nm.length; i++) {
      if (String(nm[i][0]) === nmId) { contact = { id: nmId, name: nm[i][1], phone: nm[i][2], guarantor: nm[i][3], added: _fmtDate_(nm[i][4]), status: nm[i][6] || '', notes: nm[i][7] || '' }; break; }
    }
    if (!contact) return { success: false, error: 'Non-member not found.' };
    var loansAll = _nmReadSheetSafe_('LOANS'), repAll = _nmReadSheetSafe_('REPAYMENTS'), disAll = _nmReadSheetSafe_('LOAN_DEFAULT_INTEREST'), penAll = _nmReadSheetSafe_('PENALTIES');
    var myLoans = loansAll.filter(function(r, k) { return k && String(r[2]) === nmId; });
    var ids = {}; myLoans.forEach(function(r) { ids[r[0]] = true; });
    var myRep = repAll.filter(function(r, k) { return k && ids[r[2]]; });
    var myDis = disAll.filter(function(r, k) { return k && String(r[3]) === nmId; });
    var stats = _nmBorrowerStats_(nmId, myLoans, myRep, myDis);

    var diByLoan = {};
    myDis.forEach(function(d) { if (String(d[10]) !== 'Voided') diByLoan[d[2]] = (diByLoan[d[2]] || 0) + (parseFloat(d[9]) || 0); });
    var loans = myLoans.map(function(l) {
      return { loanId: l[0], dateIssued: _fmtDate_(l[1]), principal: parseFloat(l[4]) || 0, rate: l[5], interest: parseFloat(l[6]) || 0,
               totalRepayable: parseFloat(l[7]) || 0, repaid: parseFloat(l[8]) || 0, balance: parseFloat(l[9]) || 0,
               dueDate: _fmtDate_(l[10]), status: l[11], defaultInterest: Math.round((diByLoan[l[0]] || 0) * 100) / 100 };
    }).reverse();
    var repayments = myRep.filter(function(r) { return !(r[8] === true || r[8] === 'TRUE'); }).map(function(r) {
      return { date: _fmtDate_(r[1]), loanId: r[2], amount: parseFloat(r[5]) || 0, method: r[6] || '', _t: new Date(r[1]).getTime() || 0 };
    }).sort(function(a, b) { return b._t - a._t; }).slice(0, 100);
    repayments.forEach(function(r) { delete r._t; });
    var charges = myDis.map(function(d) {
      return { date: _fmtDate_(d[1]), loanId: d[2], cycle: d[6], amount: parseFloat(d[9]) || 0, status: d[10] };
    }).reverse();
    var penalties = penAll.filter(function(r, k) { return k && String(r[2]) === nmId; }).map(function(r) {
      return { date: _fmtDate_(r[1]), type: r[4], amount: parseFloat(r[5]) || 0, status: r[6] };
    }).reverse();

    // Texts sent to this borrower's number (latest 60; the page shows a few at a time).
    var texts = [];
    try {
      var digits = String(contact.phone || '').replace(/\D/g, '').slice(-9);
      var cl = _nmReadSheetSafe_('COMMUNICATIONS_LOG');
      for (var c = cl.length - 1; c >= 1 && texts.length < 60; c--) {
        if (cl[c][1] !== 'SMS' || !digits) continue;
        if (String(cl[c][4]).replace(/\D/g, '').slice(-9) !== digits) continue;
        texts.push({ when: Utilities.formatDate(new Date(cl[c][0]), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm'),
                     reason: cl[c][7] || '', message: String(cl[c][6] || ''), delivery: cl[c][10] || (cl[c][9] ? 'Sent' : '') });
      }
    } catch (e) {}
    return { success: true, contact: contact, stats: stats, loans: loans, repayments: repayments, charges: charges, penalties: penalties, texts: texts };
  } catch (err) { return { success: false, error: err.message }; }
}

function getNonMemberLoans(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('LOANS').getDataRange().getValues();
    var result = [];
    for (var i = 1; i < data.length; i++) {
      var mid = String(data[i][2]);
      if (mid.indexOf('NM-')===0 &&
          (data[i][11]==='Active'||data[i][11]==='Partial'||data[i][11]==='Overdue')) {
        result.push({ loanId:data[i][0], memberId:mid, memberName:data[i][3],
          balance:parseFloat(data[i][9])||0, dueDate:_fmtDate_(data[i][10]),
          status:data[i][11], notes:data[i][12]||'' });
      }
    }
    return { success: true, loans: result };
  } catch (err) { return { success: false, error: err.message }; }
}

function recordRepayment(sessionToken, formData) {
  var _a = _requireAdminSession_(sessionToken);
  if (!_a) return { success: false, sessionExpired: true };
  return _locked_(function() {
    if (!formData.confirmDuplicate) {
      var dup = _findDuplicate_('repayment', formData);
      if (dup) return { success: false, duplicate: true, error: dup.text };
    }
    var r = _recordRepaymentImpl_(sessionToken, formData);
    if (r && r.success) _pushUndo_(_a.name, 'repayment', [r.repaymentId],
      'Repayment of GHS ' + (parseFloat(formData.amountPaid) || 0).toFixed(2) + ' on ' + formData.loanId);
    return r;
  }, []);
}

function _recordRepaymentImpl_(sessionToken, formData) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var amountPaid = _money_(formData.amountPaid, 'Repayment amount');
    _ledgerDate_(formData.date, 'Repayment date');
    var loanIdIn = String(formData.loanId || '').trim();
    if (!loanIdIn) return { success: false, error: 'Select a loan.' };

    return _withLock_(function() {
      // Find and validate the loan FIRST. Previously, if the loan ID matched
      // nothing the loop just fell through: an orphan REPAYMENTS row was
      // written, the member's balance was still debited, and the member was
      // texted "This loan is now fully paid off" because newBal defaulted to 0.
      var lSheet = _getSheet_('LOANS');
      var lData  = lSheet.getDataRange().getValues();
      var li = -1;
      for (var i = 1; i < lData.length; i++) {
        if (String(lData[i][0]).trim() === loanIdIn) { li = i; break; }
      }
      if (li === -1) return { success: false, error: 'Loan ' + loanIdIn + ' was not found. Nothing has been recorded.' };

      var loanStatus = String(lData[li][11] || '');
      if (loanStatus === 'Voided') return { success: false, error: 'Loan ' + loanIdIn + ' is voided - it cannot take repayments.' };
      if (loanStatus === 'Paid')   return { success: false, error: 'Loan ' + loanIdIn + ' is already fully repaid.' };

      var totalRepayable = parseFloat(lData[li][7]) || 0;
      var alreadyRepaid  = parseFloat(lData[li][8]) || 0;
      var outstanding    = Math.round((totalRepayable - alreadyRepaid) * 100) / 100;
      if (amountPaid > outstanding + 0.005) {
        return { success: false, error: 'That payment (GHS ' + amountPaid.toFixed(2) +
          ') is more than the GHS ' + outstanding.toFixed(2) + ' still outstanding on ' + loanIdIn +
          '. Record the exact outstanding amount, or split the excess into a contribution.' };
      }

      // Monthly Split loans have their own installment ledger. Crediting the
      // loan from here as well would double-count the payment and leave the
      // installment stuck on 'Pending'.
      if (String(lData[li][17] || '') === 'Monthly Split') {
        return { success: false, error: 'Loan ' + loanIdIn + ' is a Monthly Split loan. Record this payment against the specific installment in the Monthly Split Payments tab so both ledgers stay in sync.' };
      }

      var repayId = _autoId_('REPAYMENTS','REP-',1);
      var repayMemberId   = String(lData[li][2] || '').trim();
      var repayMemberName = lData[li][3] || formData.memberName || repayMemberId;
      _getSheet_('REPAYMENTS').appendRow([repayId, formData.date, loanIdIn, repayMemberId,
        repayMemberName, amountPaid, formData.paymentMethod, formData.notes||'',
        false, '']);

      var amtR    = Math.round((alreadyRepaid + amountPaid) * 100) / 100;
      var newBal  = Math.max(0, Math.round((totalRepayable - amtR) * 100) / 100);
      var dueDate = _fmtDate_(lData[li][10]);
      // One batched write instead of three separate setValue round-trips.
      lSheet.getRange(li + 1, 9, 1, 2).setValues([[amtR, newBal]]);
      var repStatus = _loanStatusAfter_(lData[li][11], newBal, amtR);
      lSheet.getRange(li + 1, 12).setValue(repStatus);
      formData.memberId   = repayMemberId;
      formData.memberName = repayMemberName;
      var isNM = String(formData.memberId).indexOf('NM-')===0;
      if (isNM) {
        _syncNonMemberContactStatus_(formData.memberId, repStatus);
      } else {
        _invalidateMemberIndex_();
        _adjustMemberBalance_(formData.memberId, 'loanBalance', -amountPaid, true);
        var em = _getMemberEmail_(formData.memberId);
        if (em) {
          try {
            sendRepaymentConfirmationEmail_({ email:em, name:formData.memberName,
              memberId:formData.memberId, repaymentId:repayId, loanId:formData.loanId,
              amountPaid:amountPaid, remainingBalance:newBal, dueDate:dueDate, paymentMethod:formData.paymentMethod });
          } catch(e) { _logEmailFailure_('Repayment Confirmation', em, formData.memberId, e.message); }
        }
      }
      // SMS goes out for both members and non-members — it's the only
      // channel a non-member has on file.
      var repayContact = _getLoanContactInfo_(formData.memberId);
      if (repayContact && repayContact.phone) {
        var amtPaidNum = amountPaid;
        _sendSms_(repayContact.phone, sms_repaymentRecorded_({amtPaidNum: amtPaidNum, formData: formData, newBal: newBal, repayId: repayId}), 'Repayment Confirmation (Ref: ' + repayId + ')', formData.memberId, adminName);
      }
      _logAction_('REPAYMENT', repayId + ' — ' + formData.memberName + ' GHS ' +
        amountPaid.toFixed(2) + ' on ' + loanIdIn, adminName);
      _invalidateDashboardCache_();
      return { success: true, repaymentId: repayId };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// Resends the repayment confirmation SMS for an already-recorded repayment,
// without touching the ledger. Rebuilds the message from the repayment row +
// current loan balance instead of relying on the (not persisted) original text,
// so it stays accurate even if the loan moved on since (e.g. another payment
// landed in between).
function resendRepaymentSms(sessionToken, repaymentId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;

    var rData = _getSheet_('REPAYMENTS').getDataRange().getValues();
    var row = null;
    for (var i = 1; i < rData.length; i++) {
      if (String(rData[i][0]).trim() === String(repaymentId).trim()) { row = rData[i]; break; }
    }
    if (!row) return { success: false, error: 'Repayment ' + repaymentId + ' was not found.' };
    var isVoided = row[8] === true || row[8] === 'TRUE';
    if (isVoided) return { success: false, error: 'Repayment ' + repaymentId + ' was voided — not sending a confirmation for it.' };

    var loanId = String(row[2]).trim();
    var memberId = String(row[3]).trim();
    var memberName = row[4] || memberId;
    var amountPaid = parseFloat(row[5]) || 0;

    var lData = _getSheet_('LOANS').getDataRange().getValues();
    var newBal = null;
    for (var j = 1; j < lData.length; j++) {
      if (String(lData[j][0]).trim() === loanId) { newBal = parseFloat(lData[j][9]) || 0; break; }
    }
    if (newBal === null) return { success: false, error: 'Loan ' + loanId + ' was not found — cannot confirm the current balance.' };

    var contact = _getLoanContactInfo_(memberId);
    if (!contact || !contact.phone) return { success: false, error: 'No phone number on file for ' + memberName + '.' };

    var result = _sendSms_(contact.phone, sms_repaymentApplied_({amountPaid: amountPaid, loanId: loanId, newBal: newBal, repaymentId: repaymentId}), 'Repayment Confirmation (Ref: ' + repaymentId + ')', memberId, adminName);

    if (result.success) {
      _logAction_('REPAYMENT_SMS_RESENT', repaymentId + ' — ' + memberName, adminName);
      return { success: true };
    }
    return { success: false, error: result.error || 'SMS send failed.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Monthly Split Payments (installment loans) — Admin management ───────────
// Own ledger (MONTHLY_SPLIT_PAYMENTS), separate from REPAYMENTS, but every
// installment paid also writes a normal REPAYMENTS row and updates the
// parent loan balance the same way recordRepayment() does.

function getMonthlySplitPayments(sessionToken, filters) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    filters = filters || {};
    var data = _getSheet_('MONTHLY_SPLIT_PAYMENTS').getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      var r = data[i];
      if (filters.memberId && String(r[2]) !== String(filters.memberId)) continue;
      if (filters.loanId && String(r[1]) !== String(filters.loanId)) continue;
      if (filters.status && String(r[11]) !== String(filters.status)) continue;
      if (filters.dueDate) {
        var d = _safeDate_(r[6]);
        if (!d || Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') !== filters.dueDate) continue;
      }
      var mi = _getLoanContactInfo_(r[2]);
      out.push({
        scheduleId: r[0], loanId: r[1], memberId: r[2], memberName: mi?mi.name:r[2],
        installment: r[3], periodStart:_fmtDate_(r[4]), periodEnd:_fmtDate_(r[5]), dueDate:_fmtDate_(r[6]),
        interest: parseFloat(r[7])||0, principal: parseFloat(r[8])||0, totalPayable: parseFloat(r[9])||0,
        remainingBalance: parseFloat(r[10])||0, status: r[11], datePaid: r[12]?_fmtDate_(r[12]):'',
        reminderSent: r[13]===true||r[13]==='TRUE', reminderDate: r[14]?_fmtDate_(r[14]):''
      });
    }
    out.sort(function(a,b){ return new Date(a.dueDate) - new Date(b.dueDate); });
    return { success: true, installments: out };
  } catch (err) { return { success: false, error: err.message }; }
}

function markInstallmentPaid(sessionToken, scheduleId, formData) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    formData = formData || {};
    return _withLock_(function() {
      var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
      var mspData  = mspSheet.getDataRange().getValues();
      var found = -1;
      for (var i = 1; i < mspData.length; i++) { if (mspData[i][0] === scheduleId) { found = i; break; } }
      if (found === -1) return { success: false, error: 'Installment not found.' };
      var row = mspData[found];
      if (row[11] === 'Paid') return { success: false, error: 'This installment is already marked as paid.' };

      if (row[11] === 'Voided') return { success: false, error: 'This installment belongs to a voided loan.' };
      var loanId = row[1], memberId = row[2], amountPaid = parseFloat(row[9]) || 0;
      if (!(amountPaid > 0)) return { success: false, error: 'This installment has no valid amount recorded (GHS ' + row[9] + '). Fix the schedule before marking it paid.' };
      var mi = _getLoanContactInfo_(memberId);
      var memberName = mi ? mi.name : memberId;
      var payDate = formData.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

      // Find the parent loan before writing anything, so a missing loan can
      // never leave an installment marked Paid with no matching repayment.
      var lSheet = _getSheet_('LOANS'); var lData = lSheet.getDataRange().getValues();
      var lj = -1;
      for (var j = 1; j < lData.length; j++) {
        if (String(lData[j][0]).trim() === String(loanId).trim()) { lj = j; break; }
      }
      if (lj === -1) return { success: false, error: 'Parent loan ' + loanId + ' was not found. Nothing has been recorded.' };

      mspSheet.getRange(found+1,12,1,2).setValues([['Paid', payDate]]);

      var repayId = _autoId_('REPAYMENTS','REP-',1);
      _getSheet_('REPAYMENTS').appendRow([repayId, payDate, loanId, memberId, memberName,
        amountPaid, formData.paymentMethod||'Installment', 'Installment ' + row[3] + ' of loan ' + loanId + (formData.notes?(' — '+formData.notes):''),
        false, '']);

      var amtR  = Math.round(((parseFloat(lData[lj][8])||0) + amountPaid) * 100) / 100;
      var total = parseFloat(lData[lj][7])||0;
      var newBal = Math.max(0, Math.round((total - amtR) * 100) / 100);
      var dueDate = _fmtDate_(lData[lj][10]);
      var instStatus = _loanStatusAfter_(lData[lj][11], newBal, amtR);
      lSheet.getRange(lj+1, 9, 1, 2).setValues([[amtR, newBal]]);
      lSheet.getRange(lj+1,12).setValue(instStatus);
      _invalidateMemberIndex_();
      var isNM = String(memberId).indexOf('NM-')===0;
      if (isNM) {
        _syncNonMemberContactStatus_(memberId, instStatus);
      } else {
        _adjustMemberBalance_(memberId, 'loanBalance', -amountPaid, true);
        if (mi && mi.email) {
          try {
            sendRepaymentConfirmationEmail_({ email:mi.email, name:memberName, memberId:memberId,
              repaymentId:repayId, loanId:loanId, amountPaid:amountPaid, remainingBalance:newBal, dueDate:dueDate, paymentMethod:formData.paymentMethod||'Installment' });
          } catch(e) { _logEmailFailure_('Repayment Confirmation', mi.email, memberId, e.message); }
        }
      }
      if (mi && mi.phone) {
        _sendSms_(mi.phone, sms_installmentConfirmation_({amountPaid: amountPaid, loanId: loanId, newBal: newBal, row: row}), 'Installment Confirmation', memberId, adminName);
      }
      _logAction_('INSTALLMENT_PAID', scheduleId + ' — ' + memberName + ' GHS ' + amountPaid.toFixed(2) + ' on ' + loanId, adminName);
      _invalidateDashboardCache_();
      return { success: true, repaymentId: repayId, remainingBalance: newBal };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function resendInstallmentReminder(sessionToken, scheduleId) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
    var mspData  = mspSheet.getDataRange().getValues();
    for (var i = 1; i < mspData.length; i++) {
      if (mspData[i][0] === scheduleId) {
        var row = mspData[i];
        if (row[11] === 'Paid') return { success: false, error: 'This installment is already paid.' };
        var mi = _getLoanContactInfo_(row[2]);
        if (!mi || !mi.phone) return { success: false, error: 'No phone number on file for this borrower.' };
        var ir = { n: row[3], loan: row[1], amt: (parseFloat(row[9])||0).toFixed(2), due: _fmtDate_(row[6]) };
        _sendSms_(mi.phone, sms_installmentReminder_({ir: ir}), 'Installment Reminder (resent)', row[2], adminName);
        var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
        mspSheet.getRange(i+1,14).setValue(true);
        mspSheet.getRange(i+1,15).setValue(todayStr);
        _logAction_('INSTALLMENT_REMINDER_RESENT', scheduleId + ' — ' + row[1], adminName);
        return { success: true };
      }
    }
    return { success: false, error: 'Installment not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// Savings the member still holds in the pool: every contribution except those
// from a year already paid back to them in a distributed cashout. The loan
// limit is based on this, not on all-time contributions.
function _heldSavings_(memberId) {
  memberId = String(memberId || '').trim();
  var paidYears = {};
  _optSheetData_('CASHOUTS').forEach(function(r, i) {
    if (i && String(r[3]).trim() === memberId && String(r[9]) === 'Distributed') paidYears[parseInt(r[2], 10)] = true;
  });
  var held = 0;
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(c, i) {
    if (!i || String(c[2]).trim() !== memberId || c[8] === true || c[8] === 'TRUE') return;
    var d = _safeDate_(c[1]);
    if (d && paidYears[d.getFullYear()]) return;
    held += parseFloat(c[4]) || 0;
  });
  return Math.round(held * 100) / 100;
}

// Status after a payment or reversal. A loan the overdue job has marked
// Overdue stays Overdue until it is fully paid or rescheduled; a partial
// payment no longer hides it from the defaulter counts.
function _loanStatusAfter_(oldStatus, balance, repaid) {
  if (balance <= 0) return 'Paid';
  if (String(oldStatus || '') === 'Overdue') return 'Overdue';
  return repaid > 0 ? 'Partial' : 'Active';
}

function voidRepayment(sessionToken, repaymentId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a repayment.' };
    }
    return _withLock_(function() {
      var repaySheet = _getSheet_('REPAYMENTS');
      var repayData  = repaySheet.getDataRange().getValues();
      var targetRow = -1, loanId, memberId, amountPaid;
      for (var i = 1; i < repayData.length; i++) {
        if (repayData[i][0] === repaymentId) {
          if (repayData[i][8] === true || repayData[i][8] === 'TRUE') {
            return { success: false, error: 'This repayment has already been voided.' };
          }
          targetRow  = i;
          loanId     = repayData[i][2];
          memberId   = repayData[i][3];
          amountPaid = parseFloat(repayData[i][5]) || 0;
          break;
        }
      }
      if (targetRow === -1) return { success: false, error: 'Repayment not found.' };

      var lSheet = _getSheet_('LOANS');
      var lData  = lSheet.getDataRange().getValues();
      var newLoanBalance = null;
      for (var j = 1; j < lData.length; j++) {
        if (lData[j][0] === loanId) {
          var totalRepayable  = parseFloat(lData[j][7]) || 0;
          var currentRepaid   = parseFloat(lData[j][8]) || 0;
          var newAmountRepaid = Math.max(0, Math.round((currentRepaid - amountPaid) * 100) / 100);
          newLoanBalance       = Math.max(0, Math.round((totalRepayable - newAmountRepaid) * 100) / 100);
          var newStatus = _loanStatusAfter_(lData[j][11], newLoanBalance, newAmountRepaid);
          lSheet.getRange(j + 1, 9).setValue(newAmountRepaid);
          lSheet.getRange(j + 1, 10).setValue(newLoanBalance);
          lSheet.getRange(j + 1, 12).setValue(newStatus);
          break;
        }
      }

      var isNM = String(memberId).indexOf('NM-') === 0;
      if (isNM) {
        _syncNonMemberContactStatus_(memberId, newStatus);
      } else {
        _adjustMemberBalance_(memberId, 'loanBalance', amountPaid, false);
      }

      repaySheet.getRange(targetRow + 1, 9, 1, 2).setValues([[true, reason]]);

      // An installment payment writes "Installment N of loan X" in the notes.
      // Voiding it must reopen that installment, or it stays Paid and can
      // never be collected again.
      var instMatch = String(repayData[targetRow][7] || '').match(/^Installment\s+(\d+)\s+of loan\s+(\S+)/);
      if (instMatch) {
        var msp = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
        if (msp) {
          var mspRows = msp.getDataRange().getValues();
          for (var k = 1; k < mspRows.length; k++) {
            if (String(mspRows[k][1]).trim() === instMatch[2] && String(mspRows[k][3]) === instMatch[1] && mspRows[k][11] === 'Paid') {
              msp.getRange(k + 1, 12, 1, 2).setValues([['Pending', '']]);
              break;
            }
          }
        }
      }

      _logAction_('REPAYMENT_VOIDED', repaymentId + ' — ' + repayData[targetRow][4] +
        ' GHS ' + amountPaid.toFixed(2) + ' on ' + loanId + ' | Reason: ' + reason, adminName);
      _invalidateDashboardCache_();
      return { success: true };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Penalties ────────────────────────────────────────────────────────────────

function recordPenalty() { return _locked_(_recordPenalty_unlocked_, arguments); }
function _recordPenalty_unlocked_(sessionToken, formData) {
  var _a = _requireAdminSession_(sessionToken);
  if (!_a) return { success: false, sessionExpired: true };
  if (!formData.confirmDuplicate) {
    var dup = _findDuplicate_('penalty', formData);
    if (dup) return { success: false, duplicate: true, error: dup.text };
  }
  var r = _recordPenaltyImpl_(sessionToken, formData);
  if (r && r.success) _pushUndo_(_a.name, 'penalty', [r.penaltyId],
    (formData.penaltyType || 'Penalty') + ' of GHS ' + (parseFloat(formData.amount) || 0).toFixed(2) + ' for ' + (formData.memberName || formData.memberId));
  return r;
}

function _recordPenaltyImpl_(sessionToken, formData) {
  try {
    // Charging a member money is not "routine data entry" - it now needs the
    // PENALTIES permission, matching waive/void.
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var penAmount = _money_(formData.amount, 'Penalty amount');
    if (!String(formData.penaltyType || '').trim()) return { success: false, error: 'Penalty type is required.' };
    _ledgerDate_(formData.date, 'Penalty date');
    var penMemberId = String(formData.memberId || '').trim();
    if (!penMemberId) return { success: false, error: 'Select a member.' };
    var penMemberName = _getMemberNameById_(penMemberId) || formData.memberName || penMemberId;
    var penId = _autoId_('PENALTIES','PEN-',1);
    _getSheet_('PENALTIES').appendRow([penId, formData.date, penMemberId, penMemberName,
      formData.penaltyType, penAmount, 'Unpaid', formData.notes||'', '']);
    var em = _getMemberEmail_(penMemberId);
    if (em) {
      try {
        sendPenaltyNotificationEmail_({ email:em, name:penMemberName,
          memberId:penMemberId, penaltyId:penId, date:_fmtDate_(formData.date),
          penaltyType:formData.penaltyType, amount:penAmount, notes:formData.notes });
      } catch(e) { _logEmailFailure_('Penalty Notification', em, penMemberId, e.message); }
    }
    var penPhone = _getMemberPhone_(penMemberId);
    if (penPhone) {
      var penReason = formData.notes ? ('Reason: ' + formData.notes + '. ') : '';
      _sendSms_(penPhone, sms_penaltyNotice_({formData: formData, penAmount: penAmount, penId: penId, penReason: penReason}), 'Penalty Notification (Ref: ' + penId + ')', penMemberId, adminName);
    }
    _logAction_('PENALTY_RECORDED', penId + ' — ' + penMemberName + ' ' +
      formData.penaltyType + ' GHS ' + penAmount.toFixed(2), adminName);
    _invalidateDashboardCache_();
    return { success: true, penaltyId: penId };
  } catch (err) { return { success: false, error: err.message }; }
}

function markPenaltyPaid() { return _locked_(_markPenaltyPaid_unlocked_, arguments); }
function _markPenaltyPaid_unlocked_(sessionToken, penaltyId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _getSheet_('PENALTIES'); var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]===penaltyId) {
        if (data[i][6] === 'Voided') return { success: false, error: 'This penalty has been voided and cannot be marked paid.' };
        if (data[i][6] === 'Waived') return { success: false, error: 'This penalty was waived, so nothing is owed on it.' };
        if (data[i][6] === 'Paid') return { success: false, error: 'This penalty is already marked paid.' };
        sheet.getRange(i+1,7).setValue('Paid');
        _logAction_('PENALTY_PAID', penaltyId + ' — ' + data[i][3], adminName);
        _invalidateDashboardCache_();
        return { success: true };
      }
    }
    return { success: false, error: 'Penalty not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function waivePenalty() { return _locked_(_waivePenalty_unlocked_, arguments); }
function _waivePenalty_unlocked_(sessionToken, penaltyId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) return { success: false, error: 'A reason is required to waive a penalty.' };
    var sheet = _getSheet_('PENALTIES'); var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]===penaltyId) {
        if (data[i][6] === 'Voided') return { success: false, error: 'This penalty has been voided and cannot be waived.' };
        // Waiving a paid penalty would erase money the group actually received.
        if (data[i][6] === 'Paid') return { success: false, error: 'This penalty has already been paid. Void the payment instead if it was recorded by mistake.' };
        if (data[i][6] === 'Waived') return { success: false, error: 'This penalty is already waived.' };
        sheet.getRange(i+1,7).setValue('Waived');
        var existingNotes = data[i][7] || '';
        sheet.getRange(i+1,8).setValue(existingNotes + (existingNotes?' | ':'') + 'Waived: ' + reason);
        _logAction_('PENALTY_WAIVED', penaltyId + ' — ' + data[i][3] + ' | Reason: ' + reason, adminName);
        _invalidateDashboardCache_();
        return { success: true };
      }
    }
    return { success: false, error: 'Penalty not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function voidPenalty() { return _locked_(_voidPenalty_unlocked_, arguments); }
function _voidPenalty_unlocked_(sessionToken, penaltyId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a penalty.' };
    }
    var sheet = _getSheet_('PENALTIES'); var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === penaltyId) {
        if (data[i][6] === 'Voided') return { success: false, error: 'This penalty has already been voided.' };
        sheet.getRange(i + 1, 7).setValue('Voided');
        sheet.getRange(i + 1, 9).setValue(reason);
        _logAction_('PENALTY_VOIDED', penaltyId + ' — ' + data[i][3] +
          ' GHS ' + (parseFloat(data[i][5])||0).toFixed(2) + ' | Reason: ' + reason, adminName);
        _invalidateDashboardCache_();
        return { success: true };
      }
    }
    return { success: false, error: 'Penalty not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Loan Applications ────────────────────────────────────────────────────────

function reviewLoanApplication() { return _locked_(_reviewLoanApplication_unlocked_, arguments); }
function _reviewLoanApplication_unlocked_(sessionToken, appId, decision, reviewNote) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminEmail = _admin.name;
    var sheet = _getSheet_('LOAN APPLICATIONS'); var data = sheet.getDataRange().getValues();
    var reviewDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    reviewNote = (reviewNote || '').trim();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]===appId) {
        // Guards against a double-tap re-sending the decision email/SMS.
        if (data[i][7] && data[i][7] !== 'Pending') {
          return { success: false, error: 'This application has already been ' + String(data[i][7]).toLowerCase() + '.' };
        }
        sheet.getRange(i+1,8).setValue(decision);
        sheet.getRange(i+1,9).setValue(adminEmail);
        sheet.getRange(i+1,10).setValue(reviewDate);
        if (decision === 'Rejected' && reviewNote) sheet.getRange(i+1,15).setValue(reviewNote);
        var em = _getMemberEmail_(data[i][2]);
        if (em) {
          try {
            sendLoanDecisionEmail_({ email:em, name:data[i][3], memberId:data[i][2],
              appId:appId, amount:data[i][4], repaymentDate:_fmtDate_(data[i][5]),
              status:decision, reviewDate:_fmtDate_(reviewDate), reviewNote:reviewNote });
          } catch(e) { _logEmailFailure_('Loan Decision', em, data[i][2], e.message); }
        }
        var loanDecPhone = _getMemberPhone_(data[i][2]);
        if (loanDecPhone) {
          var loanAmtStr = (parseFloat(data[i][4])||0).toFixed(2);
          var loanDecMsg = sms_loanDecision_({decision: decision, loanAmtStr: loanAmtStr, repayDate: _fmtDate_(data[i][5]), reviewNote: reviewNote});
          _sendSms_(loanDecPhone, loanDecMsg, 'Loan Decision: ' + decision, data[i][2], adminEmail);
        }
        _logAction_('LOAN_APP_' + decision.toUpperCase(),
          appId + ' — ' + data[i][3] + ' GHS ' + (parseFloat(data[i][4])||0).toFixed(2), adminEmail);
        _invalidateDashboardCache_();
        return { success:true, application:{ appId:appId, memberId:data[i][2],
          memberName:data[i][3], amount:data[i][4], repaymentDate:_fmtDate_(data[i][5]),
          reason:data[i][6] } };
      }
    }
    return { success: false, error: 'Application not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Member Applications (onboarding) ─────────────────────────────────────────
// APPLICATIONS columns: A App ID, B Date Applied, C Full Name, D Phone,
// E WhatsApp, F Email, G Ghana Card No, H Status, I Reviewed By,
// J Review Date, K Notes, L DOB, M Gender, N Location, O Occupation,
// P Next of Kin Name, Q Next of Kin Phone, R How Did You Hear,
// S Contribution Type, T Contribution Amount, U Cashout Method,
// V Loan Interest, W Profile Photo URL, X Ghana Card Doc URL

function getMemberApplications(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {

    // getDisplayValues() returns strings, avoiding an Apps Script bug where
    // Date objects in getValues() fail to JSON-encode and return null.
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (!ss) return { success: false, error: 'Could not open spreadsheet.' };

    var sheet = ss.getSheetByName('APPLICATIONS');
    if (!sheet) return {
      success: true, applications: [],
      notice: 'APPLICATIONS sheet not found. Run Migration.gs addNewFeatureSheets() first.'
    };

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow <= 1) return { success: true, notice: '', applications: [] };

    // Read all data rows as display strings — no Date objects, no nulls
    var values = sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 26)).getDisplayValues();

    function sc(row, i) {
      if (i >= row.length) return '';
      var v = row[i];
      return (v === null || v === undefined) ? '' : String(v);
    }

    var apps = [];
    for (var i = 0; i < values.length; i++) {
      var r = values[i];
      apps.push({
        appId:           sc(r, 0),
        dateApplied:     sc(r, 1),
        name:            sc(r, 2),
        phone:           sc(r, 3),
        whatsapp:        sc(r, 4),
        email:           sc(r, 5),
        ghanaCard:       sc(r, 6),
        status:          sc(r, 7),
        reviewedBy:      sc(r, 8),
        reviewDate:      sc(r, 9),
        notes:           sc(r, 10),
        extra:           sc(r, 10),  // same column — Admin.html appDetail reads a.extra
        dob:             sc(r, 11),
        gender:          sc(r, 12),
        location:        sc(r, 13),
        occupation:      sc(r, 14),
        nokName:         sc(r, 15),
        nokPhone:        sc(r, 16),
        howHeard:        sc(r, 17),
        contribType:     sc(r, 18),
        contribAmount:   parseFloat(sc(r, 19)) || 0,
        cashoutMethod:   sc(r, 20),
        loanInterest:    sc(r, 21),
        profilePhotoUrl: sc(r, 22),
        ghanaCardDocUrl: sc(r, 23),
        referralCode:    sc(r, 25)
      });
    }
    apps.forEach(function(a) {
      var rf = a.referralCode ? _memberByReferralCode_(a.referralCode) : null;
      a.referredBy = rf ? rf.name + ' (' + rf.id + ')' : '';
    });

    apps.reverse(); // newest first

    return { success: true, notice: '', applications: apps };

  } catch (err) {
    Logger.log('getMemberApplications error: ' + String(err.message || err));
    return { success: false, error: String(err.message || err) };
  }
}

function reviewMemberApplication() { return _locked_(_reviewMemberApplication_unlocked_, arguments); }
function _reviewMemberApplication_unlocked_(sessionToken, appId, decision) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _ss_().getSheetByName('APPLICATIONS');
    if (!sheet) return {
      success: false,
      error: 'APPLICATIONS sheet not found. Run Migration.gs addNewFeatureSheets() first.'
    };
    var data      = sheet.getDataRange().getValues();
    var reviewDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

    for (var i = 1; i < data.length; i++) {
      if (data[i][0] !== appId) continue;
      if (data[i][7] !== 'Pending') {
        return { success: false, error: 'This application has already been ' + String(data[i][7]).toLowerCase() + '.' };
      }

      // Read all fields from the application row
      var name         = data[i][2];
      var phone        = data[i][3];
      var whatsapp     = data[i][4];
      var email        = data[i][5];
      var ghanaCard    = data[i][6]  || '';
      var contribType  = _safeCol_(data[i], 18);
      var contribAmount= parseFloat(_safeCol_(data[i], 19, 0)) || 0;
      var cashoutMethod= _safeCol_(data[i], 20);
      var profilePhoto = _safeCol_(data[i], 22);
      var ghanaCardDoc = _safeCol_(data[i], 23);
      var referralCode = String(_safeCol_(data[i], 25) || '').trim();

      if (decision === 'Approved') {
        // Monthly target: derive from contribution type and amount.
        // MEMBERS stays lean — extended fields stay in APPLICATIONS.
        var monthlyTarget = contribType === 'Weekly'
          ? contribAmount * 4
          : contribAmount;

        // _addMemberCore(), not addMember() — already inside a verified
        // session, so it skips a second token check.
        var addResult = _addMemberCore_({
          name:            name,
          phone:           phone,
          whatsapp:        whatsapp,
          email:           email,
          status:          'Active',
          ghanaCard:       ghanaCard,
          monthlyTarget:   monthlyTarget,
          photoUrl:        profilePhoto,
          ghanaCardDocUrl: ghanaCardDoc,
          contribType:     contribType,
          contribAmount:   contribAmount,
          cashoutMethod:   cashoutMethod
        }, adminName);

        if (!addResult.success) {
          return { success: false, error: 'Could not create member account: ' + addResult.error };
        }

        sheet.getRange(i + 1, 8).setValue('Approved');
        sheet.getRange(i + 1, 9).setValue(adminName);
        sheet.getRange(i + 1, 10).setValue(reviewDate);
        sheet.getRange(i + 1, 11).setValue('Created as ' + addResult.memberId);
        _logAction_('MEMBER_APP_APPROVED', appId + ' — ' + name + ' ' + addResult.memberId, adminName);
        var referredBy = '';
        if (referralCode) {
          try { var rf = _awardReferralPoint_(appId, name, referralCode, adminName, phone, addResult.memberId, [whatsapp, _safeCol_(data[i], 16)]); if (rf) referredBy = rf.name; }
          catch (re) { Logger.log('Referral award error: ' + re.message); }
        }
        return { success: true, memberId: addResult.memberId, referredBy: referredBy };
      }

      // Rejected
      sheet.getRange(i + 1, 8).setValue('Rejected');
      sheet.getRange(i + 1, 9).setValue(adminName);
      sheet.getRange(i + 1, 10).setValue(reviewDate);
      if (email) {
        try {
          sendMemberApplicationDecisionEmail_({
            email: email, name: name, appId: appId,
            status: 'Rejected', reviewDate: _fmtDate_(reviewDate)
          });
        } catch (e) { _logEmailFailure_('Member Application Decision', email, appId, e.message); }
      }
      if (phone) {
        _sendSms_(phone, sms_applicationRejected_({appId: appId, name: name, reviewDate: reviewDate}), 'Membership Application: Rejected', null, adminName, name);
      }
      _logAction_('MEMBER_APP_REJECTED', appId + ' — ' + name, adminName);
      _invalidateDashboardCache_();
      return { success: true };
    }
    return { success: false, error: 'Application not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Year-End Cashout ─────────────────────────────────────────────────────────

function previewYearEndCashout(sessionToken, year) {
  // Exposes every member's full financial position and payout figure.
  var _admin = _requirePermission_(sessionToken, 'CASHOUTS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CASHOUTS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _previewYearEndCashoutData_(year);
}

function _previewYearEndCashoutData_(year) {
  try {
    year = parseInt(year) || new Date().getFullYear();
    var members   = _getSheet_('MEMBERS').getDataRange().getValues().slice(1);
    var contribs  = _getSheet_('CONTRIBUTIONS').getDataRange().getValues().slice(1)
      .filter(function(r){ return r[8] !== true && r[8] !== 'TRUE'; });
    var penalties = _getSheet_('PENALTIES').getDataRange().getValues().slice(1)
      .filter(function(r){ return r[6] !== 'Voided'; });

    // Was a nested filter per member (O(members x contributions)); now two
    // single passes build lookup maps first.
    var contribByMember = {};
    contribs.forEach(function(c) {
      var d = _safeDate_(c[1]);
      if (!d || d.getFullYear() !== year) return;
      var k = String(c[2]).trim();
      contribByMember[k] = (contribByMember[k] || 0) + (parseFloat(c[4]) || 0);
    });
    var penaltyByMember = {};
    penalties.forEach(function(p) {
      if (p[6] !== 'Unpaid') return;
      var k = String(p[2]).trim();
      penaltyByMember[k] = (penaltyByMember[k] || 0) + (parseFloat(p[5]) || 0);
    });
    // Loan deduction from the loans themselves (MEMBERS column H is a running
    // total that can drift), plus unpaid default interest, which the cashout
    // previously ignored.
    var loanByMember = {}, diByMember = {};
    _getSheet_('LOANS').getDataRange().getValues().slice(1).forEach(function(l) {
      var st = String(l[11] || '');
      if (st !== 'Active' && st !== 'Partial' && st !== 'Overdue') return;
      var k = String(l[2]).trim();
      loanByMember[k] = (loanByMember[k] || 0) + (parseFloat(l[9]) || 0);
    });
    _optSheetData_('LOAN_DEFAULT_INTEREST').forEach(function(d, i) {
      if (!i || !d[0] || d[10] === 'Paid' || d[10] === 'Voided') return;
      var k = String(d[3]).trim();
      diByMember[k] = (diByMember[k] || 0) + (parseFloat(d[9]) || 0);
    });

    // Members receive their Projected Earnings together with their savings
    // at cashout, so it's folded into netPayout below - same model as the
    // Projected Earnings Liability report (_peModelAdmin): half of total
    // revenue, shared by each member's savings relative to everyone's.
    var peModel = _peModelAdmin_(_ss_(), year);

    var preview = members
      .filter(function(m){ return m[8]==='Active'; })
      .map(function(m) {
        var memberId = m[0];
        var mKey = String(memberId).trim();
        var yearContrib     = Math.round((contribByMember[mKey] || 0) * 100) / 100;
        var loanBalance     = Math.round((loanByMember[mKey] || 0) * 100) / 100;
        var unpaidPenalties = Math.round((penaltyByMember[mKey] || 0) * 100) / 100;
        var unpaidDefaultInterest = Math.round((diByMember[mKey] || 0) * 100) / 100;
        var projectedEarnings = _peEarningFor_(peModel, mKey);
        var netPayout = Math.round((yearContrib - loanBalance - unpaidPenalties - unpaidDefaultInterest + projectedEarnings) * 100) / 100;
        return { memberId:memberId, name:m[1], yearContrib:yearContrib,
          loanBalance:loanBalance, unpaidPenalties:unpaidPenalties, unpaidDefaultInterest:unpaidDefaultInterest,
          projectedEarnings:projectedEarnings, netPayout:netPayout };
      });

    preview.sort(function(a,b){ return a.name.localeCompare(b.name); });
    var totalPool   = preview.reduce(function(s,p){ return s+p.yearContrib; }, 0);
    var totalPayout = preview.reduce(function(s,p){ return s+Math.max(0,p.netPayout); }, 0);
    var totalProjectedEarnings = preview.reduce(function(s,p){ return s+p.projectedEarnings; }, 0);
    // Negative net payouts were silently floored to zero, so pool - payout never
    // reconciled and the shortfall was invisible. Report it explicitly.
    var deficitCarried = preview.reduce(function(s,p){ return s + Math.min(0, p.netPayout); }, 0);
    var membersInDeficit = preview.filter(function(p){ return p.netPayout < 0; }).length;

    return { success:true, year:year, preview:preview,
      totalPool: Math.round(totalPool * 100) / 100,
      totalPayout: Math.round(totalPayout * 100) / 100,
      totalProjectedEarnings: Math.round(totalProjectedEarnings * 100) / 100,
      deficitCarried: Math.round(Math.abs(deficitCarried) * 100) / 100,
      membersInDeficit: membersInDeficit };
  } catch (err) { return { success: false, error: err.message }; }
}

function executeYearEndCashout(sessionToken, year, notes) {
  try {
    var _admin = _requirePermission_(sessionToken, 'CASHOUTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CASHOUTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    year = parseInt(year) || new Date().getFullYear();
    // This is the highest-stakes operation in the product, and it used to run
    // with no lock and no resume path:
    //   * the "already done for this year" check happened OUTSIDE any lock, so a
    //     double-click or a retry could execute the whole payout twice, sending
    //     every member two payout notifications;
    //   * per member it did _autoId() (a full CASHOUTS read), _getMemberEmail()
    //     and _getMemberPhone() (two full MEMBERS reads), an email send and an
    //     SMS send - which reliably blows Apps Script's 6-minute ceiling on a
    //     real roster. When it timed out mid-run, some members were recorded and
    //     notified, and re-running was then blocked outright.
    // Now: locked, ledger writes batched and committed BEFORE any notification,
    // per-member resumable, and it reports partial progress instead of stalling.
    var CASHOUT_TIME_BUDGET_MS = 240000; // stop cleanly at 4 min, well inside the 6 min limit
    var startedAt = Date.now();

    return _withLock_(function() {
      var cashoutSheet = _getSheet_('CASHOUTS');
      var existing     = cashoutSheet.getDataRange().getValues();

      // Which members already have a row for this year (resume support).
      var doneForYear = {};
      var anyForYear  = false;
      for (var e = 1; e < existing.length; e++) {
        if (parseInt(existing[e][2], 10) === year) {
          doneForYear[String(existing[e][3]).trim()] = String(existing[e][9] || 'Pending');
          anyForYear = true;
        }
      }

      var preview = _previewYearEndCashoutData_(year);
      if (!preview.success) return preview;

      var pending = preview.preview.filter(function(p) {
        return !Object.prototype.hasOwnProperty.call(doneForYear, String(p.memberId).trim());
      });

      if (anyForYear && !pending.length) {
        return { success:false, error:'A cashout for '+year+' has already been fully recorded for all '+
          Object.keys(doneForYear).length+' members.' };
      }

      var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(),'yyyy-MM-dd');
      var idBase = parseInt(String(_autoId_('CASHOUTS','CO-',1)).substring(3), 10) || 1;

      // 1. Commit every ledger row in ONE batched write first, so a later
      //    notification failure or timeout can never leave the ledger partial.
      var rows = pending.map(function(p, k) {
        return [ 'CO-' + String(idBase + k).padStart(3, '0'), date, year, p.memberId, p.name,
                 p.yearContrib, p.loanBalance, p.unpaidPenalties, p.netPayout, 'Pending', notes||'', p.projectedEarnings,
                 p.unpaidDefaultInterest ];
      });
      if (rows.length) {
        cashoutSheet.getRange(cashoutSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      }

      // 2. Notify, tracking how far we got. Ledger is already safe.
      var notified = 0, notifyFailed = 0, timedOut = false;
      for (var i = 0; i < pending.length; i++) {
        if (Date.now() - startedAt > CASHOUT_TIME_BUDGET_MS) { timedOut = true; break; }
        var p = pending[i];
        try {
          var cEmail = _getMemberEmail_(p.memberId); // O(1) against the cached member index
          if (cEmail) {
            try {
              sendCashoutNotificationEmail_({ email:cEmail, name:p.name, memberId:p.memberId, year:year,
                yearContrib:p.yearContrib, loanBalance:p.loanBalance, unpaidPenalties:p.unpaidPenalties,
                projectedEarnings:p.projectedEarnings, unpaidDefaultInterest:p.unpaidDefaultInterest,
                netPayout:p.netPayout, distributed:false });
            } catch(e) { notifyFailed++; _logEmailFailure_('Cashout Notification', cEmail, p.memberId, e.message); }
          }
          var cPhone = _getMemberPhone_(p.memberId);
          if (cPhone) {
            _sendSms_(cPhone, sms_cashoutCalculated_({p: p, year: year}), year + ' Cashout Calculated', p.memberId, adminName);
          }
          notified++;
        } catch (e) {
          notifyFailed++;
          Logger.log('Cashout notification failed for ' + p.memberId + ': ' + e.message);
        }
      }

      _logAction_('YEAR_END_CASHOUT',
        year+' — '+pending.length+' members recorded'+
        (anyForYear ? ' (resumed run)' : '')+
        ', pool: GHS '+preview.totalPool.toFixed(2)+
        ', notified: '+notified+(notifyFailed?(', notify failures: '+notifyFailed):'')+
        (timedOut?' | NOTIFICATIONS INCOMPLETE (time budget reached)':''), adminName);
      _invalidateDashboardCache_();

      return { success:true, count:pending.length, resumed: anyForYear,
        notified: notified, notifyFailed: notifyFailed, timedOut: timedOut,
        totalPool:preview.totalPool, totalPayout:preview.totalPayout,
        deficitCarried: preview.deficitCarried,
        message: timedOut
          ? ('All '+pending.length+' cashout records were saved, but notifications stopped early to stay inside the execution limit. Re-run to notify the rest - already-recorded members are skipped.')
          : ('Recorded '+pending.length+' cashout records and notified '+notified+' members.') };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function getCashoutHistory(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('CASHOUTS').getDataRange().getValues();
    return {
      success: true,
      records: data.slice(1).map(function(r){
        return { cashoutId:r[0], date:_fmtDate_(r[1]), year:r[2], memberId:r[3],
          memberName:r[4], yearContrib:parseFloat(r[5])||0, loanBalance:parseFloat(r[6])||0,
          penalties:parseFloat(r[7])||0, netPayout:parseFloat(r[8])||0,
          status:r[9], notes:r[10], projectedEarnings:parseFloat(r[11])||0, defaultInterest:parseFloat(r[12])||0 };
      })
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// Settles what a cashout deducted. The payout already took the member's loan,
// default interest and penalties out of their savings, so on distribution
// those items are marked paid: loans first (oldest first), then default
// interest, then penalties. Only the part actually covered by savings is
// settled; a shortfall stays owed. Anything the deduction can no longer
// find (the member paid it some other way after the preview) is added back
// to their payout. Returns { settled, refund, notes }.
function _settleCashoutOffsets_(row, cashoutId, year, adminName) {
  var memberId = String(row[3]).trim();
  var deducted = (parseFloat(row[6]) || 0) + (parseFloat(row[7]) || 0) + (parseFloat(row[12]) || 0);
  var shortfall = Math.max(0, -(parseFloat(row[8]) || 0));
  var budget = Math.round(Math.max(0, deducted - shortfall) * 100) / 100;
  var start = budget, notes = [];
  if (budget <= 0) return { settled: 0, refund: 0, notes: notes };
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var tag = 'Cashout offset ' + year + ' (' + cashoutId + ')';

  // 1. Loans, oldest first.
  var lSheet = _getSheet_('LOANS'), lData = lSheet.getDataRange().getValues();
  var open = [];
  for (var i = 1; i < lData.length; i++) {
    var st = String(lData[i][11] || '');
    if (String(lData[i][2]).trim() === memberId && (st === 'Active' || st === 'Partial' || st === 'Overdue') && (parseFloat(lData[i][9]) || 0) > 0) open.push(i);
  }
  open.sort(function(x, y) { return (_safeDate_(lData[x][1]) || 0) - (_safeDate_(lData[y][1]) || 0); });
  var repSheet = _getSheet_('REPAYMENTS');
  open.forEach(function(i) {
    if (budget <= 0) return;
    var bal = parseFloat(lData[i][9]) || 0, pay = Math.min(bal, budget);
    pay = Math.round(pay * 100) / 100;
    var repaid = Math.round(((parseFloat(lData[i][8]) || 0) + pay) * 100) / 100;
    var newBal = Math.max(0, Math.round(((parseFloat(lData[i][7]) || 0) - repaid) * 100) / 100);
    repSheet.appendRow([_autoId_('REPAYMENTS', 'REP-', 1), today, lData[i][0], memberId, row[4], pay, 'Cashout offset', tag, false, '']);
    lSheet.getRange(i + 1, 9, 1, 2).setValues([[repaid, newBal]]);
    lSheet.getRange(i + 1, 12).setValue(_loanStatusAfter_(lData[i][11], newBal, repaid));
    // Monthly Split loans: mark the installments the offset fully covers.
    if (String(lData[i][17] || '') === 'Monthly Split') {
      var msp = _ss_().getSheetByName('MONTHLY_SPLIT_PAYMENTS');
      if (msp) {
        var mRows = msp.getDataRange().getValues(), left = pay;
        for (var k = 1; k < mRows.length && left > 0; k++) {
          if (String(mRows[k][1]).trim() !== String(lData[i][0]).trim() || mRows[k][11] === 'Paid' || mRows[k][11] === 'Voided') continue;
          var due = parseFloat(mRows[k][9]) || 0;
          if (due <= left + 0.004) { msp.getRange(k + 1, 12, 1, 2).setValues([['Paid', today]]); left = Math.round((left - due) * 100) / 100; }
          else { notes.push('installment ' + mRows[k][3] + ' of ' + lData[i][0] + ' part-covered (GHS ' + left.toFixed(2) + ')'); left = 0; }
        }
      }
    }
    _adjustMemberBalance_(memberId, 'loanBalance', -pay, true);
    budget = Math.round((budget - pay) * 100) / 100;
    notes.push(lData[i][0] + ' GHS ' + pay.toFixed(2));
  });

  // 2. Default interest, then 3. penalties: each charge settled only if fully covered.
  var diS = _ss_().getSheetByName('LOAN_DEFAULT_INTEREST');
  if (diS && budget > 0) {
    var dD = diS.getDataRange().getValues();
    for (var d = 1; d < dD.length && budget > 0; d++) {
      if (String(dD[d][3]).trim() !== memberId || dD[d][10] === 'Paid' || dD[d][10] === 'Voided') continue;
      var amt = Math.round((parseFloat(dD[d][9]) || 0) * 100) / 100;
      if (amt > budget + 0.004) continue;
      diS.getRange(d + 1, 11, 1, 2).setValues([['Paid', (dD[d][11] || '') + ' -- settled GHS ' + amt.toFixed(2) + ' (' + tag + ') by ' + adminName + ' on ' + today]]);
      budget = Math.round((budget - amt) * 100) / 100;
      notes.push(dD[d][0] + ' GHS ' + amt.toFixed(2));
    }
  }
  var pS = _getSheet_('PENALTIES'), pD = pS.getDataRange().getValues();
  for (var q = 1; q < pD.length && budget > 0; q++) {
    if (String(pD[q][2]).trim() !== memberId || pD[q][6] !== 'Unpaid') continue;
    var pa = Math.round((parseFloat(pD[q][5]) || 0) * 100) / 100;
    if (pa > budget + 0.004) continue;
    pS.getRange(q + 1, 7).setValue('Paid');
    pS.getRange(q + 1, 8).setValue((pD[q][7] || '') + (pD[q][7] ? ' | ' : '') + tag);
    budget = Math.round((budget - pa) * 100) / 100;
    notes.push(pD[q][0] + ' GHS ' + pa.toFixed(2));
  }
  return { settled: Math.round((start - budget) * 100) / 100, refund: budget, notes: notes };
}

function markCashoutDistributed() { return _locked_(_markCashoutDistributed_unlocked_, arguments); }
function _markCashoutDistributed_unlocked_(sessionToken, year) {
  try {
    var _admin = _requirePermission_(sessionToken, 'CASHOUTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CASHOUTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _getSheet_('CASHOUTS'); var data = sheet.getDataRange().getValues();
    var count = 0;
    for (var i = 1; i < data.length; i++) {
      if (parseInt(data[i][2])===parseInt(year) && data[i][9]==='Pending') {
        // Settle the deducted loan, default interest and penalties first; any
        // deduction that no longer has anything to settle goes back to the member.
        var off = _settleCashoutOffsets_(data[i], data[i][0], year, adminName);
        if (off.refund > 0) {
          data[i][8] = Math.round((Math.max(0, parseFloat(data[i][8]) || 0) + off.refund) * 100) / 100;
          sheet.getRange(i+1,9).setValue(data[i][8]);
          sheet.getRange(i+1,11).setValue((data[i][10] ? data[i][10] + ' | ' : '') + 'GHS ' + off.refund.toFixed(2) + ' added back: already paid since the preview');
        }
        sheet.getRange(i+1,10).setValue('Distributed');
        if (off.settled > 0 || off.refund > 0) {
          _logAction_('CASHOUT_OFFSET', data[i][0] + ' ' + data[i][3] + ' settled GHS ' + off.settled.toFixed(2) +
            (off.refund > 0 ? ', added back GHS ' + off.refund.toFixed(2) : '') + (off.notes.length ? ' | ' + off.notes.join('; ') : ''), adminName);
        }
        count++;

        var cMemberId = data[i][3], cName = data[i][4];
        var cEmail = _getMemberEmail_(cMemberId);
        if (cEmail) {
          try {
            sendCashoutNotificationEmail_({ email:cEmail, name:cName, memberId:cMemberId, year:year,
              yearContrib:parseFloat(data[i][5])||0, loanBalance:parseFloat(data[i][6])||0,
              unpaidPenalties:parseFloat(data[i][7])||0, projectedEarnings:parseFloat(data[i][11])||0,
              unpaidDefaultInterest:parseFloat(data[i][12])||0,
              netPayout:parseFloat(data[i][8])||0, distributed:true });
          } catch(e) { _logEmailFailure_('Cashout Notification', cEmail, cMemberId, e.message); }
        }
        var cPhone = _getMemberPhone_(cMemberId);
        if (cPhone) {
          var payout = parseFloat(data[i][8]) || 0;
          _sendSms_(cPhone, sms_cashoutDistributed_({cName: cName, payout: payout, year: year}), year + ' Cashout Distributed', cMemberId, adminName);
        }
      }
    }
    _logAction_('CASHOUT_DISTRIBUTED', year+' — '+count+' records marked distributed', adminName);
    _invalidateMemberIndex_();
    _invalidateDashboardCache_();
    return { success: true, count: count };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Member login lockout management ──────────────────────────────────────────

function getMemberLockoutStatus(sessionToken, memberId) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var sheet = _ss_().getSheetByName('LOGIN_LOCKOUTS');
    if (!sheet) return { success: true, locked: false, attempts: 0 };
    var id = String(memberId).trim().toUpperCase();
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === id) {
        var lockedUntil = data[i][2] ? _safeDate_(data[i][2]) : null;
        var isLocked = lockedUntil && Date.now() < lockedUntil.getTime();
        return {
          success: true,
          locked: !!isLocked,
          attempts: parseInt(data[i][1], 10) || 0,
          lockedUntil: isLocked ? Utilities.formatDate(lockedUntil, Session.getScriptTimeZone(), 'dd MMM HH:mm') : null
        };
      }
    }
    return { success: true, locked: false, attempts: 0 };
  } catch (err) { return { success: false, error: err.message }; }
}

function adminClearMemberLockout(sessionToken, memberId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _ss_().getSheetByName('LOGIN_LOCKOUTS');
    if (!sheet) return { success: false, error: 'LOGIN_LOCKOUTS sheet not found. Run Migration.gs addNewFeatureSheets() first.' };
    var id = String(memberId).trim().toUpperCase();
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === id) {
        sheet.getRange(i + 1, 2).setValue(0);
        sheet.getRange(i + 1, 3).setValue('');
        _logAction_('MEMBER_LOCKOUT_CLEARED', memberId, adminName);
        return { success: true };
      }
    }
    return { success: true, notice: 'No lockout record found for ' + memberId + ' — they may not have been locked out.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Admin PIN lockout management ─────────────────────────────────────────────

function adminClearPinLockout(sessionToken, pin) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!pin || !String(pin).trim()) return { success: false, error: 'Enter the PIN that is locked out.' };
    _clearPinFailures_(String(pin).trim());
    _clearGlobalPinFailures_();
    _logAction_('PIN_LOCKOUT_CLEARED', 'A PIN lockout was manually cleared by an admin.', adminName);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── PIN hashing ────────────────────────────────────────────────────────────
// A 4-8 digit PIN has at most ~10^8 candidates, so a bare SHA-256 of it can be
// brute-forced offline in seconds by anyone who can read the ADMINS sheet (every
// admin, plus anyone holding a leaked backup). Two changes fix that:
//   1. A PEPPER kept in Script Properties - NOT in the spreadsheet. A leaked
//      sheet/backup is now useless on its own.
//   2. Key stretching (iterated SHA-256) to make bulk guessing expensive.
// Stored format is 'v2$<hex>'. Legacy bare-hex hashes still verify and are
// transparently upgraded on the owner's next successful login.
var _PIN_HASH_ITERATIONS = 1200;

function _hexDigest_(bytes) {
  return bytes.map(function(b) { return (b < 0 ? b + 256 : b).toString(16).padStart(2, '0'); }).join('');
}

function _pinPepper_() {
  var props = PropertiesService.getScriptProperties();
  var pepper = props.getProperty('PIN_PEPPER');
  if (!pepper) {
    pepper = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PIN_PEPPER', pepper);
    Logger.log('PIN_PEPPER generated and stored in Script Properties. Back this value up: losing it invalidates every admin PIN.');
  }
  return pepper;
}

function _hashPinLegacy_(pin) {
  return _hexDigest_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pin).trim()));
}

function _hashPinV2_(pin) {
  var pepper = _pinPepper_();
  var acc = String(pin).trim() + '|' + pepper;
  for (var i = 0; i < _PIN_HASH_ITERATIONS; i++) {
    acc = _hexDigest_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, acc + '|' + i));
  }
  return 'v2$' + acc;
}

// Hash used for all NEW writes.
function _hashPin_(pin) {
  return _hashPinV2_(pin);
}

// Constant-ish time compare (avoids early-exit on first differing char).
function _safeEquals_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= (a.charCodeAt(i) ^ b.charCodeAt(i));
  return diff === 0;
}

// Both candidate hashes for a PIN, computed once. The v2 hash costs
// _PIN_HASH_ITERATIONS digests, so deriving it per ADMINS row would make login
// cost scale with the number of admins.
function _pinCandidates_(pin) {
  return { v2: _hashPinV2_(pin), legacy: _hashPinLegacy_(pin) };
}

// Verifies a PIN against a stored value of either format.
// Pass `cand` from _pinCandidates() when checking many rows.
// Returns { ok: bool, needsUpgrade: bool }.
function _pinMatches_(pin, stored, cand) {
  stored = String(stored || '').trim();
  if (!stored) return { ok: false, needsUpgrade: false };
  cand = cand || _pinCandidates_(pin);
  if (stored.indexOf('v2$') === 0) {
    return { ok: _safeEquals_(cand.v2, stored), needsUpgrade: false };
  }
  var legacyOk = _safeEquals_(cand.legacy, stored);
  return { ok: legacyOk, needsUpgrade: legacyOk };
}

// ── Global brute-force brake ───────────────────────────────────────────────
// The per-PIN counter below is keyed on the PIN being tried, so an attacker
// walking 0000-9999 never trips it (each candidate gets its own fresh budget).
// This counter is keyed on nothing at all - it counts every failed login
// attempt reaching the app, which is exactly what enumeration looks like.
var _PIN_GLOBAL_MAX_FAILURES  = 25;
var _PIN_GLOBAL_WINDOW_SECONDS = 15 * 60;
var _PIN_GLOBAL_KEY = 'PIN_GLOBAL_FAILURES';

function _checkGlobalPinLockout_() {
  var raw = CacheService.getScriptCache().get(_PIN_GLOBAL_KEY);
  if (!raw) return { locked: false };
  var state;
  try { state = JSON.parse(raw); } catch (e) { return { locked: false }; }
  if (state.lockedUntil && Date.now() < state.lockedUntil) {
    return { locked: true, remainingSeconds: Math.ceil((state.lockedUntil - Date.now()) / 1000) };
  }
  return { locked: false };
}

function _recordGlobalPinFailure_() {
  var cache = CacheService.getScriptCache();
  var raw = cache.get(_PIN_GLOBAL_KEY);
  var state = { count: 0, lockedUntil: 0 };
  if (raw) { try { state = JSON.parse(raw); } catch (e) {} }
  state.count = (state.count || 0) + 1;
  if (state.count >= _PIN_GLOBAL_MAX_FAILURES) {
    state.lockedUntil = Date.now() + (_PIN_GLOBAL_WINDOW_SECONDS * 1000);
    _logAction_('PIN_BRUTE_FORCE_BRAKE', state.count + ' failed admin logins in the last 15 minutes - login temporarily frozen.', 'System');
  }
  cache.put(_PIN_GLOBAL_KEY, JSON.stringify(state), _PIN_GLOBAL_WINDOW_SECONDS);
}

function _clearGlobalPinFailures_() {
  try { CacheService.getScriptCache().remove(_PIN_GLOBAL_KEY); } catch (e) {}
}

// ── Admin management ─────────────────────────────────────────────────────
// PINs are never sent to the client, even hashed. Mutating functions here
// guard against removing the last admin with Admin Management permission.

function getAdminsList(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: true, admins: [] };
    var data = sheet.getDataRange().getValues();
    var _pc = _adminPhoneCol_(sheet, false);
    var admins = [];
    for (var i = 1; i < data.length; i++) {
      if (!String(data[i][0] || '').trim()) continue;
      admins.push({
        row:         i + 1,
        phone:       _pc ? String(data[i][_pc - 1] || '') : '',
        name:        data[i][0],
        status:      String(data[i][2] || 'Active').trim() || 'Active',
        permissions: _readAdminPermissionsFromRow_(data[i])
      });
    }
    return { success: true, admins: admins, currentAdminName: _admin.name, permissionKeys: ADMIN_PERMISSIONS, permissionLabels: ADMIN_PERMISSION_LABELS };
  } catch (err) { return { success: false, error: err.message }; }
}

// Counts Active admins with ADMIN_MANAGEMENT permission, optionally
// excluding one row.
function _countOtherActiveAdminManagers_(excludeRow) {
  var sheet = _ss_().getSheetByName('ADMINS');
  if (!sheet) return 0;
  var data = sheet.getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    if (excludeRow && (i + 1) === excludeRow) continue;
    var status = String(data[i][2] || 'Active').trim() || 'Active';
    if (status.toLowerCase() !== 'active') continue;
    if (_readAdminPermissionsFromRow_(data[i]).ADMIN_MANAGEMENT) count++;
  }
  return count;
}

function addAdmin(sessionToken, name, pin, permissions) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };

    name = String(name || '').trim();
    var pinTrimmed = String(pin || '').trim();
    var perms = _normalizePermissions_(permissions);
    if (!name) return { success: false, error: 'Name is required.' };
    if (!/^\d{6,8}$/.test(pinTrimmed)) return { success: false, error: 'PIN must be 6–8 digits.' };

    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) {
      Logger.log('ADMINS sheet not found. Run Migration.gs addNewFeatureSheets() first.');
      return { success: false, error: 'Admin records are unavailable. Please contact your administrator.' };
    }
    var data = sheet.getDataRange().getValues();
    var addCand = _pinCandidates_(pinTrimmed);
    for (var i = 1; i < data.length; i++) {
      // Compare via _pinMatches so legacy bare-hash rows are still detected.
      if (_pinMatches_(pinTrimmed, data[i][1], addCand).ok) {
        return { success: false, error: 'That PIN is already in use by another admin. Choose a different one.' };
      }
    }
    var hashed = _hashPin_(pinTrimmed);
    _ensureAdminColumns_(sheet);

    var row = [name, hashed, 'Active', '']; // col D (legacy Role) left blank for new admins
    ADMIN_PERMISSIONS.forEach(function(key){ row.push(!!perms[key]); });
    sheet.appendRow(row);
    var newRowNum = sheet.getLastRow();
    sheet.getRange(newRowNum, ADMIN_PERMISSIONS_COL_START, 1, ADMIN_PERMISSIONS.length).insertCheckboxes();
    _logAction_('ADMIN_ADDED', name + ' (' + _permissionsSummary_(perms) + ')', _admin.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// Short human-readable summary of a permissions object, for audit-log text.
function _permissionsSummary_(perms) {
  var on = ADMIN_PERMISSIONS.filter(function(k){ return perms[k]; });
  if (on.length === ADMIN_PERMISSIONS.length) return 'all permissions';
  if (on.length === 0) return 'no special permissions';
  return on.join(', ');
}

function updateAdminPermissions(sessionToken, row, permissions) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };

    // A partial list would silently switch every missing permission OFF.
    if (!permissions || typeof permissions !== 'object' || Array.isArray(permissions) ||
        ADMIN_PERMISSIONS.some(function(k) { return typeof permissions[k] !== 'boolean'; })) {
      return { success: false, error: 'The permission list was incomplete, so nothing was changed. Reload the page and try again.' };
    }
    var newPerms = _normalizePermissions_(permissions);
    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: false, error: 'ADMINS sheet not found.' };
    row = parseInt(row);
    _ensureAdminColumns_(sheet);
    var rowVals = sheet.getRange(row, 1, 1, ADMIN_PERMISSIONS_COL_START + ADMIN_PERMISSIONS.length - 1).getValues()[0];
    if (!rowVals[0]) return { success: false, error: 'Admin not found.' };
    var _before = _readAdminPermissionsFromRow_(rowVals);
    var _turnedOff = ADMIN_PERMISSIONS.filter(function(k) { return _before[k] && !newPerms[k]; });
    var _turnedOn  = ADMIN_PERMISSIONS.filter(function(k) { return !_before[k] && newPerms[k]; });

    if (!newPerms.ADMIN_MANAGEMENT && _readAdminPermissionsFromRow_(rowVals).ADMIN_MANAGEMENT && _countOtherActiveAdminManagers_(row) === 0) {
      return { success: false, error: 'Can\'t remove Admin Management from ' + rowVals[0] + ' — they\'re the last active admin who can manage admins. Grant it to someone else first.' };
    }

    var permsRow = ADMIN_PERMISSIONS.map(function(key){ return !!newPerms[key]; });
    var target = sheet.getRange(row, ADMIN_PERMISSIONS_COL_START, 1, ADMIN_PERMISSIONS.length);
    target.insertCheckboxes();
    target.setValues([permsRow]);
    _logAction_('ADMIN_PERMISSIONS_CHANGED', rowVals[0] + ' — ' + _permissionsSummary_(newPerms) +
      (_turnedOff.length ? ' | turned OFF: ' + _turnedOff.join(', ') : '') + (_turnedOn.length ? ' | turned ON: ' + _turnedOn.join(', ') : ''), _admin.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

function updateAdminStatus(sessionToken, row, newStatus) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };

    newStatus = (newStatus === 'Inactive') ? 'Inactive' : 'Active';
    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: false, error: 'ADMINS sheet not found.' };
    row = parseInt(row);
    _ensureAdminColumns_(sheet);
    var rowVals = sheet.getRange(row, 1, 1, ADMIN_PERMISSIONS_COL_START + ADMIN_PERMISSIONS.length - 1).getValues()[0];
    if (!rowVals[0]) return { success: false, error: 'Admin not found.' };
    var isAdminManager = _readAdminPermissionsFromRow_(rowVals).ADMIN_MANAGEMENT;

    if (newStatus === 'Inactive' && isAdminManager && _countOtherActiveAdminManagers_(row) === 0) {
      return { success: false, error: 'Can\'t deactivate ' + rowVals[0] + ' — they\'re the last active admin who can manage admins. Grant Admin Management to someone else first.' };
    }

    sheet.getRange(row, 3).setValue(newStatus);
    _logAction_('ADMIN_STATUS_CHANGED', rowVals[0] + ' ' + newStatus, _admin.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

function resetAdminPin(sessionToken, row, newPin) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };

    var pinTrimmed = String(newPin || '').trim();
    if (!/^\d{6,8}$/.test(pinTrimmed)) return { success: false, error: 'PIN must be 6–8 digits.' };

    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: false, error: 'ADMINS sheet not found.' };
    row = parseInt(row);
    var rowVals = sheet.getRange(row, 1, 1, 4).getValues()[0];
    if (!rowVals[0]) return { success: false, error: 'Admin not found.' };

    var data = sheet.getDataRange().getValues();
    var resetCand = _pinCandidates_(pinTrimmed);
    for (var i = 1; i < data.length; i++) {
      // Via _pinMatches so legacy bare-hash rows are still detected as duplicates.
      if ((i + 1) !== row && _pinMatches_(pinTrimmed, data[i][1], resetCand).ok) {
        return { success: false, error: 'That PIN is already in use by another admin. Choose a different one.' };
      }
    }
    var hashed = _hashPin_(pinTrimmed);

    sheet.getRange(row, 2).setValue(hashed);
    _logAction_('ADMIN_PIN_RESET', rowVals[0], _admin.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Full backup export ────────────────────────────────────────────────────────

function exportFullBackup(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var ss = _ss_();
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HH-mm');
    var backupName = 'StackUp Nest Backup — ' + timestamp;

    var _bk = _makeBackupCopy_(backupName);
    var folder = _bk.folder, copiedFile = _bk.file;

    _logAction_('BACKUP_EXPORTED', backupName, adminName);
    return { success: true, url: copiedFile.getUrl(), name: backupName };
  } catch (err) { return { success: false, error: err.message }; }
}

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
// once). Keeps the most recent KEEP_BACKUPS_COUNT backups, deletes older.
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

function _pruneOldBackups_(folder) {
  try {
    var files = folder.getFiles();
    var backups = [];
    while (files.hasNext()) {
      var f = files.next();
      backups.push({ file: f, date: f.getDateCreated() });
    }
    backups.sort(function(a, b) { return b.date - a.date; }); // newest first
    for (var i = KEEP_BACKUPS_COUNT; i < backups.length; i++) {
      backups[i].file.setTrashed(true);
    }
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

// ── Duplicate payment guard ────────────────────────────────────────────────
function _findDuplicate_(kind, f) {
  try {
    var amt = parseFloat(f.amount !== undefined ? f.amount : f.amountPaid) || 0;
    var day = _isoDayValue_(f.date);
    var i, r, data;
    if (kind === 'contribution') {
      var mid = String(f.memberId || '').trim();
      data = _getSheet_('CONTRIBUTIONS').getDataRange().getValues();
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (_isVoidFlag_(r[8])) continue;
        if (String(r[2]).trim() === mid && Math.abs((parseFloat(r[4]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: ' + (r[3] || mid) + ' already has a GHS ' + amt.toFixed(2) +
            ' contribution on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    } else if (kind === 'repayment') {
      var lid = String(f.loanId || '').trim();
      data = _getSheet_('REPAYMENTS').getDataRange().getValues();
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (_isVoidFlag_(r[8])) continue;
        if (String(r[2]).trim() === lid && Math.abs((parseFloat(r[5]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: loan ' + lid + ' already has a GHS ' + amt.toFixed(2) +
            ' repayment on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    } else if (kind === 'penalty') {
      var pm = String(f.memberId || '').trim();
      data = _getSheet_('PENALTIES').getDataRange().getValues();
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (r[6] === 'Voided' || r[6] === 'Waived') continue;
        if (String(r[2]).trim() === pm && String(r[4]) === String(f.penaltyType) &&
            Math.abs((parseFloat(r[5]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: ' + (r[3] || pm) + ' already has a ' + r[4] + ' penalty of GHS ' +
            amt.toFixed(2) + ' on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    } else if (kind === 'dividend') {
      var dm = String(f.memberId || '').trim();
      data = _optSheetData_('DIVIDENDS');
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (_isVoidFlag_(r[9])) continue;
        if (String(r[2]).trim() === dm && Math.abs((parseFloat(r[4]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: ' + (r[3] || dm) + ' already has a GHS ' + amt.toFixed(2) +
            ' dividend payout on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    }
  } catch (e) { Logger.log('_findDuplicate failed: ' + e.message); }
  return null;
}

// ── Undo ───────────────────────────────────────────────────────────────────
var _UNDO_KEY = 'UNDO_STACK';
var _UNDO_WINDOW_MS = 60 * 60 * 1000; // 1 hour
function _undoRead_() { try { return JSON.parse(_SP.getProperty(_UNDO_KEY) || '[]'); } catch (e) { return []; } }
function _pushUndo_(adminName, type, ids, summary) {
  try {
    var st = _undoRead_();
    st.push({ t: Date.now(), by: adminName, type: type, ids: ids, summary: summary });
    if (st.length > 30) st = st.slice(-30);
    _SP.setProperty(_UNDO_KEY, JSON.stringify(st));
  } catch (e) { Logger.log('_pushUndo failed: ' + e.message); }
}
function _latestUndoFor_(adminName) {
  var st = _undoRead_();
  for (var i = st.length - 1; i >= 0; i--) {
    if (st[i].by === adminName && Date.now() - st[i].t <= _UNDO_WINDOW_MS) return { index: i, item: st[i], stack: st };
  }
  return null;
}

function getUndoItem(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'UNDO');
    if (_admin === 'FORBIDDEN') return { success: true, item: null };
    if (!_admin) return { success: false, sessionExpired: true };
    var f = _latestUndoFor_(_admin.name);
    return { success: true, item: f ? { summary: f.item.summary, type: f.item.type, minutesAgo: Math.round((Date.now() - f.item.t) / 60000) } : null };
  } catch (err) { return { success: false, error: err.message }; }
}

function undoLastAction(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'UNDO');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('UNDO') };
    if (!_admin) return { success: false, sessionExpired: true };
    var f = _latestUndoFor_(_admin.name);
    if (!f) return { success: false, error: 'Nothing to undo. Only your own entries from the last hour can be undone.' };
    var it = f.item, reason = 'Undone by ' + _admin.name, failed = '';
    (it.ids || []).forEach(function(id) {
      var r;
      if (it.type === 'contribution' || it.type === 'bulk') r = voidContribution(sessionToken, id, reason);
      else if (it.type === 'repayment') r = voidRepayment(sessionToken, id, reason);
      else if (it.type === 'penalty') r = voidPenalty(sessionToken, id, reason);
      else if (it.type === 'loan') r = voidLoan(sessionToken, id, reason);
      else if (it.type === 'dividend') r = voidDividend(sessionToken, id, reason);
      else if (it.type === 'expense') r = voidExpense(sessionToken, id, reason);
      else r = { success: false, error: 'This kind of entry can\'t be undone.' };
      if (r && !r.success && !/already/i.test(r.error || '')) failed = r.error || 'Could not undo.';
    });
    if (failed) return { success: false, error: failed };
    f.stack.splice(f.index, 1);
    _SP.setProperty(_UNDO_KEY, JSON.stringify(f.stack));
    _logAction_('UNDO', it.summary, _admin.name);
    _invalidateDashboardCache_();
    return { success: true, summary: it.summary };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Bulk entry with a different amount per member ─────────────────────────
function recordContributionList(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'BULK_ENTRY');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('BULK_ENTRY') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    try { _ledgerDate_(payload.date, 'Contribution date'); } catch (ve) { return { success: false, error: ve.message }; }
    var rows = (payload.rows || []).filter(function(r) { return r && r.memberId && parseFloat(r.amount) > 0; });
    if (!rows.length) return { success: false, error: 'Add at least one member with an amount.' };
    if (rows.length > 150) return { success: false, error: 'Please enter at most 150 members at a time.' };
    var recorded = [], skipped = [], errors = [], total = 0;
    rows.forEach(function(r) {
      try {
        var mid = String(r.memberId).trim();
        if (!_memberIndex_()[mid]) { errors.push(mid + ': member not found'); return; }
        if (!payload.allowDuplicates && _findDuplicate_('contribution', { memberId: mid, amount: r.amount, date: payload.date })) {
          skipped.push(mid); return;
        }
        var res = _recordContributionCore_({ memberId: mid, date: payload.date, amount: r.amount,
          paymentMethod: payload.paymentMethod || 'Cash', notes: payload.notes || 'Bulk contribution' }, adminName);
        if (res.success) { recorded.push(res.contributionId); total += parseFloat(r.amount) || 0; }
        else errors.push(mid + ': ' + res.error);
      } catch (e) { errors.push(String(r.memberId) + ': ' + e.message); }
    });
    if (recorded.length) {
      _logAction_('BULK_CONTRIBUTION', 'Bulk contribution: ' + recorded.length + ' members, GHS ' + total.toFixed(2), adminName);
      _pushUndo_(adminName, 'bulk', recorded, 'Bulk contribution of GHS ' + total.toFixed(2) + ' for ' + recorded.length + ' members');
    }
    return { success: true, recorded: recorded.length, total: Math.round(total * 100) / 100, skipped: skipped, errors: errors };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Member activity trail ──────────────────────────────────────────────────
function getMemberTrail(sessionToken, memberId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'REPORTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('REPORTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    memberId = String(memberId || '').trim();
    var mrow = _memberIndex_()[memberId];
    if (!mrow) return { success: false, error: 'Member not found.' };
    var name = String(mrow[1] || ''), phoneN = _normalizePhone_(mrow[2]);
    var ev = [];
    function add(d, type, icon, title, detail, amount, tone) {
      var dt = _safeDate_(d);
      ev.push({ ts: dt ? dt.getTime() : 0, date: dt ? _fmtDate_(dt) : '', type: type, icon: icon, title: title, detail: detail || '', amount: amount || 0, tone: tone || '' });
    }
    _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'contribution', 'savings', _isVoidFlag_(r[8]) ? 'Contribution (voided)' : 'Contribution', r[0] + ' · ' + r[5], parseFloat(r[4]) || 0, _isVoidFlag_(r[8]) ? 'muted' : 'in');
    });
    _getSheet_('REPAYMENTS').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[3]).trim() === memberId) add(r[1], 'repayment', 'payments', _isVoidFlag_(r[8]) ? 'Repayment (voided)' : 'Loan repayment', r[0] + ' · ' + r[2], parseFloat(r[5]) || 0, _isVoidFlag_(r[8]) ? 'muted' : 'out');
    });
    _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'loan', 'account_balance', 'Loan ' + r[0] + ' (' + r[11] + ')', 'Due ' + _fmtDate_(r[10]) + ' · balance GHS ' + (parseFloat(r[9]) || 0).toFixed(2), parseFloat(r[4]) || 0, 'in');
    });
    _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'penalty', 'warning', r[4] + ' penalty (' + r[6] + ')', r[0] + (r[7] ? ' · ' + r[7] : ''), parseFloat(r[5]) || 0, r[6] === 'Paid' ? 'muted' : 'bad');
    });
    _optSheetData_('DIVIDENDS').forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'dividend', 'redeem', _isVoidFlag_(r[9]) ? 'Dividend (voided)' : 'Dividend payout', r[0] + ' · ' + r[5], parseFloat(r[4]) || 0, _isVoidFlag_(r[9]) ? 'muted' : 'in');
    });
    var meets = {};
    _optSheetData_('MEETINGS').forEach(function(r, i) { if (i) meets[r[0]] = r; });
    _optSheetData_('ATTENDANCE').forEach(function(r, i) {
      if (i && String(r[1]).trim() === memberId) { var m = meets[r[0]] || []; add(m[1], 'attendance', 'event_available', (m[2] || 'Meeting') + ': ' + r[3], '', 0, r[3] === 'Absent' ? 'bad' : ''); }
    });
    _optSheetData_('COMMUNICATIONS_LOG').forEach(function(r, i) {
      if (!i) return;
      var c = String(r[4] || '');
      if ((phoneN && _normalizePhone_(c) === phoneN) || String(r[2]) === name) {
        add(r[0], 'message', r[1] === 'Email' ? 'mail' : 'sms', (r[1] || 'Message') + ' sent', String(r[5] || r[7] || '').slice(0, 90), 0, 'muted');
      }
    });
    _optSheetData_('LOGS').forEach(function(r, i) {
      if (i && String(r[4] || '').indexOf(memberId) !== -1 && /VOID|CORRECT|UNDO|EDIT|WAIVE|UPDATED|LOCKOUT/i.test(String(r[3]))) {
        add(r[1], 'admin', 'admin_panel_settings', String(r[3]).replace(/_/g, ' ').toLowerCase(), 'by ' + r[2] + ' · ' + String(r[4]).slice(0, 80), 0, 'muted');
      }
    });
    ev.sort(function(a, b) { return b.ts - a.ts; });
    return { success: true, memberName: name, events: ev.slice(0, 300), total: ev.length };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Meeting attendance ─────────────────────────────────────────────────────
var _ATT_STATUSES = ['Present', 'Late', 'Excused', 'Absent'];
function _meetingsSheet_() { return _ensureSheet_('MEETINGS', ['Meeting ID', 'Date', 'Title', 'Absence Fine (GHS)', 'Created By', 'Created At']); }
function _attendanceSheet_() { return _ensureSheet_('ATTENDANCE', ['Meeting ID', 'Member ID', 'Member Name', 'Status', 'Penalty ID', 'Recorded By', 'Recorded At']); }

function getMeetings(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ATTENDANCE');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ATTENDANCE') };
    if (!_admin) return { success: false, sessionExpired: true };
    var counts = {};
    _optSheetData_('ATTENDANCE').forEach(function(r, i) {
      if (!i) return;
      var c = counts[r[0]] = counts[r[0]] || { Present: 0, Late: 0, Excused: 0, Absent: 0 };
      if (c[r[3]] !== undefined) c[r[3]]++;
    });
    var out = [];
    _optSheetData_('MEETINGS').forEach(function(r, i) {
      if (!i || !r[0]) return;
      out.push({ meetingId: r[0], date: _isoDayValue_(r[1]), dateLabel: _fmtDate_(r[1]), title: r[2], fine: parseFloat(r[3]) || 0, counts: counts[r[0]] || { Present: 0, Late: 0, Excused: 0, Absent: 0 } });
    });
    out.sort(function(a, b) { return a.date < b.date ? 1 : -1; });
    return { success: true, meetings: out.slice(0, 60) };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMeetingAttendance(sessionToken, meetingId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ATTENDANCE');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ATTENDANCE') };
    if (!_admin) return { success: false, sessionExpired: true };
    var status = {};
    _optSheetData_('ATTENDANCE').forEach(function(r, i) { if (i && r[0] === meetingId) status[String(r[1]).trim()] = { status: r[3], penaltyId: r[4] || '' }; });
    var members = [];
    _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(r, i) {
      if (!i || !r[0]) return;
      if (String(r[8]).trim().toLowerCase() !== 'active') return;
      var s = status[String(r[0]).trim()];
      members.push({ memberId: r[0], name: r[1], status: s ? s.status : 'Present', penaltyId: s ? s.penaltyId : '', recorded: !!s });
    });
    members.sort(function(a, b) { return String(a.name).localeCompare(String(b.name)); });
    return { success: true, members: members };
  } catch (err) { return { success: false, error: err.message }; }
}

// payload: {meetingId?, date, title, fine, applyPenalties, entries:[{memberId,status}]}
function saveAttendance(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ATTENDANCE');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ATTENDANCE') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var title = String(payload.title || '').trim() || 'Meeting';
    try { _ledgerDate_(payload.date, 'Meeting date'); } catch (ve) { return { success: false, error: ve.message }; }
    var fine = Math.max(0, parseFloat(payload.fine) || 0);
    var entries = (payload.entries || []).filter(function(e) { return e && e.memberId && _ATT_STATUSES.indexOf(e.status) !== -1; });
    if (!entries.length) return { success: false, error: 'Mark at least one member.' };
    var mSheet = _meetingsSheet_(), aSheet = _attendanceSheet_();
    var meetingId = String(payload.meetingId || '').trim();
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var penaltiesApplied = 0, penaltyNote = '';

    var existing = {}; // memberId -> row number in ATTENDANCE
    var result = _withLock_(function() {
      if (!meetingId) {
        meetingId = _autoId_('MEETINGS', 'MTG-', 1);
        mSheet.appendRow([meetingId, payload.date, title, fine, adminName, nowStr]);
      } else {
        var md = mSheet.getDataRange().getValues();
        for (var m = 1; m < md.length; m++) if (md[m][0] === meetingId) { mSheet.getRange(m + 1, 2, 1, 3).setValues([[payload.date, title, fine]]); break; }
      }
      var ad = aSheet.getDataRange().getValues();
      for (var i = 1; i < ad.length; i++) if (ad[i][0] === meetingId) existing[String(ad[i][1]).trim()] = i + 1;
      entries.forEach(function(e) {
        var mid = String(e.memberId).trim();
        var mrow = _memberIndex_()[mid]; if (!mrow) return;
        if (existing[mid]) {
          aSheet.getRange(existing[mid], 4).setValue(e.status);
          aSheet.getRange(existing[mid], 6, 1, 2).setValues([[adminName, nowStr]]);
        } else {
          aSheet.appendRow([meetingId, mid, mrow[1], e.status, '', adminName, nowStr]);
          existing[mid] = aSheet.getLastRow();
        }
      });
      return true;
    });
    // Absence fines go through recordPenalty so members get the usual notice and everything is logged.
    if (payload.applyPenalties && fine > 0) {
      var ad2 = aSheet.getDataRange().getValues();
      var hasPen = {};
      for (var k = 1; k < ad2.length; k++) if (ad2[k][0] === meetingId && ad2[k][4]) hasPen[String(ad2[k][1]).trim()] = true;
      entries.forEach(function(e) {
        var mid = String(e.memberId).trim();
        if (e.status !== 'Absent' || hasPen[mid]) return;
        var pr = recordPenalty(sessionToken, { memberId: mid, date: payload.date, amount: fine, penaltyType: 'Missed Meeting',
          notes: 'Absent from ' + title + ' (' + meetingId + ')', confirmDuplicate: true });
        if (pr && pr.success) {
          aSheet.getRange(existing[mid], 5).setValue(pr.penaltyId);
          penaltiesApplied++;
        } else if (pr && pr.error && !penaltyNote) penaltyNote = pr.error;
      });
    }
    _logAction_('ATTENDANCE', meetingId + ' — ' + title + ': ' + entries.length + ' marked, ' + penaltiesApplied + ' fine(s)', adminName);
    return { success: true, meetingId: meetingId, penaltiesApplied: penaltiesApplied, penaltyNote: penaltyNote };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Dividends ──────────────────────────────────────────────────────────────
function _dividendsSheet_() {
  return _ensureSheet_('DIVIDENDS', ['Dividend ID', 'Date', 'Member ID', 'Member Name', 'Amount', 'Year', 'Method', 'Notes', 'Recorded By', 'Voided', 'Void Reason']);
}

function getDividendOverview(sessionToken, year) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DIVIDENDS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DIVIDENDS') };
    if (!_admin) return { success: false, sessionExpired: true };
    year = parseInt(year, 10) || new Date().getFullYear();
    var model = _peModelAdmin_(_ss_(), year);
    var paid = {}, history = [];
    _optSheetData_('DIVIDENDS').forEach(function(r, i) {
      if (!i || !r[0]) return;
      var voided = _isVoidFlag_(r[9]);
      if (!voided && parseInt(r[5], 10) === year) paid[String(r[2]).trim()] = (paid[String(r[2]).trim()] || 0) + (parseFloat(r[4]) || 0);
      history.push({ dividendId: r[0], date: _fmtDate_(r[1]), ts: (_safeDate_(r[1]) || new Date(0)).getTime(), memberId: r[2], memberName: r[3], amount: parseFloat(r[4]) || 0, year: r[5], method: r[6], notes: r[7], voided: voided });
    });
    var members = [], totEarn = 0, totPaid = 0;
    _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(r, i) {
      if (!i || !r[0]) return;
      var mid = String(r[0]).trim();
      var earn = _peGrossFor_(model, mid), p = Math.round((paid[mid] || 0) * 100) / 100;
      if (String(r[8]).trim().toLowerCase() !== 'active' && !earn && !p) return;
      members.push({ memberId: mid, name: r[1], savings: model.byMember[mid] || 0, earning: earn, paid: p, remaining: Math.max(0, Math.round((earn - p) * 100) / 100) });
      totEarn += earn; totPaid += p;
    });
    members.sort(function(a, b) { return String(a.name).localeCompare(String(b.name)); });
    history.sort(function(a, b) { return b.ts - a.ts; });
    return { success: true, year: year, revenue: model.revenue, pool: model.sharedPool, totalEarning: Math.round(totEarn * 100) / 100,
      totalPaid: Math.round(totPaid * 100) / 100, members: members, history: history.slice(0, 80) };
  } catch (err) { return { success: false, error: err.message }; }
}

// payload: {date, method, year, notes, rows:[{memberId, amount}], allowDuplicates}
function recordDividendPayouts(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DIVIDENDS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DIVIDENDS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    try { _ledgerDate_(payload.date, 'Payout date'); } catch (ve) { return { success: false, error: ve.message }; }
    var year = parseInt(payload.year, 10) || new Date().getFullYear();
    var rows = (payload.rows || []).filter(function(r) { return r && r.memberId && parseFloat(r.amount) > 0; });
    if (!rows.length) return { success: false, error: 'Enter an amount for at least one member.' };
    var sh = _dividendsSheet_();
    var ids = [], skipped = [], errors = [], total = 0;
    rows.forEach(function(r) {
      try {
        var mid = String(r.memberId).trim(), mrow = _memberIndex_()[mid];
        if (!mrow) { errors.push(mid + ': member not found'); return; }
        var amt = _money_(r.amount, 'Dividend amount');
        if (!payload.allowDuplicates && _findDuplicate_('dividend', { memberId: mid, amount: amt, date: payload.date })) { skipped.push(mid); return; }
        _withLock_(function() {
          var id = _autoId_('DIVIDENDS', 'DIV-', 1);
          sh.appendRow([id, payload.date, mid, mrow[1], amt, year, payload.method || 'Cash', payload.notes || '', adminName, false, '']);
          ids.push(id); total += amt;
          var ph = _getMemberPhone_(mid);
          if (ph) {
            try { _sendSms_(ph, sms_dividendPayout_({mrow: mrow, year: year, amt: amt, id: id}), 'Dividend Payout (Ref: ' + id + ')', mid, adminName); } catch (e2) {}
          }
        });
      } catch (e) { errors.push(String(r.memberId) + ': ' + e.message); }
    });
    if (ids.length) {
      _logAction_('DIVIDEND_PAID', year + ': ' + ids.length + ' payout(s), GHS ' + total.toFixed(2), adminName);
      _pushUndo_(adminName, 'dividend', ids, 'Dividend payouts of GHS ' + total.toFixed(2) + ' (' + ids.length + ')');
    }
    return { success: true, recorded: ids.length, total: Math.round(total * 100) / 100, skipped: skipped, errors: errors };
  } catch (err) { return { success: false, error: err.message }; }
}

function voidDividend() { return _locked_(_voidDividend_unlocked_, arguments); }
function _voidDividend_unlocked_(sessionToken, dividendId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DIVIDENDS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DIVIDENDS') };
    if (!_admin) return { success: false, sessionExpired: true };
    if (!reason || !String(reason).trim()) return { success: false, error: 'A reason is required to void a payout.' };
    var sh = _dividendsSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === dividendId) {
        if (_isVoidFlag_(data[i][9])) return { success: false, error: 'This payout has already been voided.' };
        sh.getRange(i + 1, 10, 1, 2).setValues([[true, reason]]);
        _logAction_('DIVIDEND_VOIDED', dividendId + ' — ' + data[i][3] + ' GHS ' + (parseFloat(data[i][4]) || 0).toFixed(2) + ' | Reason: ' + reason, _admin.name);
        return { success: true };
      }
    }
    return { success: false, error: 'Payout not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Expenses ─────────────────────────────────────────────────────────────
// Money the group spends running itself (SMS credits, data, printing, legal...).
// Kept in its own sheet and never touches member balances or dividends. Voiding
// keeps the row (with a reason) so the history stays auditable.
var EXPENSE_CATEGORIES = ['Airtime & SMS', 'Internet & data', 'Software & subscriptions', 'Transport', 'Printing & stationery',
  'Meetings & refreshments', 'Legal & registration', 'Bank & MoMo charges', 'Marketing', 'Equipment', 'Repairs', 'Other'];
var EXPENSE_METHODS = ['Mobile Money', 'Cash', 'Bank Transfer', 'Card'];

function _expErr_(err) {
  var m = String((err && err.message) || err);
  return /timed out|timeout/i.test(m) ? 'Google Sheets was slow to respond. Refresh the Expenses tab to see whether it saved before you try again.' : m;
}

function _expensesSheet_() {
  return _ensureSheet_('EXPENSES', ['Expense ID', 'Date', 'Category', 'Description', 'Amount', 'Paid To', 'Method', 'Reference', 'Recorded By', 'Recorded At', 'Voided', 'Void Reason']);
}

function getExpenseOverview(sessionToken, year) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var now = new Date(), curYear = now.getFullYear(), curMonth = now.getMonth();
    year = parseInt(year, 10) || curYear;
    _expensesSheet_(); // create it on first open so the first save isn't also creating a sheet
    var items = [], byCat = {}, byMonth = [0,0,0,0,0,0,0,0,0,0,0,0], yearTotal = 0, monthTotal = 0, allTime = 0, years = {};
    years[curYear] = true;
    _optSheetData_('EXPENSES').forEach(function(r, i) {
      if (!i || !r[0]) return;
      var d = _safeDate_(r[1]), amt = parseFloat(r[4]) || 0, voided = _isVoidFlag_(r[10]);
      var y = d ? d.getFullYear() : 0;
      if (y) years[y] = true;
      if (!voided) {
        allTime += amt;
        if (y === curYear && d.getMonth() === curMonth) monthTotal += amt;
      }
      if (y !== year) return;
      if (!voided) {
        yearTotal += amt; byMonth[d.getMonth()] += amt;
        byCat[r[2]] = (byCat[r[2]] || 0) + amt;
      }
      items.push({ id: r[0], date: _isoDayValue_(r[1]), ts: d ? d.getTime() : 0, category: r[2], description: r[3], amount: amt, paidTo: r[5] || '',
        method: r[6] || '', reference: r[7] || '', by: r[8] || '', voided: voided, voidReason: r[11] || '' });
    });
    items.sort(function(a, b) { return b.ts - a.ts; });
    var cats = Object.keys(byCat).map(function(k) { return { name: k, total: Math.round(byCat[k] * 100) / 100 }; })
      .sort(function(a, b) { return b.total - a.total; });
    var yrs = Object.keys(years).map(Number).sort(function(a, b) { return b - a; });
    return { success: true, year: year, years: yrs, categories: EXPENSE_CATEGORIES, methods: EXPENSE_METHODS,
      yearTotal: Math.round(yearTotal * 100) / 100, monthTotal: Math.round(monthTotal * 100) / 100, allTime: Math.round(allTime * 100) / 100,
      byMonth: byMonth.map(function(v) { return Math.round(v * 100) / 100; }),
      byCategory: cats, count: items.filter(function(x) { return !x.voided; }).length, items: items.slice(0, 1500) };
  } catch (err) { return { success: false, error: err.message }; }
}


// payload: {date, category, amount, description, paidTo, method, reference, confirmDuplicate}
function recordExpense() { return _locked_(_recordExpense_unlocked_, arguments); }
function _recordExpense_unlocked_(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    payload = payload || {};
    var d; try { d = _ledgerDate_(payload.date, 'Expense date'); } catch (ve) { return { success: false, error: ve.message }; }
    var amt; try { amt = _money_(payload.amount, 'Amount'); } catch (me) { return { success: false, error: me.message }; }
    var desc = String(payload.description || '').trim();
    if (!desc) return { success: false, error: 'Describe what the money was spent on.' };
    if (desc.length > 200) return { success: false, error: 'Keep the description under 200 characters.' };
    var cat = EXPENSE_CATEGORIES.indexOf(payload.category) >= 0 ? payload.category : 'Other';
    var method = EXPENSE_METHODS.indexOf(payload.method) >= 0 ? payload.method : 'Mobile Money';
    var day = _isoDayValue_(payload.date);
    if (!payload.confirmDuplicate) {
      var dup = false;
      _optSheetData_('EXPENSES').forEach(function(r, i) {
        if (i && r[0] && !_isVoidFlag_(r[10]) && _isoDayValue_(r[1]) === day && Math.abs((parseFloat(r[4]) || 0) - amt) < 0.005 &&
            String(r[3]).trim().toLowerCase() === desc.toLowerCase()) dup = true;
      });
      if (dup) return { success: false, duplicate: true, error: 'An expense with the same date, amount and description is already recorded. Record it again only if it is a separate payment.' };
    }
    var sh = _expensesSheet_();
    var id = _autoId_('EXPENSES', 'EXP-', 1);
    var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([id, day, cat, desc, amt, String(payload.paidTo || '').trim().slice(0, 80), method, String(payload.reference || '').trim().slice(0, 60), _admin.name, nowStr, false, '']);
    _logAction_('EXPENSE_RECORDED', id + ' — ' + cat + ': ' + desc + ' GHS ' + amt.toFixed(2), _admin.name);
    _pushUndo_(_admin.name, 'expense', [id], 'Expense of GHS ' + amt.toFixed(2) + ' — ' + desc);
    return { success: true, expenseId: id };
  } catch (err) { return { success: false, error: _expErr_(err) }; }
}

// Edit an existing (not voided) expense. The before/after goes to the log so the
// history stays auditable even though the row itself is overwritten.
// payload: {date, category, amount, description, paidTo, method, reference}
function editExpense() { return _locked_(_editExpense_unlocked_, arguments); }
function _editExpense_unlocked_(sessionToken, expenseId, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    payload = payload || {};
    try { _ledgerDate_(payload.date, 'Expense date'); } catch (ve) { return { success: false, error: ve.message }; }
    var amt; try { amt = _money_(payload.amount, 'Amount'); } catch (me) { return { success: false, error: me.message }; }
    var desc = String(payload.description || '').trim();
    if (!desc) return { success: false, error: 'Describe what the money was spent on.' };
    if (desc.length > 200) return { success: false, error: 'Keep the description under 200 characters.' };
    var cat = EXPENSE_CATEGORIES.indexOf(payload.category) >= 0 ? payload.category : 'Other';
    var method = EXPENSE_METHODS.indexOf(payload.method) >= 0 ? payload.method : 'Mobile Money';
    var sh = _expensesSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === expenseId) {
        if (_isVoidFlag_(data[i][10])) return { success: false, error: 'A voided expense cannot be edited.' };
        var before = _isoDayValue_(data[i][1]) + ' | ' + data[i][2] + ' | ' + data[i][3] + ' | GHS ' + (parseFloat(data[i][4]) || 0).toFixed(2);
        var day = _isoDayValue_(payload.date);
        sh.getRange(i + 1, 2, 1, 7).setValues([[day, cat, desc, amt, String(payload.paidTo || '').trim().slice(0, 80), method, String(payload.reference || '').trim().slice(0, 60)]]);
        _logAction_('EXPENSE_EDITED', expenseId + ' — was: ' + before + ' → now: ' + day + ' | ' + cat + ' | ' + desc + ' | GHS ' + amt.toFixed(2), _admin.name);
        return { success: true, expenseId: expenseId };
      }
    }
    return { success: false, error: 'Expense not found.' };
  } catch (err) { return { success: false, error: _expErr_(err) }; }
}

function voidExpense() { return _locked_(_voidExpense_unlocked_, arguments); }
function _voidExpense_unlocked_(sessionToken, expenseId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    if (!reason || !String(reason).trim()) return { success: false, error: 'A reason is required to void an expense.' };
    var sh = _expensesSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === expenseId) {
        if (_isVoidFlag_(data[i][10])) return { success: false, error: 'This expense has already been voided.' };
        sh.getRange(i + 1, 11, 1, 2).setValues([[true, reason]]);
        _logAction_('EXPENSE_VOIDED', expenseId + ' — ' + data[i][3] + ' GHS ' + (parseFloat(data[i][4]) || 0).toFixed(2) + ' | Reason: ' + reason, _admin.name);
        return { success: true };
      }
    }
    return { success: false, error: 'Expense not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// Clears a member's own PIN so their Member ID works as the login again (they are asked to set a new PIN).
function resetMemberPin(sessionToken, memberId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    memberId = String(memberId || '').trim();
    if (!_memberIndex_()[memberId]) return { success: false, error: 'Member ' + memberId + ' was not found.' };
    return _withLock_(function() {
      var ss = _ss_(), had = false;
      var sh = ss.getSheetByName('MEMBER_PINS');
      if (sh && sh.getLastRow() > 1) {
        var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
        for (var i = rows.length - 1; i >= 0; i--) if (String(rows[i][0]).trim().toUpperCase() === memberId.toUpperCase()) { sh.deleteRow(i + 2); had = true; }
      }
      var dv = ss.getSheetByName('MEMBER_DEVICES');
      if (dv && dv.getLastRow() > 1) {
        var dr = dv.getRange(2, 1, dv.getLastRow() - 1, 1).getValues();
        for (var k = dr.length - 1; k >= 0; k--) if (String(dr[k][0]).trim().toUpperCase() === memberId.toUpperCase()) dv.deleteRow(k + 2);
      }
      var lk = ss.getSheetByName('LOGIN_LOCKOUTS');
      if (lk && lk.getLastRow() > 1) {
        var ld = lk.getDataRange().getValues();
        for (var j = 1; j < ld.length; j++) if (String(ld[j][0]).trim().toUpperCase() === memberId.toUpperCase()) { lk.getRange(j + 1, 2).setValue(0); lk.getRange(j + 1, 3).setValue(''); break; }
      }
      _logAction_('MEMBER_PIN_RESET', memberId + (had ? ' — own PIN cleared' : ' — no own PIN was set'), _admin.name);
      return { success: true, hadPin: had };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Monthly summary ────────────────────────────────────────────────────────
function _monthlySummaryData_(year, month) {
  var tz = Session.getScriptTimeZone();
  var start = new Date(year, month - 1, 1), end = new Date(year, month, 1);
  var pStart = new Date(year, month - 2, 1);
  function inR(v, a, b) { var d = _safeDate_(v); return !!d && d >= a && d < b; }
  var daysInMonth = new Date(year, month, 0).getDate();
  var byDay = []; for (var d0 = 0; d0 < daysInMonth; d0++) byDay.push(0);
  var contribTotal = 0, contribCount = 0, prevTotal = 0, methods = {}, payers = {};
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || _isVoidFlag_(r[8])) return;
    var amt = parseFloat(r[4]) || 0;
    if (inR(r[1], start, end)) {
      contribTotal += amt; contribCount++;
      byDay[_safeDate_(r[1]).getDate() - 1] += amt;
      methods[r[5] || 'Other'] = (methods[r[5] || 'Other'] || 0) + amt;
      payers[r[2]] = true;
    } else if (inR(r[1], pStart, start)) prevTotal += amt;
  });
  var loansN = 0, loansSum = 0;
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
    if (i && r[11] !== 'Voided' && inR(r[1], start, end)) { loansN++; loansSum += parseFloat(r[4]) || 0; }
  });
  var repSum = 0, repN = 0;
  _getSheet_('REPAYMENTS').getDataRange().getValues().forEach(function(r, i) {
    if (i && !_isVoidFlag_(r[8]) && inR(r[1], start, end)) { repSum += parseFloat(r[5]) || 0; repN++; }
  });
  var instSum = 0, instN = 0;
  _optSheetData_('MONTHLY_SPLIT_PAYMENTS').forEach(function(r, i) {
    if (i && r[11] === 'Paid' && inR(r[12], start, end)) { instSum += parseFloat(r[9]) || 0; instN++; }
  });
  var penN = 0, penSum = 0, penPaidSum = 0;
  _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(r, i) {
    if (!i || r[6] === 'Voided' || r[6] === 'Waived' || !inR(r[1], start, end)) return;
    penN++; penSum += parseFloat(r[5]) || 0; if (r[6] === 'Paid') penPaidSum += parseFloat(r[5]) || 0;
  });
  var newMembers = 0;
  _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(r, i) { if (i && r[0] && inR(r[5], start, end)) newMembers++; });
  var divSum = 0, divN = 0;
  _optSheetData_('DIVIDENDS').forEach(function(r, i) { if (i && !_isVoidFlag_(r[9]) && inR(r[1], start, end)) { divSum += parseFloat(r[4]) || 0; divN++; } });
  var odN = 0, odSum = 0;
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) { if (i && r[11] === 'Overdue') { odN++; odSum += parseFloat(r[9]) || 0; } });
  function R(x) { return Math.round(x * 100) / 100; }
  var months = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  return {
    year: year, month: month, label: months[month - 1] + ' ' + year,
    contributions: { total: R(contribTotal), count: contribCount, payers: Object.keys(payers).length, previous: R(prevTotal), byDay: byDay.map(R),
      methods: Object.keys(methods).map(function(k) { return { method: k, amount: R(methods[k]) }; }).sort(function(a, b) { return b.amount - a.amount; }) },
    loansIssued: { count: loansN, amount: R(loansSum) },
    repayments: { count: repN, amount: R(repSum), installmentCount: instN, installmentAmount: R(instSum), total: R(repSum) }, // installment payments are already REPAYMENTS rows
    penalties: { count: penN, amount: R(penSum), paid: R(penPaidSum) },
    newMembers: newMembers, dividends: { count: divN, amount: R(divSum) },
    overdueNow: { count: odN, amount: R(odSum) }
  };
}

function getMonthlySummary(sessionToken, year, month) {
  try {
    var _admin = _requirePermission_(sessionToken, 'REPORTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('REPORTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var now = new Date();
    year = parseInt(year, 10) || now.getFullYear(); month = parseInt(month, 10) || (now.getMonth() + 1);
    if (month < 1 || month > 12) return { success: false, error: 'Month must be 1–12.' };
    return { success: true, summary: _monthlySummaryData_(year, month) };
  } catch (err) { return { success: false, error: err.message }; }
}

function generateMonthlySummaryPdf(sessionToken, year, month) {
  try {
    var _admin = _requirePermission_(sessionToken, 'REPORTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('REPORTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var now = new Date();
    year = parseInt(year, 10) || now.getFullYear(); month = parseInt(month, 10) || (now.getMonth() + 1);
    var s = _monthlySummaryData_(year, month);
    function g(n) { return 'GHS ' + (Number(n) || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
    function esc(v) { return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
    var kv = [
      ['Contributions collected', g(s.contributions.total) + ' from ' + s.contributions.payers + ' member(s), ' + s.contributions.count + ' payment(s)'],
      ['Previous month collections', g(s.contributions.previous)],
      ['Loans issued', s.loansIssued.count + ' loan(s), ' + g(s.loansIssued.amount)],
      ['Repayments received', g(s.repayments.total) + ' (' + s.repayments.count + ' payment(s), including ' + s.repayments.installmentCount + ' instalment(s))'],
      ['Penalties raised', s.penalties.count + ' penalt' + (s.penalties.count === 1 ? 'y' : 'ies') + ', ' + g(s.penalties.amount) + ' (GHS ' + s.penalties.paid.toFixed(2) + ' paid so far)'],
      ['Dividends paid', s.dividends.count + ' payout(s), ' + g(s.dividends.amount)],
      ['New members', String(s.newMembers)],
      ['Overdue loans today', s.overdueNow.count + ' loan(s), ' + g(s.overdueNow.amount) + ' outstanding']
    ];
    var blob = _docPdf_({
      kind: 'MONTHLY SUMMARY', title: s.label, ref: 'MS-' + year + '-' + month,
      meta: [['Group', _getSetting_('Group Name') || 'StackUp Nest'], ['Prepared by', _admin.name]],
      stats: [['Collected', g(s.contributions.total)], ['Repaid', g(s.repayments.total)], ['Loans issued', g(s.loansIssued.amount)], ['Overdue now', g(s.overdueNow.amount), s.overdueNow.amount > 0]],
      kv: kv,
      sections: s.contributions.methods.length ? [{ title: 'Collections by payment method', headers: ['Method', 'Amount'], align: ['l', 'r'],
        rows: s.contributions.methods.map(function(m) { return [m.method, g(m.amount)]; }) }] : []
    });
    _logAction_('MONTHLY_SUMMARY', 'PDF for ' + s.label, _admin.name);
    return { success: true, base64: Utilities.base64Encode(blob.getBytes()), filename: 'Monthly-Summary-' + year + '-' + (month < 10 ? '0' : '') + month + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Due-soon payment reminders ────────────────────────────────────────────
// 3 days and 1 day before a loan (or Monthly Split instalment) is due. Runs
// inside the existing daily 6 AM job, and each reminder is only ever sent once.
function _runDueReminders_(dryRun, adminName) {
  var tz = Session.getScriptTimeZone();
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var logSheet = _ensureSheet_('DUE_REMINDER_LOG', ['Key', 'Member ID', 'Reference', 'Kind', 'Sent At']);
  var sent = {};
  logSheet.getDataRange().getValues().forEach(function(r, i) { if (i) sent[String(r[0])] = true; });
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  var items = [], toLog = [];
  function kindFor(days) { return days === 1 ? 'd1' : ((days >= 2 && days <= 3) ? 'd3' : ''); }

  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
    if (!i) return;
    var st = String(r[11] || '');
    if (st !== 'Active' && st !== 'Partial') return;
    if (String(r[17] || '') === 'Monthly Split') return;
    var due = _safeDate_(r[10]); if (!due) return; due.setHours(0, 0, 0, 0);
    var days = Math.round((due.getTime() - today.getTime()) / 86400000);
    var kind = kindFor(days); if (!kind) return;
    var key = 'L|' + r[0] + '|' + _isoDayValue_(r[10]) + '|' + kind;
    if (sent[key]) return;
    var bal = parseFloat(r[9]) || 0; if (bal <= 0) return;
    items.push({ key: key, memberId: String(r[2]).trim(), ref: r[0], kind: kind, days: days, what: 'loan ' + r[0], amount: bal, due: Utilities.formatDate(due, tz, 'dd MMM yyyy'), name: r[3] });
  });
  _optSheetData_('MONTHLY_SPLIT_PAYMENTS').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var st = String(r[11] || '');
    if (st === 'Paid' || st === 'Voided') return;
    var due = _safeDate_(r[6]); if (!due) return; due.setHours(0, 0, 0, 0);
    var days = Math.round((due.getTime() - today.getTime()) / 86400000);
    var kind = kindFor(days); if (!kind) return;
    var key = 'I|' + r[0] + '|' + kind;
    if (sent[key]) return;
    items.push({ key: key, memberId: String(r[2]).trim(), ref: r[0], kind: kind, days: days, what: 'instalment ' + r[3] + ' of loan ' + r[1], amount: parseFloat(r[9]) || 0, due: Utilities.formatDate(due, tz, 'dd MMM yyyy'), name: '' });
  });

  var count = 0;
  items.forEach(function(it) {
    var mi = _getLoanContactInfo_(it.memberId);
    it.name = it.name || (mi ? mi.name : it.memberId);
    it.phone = mi ? mi.phone : '';
    if (dryRun) return;
    if (!it.phone) return;
    var first = String(it.name).split(' ')[0] || 'Member';
    var when = it.days === 1 ? 'tomorrow (' + it.due + ')' : 'in ' + it.days + ' days (' + it.due + ')';
    var msg = sms_dueReminder_({first: first, it: it, when: when});
    try {
      _sendSms_(it.phone, msg, 'Due Reminder (' + (it.kind === 'd1' ? '1-day' : '3-day') + ')', it.memberId, adminName);
      toLog.push([it.key, it.memberId, it.ref, it.kind, nowStr]); count++;
    } catch (e) { Logger.log('Due reminder failed for ' + it.memberId + ': ' + e.message); }
  });
  if (toLog.length) logSheet.getRange(logSheet.getLastRow() + 1, 1, toLog.length, 5).setValues(toLog);
  return { sent: count, items: items };
}

function previewDueReminders(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var r = _runDueReminders_(true, _admin.name);
    return { success: true, items: r.items.map(function(x) { return { memberId: x.memberId, name: x.name, what: x.what, amount: x.amount, due: x.due, days: x.days, hasPhone: !!x.phone }; }) };
  } catch (err) { return { success: false, error: err.message }; }
}

function sendDueRemindersNow(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var r = _withLock_(function() { return _runDueReminders_(false, _admin.name); });
    _logAction_('DUE_REMINDERS', r.sent + ' reminder(s) sent', _admin.name);
    return { success: true, sent: r.sent };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Group settings (the SETTINGS sheet, edited from the dashboard) ───────────
// Whitelist only: the Admin PIN and any other key never leave the sheet.
var _GROUP_SETTINGS = [
  { key: 'Group Name',                    type: 'text' },
  { key: 'Monthly Contribution Target',   type: 'num',  min: 0 },
  { key: 'Loan Limit %',                  type: 'num',  min: 1, max: 100 },
  { key: 'Interest Rate Default %',       type: 'num',  min: 0, max: 100 },
  { key: 'Penalty Rate %',                type: 'num',  min: 0, max: 100 },
  { key: 'Projected Earnings Rate %',     type: 'num',  min: 0, max: 100 },
  { key: 'Late Contribution Rate %',      type: 'num',  min: 0, max: 100 },
  { key: 'Projected Earnings Stop Date',  type: 'date' }
];

function getGroupSettings(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    var tz = Session.getScriptTimeZone(), values = {};
    _GROUP_SETTINGS.forEach(function(f) {
      var v = _getSetting_(f.key);
      if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      values[f.key] = v === null ? '' : v;
    });
    return { success: true, values: values };
  } catch (err) { return { success: false, error: err.message }; }
}

function saveGroupSettings(sessionToken, values) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    values = values || {};
    var clean = {};
    for (var i = 0; i < _GROUP_SETTINGS.length; i++) {
      var f = _GROUP_SETTINGS[i];
      if (!Object.prototype.hasOwnProperty.call(values, f.key)) continue;
      var raw = String(values[f.key] == null ? '' : values[f.key]).trim();
      if (f.type === 'text') {
        if (!raw) return { success: false, error: f.key + ' cannot be empty.' };
        clean[f.key] = raw.slice(0, 80);
      } else if (f.type === 'num') {
        var n = parseFloat(raw);
        if (isNaN(n) || n < f.min || (f.max !== undefined && n > f.max)) return { success: false, error: f.key + ' must be a number between ' + f.min + ' and ' + (f.max !== undefined ? f.max : 'any amount') + '.' };
        clean[f.key] = n;
      } else if (f.type === 'date') {
        if (raw && !/^\d{4}-\d{2}-\d{2}$/.test(raw)) return { success: false, error: f.key + ' must be a date.' };
        clean[f.key] = raw;
      }
    }
    return _withLock_(function() {
      var sheet = _getSheet_('SETTINGS');
      var data = sheet.getDataRange().getValues();
      var tz = Session.getScriptTimeZone(), changes = [];
      Object.keys(clean).forEach(function(key) {
        var row = -1;
        for (var r = 1; r < data.length; r++) if (String(data[r][0]).trim() === key) { row = r; break; }
        var old = row === -1 ? '' : data[row][1];
        if (old instanceof Date) old = Utilities.formatDate(old, tz, 'yyyy-MM-dd');
        if (String(old) === String(clean[key])) return;
        if (row === -1) sheet.appendRow([key, clean[key]]); else sheet.getRange(row + 1, 2).setValue(clean[key]);
        changes.push(key + ': ' + old + ' → ' + clean[key]);
      });
      _SETTINGS_CACHE = null;
      if (changes.length) _logAction_('SETTINGS', changes.join('; '), _admin.name);
      return { success: true, changed: changes.length };
    });
  } catch (err) { return { success: false, error: err.message }; }
}
// One-off security tool: run from the Apps Script editor to sign every admin
// out (deletes all ADMIN_SESSION_* properties). Admins simply log in again.
function revokeAllSessions() {
  _assertPrivilegedContext_('revokeAllSessions');
  var props = PropertiesService.getScriptProperties(), all = props.getProperties(), n = 0;
  Object.keys(all).forEach(function(k) {
    if (k.indexOf('ADMIN_SESSION_') === 0) { props.deleteProperty(k); n++; }
  });
  Logger.log('Revoked ' + n + ' admin sessions/tokens.');
  return n;
}

// One-off check after the cashout/earnings fixes: run from the Apps Script
// editor. Writes a PHASE2_IMPACT sheet comparing, per member, the old
// all-time earnings figure with the new this-year figure, and all-time
// savings with savings still held (the new loan-limit base). It also lists
// past distributed cashouts that deducted a loan or penalties, which the old
// code never settled - review those and settle them by hand if still open.
function comparePhase2Changes() {
  _assertPrivilegedContext_('comparePhase2Changes');
  var ss = _ss_();
  var now = _peModelAdmin_(ss);
  // Old model: all-time revenue shared by all-time savings, no dividend offset.
  var oldRev = 0, oldSav = {}, oldTot = 0;
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(l, i) { if (i && l[11] === 'Paid') oldRev += parseFloat(l[6]) || 0; });
  _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(p, i) { if (i && p[6] === 'Paid') oldRev += parseFloat(p[5]) || 0; });
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(c, i) {
    if (!i || c[8] === true || c[8] === 'TRUE') return;
    var a = parseFloat(c[4]) || 0, m = String(c[2]).trim();
    if (a > 0 && m) { oldSav[m] = (oldSav[m] || 0) + a; oldTot += a; }
  });
  var rows = [['Member ID', 'Name', 'Earnings shown before (all-time)', 'Earnings now (' + now.year + ', after dividends)',
               'Savings all-time', 'Savings held (loan-limit base)']];
  _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(m, i) {
    if (!i || !m[0]) return;
    var id = String(m[0]).trim();
    var oldE = oldTot > 0 ? Math.round(oldRev * PE_SHARE_OF_REVENUE * ((oldSav[id] || 0) / oldTot) * 100) / 100 : 0;
    rows.push([id, m[1], oldE, _peEarningFor_(now, id), Math.round((oldSav[id] || 0) * 100) / 100, _heldSavings_(id)]);
  });
  rows.push(['', '', '', '', '', '']);
  rows.push(['Past distributed cashouts with deductions to review', '', 'Cashout ID', 'Year', 'Loan deducted', 'Penalties deducted']);
  _optSheetData_('CASHOUTS').forEach(function(r, i) {
    if (i && String(r[9]) === 'Distributed' && ((parseFloat(r[6]) || 0) > 0 || (parseFloat(r[7]) || 0) > 0))
      rows.push([r[3], r[4], r[0], r[2], parseFloat(r[6]) || 0, parseFloat(r[7]) || 0]);
  });
  var sh = ss.getSheetByName('PHASE2_IMPACT') || ss.insertSheet('PHASE2_IMPACT');
  sh.clear();
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  sh.getRange(1, 1, 1, 6).setFontWeight('bold');
  Logger.log('PHASE2_IMPACT written: ' + (rows.length - 1) + ' rows.');
  return rows.length - 1;
}


// One-off: run from the Apps Script editor. Protects the LOGS sheet so only
// the spreadsheet owner (and this script, which runs as the owner) can change
// it; other editors can still read it.
function protectLogsSheet() {
  _assertPrivilegedContext_('protectLogsSheet');
  var sh = _ss_().getSheetByName('LOGS');
  if (!sh) return 'No LOGS sheet.';
  var p = sh.protect().setDescription('Audit log: written by the app only');
  var me = Session.getEffectiveUser();
  p.addEditor(me);
  p.removeEditors(p.getEditors().filter(function(u) { return u.getEmail() !== me.getEmail(); }));
  if (p.canDomainEdit()) p.setDomainEdit(false);
  return 'LOGS protected.';
}
