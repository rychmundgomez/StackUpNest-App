// AdminPortal (part 09): Lockouts, PIN hashing, brute-force brake, admin management, backup export.
// All AdminPortal_*.gs files share one global scope; order does not matter.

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
