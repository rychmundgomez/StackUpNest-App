// AdminPortal (part 12): admin accounts - usernames, PIN or password, phone
// codes, first-time activation and "forgot your PIN" recovery.
// All AdminPortal_*.gs files share one global scope; order does not matter.
//
// How an admin gets in
//  1. A manager adds the admin (name + phone + permissions). No PIN is typed
//     by anyone: the admin taps "First time here?" on the login screen, gets a
//     code by SMS, then creates their own username and a PIN or password.
//  2. "Forgot your PIN or password?" runs the same steps for an existing admin.
//  3. A manager can reset another admin's sign-in: the old PIN stops working
//     and the admin recovers through step 2. Nobody ever sees a default PIN.
//  4. Admins from before this change sign in once with their old PIN, then are
//     asked to confirm a phone and create a username and new PIN or password.
//
// Short-lived state (codes, setup tokens, rate counters) lives in Script
// Properties with an expiry, like admin sessions, not in CacheService.

var ADMIN_OTP_TTL_SECONDS   = 600;   // a code works for 10 minutes
var ADMIN_SETUP_TTL_SECONDS = 900;   // after a correct code: 15 minutes to choose credentials
var ADMIN_OTP_MAX_TRIES     = 5;
var ADMIN_OTP_MAX_SENDS     = 3;

// ── Sheet columns (found by header; new ones go after the permission columns) ──
function _adminCol_(sheet, header, create) {
  var lastCol = sheet.getLastColumn();
  var head = sheet.getRange(1, 1, 1, Math.max(1, lastCol)).getValues()[0];
  for (var c = 0; c < head.length; c++) if (String(head[c]).trim().toLowerCase() === header.toLowerCase()) return c + 1;
  if (!create) return 0;
  sheet.getRange(1, lastCol + 1).setValue(header).setFontWeight('bold');
  return lastCol + 1;
}
function _adminPhoneCol_(sheet, create) { return _adminCol_(sheet, 'Phone', create); }
function _adminUserCol_(sheet, create) { return _adminCol_(sheet, 'Username', create); }

// Make sure the permission columns exist first, so Phone/Username are never
// created inside them. If an older version left a Phone or Username column
// inside the permission columns, its values are moved to a new column at the
// right and the column goes back to being its permission (unticked, except
// where it already held a real tick).
function _adminSheetReady_(sheet) {
  _ensureAdminColumns_(sheet);
  var last = ADMIN_PERMISSIONS_COL_START + ADMIN_PERMISSIONS.length - 1;
  ['Phone', 'Username'].forEach(function(h) {
    var c = _adminCol_(sheet, h, false);
    if (c < ADMIN_PERMISSIONS_COL_START || c > last) return;
    var n = Math.max(1, sheet.getLastRow() - 1);
    var vals = sheet.getRange(2, c, n, 1).getValues();
    var used = vals.some(function(r) { return r[0] !== '' && r[0] !== false && r[0] !== true; });
    sheet.getRange(1, c).setValue(_permHeader_(c - ADMIN_PERMISSIONS_COL_START));
    if (used) {
      var nc = Math.max(sheet.getLastColumn(), last) + 1;
      sheet.getRange(1, nc).setValue(h).setFontWeight('bold');
      sheet.getRange(2, nc, n, 1).setNumberFormat('@').setValues(vals.map(function(r) { return [typeof r[0] === 'boolean' ? '' : r[0]]; }));
    }
    var box = sheet.getRange(2, c, n, 1);
    box.insertCheckboxes();
    box.setValues(vals.map(function(r) { return [r[0] === true]; }));
  });
  _adminPhoneCol_(sheet, true);
  _adminUserCol_(sheet, true);
}

// ── Small helpers ───────────────────────────────────────────────────────────
function _phoneKey_(phone) { return String(phone == null ? '' : phone).replace(/\D/g, '').slice(-9); }
function _firstName_(name) { return String(name || '').trim().split(/\s+/)[0] || 'there'; }

function _kvPut_(key, obj, ttlSec) {
  obj._exp = Date.now() + ttlSec * 1000;
  _SP.setProperty(key, JSON.stringify(obj));
}
function _kvSave_(key, obj) { _SP.setProperty(key, JSON.stringify(obj)); }
function _kvGet_(key) {
  var raw = _SP.getProperty(key);
  if (!raw) return null;
  var o = null;
  try { o = JSON.parse(raw); } catch (e) {}
  if (!o || !o._exp || Date.now() > o._exp) { _SP.deleteProperty(key); return null; }
  return o;
}
function _kvDel_(key) { try { _SP.deleteProperty(key); } catch (e) {} }
function _kvSweep_() {
  try {
    var all = _SP.getProperties(), now = Date.now();
    for (var k in all) {
      if (k.indexOf('ADMOTP_') !== 0 && k.indexOf('ADMSETUP_') !== 0 && k.indexOf('ADMRATE_') !== 0) continue;
      var o = null;
      try { o = JSON.parse(all[k]); } catch (e) {}
      if (!o || !o._exp || now > o._exp) _SP.deleteProperty(k);
    }
  } catch (e) { Logger.log('_kvSweep_: ' + e.message); }
}
// True if this hit is allowed; counts it. At most `max` hits per window.
function _rateHit_(key, max, windowSec) {
  var o = _kvGet_(key);
  if (!o) o = { n: 0 };
  if (o.n >= max) return false;
  o.n++;
  if (o._exp) _kvSave_(key, o); else _kvPut_(key, o, windowSec);
  return true;
}

function _newOtpCode_() {
  var hex = Utilities.getUuid().replace(/-/g, '');
  return String(parseInt(hex.slice(0, 12), 16) % 1000000).padStart(6, '0');
}
function _otpHash_(challenge, code) {
  return _hexDigest_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, challenge + ':' + String(code).trim() + ':' + _pinPepper_()));
}

// ── Username / PIN / password rules ─────────────────────────────────────────
function _validateAdminUsername_(u) {
  u = String(u || '').trim();
  if (!/^[A-Za-z0-9][A-Za-z0-9._-]{2,29}$/.test(u)) return 'Username must be 3 to 30 letters, numbers, dots, dashes or underscores.';
  return '';
}
function _validateAdminSecret_(type, secret, username) {
  type = String(type || '').toUpperCase();
  secret = String(secret == null ? '' : secret);
  if (type === 'PIN') {
    if (!/^\d{6,8}$/.test(secret)) return 'A PIN must be 6 to 8 digits.';
    if (/^(\d)\1+$/.test(secret) || '01234567890123456789'.indexOf(secret) !== -1 || '98765432109876543210'.indexOf(secret) !== -1) return 'That PIN is too easy to guess. Pick another.';
    return '';
  }
  if (type === 'PASSWORD') {
    if (secret.length < 8 || secret.length > 64) return 'A password must be 8 to 64 characters.';
    if (!/[A-Za-z]/.test(secret) || !/\d/.test(secret)) return 'A password needs at least one letter and one number.';
    if (username && secret.toLowerCase() === String(username).toLowerCase()) return 'Your password can\'t be the same as your username.';
    return '';
  }
  return 'Choose PIN or password.';
}

// Is this username (or a name that still works as one) used by another admin?
function _adminUsernameTaken_(data, uc, uname, exceptIdx) {
  var n = _normUsername_(uname);
  for (var i = 1; i < data.length; i++) {
    if (i === exceptIdx) continue;
    var un = uc ? _normUsername_(data[i][uc - 1]) : '';
    if (un && un === n) return true;
    if (!un && _normUsername_(data[i][0]) === n) return true; // old admins sign in by name until they pick one
  }
  return false;
}

function _findAdminRowByPhone_(sheet, last9) {
  var pc = _adminPhoneCol_(sheet, false);
  if (!pc || last9.length < 9) return null;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (!String(data[i][0] || '').trim()) continue;
    if (_phoneKey_(data[i][pc - 1]) === last9) {
      return { idx: i, row: i + 1, name: String(data[i][0]).trim(), status: String(data[i][2] || 'Active').trim() || 'Active' };
    }
  }
  return null;
}

function _findAdminRowByName_(sheet, name) {
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) if (String(data[i][0]).trim() === String(name).trim()) return i + 1;
  return 0;
}

function _revokeAdminSessions_(name, exceptToken) {
  try {
    var all = _SP.getProperties();
    for (var k in all) {
      if (k.indexOf('ADMIN_SESSION_') !== 0) continue;
      if (exceptToken && k === 'ADMIN_SESSION_' + exceptToken) continue;
      try { if (JSON.parse(all[k]).name === name) _SP.deleteProperty(k); } catch (e) {}
    }
  } catch (e) { Logger.log('_revokeAdminSessions_: ' + e.message); }
}

// ── One-time phone codes ────────────────────────────────────────────────────
// send=false makes a challenge that looks real but sends nothing (unknown
// phone), so the screen never reveals whether a number belongs to an admin.
function _otpIssue_(purpose, phone, ctx, send, who) {
  var to = _toE164_(phone);
  if (!to || _phoneKey_(to).length < 9) return { error: 'Enter a valid phone number, for example 024 123 4567.' };
  if (!_rateHit_('ADMRATE_P_' + _phoneKey_(to), 5, 3600) || !_rateHit_('ADMRATE_ALL', 60, 3600)) {
    return { error: 'Too many codes requested. Please wait an hour and try again.' };
  }
  _kvSweep_();
  var challenge = Utilities.getUuid().replace(/-/g, '');
  var code = _newOtpCode_();
  var rec = { purpose: purpose, phone: to, ctx: ctx || {}, tries: 0, sends: 1, real: !!send,
              hash: send ? _otpHash_(challenge, code) : _otpHash_(challenge, Utilities.getUuid()) };
  _kvPut_('ADMOTP_' + challenge, rec, ADMIN_OTP_TTL_SECONDS);
  if (send) {
    var r = _sendSms_(to, sms_adminOtp_({ code: code }), 'Admin Account Code', '', who || 'System', who || '', sms_adminOtp_({ code: '••••••' }));
    if (!r.success) { _kvDel_('ADMOTP_' + challenge); return { error: 'We couldn\'t send the code. Check the number and try again in a minute.' }; }
  }
  return { challenge: challenge, phoneHint: '•••' + _phoneKey_(to).slice(-3) };
}

function _otpCheck_(challenge, code, purpose) {
  challenge = String(challenge || '').replace(/[^a-f0-9]/gi, '');
  var expired = { ok: false, error: 'This code has expired. Start again.', restart: true };
  if (!challenge) return expired;
  var key = 'ADMOTP_' + challenge, rec = _kvGet_(key);
  if (!rec || rec.purpose !== purpose) return expired;
  if (rec.tries >= ADMIN_OTP_MAX_TRIES) { _kvDel_(key); return { ok: false, error: 'Too many wrong codes. Start again.', restart: true }; }
  if (!/^\d{6}$/.test(String(code || '').trim()) || !_safeEquals_(_otpHash_(challenge, code), rec.hash)) {
    rec.tries++;
    _kvSave_(key, rec);
    return { ok: false, error: 'That code is not right. ' + (ADMIN_OTP_MAX_TRIES - rec.tries) + ' ' + (ADMIN_OTP_MAX_TRIES - rec.tries === 1 ? 'try' : 'tries') + ' left.' };
  }
  _kvDel_(key);
  return { ok: true, rec: rec };
}

function _otpResend_(challenge, purpose) {
  challenge = String(challenge || '').replace(/[^a-f0-9]/gi, '');
  var key = 'ADMOTP_' + challenge, rec = challenge && _kvGet_(key);
  if (!rec || rec.purpose !== purpose) return { success: false, error: 'This code has expired. Start again.', restart: true };
  if (rec.sends >= ADMIN_OTP_MAX_SENDS) return { success: false, error: 'You\'ve used all 3 codes. Start again.', restart: true };
  if (!_rateHit_('ADMRATE_P_' + _phoneKey_(rec.phone), 5, 3600) || !_rateHit_('ADMRATE_ALL', 60, 3600)) {
    return { success: false, error: 'Too many codes requested. Please wait an hour and try again.' };
  }
  rec.sends++; rec.tries = 0;
  if (rec.real) {
    var code = _newOtpCode_();
    rec.hash = _otpHash_(challenge, code);
    var r = _sendSms_(rec.phone, sms_adminOtp_({ code: code }), 'Admin Account Code (resent)', '', rec.ctx.name || 'System', rec.ctx.name || '', sms_adminOtp_({ code: '••••••' }));
    if (!r.success) return { success: false, error: 'We couldn\'t send the code. Try again in a minute.' };
  }
  _kvSave_(key, rec);
  return { success: true };
}

// ── Forgot / first-time activation (signed out) ────────────────────────────
function adminForgotStart(phone) {
  try {
    var last9 = _phoneKey_(phone);
    if (last9.length < 9) return { success: false, error: 'Enter the phone number on your admin account.' };
    var sheet = _ss_().getSheetByName('ADMINS');
    var hit = sheet ? _findAdminRowByPhone_(sheet, last9) : null;
    if (hit && hit.status.toLowerCase() === 'inactive') hit = null;
    var r = _otpIssue_('forgot', phone, hit ? { row: hit.row, name: hit.name } : {}, !!hit, hit ? hit.name : '');
    if (r.error) return { success: false, error: r.error };
    return { success: true, challenge: r.challenge, phoneHint: r.phoneHint };
  } catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}

function adminForgotResend(challenge) {
  try { return _otpResend_(challenge, 'forgot'); }
  catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}

function adminForgotVerify(challenge, code) {
  try {
    var chk = _otpCheck_(challenge, code, 'forgot');
    if (!chk.ok) return { success: false, error: chk.error, restart: !!chk.restart };
    var rec = chk.rec;
    if (!rec.real || !rec.ctx.row) return { success: false, error: 'That code is not right.', restart: true };
    var sheet = _ss_().getSheetByName('ADMINS');
    var uc = _adminUserCol_(sheet, false);
    var row = rec.ctx.row;
    if (String(sheet.getRange(row, 1).getValue()).trim() !== rec.ctx.name) return { success: false, error: 'This account has changed. Start again.', restart: true };
    var existing = uc ? String(sheet.getRange(row, uc).getValue() || '').trim() : '';
    var setup = Utilities.getUuid().replace(/-/g, '');
    _kvPut_('ADMSETUP_' + setup, { row: row, name: rec.ctx.name }, ADMIN_SETUP_TTL_SECONDS);
    return { success: true, setupToken: setup, name: rec.ctx.name, username: existing, needsUsername: !existing };
  } catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}

// Writes username + hashed secret for a row. Returns '' or an error message.
function _applyAdminCredentials_(sheet, row, username, type, secret, keepUsernameIfSet) {
  _adminSheetReady_(sheet);
  var uc = _adminUserCol_(sheet, true);
  var data = sheet.getDataRange().getValues();
  var existing = String(sheet.getRange(row, uc).getValue() || '').trim();
  var uname = existing && keepUsernameIfSet ? existing : String(username || '').trim();
  if (!existing || !keepUsernameIfSet) {
    var uerr = _validateAdminUsername_(uname);
    if (uerr) return uerr;
    if (_adminUsernameTaken_(data, uc, uname, row - 1)) return 'That username is taken. Choose another.';
  }
  var serr = _validateAdminSecret_(type, secret, uname);
  if (serr) return serr;
  sheet.getRange(row, 2).setValue(_hashPinV2_(String(secret)));
  sheet.getRange(row, uc).setNumberFormat('@').setValue(uname);
  var adminName = String(sheet.getRange(row, 1).getValue()).trim();
  _clearPinFailures_('user:' + _normUsername_(uname));
  _clearPinFailures_('user:' + _normUsername_(adminName));
  return '';
}

function adminSetupComplete(setupToken, username, type, secret) {
  try {
    setupToken = String(setupToken || '').replace(/[^a-f0-9]/gi, '');
    var key = 'ADMSETUP_' + setupToken, rec = setupToken && _kvGet_(key);
    if (!rec) return { success: false, error: 'This step has expired. Start again.', restart: true };
    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet || String(sheet.getRange(rec.row, 1).getValue()).trim() !== rec.name) return { success: false, error: 'This account has changed. Start again.', restart: true };
    var status = String(sheet.getRange(rec.row, 3).getValue() || 'Active').trim().toLowerCase();
    if (status === 'inactive') return { success: false, error: 'This admin account has been deactivated. Contact another admin.', restart: true };
    var err = _applyAdminCredentials_(sheet, rec.row, username, type, secret, true);
    if (err) return { success: false, error: err };
    _kvDel_(key);
    _revokeAdminSessions_(rec.name);
    var perms = _readAdminPermissionsFromRow_(sheet.getRange(rec.row, 1, 1, ADMIN_PERMISSIONS_COL_START + ADMIN_PERMISSIONS.length - 1).getValues()[0]);
    var token = _createAdminSession_(rec.name, perms);
    _clearGlobalPinFailures_();
    _logAction_('ADMIN_CREDENTIALS_SET', rec.name + ' set a new sign-in (' + String(type).toUpperCase() + ') after a phone code', rec.name);
    return { success: true, adminName: rec.name, adminPermissions: perms, sessionToken: token };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── First sign-in for admins who predate usernames (signed in) ─────────────
function _adminSelfRow_(sheet, session) { return _findAdminRowByName_(sheet, session.name); }

function adminPhoneStart(sessionToken, phone) {
  try {
    var s = _requireAdminSession_(sessionToken);
    if (!s) return { success: false, sessionExpired: true };
    var sheet = _ss_().getSheetByName('ADMINS');
    var row = sheet ? _adminSelfRow_(sheet, s) : 0;
    if (!row) return { success: false, error: 'Admin not found.' };
    var other = _findAdminRowByPhone_(sheet, _phoneKey_(phone));
    if (other && other.row !== row) return { success: false, error: 'That number is already used by another admin.' };
    var r = _otpIssue_('phone', phone, { row: row, name: s.name, token: sessionToken }, true, s.name);
    if (r.error) return { success: false, error: r.error };
    return { success: true, challenge: r.challenge, phoneHint: r.phoneHint };
  } catch (err) { return { success: false, error: err.message }; }
}

function adminPhoneResend(sessionToken, challenge) {
  try {
    if (!_requireAdminSession_(sessionToken)) return { success: false, sessionExpired: true };
    return _otpResend_(challenge, 'phone');
  } catch (err) { return { success: false, error: err.message }; }
}

function adminPhoneVerify(sessionToken, challenge, code) {
  try {
    var s = _requireAdminSession_(sessionToken);
    if (!s) return { success: false, sessionExpired: true };
    var chk = _otpCheck_(challenge, code, 'phone');
    if (!chk.ok) return { success: false, error: chk.error, restart: !!chk.restart };
    var rec = chk.rec;
    if (rec.ctx.token !== sessionToken) return { success: false, error: 'Start again.', restart: true };
    var sheet = _ss_().getSheetByName('ADMINS');
    _adminSheetReady_(sheet);
    var row = _adminSelfRow_(sheet, s);
    var other = _findAdminRowByPhone_(sheet, _phoneKey_(rec.phone));
    if (!row || (other && other.row !== row)) return { success: false, error: 'That number is already used by another admin.', restart: true };
    var pc = _adminPhoneCol_(sheet, true);
    sheet.getRange(row, pc).setNumberFormat('@').setValue('0' + _phoneKey_(rec.phone));
    _logAction_('ADMIN_PHONE_SET', s.name + ' confirmed their phone with a code', s.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

function adminAccountSetCredentials(sessionToken, username, type, secret) {
  try {
    var s = _requireAdminSession_(sessionToken);
    if (!s) return { success: false, sessionExpired: true };
    var sheet = _ss_().getSheetByName('ADMINS');
    var row = sheet ? _adminSelfRow_(sheet, s) : 0;
    if (!row) return { success: false, error: 'Admin not found.' };
    _adminSheetReady_(sheet);
    var pc = _adminPhoneCol_(sheet, true);
    if (!_phoneKey_(sheet.getRange(row, pc).getValue())) return { success: false, error: 'Confirm your phone number first.' };
    var err = _applyAdminCredentials_(sheet, row, username, type, secret, true);
    if (err) return { success: false, error: err };
    _revokeAdminSessions_(s.name, sessionToken);
    _logAction_('ADMIN_CREDENTIALS_SET', s.name + ' created a username and ' + String(type).toUpperCase(), s.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Managers: invite, reset, phone ─────────────────────────────────────────
function addAdmin(sessionToken, name, phone, permissions) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };

    name = String(name || '').trim().replace(/\s+/g, ' ');
    var perms = _normalizePermissions_(permissions);
    if (!name) return { success: false, error: 'Name is required.' };
    if (_phoneKey_(phone).length < 9) return { success: false, error: 'Enter the admin\'s phone number. They\'ll get a code on it to set up their login.' };

    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) {
      Logger.log('ADMINS sheet not found. Run Migration.gs addNewFeatureSheets() first.');
      return { success: false, error: 'Admin records are unavailable. Please contact your administrator.' };
    }
    _adminSheetReady_(sheet);
    var uc = _adminUserCol_(sheet, true), pc = _adminPhoneCol_(sheet, true);
    var data = sheet.getDataRange().getValues();
    if (_adminUsernameTaken_(data, uc, name, -1)) return { success: false, error: 'An admin with that name already exists. Use a different name.' };
    var dup = _findAdminRowByPhone_(sheet, _phoneKey_(phone));
    if (dup) return { success: false, error: 'That number already belongs to ' + dup.name + '.' };

    var row = [name, '', 'Active', '']; // no PIN yet: the admin creates their own
    ADMIN_PERMISSIONS.forEach(function(key) { row.push(!!perms[key]); });
    sheet.appendRow(row);
    var n = sheet.getLastRow();
    sheet.getRange(n, ADMIN_PERMISSIONS_COL_START, 1, ADMIN_PERMISSIONS.length).insertCheckboxes();
    sheet.getRange(n, pc).setNumberFormat('@').setValue(String(phone).trim());
    var sms = _sendSms_(phone, sms_adminInvite_({ first: _firstName_(name) }), 'Admin Invite', '', _admin.name, name);
    _logAction_('ADMIN_ADDED', name + ' (' + _permissionsSummary_(perms) + ')', _admin.name);
    return { success: true, smsSent: !!sms.success };
  } catch (err) { return { success: false, error: err.message }; }
}

// A manager sets a new admin's first PIN (the self-activation link is gone). Username is kept if set, else made from the first name.
function setAdminPinByManager(sessionToken, row, pin) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: false, error: 'ADMINS sheet not found.' };
    row = parseInt(row, 10);
    var name = String(sheet.getRange(row, 1).getValue() || '').trim();
    if (!name) return { success: false, error: 'Admin not found.' };
    if (name === _admin.name) return { success: false, error: 'You can\'t set your own PIN here.' };
    _adminSheetReady_(sheet);
    var uc = _adminUserCol_(sheet, true);
    var uname = String(sheet.getRange(row, uc).getValue() || '').trim();
    if (!uname) {
      var data = sheet.getDataRange().getValues();
      var base = _firstName_(name).toLowerCase().replace(/[^a-z0-9]/g, '') || 'admin';
      if (base.length < 3) base += 'admin';
      uname = base;
      for (var i = 2; _adminUsernameTaken_(data, uc, uname, row - 1) && i < 100; i++) uname = base + i;
    }
    var err = _applyAdminCredentials_(sheet, row, uname, 'PIN', pin, true);
    if (err) return { success: false, error: err };
    _revokeAdminSessions_(name);
    _logAction_('ADMIN_PIN_SET', _admin.name + ' set a PIN for ' + name, _admin.name);
    return { success: true, username: String(sheet.getRange(row, uc).getValue() || '').trim() };
  } catch (err) { return { success: false, error: err.message }; }
}

function resetAdminPin(sessionToken, row) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };

    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: false, error: 'ADMINS sheet not found.' };
    row = parseInt(row, 10);
    var name = String(sheet.getRange(row, 1).getValue() || '').trim();
    if (!name) return { success: false, error: 'Admin not found.' };
    if (name === _admin.name) return { success: false, error: 'To change your own PIN, sign out and tap "Forgot your PIN or password?" on the login screen.' };
    _adminSheetReady_(sheet);
    var pc = _adminPhoneCol_(sheet, true), uc = _adminUserCol_(sheet, true);
    var phone = String(sheet.getRange(row, pc).getValue() || '').trim();
    if (_phoneKey_(phone).length < 9) return { success: false, error: 'Add a phone number for ' + name + ' first (Phone button), so they can get a code.' };

    sheet.getRange(row, 2).setValue('');   // the old PIN or password stops working now
    _revokeAdminSessions_(name);
    var un = String(sheet.getRange(row, uc).getValue() || '').trim();
    _clearPinFailures_('user:' + _normUsername_(un || name));
    var sms = _sendSms_(phone, sms_adminReset_({ first: _firstName_(name), by: _firstName_(_admin.name) }), 'Admin PIN Reset', '', _admin.name, name);
    _logAction_('ADMIN_PIN_RESET', name, _admin.name);
    return { success: true, smsSent: !!sms.success };
  } catch (err) { return { success: false, error: err.message }; }
}

function setAdminPhone(sessionToken, row, phone) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    if (_phoneKey_(phone).length < 9) return { success: false, error: 'Enter a full phone number, e.g. 0241234567.' };
    var sheet = _ss_().getSheetByName('ADMINS');
    if (!sheet) return { success: false, error: 'ADMINS sheet not found.' };
    row = parseInt(row, 10);
    var name = String(sheet.getRange(row, 1).getValue() || '').trim();
    if (!name) return { success: false, error: 'Admin not found.' };
    var dup = _findAdminRowByPhone_(sheet, _phoneKey_(phone));
    if (dup && dup.row !== row) return { success: false, error: 'That number already belongs to ' + dup.name + '.' };
    _adminSheetReady_(sheet);
    var pc = _adminPhoneCol_(sheet, true);
    sheet.getRange(row, pc).setNumberFormat('@').setValue(String(phone).trim());
    _logAction_('ADMIN_PHONE_SET', name + ' - phone set by an admin', _admin.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}
