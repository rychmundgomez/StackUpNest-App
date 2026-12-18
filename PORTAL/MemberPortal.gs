// StackUp Nest — MemberPortal.gs (Main Project)
// Backend for the Member Portal web app. Execute as Me, Access: Anyone.
// ADMIN_EMAIL, LOGO_URL, PORTAL_URL are declared in EmailService.gs.


// ── Entry point ──────────────────────────────────────────────────────────────

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('StackUp Nest — Member Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, viewport-fit=cover');
}

// ── Logo URL (Script Property, same pattern as Admin Dashboard) ─────────────
// LOGO_URL itself is declared in EmailService.gs — do NOT redeclare it here.
function getLogoUrl() {
  return {
    url:      typeof LOGO_URL_MAIN  !== 'undefined' ? LOGO_URL_MAIN  : (typeof LOGO_URL !== 'undefined' ? LOGO_URL : ''), // kept for backward compatibility
    loginUrl: typeof LOGO_URL_LOGIN !== 'undefined' ? LOGO_URL_LOGIN : (typeof LOGO_URL !== 'undefined' ? LOGO_URL : ''),
    mainUrl:  typeof LOGO_URL_MAIN  !== 'undefined' ? LOGO_URL_MAIN  : (typeof LOGO_URL !== 'undefined' ? LOGO_URL : '')
  };
}

// ── Public application intake (doPost) ───────────────────────────────────────
// Handles "Apply Now" submissions from the marketing site (separate static
// site, not served by Apps Script) — it POSTs here since google.script.run
// isn't available cross-origin.
//
// CORS: Apps Script doesn't support the OPTIONS preflight browsers require
// for JSON POSTs. The marketing site's fetch() MUST use
// Content-Type: text/plain (body can still be a JSON string) — switching
// back to application/json will silently break submissions with a CORS error.
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return _jsonResponse_({ success: false, error: 'No data received.' });
    }
    var data = JSON.parse(e.postData.contents);

    if (data.action === 'submitMemberApplication') {
      return _jsonResponse_(submitMemberApplication_(data));
    }

    // Early duplicate check (form step 1 → 2): tells the applicant right away
    // if this phone is already a member or has a pending application.
    if (data.action === 'checkApplicant') {
      return _jsonResponse_(checkApplicant_(data));
    }

    // Live check of a referral code typed on the apply form.
    if (data.action === 'checkReferralCode') {
      return _jsonResponse_(checkReferralCode_(data));
    }

    // Public "where is my application?" lookup (needs App ID + phone).
    if (data.action === 'checkApplicationStatus') {
      return _jsonResponse_(checkApplicationStatus_(data));
    }

    // File upload is a separate request from the main submission, so a
    // network failure on the upload never blocks the application itself
    // from being recorded.
    if (data.action === 'uploadApplicationFiles') {
      return _jsonResponse_(uploadApplicationFiles_(data));
    }

    return _jsonResponse_({ success: false, error: 'Unknown action.' });
  } catch (err) {
    return _jsonResponse_({ success: false, error: 'Server error: ' + err.message });
  }
}

function _jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}



// ── Referral codes ───────────────────────────────────────────────────────────
// Each member has one code (MEMBERS column O, "SN-" + 5 characters). An applicant
// types it on the apply form; the referrer earns 10 points once the new member is
// approved AND has made a first contribution (REFERRALS sheet, Pending -> Awarded).
// REFERRALS columns: A Referral ID, B Date, C Code, D Referrer ID, E Referrer Name,
// F Application ID, G Applicant Name, H Status (Awarded / Void), I Points.
var _REF_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // no 0/O, 1/I/L
function _normalizeReferralCode_(c) {
  var v = String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (v.indexOf('SN') === 0) v = v.slice(2);
  return v.length === 5 ? 'SN-' + v : '';
}
function _newReferralCode_(taken) {
  for (var n = 0; n < 50; n++) {
    var c = '';
    for (var i = 0; i < 5; i++) c += _REF_ALPHABET.charAt(Math.floor(Math.random() * _REF_ALPHABET.length));
    c = 'SN-' + c;
    if (!taken[c]) return c;
  }
  throw new Error('Could not generate a unique referral code.');
}
// Finds the member who owns a code. Returns {id, name, phone, status} or null.
function _findMemberByReferralCode_(code) {
  code = _normalizeReferralCode_(code);
  if (!code) return null;
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('MEMBERS');
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 15) return null;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][14]).trim().toUpperCase() === code) {
      return { id: String(rows[i][0]).trim(), name: String(rows[i][1]), phone: String(rows[i][2]), status: String(rows[i][8]) };
    }
  }
  return null;
}
function checkReferralCode_(data) {
  try {
    var m = _findMemberByReferralCode_(data && data.code);
    if (!m || m.status !== 'Active') return { success: true, valid: false };
    return { success: true, valid: true, firstName: String(m.name).trim().split(/\s+/)[0] };
  } catch (err) { return { success: false, valid: false }; }
}
// Returns the member's code, creating it on first use (existing members get one lazily).
function _ensureReferralCode_(memberId) {
  return _withLock_(function() {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('MEMBERS');
    var last = sh.getLastRow();
    var rows = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), 15)).getValues();
    var taken = {}, rowIdx = -1;
    rows.forEach(function(r, i) {
      var c = String(r[14] || '').trim().toUpperCase();
      if (c) taken[c] = true;
      if (String(r[0]).trim() === memberId) rowIdx = i;
    });
    if (rowIdx < 0) return '';
    var existing = String(rows[rowIdx][14] || '').trim().toUpperCase();
    if (existing) return existing;
    var code = _newReferralCode_(taken);
    try { sh.getRange(2, 15, Math.max(sh.getMaxRows() - 1, 1), 1).clearDataValidations(); } catch (e) {}
    sh.getRange(rowIdx + 2, 15).setValue(code);
    try { if (!String(sh.getRange(1, 15).getValue() || '')) sh.getRange(1, 15).setValue('Referral Code'); } catch (e) {}
    return code;
  });
}
// Awards Pending referrals once the new member has a first contribution and the
// referrer is still Active. (Same rules as the Admin project; either may run it.)
function _settleReferralsPortal_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('REFERRALS');
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 13) return;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues();
  var need = {}, any = false;
  rows.forEach(function(r) { if (r[7] === 'Pending' && r[10]) { need[String(r[10]).trim()] = false; any = true; } });
  if (!any) return;
  var cs = ss.getSheetByName('CONTRIBUTIONS');
  if (cs && cs.getLastRow() > 1) {
    cs.getRange(2, 1, cs.getLastRow() - 1, 9).getValues().forEach(function(c) {
      var id = String(c[2]).trim();
      if (id in need && !(c[8] === true || c[8] === 'TRUE') && (parseFloat(c[4]) || 0) > 0) need[id] = true;
    });
  }
  var active = {};
  var ms = ss.getSheetByName('MEMBERS');
  ms.getRange(2, 1, Math.max(ms.getLastRow() - 1, 1), 9).getValues().forEach(function(m) { active[String(m[0]).trim()] = String(m[8]) === 'Active'; });
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  rows.forEach(function(r, i) {
    if (r[7] !== 'Pending' || need[String(r[10]).trim()] !== true || !active[String(r[3]).trim()]) return;
    sh.getRange(i + 2, 8).setValue('Awarded');
    sh.getRange(i + 2, 12).setValue(today);
  });
}
// Member-facing: own code, points balance, every friend referred (full name and
// status) and the points history.
function getMemberReferrals(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var code = _ensureReferralCode_(verifiedId);
    try { _withLock_(_settleReferralsPortal_); } catch (se) { /* shown on next open */ }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var points = 0, pendingPts = 0, byApp = {}, history = [];
    var sh = ss.getSheetByName('REFERRALS');
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(Math.max(sh.getLastColumn(), 9), 13)).getDisplayValues().forEach(function(r) {
        if (String(r[3]).trim() !== verifiedId) return;
        var pts = parseInt(r[8], 10) || 0;
        if (r[5]) byApp[String(r[5])] = r;
        if (r[7] === 'Awarded') {
          points += pts;
          history.push({ date: String(r[11] || r[1]).slice(0, 10), text: r[5] ? 'Referred ' + String(r[6]).trim() : (String(r[12] || 'Adjustment').replace(/\s*\(by [^)]*\)\s*$/, '')), points: pts });
        } else if (r[7] === 'Pending') pendingPts += pts;
      });
    }
    var friends = [];
    var ap = ss.getSheetByName('APPLICATIONS');
    if (ap && ap.getLastRow() > 1 && ap.getLastColumn() >= 26) {
      ap.getRange(2, 1, ap.getLastRow() - 1, 26).getDisplayValues().forEach(function(r) {
        if (String(r[25]).trim().toUpperCase() !== code) return;
        var ref = byApp[String(r[0])], status, pts = 0;
        if (r[7] === 'Pending') status = 'applied';
        else if (r[7] === 'Rejected') status = 'declined';
        else if (!ref) status = 'waiting';
        else if (ref[7] === 'Awarded') { status = 'earned'; pts = parseInt(ref[8], 10) || 0; }
        else if (ref[7] === 'Void') status = 'void';
        else { status = 'waiting'; pts = parseInt(ref[8], 10) || 0; }
        friends.push({ date: String(r[1]).slice(0, 10), name: String(r[2]).trim(), status: status, points: pts });
      });
    }
    friends.reverse(); history.sort(function(a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : 0; });
    return { success: true, code: code, points: points, pendingPoints: pendingPts, friends: friends.slice(0, 50), history: history.slice(0, 50) };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── submitMemberApplication ──────────────────────────────────────────────────
// New member application from the public two-step "Apply Now" form.
// Validates required fields, runs spam/duplicate checks, writes a Pending
// row to APPLICATIONS.
//
// APPLICATIONS columns: A App ID, B Date Applied, C Full Name, D Phone,
// E WhatsApp, F Email, G Ghana Card, H Status, I Reviewed By, J Review Date,
// K Notes, L DOB, M Gender, N Location, O Occupation, P Next of Kin Name,
// Q Next of Kin Phone, R How Did You Hear, S Contribution Type,
// T Contribution Amount, U Cashout Method, V Loan Interest,
// W Profile Photo URL, X Ghana Card Doc URL (W/X written by uploadApplicationFiles())

// Serialises writes that allocate IDs or touch money. Re-entrant. (PORTAL has its
// own lock: ADMIN is a separate project and cannot share it.)
var _lockHeld = false;
function _withLock_(fn, waitMs) {
  if (_lockHeld) return fn();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(waitMs || 10000)) throw new Error('The system is busy processing another update — please try again in a moment.');
  _lockHeld = true;
  try { return fn(); } finally { _lockHeld = false; lock.releaseLock(); }
}
// Editor-only tools (setup, migrations, previews) call this first. A web-app
// visitor has no active user, so the call is refused.
function _assertPrivilegedContext_(label) {
  var active = '', effective = '';
  try { active    = Session.getActiveUser().getEmail()    || ''; } catch (e) {}
  try { effective = Session.getEffectiveUser().getEmail() || ''; } catch (e) {}
  if (active && effective && active === effective) return;
  Logger.log('BLOCKED unauthorised call to ' + label + ' (active="' + active + '").');
  throw new Error('Not authorised: ' + label + ' must be run from the Apps Script editor.');
}

// Time-driven and edit triggers: the triggerUid must belong to this project.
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

function _locked_(fn, args) {
  try { return _withLock_(function() { return fn.apply(null, args); }); }
  catch (e) {
    if (String(e.message).indexOf('system is busy') !== -1) return { success: false, error: e.message };
    throw e;
  }
}

function submitMemberApplication_() { return _locked_(_submitMemberApplication_unlocked_, arguments); }
function _submitMemberApplication_unlocked_(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var appsSheet = ss.getSheetByName('APPLICATIONS');
    if (!appsSheet) {
      return { success: false, error: 'Applications are not set up yet. Please contact the admin directly.' };
    }

    // ── Spam check 1: honeypot ──
    if (data.website) {
      return { success: true, appId: null }; // silently no-op
    }

    // ── Spam check 2: minimum time-on-page ──
    if (data.formLoadedAt) {
      var elapsedSeconds = (Date.now() - parseInt(data.formLoadedAt, 10)) / 1000;
      if (elapsedSeconds >= 0 && elapsedSeconds < 3) {
        return { success: false, error: 'Please take a moment to review your details before submitting.' };
      }
    }

    // ── Spam check 3: rate limit (per phone and overall) ──
    var _rl = _applyRateLimit_(String(data.phone || ''));
    if (_rl) return { success: false, error: _rl };

    // ── Step 1 fields ──
    var name      = String(data.name      || '').trim();
    var phone     = String(data.phone     || '').trim();
    var email     = String(data.email     || '').replace(/[<>]/g, '').trim();
    var whatsapp  = String(data.whatsapp  || '').trim();
    var dob       = String(data.dob       || '').trim();
    var gender    = String(data.gender    || '').trim();
    var location  = String(data.location  || '').trim();
    var occupation= String(data.occupation|| '').trim();
    var nokName   = String(data.nokName   || '').trim();
    var nokPhone  = String(data.nokPhone  || '').trim();
    var howHeard  = String(data.howHeard  || '').trim();
    var refCode   = _normalizeReferralCode_(data.referralCode);
    if (String(data.referralCode || '').trim() && !refCode) {
      return { success: false, error: 'That referral code does not look right. It should be like SN-7K4PQ, or leave it blank.' };
    }

    // ── Step 2 fields ──
    var ghanaCard    = String(data.ghanaCard    || '').trim();
    var contribType  = String(data.contribType  || '').trim();
    var contribAmount= String(data.contribAmount|| '').trim();
    var cashoutMethod= String(data.cashoutMethod|| '').trim();
    var loanInterest = String(data.loanInterest || '').trim();
    var extra        = String(data.extra        || '').trim();

    // ── Required field validation ──
    if (!name)  return { success: false, error: 'Full name is required.' };
    if (!phone) return { success: false, error: 'Phone number is required.' };
    if (!email || email.indexOf('@') === -1) return { success: false, error: 'A valid email address is required.' };
    if (!contribType)   return { success: false, error: 'Please select a contribution type.' };
    if (!contribAmount || isNaN(parseFloat(contribAmount)) || parseFloat(contribAmount) <= 0) {
      return { success: false, error: 'Please enter a valid contribution amount.' };
    }

    // ── Age check: applicants must be 18 or older ──
    if (data.ageConfirmed === false || data.ageConfirmed === 'false') {
      return { success: false, error: 'You must be 18 or older to apply.' };
    }
    if (dob) {
      var _dobDate = new Date(dob);
      if (isNaN(_dobDate.getTime())) return { success: false, error: 'Please enter a valid date of birth.' };
      var _now = new Date();
      var _age = _now.getFullYear() - _dobDate.getFullYear();
      var _md  = _now.getMonth() - _dobDate.getMonth();
      if (_md < 0 || (_md === 0 && _now.getDate() < _dobDate.getDate())) _age--;
      if (_age < 18) return { success: false, error: 'You must be 18 or older to apply.' };
    }

    var normalizedPhone = _normalizePhone_(phone);

    // ── Terms must be accepted ──
    if (!(data.termsAccepted === true || data.termsAccepted === 'true')) {
      return { success: false, error: 'Please accept the Terms & Conditions to continue.' };
    }

    // ── Duplicate check: already a member? ──
    var membersSheet = ss.getSheetByName('MEMBERS');
    var membersData  = membersSheet ? membersSheet.getDataRange().getValues() : [];
    for (var m = 1; m < membersData.length; m++) {
      if (_normalizePhone_(String(membersData[m][2])) === normalizedPhone) {
        return { success: false, error: 'This phone number is already registered as a member. If you\'re trying to log in, use the Member Portal instead.' };
      }
    }

    // ── Referral code: must belong to an active member who is not the applicant ──
    if (refCode) {
      var _refMember = _findMemberByReferralCode_(refCode);
      if (!_refMember || _refMember.status !== 'Active') {
        return { success: false, error: 'We could not find that referral code. Check it, or leave it blank.' };
      }
      var _refPhone = _normalizePhone_(_refMember.phone);
      if (_refPhone === normalizedPhone || _refPhone === _normalizePhone_(whatsapp) || _refPhone === _normalizePhone_(nokPhone)) {
        return { success: false, error: 'You cannot use your own referral code.' };
      }
    }

    // ── Duplicate check: already a pending application? ──
    var appsData = appsSheet.getDataRange().getValues();
    for (var a = 1; a < appsData.length; a++) {
      if (_normalizePhone_(String(appsData[a][3])) === normalizedPhone && appsData[a][7] === 'Pending') {
        return { success: false, error: 'You already have a pending application (' + appsData[a][0] + '). We\'ll be in touch soon — no need to apply again.' };
      }
    }

    // ── Write the application row (24 columns) ──
    var appId = _autoGenerateId_(appsSheet, 'MA-', 1);
    var now   = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    appsSheet.appendRow([
      appId,          // A  - App ID
      now,            // B  - Date Applied
      name,           // C  - Full Name
      normalizedPhone,// D  - Phone
      whatsapp,       // E  - WhatsApp
      email,          // F  - Email
      ghanaCard,      // G  - Ghana Card number
      'Pending',      // H  - Status
      '',             // I  - Reviewed By
      '',             // J  - Review Date
      extra,          // K  - Notes (applicant's optional message)
      dob,            // L  - Date of Birth
      gender,         // M  - Gender
      location,       // N  - Location
      occupation,     // O  - Occupation
      nokName,        // P  - Next of Kin Name
      nokPhone,       // Q  - Next of Kin Phone
      howHeard,       // R  - How Did You Hear
      contribType,    // S  - Contribution Type
      parseFloat(contribAmount) || 0, // T - Contribution Amount
      cashoutMethod,  // U  - Cashout Method
      loanInterest,   // V  - Loan Interest
      '',             // W  - Profile Photo URL (filled by uploadApplicationFiles)
      '',             // X  - Ghana Card Doc URL (filled by uploadApplicationFiles)
      'Terms v' + String(data.termsVersion || '2.1') + ' accepted ' + now, // Y - Terms acceptance record
      refCode         // Z  - Referral code used (blank if none)
    ].map(_safeCell_));
    try {
      if (!String(appsSheet.getRange(1, 25).getValue() || '')) appsSheet.getRange(1, 25).setValue('Terms Accepted');
      if (!String(appsSheet.getRange(1, 26).getValue() || '')) appsSheet.getRange(1, 26).setValue('Referral Code');
    } catch (hErr) { /* header cosmetic only */ }

    // ── Confirmation SMS to the applicant ──
    // No applicant-typed text goes into this SMS (the form is public, so a name
    // could be used to send any message to any number), and a daily cap stops
    // the form being used to drain SMS credit.
    try {
      if (_dailyCount_('APPLY_SMS_DAY', 60)) {
        _sendSms_(normalizedPhone,
          'StackUp Nest: we have received your membership application (' + appId + '). An admin will review it and get back to you. Questions? WhatsApp +233 50 509 9296.',
          'Application Received', appId, 'System', name);
      }
    } catch (smsErr) {
      Logger.log('Application confirmation SMS error: ' + smsErr.message);
    }

    // ── Notify admin ──
    try {
      sendMemberApplicationAdminEmail_({
        adminEmail:    ADMIN_EMAIL,
        applicantName: name,
        appId:         appId,
        phone:         normalizedPhone,
        email:         email,
        dateApplied:   now
      });
    } catch (emailErr) {
      Logger.log('Member application admin email error: ' + emailErr.message);
    }

    // One-time upload token — appIds are sequential/guessable (MA-001,
    // MA-002...), so without this, anyone could POST arbitrary image data
    // to overwrite any application's files. The marketing site's frontend
    // must send this back as uploadToken on the upload call.
    var uploadToken = Utilities.getUuid();
    try {
      CacheService.getScriptCache().put('UPLOAD_TOKEN_' + appId, uploadToken, 900); // 15 min
    } catch (tokenErr) {
      Logger.log('Could not store upload token: ' + tokenErr.message);
    }

    return { success: true, appId: appId, uploadToken: uploadToken };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── checkApplicant ───────────────────────────────────────────────────────────
// Lightweight pre-check used by the form before step 2. Read-only.
function checkApplicant_(data) {
  try {
    var phone = _normalizePhone_(String((data && data.phone) || ''));
    if (!phone) return { success: true, ok: true };
    // This answers "is this number a member?", so it is capped to stop
    // anyone walking through phone numbers to find members.
    if (!_dailyCount_('CHECK_APPLICANT', 500)) return { success: true, ok: true };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ms = ss.getSheetByName('MEMBERS');
    if (ms) {
      var md = ms.getDataRange().getValues();
      for (var m = 1; m < md.length; m++) {
        if (_normalizePhone_(String(md[m][2])) === phone) {
          return { success: true, ok: false, reason: 'member', error: 'This number is already a StackUp Nest member. Use the Member Portal to log in.' };
        }
      }
    }
    var as = ss.getSheetByName('APPLICATIONS');
    if (as) {
      var ad = as.getDataRange().getValues();
      for (var a = 1; a < ad.length; a++) {
        if (_normalizePhone_(String(ad[a][3])) === phone && ad[a][7] === 'Pending') {
          return { success: true, ok: false, reason: 'pending', error: 'You already have a pending application (' + ad[a][0] + '). We will be in touch, no need to apply again.' };
        }
      }
    }
    return { success: true, ok: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// Public application status lookup. Requires BOTH the App ID (sent by SMS) and
// the phone it was submitted with, returns only a coarse status, and is
// rate-limited per phone so it cannot be used to probe for applicants.
function checkApplicationStatus_(data) {
  try {
    var appId = String((data && data.appId) || '').trim().toUpperCase();
    var phone = _normalizePhone_(String((data && data.phone) || ''));
    if (!appId || !phone) return { success: false, error: 'Enter your Application ID and phone number.' };
    var cache = CacheService.getScriptCache();
    var key = 'APPSTAT_' + phone;
    var n = parseInt(cache.get(key) || '0', 10);
    if (n >= 8) return { success: false, error: 'Too many checks. Please try again in an hour.' };
    cache.put(key, String(n + 1), 3600);
    var as = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('APPLICATIONS');
    if (!as) return { success: false, error: 'Could not check right now.' };
    var ad = as.getDataRange().getValues();
    for (var a = 1; a < ad.length; a++) {
      if (String(ad[a][0]).trim().toUpperCase() === appId && _normalizePhone_(String(ad[a][3])) === phone) {
        var st = String(ad[a][7] || 'Pending');
        var label = st === 'Approved' ? 'approved' : (st === 'Rejected' ? 'declined' : 'pending');
        return { success: true, status: label, applied: _isoDate_(ad[a][1]) };
      }
    }
    return { success: true, status: 'notfound' };
  } catch (err) { return { success: false, error: 'Could not check right now.' }; }
}

// True while today's count for `key` is under `max` (and counts this one).
function _dailyCount_(key, max) {
  try {
    var cache = CacheService.getScriptCache();
    var k = key + '_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd');
    var n = parseInt(cache.get(k) || '0', 10);
    if (n >= max) return false;
    cache.put(k, String(n + 1), 86400);
  } catch (e) {}
  return true;
}

// Returns an error string when the caller should be slowed down, else ''.
// Per phone: max 6 submissions per hour. Overall: max 20 per 10 minutes.
function _applyRateLimit_(rawPhone) {
  try {
    var cache = CacheService.getScriptCache();
    var ph = _normalizePhone_(rawPhone) || 'none';
    var k1 = 'APPLY_RL_P_' + ph, k2 = 'APPLY_RL_ALL';
    var n1 = parseInt(cache.get(k1) || '0', 10), n2 = parseInt(cache.get(k2) || '0', 10);
    if (n1 >= 6) return 'Too many attempts with this number. Please try again in an hour or contact us on WhatsApp.';
    if (n2 >= 20) return 'We are receiving many requests right now. Please try again in a few minutes.';
    cache.put(k1, String(n1 + 1), 3600);
    cache.put(k2, String(n2 + 1), 600);
  } catch (e) { /* cache failure must never block a real applicant */ }
  return '';
}


// ── uploadApplicationFiles ───────────────────────────────────────────────────
// Second POST from the marketing site after submitMemberApplication()
// returns an appId. Saves base64 profile photo / Ghana Card image to
// Drive, writes thumbnail URLs to columns W/X.
//
// Split from the main submission since combined text+images could exceed
// fetch limits on slow connections, and an image failure shouldn't block
// the application text from being recorded.

function uploadApplicationFiles_(data) {
  try {
    var appId = String(data.appId || '').trim();
    if (!appId) return { success: false, error: 'App ID is required.' };

    // Verify one-time upload token — without it, a guessable appId alone
    // could overwrite any application's files.
    var providedToken = String(data.uploadToken || '').trim();
    var storedToken = '';
    try { storedToken = CacheService.getScriptCache().get('UPLOAD_TOKEN_' + appId) || ''; } catch (e) {}
    if (!storedToken || !providedToken || providedToken !== storedToken) {
      return { success: false, error: 'Upload session expired or invalid. Please resubmit your application.' };
    }

    var ss        = SpreadsheetApp.getActiveSpreadsheet();
    var appsSheet = ss.getSheetByName('APPLICATIONS');
    if (!appsSheet) return { success: false, error: 'APPLICATIONS sheet not found.' };

    // Find the application row
    var appsData = appsSheet.getDataRange().getValues();
    var appRowIndex = -1;
    for (var i = 1; i < appsData.length; i++) {
      if (String(appsData[i][0]).trim() === appId) { appRowIndex = i + 1; break; }
    }
    if (appRowIndex === -1) return { success: false, error: 'Application ' + appId + ' not found.' };

    // ── Get or create the Drive folder for this application ──
    var docsFolderId = PropertiesService.getScriptProperties().getProperty('DOCS_FOLDER_ID');
    if (!docsFolderId) {
      return { success: false, error: 'Documents folder is not configured. Run setupDocumentsFolder() once.' };
    }
    // Per-application subfolders live under "Applications", alongside
    // Member Photos/ and Backups/ from the Admin project. The folder ID is cached
    // so each upload skips a slow Drive search.
    var appsFolder = null, cache = CacheService.getScriptCache();
    var cachedAppsId = cache.get('APPS_FOLDER_ID');
    if (cachedAppsId) { try { appsFolder = DriveApp.getFolderById(cachedAppsId); } catch (e) { appsFolder = null; } }
    if (!appsFolder) {
      var rootFolder = DriveApp.getFolderById(docsFolderId);
      var appsFolderIter = rootFolder.getFoldersByName('Applications');
      appsFolder = appsFolderIter.hasNext() ? appsFolderIter.next() : rootFolder.createFolder('Applications');
      cache.put('APPS_FOLDER_ID', appsFolder.getId(), 21600);
    }

    var memberFolderName = appId;
    var memberFolderIter = appsFolder.getFoldersByName(memberFolderName);
    var memberFolder     = memberFolderIter.hasNext()
      ? memberFolderIter.next()
      : appsFolder.createFolder(memberFolderName);

    var profilePhotoUrl  = '';
    var errors           = [];

    // ── Save profile photo ──
    if (data.profilePhotoBase64 && data.profilePhotoMime) {
      try {
        // Accept only a real JPEG, PNG or WebP image under 5 MB: the file is
        // shared by link, so it must not be able to carry anything else.
        var photoBytes = Utilities.base64Decode(data.profilePhotoBase64);
        var b = function(i) { return photoBytes[i] & 0xff; };
        var kind = (b(0) === 0xFF && b(1) === 0xD8) ? 'image/jpeg'
                 : (b(0) === 0x89 && b(1) === 0x50 && b(2) === 0x4E && b(3) === 0x47) ? 'image/png'
                 : (b(0) === 0x52 && b(1) === 0x49 && b(8) === 0x57 && b(9) === 0x45) ? 'image/webp' : '';
        if (!kind) throw new Error('Upload a JPG, PNG or WebP photo.');
        if (photoBytes.length > 5 * 1024 * 1024) throw new Error('The photo is larger than 5 MB.');
        var photoBlob = Utilities.newBlob(photoBytes, kind, appId + '_profile');
        // Trash any existing file with the same name (re-upload case)
        var existingPhoto = memberFolder.getFilesByName(appId + '_profile');
        while (existingPhoto.hasNext()) { existingPhoto.next().setTrashed(true); }

        var photoFile = memberFolder.createFile(photoBlob);
        photoFile.setName(appId + '_profile');
        photoFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        profilePhotoUrl = 'https://drive.google.com/thumbnail?id=' + photoFile.getId() + '&sz=w300';
        appsSheet.getRange(appRowIndex, 23).setValue(profilePhotoUrl); // col W
      } catch (photoErr) {
        errors.push('Profile photo: ' + photoErr.message);
        Logger.log('uploadApplicationFiles — profile photo error: ' + photoErr.message);
      }
    }


    // Single-use — prevent replay once the upload has succeeded.
    try { CacheService.getScriptCache().remove('UPLOAD_TOKEN_' + appId); } catch (e) {}

    return {
      success:         true,
      profilePhotoUrl: profilePhotoUrl,
      warnings:        errors.length > 0 ? errors : null
    };

  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── Re-fetch fresh member data from sheet ────────────────────────────────────

function getMemberProfile(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('MEMBERS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[0]).trim() === memberId) {
        return {
          success: true,
          member: {
            memberId:           row[0],
            name:               row[1],
            phone:              row[2],
            whatsapp:           row[3],
            email:              row[4],
            joinDate:           _formatDate_(row[5]),
            totalContributions: parseFloat(row[6]) || 0,
            loanBalance:        parseFloat(row[7]) || 0,
            status:             row[8],
            monthlyTarget:      parseFloat(row[9]) || 0,
            photoUrl:           row[10] || ''
          }
        };
      }
    }
    return { success: false, error: 'Member not found.' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── Member personal details (editable profile) ───────────────────────────────
// Extra personal details live in a MEMBER_PROFILES sheet (created on first use),
// one row per member, so the MEMBERS column layout used by both projects is not
// touched. Name, email and (Ghana Card) ID number are also written back to MEMBERS
// so the admin side stays in sync. Existing details are prefilled from
// MEMBER_PROFILES first, then the member's original APPLICATIONS row, then MEMBERS.
//
// MEMBER_PROFILES columns: A Member ID, B First Name, C Other Name(s), D Last Name,
// E Date of Birth, F Gender, G Residential Address, H Region, I Nationality,
// J Occupation, K ID Type, L ID Number, M Next of Kin Name, N Next of Kin Relationship,
// O Next of Kin Phone, P Next of Kin Address, Q Last Updated

var _PROFILE_HEADERS = ['Member ID', 'First Name', 'Other Name(s)', 'Last Name', 'Date of Birth',
  'Gender', 'Residential Address', 'Region', 'Nationality', 'Occupation', 'ID Type', 'ID Number',
  'Next of Kin Name', 'Next of Kin Relationship', 'Next of Kin Phone', 'Next of Kin Address', 'Last Updated'];

function _profileSheet_(ss) {
  var sheet = ss.getSheetByName('MEMBER_PROFILES');
  if (!sheet) {
    sheet = ss.insertSheet('MEMBER_PROFILES');
    var hr = sheet.getRange(1, 1, 1, _PROFILE_HEADERS.length);
    hr.setValues([_PROFILE_HEADERS]);
    hr.setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    try { sheet.getRange(1, 1, sheet.getMaxRows(), _PROFILE_HEADERS.length).setNumberFormat('@'); } catch (e) {}
  }
  return sheet;
}

function _cleanText_(v, max) {
  return _safeCell_(String(v == null ? '' : v).replace(/[<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, max || 120));
}

// Text typed by the public must never become a live formula when an admin
// opens the sheet (=IMPORTXML(...) could leak data). A leading ' makes Sheets
// store it as plain text; numbers and dates pass through unchanged.
function _safeCell_(v) {
  if (typeof v !== 'string') return v;
  return /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
}

function _isoDate_(v) {
  if (!v) return '';
  var d = v instanceof Date ? v : new Date(v);
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function _splitName_(full) {
  var parts = String(full || '').trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return { first: '', other: '', last: '' };
  if (parts.length === 1) return { first: parts[0], other: '', last: '' };
  return { first: parts[0], other: parts.slice(1, -1).join(' '), last: parts[parts.length - 1] };
}

function getMemberPersonalDetails(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var mData = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    var mRow = null;
    for (var i = 1; i < mData.length; i++) {
      if (String(mData[i][0]).trim() === verifiedId) { mRow = mData[i]; break; }
    }
    if (!mRow) return { success: false, error: 'Member not found.' };

    var nm = _splitName_(mRow[1]);
    var d = {
      firstName: nm.first, otherNames: nm.other, lastName: nm.last,
      dob: '', gender: '', email: String(mRow[4] || ''), address: '', region: '', nationality: '',
      occupation: '', idType: '', idNumber: '', nokName: '', nokRelationship: '', nokPhone: '', nokAddress: ''
    };
    var ghanaCard = String(mRow[11] || '').trim();
    if (ghanaCard) { d.idType = 'Ghana Card'; d.idNumber = ghanaCard; }

    // Original application: DOB, gender, location, occupation, next of kin.
    var appSheet = ss.getSheetByName('APPLICATIONS');
    if (appSheet) {
      var a = appSheet.getDataRange().getValues();
      var phoneNorm = _normalizePhone_(String(mRow[2]));
      var found = null;
      for (var j = 1; j < a.length; j++) {
        if (String(a[j][10] || '').indexOf('Created as ' + verifiedId) === 0) { found = a[j]; break; }
      }
      if (!found) {
        for (var k = a.length - 1; k >= 1; k--) {
          if (String(a[k][7]) === 'Approved' && _normalizePhone_(String(a[k][3])) === phoneNorm) { found = a[k]; break; }
        }
      }
      if (found) {
        d.dob         = _isoDate_(found[11]);
        d.gender      = String(found[12] || '');
        d.address     = String(found[13] || '');
        d.occupation  = String(found[14] || '');
        d.nokName     = String(found[15] || '');
        d.nokPhone    = String(found[16] || '');
        if (!d.idNumber && found[6]) { d.idType = 'Ghana Card'; d.idNumber = String(found[6]); }
      }
    }

    // Saved profile wins over everything above.
    var pSheet = ss.getSheetByName('MEMBER_PROFILES');
    if (pSheet) {
      var p = pSheet.getDataRange().getValues();
      for (var r = 1; r < p.length; r++) {
        if (String(p[r][0]).trim() === verifiedId) {
          var row = p[r];
          d.firstName = String(row[1] || ''); d.otherNames = String(row[2] || ''); d.lastName = String(row[3] || '');
          d.dob = _isoDate_(row[4]); d.gender = String(row[5] || ''); d.address = String(row[6] || '');
          d.region = String(row[7] || ''); d.nationality = String(row[8] || ''); d.occupation = String(row[9] || '');
          d.idType = String(row[10] || ''); d.idNumber = String(row[11] || '');
          d.nokName = String(row[12] || ''); d.nokRelationship = String(row[13] || '');
          d.nokPhone = String(row[14] || ''); d.nokAddress = String(row[15] || '');
          break;
        }
      }
    }
    return { success: true, details: d, photoUrl: String(mRow[10] || '') };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

var _PROFILE_GENDERS = ['Male', 'Female'];
var _PROFILE_ID_TYPES = ['Ghana Card', 'Passport', "Driver's Licence", "Voter's ID", 'SSNIT Card'];
var _PROFILE_RELATIONSHIPS = ['Spouse', 'Parent', 'Child', 'Sibling', 'Other Relative', 'Friend', 'Guardian'];
var _PROFILE_REGIONS = ['Greater Accra', 'Ashanti', 'Central', 'Eastern', 'Western', 'Western North', 'Volta', 'Oti',
  'Northern', 'Savannah', 'North East', 'Upper East', 'Upper West', 'Bono', 'Bono East', 'Ahafo'];

function saveMemberPersonalDetails(sessionToken, memberId, d) {
  var lock = LockService.getScriptLock();
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    d = d || {};

    var first = _cleanText_(d.firstName, 60), other = _cleanText_(d.otherNames, 80), last = _cleanText_(d.lastName, 60);
    if (!first || !last) return { success: false, error: 'First name and last name are required.' };

    var email = _cleanText_(d.email, 120).toLowerCase();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return { success: false, error: 'Enter a valid email address.' };

    var dob = _cleanText_(d.dob, 10);
    if (dob) {
      var dobDate = new Date(dob + 'T00:00:00');
      var now = new Date();
      var age = (now - dobDate) / (365.25 * 86400000);
      if (isNaN(dobDate.getTime()) || age < 16 || age > 110) return { success: false, error: 'Check the date of birth.' };
    }

    var gender = _cleanText_(d.gender, 20);
    if (gender && _PROFILE_GENDERS.indexOf(gender) < 0) return { success: false, error: 'Choose a gender from the list.' };
    var region = _cleanText_(d.region, 40);
    if (region && _PROFILE_REGIONS.indexOf(region) < 0) return { success: false, error: 'Choose a region from the list.' };
    var idType = _cleanText_(d.idType, 40);
    if (idType && _PROFILE_ID_TYPES.indexOf(idType) < 0) return { success: false, error: 'Choose an ID type from the list.' };
    var rel = _cleanText_(d.nokRelationship, 40);
    if (rel && _PROFILE_RELATIONSHIPS.indexOf(rel) < 0) return { success: false, error: 'Choose a relationship from the list.' };

    var idNumber = _cleanText_(d.idNumber, 40).toUpperCase();
    if (idNumber && !idType) return { success: false, error: 'Choose the ID type for your ID number.' };
    if (idType === 'Ghana Card' && idNumber && !/^GHA-?\d{9}-?\d$/.test(idNumber)) {
      return { success: false, error: 'Ghana Card numbers look like GHA-123456789-0.' };
    }

    var nokPhone = _cleanText_(d.nokPhone, 20);
    if (nokPhone && !/^[+\d][\d\s-]{8,16}$/.test(nokPhone)) return { success: false, error: "Enter a valid phone number for your next of kin." };

    var rowVals = [
      verifiedId, first, other, last, dob, gender, _cleanText_(d.address, 200), region,
      _cleanText_(d.nationality, 60), _cleanText_(d.occupation, 80), idType, idNumber,
      _cleanText_(d.nokName, 100), rel, nokPhone, _cleanText_(d.nokAddress, 200),
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')
    ];

    lock.waitLock(15000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // Profile row (insert or replace)
    var pSheet = _profileSheet_(ss);
    var p = pSheet.getDataRange().getValues();
    var target = -1;
    for (var r = 1; r < p.length; r++) { if (String(p[r][0]).trim() === verifiedId) { target = r + 1; break; } }
    if (target < 0) target = pSheet.getLastRow() + 1;
    // Plain text where the sheet allows it, so phone and ID numbers keep leading zeros.
    // Columns turned into a Sheets "table" with a column type refuse number formats,
    // so that step is optional; the read-back check below protects the digits instead.
    var rowRange = pSheet.getRange(target, 1, 1, rowVals.length);
    try { rowRange.setNumberFormat('@'); } catch (fmtErr) { /* typed column: ignore */ }
    rowRange.setValues([rowVals]);
    [12, 15].forEach(function(col) {            // ID Number, Next of Kin Phone
      var want = rowVals[col - 1];
      if (!want) return;
      var cell = pSheet.getRange(target, col);
      if (typeof cell.getValue() !== 'string') cell.setValue("'" + want);
    });

    // Keep MEMBERS in sync (name, email, Ghana Card number)
    var mSheet = ss.getSheetByName('MEMBERS');
    var m = mSheet.getDataRange().getValues();
    var fullName = [first, other, last].filter(Boolean).join(' ');
    var oldName = '', oldEmail = '';
    for (var i = 1; i < m.length; i++) {
      if (String(m[i][0]).trim() === verifiedId) {
        oldName = String(m[i][1]); oldEmail = String(m[i][4]);
        mSheet.getRange(i + 1, 2).setValue(fullName);
        mSheet.getRange(i + 1, 5).setValue(email);
        if (idType === 'Ghana Card' && idNumber) mSheet.getRange(i + 1, 12).setValue(idNumber);
        break;
      }
    }
    SpreadsheetApp.flush();

    var changes = [];
    if (oldName && oldName !== fullName) changes.push('name');
    if (oldEmail && oldEmail.toLowerCase() !== email) changes.push('email');
    _logMemberAction_(verifiedId, fullName, 'Profile Updated', changes.length ? 'Changed: ' + changes.join(', ') : 'Details saved');

    return { success: true, name: fullName, email: email };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// Member changes their own profile picture. The browser shrinks the photo first
// (about 400px square JPEG), so the upload stays small even on slow connections.
function updateMemberPhoto(sessionToken, memberId, base64, mime) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    if (!base64 || ['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) < 0) {
      return { success: false, error: 'Please choose a JPG or PNG photo.' };
    }
    if (String(base64).length > 1500000) return { success: false, error: 'That photo is too large. Try a smaller one.' };

    // Same folder the admin dashboard uses: <root>/Member Photos, file "<memberId>_photo".
    var props = PropertiesService.getScriptProperties();
    var rootId = props.getProperty('DOCS_FOLDER_ID') || props.getProperty('ROOT_FOLDER_ID');
    if (!rootId) return { success: false, error: 'Photo storage is not set up yet. Please contact the admin.' };
    var root = DriveApp.getFolderById(rootId);
    var it = root.getFoldersByName('Member Photos');
    var folder = it.hasNext() ? it.next() : root.createFolder('Member Photos');

    var old = folder.getFilesByName(verifiedId + '_photo');
    while (old.hasNext()) old.next().setTrashed(true);

    var blob = Utilities.newBlob(Utilities.base64Decode(base64), mime, verifiedId + '_photo');
    var file = folder.createFile(blob);
    file.setName(verifiedId + '_photo');
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var url = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w300';

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var mSheet = ss.getSheetByName('MEMBERS');
    var m = mSheet.getDataRange().getValues();
    var name = '';
    for (var i = 1; i < m.length; i++) {
      if (String(m[i][0]).trim() === verifiedId) { name = m[i][1]; mSheet.getRange(i + 1, 11).setValue(url); break; }
    }
    _logMemberAction_(verifiedId, name, 'Profile Photo Updated', '');
    return { success: true, photoUrl: url };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── Auth: Login lockout ──────────────────────────────────────────────────────
// Previously the only failed-attempt counter was client-side JS, reset by
// reloading the page — no real protection against brute-forcing a phone
// number against a guessable, sequential Member ID.
//
// Keyed by Member ID specifically (not ID+phone, not globally): keeps
// repeated wrong guesses against the same member accumulating toward
// their lockout, without letting a brute-forcer rotate IDs to dodge it or
// locking out unrelated members.
//
// State lives in a LOGIN_LOCKOUTS sheet, not CacheService — the Admin
// Dashboard is a separate Apps Script project, and the spreadsheet is the
// only resource both share, which is what lets an admin clear a lockout.

var _MAX_LOGIN_ATTEMPTS = 5;

// ── Member PINs ──────────────────────────────────────────────────────────────
// The Member ID (e.g. SUN-123456) is the permanent key every sheet uses, so it never
// changes. A member can set their own PIN on top of it. Until they do, the Member ID
// is accepted as the login credential; once a PIN is set, ONLY the PIN works.
// MEMBER_PINS columns: A Member ID, B Salt, C Hash (SHA-256 of salt:PIN), D Updated At.
function _pinSheet_(ss, create) {
  var sh = ss.getSheetByName('MEMBER_PINS');
  if (!sh && create) {
    sh = ss.insertSheet('MEMBER_PINS');
    sh.getRange(1, 1, 1, 4).setValues([['Member ID', 'Salt', 'Hash', 'Updated At']]).setFontWeight('bold');
    try { sh.getRange('B:C').setNumberFormat('@'); } catch (fmtErr) {}
    sh.setFrozenRows(1);
  }
  return sh;
}
function _hashPin_(salt, pin) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin, Utilities.Charset.UTF_8);
  return bytes.map(function(b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
// Stretched hash, stored as "v2$<hex>". 4-character PINs are few enough that
// one SHA-256 round falls to an offline guess in seconds if the sheet leaks;
// 1,500 rounds make each guess that much slower. Old single-round hashes
// still verify and are upgraded on the member's next successful sign-in.
var _PIN_ROUNDS = 1500;
function _hashPinV2_(salt, pin) {
  var h = _hashPin_(salt, pin);
  for (var i = 0; i < _PIN_ROUNDS; i++) h = _hashPin_(salt, h);
  return 'v2$' + h;
}
function _pinHashMatches_(salt, pin, stored) {
  stored = String(stored || '');
  if (stored.indexOf('v2$') === 0) return _hashPinV2_(salt, pin) === stored;
  return _hashPin_(salt, pin) === stored;
}
function _normalizeCredential_(c) { return String(c || '').trim().toUpperCase(); }
function _getPinRecord_(ss, memberId) {
  var sh = _pinSheet_(ss, false);
  if (!sh || sh.getLastRow() < 2) return null;
  var id = String(memberId).trim().toUpperCase();
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toUpperCase() === id) return { row: i + 2, salt: String(rows[i][1]), hash: String(rows[i][2]) };
  }
  return null;
}
// True when `cred` is this member's current credential (their PIN, or their Member ID if no PIN is set).
function _credentialOk_(ss, memberId, cred) {
  cred = _normalizeCredential_(cred);
  if (!cred) return false;
  var rec = _getPinRecord_(ss, memberId);
  if (rec) {
    if (!_pinHashMatches_(rec.salt, cred, rec.hash)) return false;
    if (rec.hash.indexOf('v2$') !== 0) {
      try { _pinSheet_(ss, false).getRange(rec.row, 3).setValue(_hashPinV2_(rec.salt, cred)); } catch (e) {}
    }
    return true;
  }
  return cred === String(memberId).trim().toUpperCase();
}
function _validatePin_(pin, memberId) {
  pin = _normalizeCredential_(pin);
  if (!/^[A-Z0-9]{4}$/.test(pin)) return 'Use exactly 4 letters or numbers, with no spaces or symbols.';
  if (pin === String(memberId).trim().toUpperCase().replace(/[^A-Z0-9]/g, '')) return 'Choose a PIN different from your Member ID.';
  if (/^(.)\1+$/.test(pin)) return 'That PIN is too easy to guess. Avoid repeating one character.';
  if ('0123456789012345678909876543210987654321'.indexOf(pin) >= 0) return 'That PIN is too easy to guess. Avoid number sequences like 1234.';
  return '';
}
// Minutes left on a member's lockout (0 if not locked).
function _lockMinutes_(ss, memberId) {
  var lockSheet = ss.getSheetByName('LOGIN_LOCKOUTS');
  if (!lockSheet) return 0;
  var lockData = lockSheet.getDataRange().getValues();
  var idUpper = String(memberId).trim().toUpperCase();
  for (var li = 1; li < lockData.length; li++) {
    if (String(lockData[li][0]).trim().toUpperCase() === idUpper) {
      var lockedUntil = lockData[li][2] ? new Date(lockData[li][2]) : null;
      if (lockedUntil && Date.now() < lockedUntil.getTime()) return Math.ceil((lockedUntil.getTime() - Date.now()) / 60000);
      return 0;
    }
  }
  return 0;
}
function _lockMsg_(mins) {
  return 'Too many failed attempts. This account is locked for ' + mins + ' more minute' + (mins > 1 ? 's' : '') + '.';
}

// Shared by PIN login and quick (fingerprint) login.
function _loginSuccess_(ss, row) {
  var memberId = String(row[0]).trim();
  if (row[8] !== 'Active') return { success: false, error: 'Your account is not active. Please contact the admin.' };
  _clearMemberLockout_(ss, memberId);
  var sessionToken, needsPin = !_getPinRecord_(ss, memberId);
  try { sessionToken = _createMemberSession_(memberId, needsPin); }
  catch (sessErr) { return { success: false, error: sessErr.message }; }
  _logMemberAction_(memberId, row[1], 'Login', '');
  return {
    success:      true,
    sessionToken: sessionToken,
    pinIsDefault: needsPin,
    member: {
      memberId:           row[0],
      name:               row[1],
      phone:              row[2],
      whatsapp:           row[3],
      email:              row[4],
      joinDate:           _formatDate_(row[5]),
      totalContributions: parseFloat(row[6]) || 0,
      loanBalance:        parseFloat(row[7]) || 0,
      status:             row[8],
      monthlyTarget:      parseFloat(row[9]) || 0,
      photoUrl:           row[10] || ''
    }
  };
}

// ── Quick sign-in (fingerprint / Face ID) ───────────────────────────────────
// The phone keeps a random device token, never the Member ID or PIN. The server keeps
// only its hash (MEMBER_DEVICES: A Member ID, B Token Hash, C Created). Changing the PIN
// or an admin PIN reset revokes every device token for that member.
function _tokenHash_(t) { return _hashPin_('device', String(t)); }
function _deviceSheet_(ss, create) {
  var sh = ss.getSheetByName('MEMBER_DEVICES');
  if (!sh && create) {
    sh = ss.insertSheet('MEMBER_DEVICES');
    sh.getRange(1, 1, 1, 3).setValues([['Member ID', 'Token Hash', 'Created']]).setFontWeight('bold');
    try { sh.getRange('B:B').setNumberFormat('@'); } catch (fmtErr) {}
    sh.setFrozenRows(1);
  }
  return sh;
}
function _revokeDeviceTokens_(ss, memberId) {
  var sh = _deviceSheet_(ss, false);
  if (!sh || sh.getLastRow() < 2) return;
  var id = String(memberId).trim().toUpperCase();
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = rows.length - 1; i >= 0; i--) if (String(rows[i][0]).trim().toUpperCase() === id) sh.deleteRow(i + 2);
}
function createDeviceLogin(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    return _withLock_(function() {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sh = _deviceSheet_(ss, true);
      var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
      // keep at most 5 devices per member (oldest dropped)
      var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
      var mine = [];
      rows.forEach(function(r, i) { if (String(r[0]).trim() === verifiedId) mine.push(i + 2); });
      while (mine.length >= 5) { sh.deleteRow(mine.shift()); mine = mine.map(function(x) { return x - 1; }); }
      // appendRow is the only write: typed table columns refuse any follow-up format or value write on the row.
      sh.appendRow([verifiedId, _tokenHash_(token), new Date()]);
      return { success: true, token: token };
    });
  } catch (err) { return { success: false, error: err.message }; }
}
function memberLoginWithDevice(token, phone) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var normalizedInput = _normalizePhone_(phone);
    var generic = 'Quick sign-in is no longer valid on this phone. Sign in with your PIN, then turn it on again in Settings.';
    token = String(token || '');
    if (token.length < 32 || !normalizedInput) return { success: false, error: generic, resetDevice: true };
    var sh = _deviceSheet_(ss, false);
    if (!sh || sh.getLastRow() < 2) return { success: false, error: generic, resetDevice: true };
    var hash = _tokenHash_(token);
    var devs = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    var data = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (_normalizePhone_(String(data[i][2])) !== normalizedInput) continue;
      var id = String(data[i][0]).trim();
      var mins = _lockMinutes_(ss, id);
      if (mins) return { success: false, locked: true, error: _lockMsg_(mins) };
      for (var d = 0; d < devs.length; d++) {
        if (String(devs[d][0]).trim() === id && String(devs[d][1]) === hash) return _loginSuccess_(ss, data[i]);
      }
    }
    return { success: false, error: generic, resetDevice: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// `credential` is the member's PIN, or their Member ID until they set one.
// The member is found by phone number; failed attempts count toward that member's lockout.
function memberLogin(credential, phone) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var cred = _normalizeCredential_(credential);
    var normalizedInput = _normalizePhone_(phone);
    var generic = 'Incorrect Member ID/PIN or phone number. Please try again.';
    if (!cred || !normalizedInput) return { success: false, error: generic };

    var data = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    var candidates = [];
    for (var i = 1; i < data.length; i++) {
      if (_normalizePhone_(String(data[i][2])) === normalizedInput) candidates.push(data[i]);
    }
    if (!candidates.length) return { success: false, error: generic };

    var maxLock = 0, open = [];
    candidates.forEach(function(r) {
      var m = _lockMinutes_(ss, r[0]);
      if (m > maxLock) maxLock = m;
      if (!m) open.push(r);
    });
    if (!open.length) return { success: false, locked: true, error: _lockMsg_(maxLock) };

    for (var k = 0; k < open.length; k++) {
      var row = open[k], memberId = String(row[0]).trim();
      if (!_credentialOk_(ss, memberId, cred)) continue;
      return _loginSuccess_(ss, row);
    }
    open.forEach(function(r) {
      _recordMemberLoginFailure_(ss, r[0]);
      _logMemberAction_(String(r[0]).trim(), r[1], 'Login Failed', 'Incorrect Member ID/PIN');
    });
    return { success: false, error: generic };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// Sets or changes the member's own PIN. Needs a live session. If a PIN is already set,
// the current PIN must be supplied too (wrong guesses count toward the lockout).
function setMemberPin(sessionToken, memberId, newPin, currentPin) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken, true);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var problem = _validatePin_(newPin, verifiedId);
    if (problem) return { success: false, error: problem };
    return _withLock_(function() {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var rec = _getPinRecord_(ss, verifiedId);
      var newNorm = _normalizeCredential_(newPin);
      if (rec) {
        var mins = _lockMinutes_(ss, verifiedId);
        if (mins) return { success: false, locked: true, error: _lockMsg_(mins) };
        if (!_credentialOk_(ss, verifiedId, currentPin)) {
          _recordMemberLoginFailure_(ss, verifiedId);
          return { success: false, error: 'Your current PIN is not correct.' };
        }
        if (_pinHashMatches_(rec.salt, newNorm, rec.hash)) return { success: false, error: 'Choose a PIN different from your current one.' };
      }
      var salt = Utilities.getUuid();
      var hash = _hashPinV2_(salt, newNorm);
      var sh = _pinSheet_(ss, true);
      if (rec) sh.getRange(rec.row, 1, 1, 4).setValues([[verifiedId, salt, hash, new Date()]]);
      else { sh.appendRow([verifiedId, salt, hash, new Date()]); }
      _clearMemberLockout_(ss, verifiedId);
      _revokeDeviceTokens_(ss, verifiedId);
      // The PIN is set, so this session is now a full one.
      try {
        var sp = _memberSessionProps_(), sk = 'MEMBER_SESSION_' + sessionToken, sraw = sp.getProperty(sk);
        if (sraw) { var so = JSON.parse(sraw); delete so.pinSetup; sp.setProperty(sk, JSON.stringify(so)); }
      } catch (e) {}
      var nm = '';
      try { var md = ss.getSheetByName('MEMBERS').getDataRange().getValues(); for (var i = 1; i < md.length; i++) if (String(md[i][0]).trim() === verifiedId) { nm = md[i][1]; break; } } catch (e) {}
      _logMemberAction_(verifiedId, nm, rec ? 'PIN Changed' : 'PIN Set', '');
      return { success: true };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Sessions: PropertiesService, not CacheService ────────────────────────────
// CacheService.put() can silently fail to persist without throwing — the
// exact bug that made admin logins fail with a false "session expired"
// immediately after a "successful" PIN entry (fixed by moving admin
// sessions to PropertiesService). Member login had the identical shape.
// Properties are strongly consistent and have no built-in TTL, so expiry
// is tracked manually via an `exp` timestamp on each stored session.
var _MEMBER_SESSION_TTL_SECONDS = 7200; // 2 hours, unchanged

function _memberSessionProps_() { return PropertiesService.getScriptProperties(); }

// pinSetup: the member signed in with their Member ID and has no PIN yet.
// Such a session can only set a PIN (or sign out) until they do.
function _createMemberSession_(memberId, pinSetup) {
  var token = Utilities.getUuid();
  var key = 'MEMBER_SESSION_' + token;
  var props = _memberSessionProps_();
  var data = { memberId: memberId, exp: Date.now() + (_MEMBER_SESSION_TTL_SECONDS * 1000) };
  if (pinSetup) data.pinSetup = true;
  var payload = JSON.stringify(data);
  props.setProperty(key, payload);
  // Read-back guard — some failure modes don't throw on setProperty() but
  // also don't persist the value.
  if (props.getProperty(key) !== payload) {
    throw new Error('Could not start a session (storage unavailable). Please try again in a moment.');
  }
  _cleanupExpiredMemberSessions_(props);
  return token;
}

// PropertiesService has no auto-expiry, so stale sessions would otherwise
// accumulate forever. Runs opportunistically on every new login rather than
// on a timer.
function _cleanupExpiredMemberSessions_(props) {
  try {
    var all = props.getProperties();
    var now = Date.now();
    for (var key in all) {
      if (key.indexOf('MEMBER_SESSION_') !== 0) continue;
      try {
        var s = JSON.parse(all[key]);
        if (!s.exp || now > s.exp) props.deleteProperty(key);
      } catch (e) { props.deleteProperty(key); }
    }
  } catch (e) { Logger.log('_cleanupExpiredMemberSessions: ' + e.message); }
}

function _verifyMemberSession_(sessionToken, allowPinSetup) {
  if (!sessionToken) return null;
  try {
    var key = 'MEMBER_SESSION_' + sessionToken;
    var props = _memberSessionProps_();
    var raw = props.getProperty(key);
    if (!raw) return null;
    var session;
    try { session = JSON.parse(raw); } catch (e) { return null; }
    if (!session || typeof session !== 'object' || !session.memberId) return null;
    if (session.exp && Date.now() > session.exp) { props.deleteProperty(key); return null; }
    if (session.pinSetup && !allowPinSetup) return null; // must set a PIN first
    // Sliding expiry — an active member's session stays alive.
    session.exp = Date.now() + (_MEMBER_SESSION_TTL_SECONDS * 1000);
    props.setProperty(key, JSON.stringify(session));
    return session.memberId;
  } catch (e) { return null; }
}

function endMemberSession(sessionToken) {
  try {
    if (sessionToken) {
      var props = _memberSessionProps_();
      var key = 'MEMBER_SESSION_' + sessionToken;
      var raw = props.getProperty(key);
      if (raw) {
        try {
          var session = JSON.parse(raw);
          if (session && session.memberId) _logMemberAction_(session.memberId, '', 'Logout', '');
        } catch (e) {}
      }
      props.deleteProperty(key);
    }
    return { success: true };
  } catch (e) { return { success: true }; }
}

function _recordMemberLoginFailure_(ss, memberId) {
  try {
    var sheet  = ss.getSheetByName('LOGIN_LOCKOUTS');
    if (!sheet) return;
    var id     = String(memberId).trim().toUpperCase();
    var data   = sheet.getDataRange().getValues();
    var now    = new Date();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === id) {
        var attempts = (parseInt(data[i][1], 10) || 0) + 1;
        sheet.getRange(i + 1, 2).setValue(attempts);
        sheet.getRange(i + 1, 4).setValue(now);
        if (attempts >= _MAX_LOGIN_ATTEMPTS) {
          var lockUntil = new Date(now.getTime() + 30 * 60 * 1000); // 30-min lockout
          sheet.getRange(i + 1, 3).setValue(lockUntil);
        }
        return;
      }
    }
    // First failure — create the row
    sheet.appendRow([id, 1, '', now]);
  } catch (e) { Logger.log('_recordMemberLoginFailure error: ' + e.message); }
}

function _clearMemberLockout_(ss, memberId) {
  try {
    var sheet = ss.getSheetByName('LOGIN_LOCKOUTS');
    if (!sheet) return;
    var id    = String(memberId).trim().toUpperCase();
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === id) {
        sheet.getRange(i + 1, 2).setValue(0);
        sheet.getRange(i + 1, 3).setValue('');
        return;
      }
    }
  } catch (e) { Logger.log('_clearMemberLockout error: ' + e.message); }
}


// ── Session-gated member data functions ──────────────────────────────────────

function getMemberContributions(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('CONTRIBUTIONS');
    var data  = sheet.getDataRange().getValues();
    var rows  = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[8] === true || row[8] === 'TRUE') continue;
      rows.push({
        contributionId: row[0],
        date:           _formatDate_(row[1]),
        amount:         parseFloat(row[4]) || 0,
        paymentMethod:  row[5],
        notes:          row[6]
      });
    }
    rows.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    return { success: true, contributions: rows };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMemberLoanData(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss         = SpreadsheetApp.getActiveSpreadsheet();
    var loansSheet = ss.getSheetByName('LOANS');
    var repSheet   = ss.getSheetByName('REPAYMENTS');
    var loanData   = loansSheet.getDataRange().getValues();
    var repData    = repSheet.getDataRange().getValues();
    // Recurring default interest (separate from the loan's own balance --
    // see AdminPortal.gs applyLoanDefaultInterest) is looked up per loan so
    // an overdue loan's card can show it alongside the balance.
    var diSheet = ss.getSheetByName('LOAN_DEFAULT_INTEREST');
    var diData  = diSheet ? diSheet.getDataRange().getValues() : [];
    function defaultInterestFor(loanId) {
      var total = 0;
      for (var d = 1; d < diData.length; d++) {
        if (String(diData[d][2]) !== String(loanId)) continue;
        if (diData[d][10] === 'Paid' || diData[d][10] === 'Voided') continue;
        total += parseFloat(diData[d][9]) || 0;
      }
      return Math.round(total * 100) / 100;
    }
    // Unpaid one-time "Loan Default" penalty per loan (matched by its notes
    // text, same convention as the admin overdue job) so the Loans tab can show
    // one honest "total you owe" figure.
    var penSheetL = ss.getSheetByName('PENALTIES');
    var penDataL  = penSheetL ? penSheetL.getDataRange().getValues() : [];
    function unpaidPenaltyFor(loanId) {
      var t = 0;
      for (var p = 1; p < penDataL.length; p++) {
        if (penDataL[p][4] === 'Loan Default' && penDataL[p][6] === 'Unpaid' &&
            String(penDataL[p][7]) === ('Auto-applied: Loan ' + loanId + ' overdue')) t += parseFloat(penDataL[p][5]) || 0;
      }
      return Math.round(t * 100) / 100;
    }
    var loans      = [];
    for (var i = 1; i < loanData.length; i++) {
      var row = loanData[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[11] === 'Voided') continue;
      loans.push({
        loanId:        row[0],
        dateIssued:    _formatDate_(row[1]),
        principal:     parseFloat(row[4]) || 0,
        interestRate:  parseFloat(row[5]) || 0,
        interestAmount:parseFloat(row[6]) || 0,
        totalRepayable:parseFloat(row[7]) || 0,
        amountRepaid:  parseFloat(row[8]) || 0,
        balance:       parseFloat(row[9]) || 0,
        dueDate:       _formatDate_(row[10]),
        status:        row[11],
        repaymentMethod: row[17] || 'One-Time',
        tenureMonths:  row[18] ? parseInt(row[18], 10) : 0,
        defaultInterest: defaultInterestFor(row[0]),
        defaultPenalty:  unpaidPenaltyFor(row[0])
      });
    }
    var repayments = [];
    for (var j = 1; j < repData.length; j++) {
      var rRow = repData[j];
      if (String(rRow[3]).trim() !== memberId) continue;
      if (rRow[8] === true || rRow[8] === 'TRUE') continue;
      repayments.push({
        repaymentId:   rRow[0],
        date:          _formatDate_(rRow[1]),
        loanId:        rRow[2],
        amountPaid:    parseFloat(rRow[5]) || 0,
        paymentMethod: rRow[6],
        notes:         rRow[7]
      });
    }
    repayments.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    var appSheet = ss.getSheetByName('LOAN APPLICATIONS');
    var appData  = appSheet ? appSheet.getDataRange().getValues().slice(1) : [];
    var applications = [];
    for (var k = 0; k < appData.length; k++) {
      var ar = appData[k];
      if (String(ar[2]).trim() !== memberId) continue;
      var dis = null;
      if (ar[10]) { try { dis = JSON.parse(ar[10]); } catch(e) {} }
      applications.push({
        appId:         ar[0],
        dateApplied:   _formatDate_(ar[1]),
        amount:        parseFloat(ar[4]) || 0,
        repaymentDate: _formatDate_(ar[5]),
        reason:        ar[6],
        status:        ar[7],
        disbursement:  dis,
        repaymentMethod: ar[11] || 'One-Time',
        tenureMonths:  ar[12] ? parseInt(ar[12], 10) : 0,
        reviewNote:    ar[14] || ''
      });
    }
    applications.reverse();
    return { success: true, loans: loans, repayments: repayments, applications: applications };
  } catch (err) { return { success: false, error: err.message }; }
}

function submitLoanApplication() { return _locked_(_submitLoanApplication_unlocked_, arguments); }
function _submitLoanApplication_unlocked_(sessionToken, memberId, formData) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss       = SpreadsheetApp.getActiveSpreadsheet();
    var sheet    = ss.getSheetByName('LOAN APPLICATIONS');
    var members  = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    var memberRow = null;
    for (var m = 1; m < members.length; m++) {
      if (members[m][0] === memberId) { memberRow = members[m]; break; }
    }
    if (!memberRow) return { success: false, error: 'Member not found.' };
    // Block if member has an active, partial or overdue loan
    var loansSheet = ss.getSheetByName('LOANS');
    var loansData  = loansSheet ? loansSheet.getDataRange().getValues() : [];
    for (var li = 1; li < loansData.length; li++) {
      if (String(loansData[li][2]).trim() === memberId) {
        var loanStatus = String(loansData[li][11] || '');
        if (loanStatus === 'Active' || loanStatus === 'Partial' || loanStatus === 'Overdue') {
          return { success: false, error: 'You have an outstanding loan (' + loansData[li][0] +
            ') with a balance of GHS ' + (parseFloat(loansData[li][9]) || 0).toFixed(2) +
            '. Please clear your current loan before applying for a new one.' };
        }
      }
    }

    // Block if member already has a pending application
    var existing = sheet.getDataRange().getValues();
    for (var i = 1; i < existing.length; i++) {
      if (existing[i][2] === memberId && existing[i][7] === 'Pending') {
        return { success: false, error: 'You already have a pending loan application. Please wait for it to be reviewed before applying again.' };
      }
    }

    // Repayment method + November loan-cycle validation — server-side,
    // never trusts the client-side selectors.
    var constraints = _loanCycleConstraints_();
    if (constraints.blocked) {
      return { success: false, error: 'Loan applications are closed for this cycle — all loans must be fully ' +
        'repaid by November ' + constraints.year + '. Applications reopen in January.' };
    }
    var method = (formData.repaymentMethod === 'Monthly Split') ? 'Monthly Split' : 'One-Time';
    var tenureMonths = 0, scheduleJson = '', repaymentDate = formData.repaymentDate;
    var principal = parseFloat(formData.amount) || 0;

    if (method === 'Monthly Split') {
      if (constraints.oneTimeOnly) {
        return { success: false, error: 'Monthly Split Payment is not available for applications made in November — ' +
          'only One-Time Payment is available this month.' };
      }
      tenureMonths = parseInt(formData.tenureMonths, 10) || 0;
      if (tenureMonths < 1 || tenureMonths > constraints.maxTenure) {
        return { success: false, error: 'For an application made this month, the repayment period must be between ' +
          '1 and ' + constraints.maxTenure + ' month(s) so the loan is fully repaid by November ' + constraints.year + '.' };
      }
      var built = _buildRepaymentSchedule_(principal, tenureMonths, new Date());
      scheduleJson = JSON.stringify(built);
      repaymentDate = built.schedule[built.schedule.length - 1].dueDate; // final installment due date
    } else {
      // One-Time: the member-picked due date still can't fall after the
      // November cutoff — the whole group's loan cycle closes then.
      var oneTimeDue = new Date(formData.repaymentDate);
      if (isNaN(oneTimeDue.getTime())) return { success: false, error: 'Please choose a valid repayment date.' };
      if (oneTimeDue.getTime() > constraints.novemberCutoff.getTime()) {
        return { success: false, error: 'Repayment date can\'t be later than ' + _formatDate_(constraints.novemberCutoff) +
          ' — all loans must be fully repaid by November ' + constraints.year + '.' };
      }
    }

    var appId = _autoGenerateId_(sheet, 'LAN-', 1);
    var now   = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var disbursementJson = formData.disbursement ? JSON.stringify(formData.disbursement) : '';
    sheet.appendRow([appId, now, memberId, memberRow[1],
      principal, repaymentDate, _safeCell_(String(formData.reason || '')), 'Pending', '', '', disbursementJson,
      method, tenureMonths || '', scheduleJson]);
    try {
      if (memberRow[1] && appId && formData.amount) {
        sendLoanApplicationAdminEmail_({
          adminEmail:    ADMIN_EMAIL,
          memberId:      memberId,
          applicantName: memberRow[1],
          appId:         appId,
          amount:        formData.amount,
          repaymentDate: repaymentDate,
          reason:        formData.reason,
          dateApplied:   now
        });
      }
    } catch (e) { Logger.log('Loan app admin email error: ' + e.message); }
    _logMemberAction_(memberId, memberRow[1], 'Loan Application Submitted', appId + ' — GHS ' + principal.toFixed(2));
    return { success: true, appId: appId };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Repayment method / November loan-cycle rules ─────────────────────────────
// All loans must be fully repaid by November of the current year. Monthly
// Split's max tenure is whatever whole months remain until November
// (capped at 5). November itself: One-Time only. December: cycle closed.
function _loanCycleConstraints_() {
  var today = new Date();
  var year  = today.getFullYear();
  var month = today.getMonth(); // 0=Jan ... 10=Nov, 11=Dec
  var novemberCutoff = new Date(year, 10, 30); // Nov 30, this year
  if (month === 11) { // December — cycle closed
    return { blocked: true, oneTimeOnly: true, maxTenure: 0, year: year, novemberCutoff: novemberCutoff };
  }
  var monthsToNov = 10 - month; // Nov=10 zero-indexed
  var maxTenure = Math.max(0, Math.min(5, monthsToNov));
  return {
    blocked: false,
    oneTimeOnly: month === 10, // applying in November itself
    maxTenure: maxTenure,
    year: year,
    novemberCutoff: novemberCutoff
  };
}

// Client-facing wrapper — the member portal calls this to know which
// repayment options to show before the member picks anything.
function getLoanApplicationConstraints(sessionToken) {
  var verifiedId = _verifyMemberSession_(sessionToken);
  if (!verifiedId) return { success: false, sessionExpired: true };
  var c = _loanCycleConstraints_();
  return { success: true, blocked: c.blocked, oneTimeOnly: c.oneTimeOnly,
    maxTenure: c.maxTenure, year: c.year, novemberCutoff: _formatDate_(c.novemberCutoff) };
}

// "Generate Payment Schedule" — recomputed fresh each time, nothing
// written until the application (or loan issuance) actually happens.
function calculateRepaymentSchedule(sessionToken, memberId, amount, tenureMonths) {
  var verifiedId = _verifyMemberSession_(sessionToken);
  if (!verifiedId) return { success: false, sessionExpired: true };
  if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
  var principal = parseFloat(amount) || 0;
  var tenure    = parseInt(tenureMonths, 10) || 0;
  if (principal <= 0) return { success: false, error: 'Enter a loan amount first.' };
  var constraints = _loanCycleConstraints_();
  if (constraints.blocked) return { success: false, error: 'Loan applications are closed for this cycle.' };
  if (tenure < 1 || tenure > constraints.maxTenure) {
    return { success: false, error: 'Repayment period must be between 1 and ' + constraints.maxTenure + ' month(s) right now.' };
  }
  return { success: true, data: _buildRepaymentSchedule_(principal, tenure, new Date()) };
}

// Equal principal installments, interest on the declining balance each
// period, last installment absorbs rounding. Mirrored in the Admin
// Project's AdminPortal.gs (separate projects — keep both in sync).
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
    if (n === tenureMonths) balance = 0; // guard against a stray fraction of a pesewa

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

// ── "My Repayment Schedule" ──────────────────────────────────────────────────
// All active installment schedules for this member (parent loan not yet
// Paid/Voided), grouped by loan with summary totals.
function getMemberRepaymentSchedule(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var mspSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
    if (!mspSheet) return { success: true, loans: [] };
    var mspData = mspSheet.getDataRange().getValues();
    var loansSheet = ss.getSheetByName('LOANS');
    var loansData  = loansSheet.getDataRange().getValues();
    var loanStatusById = {};
    loansData.slice(1).forEach(function(r){ loanStatusById[r[0]] = r[11]; });

    var byLoan = {};
    for (var i = 1; i < mspData.length; i++) {
      var row = mspData[i];
      if (String(row[2]).trim() !== memberId) continue;
      var loanId = row[1];
      var loanStatus = loanStatusById[loanId];
      if (loanStatus === 'Paid' || loanStatus === 'Voided') continue; // not "active"
      if (!byLoan[loanId]) byLoan[loanId] = [];
      byLoan[loanId].push({
        scheduleId:      row[0],
        installment:     row[3],
        periodStart:     _formatDate_(row[4]),
        periodEnd:       _formatDate_(row[5]),
        dueDate:         _formatDate_(row[6]),
        interest:        parseFloat(row[7]) || 0,
        principal:       parseFloat(row[8]) || 0,
        totalPayable:    parseFloat(row[9]) || 0,
        remainingBalance:parseFloat(row[10]) || 0,
        status:          row[11],
        datePaid:        row[12] ? _formatDate_(row[12]) : ''
      });
    }

    var result = [];
    Object.keys(byLoan).forEach(function(loanId) {
      var installments = byLoan[loanId].sort(function(a,b){ return a.installment - b.installment; });
      var totalInterest = installments.reduce(function(s,x){ return s + x.interest; }, 0);
      var totalPrincipal = installments.reduce(function(s,x){ return s + x.principal; }, 0);
      var paidCount = installments.filter(function(x){ return x.status === 'Paid'; }).length;
      var lastPaid = installments.filter(function(x){ return x.status === 'Paid'; })
        .sort(function(a,b){ return b.installment - a.installment; })[0];
      var nextDue = installments.filter(function(x){ return x.status !== 'Paid'; })
        .sort(function(a,b){ return new Date(a.dueDate) - new Date(b.dueDate); })[0];
      result.push({
        loanId: loanId,
        originalAmount: Math.round(totalPrincipal * 100) / 100,
        totalInterest: Math.round(totalInterest * 100) / 100,
        totalRepayment: Math.round((totalPrincipal + totalInterest) * 100) / 100,
        numInstallments: installments.length,
        paymentsCompleted: paidCount,
        remainingBalance: lastPaid ? lastPaid.remainingBalance : Math.round(totalPrincipal * 100) / 100,
        nextDueDate: nextDue ? nextDue.dueDate : '',
        installments: installments
      });
    });
    return { success: true, loans: result };
  } catch (err) { return { success: false, error: err.message }; }
}

// Returns the most recent penalties regardless of status (Paid/Unpaid),
// for the Overview activity feed. Deliberately separate from
// getMemberPenalties, which only returns outstanding ones for the
// Penalties tab — merging those two purposes would change what that tab
// shows.
function getRecentPenalties(sessionToken, memberId, limit) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PENALTIES');
    var data  = sheet.getDataRange().getValues();
    var penalties = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[6] === 'Voided') continue;
      penalties.push({
        penaltyId:   row[0],
        date:        _formatDate_(row[1]),
        penaltyType: row[4],
        amount:      parseFloat(row[5]) || 0,
        status:      row[6]
      });
    }
    penalties.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    return { success: true, penalties: penalties.slice(0, limit || 10) };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMemberPenalties(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PENALTIES');
    var data  = sheet.getDataRange().getValues();
    var outstanding = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[6] === 'Paid' || row[6] === 'Voided') continue;
      outstanding.push({
        penaltyId:   row[0],
        date:        _formatDate_(row[1]),
        penaltyType: row[4],
        amount:      parseFloat(row[5]) || 0,
        status:      row[6],
        notes:       row[7]
      });
    }
    outstanding.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    return { success: true, penalties: outstanding };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Statement Tab: Generate PDF ──────────────────────────────────────────────

function generateMemberStatement(sessionToken, memberId, fromDate, toDate) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var membersSheet = ss.getSheetByName('MEMBERS');
    var membersData  = membersSheet.getDataRange().getValues();
    var memberRow    = null;
    for (var m = 1; m < membersData.length; m++) {
      if (membersData[m][0] === memberId) { memberRow = membersData[m]; break; }
    }
    if (!memberRow) return { success: false, error: 'Member not found.' };
    var from = new Date(fromDate);
    var to   = new Date(toDate);
    to.setHours(23, 59, 59);
    function inRange(dateVal) {
      var d = new Date(dateVal);
      return d >= from && d <= to;
    }
    function filterByMemberAndDate(sheetName, memberCol, dateCol) {
      var sheet = ss.getSheetByName(sheetName);
      if (!sheet) return [];
      var data = sheet.getDataRange().getValues();
      var out  = [];
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][memberCol - 1]).trim() === memberId && inRange(data[i][dateCol - 1])) {
          out.push(data[i]);
        }
      }
      return out;
    }
    var contributions = filterByMemberAndDate('CONTRIBUTIONS', 3, 2);
    var loans         = filterByMemberAndDate('LOANS',         3, 2);
    var repayments    = filterByMemberAndDate('REPAYMENTS',    4, 2);
    var penalties     = filterByMemberAndDate('PENALTIES',     3, 2);
    var memberData = {
      name:     memberRow[1],
      memberId: memberRow[0],
      phone:    memberRow[2],
      status:   memberRow[8]
    };
    var pdfBlob = generateMemberStatementPDF_(
      memberData, contributions, loans, repayments, penalties,
      _formatDate_(fromDate), _formatDate_(toDate)
    );
    var base64 = Utilities.base64Encode(pdfBlob.getBytes());
    return { success: true, base64: base64, filename: 'StackUp_Nest_Statement_' + _refTag_(memberId) + '.pdf' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── Payment receipts (PDF) ───────────────────────────────────────────────────
// kind: 'contribution' | 'repayment'. Looks the record up server-side by id and
// checks it belongs to the signed-in member, so a receipt can't be pulled for
// someone else's payment by guessing an id. Voided records get no receipt.
function _rcEsc_(v) {
  return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function generateMemberReceipt(sessionToken, memberId, kind, recordId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var memberName = memberId;
    var mData = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    for (var m = 1; m < mData.length; m++) {
      if (String(mData[m][0]).trim() === memberId) { memberName = mData[m][1]; break; }
    }

    var rcp = null, receiptNo = String(recordId);
    if (kind === 'contribution') {
      var cData = ss.getSheetByName('CONTRIBUTIONS').getDataRange().getValues();
      var found = null;
      for (var i = 1; i < cData.length; i++) {
        if (String(cData[i][0]) === String(recordId) && String(cData[i][2]).trim() === memberId) { found = cData[i]; break; }
      }
      if (!found) return { success: false, error: 'Receipt not found.' };
      if (found[8] === true || found[8] === 'TRUE') return { success: false, error: 'This payment was voided, so no receipt is available.' };
      rcp = { kind: 'contribution', no: found[0], date: _formatDate_(found[1]), name: memberName, memberId: memberId,
              amount: parseFloat(found[4]) || 0, method: found[5] || '—', notes: found[6] || '' };
    } else if (kind === 'repayment') {
      var rData = ss.getSheetByName('REPAYMENTS').getDataRange().getValues();
      var rf = null;
      for (var j = 1; j < rData.length; j++) {
        if (String(rData[j][0]) === String(recordId) && String(rData[j][3]).trim() === memberId) { rf = rData[j]; break; }
      }
      if (!rf) return { success: false, error: 'Receipt not found.' };
      if (rf[8] === true || rf[8] === 'TRUE') return { success: false, error: 'This payment was voided, so no receipt is available.' };
      rcp = { kind: 'repayment', no: rf[0], date: _formatDate_(rf[1]), name: memberName, memberId: memberId,
              amount: parseFloat(rf[5]) || 0, method: rf[6] || '—', loanId: rf[2], notes: rf[7] || '' };
    } else {
      return { success: false, error: 'Unknown receipt type.' };
    }

    var pdf = _receiptPdf_(rcp);
    return { success: true, base64: Utilities.base64Encode(pdf.getBytes()), filename: 'StackUp_Nest_Receipt_' + receiptNo + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Shared utilities ─────────────────────────────────────────────────────────
// _formatDate, _getSetting, _autoGenerateId are declared in EmailService.gs.

function _normalizePhone_(phone) {
  var p = String(phone).replace(/\D/g, '');
  if (p.startsWith('233')) p = p.slice(3);
  if (p.startsWith('0'))   p = p.slice(1);
  return p;
}

// ── Member activity log ──────────────────────────────────────────────────
// MEMBER_LOGS sheet (created by Migration.gs), read by the Admin Dashboard's
// Logs tab — a separate Apps Script project, so the spreadsheet is the only
// resource both share, same reasoning as LOGIN_LOCKOUTS. Name is looked up
// when not passed in (logout only has a memberId on hand).
function _logMemberAction_(memberId, memberName, action, details) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('MEMBER_LOGS');
    if (!sheet) return;
    var name = memberName;
    if (!name) {
      var m = _getMemberByIdFromSheet_(memberId);
      name = m ? m.name : '';
    }
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([timestamp, memberId, name || '', action, details || '']);
  } catch (e) {
    Logger.log('_logMemberAction error: ' + e.message);
  }
}

function getAdminUrl() {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SETTINGS');
    if (!sheet) return { url: '' };
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().indexOf('admin dashboard') !== -1) {
        return { url: String(data[i][1]) };
      }
    }
    return { url: '' };
  } catch (err) { return { url: '' }; }
}

function getNotificationCounts(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true, penalties: 0, loanAlerts: 0, monthContrib: 0, monthTarget: 0 };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.', penalties: 0, loanAlerts: 0, monthContrib: 0, monthTarget: 0 };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var penSheet  = ss.getSheetByName('PENALTIES');
    var penData   = penSheet ? penSheet.getDataRange().getValues() : [];
    var penalties = 0;
    for (var i = 1; i < penData.length; i++) {
      if (String(penData[i][2]).trim() === memberId && penData[i][6] === 'Unpaid') penalties++;
    }
    var loansSheet = ss.getSheetByName('LOANS');
    var loansData  = loansSheet ? loansSheet.getDataRange().getValues() : [];
    var today      = new Date(); today.setHours(0,0,0,0);
    var loanAlerts = 0;
    for (var j = 1; j < loansData.length; j++) {
      var lr = loansData[j];
      if (String(lr[2]).trim() !== memberId) continue;
      if (lr[11] === 'Paid' || lr[11] === 'Voided') continue;
      var due = new Date(lr[10]); due.setHours(0,0,0,0);
      var diff = Math.round((due - today) / 86400000);
      if (diff <= 3) loanAlerts++;
    }
    var membersSheet = ss.getSheetByName('MEMBERS');
    var membersData  = membersSheet ? membersSheet.getDataRange().getValues() : [];
    var monthTarget  = 0;
    for (var m = 1; m < membersData.length; m++) {
      if (String(membersData[m][0]).trim() === memberId) {
        monthTarget = parseFloat(membersData[m][9]) || 0; break;
      }
    }
    var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
    var contribData  = contribSheet ? contribSheet.getDataRange().getValues() : [];
    var now          = new Date();
    var monthContrib = 0;
    for (var k = 1; k < contribData.length; k++) {
      var cr = contribData[k];
      if (String(cr[2]).trim() !== memberId) continue;
      if (cr[8] === true || cr[8] === 'TRUE') continue;
      var d = new Date(cr[1]);
      if (d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth()) {
        monthContrib += parseFloat(cr[4]) || 0;
      }
    }
    return {
      success:      true,
      penalties:    penalties,
      loanAlerts:   loanAlerts,
      monthContrib: monthContrib,
      monthTarget:  monthTarget
    };
  } catch (err) {
    return { success: false, penalties: 0, loanAlerts: 0, monthContrib: 0, monthTarget: 0 };
  }
}
// ── Projected Earnings ───────────────────────────────────────────────────────
// Members share half of the pool's total revenue in proportion to their
// savings. See "Earnings model" below for the exact rules. Every new deposit,
// repaid loan or paid penalty is picked up automatically.
//
// Visibility (ON/OFF/AUTO) is an Admin Dashboard setting — see
// _projectedEarningsVisibleNow() in AdminPortal.gs for the mirrored
// logic. It only ever gates what this function RETURNS to the client;
// the calculation below always runs in full regardless, so nothing is
// lost or paused while the section is hidden.
function _peGetSetting_(ss, key) {
  var sheet = ss.getSheetByName('SETTINGS');
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) return data[i][1];
  }
  return null;
}

// Mirrors _projectedEarningsVisibleNow() in the Admin Dashboard project —
// duplicated rather than shared because the two are separate Apps Script
// projects with no common library. Keep both in sync if this ever changes.
function _peVisibleNow_(ss) {
  var mode = String(_peGetSetting_(ss, 'Projected Earnings Visibility Mode') || 'AUTO').toUpperCase();
  if (mode === 'ON') return true;
  if (mode === 'OFF') return false;
  var anchorRaw = _peGetSetting_(ss, 'Projected Earnings Auto Anchor Date');
  var anchor = anchorRaw ? new Date(anchorRaw) : new Date();
  anchor.setHours(0, 0, 0, 0);
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var daysSinceAnchor = Math.floor((today - anchor) / 86400000);
  if (daysSinceAnchor < 0) return true;
  return (Math.floor(daysSinceAnchor / 3) % 2) === 0; // 3 days on, 3 days off, repeating
}

// ── Earnings model ───────────────────────────────────────────────────────
// Revenue sharing by savings (ratio and proportion):
//   1. Total revenue = interest on fully repaid loans + penalties paid
//      + default interest paid.
//   2. Interest + penalties are split into two equal parts. One half is kept
//      by StackUp Nest; the other half is the pool shared among members.
//      Paid default interest is never split: it all goes to StackUp Nest.
//   3. A member's earnings = (their savings / total savings of all members)
//      x the shared half.
// Savings = every non-voided contribution on record. Nothing else (time held,
// rates, compounding, freeze dates) affects the figure any more.
// A duplicate of this model lives in AdminPortal.gs (_peModelAdmin) for the
// liability report and cashout - the two projects share no library, keep them in sync.
var PE_SHARE_OF_REVENUE = 0.5;

// One year at a time (default: this year), matching _peModelAdmin_ in
// AdminPortal.gs: that year's revenue shared by that year's savings, minus
// dividends already paid from it. An all-time figure re-paid old revenue.
function _peDate_(v) { if (v instanceof Date) return v; var d = new Date(v); return isNaN(d.getTime()) ? null : d; }
function _peVoid_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }

function _peModel_(ss, year) {
  year = parseInt(year, 10) || new Date().getFullYear();
  function yr(v) { var d = _peDate_(v); return d ? d.getFullYear() : null; }
  var lastPay = {};
  var repSheet = ss.getSheetByName('REPAYMENTS');
  var reps = repSheet ? repSheet.getDataRange().getValues() : [];
  for (var r = 1; r < reps.length; r++) {
    if (_peVoid_(reps[r][8])) continue;
    var d = _peDate_(reps[r][1]), lid = String(reps[r][2]).trim();
    if (d && (!lastPay[lid] || d > lastPay[lid])) lastPay[lid] = d;
  }
  var interest = 0, penalties = 0;
  var loanSheet = ss.getSheetByName('LOANS');
  var loans = loanSheet ? loanSheet.getDataRange().getValues() : [];
  for (var i = 1; i < loans.length; i++) {
    if (loans[i][11] !== 'Paid') continue;
    var settled = lastPay[String(loans[i][0]).trim()] || _peDate_(loans[i][1]);
    if (settled && settled.getFullYear() === year) interest += parseFloat(loans[i][6]) || 0;
  }
  var penSheet = ss.getSheetByName('PENALTIES');
  var pens = penSheet ? penSheet.getDataRange().getValues() : [];
  for (var p = 1; p < pens.length; p++) {
    if (pens[p][6] === 'Paid' && yr(pens[p][1]) === year) penalties += parseFloat(pens[p][5]) || 0;
  }
  // Paid default interest goes wholly to StackUp Nest (see _peModelAdmin_).
  var defaultInterest = 0;
  var diSheet = ss.getSheetByName('LOAN_DEFAULT_INTEREST');
  var dis = diSheet ? diSheet.getDataRange().getValues() : [];
  for (var q = 1; q < dis.length; q++) {
    if (!dis[q][0] || String(dis[q][10]) !== 'Paid') continue;
    var sm = String(dis[q][11] || '').match(/settled .*? on (\d{4})-\d{2}-\d{2}/);
    if ((sm ? parseInt(sm[1], 10) : yr(dis[q][1])) === year) defaultInterest += parseFloat(dis[q][9]) || 0;
  }
  var cSheet = ss.getSheetByName('CONTRIBUTIONS');
  var data = cSheet ? cSheet.getDataRange().getValues() : [];
  var byMember = {}, total = 0;
  for (var c = 1; c < data.length; c++) {
    if (_peVoid_(data[c][8]) || yr(data[c][1]) !== year) continue;
    var amount = parseFloat(data[c][4]) || 0, mid = String(data[c][2]).trim();
    if (amount <= 0 || !mid) continue;
    byMember[mid] = (byMember[mid] || 0) + amount;
    total += amount;
  }
  var divPaid = {};
  var dSheet = ss.getSheetByName('DIVIDENDS');
  var divs = dSheet ? dSheet.getDataRange().getValues() : [];
  for (var v = 1; v < divs.length; v++) {
    if (_peVoid_(divs[v][9]) || parseInt(divs[v][5], 10) !== year) continue;
    var dm = String(divs[v][2]).trim();
    divPaid[dm] = (divPaid[dm] || 0) + (parseFloat(divs[v][4]) || 0);
  }
  var splitRevenue = interest + penalties;
  var revenue = splitRevenue + defaultInterest;
  return { year: year, revenue: revenue, defaultInterest: defaultInterest, sharedPool: splitRevenue * PE_SHARE_OF_REVENUE, byMember: byMember, total: total, dividendsPaid: divPaid };
}

function _peAccruedForMember_(ss, memberId, year) {
  var m = _peModel_(ss, year);
  var mine = m.byMember[memberId] || 0;
  var gross = m.total > 0 ? m.sharedPool * (mine / m.total) : 0;
  var net = Math.max(0, gross - (m.dividendsPaid[memberId] || 0));
  return {
    year:               m.year,
    totalContributions: Math.round(mine * 100) / 100,
    accruedEarnings:    Math.round(net * 100) / 100,
    sharePct:           Math.round((m.total > 0 ? mine / m.total * 100 : 0) * 10) / 10,
    sharedPool:         Math.round(m.sharedPool * 100) / 100,
    totalRevenue:       Math.round(m.revenue * 100) / 100,
    totalSavings:       Math.round(m.total * 100) / 100
  };
}

// The old month-by-month trend came from the time-weighted model. Revenue has no
// per-day history under the sharing model, so there is no trend to draw.
function _peHistoryForMember_(ss, memberId, months) { return []; }

function getProjectedEarnings(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var visible = _peVisibleNow_(ss);
    var figures = _peAccruedForMember_(ss, verifiedId); // always computed — visibility never pauses this

    if (!visible) {
      return {
        success: true,
        visible: false,
        message: 'Projected Earnings are temporarily hidden.'
      };
    }

    return {
      success: true,
      visible: true,
      totalContributions: figures.totalContributions,
      accruedEarnings:     figures.accruedEarnings,
      sharePct:            figures.sharePct,
      year:                figures.year
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Pool health (mirrors the Admin Dashboard's "Overall Financial Health") ──
// Independently computed here — Member Portal and Admin Dashboard are
// separate Apps Script projects with no shared library, so this duplicates
// AdminPortal.gs's _buildDashboardData formula rather than calling it.
// netPosition = all-time savings + total revenue (interest + penalties
// paid) − principal still outstanding on active loans. Verified against
// the LOANS/PENALTIES column layout in SetupScript.gs. Any member can call
// this — it's an aggregate, not personal data.
function getPoolHealth(sessionToken) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };

    function _safeDate(value) {
      if (!value) return null;
      var d = (value instanceof Date) ? value : new Date(value);
      return isNaN(d.getTime()) ? null : d;
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();

    var contribData = ss.getSheetByName('CONTRIBUTIONS').getDataRange().getValues();
    var monthContributionsAllMembers = 0;
    for (var i = 1; i < contribData.length; i++) {
      var cRow = contribData[i];
      if (cRow[8] === true || cRow[8] === 'TRUE') continue; // voided
      var amt = parseFloat(cRow[4]) || 0;
      if (amt <= 0) continue;
      var cDate = _safeDate(cRow[1]);
      if (cDate && cDate.getFullYear() === now.getFullYear() && cDate.getMonth() === now.getMonth()) {
        monthContributionsAllMembers += amt;
      }
    }

    var membersData = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    var monthlyTarget = 0;
    for (var m = 1; m < membersData.length; m++) {
      if (membersData[m][8] === 'Active') monthlyTarget += parseFloat(membersData[m][9]) || 0;
    }

    var daysInMonth   = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
    var daysLeftInMonth = daysInMonth - now.getDate();

    return {
      success: true,
      monthContributionsAllMembers: Math.round(monthContributionsAllMembers * 100) / 100,
      monthlyTarget:      Math.round(monthlyTarget * 100) / 100,
      monthLabel:         Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMMM yyyy'),
      daysLeftInMonth:    daysLeftInMonth
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── In-app notifications ─────────────────────────────────────────────────────
// Built on demand from the sheets (nothing new to keep in sync when an admin
// records a payment, adds a penalty or reviews an application). "Unread" is
// per member: the ids they have already opened are kept in a Script
// Property, so a new item is unread until the notifications tab is viewed.
var NOTIF_WINDOW_DAYS = 30;   // how far back activity items go
var NOTIF_UNREAD_DAYS = 7;    // older items are never flagged unread
var NOTIF_MAX_ITEMS   = 25;

function _notifSeenKey_(memberId) { return 'notifSeen_' + memberId; }

function _notifSeenSet_(memberId) {
  var set = {};
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(_notifSeenKey_(memberId));
    (raw ? JSON.parse(raw) : []).forEach(function(id) { set[id] = true; });
  } catch (e) {}
  return set;
}

function _notifBuildItems_(ss, memberId) {
  var now      = new Date();
  var today    = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  var cutoff   = now.getTime() - NOTIF_WINDOW_DAYS * 86400000;
  var items    = [];
  function gh(v) { return 'GHS ' + (parseFloat(v) || 0).toFixed(2); }
  function within(d) { return d && !isNaN(d.getTime()) && d.getTime() >= cutoff && d.getTime() <= now.getTime() + 86400000; }

  // Contributions received
  var cSheet = ss.getSheetByName('CONTRIBUTIONS');
  var cData  = cSheet ? cSheet.getDataRange().getValues() : [];
  var monthPaid = 0, weekPaid = 0, prevPaid = 0, hadBefore = false;
  var prevStart = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  var thisStart = new Date(now.getFullYear(), now.getMonth(), 1);
  var weekStart = new Date(today.getTime() - 6 * 86400000);
  for (var i = 1; i < cData.length; i++) {
    var c = cData[i];
    if (String(c[2]).trim() !== memberId) continue;
    if (c[8] === true || c[8] === 'TRUE') continue;
    var cd = new Date(c[1]);
    if (!isNaN(cd.getTime()) && cd.getFullYear() === now.getFullYear() && cd.getMonth() === now.getMonth()) monthPaid += parseFloat(c[4]) || 0;
    if (!isNaN(cd.getTime()) && cd >= weekStart && cd <= now) weekPaid += parseFloat(c[4]) || 0;
    if (!isNaN(cd.getTime()) && cd.getFullYear() === prevStart.getFullYear() && cd.getMonth() === prevStart.getMonth()) prevPaid += parseFloat(c[4]) || 0;
    if (!isNaN(cd.getTime()) && cd < thisStart) hadBefore = true;
    if (!within(cd)) continue;
    items.push({ id: 'con-' + c[0], type: 'contribution', title: 'Contribution received',
      message: gh(c[4]) + (c[5] ? ' via ' + c[5] : ''), ts: cd.getTime() });
  }

  // Loan repayments recorded
  var rSheet = ss.getSheetByName('REPAYMENTS');
  var rData  = rSheet ? rSheet.getDataRange().getValues() : [];
  for (var r = 1; r < rData.length; r++) {
    var rr = rData[r];
    if (String(rr[3]).trim() !== memberId) continue;
    if (rr[8] === true || rr[8] === 'TRUE') continue;
    var rd = new Date(rr[1]);
    if (!within(rd)) continue;
    items.push({ id: 'rep-' + rr[0], type: 'repayment', title: 'Repayment received',
      message: gh(rr[5]) + ' paid on loan ' + rr[2], ts: rd.getTime() });
  }

  // Penalties added
  var pSheet = ss.getSheetByName('PENALTIES');
  var pData  = pSheet ? pSheet.getDataRange().getValues() : [];
  for (var p = 1; p < pData.length; p++) {
    var pr = pData[p];
    if (String(pr[2]).trim() !== memberId || pr[6] === 'Voided') continue;
    var pd = new Date(pr[1]);
    if (!within(pd)) continue;
    items.push({ id: 'pen-' + pr[0], type: 'penalty', title: 'Penalty added',
      message: (pr[4] || 'Penalty') + ' — ' + gh(pr[5]) + (pr[6] === 'Paid' ? ' (paid)' : ''), ts: pd.getTime() });
  }

  // Loans issued, and unpaid one-time loans that are due soon or overdue
  var lSheet = ss.getSheetByName('LOANS');
  var lData  = lSheet ? lSheet.getDataRange().getValues() : [];
  for (var l = 1; l < lData.length; l++) {
    var lr = lData[l];
    if (String(lr[2]).trim() !== memberId || lr[11] === 'Voided') continue;
    var ld = new Date(lr[1]);
    if (within(ld)) {
      items.push({ id: 'loan-' + lr[0], type: 'loan', title: 'Loan issued',
        message: gh(lr[4]) + ' loan ' + lr[0] + ' is now active.', ts: ld.getTime() });
    }
    if (lr[11] === 'Paid' || lr[17] === 'Monthly Split') continue;
    var due = new Date(lr[10]);
    if (isNaN(due.getTime())) continue;
    due = new Date(due.getFullYear(), due.getMonth(), due.getDate());
    var diff = Math.round((due - today) / 86400000);
    if (diff > 7) continue;
    var dueTitle = diff < 0 ? 'Loan overdue' : (diff === 0 ? 'Loan due today' : 'Loan due in ' + diff + ' day' + (diff === 1 ? '' : 's'));
    items.push({ id: 'due-' + lr[0] + '-' + Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyyMMdd'),
      type: 'reminder', title: dueTitle,
      message: 'Loan ' + lr[0] + ' — balance ' + gh(lr[9]) + ', due ' + _formatDate_(lr[10]) + '.', ts: now.getTime() });
  }

  // Monthly Split installments due soon or overdue
  var sSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
  var sData  = sSheet ? sSheet.getDataRange().getValues() : [];
  for (var s = 1; s < sData.length; s++) {
    var sr = sData[s];
    if (String(sr[2]).trim() !== memberId || sr[11] === 'Paid') continue;
    var sdue = new Date(sr[6]);
    if (isNaN(sdue.getTime())) continue;
    sdue = new Date(sdue.getFullYear(), sdue.getMonth(), sdue.getDate());
    var sdiff = Math.round((sdue - today) / 86400000);
    if (sdiff > 7) continue;
    var sTitle = sdiff < 0 ? 'Installment overdue' : (sdiff === 0 ? 'Installment due today' : 'Installment due in ' + sdiff + ' day' + (sdiff === 1 ? '' : 's'));
    items.push({ id: 'inst-' + sr[1] + '-' + sr[3] + '-' + Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyyMMdd'),
      type: 'reminder', title: sTitle,
      message: 'Installment ' + sr[3] + ' of loan ' + sr[1] + ' — ' + gh(sr[9]) + ', due ' + _formatDate_(sr[6]) + '.', ts: now.getTime() });
  }

  // Loan applications that were decided
  var aSheet = ss.getSheetByName('LOAN APPLICATIONS');
  var aData  = aSheet ? aSheet.getDataRange().getValues() : [];
  for (var a = 1; a < aData.length; a++) {
    var ar = aData[a];
    if (String(ar[2]).trim() !== memberId) continue;
    var status = String(ar[7]);
    if (status !== 'Approved' && status !== 'Rejected') continue;
    var ad = new Date(ar[9]);
    if (!within(ad)) continue;
    items.push({ id: 'app-' + ar[0] + '-' + status, type: 'application',
      title: status === 'Approved' ? 'Loan application approved' : 'Loan application declined',
      message: gh(ar[4]) + ' application ' + ar[0] + (status === 'Rejected' && ar[14] ? ' — ' + ar[14] : '.'), ts: ad.getTime() });
  }

  // Contribution reminders (same schedule as the SMS job in Triggers.gs)
  var dom = now.getDate();
  var mRow = null;
  var mData = ss.getSheetByName('MEMBERS').getDataRange().getValues();
  for (var m = 1; m < mData.length; m++) { if (String(mData[m][0]).trim() === memberId) { mRow = mData[m]; break; } }
  if (mRow && mRow[8] === 'Active') {
    var monthKey  = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMM');
    var monthName = Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMMM');
    var target = parseFloat(mRow[9]) || 0;
    if (_contributionTypes_(ss)[memberId] === 'Weekly') {
      if (now.getDay() === 0 && weekPaid <= 0) {
        items.push({ id: 'rem-week-' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd'), type: 'reminder',
          title: 'Weekly contribution due today',
          message: (target > 0 ? gh(target / 4) : 'Your weekly contribution') + ' is due today (Sunday).', ts: now.getTime() });
      }
    } else {
      if (monthPaid <= 0 && hadBefore && prevPaid <= 0 && dom >= CONTRIB_FIRST_REMINDER_DAY) {
        items.push({ id: 'rem-missed-' + monthKey, type: 'reminder', title: 'Missed last month\'s contribution',
          message: 'We have no contribution from you for ' + Utilities.formatDate(prevStart, Session.getScriptTimeZone(), 'MMMM') + '. Your ' + monthName + ' contribution is due by the ' + CONTRIB_DUE_DAY + _ordinalSuffix_(CONTRIB_DUE_DAY) + '.', ts: now.getTime() });
      }
      if (monthPaid <= 0 && dom >= CONTRIB_DUE_DAY - 3 && dom <= CONTRIB_DUE_DAY) {
        var left = CONTRIB_DUE_DAY - dom;
        items.push({ id: 'rem-due-' + monthKey, type: 'reminder',
          title: left === 0 ? 'Contribution due today' : 'Contribution due in ' + left + ' day' + (left === 1 ? '' : 's'),
          message: 'Your ' + monthName + ' contribution is due by the ' + CONTRIB_DUE_DAY + _ordinalSuffix_(CONTRIB_DUE_DAY) + '.', ts: now.getTime() });
      }
      if (target > 0 && monthPaid < target && dom >= CONTRIB_NUDGE_DAY) {
        items.push({ id: 'rem-target-' + monthKey, type: 'reminder', title: 'Behind your monthly target',
          message: gh(target - monthPaid) + ' to go to reach your ' + monthName + ' target of ' + gh(target) + '.', ts: now.getTime() });
      }
    }
  }

  items.sort(function(x, y) { return y.ts - x.ts; });
  return items.slice(0, NOTIF_MAX_ITEMS);
}

function getMemberNotifications(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true, items: [], unreadCount: 0 };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.', items: [], unreadCount: 0 };

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var items = _notifBuildItems_(ss, verifiedId);
    var seen  = _notifSeenSet_(verifiedId);
    var recent = Date.now() - NOTIF_UNREAD_DAYS * 86400000;
    var unread = 0;
    items.forEach(function(it) {
      it.unread = !seen[it.id] && it.ts >= recent;
      if (it.unread) unread++;
    });
    return { success: true, items: items, unreadCount: unread };
  } catch (err) { return { success: false, error: err.message, items: [], unreadCount: 0 }; }
}

// Called by the notifications tab with the ids it just displayed.
function markNotificationsSeen(sessionToken, memberId, ids) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var clean = (ids || []).filter(function(id) { return typeof id === 'string' && id.length <= 80; }).slice(0, 60);
    var seen = Object.keys(_notifSeenSet_(verifiedId));
    clean.forEach(function(id) { if (seen.indexOf(id) === -1) seen.push(id); });
    PropertiesService.getScriptProperties().setProperty(_notifSeenKey_(verifiedId), JSON.stringify(seen.slice(-80)));
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}

// ══════════════════════════════════════════════════════════════════════════
// Round 3: loan limit + calculator, attendance, dividends, annual report.
// All of these only read; nothing here changes anyone's records.
// ══════════════════════════════════════════════════════════════════════════
function _r3Sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  return sh ? sh.getDataRange().getValues() : [[]];
}
function _r3Auth_(sessionToken, memberId) {
  var verifiedId = _verifyMemberSession_(sessionToken);
  if (!verifiedId) return { err: { success: false, sessionExpired: true } };
  if (verifiedId !== String(memberId).trim()) return { err: { success: false, error: 'Not authorized.' } };
  return { id: verifiedId };
}
function _r3Round_(x) { return Math.round((Number(x) || 0) * 100) / 100; }

// How much this member can borrow right now, using the same rule the admin
// side enforces when a loan is issued (total repayable <= Loan Limit % of savings).
function getLoanLimit(sessionToken, memberId) {
  try {
    var a = _r3Auth_(sessionToken, memberId); if (a.err) return a.err;
    var rawPct = parseFloat(_getSetting_('Loan Limit %'));
    var limitPct = isNaN(rawPct) ? 80 : rawPct;
    var rateRaw = parseFloat(_getSetting_('Interest Rate Default %'));
    var rate = isNaN(rateRaw) ? 10 : rateRaw;
    var savings = 0;
    // Savings still held: contributions from years already paid back in a
    // distributed cashout don't count (matches _heldSavings_ in AdminPortal.gs).
    var paidYears = {};
    _r3Sheet_('CASHOUTS').forEach(function(r, i) { if (i && String(r[3]).trim() === a.id && String(r[9]) === 'Distributed') paidYears[parseInt(r[2], 10)] = true; });
    _r3Sheet_('CONTRIBUTIONS').forEach(function(r, i) {
      if (!i || String(r[2]).trim() !== a.id || r[8] === true || r[8] === 'TRUE') return;
      var d = new Date(r[1]);
      if (!isNaN(d.getTime()) && paidYears[d.getFullYear()]) return;
      savings += parseFloat(r[4]) || 0;
    });
    var limit = _r3Round_(savings * limitPct / 100);
    var activeBal = 0, hasActive = false, activeId = '';
    _r3Sheet_('LOANS').forEach(function(r, i) {
      if (!i || String(r[2]).trim() !== a.id) return;
      var st = String(r[11] || '');
      if (st === 'Active' || st === 'Partial' || st === 'Overdue') { hasActive = true; activeBal += parseFloat(r[9]) || 0; activeId = r[0]; }
    });
    var pending = false;
    _r3Sheet_('LOAN APPLICATIONS').forEach(function(r, i) { if (i && String(r[2]).trim() === a.id && r[7] === 'Pending') pending = true; });
    var c = _loanCycleConstraints_();
    return { success: true, savings: _r3Round_(savings), limitPct: limitPct, limit: limit, interestRate: rate,
      maxOneTimePrincipal: _r3Round_(limit / (1 + rate / 100)), hasActiveLoan: hasActive, activeLoanId: activeId,
      activeBalance: _r3Round_(activeBal), hasPending: pending, blocked: c.blocked, oneTimeOnly: c.oneTimeOnly, maxTenure: c.maxTenure };
  } catch (err) { return { success: false, error: err.message }; }
}

// The walkthrough is shown once per member. The flag lives on the server so a
// new phone or cleared browser doesn't bring it back.
function claimTour(sessionToken, memberId) {
  try {
    var a = _r3Auth_(sessionToken, memberId); if (a.err) return a.err;
    var props = PropertiesService.getScriptProperties(), key = 'TOUR_' + a.id;
    if (props.getProperty(key)) return { success: true, show: false };
    props.setProperty(key, '1');
    return { success: true, show: true };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMemberAttendance(sessionToken, memberId) {
  try {
    var a = _r3Auth_(sessionToken, memberId); if (a.err) return a.err;
    var meets = {};
    _r3Sheet_('MEETINGS').forEach(function(r, i) { if (i && r[0]) meets[r[0]] = r; });
    var items = [], present = 0, counted = 0;
    _r3Sheet_('ATTENDANCE').forEach(function(r, i) {
      if (!i || String(r[1]).trim() !== a.id) return;
      var m = meets[r[0]]; if (!m) return;
      var d = new Date(m[1]);
      items.push({ meetingId: r[0], title: m[2] || 'Meeting', date: _formatDate_(m[1]), ts: isNaN(d.getTime()) ? 0 : d.getTime(), status: r[3] });
      if (r[3] !== 'Excused') { counted++; if (r[3] === 'Present' || r[3] === 'Late') present++; }
    });
    items.sort(function(x, y) { return y.ts - x.ts; });
    return { success: true, items: items.slice(0, 40), attended: present, counted: counted, rate: counted ? Math.round(present / counted * 100) : null };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMemberDividends(sessionToken, memberId) {
  try {
    var a = _r3Auth_(sessionToken, memberId); if (a.err) return a.err;
    var items = [], total = 0, byYear = {};
    _r3Sheet_('DIVIDENDS').forEach(function(r, i) {
      if (!i || String(r[2]).trim() !== a.id || r[9] === true || r[9] === 'TRUE') return;
      var amt = parseFloat(r[4]) || 0, d = new Date(r[1]);
      items.push({ dividendId: r[0], date: _formatDate_(r[1]), ts: isNaN(d.getTime()) ? 0 : d.getTime(), amount: _r3Round_(amt), year: r[5], method: r[6] });
      total += amt; byYear[r[5]] = (byYear[r[5]] || 0) + amt;
    });
    items.sort(function(x, y) { return y.ts - x.ts; });
    return { success: true, items: items, total: _r3Round_(total), byYear: byYear };
  } catch (err) { return { success: false, error: err.message }; }
}

function _annualReportData_(memberId, year) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var inYear = function(v) { var d = new Date(v); return !isNaN(d.getTime()) && d.getFullYear() === year; };
  var months = []; for (var m = 0; m < 12; m++) months.push(0);
  var saved = 0, nContrib = 0;
  _r3Sheet_('CONTRIBUTIONS').forEach(function(r, i) {
    if (!i || String(r[2]).trim() !== memberId || r[8] === true || r[8] === 'TRUE' || !inYear(r[1])) return;
    var amt = parseFloat(r[4]) || 0; saved += amt; nContrib++; months[new Date(r[1]).getMonth()] += amt;
  });
  var loansN = 0, loansSum = 0;
  _r3Sheet_('LOANS').forEach(function(r, i) { if (i && String(r[2]).trim() === memberId && r[11] !== 'Voided' && inYear(r[1])) { loansN++; loansSum += parseFloat(r[4]) || 0; } });
  var repaid = 0;
  _r3Sheet_('REPAYMENTS').forEach(function(r, i) { if (i && String(r[3]).trim() === memberId && r[8] !== true && r[8] !== 'TRUE' && inYear(r[1])) repaid += parseFloat(r[5]) || 0; });
  _r3Sheet_('MONTHLY_SPLIT_PAYMENTS').forEach(function(r, i) { if (i && String(r[2]).trim() === memberId && r[11] === 'Paid' && inYear(r[12])) repaid += parseFloat(r[9]) || 0; });
  var penN = 0, penSum = 0;
  _r3Sheet_('PENALTIES').forEach(function(r, i) { if (i && String(r[2]).trim() === memberId && r[6] !== 'Voided' && r[6] !== 'Waived' && inYear(r[1])) { penN++; penSum += parseFloat(r[5]) || 0; } });
  var div = 0;
  _r3Sheet_('DIVIDENDS').forEach(function(r, i) { if (i && String(r[2]).trim() === memberId && r[9] !== true && r[9] !== 'TRUE' && parseInt(r[5], 10) === year) div += parseFloat(r[4]) || 0; });
  var meets = {}; _r3Sheet_('MEETINGS').forEach(function(r, i) { if (i && r[0] && inYear(r[1])) meets[r[0]] = true; });
  var present = 0, counted = 0;
  _r3Sheet_('ATTENDANCE').forEach(function(r, i) {
    if (!i || String(r[1]).trim() !== memberId || !meets[r[0]] || r[3] === 'Excused') return;
    counted++; if (r[3] === 'Present' || r[3] === 'Late') present++;
  });
  var name = memberId, since = '', total = 0;
  _r3Sheet_('MEMBERS').forEach(function(r, i) { if (i && String(r[0]).trim() === memberId) { name = r[1]; since = _formatDate_(r[5]); total = parseFloat(r[6]) || 0; } });
  var earned = null;
  try { if (_peVisibleNow_(ss)) earned = _peAccruedForMember_(ss, memberId, year).accruedEarnings; } catch (e) {}
  var best = 0; for (var k = 1; k < 12; k++) if (months[k] > months[best]) best = k;
  var mn = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  return { year: year, name: name, memberId: memberId, since: since, totalSavingsAllTime: _r3Round_(total),
    saved: _r3Round_(saved), contributionCount: nContrib, months: months.map(_r3Round_), bestMonth: saved > 0 ? mn[best] : '',
    loans: { count: loansN, amount: _r3Round_(loansSum), repaid: _r3Round_(repaid) }, penalties: { count: penN, amount: _r3Round_(penSum) },
    dividends: _r3Round_(div), earnings: earned, attendance: { attended: present, counted: counted, rate: counted ? Math.round(present / counted * 100) : null } };
}

function getAnnualReport(sessionToken, memberId, year) {
  try {
    var a = _r3Auth_(sessionToken, memberId); if (a.err) return a.err;
    year = parseInt(year, 10) || new Date().getFullYear();
    return { success: true, report: _annualReportData_(a.id, year) };
  } catch (err) { return { success: false, error: err.message }; }
}

function generateAnnualReportPdf(sessionToken, memberId, year) {
  try {
    var a = _r3Auth_(sessionToken, memberId); if (a.err) return a.err;
    year = parseInt(year, 10) || new Date().getFullYear();
    var r = _annualReportData_(a.id, year);
    function g(n) { return 'GHS ' + (Number(n) || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
    var rows = [
      ['Saved in ' + year, g(r.saved) + ' across ' + r.contributionCount + ' payment(s)'],
      ['Total savings to date', g(r.totalSavingsAllTime)],
      ['Best month', r.bestMonth || '—'],
      ['Loans taken', r.loans.count + ' loan(s), ' + g(r.loans.amount)],
      ['Repaid this year', g(r.loans.repaid)],
      ['Penalties', r.penalties.count + ' (' + g(r.penalties.amount) + ')'],
      ['Dividends received', g(r.dividends)]
    ];
    if (r.earnings !== null) rows.push(['Projected earnings share', g(r.earnings)]);
    if (r.attendance.rate !== null) rows.push(['Meeting attendance', r.attendance.attended + ' of ' + r.attendance.counted + ' (' + r.attendance.rate + '%)']);
    var pdf = _docPdf_({
      kind: 'YEAR IN REVIEW', title: 'Your ' + year + ' in review', ref: 'YR-' + _refTag_(r.memberId) + '-' + year,
      meta: [['Member', r.name]].concat(r.since ? [['Member since', r.since]] : []),
      stats: [['Saved in ' + year, g(r.saved)], ['Total savings', g(r.totalSavingsAllTime)], ['Repaid', g(r.loans.repaid)], ['Dividends', g(r.dividends)]],
      kv: rows
    });
    return { success: true, base64: Utilities.base64Encode(pdf.getBytes()), filename: 'StackUp_Nest_' + year + '_Review.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}
// One-off security tool: run from the Apps Script editor to sign every member
// out (deletes all MEMBER_SESSION_* properties). Saved device logins are kept.
function revokeAllSessions() {
  _assertPrivilegedContext_('revokeAllSessions');
  var props = PropertiesService.getScriptProperties(), all = props.getProperties(), n = 0;
  Object.keys(all).forEach(function(k) {
    if (k.indexOf('MEMBER_SESSION_') === 0) { props.deleteProperty(k); n++; }
  });
  Logger.log('Revoked ' + n + ' member sessions.');
  return n;
}

// One-off security tool: removes every saved fingerprint/Face ID login
// (MEMBER_DEVICES rows). Members sign in with phone + PIN and can switch
// fingerprint login on again from their profile.
function revokeAllDeviceLogins() {
  _assertPrivilegedContext_('revokeAllDeviceLogins');
  var sh = _deviceSheet_(SpreadsheetApp.getActiveSpreadsheet(), false);
  if (!sh || sh.getLastRow() < 2) return 0;
  var n = sh.getLastRow() - 1;
  sh.deleteRows(2, n);
  Logger.log('Removed ' + n + ' device logins.');
  return n;
}
