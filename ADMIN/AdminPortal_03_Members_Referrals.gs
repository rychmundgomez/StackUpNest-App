// AdminPortal (part 03): Members and referral codes.
// All AdminPortal_*.gs files share one global scope; order does not matter.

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
