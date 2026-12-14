// MoMo collection via Moolre (MTN, Telecel and AT Money) — lets a member pay
// a savings contribution or a loan repayment straight from the portal.
//   1. requestMomoContribution() asks Moolre to send a USSD prompt to the phone
//   2. The screen polls checkMomoContributionStatus() every few seconds
//   3. On success the contribution row is written automatically
// The hourly reconciler settles anything the member's screen missed.
//
// Script Properties (never put these in code or chat):
//   MOOLRE_API_USER   your Moolre username
//   MOOLRE_PUBKEY     your PUBLIC API key (X-API-PUBKEY, not the private key)
//   MOOLRE_ACCOUNT    your Moolre wallet account number
//   MOOLRE_ENV        optional; "sandbox" for testing, leave unset for live

var MOOLRE_LIVE_BASE    = 'https://api.moolre.com';
var MOOLRE_SANDBOX_BASE = 'https://sandbox.moolre.com';

function _moolreCfg_() {
  var p = PropertiesService.getScriptProperties();
  var sandbox = String(p.getProperty('MOOLRE_ENV') || '').toLowerCase() === 'sandbox';
  return {
    user: String(p.getProperty('MOOLRE_API_USER') || '').trim(),
    pubkey: String(p.getProperty('MOOLRE_PUBKEY') || '').trim(),
    account: String(p.getProperty('MOOLRE_ACCOUNT') || '').trim(),
    base: sandbox ? MOOLRE_SANDBOX_BASE : MOOLRE_LIVE_BASE,
    sandbox: sandbox
  };
}

// Moolre wants the local 0-prefixed number (0244123456).
function _toLocalPhone_(phone) {
  var p = String(phone || '').replace(/\D/g, '');
  if (p.indexOf('233') === 0 && p.length >= 12) p = p.slice(3);
  if (p.charAt(0) !== '0') p = '0' + p;
  return p;
}

// Network from the number's prefix; an explicit choice from the member wins.
function _moolreChannel_(phone, network) {
  var n = String(network || '').toUpperCase();
  if (n === 'MTN' || n === 'TELECEL' || n === 'AT') return n;
  var pre = _toLocalPhone_(phone).slice(1, 3);
  if (['24', '25', '53', '54', '55', '59'].indexOf(pre) !== -1) return 'MTN';
  if (['20', '50'].indexOf(pre) !== -1) return 'TELECEL';
  if (['26', '27', '56', '57'].indexOf(pre) !== -1) return 'AT';
  return '';
}

function _moolrePost_(path, body, idemKey) {
  var cfg = _moolreCfg_();
  var headers = { 'X-API-USER': cfg.user, 'X-API-PUBKEY': cfg.pubkey };
  if (idemKey) headers['Idempotency-Key'] = String(idemKey).slice(0, 120);
  var res = UrlFetchApp.fetch(cfg.base + path, {
    method: 'post', contentType: 'application/json', headers: headers,
    payload: JSON.stringify(body), muteHttpExceptions: true
  });
  var text = res.getContentText();
  var json = null;
  try { json = JSON.parse(text); } catch (e) {}
  return { http: res.getResponseCode(), json: json, text: text };
}

// Starts a collection. Returns one of
//   { state:'started' }              prompt sent to the payer's phone
//   { state:'otp' }                  first payment from this number: an SMS code must be entered
//   { state:'duplicate' }            reference already used (retry with a new one)
//   { state:'error', message }       anything else
function _momoStart_(referenceId, phone, amount, otp, network, note) {
  var cfg = _moolreCfg_();
  if (!cfg.user || !cfg.pubkey || !cfg.account) {
    console.log('Moolre collection: MOOLRE_API_USER / MOOLRE_PUBKEY / MOOLRE_ACCOUNT not set.');
    return { state: 'error', message: 'Mobile Money payments are not set up yet. Please contact your admin.' };
  }
  var channel = _moolreChannel_(phone, network);
  if (!channel) return { state: 'error', message: 'Choose the network for this number (MTN, Telecel or AT).' };
  var body = {
    type: 1, channel: channel, currency: 'GHS',
    payer: _toLocalPhone_(phone),
    amount: (Math.round(parseFloat(amount) * 100) / 100).toFixed(2),
    externalref: referenceId,
    reference: String(note || 'StackUp Nest').slice(0, 60),
    accountnumber: cfg.account
  };
  if (otp) body.otpcode = String(otp).trim();
  var r = _moolrePost_('/open/transact/payment', body, referenceId + (otp ? '-otp' : ''));
  var j = r.json;
  if (!j) { console.log('Moolre payment: bad response HTTP ' + r.http + ' ' + r.text); return { state: 'error', message: 'Payment request could not be started. Please try again.' }; }
  var code = String(j.code || '');
  console.log('Moolre payment reply (HTTP ' + r.http + ', ' + channel + ', ref ' + referenceId + '): ' + r.text);
  if (code === 'TP17' && otp) return _momoStart_(referenceId, phone, amount, '', network, note); // number verified: send the real request now
  if (code === 'TP14') return { state: 'otp' };
  if (code === 'TP13') return { state: 'duplicate' };
  if (code === 'TR099') return { state: 'started' };
  console.log('Moolre payment not started (HTTP ' + r.http + ', env ' + (cfg.sandbox ? 'sandbox' : 'live') + '): ' + r.text);
  var friendly = {
    TP15: 'That verification code is not correct. Please check it and try again.',
    TP16: 'That verification code has expired. Tap Pay Now to get a new one.'
  };
  return { state: 'error', code: code, raw: String(j.message || ''), message: friendly[code] || 'We could not start this payment. Please try again, or contact your admin if it keeps happening.' };
}

// Runs a request with an optional OTP; if the reference was already consumed by
// the OTP-triggering call, retries once with a fresh one.
// Returns { state, referenceId, message }.
function _momoStartWithOtp_(refIn, phone, amount, otp, network, note) {
  var ref = refIn || Utilities.getUuid();
  var r = _momoStart_(ref, phone, amount, otp, network, note);
  if (r.state === 'duplicate') { ref = Utilities.getUuid(); r = _momoStart_(ref, phone, amount, otp, network, note); }
  r.referenceId = ref;
  return r;
}

// ── Payment log ──────────────────────────────────────────────────────────
// One row per payment attempt in the MOMO_LOG sheet, updated in place as the
// payment moves: OTP_REQUIRED → PENDING → SUCCESSFUL / FAILED / EXPIRED /
// ERROR / PAID_NOT_RECORDED. Logging must never break a payment, so every
// failure here is swallowed.
var MOMO_LOG_HEADERS = ['Updated', 'Reference', 'Member ID', 'Type', 'Amount (GHS)', 'Phone', 'Network', 'Status', 'Detail', 'Started'];
function _maskPhone_(phone) {
  var p = _toLocalPhone_(phone);
  return p.length >= 8 ? p.slice(0, 3) + '****' + p.slice(-3) : '';
}
function _momoLog_(ref, f) {
  try {
    if (!ref) return;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName('MOMO_LOG');
    if (!sh) {
      sh = ss.insertSheet('MOMO_LOG');
      sh.appendRow(MOMO_LOG_HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, MOMO_LOG_HEADERS.length).setFontWeight('bold');
    }
    var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    var hit = sh.getLastRow() > 1
      ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).createTextFinder(String(ref)).matchEntireCell(true).findNext() : null;
    var map = { memberId: 2, type: 3, amount: 4, phone: 5, network: 6, status: 7, detail: 8 };
    if (hit) {
      var row = hit.getRow();
      var cur = sh.getRange(row, 1, 1, MOMO_LOG_HEADERS.length).getValues()[0];
      cur[0] = now;
      for (var k in map) if (f[k] !== undefined && f[k] !== '') cur[map[k]] = f[k];
      sh.getRange(row, 1, 1, MOMO_LOG_HEADERS.length).setValues([cur]);
    } else {
      sh.appendRow([now, String(ref), f.memberId || '', f.type || '', f.amount || '', f.phone || '', f.network || '', f.status || '', f.detail || '', now]);
    }
  } catch (e) { console.log('_momoLog_: ' + e.message); }
}

// ── Admin email on each MoMo payment ─────────────────────────────────────
// Goes to ADMIN_EMAIL. Never blocks or undoes a payment if sending fails.
function _momoMemberName_(memberId) {
  try {
    var d = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('MEMBERS').getDataRange().getValues();
    for (var i = 1; i < d.length; i++) if (String(d[i][0]).trim() === String(memberId).trim()) return String(d[i][1] || '');
  } catch (e) {}
  return '';
}
function _notifyAdminMomo_(ok, type, memberId, amount, ref, note) {
  try {
    var name = _momoMemberName_(memberId);
    var amt = 'GHS ' + (parseFloat(amount) || 0).toFixed(2);
    var when = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
    var subject = (ok ? 'MoMo payment received – ' : 'ACTION NEEDED: MoMo payment not recorded – ') + amt + ' from ' + (name || memberId);
    var body = (ok ? 'A member just paid through the portal.' : 'Moolre took this payment but it could not be written to the sheet. Please record it manually.') +
      '\n\nMember: ' + (name ? name + ' (' + memberId + ')' : memberId) +
      '\nFor: ' + type +
      '\nAmount: ' + amt +
      '\nTime: ' + when +
      '\nReference: ' + ref + (note ? '\n\n' + note : '') +
      '\n\nFull history is in the MOMO_LOG sheet.';
    GmailApp.sendEmail(ADMIN_EMAIL, subject, body, { name: 'StackUp Nest' });
  } catch (e) { console.log('_notifyAdminMomo_: ' + e.message); }
}

// Status of one collection: 'SUCCESSFUL' | 'FAILED' | 'PENDING', plus reason.
// Anything unclear stays PENDING so a slow confirmation is never lost.
function _momoRequestStatus_(referenceId) {
  var cfg = _moolreCfg_();
  var r = _moolrePost_('/open/transact/status', { type: 1, idtype: 1, id: referenceId, accountnumber: cfg.account });
  var j = r.json, d = j && j.data;
  var detail = 'HTTP ' + r.http + (j ? ' status=' + j.status + ' code=' + (j.code || '') + ' msg=' + (j.message || '') : ' ' + String(r.text).slice(0, 120));
  if (d && d.txstatus !== undefined) detail += ' txstatus=' + d.txstatus;
  console.log('Moolre status ' + referenceId + ': ' + detail);
  if (!d || d.txstatus === undefined || d.txstatus === null) return { status: 'PENDING', reason: '', detail: detail };
  if (d.externalref && String(d.externalref) !== String(referenceId)) return { status: 'PENDING', reason: '', detail: detail };
  var t = Number(d.txstatus);
  if (t === 1) return { status: 'SUCCESSFUL', reason: '', amount: parseFloat(d.amount) || 0 };
  if (t === 2) return { status: 'FAILED', reason: j.message || 'The payment was declined or cancelled.' };
  return { status: 'PENDING', reason: '', detail: detail };
}

// Writes a confirmed contribution exactly once. The pending record is
// removed inside the lock before writing, so overlapping polls (or the
// hourly reconciler) can never write the same payment twice. A write that
// fails after MTN confirmed is logged for the admin instead of vanishing.
function _settleMomoContribution_(referenceId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var pending = _getAndClearMomoPending_('MOMO_PENDING_' + referenceId);
    if (!pending) return false;
    try {
      _writeMomoContribution_(pending.memberId, pending.amount);
      _momoLog_(referenceId, { status: 'SUCCESSFUL', detail: 'Paid and recorded in CONTRIBUTIONS' });
      _notifyAdminMomo_(true, 'Savings contribution', pending.memberId, pending.amount, referenceId, '');
    } catch (e) {
      _momoLog_(referenceId, { status: 'PAID_NOT_RECORDED', detail: 'Paid at Moolre but not recorded: ' + e.message });
      _notifyAdminMomo_(false, 'Savings contribution', pending.memberId, pending.amount, referenceId, 'Error: ' + e.message);
      _logMomoWriteFailure_('MoMo Contribution', pending.memberId, '', parseFloat(pending.amount) || 0,
        'Confirmed by Moolre (ref ' + referenceId + ') but could not be recorded: ' + e.message + '. Record it manually.');
    }
    return true;
  } finally {
    lock.releaseLock();
  }
}

// ── Pending-payment storage ──────────────────────────────────────────────
// PropertiesService, not CacheService. A MoMo payment can complete on
// MTN's side and the confirming poll finds nothing to write if the
// pending-payment record it depends on silently failed to persist —
// CacheService.put() can do that without throwing, which is how member
// login sessions failed the same way elsewhere in this project. Shared by
// both MomoContribution.gs and MomoRepayment.gs (same Apps Script project,
// different key prefixes). Properties have no built-in TTL, so a manual
// createdAt timestamp stands in for Cache's TTL.
var MOMO_PENDING_MAX_AGE_MS = 24 * 60 * 60 * 1000; // a day, so the hourly reconciler can still settle a payment whose browser closed

function _momoPendingProps_() { return PropertiesService.getScriptProperties(); }

function _setMomoPending_(key, data) {
  var props = _momoPendingProps_();
  data.createdAt = Date.now();
  var payload = JSON.stringify(data);
  props.setProperty(key, payload);
  var ok = props.getProperty(key) === payload; // read-back guard
  _cleanupStaleMomoPending_(props);
  return ok;
}

function _getAndClearMomoPending_(key) {
  var props = _momoPendingProps_();
  var raw = props.getProperty(key);
  if (!raw) return null;
  props.deleteProperty(key);
  try { return JSON.parse(raw); } catch (e) { return null; }
}

function _cleanupStaleMomoPending_(props) {
  try {
    var all = props.getProperties();
    var now = Date.now();
    for (var k in all) {
      if (k.indexOf('MOMO_PENDING_') !== 0 && k.indexOf('MOMOREP_PENDING_') !== 0) continue;
      try {
        var d = JSON.parse(all[k]);
        if (!d.createdAt || (now - d.createdAt) > MOMO_PENDING_MAX_AGE_MS) {
          _momoLog_(k.replace('MOMOREP_PENDING_', '').replace('MOMO_PENDING_', ''), { status: 'EXPIRED', detail: 'No confirmation from Moolre within 24 hours' });
          props.deleteProperty(k);
        }
      } catch (e) { props.deleteProperty(k); }
    }
  } catch (e) { Logger.log('_cleanupStaleMomoPending: ' + e.message); }
}

// ── Step 1: trigger MoMo payment prompt ──
// Called from the Savings tab. Does NOT write to CONTRIBUTIONS yet —
// only after checkMomoContributionStatus() confirms SUCCESSFUL.
// otp / network / refId are filled in by the screen on the second call when
// Moolre asks the payer to verify their number first.
function requestMomoContribution(sessionToken, memberId, amount, phone, otp, network, refId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    if (!amount || parseFloat(amount) <= 0) return { success: false, error: 'Enter a valid amount.' };
    if (!phone || phone.replace(/\D/g, '').length < 9) return { success: false, error: 'Enter a valid MoMo number.' };

    var r = _momoStartWithOtp_(refId, phone, amount, otp, network, 'Savings ' + memberId);
    var lg = { memberId: memberId, type: 'Savings', amount: parseFloat(amount), phone: _maskPhone_(phone), network: _moolreChannel_(phone, network) };
    if (r.state === 'otp') { lg.status = 'OTP_REQUIRED'; lg.detail = 'Verification code sent to payer'; _momoLog_(r.referenceId, lg); return { success: false, otpRequired: true, referenceId: r.referenceId }; }
    if (r.state !== 'started') { lg.status = 'ERROR'; lg.detail = (r.code || '') + ' ' + (r.raw || r.message || ''); _momoLog_(r.referenceId, lg); }
    if (r.state !== 'started') return { success: false, error: r.message || 'Payment request could not be started. Please try again or contact support.' };

    // Save pending payment details so we can write the row once confirmed.
    var stored = _setMomoPending_('MOMO_PENDING_' + r.referenceId, { memberId: memberId, amount: amount, phone: phone });
    lg.status = stored ? 'PENDING' : 'ERROR'; lg.detail = stored ? 'Prompt sent; waiting for approval' : 'Could not save pending record'; _momoLog_(r.referenceId, lg);
    if (!stored) {
      return { success: false, error: 'Could not save the pending payment record. Please try again — do not complete the MoMo prompt if you see this.' };
    }
    return { success: true, referenceId: r.referenceId };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Step 2: poll payment status ──
// Frontend calls this every ~3s. On SUCCESSFUL, writes the
// CONTRIBUTIONS row automatically (once only, via cache check).
function checkMomoContributionStatus(sessionToken, memberId, referenceId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };

    var st = _momoRequestStatus_(referenceId);

    if (st.status === 'SUCCESSFUL') {
      _settleMomoContribution_(referenceId);
      return { success: true, status: 'SUCCESSFUL' };
    }

    if (st.status === 'FAILED') {
      _getAndClearMomoPending_('MOMO_PENDING_' + referenceId);
      _momoLog_(referenceId, { status: 'FAILED', detail: st.reason || 'Declined or cancelled' });
      return { success: true, status: 'FAILED', reason: st.reason || 'Payment failed.' };
    }

    return { success: true, status: 'PENDING', detail: st.detail || '' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Writes a confirmed MoMo payment into CONTRIBUTIONS ──
function _writeMomoContribution_(memberId, amount) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
  var membersSheet = ss.getSheetByName('MEMBERS');
  var membersData = membersSheet.getDataRange().getValues();
  var memberName = '';
  var memberRow = -1;
  for (var m = 1; m < membersData.length; m++) {
    if (String(membersData[m][0]).trim() === memberId) { memberName = membersData[m][1]; memberRow = m; break; }
  }

  var contributionId = _autoGenerateId_(contribSheet, 'CON-', 1);
  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  contribSheet.appendRow([
    contributionId,   // A - ID
    now,              // B - Date
    memberId,         // C - Member ID
    memberName,       // D - Member Name
    parseFloat(amount), // E - Amount
    'MoMo',           // F - Payment Method
    'Paid via Member Portal (MoMo)', // G - Notes
    '',               // H - (unused)
    false,            // I - Voided
    ''                // J - Void Reason
  ]);

  if (memberRow !== -1) {
    // Recomputed from the CONTRIBUTIONS sheet, not "current value + amount"
    // — an incremental add is only safe if nothing else can write this
    // same cell concurrently, but an admin recording a contribution for
    // this member in the separate Admin Dashboard project (whose lock
    // doesn't cover this one) could land at the same moment, and whichever
    // write lands second would silently overwrite the first's addition.
    // Recomputing from source sidesteps that: appendRow() has no such
    // race, so the total is always correct regardless of timing.
    var newTotal = _sumMemberContributions_(memberId);
    membersSheet.getRange(memberRow + 1, 7).setValue(newTotal); // col G = Total Contributions
  }

  _logMemberAction_(memberId, memberName, 'MoMo Contribution', contributionId + ' — GHS ' + parseFloat(amount).toFixed(2));

  // Confirmation to the member, same as an admin-recorded contribution.
  // Never lets a messaging problem undo a payment that is already recorded.
  if (memberRow !== -1) {
    var amt = parseFloat(amount);
    var mPhone = membersData[memberRow][2], mEmail = membersData[memberRow][4];
    try {
      if (mPhone) {
        _sendSms_(mPhone, _pickVariant_([
          'Contribution of GHS ' + amt.toFixed(2) + ' received via MoMo on ' + now + ' (Ref: ' + contributionId + '). Thank you!',
          'We\'ve received your GHS ' + amt.toFixed(2) + ' contribution (MoMo, ' + now + '). Ref: ' + contributionId + '. Thanks for saving with us!'
        ]), 'MoMo Contribution Confirmation', memberId, 'Member (self-service)');
      }
    } catch (e) { console.log('MoMo contribution SMS failed: ' + e.message); }
    try {
      if (mEmail) {
        sendContributionReceiptEmail_({ email: mEmail, name: memberName, memberId: memberId,
          contributionId: contributionId, date: now, amount: amt, paymentMethod: 'Mobile Money',
          notes: 'Paid via Member Portal' });
      }
    } catch (e2) { console.log('MoMo contribution email failed: ' + e2.message); }
  }
}

// Live total of a member's non-voided contributions — mirrors
// AdminPortal.gs's identical function (separate Apps Script project, so
// duplicated rather than shared — keep both in sync).
function _sumMemberContributions_(memberId) {
  var data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('CONTRIBUTIONS').getDataRange().getValues();
  var sum = 0;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim() === memberId && data[i][8] !== true && data[i][8] !== 'TRUE') {
      sum += parseFloat(data[i][4]) || 0;
    }
  }
  return Math.round(sum * 100) / 100;
}

// ── Hourly reconciler ─────────────────────────────────────────────────────────
// A payment is normally written while the member's screen polls for its
// status. If they close the app first, the money has moved but nothing was
// recorded. This job re-checks every pending request and settles it.
function reconcileMomoPayments(e) {
  _assertTriggerContext_(e, 'reconcileMomoPayments');
  var props = _momoPendingProps_(), all = props.getProperties(), done = 0;
  Object.keys(all).forEach(function(k) {
    var isContrib = k.indexOf('MOMO_PENDING_') === 0, isRepay = k.indexOf('MOMOREP_PENDING_') === 0;
    if (!isContrib && !isRepay) return;
    var ref = k.replace(isContrib ? 'MOMO_PENDING_' : 'MOMOREP_PENDING_', '');
    try {
      var st = _momoRequestStatus_(ref);
      if (st.status === 'SUCCESSFUL') {
        if (isContrib) { if (_settleMomoContribution_(ref)) done++; }
        else if (_settleMomoRepayment_(ref)) done++;
      } else if (st.status === 'FAILED') {
        _momoLog_(ref, { status: 'FAILED', detail: st.reason || 'Declined or cancelled' });
        props.deleteProperty(k);
      }
    } catch (err) { Logger.log('reconcileMomoPayments ' + k + ': ' + err.message); }
  });
  if (done) Logger.log('reconcileMomoPayments settled ' + done + ' payment(s).');
  return done;
}
