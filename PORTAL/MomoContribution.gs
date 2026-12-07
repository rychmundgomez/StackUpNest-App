// MoMo Contribution Payments — lets a member pay their savings
// contribution directly via MTN MoMo from the portal.
//   1. requestMomoContribution() triggers the MoMo prompt
//   2. Frontend polls checkMomoContributionStatus() every few seconds
//   3. On SUCCESSFUL, the contribution row is written automatically

// ── CONFIG — pulled from Script Properties ──
var _MOMO_SP = PropertiesService.getScriptProperties();
var MOMO_SUBSCRIPTION_KEY = _MOMO_SP.getProperty('MOMO_SUBSCRIPTION_KEY') || '';
var MOMO_API_USER         = _MOMO_SP.getProperty('MOMO_API_USER') || '';
var MOMO_API_KEY          = _MOMO_SP.getProperty('MOMO_API_KEY') || '';
var MOMO_BASE_URL = 'https://sandbox.momodeveloper.mtn.com'; // switch to https://proxy.momoapi.mtn.com when live
var MOMO_TARGET_ENV = 'sandbox'; // change when live

// MoMo needs the full MSISDN with country code (e.g. 233244123456) —
// separate from _normalizePhone() elsewhere, which strips it for login.
// Sandbox test numbers are used as-given, not reformatted.
function _toMomoMsisdn_(phone) {
  var p = String(phone).replace(/\D/g, '');
  if (MOMO_TARGET_ENV === 'sandbox') return p;
  if (p.indexOf('233') === 0) return p;
  if (p.indexOf('0') === 0) return '233' + p.slice(1);
  return '233' + p;
}

function _getMomoAccessToken_() {
  // MTN tokens last about an hour; reuse one for 50 minutes instead of
  // fetching a new token on every 3-second status poll.
  var cache = CacheService.getScriptCache();
  var cached = cache.get('MOMO_ACCESS_TOKEN');
  if (cached) return cached;
  var url = MOMO_BASE_URL + '/collection/token/';
  var credentials = Utilities.base64Encode(MOMO_API_USER + ':' + MOMO_API_KEY);
  var options = {
    method: 'post',
    headers: {
      'Authorization': 'Basic ' + credentials,
      'Ocp-Apim-Subscription-Key': MOMO_SUBSCRIPTION_KEY
    },
    muteHttpExceptions: true
  };
  var response = UrlFetchApp.fetch(url, options);
  var data = JSON.parse(response.getContentText());
  if (!data.access_token) throw new Error('Failed to get MoMo token: ' + response.getContentText());
  try { cache.put('MOMO_ACCESS_TOKEN', data.access_token, 3000); } catch (e) {}
  return data.access_token;
}

// Status of one request-to-pay: 'SUCCESSFUL' | 'FAILED' | 'PENDING', plus reason.
function _momoRequestStatus_(referenceId) {
  var token = _getMomoAccessToken_();
  var response = UrlFetchApp.fetch(MOMO_BASE_URL + '/collection/v1_0/requesttopay/' + referenceId, {
    method: 'get',
    headers: {
      'Authorization': 'Bearer ' + token,
      'X-Target-Environment': MOMO_TARGET_ENV,
      'Ocp-Apim-Subscription-Key': MOMO_SUBSCRIPTION_KEY
    },
    muteHttpExceptions: true
  });
  var data = JSON.parse(response.getContentText());
  return { status: data.status || 'PENDING', reason: data.reason ? data.reason.message : '' };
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
    } catch (e) {
      _logMomoWriteFailure_('MoMo Contribution', pending.memberId, '', parseFloat(pending.amount) || 0,
        'Confirmed by MTN (ref ' + referenceId + ') but could not be recorded: ' + e.message + '. Record it manually.');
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
        if (!d.createdAt || (now - d.createdAt) > MOMO_PENDING_MAX_AGE_MS) props.deleteProperty(k);
      } catch (e) { props.deleteProperty(k); }
    }
  } catch (e) { Logger.log('_cleanupStaleMomoPending: ' + e.message); }
}

// ── Step 1: trigger MoMo payment prompt ──
// Called from the Savings tab. Does NOT write to CONTRIBUTIONS yet —
// only after checkMomoContributionStatus() confirms SUCCESSFUL.
function requestMomoContribution(sessionToken, memberId, amount, phone) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };

    if (!amount || parseFloat(amount) <= 0) return { success: false, error: 'Enter a valid amount.' };
    if (!phone || phone.replace(/\D/g, '').length < 9) return { success: false, error: 'Enter a valid MoMo number.' };

    var token = _getMomoAccessToken_();
    var referenceId = Utilities.getUuid();

    var url = MOMO_BASE_URL + '/collection/v1_0/requesttopay';
    var payload = {
      amount: String(amount),
      currency: MOMO_TARGET_ENV === 'sandbox' ? 'EUR' : 'GHS',
      externalId: referenceId,
      payer: { partyIdType: 'MSISDN', partyId: _toMomoMsisdn_(phone) },
      payerMessage: 'StackUp Nest savings contribution',
      payeeNote: 'Savings contribution - ' + memberId
    };

    var options = {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + token,
        'X-Reference-Id': referenceId,
        'X-Target-Environment': MOMO_TARGET_ENV,
        'Ocp-Apim-Subscription-Key': MOMO_SUBSCRIPTION_KEY
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    var response = UrlFetchApp.fetch(url, options);
    var code = response.getResponseCode();
    if (code !== 202) {
      Logger.log('MoMo request failed. Code: ' + code + ' Body: ' + response.getContentText());
      return { success: false, error: 'Payment request could not be started. Please try again or contact support.' };
    }

    // Save pending payment details so we can write the row once confirmed.
    var stored = _setMomoPending_('MOMO_PENDING_' + referenceId, { memberId: memberId, amount: amount, phone: phone });
    if (!stored) {
      return { success: false, error: 'Could not save the pending payment record. Please try again — do not complete the MoMo prompt if you see this.' };
    }

    return { success: true, referenceId: referenceId };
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
      return { success: true, status: 'FAILED', reason: st.reason || 'Payment failed.' };
    }

    return { success: true, status: 'PENDING' };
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

  var contributionId = _autoGenerateId_(contribSheet, 'C-', 1);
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
        props.deleteProperty(k);
      }
    } catch (err) { Logger.log('reconcileMomoPayments ' + k + ': ' + err.message); }
  });
  if (done) Logger.log('reconcileMomoPayments settled ' + done + ' payment(s).');
  return done;
}
