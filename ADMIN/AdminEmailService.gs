// StackUp Nest — AdminEmailService.gs (Admin Project copy)
// Doesn't define _getSetting/_autoGenerateId — those are in AdminPortal.gs
// (using _getSheet()/openById). Defining them here too would let the
// getActiveSpreadsheet() version win and crash.

// Operational alert recipient (backup failures, penalty-run failures).
// Was hard-coded to a personal Gmail address in source, which meant every
// deployment mailed its failures to one individual's inbox and the value could
// not be changed per install. Now read from Script Properties like every other
// setting, with the script owner as a safe fallback.
var ADMIN_EMAIL = (function() {
  try {
    var v = PropertiesService.getScriptProperties().getProperty('ADMIN_ALERT_EMAIL');
    if (v && String(v).trim()) return String(v).trim();
    return Session.getEffectiveUser().getEmail() || '';
  } catch (e) { return ''; }
})();
// LOGO_URL is declared once, in AdminPortal.gs, and shared across this
// project — do NOT redeclare it here (that caused a conflict before).

// ── SMS (Moolre or Arkesel) ───────────────────────────────────────────────
// Sender IDs aren't secrets. API keys are — they live in Script Properties
// ("MOOLRE_VAS_KEY", "ARKESEL_API_KEY"), never in code. Member Portal is a
// separate project and needs the same properties set there too.
// Provider is chosen by the Script Property SMS_PROVIDER ("MOOLRE" or
// "ARKESEL"); anything else, or unset, keeps using Arkesel.
var ARKESEL_SENDER_ID = 'STACKUPNEST';
var MOOLRE_SENDER_ID  = 'STACKUPNEST';   // must be approved in app.moolre.com; override with Script Property MOOLRE_SENDER_ID
var MOOLRE_SMS_URL    = 'https://api.moolre.com/open/sms/send';
var MOOLRE_SMS_STATUS_URL = 'https://api.moolre.com/open/sms/status';
var MOOLRE_REF_PREFIX = 'MLR-';          // our own message refs; tells delivery lookups which provider a row belongs to

// Sends one SMS via the configured provider. Never throws — a bad
// number or down provider can't crash the admin action that triggered it.
// Picks a message at random from a few phrasings.
function _pickVariant_(variants) {
  return variants[Math.floor(Math.random() * variants.length)];
}

// Normalises to E.164 digits WITHOUT assuming Ghana.
// The old code did '233' + _normalizePhone(phone), and _normalizePhone strips any
// country code - so a Nigerian or UK number was rewritten into a *valid but
// completely different* Ghanaian number, and loan balances were texted to a
// stranger. Numbers already carrying an international prefix are now preserved,
// and only local-format numbers get the default country code.
var SMS_DEFAULT_COUNTRY_CODE = '233';

function _toE164_(phone) {
  var raw = String(phone == null ? '' : phone).trim();
  var digits = raw.replace(/[^\d+]/g, '');
  if (digits.indexOf('+') === 0) {
    digits = digits.replace(/\D/g, '');
    return (digits.length >= 10 && digits.length <= 15) ? digits : null;
  }
  digits = digits.replace(/\D/g, '');
  if (!digits) return null;
  // Already prefixed with the default country code.
  if (digits.indexOf(SMS_DEFAULT_COUNTRY_CODE) === 0 && digits.length === (SMS_DEFAULT_COUNTRY_CODE.length + 9)) return digits;
  // Local format: 0XXXXXXXXX (10 digits) or XXXXXXXXX (9 digits).
  if (digits.length === 10 && digits.indexOf('0') === 0) return SMS_DEFAULT_COUNTRY_CODE + digits.substring(1);
  if (digits.length === 9) return SMS_DEFAULT_COUNTRY_CODE + digits;
  // Anything else already looks international - pass through if plausible.
  if (digits.length >= 11 && digits.length <= 15) return digits;
  return null;
}

function _smsProvider_() {
  var p = String(PropertiesService.getScriptProperties().getProperty('SMS_PROVIDER') || '').trim().toUpperCase();
  return p === 'MOOLRE' ? 'MOOLRE' : 'ARKESEL';
}

// Moolre: POST /open/sms/send, key in X-API-VASKEY, one message per call.
// Success is {"status":1,"code":"SMS01"}. Errors also come back as HTTP 200,
// so the body's status decides, not the HTTP code. The ref we send is what
// the delivery report later looks up.
function _smsViaMoolre_(to, message) {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('MOOLRE_VAS_KEY');
  if (!key) {
    Logger.log('_sendSms: MOOLRE_VAS_KEY not set in Script Properties - skipping SMS.');
    return { ok: false, notConfigured: true, error: 'SMS not configured (missing Moolre key).' };
  }
  var ref = MOOLRE_REF_PREFIX + Utilities.getUuid();
  var req = {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'X-API-VASKEY': key },
    payload: JSON.stringify({
      type: 1,
      senderid: props.getProperty('MOOLRE_SENDER_ID') || MOOLRE_SENDER_ID,
      messages: [{ recipient: to, message: message, ref: ref }]
    })
  };
  var response = UrlFetchApp.fetch(MOOLRE_SMS_URL, req);
  if ([502, 503, 504, 520, 521, 522, 523, 525, 526, 527].indexOf(response.getResponseCode()) !== -1) {
    Utilities.sleep(2500);
    response = UrlFetchApp.fetch(MOOLRE_SMS_URL, req);
  }
  var code = response.getResponseCode(), body = response.getContentText();
  if (code !== 200) {
    Logger.log('_sendSms Moolre HTTP ' + code + ': ' + body);
    return { ok: false, error: code === 524
      ? 'Provider timed out (HTTP 524). The text may still have been delivered; check Delivery before resending.'
      : 'SMS provider returned HTTP ' + code };
  }
  var parsed = null;
  try { parsed = JSON.parse(body); } catch (e) {}
  if (parsed && Number(parsed.status) === 1) return { ok: true, ref: ref };
  Logger.log('_sendSms Moolre error: ' + body);
  var why = parsed && parsed.message ? String(parsed.message) : ('Unexpected SMS response: ' + body);
  if (parsed && parsed.code === 'ASMS07') why = 'Sender ID is not approved. Set it up in app.moolre.com.';
  return { ok: false, error: why };
}

// Arkesel v2: POST/JSON, key in a header, recipients is an array.
function _smsViaArkesel_(to, message) {
  var apiKey = PropertiesService.getScriptProperties().getProperty('ARKESEL_API_KEY');
  if (!apiKey) {
    Logger.log('_sendSms: ARKESEL_API_KEY not set in Script Properties - skipping SMS.');
    return { ok: false, notConfigured: true, error: 'SMS not configured (missing API key).' };
  }
  var smsReq = {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'api-key': apiKey },
    payload: JSON.stringify({ sender: ARKESEL_SENDER_ID, message: message, recipients: [to] })
  };
  var response = UrlFetchApp.fetch('https://sms.arkesel.com/api/v2/sms/send', smsReq);
  // 502/503/504 and Cloudflare 520-523/525-527 mean the gateway failed before
  // the provider processed the message, so one quick retry is safe. 524 (the
  // provider took too long) is NOT retried: the text may already be on its way
  // and a retry could send it twice.
  if ([502, 503, 504, 520, 521, 522, 523, 525, 526, 527].indexOf(response.getResponseCode()) !== -1) {
    Utilities.sleep(2500);
    response = UrlFetchApp.fetch('https://sms.arkesel.com/api/v2/sms/send', smsReq);
  }
  var code = response.getResponseCode(), body = response.getContentText();
  if (code !== 200) {
    Logger.log('_sendSms HTTP ' + code + ': ' + body);
    return { ok: false, error: code === 524
      ? 'Provider timed out (HTTP 524). The text may still have been delivered; check Delivery before resending.'
      : 'SMS provider returned HTTP ' + code };
  }
  var parsed = null;
  try { parsed = JSON.parse(body); } catch (e) {}
  if (parsed && String(parsed.status).toLowerCase() === 'success') return { ok: true, ref: _smsProviderRef_(parsed) };
  Logger.log('_sendSms provider error: ' + body);
  return { ok: false, error: (parsed && parsed.message) ? parsed.message : ('Unexpected SMS response: ' + body) };
}

// logText (optional) replaces the message in the communications log, so a
// one-time code is never readable there.
function _sendSms_(toPhone, message, context, memberId, sentBy, recipientNameOverride, logText) {
  try {
    var to = _toE164_(toPhone);
    if (!to) {
      Logger.log('_sendSms: unusable phone "' + toPhone + '"');
      _recordSmsFailure_(context, toPhone, memberId, 'Unusable phone number');
      return { success: false, error: 'Invalid phone number: ' + toPhone };
    }
    var res = (_smsProvider_() === 'MOOLRE') ? _smsViaMoolre_(to, message) : _smsViaArkesel_(to, message);
    if (!res.ok) {
      if (!res.notConfigured) _recordSmsFailure_(context, toPhone, memberId, res.error);
      return { success: false, error: res.error };
    }
    var _who = _resolveRecipientForLog_(memberId, toPhone, recipientNameOverride);
    _logCommunication_('SMS', _who.name, _who.type, toPhone, '', logText || message, context || '', sentBy, res.ref);
    return { success: true, ref: res.ref };
  } catch (err) {
    Logger.log('_sendSms exception: ' + err.message);
    _recordSmsFailure_(context, toPhone, memberId, err.message);
    return { success: false, error: err.message };
  }
}

// Pulls the provider's message reference out of a v2 send response so the
// Delivery report can look the message up later. Tolerant of the shapes the
// API has used (data as array or object, id or reference); '' if none found.
function _smsProviderRef_(parsed) {
  try {
    if (!parsed) return '';
    var d = parsed.data;
    if (Array.isArray(d)) d = d[0];
    var r = (d && (d.id || d.reference || d.request_id || d.message_id)) || parsed.id || parsed.reference || '';
    return r ? String(r) : '';
  } catch (e) { return ''; }
}

// SMS is the ONLY channel non-member borrowers have on file, yet failures used to
// be discarded entirely - callers ignore _sendSms()'s return value and there was
// no SMS equivalent of the email-failure banner. Failures now land in the same
// place, so the dashboard surfaces them.
function _recordSmsFailure_(context, phone, memberId, errorMessage) {
  try {
    _logEmailFailure_('SMS' + (context ? (' — ' + context) : ''), String(phone || 'unknown'), memberId || '', errorMessage);
  } catch (e) { Logger.log('_recordSmsFailure could not be logged: ' + e.message); }
}

function checkSmsBalance(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    if (_smsProvider_() === 'MOOLRE') return { success: false, error: 'SMS balance is not shown in the app for Moolre. Check it at app.moolre.com.' };
    var apiKey = PropertiesService.getScriptProperties().getProperty('ARKESEL_API_KEY');
    if (!apiKey) return { success: false, error: 'SMS not configured (missing API key).' };
    var url = 'https://sms.arkesel.com/sms/api?action=check-balance&api_key=' + encodeURIComponent(apiKey) + '&response=json';
    var response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    var body = response.getContentText();
    var parsed = null;
    try { parsed = JSON.parse(body); } catch (e) {}
    if (!parsed) return { success: false, error: 'Unexpected response: ' + body };
    return { success: true, balance: parsed.data ? parsed.data.sms_balance : parsed.balance, raw: parsed };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Shared template helpers ──────────────────────────────────────────────────

function _emailHeader_() {
  return (
    '<div style="background:#ffffff;padding:26px 32px 22px;text-align:center;border-bottom:3px solid #16b877;">' +
      '<img src="' + LOGO_URL + '" alt="StackUp Nest" width="170" style="height:auto;width:170px;max-width:70%;display:inline-block;border:0;" />' +
    '</div>'
  );
}

function _emailFooter_() {
  return (
    '<div style="background:#f0f2f5;padding:20px 28px;text-align:center;border-top:1px solid #dde3ea;">' +
      '<p style="margin:0;font-size:12px;line-height:1.7;color:#666666;font-family:Arial,sans-serif;">' +
        'StackUp Nest &nbsp;|&nbsp; This is an automated message &nbsp;|&nbsp; ' +
        'You are receiving this because you are a StackUp Nest member. ' +
        'Reply "STOP" to stop receiving group announcements &nbsp;|&nbsp; ' +
        'Ameriya Junction, Accra, Ghana.' +
      '</p>' +
    '</div>'
  );
}

function _emailDivider_() {
  return '<hr style="border:none;border-top:1px solid #e3e8ee;margin:24px 0;" />';
}

function _wrapEmail_(bodyHtml) {
  return (
    '<!DOCTYPE html><html><body style="margin:0;padding:0;background:#f0f2f5;">' +
    '<div style="max-width:600px;margin:32px auto;background:#fff;border-radius:8px;' +
         'overflow:hidden;box-shadow:0 2px 12px rgba(0,0,0,0.08);">' +
      _emailHeader_() +
      '<div style="padding:32px;">' + bodyHtml + '</div>' +
      _emailFooter_() +
    '</div></body></html>'
  );
}

// Escapes text for email HTML. Member-supplied values (names, notes) must
// not be able to inject markup into emails sent from the group's address.
function _e_(v) {
  return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
// Marks a value as trusted HTML built by this file (a badge, a link).
function _html_(s) { return { __html: String(s) }; }

function _infoRow_(label, value) {
  value = (value && value.__html !== undefined) ? value.__html : _e_(value);
  return (
    '<tr>' +
      '<td style="padding:8px 12px;font-weight:600;color:#555;font-family:Arial,sans-serif;' +
           'font-size:13px;white-space:nowrap;background:#f8f9fa;">' + label + '</td>' +
      '<td style="padding:8px 12px;color:#1a1a2e;font-family:Arial,sans-serif;font-size:13px;">' +
           value + '</td>' +
    '</tr>'
  );
}

function _infoTable_(rows) {
  var trs = rows.map(function(r) { return _infoRow_(r[0], r[1]); }).join('');
  return (
    '<table style="width:100%;border-collapse:collapse;border:1px solid #e0e0e0;' +
         'border-radius:6px;overflow:hidden;margin-top:16px;">' +
      trs +
    '</table>'
  );
}

function _heading_(text) {
  return '<h2 style="margin:0 0 8px;color:#1a1a2e;font-family:Arial,sans-serif;font-size:20px;">' +
    _e_(text) + '</h2>';
}

function _subText_(text) {
  return '<p style="margin:4px 0 0;color:#666;font-family:Arial,sans-serif;font-size:14px;">' +
    _e_(text) + '</p>';
}

function _badge_(text, color) {
  return '<span style="display:inline-block;padding:4px 12px;background:' + color +
    ';color:#fff;border-radius:20px;font-size:12px;font-weight:600;font-family:Arial,sans-serif;">' +
    text + '</span>';
}

function _formatGHS_(amount) {
  return 'GHS ' + parseFloat(amount).toLocaleString('en-GH', {minimumFractionDigits:2, maximumFractionDigits:2});
}

// _formatDate is safe here — no spreadsheet access
function _formatDate_(value) {
  if (!value) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'dd MMM yyyy');
  }
  try {
    return Utilities.formatDate(new Date(value), Session.getScriptTimeZone(), 'dd MMM yyyy');
  } catch(e) {
    return String(value);
  }
}

// ── 1. Onboarding Email ──────────────────────────────────────────────────────

function sendOnboardingEmail_(memberData) {
  var firstName = memberData.name.split(' ')[0];
  var portalUrl = memberData.portalUrl || '';
  var body = (
    _heading_('Welcome to StackUp Nest, ' + firstName + '!') +
    _subText_('Your membership has been activated. Here is how to log in to the Member Portal.') +
    _emailDivider_() +
    _infoTable_([
      ['Full Name',    memberData.name],
      ['Phone Number', memberData.phone],
      ['Portal URL',   _html_('<a href="' + _e_(portalUrl) + '" style="color:#1565c0;">' + _e_(portalUrl) + '</a>')]
    ]) +
    _emailDivider_() +
    '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
      'Log in using your <strong>Phone Number</strong> and the <strong>Member ID</strong> sent to you by SMS, then change it to your own PIN when you first sign in. Keep it private.' +
    '</p>'
  );
  GmailApp.sendEmail(memberData.email, 'Welcome to StackUp Nest, ' + firstName + '!', '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', memberData.name, 'Member', memberData.email,
    'Welcome to StackUp Nest, ' + firstName + '!',
    'Welcome email sent — portal login instructions included.',
    'Welcome Email', 'System');
}

// ── 2. Contribution Receipt Email ────────────────────────────────────────────

var _contributionMessages = [
  'Your contribution has been received and recorded successfully.',
  'Great news — your savings are growing! Payment confirmed.',
  'Thank you for staying committed to your financial goals.',
  'Payment received. Every contribution brings you closer to your goals.',
  'Your dedication to saving is inspiring. Payment confirmed!',
  'Contribution logged. You\'re building a stronger financial future.',
  'Well done! Your payment has been recorded successfully.',
  'Another step forward — your contribution has been confirmed.',
  'Payment received and noted. Keep up the great work!',
  'Your contribution is confirmed. Thank you for your commitment!'
];

function sendContributionReceiptEmail_(data) {
  // data: {email, name, memberId, contributionId, amount, paymentMethod, date, notes}
  // The receipt itself is downloaded from the Member Portal, so this email
  // is the confirmation only (no receipt copy, no attachment).
  var esc = function(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  };
  var msg = _contributionMessages[Math.floor(Math.random() * _contributionMessages.length)];
  var firstName = String(data.name || '').split(' ')[0];
  var portalUrl = (typeof MEMBER_PORTAL_URL !== 'undefined' && MEMBER_PORTAL_URL) || '';
  var rows = [
    ['Reference',      esc(data.contributionId)],
    ['Date',           esc(data.date)],
    ['Member',         esc(data.name)],
    ['Payment method', esc(data.paymentMethod)]
  ];
  if (data.notes) rows.push(['Notes', esc(data.notes)]);
  var body = (
    _heading_('Payment confirmed') +
    _subText_((firstName ? 'Hi ' + esc(firstName) + ', ' : '') + msg.charAt(0).toLowerCase() + msg.slice(1)) +
    '<div style="margin:22px 0 4px;padding:22px 16px;background:#eef8f3;border-radius:10px;text-align:center;">' +
      '<div style="font-family:Arial,sans-serif;font-size:11px;letter-spacing:2px;color:#4f6b5d;text-transform:uppercase;">Amount received</div>' +
      '<div style="font-family:Arial,sans-serif;font-size:32px;font-weight:700;color:#0f7f55;margin:6px 0 10px;">' + _formatGHS_(data.amount) + '</div>' +
      _badge_('Paid', '#16a06b') +
    '</div>' +
    _infoTable_(rows) +
    '<p style="font-family:Arial,sans-serif;font-size:13px;color:#666;line-height:1.6;margin:22px 0 0;">' +
      'Need a copy for your records? Download your receipt any time from the ' +
      (portalUrl ? '<a href="' + portalUrl + '" style="color:#0f7f55;font-weight:600;">Member Portal</a>' : 'Member Portal') + '.' +
    '</p>'
  );
  GmailApp.sendEmail(data.email, 'Payment Confirmation – StackUp Nest ' + data.contributionId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, 'Member', data.email,
    'Payment Confirmation – StackUp Nest ' + data.contributionId,
    _formatGHS_(data.amount) + ' contribution confirmed (Ref: ' + data.contributionId + ') via ' + data.paymentMethod + ' on ' + data.date + '.',
    'Contribution Receipt', 'System');
}

// ── 3. Loan Disbursement Email ────────────────────────────────────────────────

function sendLoanDisbursementEmail_(data) {
  var body = (
    _heading_('Loan Disbursement – ' + data.loanId) +
    _subText_('Your loan has been approved and disbursed. Please review the details below.') +
    _emailDivider_() +
    _infoTable_([
      ['Loan ID',          data.loanId],
      ['Member',           data.name],
      ['Principal Amount', _formatGHS_(data.principal)],
      ['Interest Rate',    data.interestRate + '%'],
      ['Interest Amount',  _formatGHS_(data.interestAmount)],
      ['Total Repayable',  _formatGHS_(data.totalRepayable)],
      ['Due Date',         data.dueDate]
    ]) +
    _emailDivider_() +
    '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
      'Please ensure full repayment by the due date to avoid penalties.' +
    '</p>'
  );
  GmailApp.sendEmail(data.email, 'Loan Disbursement – StackUp Nest ' + data.loanId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, String(data.memberId).indexOf('NM-') === 0 ? 'Non-Member' : 'Member', data.email,
    'Loan Disbursement – StackUp Nest ' + data.loanId,
    'Loan ' + data.loanId + ' (' + _formatGHS_(data.principal) + ') disbursed. Total repayable ' + _formatGHS_(data.totalRepayable) + ', due ' + data.dueDate + '.',
    'Loan Disbursement', 'System');
}

// ── 4. Repayment Confirmation Email ──────────────────────────────────────────

function sendRepaymentConfirmationEmail_(data) {
  var body = (
    _heading_('Loan Repayment Received') +
    _subText_('Your repayment has been recorded. Thank you for staying on track.') +
    '<div style="height:18px;line-height:18px;font-size:0;">&nbsp;</div>' +
    _receiptHtml_({ kind: 'repayment', no: data.repaymentId, date: data.date || _formatDate_(new Date()), name: data.name,
                   memberId: data.memberId, amount: data.amountPaid, method: data.paymentMethod || '—',
                   loanId: data.loanId, balance: data.remainingBalance }, {}) +
    '<p style="font-family:Arial,sans-serif;font-size:13px;color:#555;text-align:center;margin-top:18px;">' +
      (parseFloat(data.remainingBalance) > 0
        ? 'You still owe <strong>' + _formatGHS_(data.remainingBalance) + '</strong> on this loan, due <strong>' + data.dueDate + '</strong>.'
        : 'This loan is now fully repaid. Thank you!') +
    '</p>'
  );
  GmailApp.sendEmail(data.email, 'Loan Repayment Received – StackUp Nest ' + data.repaymentId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, String(data.memberId).indexOf('NM-') === 0 ? 'Non-Member' : 'Member', data.email,
    'Loan Repayment Received – StackUp Nest ' + data.repaymentId,
    _formatGHS_(data.amountPaid) + ' repayment on loan ' + data.loanId + ' (Ref: ' + data.repaymentId + '). ' +
      (parseFloat(data.remainingBalance) <= 0 ? 'Loan fully repaid.' : 'Remaining balance: ' + _formatGHS_(data.remainingBalance) + ', due ' + data.dueDate + '.'),
    'Repayment Confirmation', 'System');
}

// ── 5. Penalty Notification Email ────────────────────────────────────────────

function sendPenaltyNotificationEmail_(data) {
  var body = (
    _heading_('Penalty Notice – ' + data.penaltyId) +
    _subText_('A penalty has been applied to your account. Please review the details below.') +
    _emailDivider_() +
    _infoTable_([
      ['Penalty ID',   data.penaltyId],
      ['Member',       data.name],
      ['Penalty Type', data.penaltyType],
      ['Amount',       _formatGHS_(data.amount)],
      ['Date Issued',  data.date],
      ['Status',       _html_(_badge_('UNPAID', '#c62828'))],
      ['Notes',        data.notes || '—']
    ]) +
    _emailDivider_() +
    '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
      'Please contact your admin to arrange payment of this penalty.' +
    '</p>'
  );
  GmailApp.sendEmail(data.email, 'Penalty Notice – StackUp Nest ' + data.penaltyId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, 'Member', data.email,
    'Penalty Notice – StackUp Nest ' + data.penaltyId,
    data.penaltyType + ' penalty of ' + _formatGHS_(data.amount) + ' applied on ' + data.date + ' (Ref: ' + data.penaltyId + ').' + (data.notes ? ' Notes: ' + data.notes : ''),
    'Penalty Notification', 'System');
}

// ── 5b. Year-End Cashout Notification ────────────────────────────────────────

function sendCashoutNotificationEmail_(data) {
  var body = (
    _heading_('Year-End Cashout — ' + data.year) +
    _subText_('Your year-end savings cashout has been ' + (data.distributed ? 'paid out' : 'calculated') + '.') +
    _emailDivider_() +
    _infoTable_([
      ['Member',              data.name],
      ['Year',                data.year],
      ['Total Contributions', _formatGHS_(data.yearContrib)],
      ['Outstanding Loan',    _formatGHS_(data.loanBalance)],
      ['Unpaid Penalties',    _formatGHS_(data.unpaidPenalties)],
      ['Unpaid Default Interest', _formatGHS_(data.unpaidDefaultInterest || 0)],
      ['Projected Earnings',  _formatGHS_(data.projectedEarnings || 0)],
      ['Net Payout',          _formatGHS_(data.netPayout)],
      ['Status',              data.distributed
                                ? _html_(_badge_('DISTRIBUTED', '#1a7f4b'))
                                : _html_(_badge_('PENDING', '#e65100'))]
    ]) +
    _emailDivider_() +
    '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;">' +
      (data.distributed
        ? 'Your net payout of <strong>' + _formatGHS_(data.netPayout) + '</strong> has been distributed.'
        : 'Your net payout of <strong>' + _formatGHS_(data.netPayout) + '</strong> has been calculated for ' + data.year +
          '. You will be notified again once it has been paid out.') +
    '</p>'
  );
  GmailApp.sendEmail(data.email, 'Year-End Cashout ' + data.year + ' – StackUp Nest', '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, 'Member', data.email,
    'Year-End Cashout ' + data.year + ' – StackUp Nest',
    data.year + ' cashout ' + (data.distributed ? 'distributed' : 'calculated') + ': net payout ' + _formatGHS_(data.netPayout) + '.',
    'Cashout Notification', 'System');
}

// ── 6. Loan Application Notification (Admin only) ────────────────────────────

function sendLoanApplicationAdminEmail_(data) {
  var body = (
    _heading_('New Loan Application – ' + data.appId) +
    _subText_('A member has submitted a loan application via the Member Portal.') +
    _emailDivider_() +
    _infoTable_([
      ['Application ID',   data.appId],
      ['Member',           data.applicantName],
      ['Amount Requested', _formatGHS_(data.amount)],
      ['Repayment Date',   data.repaymentDate],
      ['Reason',           data.reason],
      ['Date Applied',     data.dateApplied]
    ]) +
    _emailDivider_() +
    '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;">' +
      'Log in to the Admin Dashboard to approve or reject this application.' +
    '</p>'
  );
  GmailApp.sendEmail(data.adminEmail || ADMIN_EMAIL, 'New Loan Application – ' + data.appId + ' [' + data.applicantName + ']', '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
}

// ── 7. Loan Decision Email (Member) ──────────────────────────────────────────

function sendLoanDecisionEmail_(data) {
  var approved = data.status === 'Approved';
  var badge    = approved ? _badge_('APPROVED', '#1a7f4b') : _badge_('REJECTED', '#c62828');
  var message  = approved
    ? 'Congratulations! Your loan application has been approved. Your funds will be disbursed shortly.'
    : (data.reviewNote
        ? 'Your loan application has not been approved at this time.'
        : 'We regret to inform you that your loan application has not been approved at this time. Please contact your admin for further information.');
  var body = (
    _heading_('Loan Application ' + data.status + ' – ' + data.appId) +
    _subText_(message) +
    _emailDivider_() +
    _infoTable_([
      ['Application ID', data.appId],
      ['Member',         data.name],
      ['Amount',         _formatGHS_(data.amount)],
      ['Repayment Date', data.repaymentDate],
      ['Decision Date',  data.reviewDate],
      ['Status',         _html_(badge)]
    ]) +
    (approved ? '' :
      _emailDivider_() +
      (data.reviewNote
        ? '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;"><strong>Reason:</strong> ' + _e_(data.reviewNote) + '</p>'
        : '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;">' +
            'If you have questions, please reach out to your group admin directly.' +
          '</p>')
    )
  );
  GmailApp.sendEmail(data.email, 'Loan Application ' + data.status + ' – StackUp Nest ' + data.appId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, String(data.memberId).indexOf('NM-') === 0 ? 'Non-Member' : 'Member', data.email,
    'Loan Application ' + data.status + ' – StackUp Nest ' + data.appId,
    'Application ' + data.appId + ' (' + _formatGHS_(data.amount) + '): ' + data.status + '.' + (data.reviewNote ? ' Reason: ' + data.reviewNote : ''),
    'Loan Decision: ' + data.status, 'System');
}

// ── 8. Member Application Decision Email ─────────────────────────────────────

function sendMemberApplicationDecisionEmail_(data) {
  // data: {email, name, appId, status, reviewDate}
  var rejected = data.status === 'Rejected';
  var body = (
    _heading_(rejected ? 'About Your StackUp Nest Application' : 'Application Approved – ' + data.appId) +
    _subText_(rejected
      ? 'Thank you for your interest in StackUp Nest. We\'re not able to move forward with your application at this time.'
      : 'Your application has been approved! Welcome to StackUp Nest.') +
    _emailDivider_() +
    _infoTable_([
      ['Application ID', data.appId],
      ['Applicant',       data.name],
      ['Decision Date',   data.reviewDate],
      ['Status',          _html_(rejected ? _badge_('NOT APPROVED', '#c62828') : _badge_('APPROVED', '#1a7f4b'))]
    ]) +
    _emailDivider_() +
    (rejected
      ? '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
          'This isn\'t necessarily permanent — circumstances change, and you\'re welcome to apply again in the future. ' +
          'If you have questions about this decision, you can reach us directly at ' +
          '<a href="mailto:' + ADMIN_EMAIL + '" style="color:#1565c0;">' + ADMIN_EMAIL + '</a>.' +
        '</p>'
      : '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
          'A separate welcome email with your Member Portal access is on its way — ' +
          'use it to log in and start tracking your savings.' +
        '</p>')
  );

  GmailApp.sendEmail(data.email, rejected
      ? 'About Your StackUp Nest Application – ' + data.appId
      : 'Welcome to StackUp Nest! Application ' + data.appId + ' Approved', '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, 'Non-Member', data.email,
    rejected ? 'About Your StackUp Nest Application – ' + data.appId : 'Welcome to StackUp Nest! Application ' + data.appId + ' Approved',
    'Membership application ' + data.appId + ': ' + data.status + '.',
    'Membership Application: ' + data.status, 'System');
}

// ── PDF Generation ────────────────────────────────────────────────────────────

function generateContributionReceiptPDF_(data) {
  return _receiptPdf_({ kind: 'contribution', no: data.contributionId, date: data.date, name: data.name,
                       memberId: data.memberId, amount: data.amount, method: data.paymentMethod, notes: data.notes })
    .setName('StackUp Nest Receipt ' + data.contributionId + '.pdf');
}

function generateMemberStatementPDF_(memberData, contributions, loans, repayments, penalties, fromDate, toDate) {
  var totalContrib = contributions.reduce(function(s,r){ return s + (parseFloat(r[4])||0); }, 0);
  var totalRepaid  = repayments.reduce(function(s,r){   return s + (parseFloat(r[5])||0); }, 0);
  var totalPenalty = penalties.reduce(function(s,r){    return s + (parseFloat(r[5])||0); }, 0);
  var docTitle = 'StackUp Nest Statement – ' + memberData.name + ' ' + fromDate + ' to ' + toDate;
  return _docPdf_({
    kind: 'MEMBER STATEMENT', title: memberData.name, small: true, ref: 'ST-' + _refTag_(memberData.memberId) + '-' + toDate,
    meta: [['Phone', memberData.phone || '—'], ['Status', memberData.status || '—'], ['Period', fromDate + ' to ' + toDate]],
    stats: [['Contributions', _formatGHS_(totalContrib)], ['Loan repayments', _formatGHS_(totalRepaid)], ['Penalties', _formatGHS_(totalPenalty), totalPenalty > 0]],
    sections: [
      { title: 'Contributions', headers: ['ID', 'Date', 'Amount', 'Method', 'Notes'], align: ['l', 'l', 'r', 'l', 'l'],
        rows: contributions.map(function(r){ return [r[0], _formatDate_(r[1]), _formatGHS_(r[4]), r[5], r[6] || '']; }) },
      { title: 'Loans', headers: ['Loan ID', 'Date issued', 'Principal', 'Total repayable', 'Balance', 'Status'], align: ['l', 'l', 'r', 'r', 'r', 'l'],
        rows: loans.map(function(r){ return [r[0], _formatDate_(r[1]), _formatGHS_(r[4]), _formatGHS_(r[7]), _formatGHS_(r[9]), r[11]]; }) },
      { title: 'Repayments', headers: ['Repayment ID', 'Date', 'Loan ID', 'Amount paid', 'Method'], align: ['l', 'l', 'l', 'r', 'l'],
        rows: repayments.map(function(r){ return [r[0], _formatDate_(r[1]), r[2], _formatGHS_(r[5]), r[6]]; }) },
      { title: 'Penalties', headers: ['Penalty ID', 'Date', 'Type', 'Amount', 'Status'], align: ['l', 'l', 'l', 'r', 'l'],
        rows: penalties.map(function(r){ return [r[0], _formatDate_(r[1]), r[4], _formatGHS_(r[5]), r[6]]; }) }
    ],
    footer: 'Confidential member statement.'
  }).setName(docTitle + '.pdf');
}

// Short, non-reversible tag for document references (replaces the raw Member ID, which is a login PIN).
function _refTag_(id) {
  try { return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(id)).slice(0, 3).map(function(b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('').toUpperCase(); }
  catch (e) { return 'XXXXXX'; }
}
