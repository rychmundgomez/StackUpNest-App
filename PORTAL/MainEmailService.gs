// ============================================================
// StackUp Nest — MainEmailService.gs  (Main Project)
// All outbound email functions. Called by MemberPortal.gs
// and Triggers.gs. Sends via GmailApp as the verified
// stackupnest@gmail.com alias (requires the gmail.send scope
// in this project's appsscript.json).
// ============================================================


var ADMIN_EMAIL = "stackupnest@gmail.com";
// LOGIN mark: loading/sign-in screen, before auth. MAIN mark: app header
// once logged in, and outbound email headers.
var LOGO_URL_LOGIN = "https://stackupnest.pages.dev/img/logo-login.png";
var LOGO_URL_MAIN  = "https://stackupnest.pages.dev/img/logo.png";
var LOGO_URL    = LOGO_URL_MAIN; // kept for any other code still referencing LOGO_URL directly
var PORTAL_URL  = "https://stackupnest-portal.pages.dev"; // replace after deploying Member Portal

// ── SMS (Moolre or Arkesel) ───────────────────────────────────────────────
// Separate Apps Script project from Admin Dashboard — MOOLRE_VAS_KEY,
// ARKESEL_API_KEY and SMS_PROVIDER ("MOOLRE" or "ARKESEL"; unset keeps
// Arkesel) must be set here too (Project Settings > Script Properties).
var ARKESEL_SENDER_ID = 'STACKUPNEST';
var MOOLRE_SENDER_ID  = 'STACKUPNEST';   // must be approved in app.moolre.com; override with Script Property MOOLRE_SENDER_ID
var MOOLRE_SMS_URL    = 'https://api.moolre.com/open/sms/send';
var MOOLRE_REF_PREFIX = 'MLR-';          // our own message refs; lets the Admin delivery report tell providers apart

// Picks a message at random from a few phrasings.
function _pickVariant_(variants) {
  return variants[Math.floor(Math.random() * variants.length)];
}

// ── Communications log (shared with Admin Dashboard's Recent Sends) ────────
// Admin Dashboard and Member Portal are separate Apps Script projects but
// both bind to the same spreadsheet — writes here show up in the Admin
// Dashboard's Email & SMS → Recent Sends section automatically.
function _logCommunication_(channel, recipientName, recipientType, recipientContact, subject, content, context, sentBy, providerRef) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMMUNICATIONS_LOG');
    if (!sheet) return;
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([
      timestamp, channel, recipientName || 'Unknown', recipientType || 'Unknown',
      recipientContact || '', subject || '', String(content || ''), context || '', sentBy || 'System', providerRef || ''
    ]);
  } catch (e) {
    Logger.log('_logCommunication error: ' + e.message);
  }
}

// Every communication sent from this project goes to an actual member
// (non-members don't have portal accounts), so recipient type is always
// 'Member' once a name is resolved.
// Name for the communications log: by ID (members, then non-members), else by
// phone number, else the number itself.
// Name for the communications log: by ID (members, then non-members), else by
// phone number, else the number itself. The lookup tables are built once per
// run, not re-read for every SMS (a reminder job sends dozens).
var _RECIPIENT_MAPS = null;
function _recipientMaps_() {
  if (_RECIPIENT_MAPS) return _RECIPIENT_MAPS;
  var ss = SpreadsheetApp.getActiveSpreadsheet(), byId = {}, byPhone = {};
  [['MEMBERS', 'Member', [2, 16]], ['NON_MEMBERS', 'Non-Member', [2]]].forEach(function(t) {
    var sh = ss.getSheetByName(t[0]);
    if (!sh) return;
    sh.getDataRange().getValues().forEach(function(r, i) {
      if (!i || !r[1]) return;
      var rec = { name: r[1], type: t[1], phone: r[2], email: t[0] === 'MEMBERS' ? r[4] : '' };
      byId[String(r[0]).trim()] = byId[String(r[0]).trim()] || rec;
      t[2].forEach(function(c) {
        var k = String(r[c] || '').replace(/\D/g, '').slice(-9);
        if (k.length === 9 && !byPhone[k]) byPhone[k] = rec;
      });
    });
  });
  _RECIPIENT_MAPS = { byId: byId, byPhone: byPhone };
  return _RECIPIENT_MAPS;
}

function _resolveLogRecipient_(memberId, phone) {
  try {
    var m = _recipientMaps_();
    var hit = (memberId && m.byId[String(memberId).trim()]) || m.byPhone[String(phone || '').replace(/\D/g, '').slice(-9)];
    if (hit) return { name: hit.name, type: hit.type };
  } catch (e) {}
  return { name: phone, type: 'Unknown' };
}

function _lookupMemberById_(memberId) {
  try {
    var hit = _recipientMaps_().byId[String(memberId).trim()];
    if (hit && hit.type === 'Member') return { name: hit.name, phone: hit.phone, email: hit.email };
  } catch (e) { Logger.log('_lookupMemberById_: ' + e.message); }
  return null;
}

function _smsProvider_() {
  var p = String(PropertiesService.getScriptProperties().getProperty('SMS_PROVIDER') || '').trim().toUpperCase();
  return p === 'MOOLRE' ? 'MOOLRE' : 'ARKESEL';
}

function _smsViaMoolre_(to, message) {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('MOOLRE_VAS_KEY');
  if (!key) {
    Logger.log('_sendSms: MOOLRE_VAS_KEY not set in Script Properties - skipping SMS.');
    return { ok: false, error: 'SMS not configured (missing Moolre key).' };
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
    return { ok: false, error: 'SMS provider returned HTTP ' + code };
  }
  var parsed = null;
  try { parsed = JSON.parse(body); } catch (e) {}
  // Moolre returns HTTP 200 for errors too; the body's status decides.
  if (parsed && Number(parsed.status) === 1) return { ok: true, ref: ref };
  Logger.log('_sendSms Moolre error: ' + body);
  var why = parsed && parsed.message ? String(parsed.message) : ('Unexpected SMS response: ' + body);
  if (parsed && parsed.code === 'ASMS07') why = 'Sender ID is not approved. Set it up in app.moolre.com.';
  return { ok: false, error: why };
}

function _smsViaArkesel_(to, message) {
  var apiKey = PropertiesService.getScriptProperties().getProperty('ARKESEL_API_KEY');
  if (!apiKey) {
    Logger.log('_sendSms: ARKESEL_API_KEY not set in Script Properties - skipping SMS.');
    return { ok: false, error: 'SMS not configured (missing API key).' };
  }
  // Arkesel v2: the key travels in a header, not in the URL (where it ends
  // up in request logs). Same endpoint and retry rule as the Admin project.
  var smsReq = {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'api-key': apiKey },
    payload: JSON.stringify({ sender: ARKESEL_SENDER_ID, message: message, recipients: [to] })
  };
  var response = UrlFetchApp.fetch('https://sms.arkesel.com/api/v2/sms/send', smsReq);
  if ([502, 503, 504, 520, 521, 522, 523, 525, 526, 527].indexOf(response.getResponseCode()) !== -1) {
    Utilities.sleep(2500);
    response = UrlFetchApp.fetch('https://sms.arkesel.com/api/v2/sms/send', smsReq);
  }
  var code = response.getResponseCode(), body = response.getContentText();
  if (code !== 200) {
    Logger.log('_sendSms HTTP ' + code + ': ' + body);
    return { ok: false, error: 'SMS provider returned HTTP ' + code };
  }
  var parsed = null;
  try { parsed = JSON.parse(body); } catch (e) {}
  // v2 returns {"status":"success", data:[{id,...}]} on success.
  if (parsed && String(parsed.status).toLowerCase() === 'success') {
    var d = Array.isArray(parsed.data) ? parsed.data[0] : parsed.data;
    var ref = (d && (d.id || d.reference || d.message_id)) || '';
    return { ok: true, ref: ref ? String(ref) : '' };
  }
  Logger.log('_sendSms provider error: ' + body);
  return { ok: false, error: (parsed && parsed.message) ? parsed.message : ('Unexpected SMS response: ' + body) };
}

function _sendSms_(toPhone, message, context, memberId, sentBy) {
  try {
    var to = '233' + _normalizePhone_(toPhone);
    if (to.length !== 12) {
      Logger.log('_sendSms: invalid phone "' + toPhone + '" "' + to + '"');
      return { success: false, error: 'Invalid phone number: ' + toPhone };
    }
    var res = (_smsProvider_() === 'MOOLRE') ? _smsViaMoolre_(to, message) : _smsViaArkesel_(to, message);
    if (!res.ok) return { success: false, error: res.error };
    var _who = _resolveLogRecipient_(memberId, toPhone);
    _logCommunication_('SMS', _who.name, _who.type, toPhone, '', message, context || '', sentBy || 'System', res.ref);
    return { success: true, ref: res.ref };
  } catch (err) {
    Logger.log('_sendSms exception: ' + err.message);
    return { success: false, error: err.message };
  }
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
      '<div style="padding:32px;">' +
        bodyHtml +
      '</div>' +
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
  return 'GHS ' + parseFloat(amount).toLocaleString('en-GH', {minimumFractionDigits: 2, maximumFractionDigits: 2});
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
  var portalUrl = (typeof PORTAL_URL !== 'undefined' && PORTAL_URL) || '';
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


// ── 4b. Loan Repayment Confirmation Email ─────────────────────────────────────


function sendRepaymentConfirmationEmail_(data) {
  // data: {email, name, memberId, repaymentId, loanId, amountPaid, remainingBalance, dueDate}
  var body = (
    _heading_('Repayment Confirmed') +
    _subText_('Your loan repayment has been received and recorded.') +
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
  GmailApp.sendEmail(data.email, 'Repayment Confirmed – StackUp Nest ' + data.repaymentId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, 'Member', data.email,
    'Repayment Confirmed – StackUp Nest ' + data.repaymentId,
    _formatGHS_(data.amountPaid) + ' repayment on loan ' + data.loanId + ' (Ref: ' + data.repaymentId + '). ' +
      (data.remainingBalance > 0 ? 'Remaining balance: ' + _formatGHS_(data.remainingBalance) + ', due ' + data.dueDate + '.' : 'Loan fully repaid.'),
    'Repayment Confirmation', 'System');
}


// ── 5. Penalty Notification Email ────────────────────────────────────────────


function sendPenaltyNotificationEmail_(data) {
  // data: {email, name, memberId, penaltyId, penaltyType, amount, date, notes}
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
      'Please contact your admin to arrange payment of this penalty. ' +
      'Unpaid penalties will be tracked in your account record.' +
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


// ── 6. Loan Application Notification (Admin only) ────────────────────────────


function sendLoanApplicationAdminEmail_(data) {
  // data: {adminEmail, applicantName, memberId, appId, amount, repaymentDate, reason, dateApplied}
  var body = (
    _heading_('New Loan Application – ' + data.appId) +
    _subText_('A member has submitted a loan application via the Member Portal.') +
    _emailDivider_() +
    _infoTable_([
      ['Application ID',  data.appId],
      ['Member',          data.applicantName],
      ['Amount Requested',_formatGHS_(data.amount)],
      ['Repayment Date',  data.repaymentDate],
      ['Reason',          data.reason],
      ['Date Applied',    data.dateApplied]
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


// ── 6b. Member Application Notification (Admin only) ─────────────────────────
// Mirrors sendLoanApplicationAdminEmail's pattern for the "Apply Now"
// onboarding flow, fired from doPost() in MemberPortal.gs.


function sendMemberApplicationAdminEmail_(data) {
  // data: {adminEmail, applicantName, appId, phone, email, dateApplied}
  var body = (
    _heading_('New Member Application – ' + data.appId) +
    _subText_('Someone applied to join StackUp Nest through the website.') +
    _emailDivider_() +
    _infoTable_([
      ['Application ID', data.appId],
      ['Full Name',       data.applicantName],
      ['Phone',           data.phone],
      ['Email',           data.email],
      ['Date Applied',    data.dateApplied]
    ]) +
    _emailDivider_() +
    '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;">' +
      'Log in to the Admin Dashboard to approve or reject this application. ' +
      'Approving will automatically create their member account and send them ' +
      'their portal access details.' +
    '</p>'
  );


  GmailApp.sendEmail(data.adminEmail || ADMIN_EMAIL, 'New Member Application – ' + data.appId + ' [' + data.applicantName + ']', '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
}


// ── 8a. Loan Reminder — 3 days before ───────────────────────────────────────


var _reminder3DayMessages = [
  'Your loan repayment is due in 3 days. Please ensure funds are ready.',
  'Just a heads-up — your repayment deadline is approaching in 3 days.',
  'Friendly reminder: your loan is due in 3 days. Stay on track!',
  'Your repayment date is coming up. 3 days to go!',
  '3 days left until your loan repayment is due. Plan ahead!'
];


function sendLoanReminder3Days_(data) {
  var msg = _reminder3DayMessages[Math.floor(Math.random() * _reminder3DayMessages.length)];
  var body = (
    _heading_('Loan Repayment Reminder') +
    _subText_(msg) +
    _emailDivider_() +
    _infoTable_([
      ['Loan ID',           data.loanId],
      ['Member',            data.name],
      ['Outstanding Balance',_formatGHS_(data.balance)],
      ['Due Date',          data.dueDate],
      ['Days Remaining',    '3 days']
    ])
  );
  GmailApp.sendEmail(data.email, 'Loan Repayment Due in 3 Days – StackUp Nest ' + data.loanId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, 'Member', data.email,
    'Loan Repayment Due in 3 Days – StackUp Nest ' + data.loanId,
    'Loan ' + data.loanId + ' due ' + data.dueDate + ' (3 days) — outstanding balance ' + _formatGHS_(data.balance) + '.',
    'Loan Reminder (3-day)', 'System');
}


// ── 8b. Loan Reminder — Midpoint ─────────────────────────────────────────────


var _reminderMidpointMessages = [
  'You\'re halfway through your loan term — just a check-in on your repayment.',
  'Halfway there! A quick reminder about your upcoming loan repayment.',
  'Midpoint check-in: your loan repayment date is approaching.',
  'A friendly halfway reminder about your loan repayment.'
];


function sendLoanMidpointReminder_(data) {
  var msg = _reminderMidpointMessages[Math.floor(Math.random() * _reminderMidpointMessages.length)];
  var body = (
    _heading_('Loan Repayment — Midpoint Reminder') +
    _subText_(msg) +
    _emailDivider_() +
    _infoTable_([
      ['Loan ID',            data.loanId],
      ['Member',             data.name],
      ['Outstanding Balance',_formatGHS_(data.balance)],
      ['Due Date',           data.dueDate]
    ])
  );
  GmailApp.sendEmail(data.email, 'Loan Repayment — Midpoint Reminder – StackUp Nest ' + data.loanId, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', data.name, 'Member', data.email,
    'Loan Repayment — Midpoint Reminder – StackUp Nest ' + data.loanId,
    'Loan ' + data.loanId + ' midpoint reminder — due ' + data.dueDate + ', outstanding balance ' + _formatGHS_(data.balance) + '.',
    'Loan Reminder (midpoint)', 'System');
}


// ── 9. Weekly Savings Reminder ───────────────────────────────────────────────


var _weeklyMessages = [
  'Your future self will thank you for every cedi you set aside today. It may feel small now, but these quiet, steady deposits are what real financial comfort is built from over time.',
  'Small, consistent contributions add up faster than most people expect. Keep going this week — you\'re not just saving money, you\'re building a habit that will carry you for years.',
  'Every cedi saved is one more step closer to the goals you set for yourself. Stay on track this week, because the distance between dreaming and achieving is often just consistency.',
  'Consistency is the foundation of financial freedom. There\'s no shortcut to it, only steady weeks like this one stacked on top of each other until the foundation is solid.',
  'Your savings journey continues, and this week is another chance to move closer to where you actually want to be. Progress doesn\'t always feel dramatic, but it\'s always real.',
  'Discipline today creates freedom tomorrow. A few minutes spent saving now could be the difference between stress and security when life throws something unexpected your way.',
  'A small contribution today can mean big relief tomorrow. Emergencies don\'t announce themselves in advance, but a healthy savings habit means you\'ll be ready when they show up.',
  'Wealth isn\'t built overnight, no matter how it looks from the outside. It\'s built one deposit at a time, by people who showed up consistently even when it felt unremarkable.',
  'Don\'t let this week slip by without adding to your savings. It\'s easy to tell yourself you\'ll catch up later, but future you is counting on the decisions present you makes right now.',
  'Saving is a habit, and habits are what quietly shape our futures. Make this week count toward the version of yourself you\'re working to become, one contribution at a time.',
  'The best investment you\'ll ever make is in your own financial security. Markets rise and fall, but a disciplined saving habit is something only you control. Add to it this week.',
  'Your goals are closer than you think, even if the gap still feels wide some days. Every contribution narrows that distance a little more. Keep saving, keep moving forward.',
  'Consistent savers tend to sleep a little easier at night, simply because they know they\'re preparing for whatever comes next. Be one of them this week, not just in theory but in action.',
  'Every week you save is a week you\'re winning, even when the amount feels too small to matter. It matters more than it feels like in the moment, trust the process.',
  'StackUp Nest is growing alongside your commitment, member by member, contribution by contribution. Your steady involvement this week is part of something larger than just one savings goal.',
  'Think honestly about where you want to be a year from now, then save toward it today. Big destinations are almost always reached through small, unglamorous, repeated steps.',
  'Financial peace doesn\'t happen by accident, and it rarely happens quickly either. It begins with disciplined saving, repeated week after week, long after the motivation has faded.',
  'You\'re part of a community building a better tomorrow together, not saving alone in isolation. Add your contribution this week and let it count toward that shared progress.',
  'Your future is being written right now, one financial decision at a time. Make sure this week\'s savings make it into the story you\'ll be proud to look back on later.',
  'It\'s not really about the amount you\'re able to save this particular week. It\'s about keeping the habit alive, because habits that survive the hard weeks are the ones that last.',
  'Savings today mean options tomorrow, whether that\'s flexibility, security, or simply peace of mind. Every contribution you make now is an investment in a more capable future self.',
  'One contribution at a time, one week at a time, the progress quietly compounds. It might not feel like much today, but you\'ve got this, and it adds up more than it seems.',
  'Savings aren\'t a sacrifice you\'re forced into, they\'re a strategy you choose. This week, think less about what you\'re giving up and more about what you\'re deliberately building.',
  'Another week has arrived, and with it another chance to build something great. Don\'t let it pass without a contribution, even a modest one keeps the momentum alive.',
  'Your financial story is still being written, chapter by chapter, week by week. Make this week\'s entry one that future you will read back with a sense of quiet pride.',
  'Every member who saves consistently builds more than personal wealth. They build trust, both in themselves and within the group, and that trust is worth just as much as the money.',
  'Don\'t wait for the perfect moment to start or restart your saving habit. There rarely is a perfect moment, only this week, right now, which is usually good enough to begin.',
  'Progress beats perfection every single time. Just save something this week, no matter how small it feels, because showing up consistently matters more than showing up impressively.',
  'The group is counting on each other to stay consistent, even when no one is watching closely. Let\'s keep growing together this week, one steady contribution at a time.',
  'Financial strength isn\'t built overnight, no matter how much we might wish it were. It starts with small, steady steps taken week after week, long before the results become visible.',
  'Stay the course, even when the progress feels invisible day to day. Your savings are compounding quietly in the background, in ways you usually only appreciate looking back later.',
  'A week without saving is an opportunity quietly missed, even if it doesn\'t feel that way at the time. Make sure this isn\'t that week, your future self is paying attention.',
  'Your contributions are never wasted, even the ones that feel insignificant in the moment. Every cedi is working quietly in the background toward the future you\'re trying to build.',
  'Good habits are often what separate those who dream about financial freedom from those who actually arrive there. This week, choose to be someone who acts rather than just hopes.',
  'Saving is a form of self-care for your financial future, just as real as rest or exercise. Take care of that part of yourself this week by making space for a contribution.',
  'Another week has come around, bringing another chance to prove to yourself that discipline really does pay off, even when the payoff isn\'t immediate or obvious.',
  'Your group is moving forward together, and momentum like that is hard to rebuild once it\'s lost. Stay consistent this week so you keep pace with the progress being made.',
  'Strong finances aren\'t built in a single dramatic moment, no matter how the story is sometimes told. They\'re built one disciplined week at a time, quietly and without fanfare.',
  'Today\'s savings are tomorrow\'s safety net, ready to catch you when you least expect to need it. Add to it this week, even if it\'s just a little more than before.',
  'The habit of saving consistently is the most powerful financial tool you\'ll ever own, more reliable than any single lucky break. Put it to work again this week.'
];


var _weeklySubjects = [
  'Week {N} Savings Reminder — Keep Building!',
  'It\'s Week {N} — Have You Saved This Week?',
  'Your Weekly Savings Nudge — Week {N}',
  'Week {N}: Stay On Track With Your Savings',
  'StackUp Nest Reminder — Week {N} Is Here',
  'Week {N} Check-In: Your Savings Matter',
  'Don\'t Miss Week {N} — Save Today!',
  'Week {N} Savings Reminder from StackUp Nest',
  'Week {N}: Another Opportunity to Grow Your Savings',
  'Stay Consistent — Week {N} Savings Reminder',
  'Week {N}: Your Future Self Is Counting On You',
  'StackUp Nest — Week {N} Savings Check',
  'Week {N} Reminder: Keep Your Savings on Track',
  'Week {N} Is Here — What\'s Your Contribution?',
  'Financial Discipline Starts Now — Week {N} Reminder',
  'Week {N}: Small Savings, Big Impact',
  'Week {N} Reminder: Every Cedi Counts',
  'Another Week, Another Step Forward — Week {N}',
  'Week {N}: Build the Habit That Builds Your Future',
  'Your Week {N} Savings Reminder Is Here'
];


function sendWeeklySavingsReminder_(memberData) {
  var weekNum = _getWeekNumber_(new Date());
  var msg = _weeklyMessages[Math.floor(Math.random() * _weeklyMessages.length)];
  var subjectTemplate = _weeklySubjects[Math.floor(Math.random() * _weeklySubjects.length)];
  var subject = subjectTemplate.replace('{N}', weekNum);


  var body = (
    _heading_('Weekly Savings Reminder — Week ' + weekNum) +
    _subText_(msg) +
    _emailDivider_() +
    '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
      'Log in to the <a href="' + PORTAL_URL + '" style="color:#1565c0;">Member Portal</a> ' +
      'to view your savings history and apply for a loan.' +
    '</p>'
  );


  GmailApp.sendEmail(memberData.email, subject, '', {
    name:        'StackUp Nest',
    htmlBody:    _wrapEmail_(body),
    from:        'stackupnest@gmail.com'
  });
  _logCommunication_('Email', memberData.name, 'Member', memberData.email,
    subject, 'Weekly savings reminder — Week ' + weekNum + '.',
    'Weekly Savings Reminder', 'System');
}


function _getWeekNumber_(date) {
  var d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  var dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  var yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
}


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


// Used by MemberPortal.gs and Triggers.gs — single declaration here avoids
// "duplicate variable" compilation errors across the shared script scope.
function _getSetting_(key) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('SETTINGS');
  if (!sheet) return null;
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === key) return (data[i][1] === '' || data[i][1] === null) ? null : data[i][1];
  }
  // Missing key: null (matching the Admin project), so callers' own
  // defaults apply instead of a silent 0% rate or 0% loan limit.
  return null;
}


function _autoGenerateId_(sheet, prefix, col) {
  var data = sheet.getDataRange().getValues();
  var max  = 0;
  for (var i = 1; i < data.length; i++) {
    var val = String(data[i][col - 1]);
    if (val.indexOf(prefix) === 0) {
      var num = parseInt(val.replace(prefix, ''), 10);
      if (!isNaN(num) && num > max) max = num;
    }
  }
  return prefix + String(max + 1).padStart(3, '0');
}


// ── PDF Generation ───────────────────────────────────────────────────────────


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
