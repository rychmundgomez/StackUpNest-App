// ═══════════════════════════════════════════════════════════════════════════
//  AdminSigning.gs — digital signing of loan agreements
//
//  Flow: admin sends a signing link by SMS → signer opens it (Sign.html),
//  reads the agreement, confirms their phone with a one-time code, draws a
//  signature and types their name → everything is stored with a SHA-256
//  fingerprint of the exact text they signed. When every signer has signed,
//  a Signing Certificate PDF is available (and saved to Drive).
//
//  Public (signer) functions need no admin session — the secret link token is
//  the credential and a phone OTP is the second factor. Only the SHA-256 of
//  the token is stored.
// ═══════════════════════════════════════════════════════════════════════════

var SIGNING_SHEET    = 'AGREEMENT_SIGNING';
var SNAPSHOT_SHEET   = 'AGREEMENT_SNAPSHOTS';
var SIGNING_HEADERS  = ['Request ID','Batch ID','Agreement ID','Role','Signer Name','Phone','Token Hash','Status',
  'Created At','Expires At (ms)','Sent At','Viewed At','OTP Hash','OTP Expires (ms)','OTP Attempts','OTP Sends',
  'Last OTP (ms)','Signed At','Typed Name','Signature PNG','Document Hash','Record Hash','Device','Decline Reason','Created By'];
var SNAPSHOT_HEADERS = ['Batch ID','Agreement ID','Document Hash','Agreement Text','Created At','Created By','Agreement No','Borrower','Principal','Loan ID','Lender Name','Lender Signature'];
var SIGN_ROLES       = ['Borrower','Guarantor','Witness'];
var SIGN_EXPIRY_DAYS = 7;
var SIGN_OTP_MINUTES = 10;
var SIGN_OTP_MAX_TRIES = 5;
var SIGN_OTP_MAX_SENDS = 6;
var SIGN_OTP_COOLDOWN_MS = 45 * 1000;

// column indexes (0-based)
var SG = { REQ:0, BATCH:1, AG:2, ROLE:3, NAME:4, PHONE:5, TOK:6, STATUS:7, CREATED:8, EXP:9, SENT:10, VIEWED:11,
           OTP:12, OTPEXP:13, TRIES:14, SENDS:15, LASTOTP:16, SIGNED:17, TYPED:18, PNG:19, DOCHASH:20, RECHASH:21,
           DEVICE:22, DECLINE:23, BY:24 };

// ── helpers ─────────────────────────────────────────────────────────────────

function _sgSheet_() {
  var sh = _ensureSheet_(SIGNING_SHEET, SIGNING_HEADERS);
  if (sh.getLastRow() <= 1) {
    // text format for display-time columns so Sheets never turns them into Dates
    [SG.CREATED, SG.SENT, SG.VIEWED, SG.SIGNED, SG.TYPED, SG.PNG, SG.PHONE].forEach(function (c) {
      sh.getRange(1, c + 1, sh.getMaxRows(), 1).setNumberFormat('@');
    });
    sh.getRange(1, 1, 1, SIGNING_HEADERS.length).setFontWeight('bold');
  }
  return sh;
}
function _sgSnapSheet_() { return _ensureSheet_(SNAPSHOT_SHEET, SNAPSHOT_HEADERS); }

function _sgHash_(s) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return bytes.map(function (b) { var v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}
function _sgNowStr_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }
function _sgToken_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').substring(0, 32).toLowerCase(); }
function _sgOtp_() { return String(100000 + (parseInt(Utilities.getUuid().replace(/-/g, '').substring(0, 8), 16) % 900000)); }
function _sgTxt_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') : String(v == null ? '' : v); }
function _sgNorm_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(); }
function _sgMask_(phone) { var d = String(phone || '').replace(/\D/g, ''); return d.length >= 4 ? '•••• ••' + d.slice(-4) : '••••'; }
function _sgBaseUrl_() {
  var p = PropertiesService.getScriptProperties().getProperty('SIGN_BASE_URL');
  var u = p || ScriptApp.getService().getUrl() || '';
  return u.replace(/\?.*$/, '');
}
function _sgLink_(token) { var b = _sgBaseUrl_(); return b + (b.slice(-1) === '/' || b.indexOf('?') !== -1 ? '' : '') + '?sign=' + token; }
function _sgEffStatus_(row) {
  var st = String(row[SG.STATUS]);
  if (st === 'Pending' && Number(row[SG.EXP]) && Number(row[SG.EXP]) < Date.now()) return 'Expired';
  return st;
}
function _sgFindByToken_(token) {
  token = String(token || '').toLowerCase();
  if (!/^[a-f0-9]{32}$/.test(token)) return null;
  var sh = _sgSheet_(), data = sh.getDataRange().getValues(), th = _sgHash_(token);
  for (var i = 1; i < data.length; i++) {
    if (data[i][SG.TOK] === th) return { sh: sh, row: data[i], rowNum: i + 1, tokenHash: th, data: data };
  }
  return null;
}
function _sgSnapshot_(batchId) {
  var d = _sgSnapSheet_().getDataRange().getValues();
  for (var i = d.length - 1; i >= 1; i--) if (d[i][0] === batchId) {
    return { batchId: d[i][0], agreementId: d[i][1], docHash: d[i][2], text: d[i][3], createdAt: d[i][4],
             agreementNo: d[i][6], borrower: d[i][7], principal: d[i][8], loanId: d[i][9],
             lenderName: String(d[i][10] || ''), lenderSig: String(d[i][11] || '') };
  }
  return null;
}
function _sgSetCells_(sh, rowNum, map) {
  Object.keys(map).forEach(function (k) { sh.getRange(rowNum, Number(k) + 1).setValue(map[k]); });
}

// ── summary used by getLoanAgreements ───────────────────────────────────────
// Returns { agreementId: {batchId, createdAt, status, signers:[...]} } for the latest batch of each agreement.
function _sgSummaryMap_() {
  var sh = _ss_().getSheetByName(SIGNING_SHEET), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var r = data[i]; if (!r[SG.REQ]) continue;
    var ag = String(r[SG.AG]), b = out[ag];
    var bid = String(r[SG.BATCH]);
    if (!b || bid > String(b.batchId)) b = out[ag] = { batchId: bid, createdAt: _sgTxt_(r[SG.CREATED]), signers: [] };
    if (b.batchId !== bid) continue;
    b.signers.push({ requestId: String(r[SG.REQ]), role: String(r[SG.ROLE]), name: String(r[SG.NAME]), phoneMasked: _sgMask_(r[SG.PHONE]),
                     status: _sgEffStatus_(r), sentAt: _sgTxt_(r[SG.SENT]), viewedAt: _sgTxt_(r[SG.VIEWED]), signedAt: _sgTxt_(r[SG.SIGNED]), declineReason: String(r[SG.DECLINE] || '') });
  }
  // Also index by agreement number, so a re-saved agreement (new row id, same number) still finds its signing batch.
  var snaps = _ss_().getSheetByName(SNAPSHOT_SHEET), noOf = {};
  if (snaps && snaps.getLastRow() > 1) snaps.getDataRange().getValues().forEach(function (r, i) { if (i && r[0]) noOf[String(r[0])] = String(r[6] || ''); });
  Object.keys(out).forEach(function (k) {
    var no = noOf[out[k].batchId];
    if (no && (!out['no:' + no] || String(out[k].batchId) > String(out['no:' + no].batchId))) out['no:' + no] = out[k];
  });
  Object.keys(out).forEach(function (k) {
    var s = out[k].signers, live = s.filter(function (x) { return x.status !== 'Cancelled'; });
    var st = 'Pending';
    if (!live.length) st = 'Cancelled';
    else if (live.every(function (x) { return x.status === 'Signed'; })) st = 'Signed';
    else if (live.some(function (x) { return x.status === 'Declined'; })) st = 'Declined';
    else if (live.some(function (x) { return x.status === 'Pending'; }) === false) st = 'Expired';
    else if (live.some(function (x) { return x.status === 'Signed'; })) st = 'Partial';
    out[k].status = st;
    out[k].signedCount = live.filter(function (x) { return x.status === 'Signed'; }).length;
    out[k].total = live.length;
  });
  return out;
}

// ── admin: create / resend / cancel ─────────────────────────────────────────

function createSigningRequest() { return _locked_(_createSigningRequest_unlocked_, arguments); }
function _createSigningRequest_unlocked_(sessionToken, agreementId, text, signers, expiryDays) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };

    text = String(text || '');
    if (text.length < 200 || text.length > 40000) return { success: false, error: 'The agreement text is missing or too long.' };
    if (!Array.isArray(signers) || !signers.length || signers.length > 3) return { success: false, error: 'Choose between one and three signers.' };

    var ag = null, agRows = _agreementsSheet_().getDataRange().getValues();
    for (var i = 1; i < agRows.length; i++) if (String(agRows[i][0]) === String(agreementId)) { ag = agRows[i]; break; }
    if (!ag) return { success: false, error: 'Agreement not found. Save it first.' };

    var seenRoles = {}, seenPhones = {}, clean = [];
    for (var s = 0; s < signers.length; s++) {
      var sg = signers[s] || {}, role = String(sg.role || ''), name = String(sg.name || '').trim(), e164 = _toE164_(sg.phone);
      if (SIGN_ROLES.indexOf(role) === -1) return { success: false, error: 'Unknown signer role.' };
      if (seenRoles[role]) return { success: false, error: 'Only one ' + role + ' can sign.' };
      if (name.length < 3) return { success: false, error: 'Enter the ' + role.toLowerCase() + '\'s full name.' };
      if (!e164) return { success: false, error: 'The ' + role.toLowerCase() + '\'s phone number is not valid.' };
      if (seenPhones[e164]) return { success: false, error: 'Each signer needs their own phone number — the code is sent there.' };
      seenRoles[role] = seenPhones[e164] = true;
      clean.push({ role: role, name: name, phone: e164 });
    }

    // an existing batch: refuse if completed, otherwise supersede
    var sh = _sgSheet_(), data = sh.getDataRange().getValues(), batchRows = {};
    for (var r = 1; r < data.length; r++) if (String(data[r][SG.AG]) === String(agreementId)) {
      var bId = data[r][SG.BATCH]; (batchRows[bId] = batchRows[bId] || []).push(r);
    }
    var done = Object.keys(batchRows).some(function (b) {
      return batchRows[b].every(function (ri) { var st = _sgEffStatus_(data[ri]); return st === 'Signed' || st === 'Cancelled'; }) &&
             batchRows[b].some(function (ri) { return data[ri][SG.STATUS] === 'Signed'; });
    });
    if (done) return { success: false, error: 'This agreement has already been signed. Generate a new agreement if the terms changed.' };
    var now = _sgNowStr_();
    Object.keys(batchRows).forEach(function (b) {
      batchRows[b].forEach(function (ri) {
        if (data[ri][SG.STATUS] === 'Pending') sh.getRange(ri + 1, SG.STATUS + 1).setValue('Cancelled');
      });
    });

    var days = Math.max(1, Math.min(30, parseInt(expiryDays, 10) || SIGN_EXPIRY_DAYS));
    var batchId = _autoId_(SIGNING_SHEET, 'SGN-', 2);
    // _autoId reads the first matching prefix in column B; batch ids repeat across rows – take max safely
    var docHash = _sgHash_(text);
    var payload = {}; try { payload = JSON.parse(ag[6]) || {}; } catch (e) {}
    var lender = _lenderSigGet_(), useLender = lender.img && _sgNorm_(lender.name) === _sgNorm_(payload.lenderName || lender.name);
    _sgSnapSheet_().appendRow([batchId, agreementId, docHash, text, now, _admin.name,
      String(ag[8] || payload.agreementNumber || ''), String(ag[4] || ''), parseFloat(ag[5]) || 0, String(ag[2] || ''),
      useLender ? lender.name : '', useLender ? lender.img : '']);

    var results = [], expMs = Date.now() + days * 86400000;
    for (var k = 0; k < clean.length; k++) {
      var c = clean[k], token = _sgToken_(), reqId = _autoId_(SIGNING_SHEET, 'SGR-', 1);
      var row = new Array(SIGNING_HEADERS.length).fill('');
      row[SG.REQ] = reqId; row[SG.BATCH] = batchId; row[SG.AG] = agreementId; row[SG.ROLE] = c.role; row[SG.NAME] = c.name;
      row[SG.PHONE] = c.phone; row[SG.TOK] = _sgHash_(token); row[SG.STATUS] = 'Pending'; row[SG.CREATED] = now;
      row[SG.EXP] = expMs; row[SG.TRIES] = 0; row[SG.SENDS] = 0; row[SG.DOCHASH] = docHash; row[SG.BY] = _admin.name;
      sh.appendRow(row);
      var link = _sgLink_(token), sent = _sgSendLink_({ phone: c.phone, name: c.name, role: c.role, link: link,
        agreementNo: String(ag[8] || payload.agreementNumber || ''), days: days, by: _admin.name });
      if (sent.success) sh.getRange(sh.getLastRow(), SG.SENT + 1).setValue(now);
      results.push({ requestId: reqId, role: c.role, name: c.name, smsSent: !!sent.success, smsError: sent.success ? '' : (sent.error || 'SMS failed'), link: link });
    }
    _logAction_('AGREEMENT_SIGNING_SENT', String(ag[8] || agreementId) + ' — ' + clean.map(function (c) { return c.role + ': ' + c.name; }).join('; ') + ' (' + batchId + ')', _admin.name);
    return { success: true, batchId: batchId, results: results };
  } catch (err) { return { success: false, error: err.message }; }
}

function _sgSendLink_(o) {
  try {
    return _sendSms_(o.phone, sms_signRequest_({ name: o.name, role: o.role, link: o.link, agreementNo: o.agreementNo, days: o.days }),
      'Agreement Signing Link', '', o.by, o.name);
  } catch (e) { return { success: false, error: e.message }; }
}

function resendSigningLink() { return _locked_(_resendSigningLink_unlocked_, arguments); }
function _resendSigningLink_unlocked_(sessionToken, requestId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var sh = _sgSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) if (data[i][SG.REQ] === requestId) {
      var st = _sgEffStatus_(data[i]);
      if (st !== 'Pending' && st !== 'Expired') return { success: false, error: 'This request is ' + st.toLowerCase() + ' — nothing to resend.' };
      var token = _sgToken_(), days = SIGN_EXPIRY_DAYS, link = _sgLink_(token);
      _sgSetCells_(sh, i + 1, {});
      sh.getRange(i + 1, SG.TOK + 1).setValue(_sgHash_(token));
      sh.getRange(i + 1, SG.STATUS + 1).setValue('Pending');
      sh.getRange(i + 1, SG.EXP + 1).setValue(Date.now() + days * 86400000);
      sh.getRange(i + 1, SG.OTP + 1, 1, 4).setValues([['', '', 0, 0]]);
      var snap = _sgSnapshot_(data[i][SG.BATCH]);
      var sent = _sgSendLink_({ phone: data[i][SG.PHONE], name: data[i][SG.NAME], role: data[i][SG.ROLE], link: link,
        agreementNo: snap ? snap.agreementNo : '', days: days, by: _admin.name });
      if (sent.success) sh.getRange(i + 1, SG.SENT + 1).setValue(_sgNowStr_());
      _logAction_('AGREEMENT_SIGNING_RESENT', (snap ? snap.agreementNo : '') + ' — ' + data[i][SG.ROLE] + ': ' + data[i][SG.NAME], _admin.name);
      return { success: true, smsSent: !!sent.success, smsError: sent.success ? '' : (sent.error || 'SMS failed'), link: link };
    }
    return { success: false, error: 'Signing request not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function cancelSigning() { return _locked_(_cancelSigning_unlocked_, arguments); }
function _cancelSigning_unlocked_(sessionToken, batchId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var sh = _sgSheet_(), data = sh.getDataRange().getValues(), n = 0;
    for (var i = 1; i < data.length; i++) if (data[i][SG.BATCH] === batchId && data[i][SG.STATUS] === 'Pending') {
      sh.getRange(i + 1, SG.STATUS + 1).setValue('Cancelled'); n++;
    }
    if (!n) return { success: false, error: 'Nothing pending to cancel.' };
    var snap = _sgSnapshot_(batchId);
    _logAction_('AGREEMENT_SIGNING_CANCELLED', (snap ? snap.agreementNo : batchId) + ' — ' + n + ' pending link(s) cancelled', _admin.name);
    return { success: true, cancelled: n };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── certificate ─────────────────────────────────────────────────────────────

function _sgCertificateDoc_(batchId) {
  var snap = _sgSnapshot_(batchId); if (!snap) throw new Error('Signed text not found.');
  var data = _sgSheet_().getDataRange().getValues(), rows = [];
  for (var i = 1; i < data.length; i++) if (data[i][SG.BATCH] === batchId && data[i][SG.STATUS] === 'Signed') rows.push(data[i]);
  if (!rows.length) throw new Error('No signatures found.');
  var order = { Borrower: 0, Guarantor: 1, Witness: 2 };
  rows.sort(function (a, b) { return order[a[SG.ROLE]] - order[b[SG.ROLE]]; });
  var last = rows.map(function (r) { return String(r[SG.SIGNED]); }).sort().pop();
  return {
    pdfDoc: {
      kind: 'SIGNING CERTIFICATE', title: snap.agreementNo || batchId,
      meta: [['Borrower', snap.borrower], ['Completed', last], ['Reference', batchId]],
      stats: [['Principal', 'GHS ' + (Number(snap.principal) || 0).toFixed(2)], ['Signers', String(rows.length)], ['Loan', snap.loanId || 'Not attached']],
      kv: [['Document fingerprint (SHA-256)', snap.docHash]],
      sections: [{ title: 'Signers', headers: ['Role', 'Name', 'Phone', 'Signed at', 'Record'],
        rows: rows.map(function (r) { return [r[SG.ROLE], r[SG.NAME], '+' + r[SG.PHONE], r[SG.SIGNED], String(r[SG.RECHASH]).substring(0, 12)]; }),
        note: 'Each signer confirmed their phone number with a one-time code and approved the exact text below before signing.' }],
      signatures: (snap.lenderSig ? [{ role: 'Lender', name: snap.lenderName, typed: snap.lenderName, when: snap.createdAt, img: snap.lenderSig }] : [])
        .concat(rows.map(function (r) { return { role: r[SG.ROLE], name: r[SG.NAME], typed: r[SG.TYPED], when: r[SG.SIGNED], img: r[SG.PNG] }; })),
      text: snap.text, ref: batchId, plainFooter: true, signedLayout: true,
      footer: 'Electronic signatures — Electronic Transactions Act, 2008 (Act 772). Verify: SHA-256 of the agreement text equals the fingerprint above.'
    },
    snap: snap, rows: rows
  };
}

// Signature images for a batch, so downloaded agreements can show them.
function getAgreementSignatures(sessionToken, batchId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var data = _sgSheet_().getDataRange().getValues(), out = [];
    for (var i = 1; i < data.length; i++) if (String(data[i][SG.BATCH]) === String(batchId) && data[i][SG.STATUS] === 'Signed') {
      out.push({ role: String(data[i][SG.ROLE]), name: String(data[i][SG.NAME]), typed: String(data[i][SG.TYPED]),
                 signedAt: _sgTxt_(data[i][SG.SIGNED]), img: String(data[i][SG.PNG]) });
    }
    var snap = _sgSnapshot_(batchId);
    if (snap && snap.lenderSig) out.unshift({ role: 'Lender', name: snap.lenderName, typed: snap.lenderName, signedAt: String(snap.createdAt), img: snap.lenderSig });
    return { success: true, signatures: out };
  } catch (err) { return { success: false, error: err.message }; }
}

function getSigningCertificate(sessionToken, batchId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var sum = _sgSummaryMap_(), ok = Object.keys(sum).some(function (k) { return sum[k].batchId === batchId && sum[k].status === 'Signed'; });
    if (!ok) return { success: false, error: 'The certificate is available once everyone has signed.' };
    var c = _sgCertificateDoc_(batchId), blob = _docPdf_(c.pdfDoc);
    _logAction_('AGREEMENT_CERTIFICATE_DOWNLOADED', c.snap.agreementNo + ' (' + batchId + ')', _admin.name);
    return { success: true, base64: Utilities.base64Encode(blob.getBytes()), filename: 'Signing-Certificate-' + (c.snap.agreementNo || batchId).replace(/[^\w\-]/g, '_') + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}

function _sgArchiveCertificate_(batchId) {
  try {
    var c = _sgCertificateDoc_(batchId), blob = _docPdf_(c.pdfDoc);
    blob.setName('Signing-Certificate-' + (c.snap.agreementNo || batchId).replace(/[^\w\-]/g, '_') + '.pdf');
    _getOrCreateSubfolder_('Signed Agreements').createFile(blob);
  } catch (e) { Logger.log('_sgArchiveCertificate: ' + e.message); }
}

// ── signer (public) ─────────────────────────────────────────────────────────

function signGetRequest(token) {
  try {
    var f = _sgFindByToken_(token);
    if (!f) return { success: false, error: 'This signing link is not valid.' };
    var st = _sgEffStatus_(f.row);
    if (st === 'Cancelled') return { success: false, error: 'This signing link was cancelled. Please contact StackUp Nest.' };
    if (st === 'Expired') return { success: false, error: 'This signing link has expired. Ask StackUp Nest to send you a new one.' };
    var snap = _sgSnapshot_(f.row[SG.BATCH]);
    if (!snap) return { success: false, error: 'The agreement could not be loaded.' };
    var base = { role: f.row[SG.ROLE], name: f.row[SG.NAME], phoneMasked: _sgMask_(f.row[SG.PHONE]), agreementNo: snap.agreementNo,
                 borrower: snap.borrower, principal: Number(snap.principal) || 0, text: snap.text, docHash: snap.docHash,
                 status: st, signedAt: f.row[SG.SIGNED], logo: (typeof LOGO_URL_MAIN !== 'undefined' && LOGO_URL_MAIN) || (typeof LOGO_URL !== 'undefined' ? LOGO_URL : '') };
    if (st === 'Signed' || st === 'Declined') { base.text = ''; return { success: true, request: base }; }
    if (!f.row[SG.VIEWED]) f.sh.getRange(f.rowNum, SG.VIEWED + 1).setValue(_sgNowStr_());
    return { success: true, request: base };
  } catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}

function signSendOtp() { return _locked_(_signSendOtp_unlocked_, arguments); }
function _signSendOtp_unlocked_(token) {
  try {
    var f = _sgFindByToken_(token);
    if (!f) return { success: false, error: 'This signing link is not valid.' };
    if (_sgEffStatus_(f.row) !== 'Pending') return { success: false, error: 'This link can no longer be used.' };
    var sends = parseInt(f.row[SG.SENDS], 10) || 0, last = Number(f.row[SG.LASTOTP]) || 0, now = Date.now();
    if (sends >= SIGN_OTP_MAX_SENDS) return { success: false, error: 'Too many codes requested. Ask StackUp Nest to send a new link.' };
    if (now - last < SIGN_OTP_COOLDOWN_MS) return { success: false, error: 'Please wait a moment before requesting another code.', wait: Math.ceil((SIGN_OTP_COOLDOWN_MS - (now - last)) / 1000) };
    var code = _sgOtp_();
    var sent = _sendSms_(f.row[SG.PHONE], sms_signOtp_({ code: code, minutes: SIGN_OTP_MINUTES, host: (_sgBaseUrl_().match(/^https?:\/\/([^\/?#]+)/) || [])[1] || '' }), 'Agreement Signing Code', '', 'Signer: ' + f.row[SG.NAME], f.row[SG.NAME], 'Agreement signing code sent (code hidden).');
    if (!sent.success) return { success: false, error: 'We could not send the code. Please try again shortly.' };
    f.sh.getRange(f.rowNum, SG.OTP + 1, 1, 5).setValues([[_sgHash_(code + ':' + f.tokenHash), now + SIGN_OTP_MINUTES * 60000, 0, sends + 1, now]]);
    return { success: true, phoneMasked: _sgMask_(f.row[SG.PHONE]), cooldown: Math.ceil(SIGN_OTP_COOLDOWN_MS / 1000) };
  } catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}

function signSubmit() { return _locked_(_signSubmit_unlocked_, arguments); }
function _signSubmit_unlocked_(token, otp, typedName, signaturePng, consent, device) {
  try {
    var f = _sgFindByToken_(token);
    if (!f) return { success: false, error: 'This signing link is not valid.' };
    var st = _sgEffStatus_(f.row);
    if (st === 'Signed') return { success: false, error: 'You have already signed this agreement.' };
    if (st !== 'Pending') return { success: false, error: 'This link can no longer be used.' };
    if (consent !== true) return { success: false, error: 'Please tick the box to confirm you agree.' };
    typedName = String(typedName || '').trim();
    if (_sgNorm_(typedName) !== _sgNorm_(f.row[SG.NAME])) return { success: false, error: 'Type your name exactly as shown: ' + f.row[SG.NAME] };
    signaturePng = String(signaturePng || '');
    if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(signaturePng) || signaturePng.length < 800 || signaturePng.length > 45000)
      return { success: false, error: 'Please draw your signature in the box.' };

    // one-time code
    var otpHash = String(f.row[SG.OTP] || ''), exp = Number(f.row[SG.OTPEXP]) || 0, tries = parseInt(f.row[SG.TRIES], 10) || 0;
    if (!otpHash) return { success: false, error: 'Request a code first.' };
    if (Date.now() > exp) return { success: false, error: 'That code has expired. Request a new one.' };
    if (tries >= SIGN_OTP_MAX_TRIES) return { success: false, error: 'Too many wrong codes. Request a new code.' };
    if (_sgHash_(String(otp || '').replace(/\D/g, '') + ':' + f.tokenHash) !== otpHash) {
      f.sh.getRange(f.rowNum, SG.TRIES + 1).setValue(tries + 1);
      return { success: false, error: 'That code is not right. ' + (SIGN_OTP_MAX_TRIES - tries - 1) + ' tries left.' };
    }

    var snap = _sgSnapshot_(f.row[SG.BATCH]);
    if (!snap) return { success: false, error: 'The agreement could not be loaded.' };
    var now = _sgNowStr_(), dev = String(device || '').substring(0, 200);
    var recHash = _sgHash_([snap.docHash, f.row[SG.ROLE], f.row[SG.NAME], f.row[SG.PHONE], typedName, now, _sgHash_(signaturePng)].join('|'));
    f.sh.getRange(f.rowNum, SG.STATUS + 1).setValue('Signed');
    f.sh.getRange(f.rowNum, SG.OTP + 1, 1, 2).setValues([['', '']]);
    f.sh.getRange(f.rowNum, SG.SIGNED + 1, 1, 5).setValues([[now, typedName, signaturePng, snap.docHash, recHash]]);
    f.sh.getRange(f.rowNum, SG.DEVICE + 1).setValue(dev);
    _logAction_('AGREEMENT_SIGNED', snap.agreementNo + ' — ' + f.row[SG.ROLE] + ': ' + f.row[SG.NAME], 'Signer: ' + f.row[SG.NAME]);

    var all = f.sh.getDataRange().getValues(), complete = true;
    for (var i = 1; i < all.length; i++) if (all[i][SG.BATCH] === f.row[SG.BATCH] && all[i][SG.STATUS] === 'Pending') complete = false;
    if (complete) {
      _logAction_('AGREEMENT_FULLY_SIGNED', snap.agreementNo + ' (' + f.row[SG.BATCH] + ')', 'System');
      _sgArchiveCertificate_(f.row[SG.BATCH]);
    }
    return { success: true, signedAt: now, complete: complete, reference: String(recHash).substring(0, 12).toUpperCase() };
  } catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}


// Checks the code without using it up, so the page can unlock the signing step.
// signSubmit() re-checks the code, so this cannot be skipped.
function signVerifyOtp() { return _locked_(_signVerifyOtp_unlocked_, arguments); }
function _signVerifyOtp_unlocked_(token, otp) {
  try {
    var f = _sgFindByToken_(token);
    if (!f) return { success: false, error: 'This signing link is not valid.' };
    if (_sgEffStatus_(f.row) !== 'Pending') return { success: false, error: 'This link can no longer be used.' };
    var otpHash = String(f.row[SG.OTP] || ''), exp = Number(f.row[SG.OTPEXP]) || 0, tries = parseInt(f.row[SG.TRIES], 10) || 0;
    if (!otpHash) return { success: false, error: 'Request a code first.' };
    if (Date.now() > exp) return { success: false, error: 'That code has expired. Request a new one.', expired: true };
    if (tries >= SIGN_OTP_MAX_TRIES) return { success: false, error: 'Too many wrong codes. Request a new code.', expired: true };
    if (_sgHash_(String(otp || '').replace(/\D/g, '') + ':' + f.tokenHash) !== otpHash) {
      f.sh.getRange(f.rowNum, SG.TRIES + 1).setValue(tries + 1);
      return { success: false, error: 'That code is not right. ' + (SIGN_OTP_MAX_TRIES - tries - 1) + ' tries left.' };
    }
    return { success: true };
  } catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}

function signDecline() { return _locked_(_signDecline_unlocked_, arguments); }
function _signDecline_unlocked_(token, reason) {
  try {
    var f = _sgFindByToken_(token);
    if (!f) return { success: false, error: 'This signing link is not valid.' };
    if (_sgEffStatus_(f.row) !== 'Pending') return { success: false, error: 'This link can no longer be used.' };
    f.sh.getRange(f.rowNum, SG.STATUS + 1).setValue('Declined');
    f.sh.getRange(f.rowNum, SG.DECLINE + 1).setValue(String(reason || '').substring(0, 300));
    var snap = _sgSnapshot_(f.row[SG.BATCH]);
    _logAction_('AGREEMENT_SIGNING_DECLINED', (snap ? snap.agreementNo : '') + ' — ' + f.row[SG.ROLE] + ': ' + f.row[SG.NAME] + (reason ? ' (' + String(reason).substring(0, 100) + ')' : ''), 'Signer: ' + f.row[SG.NAME]);
    return { success: true };
  } catch (err) { return { success: false, error: 'Something went wrong. Please try again.' }; }
}

// ── existing agreements: attach / add a paper-signed copy ───────────────────

// Attach a saved (unattached) agreement to an existing loan.
function attachAgreementToLoan() { return _locked_(_attachAgreementToLoan_unlocked_, arguments); }
function _attachAgreementToLoan_unlocked_(sessionToken, agreementId, loanId, memberId, borrowerName) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    loanId = String(loanId || '').trim();
    if (!loanId) return { success: false, error: 'Choose a loan.' };
    var sh = _agreementsSheet_(), rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) if (String(rows[i][0]) === String(agreementId)) {
      sh.getRange(i + 1, 3, 1, 2).setValues([[loanId, String(memberId || '')]]);
      _logAction_('AGREEMENT_ATTACHED', String(rows[i][8] || agreementId) + ' → ' + loanId, _admin.name);
      return { success: true };
    }
    return { success: false, error: 'Agreement not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// Record an agreement that already exists outside the system (signed on paper),
// optionally with a scan/photo stored in Drive.
function addExistingAgreement() { return _locked_(_addExistingAgreement_unlocked_, arguments); }
function _addExistingAgreement_unlocked_(sessionToken, o) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    o = o || {};
    var loanId = String(o.loanId || '').trim(), name = String(o.borrowerName || '').trim();
    if (!loanId || !name) return { success: false, error: 'Choose a loan first.' };
    var agNo = String(o.agreementNo || '').trim() || ('PAPER-' + loanId);
    var sheet = _agreementsSheet_(), rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) if (String(rows[i][2]).trim() === loanId && String(rows[i][8]).trim() === agNo)
      return { success: false, error: 'This loan already has an agreement with that number.' };

    var scanUrl = '';
    if (o.fileBase64) {
      var b64 = String(o.fileBase64), mime = String(o.mimeType || '');
      if (!/^(application\/pdf|image\/(png|jpe?g|webp))$/.test(mime)) return { success: false, error: 'Upload a PDF or an image (JPG/PNG).' };
      if (b64.length > 8 * 1024 * 1024 * 1.37) return { success: false, error: 'That file is larger than 8 MB.' };
      var ext = mime === 'application/pdf' ? '.pdf' : (mime === 'image/png' ? '.png' : (mime === 'image/webp' ? '.webp' : '.jpg'));
      var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, agNo.replace(/[^\w\-]/g, '_') + '_signed' + ext);
      scanUrl = _getOrCreateSubfolder_('Agreement Scans').createFile(blob).getUrl();
    }
    var payload = { agreementNumber: agNo, generatedDate: String(o.date || ''), borrowerName: name, borrowerPhone: String(o.phone || ''),
                    loanAmount: String(o.principal || ''), uploaded: true, paperSigned: o.signed !== false, scanUrl: scanUrl };
    var agId = _autoId_('LOAN_AGREEMENTS', 'AG-', 1);
    sheet.appendRow([agId, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'), loanId,
      String(o.memberId || ''), name, parseFloat(o.principal) || 0, JSON.stringify(payload), _admin.name, agNo]);
    _logAction_('AGREEMENT_ADDED_EXISTING', agNo + ' — ' + name + ' (' + loanId + ')' + (scanUrl ? ' with scan' : ''), _admin.name);
    return { success: true, agreementId: agId };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Lender's pre-signed signature (used on every generated agreement) ───────

var ASSET_SHEET = 'APP_ASSETS';
function _assetSheet_() { return _ensureSheet_(ASSET_SHEET, ['Key', 'Value', 'Updated At', 'Updated By']); }
function _assetGet_(key) {
  var sh = _ss_().getSheetByName(ASSET_SHEET); if (!sh) return null;
  var d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) if (d[i][0] === key) return { value: String(d[i][1] || ''), at: _sgTxt_(d[i][2]), by: String(d[i][3] || '') };
  return null;
}
function _assetSet_(key, value, by) {
  var sh = _assetSheet_(), d = sh.getDataRange().getValues(), now = _sgNowStr_();
  for (var i = 1; i < d.length; i++) if (d[i][0] === key) { sh.getRange(i + 1, 2, 1, 3).setValues([[value, now, by]]); return; }
  sh.appendRow([key, value, now, by]);
}
function _lenderSigGet_() {
  var img = _assetGet_('lender_signature'), nm = _assetGet_('lender_signature_name');
  return { img: img ? img.value : '', name: nm ? nm.value : '', at: img ? img.at : '', by: img ? img.by : '' };
}

function getLenderSignature(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var g = _lenderSigGet_();
    return { success: true, img: g.img, name: g.name, updatedAt: g.at, updatedBy: g.by };
  } catch (err) { return { success: false, error: err.message }; }
}

function setLenderSignature() { return _locked_(_setLenderSignature_unlocked_, arguments); }
function _setLenderSignature_unlocked_(sessionToken, png, name) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    png = String(png || ''); name = String(name || '').trim();
    if (!png) {
      _assetSet_('lender_signature', '', _admin.name);
      _logAction_('LENDER_SIGNATURE_REMOVED', 'Lender signature removed', _admin.name);
      return { success: true, removed: true };
    }
    if (name.length < 3 || name.length > 80) return { success: false, error: 'Enter the lender\'s full name.' };
    if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(png) || png.length < 800 || png.length > 45000)
      return { success: false, error: 'That signature image is not usable. Draw it again or upload a smaller image.' };
    _assetSet_('lender_signature', png, _admin.name);
    _assetSet_('lender_signature_name', name, _admin.name);
    _logAction_('LENDER_SIGNATURE_SET', 'Lender signature saved for ' + name, _admin.name);
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}