// ══════════════════════════════════════════════════════════════════════════════
//  ReceiptTemplate.gs — ONE receipt design, used everywhere a receipt is made.
//  (PDF downloads, PDF email attachments and the receipt card inside emails.)
//
//  The ADMIN and PORTAL projects are separate Apps Script projects, so this file
//  exists in both, byte-for-byte the same. Change one, change the other.
//
//  Table-based, inline styles only: renders the same in the Apps Script
//  HTML→PDF converter and in Gmail / Outlook / Apple Mail.
// ══════════════════════════════════════════════════════════════════════════════

var _RCP_INK    = '#14231b';
var _RCP_GREEN  = '#16a06b';
var _RCP_SOFT   = '#eef8f3';
var _RCP_MUTED  = '#6b7a72';
var _RCP_LINE   = '#d9e4de';
var _RCP_FONT   = 'Arial,Helvetica,sans-serif';

function _rcpEsc(v) {
  return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function _rcpMoney(n) {
  var x = parseFloat(String(n).replace(/[^0-9.\-]/g, ''));
  if (isNaN(x)) x = 0;
  var s = x.toFixed(2), p = s.split('.'), i = p[0], o = '';
  while (i.length > 3) { o = ',' + i.slice(-3) + o; i = i.slice(0, -3); }
  return 'GHS ' + i + o + '.' + p[1];
}

// 150.5 -> "One hundred and fifty Ghana cedis, fifty pesewas only"
function _rcpWords(n) {
  var x = Math.round((parseFloat(n) || 0) * 100);
  var ced = Math.floor(x / 100), pes = x % 100;
  var ones = ['', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve',
              'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
  var tens = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
  function below1000(v) {
    var out = '';
    if (v >= 100) { out += ones[Math.floor(v / 100)] + ' hundred'; v %= 100; if (v) out += ' and '; }
    if (v >= 20) { out += tens[Math.floor(v / 10)]; if (v % 10) out += '-' + ones[v % 10]; }
    else if (v > 0) out += ones[v];
    return out;
  }
  function say(v) {
    if (v === 0) return 'zero';
    var parts = [], units = [[1000000000, 'billion'], [1000000, 'million'], [1000, 'thousand']];
    units.forEach(function (u) {
      if (v >= u[0]) { parts.push(below1000(Math.floor(v / u[0])) + ' ' + u[1]); v %= u[0]; }
    });
    if (v > 0) parts.push((parts.length && v < 100 ? 'and ' : '') + below1000(v));
    return parts.join(' ');
  }
  var t = say(ced) + ' Ghana cedi' + (ced === 1 ? '' : 's');
  if (pes) t += ', ' + say(pes) + ' pesewa' + (pes === 1 ? '' : 's');
  return t.charAt(0).toUpperCase() + t.slice(1) + ' only';
}

// The logo URL differs per project (script property in ADMIN, constants in PORTAL).
function _rcpLogoUrl() {
  try { if (typeof LOGO_URL_MAIN !== 'undefined' && LOGO_URL_MAIN) return LOGO_URL_MAIN; } catch (e) {}
  try { if (typeof LOGO_URL !== 'undefined' && LOGO_URL) return LOGO_URL; } catch (e) {}
  return '';
}

// PDFs embed the logo as data so the converter never has to fetch it.
// Emails keep the plain URL (Gmail strips data: images).
function _rcpLogoSrc(forPdf) {
  var url = _rcpLogoUrl();
  if (!url || !forPdf) return url;
  try {
    var cache = CacheService.getScriptCache(), key = 'rcp_logo_' + Utilities.base64EncodeWebSafe(url).slice(-40);
    var hit = cache.get(key);
    if (hit) return hit;
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() === 200) {
      var blob = res.getBlob(), data = 'data:' + (blob.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(blob.getBytes());
      if (data.length < 95000) cache.put(key, data, 21600);
      return data;
    }
  } catch (e) {}
  return url;
}

// A barcode-style strip drawn from the receipt number (decorative, but it makes
// every receipt look and feel like a printed one).
function _rcpBars(seed) {
  var s = String(seed || 'SN'), cells = '', i, code, w;
  for (i = 0; i < 46; i++) {
    code = s.charCodeAt(i % s.length) + i * 7;
    w = 1 + (code % 3);
    cells += '<td width="' + w + '" bgcolor="' + (i % 2 === 0 ? _RCP_INK : '#ffffff') + '" style="width:' + w + 'px;height:30px;font-size:0;line-height:0;">&nbsp;</td>';
    if (i % 2 === 0) cells += '<td width="1" style="width:1px;font-size:0;">&nbsp;</td>';
  }
  return '<table cellpadding="0" cellspacing="0" border="0" align="center" style="border-collapse:collapse;"><tr>' + cells + '</tr></table>';
}

function _rcpTear() {
  return '<tr><td style="padding:0 22px;"><div style="border-top:2px dashed ' + _RCP_LINE + ';font-size:0;line-height:0;height:0;">&nbsp;</div></td></tr>';
}

function _rcpRow(label, value, strong) {
  return '<tr>' +
    '<td style="padding:7px 0;font-family:' + _RCP_FONT + ';font-size:12px;color:' + _RCP_MUTED + ';width:42%;vertical-align:top;">' + _rcpEsc(label) + '</td>' +
    '<td style="padding:7px 0;font-family:' + _RCP_FONT + ';font-size:13px;color:' + _RCP_INK + ';text-align:right;vertical-align:top;' + (strong ? 'font-weight:700;' : 'font-weight:600;') + '">' + _rcpEsc(value) + '</td>' +
  '</tr>';
}

/**
 * r = {
 *   kind:    'contribution' | 'repayment'
 *   no:      receipt / record number            (required)
 *   date:    already-formatted date string
 *   name, memberId
 *   amount:  number
 *   method:  payment method
 *   loanId:  (repayment) loan the money went to
 *   balance: (repayment) balance still owed after this payment; omit if unknown
 *   notes:   free text
 * }
 * opts = { pdf: true } for the PDF page, otherwise it is the email card.
 */
function _receiptHtml(r, opts) {
  opts = opts || {};
  var isRepay  = r.kind === 'repayment';
  var cleared  = isRepay && r.balance != null && r.balance !== '' && parseFloat(r.balance) <= 0;
  var heading  = isRepay ? 'Loan Repayment' : 'Savings Contribution';
  var stamp    = cleared ? 'LOAN CLEARED' : (isRepay ? 'PAYMENT RECEIVED' : 'PAID');
  var logo     = _rcpLogoSrc(!!opts.pdf);
  var logoHtml = logo
    ? '<img src="' + logo + '" alt="StackUp Nest" height="64" style="height:64px;width:auto;max-width:220px;border:0;display:inline-block;" />'
    : '<div style="font-family:' + _RCP_FONT + ';font-size:22px;font-weight:700;color:' + _RCP_GREEN + ';">StackUp Nest</div>';

  var details = [];
  details.push(_rcpRow('Received from', r.name || '—', true));
  if (r.memberId) details.push(_rcpRow('Member ID', r.memberId));
  if (isRepay && r.loanId) details.push(_rcpRow('Loan', r.loanId));
  details.push(_rcpRow('Payment method', r.method || '—'));
  if (isRepay && r.balance != null && r.balance !== '') details.push(_rcpRow('Balance after payment', _rcpMoney(r.balance)));
  if (r.notes) details.push(_rcpRow('Notes', r.notes));

  var radius = opts.pdf ? '' : 'border-radius:14px;';
  var card =
  '<table cellpadding="0" cellspacing="0" border="0" align="center" width="380" style="width:380px;max-width:100%;border-collapse:separate;background:#ffffff;border:1px solid ' + _RCP_LINE + ';' + radius + '">' +
    // top accent
    '<tr><td height="8" bgcolor="' + _RCP_GREEN + '" style="height:8px;font-size:0;line-height:0;' + (opts.pdf ? '' : 'border-radius:14px 14px 0 0;') + '">&nbsp;</td></tr>' +
    // logo block
    '<tr><td align="center" style="padding:22px 22px 6px;">' + logoHtml +
      '<div style="font-family:' + _RCP_FONT + ';font-size:11px;letter-spacing:1.5px;color:' + _RCP_MUTED + ';margin-top:8px;">COMMUNITY SAVINGS &amp; LOANS</div></td></tr>' +
    // title
    '<tr><td align="center" style="padding:14px 22px 4px;">' +
      '<div style="font-family:' + _RCP_FONT + ';font-size:12px;letter-spacing:3px;font-weight:700;color:' + _RCP_INK + ';">OFFICIAL RECEIPT</div>' +
      '<div style="font-family:' + _RCP_FONT + ';font-size:13px;color:' + _RCP_GREEN + ';font-weight:700;margin-top:4px;">' + _rcpEsc(heading) + '</div></td></tr>' +
    // receipt no / date
    '<tr><td style="padding:14px 22px 14px;"><table cellpadding="0" cellspacing="0" border="0" width="100%" style="border-collapse:collapse;"><tr>' +
      '<td style="font-family:' + _RCP_FONT + ';font-size:11px;color:' + _RCP_MUTED + ';">RECEIPT NO.<br><span style="font-family:\'Courier New\',monospace;font-size:14px;font-weight:700;color:' + _RCP_INK + ';">' + _rcpEsc(r.no) + '</span></td>' +
      '<td align="right" style="font-family:' + _RCP_FONT + ';font-size:11px;color:' + _RCP_MUTED + ';">DATE<br><span style="font-size:14px;font-weight:700;color:' + _RCP_INK + ';">' + _rcpEsc(r.date) + '</span></td>' +
    '</tr></table></td></tr>' +
    _rcpTear() +
    // amount
    '<tr><td style="padding:18px 22px 6px;"><table cellpadding="0" cellspacing="0" border="0" width="100%" style="border-collapse:separate;background:' + _RCP_SOFT + ';' + (opts.pdf ? '' : 'border-radius:10px;') + '"><tr><td align="center" style="padding:16px 12px 14px;">' +
      '<div style="font-family:' + _RCP_FONT + ';font-size:11px;letter-spacing:1.5px;color:' + _RCP_MUTED + ';">AMOUNT RECEIVED</div>' +
      '<div style="font-family:' + _RCP_FONT + ';font-size:30px;font-weight:700;color:' + _RCP_INK + ';margin:6px 0 4px;">' + _rcpEsc(_rcpMoney(r.amount)) + '</div>' +
      '<div style="font-family:' + _RCP_FONT + ';font-size:11px;font-style:italic;color:' + _RCP_MUTED + ';line-height:1.5;">' + _rcpEsc(_rcpWords(r.amount)) + '</div>' +
    '</td></tr></table></td></tr>' +
    // details
    '<tr><td style="padding:10px 22px 4px;"><table cellpadding="0" cellspacing="0" border="0" width="100%" style="border-collapse:collapse;">' + details.join('') + '</table></td></tr>' +
    // stamp
    '<tr><td align="center" style="padding:14px 22px 18px;"><table cellpadding="0" cellspacing="0" border="0" align="center" style="border-collapse:separate;border:3px double ' + _RCP_GREEN + ';' + (opts.pdf ? '' : 'border-radius:8px;') + '"><tr><td style="padding:7px 20px;font-family:' + _RCP_FONT + ';font-size:15px;font-weight:700;letter-spacing:3px;color:' + _RCP_GREEN + ';">' + stamp + '</td></tr></table></td></tr>' +
    _rcpTear() +
    // barcode + footer
    '<tr><td align="center" style="padding:16px 22px 6px;">' + _rcpBars(r.no) +
      '<div style="font-family:\'Courier New\',monospace;font-size:10px;letter-spacing:2px;color:' + _RCP_MUTED + ';margin-top:6px;">' + _rcpEsc(r.no) + '</div></td></tr>' +
    '<tr><td align="center" style="padding:8px 26px 20px;font-family:' + _RCP_FONT + ';font-size:11px;line-height:1.6;color:' + _RCP_MUTED + ';">' +
      'Thank you for being part of StackUp Nest.<br>This receipt is computer-generated from our records and is valid without a signature.</td></tr>' +
  '</table>';
  return card;
}

// Full PDF page: the receipt centred on a soft grey sheet.
function _receiptPdf(r) {
  var html = '<html><body style="margin:0;padding:0;background:#eef1ef;">' +
    '<table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#eef1ef" style="background:#eef1ef;"><tr><td align="center" style="padding:40px 20px;">' +
    _receiptHtml(r, { pdf: true }) +
    '</td></tr></table></body></html>';
  return Utilities.newBlob(html, 'text/html', 'receipt.html').getAs('application/pdf');
}
