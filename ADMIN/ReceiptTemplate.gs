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
      '<div style="font-family:' + _RCP_FONT + ';font-size:11px;letter-spacing:1.5px;color:' + _RCP_MUTED + ';margin-top:8px;">STACKUP NEST</div></td></tr>' +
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

// ══════════════════════════════════════════════════════════════════════════════
//  Statement / report PDFs — same look as the receipt (logo, green accent,
//  soft panels, dashed dividers, barcode footer).
//
//  d = {
//    kind:     'STATEMENT' (small letter-spaced label above the title)
//    title:    'General Statement'
//    meta:     [['Period','1 Oct to 31 Oct'], ['Prepared for','Ama (SN-004)']]
//    stats:    [['Money in','GHS 1,000.00'], ['Money out','GHS 0.00', true /*red*/]]   (cards)
//    kv:       [['Label','Value'], ...]                (simple two-column list)
//    sections: [{ title, headers:[..], rows:[[..]], align:['l','r',..], empty:'text', note:'text' }]
//    ref:      string for the barcode strip
//    footer:   extra line under the standard one
//    small:    true for wide tables (smaller type)
//  }
// ══════════════════════════════════════════════════════════════════════════════
function _docHtml(d) {
  var logo = _rcpLogoSrc(true), fs = d.small ? 10 : 12.5;
  var logoHtml = logo
    ? '<img src="' + logo + '" alt="StackUp Nest" height="46" style="height:46px;width:auto;border:0;" />'
    : '<span style="font-family:' + _RCP_FONT + ';font-size:20px;font-weight:700;color:' + _RCP_GREEN + ';">StackUp Nest</span>';
  var h = '<html><body style="margin:0;padding:0;background:#ffffff;">' +
    '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">' +
    '<tr><td height="8" bgcolor="' + _RCP_GREEN + '" style="height:8px;font-size:0;line-height:0;">&nbsp;</td></tr>' +
    '<tr><td style="padding:20px 8px 6px;"><table width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
      '<td valign="middle">' + logoHtml + '<div style="font-family:' + _RCP_FONT + ';font-size:10px;letter-spacing:2px;color:' + _RCP_MUTED + ';margin-top:5px;">STACKUP NEST</div></td>' +
      '<td valign="middle" align="right"><div style="font-family:' + _RCP_FONT + ';font-size:10px;letter-spacing:3px;font-weight:700;color:' + _RCP_MUTED + ';">' + _rcpEsc(d.kind || 'STATEMENT') + '</div>' +
      '<div style="font-family:' + _RCP_FONT + ';font-size:20px;font-weight:700;color:' + _RCP_INK + ';margin-top:3px;">' + _rcpEsc(d.title) + '</div></td>' +
    '</tr></table></td></tr>';

  if (d.meta && d.meta.length) {
    h += '<tr><td style="padding:6px 8px 10px;"><table width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
      d.meta.map(function (m) {
        return '<td style="font-family:' + _RCP_FONT + ';font-size:11px;color:' + _RCP_MUTED + ';padding-right:18px;">' + _rcpEsc(String(m[0]).toUpperCase()) +
          '<br><span style="font-size:13.5px;font-weight:700;color:' + _RCP_INK + ';">' + _rcpEsc(m[1]) + '</span></td>';
      }).join('') + '</tr></table></td></tr>';
  }
  h += '<tr><td style="padding:0 8px;"><div style="border-top:2px dashed ' + _RCP_LINE + ';font-size:0;line-height:0;height:0;">&nbsp;</div></td></tr>';

  if (d.stats && d.stats.length) {
    var per = Math.min(d.stats.length, 4), cells = '';
    d.stats.forEach(function (st, i) {
      cells += '<td width="' + Math.floor(100 / per) + '%" bgcolor="' + _RCP_SOFT + '" style="padding:11px 12px;border:4px solid #ffffff;">' +
        '<div style="font-family:' + _RCP_FONT + ';font-size:10.5px;letter-spacing:1.2px;color:' + _RCP_MUTED + ';">' + _rcpEsc(String(st[0]).toUpperCase()) + '</div>' +
        '<div style="font-family:' + _RCP_FONT + ';font-size:15px;font-weight:700;color:' + (st[2] ? '#c62828' : _RCP_INK) + ';margin-top:3px;">' + _rcpEsc(st[1]) + '</div></td>';
      if ((i + 1) % per === 0 && i + 1 < d.stats.length) cells += '</tr><tr>';
    });
    h += '<tr><td style="padding:12px 4px 4px;"><table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:separate;"><tr>' + cells + '</tr></table></td></tr>';
  }

  if (d.signedLayout) {
    // body first, then signatures, then the audit details
  if (d.text) {
    h += '<tr><td style="padding:18px 8px 6px;"><div style="font-family:' + _RCP_FONT + ';font-size:12.5px;font-weight:700;letter-spacing:2px;color:' + _RCP_GREEN + ';">AGREEMENT TEXT (AS SIGNED)</div></td></tr>' +
      '<tr><td style="padding:4px 8px;font-family:' + _RCP_FONT + ';font-size:12px;line-height:1.6;color:' + _RCP_INK + ';">' +
      _rcpEsc(d.text).replace(/\n/g, '<br>') + '</td></tr>';
  }

  if (d.signatures && d.signatures.length) {
    h += '<tr><td style="padding:16px 8px 6px;"><div style="font-family:' + _RCP_FONT + ';font-size:12.5px;font-weight:700;letter-spacing:2px;color:' + _RCP_GREEN + ';">SIGNATURES</div></td></tr>' +
      '<tr><td style="padding:0 8px;"><table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">';
    for (var si = 0; si < d.signatures.length; si += 2) {
      h += '<tr>';
      for (var sj = si; sj < si + 2; sj++) {
        var sg = d.signatures[sj];
        h += sg ? '<td width="50%" valign="top" style="padding:10px;border:1px solid ' + _RCP_LINE + ';">' +
          '<div style="font-family:' + _RCP_FONT + ';font-size:10.5px;letter-spacing:1.5px;color:' + _RCP_MUTED + ';">' + _rcpEsc(String(sg.role).toUpperCase()) + '</div>' +
          (sg.img ? '<img src="' + sg.img + '" height="52" style="height:52px;width:auto;border:0;margin:6px 0;" />' : '<div style="height:52px;">&nbsp;</div>') +
          '<div style="border-top:1px solid ' + _RCP_INK + ';font-family:' + _RCP_FONT + ';font-size:14px;font-weight:700;color:' + _RCP_INK + ';padding-top:4px;">' + _rcpEsc(sg.typed || sg.name) + '</div>' +
          '<div style="font-family:' + _RCP_FONT + ';font-size:10.5px;color:' + _RCP_MUTED + ';margin-top:2px;">Signed electronically ' + _rcpEsc(sg.when || '') + '</div></td>'
          : '<td width="50%">&nbsp;</td>';
      }
      h += '</tr>';
    }
    h += '</table></td></tr>';
  }
  if (d.kv && d.kv.length) {
    h += '<tr><td style="padding:10px 8px 4px;"><table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">' +
      d.kv.map(function (r, i) {
        return '<tr><td width="38%" style="padding:9px 8px;font-family:' + _RCP_FONT + ';font-size:13.5px;color:' + _RCP_MUTED + ';border-bottom:1px solid ' + _RCP_LINE + ';' + (i % 2 ? '' : 'background:#f7fbf9;') + '">' + _rcpEsc(r[0]) + '</td>' +
          '<td style="padding:9px 8px;font-family:' + _RCP_FONT + ';font-size:14.5px;font-weight:700;color:' + _RCP_INK + ';border-bottom:1px solid ' + _RCP_LINE + ';' + (i % 2 ? '' : 'background:#f7fbf9;') + '">' + _rcpEsc(r[1]) + '</td></tr>';
      }).join('') + '</table></td></tr>';
  }

  (d.sections || []).forEach(function (sec) {
    h += '<tr><td style="padding:16px 8px 6px;"><div style="font-family:' + _RCP_FONT + ';font-size:12.5px;font-weight:700;letter-spacing:2px;color:' + _RCP_GREEN + ';">' + _rcpEsc(String(sec.title).toUpperCase()) + '</div></td></tr>';
    if (!sec.rows || !sec.rows.length) {
      h += '<tr><td style="padding:6px 8px 4px;font-family:' + _RCP_FONT + ';font-size:12px;color:' + _RCP_MUTED + ';">' + _rcpEsc(sec.empty || 'No records in this period.') + '</td></tr>';
    } else {
      var al = sec.align || [];
      h += '<tr><td style="padding:0 8px;"><table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">' +
        '<tr>' + sec.headers.map(function (x, i) {
          return '<td bgcolor="' + _RCP_SOFT + '" style="padding:7px 6px;font-family:' + _RCP_FONT + ';font-size:' + (fs - 2) + 'px;font-weight:700;letter-spacing:.8px;color:' + _RCP_INK + ';border-bottom:2px solid ' + _RCP_GREEN + ';text-align:' + (al[i] === 'r' ? 'right' : 'left') + ';">' + _rcpEsc(String(x).toUpperCase()) + '</td>';
        }).join('') + '</tr>' +
        sec.rows.map(function (r, ri) {
          return '<tr>' + r.map(function (c, i) {
            return '<td style="padding:6px;font-family:' + _RCP_FONT + ';font-size:' + fs + 'px;color:' + _RCP_INK + ';border-bottom:1px solid ' + _RCP_LINE + ';text-align:' + (al[i] === 'r' ? 'right' : 'left') + ';' + (ri % 2 ? 'background:#f7fbf9;' : '') + '">' + _rcpEsc(c) + '</td>';
          }).join('') + '</tr>';
        }).join('') + '</table></td></tr>';
    }
    if (sec.note) h += '<tr><td style="padding:6px 8px 0;font-family:' + _RCP_FONT + ';font-size:11.5px;color:' + _RCP_MUTED + ';">' + _rcpEsc(sec.note) + '</td></tr>';
  });

  } else {
  if (d.kv && d.kv.length) {
    h += '<tr><td style="padding:10px 8px 4px;"><table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">' +
      d.kv.map(function (r, i) {
        return '<tr><td width="38%" style="padding:9px 8px;font-family:' + _RCP_FONT + ';font-size:13.5px;color:' + _RCP_MUTED + ';border-bottom:1px solid ' + _RCP_LINE + ';' + (i % 2 ? '' : 'background:#f7fbf9;') + '">' + _rcpEsc(r[0]) + '</td>' +
          '<td style="padding:9px 8px;font-family:' + _RCP_FONT + ';font-size:14.5px;font-weight:700;color:' + _RCP_INK + ';border-bottom:1px solid ' + _RCP_LINE + ';' + (i % 2 ? '' : 'background:#f7fbf9;') + '">' + _rcpEsc(r[1]) + '</td></tr>';
      }).join('') + '</table></td></tr>';
  }

  (d.sections || []).forEach(function (sec) {
    h += '<tr><td style="padding:16px 8px 6px;"><div style="font-family:' + _RCP_FONT + ';font-size:12.5px;font-weight:700;letter-spacing:2px;color:' + _RCP_GREEN + ';">' + _rcpEsc(String(sec.title).toUpperCase()) + '</div></td></tr>';
    if (!sec.rows || !sec.rows.length) {
      h += '<tr><td style="padding:6px 8px 4px;font-family:' + _RCP_FONT + ';font-size:12px;color:' + _RCP_MUTED + ';">' + _rcpEsc(sec.empty || 'No records in this period.') + '</td></tr>';
    } else {
      var al = sec.align || [];
      h += '<tr><td style="padding:0 8px;"><table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">' +
        '<tr>' + sec.headers.map(function (x, i) {
          return '<td bgcolor="' + _RCP_SOFT + '" style="padding:7px 6px;font-family:' + _RCP_FONT + ';font-size:' + (fs - 2) + 'px;font-weight:700;letter-spacing:.8px;color:' + _RCP_INK + ';border-bottom:2px solid ' + _RCP_GREEN + ';text-align:' + (al[i] === 'r' ? 'right' : 'left') + ';">' + _rcpEsc(String(x).toUpperCase()) + '</td>';
        }).join('') + '</tr>' +
        sec.rows.map(function (r, ri) {
          return '<tr>' + r.map(function (c, i) {
            return '<td style="padding:6px;font-family:' + _RCP_FONT + ';font-size:' + fs + 'px;color:' + _RCP_INK + ';border-bottom:1px solid ' + _RCP_LINE + ';text-align:' + (al[i] === 'r' ? 'right' : 'left') + ';' + (ri % 2 ? 'background:#f7fbf9;' : '') + '">' + _rcpEsc(c) + '</td>';
          }).join('') + '</tr>';
        }).join('') + '</table></td></tr>';
    }
    if (sec.note) h += '<tr><td style="padding:6px 8px 0;font-family:' + _RCP_FONT + ';font-size:11.5px;color:' + _RCP_MUTED + ';">' + _rcpEsc(sec.note) + '</td></tr>';
  });

  if (d.signatures && d.signatures.length) {
    h += '<tr><td style="padding:16px 8px 6px;"><div style="font-family:' + _RCP_FONT + ';font-size:12.5px;font-weight:700;letter-spacing:2px;color:' + _RCP_GREEN + ';">SIGNATURES</div></td></tr>' +
      '<tr><td style="padding:0 8px;"><table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">';
    for (var si = 0; si < d.signatures.length; si += 2) {
      h += '<tr>';
      for (var sj = si; sj < si + 2; sj++) {
        var sg = d.signatures[sj];
        h += sg ? '<td width="50%" valign="top" style="padding:10px;border:1px solid ' + _RCP_LINE + ';">' +
          '<div style="font-family:' + _RCP_FONT + ';font-size:10.5px;letter-spacing:1.5px;color:' + _RCP_MUTED + ';">' + _rcpEsc(String(sg.role).toUpperCase()) + '</div>' +
          (sg.img ? '<img src="' + sg.img + '" height="52" style="height:52px;width:auto;border:0;margin:6px 0;" />' : '<div style="height:52px;">&nbsp;</div>') +
          '<div style="border-top:1px solid ' + _RCP_INK + ';font-family:' + _RCP_FONT + ';font-size:14px;font-weight:700;color:' + _RCP_INK + ';padding-top:4px;">' + _rcpEsc(sg.typed || sg.name) + '</div>' +
          '<div style="font-family:' + _RCP_FONT + ';font-size:10.5px;color:' + _RCP_MUTED + ';margin-top:2px;">Signed electronically ' + _rcpEsc(sg.when || '') + '</div></td>'
          : '<td width="50%">&nbsp;</td>';
      }
      h += '</tr>';
    }
    h += '</table></td></tr>';
  }
  if (d.text) {
    h += '<tr><td style="padding:18px 8px 6px;"><div style="font-family:' + _RCP_FONT + ';font-size:12.5px;font-weight:700;letter-spacing:2px;color:' + _RCP_GREEN + ';">AGREEMENT TEXT (AS SIGNED)</div></td></tr>' +
      '<tr><td style="padding:4px 8px;font-family:' + _RCP_FONT + ';font-size:12px;line-height:1.6;color:' + _RCP_INK + ';">' +
      _rcpEsc(d.text).replace(/\n/g, '<br>') + '</td></tr>';
  }

  }

  h += '<tr><td style="padding:22px 8px 0;"><div style="border-top:2px dashed ' + _RCP_LINE + ';font-size:0;line-height:0;height:0;">&nbsp;</div></td></tr>' +
    '<tr><td align="center" style="padding:14px 8px 4px;">' + _rcpBars(d.ref || d.title) + '</td></tr>' +
    '<tr><td align="center" style="padding:6px 20px 4px;font-family:' + _RCP_FONT + ';font-size:11.5px;line-height:1.6;color:' + _RCP_MUTED + ';">' +
      'Generated ' + _rcpEsc(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm')) + ' from the StackUp Nest records.' + (d.plainFooter ? '' : ' Computer-generated; valid without a signature.') +
      (d.footer ? '<br>' + _rcpEsc(d.footer) : '') + '</td></tr>' +
    '</table></body></html>';
  return h;
}

function _docPdf(d) {
  return Utilities.newBlob(_docHtml(d), 'text/html', 'document.html').getAs('application/pdf');
}
