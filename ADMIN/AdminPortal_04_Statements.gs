// AdminPortal (part 04): General Statement (group cash book).
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── General Statement (group-wide cash book) ────────────────────────────────
// One chronological statement of every recorded money movement in the group,
// with the fund balance before and after each one. Built only from the existing
// ledgers - nothing here writes to a sheet.
//
// Money IN : contributions, loan repayments, penalties marked Paid, default
//            interest marked Paid.
// Money OUT: loans issued, loan top-ups, dividends, year-end cashouts marked
//            Distributed.
// "Memo" rows carry no cash: penalties/default interest still unpaid or
// waived, cashouts still pending, and anything voided. They are listed for the
// audit trail but never touch the balance.
//
// Penalties, default interest and cashouts only store the date they were
// CHARGED, not the date they were settled, so the settlement date is read back
// from the activity log (and the settle note for default interest); if that is
// missing the charge date is used.
var _GS_KINDS = {
  contribution: { label: 'Contribution',     order: 1, dir: 'in'  },
  repayment:    { label: 'Loan repayment',   order: 2, dir: 'in'  },
  penalty:      { label: 'Penalty',          order: 3, dir: 'in'  },
  defint:       { label: 'Default interest', order: 4, dir: 'in'  },
  loan:         { label: 'Loan issued',      order: 5, dir: 'out' },
  topup:        { label: 'Loan top-up',      order: 6, dir: 'out' },
  dividend:     { label: 'Dividend',         order: 7, dir: 'out' },
  cashout:      { label: 'Year-end cashout', order: 8, dir: 'out' },
  expense:      { label: 'Group expense',    order: 9, dir: 'out' }
};

function _gsR2_(n) { return Math.round((parseFloat(n) || 0) * 100) / 100; }

function _gsBuild_() {
  var ev = [], seq = 0;
  function add(kind, date, id, memberId, name, desc, method, amount, status, cash, extra) {
    var e = { kind: kind, date: date || '', id: String(id || ''), memberId: String(memberId || ''), name: String(name || ''),
              desc: String(desc || ''), method: String(method || ''), amount: _gsR2_(amount), status: String(status || ''),
              cash: !!cash, seq: seq++, prin: 0, intr: 0, before: null, after: null };
    if (extra) { for (var k in extra) e[k] = extra[k]; }
    ev.push(e);
  }
  var pos = { loansOutstanding: 0, unpaidPenalties: 0, unpaidDefaultInterest: 0, pendingCashouts: 0 };

  // Settlement dates that the ledgers themselves don't keep.
  var penPaidOn = {}, topups = {}, cashoutOn = {};
  _optSheetData_('LOGS').forEach(function(r, i) {
    if (!i) return;
    var action = String(r[3] || ''), det = String(r[4] || ''), day = _isoDayValue_(r[1]);
    if (action === 'PENALTY_PAID') {
      var pid = det.split(/\s/)[0]; if (pid) penPaidOn[pid] = day;
    } else if (action === 'LOAN_TOPUP') {
      var m = det.match(/^(\S+)\s+\S+\s+\+GHS\s+([\d,.]+)/);
      if (m) { (topups[m[1]] = topups[m[1]] || []).push({ date: day, amount: _gsR2_(String(m[2]).replace(/,/g, '')) }); }
    } else if (action === 'CASHOUT_DISTRIBUTED') {
      var ym = det.match(/^(\d{4})/); if (ym) cashoutOn[ym[1]] = day;
    }
  });

  // Contributions
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    var v = _isVoidFlag_(r[8]);
    add('contribution', _isoDayValue_(r[1]), r[0], r[2], r[3], r[6], r[5], r[4], v ? 'Voided' : 'Paid', !v);
  });

  // Loans (the opening principal excludes any later top-ups, which are their own rows)
  var loanPrincipal = {};
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    var id = String(r[0]).trim(), status = String(r[11] || ''), v = status === 'Voided';
    var tu = topups[id] || [], tuSum = 0;
    tu.forEach(function(t) { tuSum += t.amount; });
    var principal = _gsR2_(r[4]);
    var base = Math.max(0, _gsR2_(principal - tuSum));
    var desc = 'Interest ' + (parseFloat(r[5]) || 0) + '% (GHS ' + _gsR2_(r[6]).toFixed(2) + ') · repayable GHS ' +
      _gsR2_(r[7]).toFixed(2) + ' · due ' + _fmtDate_(r[10]);
    add('loan', _isoDayValue_(r[1]), id, r[2], r[3], desc, r[17] || '', base, status, !v);
    tu.forEach(function(t) { add('topup', t.date, id, r[2], r[3], 'Added to loan ' + id, '', t.amount, status, !v); });
    loanPrincipal[id] = v ? null : principal;
    if (status === 'Active' || status === 'Partial' || status === 'Overdue') pos.loansOutstanding += _gsR2_(r[9]);
  });

  // Repayments. Each payment is split principal-first (the same rule the
  // dashboard uses), so the statement can show how much was interest earned.
  var repList = [];
  _getSheet_('REPAYMENTS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    repList.push({ i: i, r: r, date: _isoDayValue_(r[1]), voided: _isVoidFlag_(r[8]), prin: 0, intr: 0 });
  });
  var remain = {};
  repList.filter(function(x) { return !x.voided; })
    .sort(function(a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.i - b.i; })
    .forEach(function(x) {
      var lid = String(x.r[2]).trim(), amt = _gsR2_(x.r[5]);
      if (remain[lid] === undefined) remain[lid] = (loanPrincipal[lid] === undefined || loanPrincipal[lid] === null) ? Infinity : loanPrincipal[lid];
      var p = Math.min(amt, remain[lid]);
      x.prin = _gsR2_(p); x.intr = _gsR2_(amt - p);
      if (remain[lid] !== Infinity) remain[lid] = Math.max(0, remain[lid] - p);
    });
  repList.forEach(function(x) {
    var r = x.r, note = String(r[7] || '').trim();
    add('repayment', x.date, r[0], r[3], r[4], 'Payment on loan ' + r[2] + (note ? ' · ' + note : ''), r[6], r[5],
      x.voided ? 'Voided' : 'Paid', !x.voided, { prin: x.voided ? 0 : x.prin, intr: x.voided ? 0 : x.intr });
  });

  // Penalties: cash only once marked Paid.
  _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(r, i) {
    if (!i || !r[0]) return;
    var s = String(r[6] || 'Unpaid'), note = String(r[7] || '').trim();
    var desc = String(r[4] || 'Penalty') + (note ? ' · ' + note : '');
    if (s === 'Paid') {
      var day = penPaidOn[r[0]] || _isoDayValue_(r[1]);
      if (day !== _isoDayValue_(r[1])) desc += ' (charged ' + _fmtDate_(r[1]) + ')';
      add('penalty', day, r[0], r[2], r[3], desc, '', r[5], 'Paid', true);
    } else {
      if (s === 'Unpaid') pos.unpaidPenalties += _gsR2_(r[5]);
      add('penalty', _isoDayValue_(r[1]), r[0], r[2], r[3], desc, '', r[5], s, false);
    }
  });

  // Default interest: cash only once marked Paid.
  _optSheetData_('LOAN_DEFAULT_INTEREST').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var desc = 'Cycle ' + r[6] + ' on loan ' + r[2] + (r[5] ? ' (installment ' + r[5] + ')' : '');
    if (String(r[10]) === 'Paid') {
      var sm = String(r[11] || '').match(/settled .*?by .* on (\d{4}-\d{2}-\d{2})/);
      add('defint', sm ? sm[1] : _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', r[9], 'Paid', true);
    } else if (String(r[10]) === 'Voided') {
      add('defint', _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', r[9], 'Voided', false);
    } else {
      pos.unpaidDefaultInterest += _gsR2_(r[9]);
      add('defint', _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', r[9], String(r[10] || 'Unpaid'), false);
    }
  });

  // Dividends
  _optSheetData_('DIVIDENDS').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var v = _isVoidFlag_(r[9]), note = String(r[7] || '').trim();
    add('dividend', _isoDayValue_(r[1]), r[0], r[2], r[3], 'Dividend ' + (r[5] || '') + (note ? ' · ' + note : ''), r[6], r[4], v ? 'Voided' : 'Paid', !v);
  });

  // Year-end cashouts: cash only once distributed.
  _optSheetData_('CASHOUTS').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var s = String(r[9] || 'Pending');
    var desc = r[2] + ' payout (savings GHS ' + _gsR2_(r[5]).toFixed(2) + ', loan GHS ' + _gsR2_(r[6]).toFixed(2) +
      ', penalties GHS ' + _gsR2_(r[7]).toFixed(2) + ', earnings GHS ' + _gsR2_(r[11]).toFixed(2) + ')';
    // A negative net payout means the member owed more than they had saved;
    // no cash leaves the pool for them, so it counts as zero, never as cash in.
    var paidOut = Math.max(0, _gsR2_(r[8]));
    if (s === 'Distributed') {
      add('cashout', cashoutOn[String(r[2])] || _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', paidOut, 'Distributed', true);
    } else {
      if (s === 'Pending') pos.pendingCashouts += paidOut;
      add('cashout', _isoDayValue_(r[1]), r[0], r[3], r[4], desc, '', paidOut, s, false);
    }
  });

  // Group expenses are money out of the pool too.
  _optSheetData_('EXPENSES').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var v = _isVoidFlag_(r[10]);
    add('expense', _isoDayValue_(r[1]), r[0], '', String(r[5] || ''), String(r[2] || '') + (r[3] ? ' · ' + r[3] : ''), r[6], r[4], v ? 'Voided' : 'Paid', !v);
  });

  // Chronological order; on the same day money in is listed before money out.
  ev.sort(function(a, b) {
    if (a.date !== b.date) return a.date < b.date ? -1 : 1;
    var oa = _GS_KINDS[a.kind].order, ob = _GS_KINDS[b.kind].order;
    return oa !== ob ? oa - ob : a.seq - b.seq;
  });
  var bal = 0;
  ev.forEach(function(e) {
    if (!e.cash) return;
    e.before = _gsR2_(bal);
    bal = _gsR2_(bal + (_GS_KINDS[e.kind].dir === 'in' ? e.amount : -e.amount));
    e.after = bal;
  });
  pos.cashBalance = bal;
  pos.loansOutstanding = _gsR2_(pos.loansOutstanding);
  pos.unpaidPenalties = _gsR2_(pos.unpaidPenalties);
  pos.unpaidDefaultInterest = _gsR2_(pos.unpaidDefaultInterest);
  pos.pendingCashouts = _gsR2_(pos.pendingCashouts);
  return { events: ev, position: pos };
}

// from/to are 'yyyy-MM-dd' (either may be blank = open ended).
function _gsCompute_(from, to) {
  var b = _gsBuild_(), all = b.events;
  var opening = 0, closing = 0, seenCash = false;
  var rows = [];
  var by = {};
  Object.keys(_GS_KINDS).forEach(function(k) { by[k] = { kind: k, label: _GS_KINDS[k].label, dir: _GS_KINDS[k].dir, count: 0, amount: 0, _m: {} }; });
  var memo = { unpaidPenalties: { count: 0, amount: 0 }, unpaidDefaultInterest: { count: 0, amount: 0 },
               pendingCashouts: { count: 0, amount: 0 }, voided: 0, waived: 0 };
  var totIn = 0, totOut = 0, prin = 0, intr = 0, endBal = 0;
  all.forEach(function(e) {
    var inRange = (!from || e.date >= from) && (!to || e.date <= to);
    if (e.cash) {
      if (!from || e.date < from) opening = e.after;      // balance after the last entry before the range
      if (!to || e.date <= to) closing = e.after;         // balance after the last entry inside it
      seenCash = true;
    }
    if (!inRange) return;
    rows.push(e);
    if (e.cash) {
      var s = by[e.kind]; s.count++; s.amount += e.amount; if (e.memberId) s._m[e.memberId] = 1;
      if (_GS_KINDS[e.kind].dir === 'in') totIn += e.amount; else totOut += e.amount;
      prin += e.prin; intr += e.intr;
    } else if (e.status === 'Voided') memo.voided++;
    else if (e.status === 'Waived') memo.waived++;
    else if (e.kind === 'penalty') { memo.unpaidPenalties.count++; memo.unpaidPenalties.amount += e.amount; }
    else if (e.kind === 'defint') { memo.unpaidDefaultInterest.count++; memo.unpaidDefaultInterest.amount += e.amount; }
    else if (e.kind === 'cashout') { memo.pendingCashouts.count++; memo.pendingCashouts.amount += e.amount; }
  });
  var cats = Object.keys(by).map(function(k) {
    var s = by[k];
    return { kind: k, label: s.label, dir: s.dir, count: s.count, members: Object.keys(s._m).length, amount: _gsR2_(s.amount) };
  });
  ['unpaidPenalties', 'unpaidDefaultInterest', 'pendingCashouts'].forEach(function(k) { memo[k].amount = _gsR2_(memo[k].amount); });
  return {
    rows: rows, position: b.position, categories: cats, memo: memo,
    opening: _gsR2_(opening), closing: _gsR2_(closing),
    totalIn: _gsR2_(totIn), totalOut: _gsR2_(totOut), net: _gsR2_(totIn - totOut),
    principalRecovered: _gsR2_(prin), interestEarned: _gsR2_(intr)
  };
}

function getGeneralStatement(sessionToken, fromDate, toDate) {
  var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var from = fromDate ? _isoDayValue_(fromDate) : '', to = toDate ? _isoDayValue_(toDate) : '';
    if (from && to && from > to) return { success: false, error: 'The "From" date is after the "To" date.' };
    var c = _gsCompute_(from, to);
    var MAX_ROWS = 15000, rows = c.rows, truncated = false;
    if (rows.length > MAX_ROWS) { rows = rows.slice(rows.length - MAX_ROWS); truncated = true; }
    return {
      success: true, from: from, to: to, truncated: truncated, totalRows: c.rows.length,
      generatedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm'),
      opening: c.opening, closing: c.closing, totalIn: c.totalIn, totalOut: c.totalOut, net: c.net,
      principalRecovered: c.principalRecovered, interestEarned: c.interestEarned,
      categories: c.categories, memo: c.memo, position: c.position,
      // [date, kind, ref, memberId, name, details, method, amount, status, cash(1/0), before, after, principalPart, interestPart]
      rows: rows.map(function(e) {
        return [e.date, e.kind, e.id, e.memberId, e.name, e.desc, e.method, e.amount, e.status, e.cash ? 1 : 0, e.before, e.after, e.prin, e.intr];
      })
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// PDF copy of the statement (cash movements only). Document tables are slow, so
// this is capped; use the CSV for anything bigger.
function generateGeneralStatementPDF(sessionToken, fromDate, toDate) {
  var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var from = fromDate ? _isoDayValue_(fromDate) : '', to = toDate ? _isoDayValue_(toDate) : '';
    if (from && to && from > to) return { success: false, error: 'The "From" date is after the "To" date.' };
    var c = _gsCompute_(from, to);
    var cashRows = c.rows.filter(function(e) { return e.cash; });
    var PDF_MAX = 800;
    if (cashRows.length > PDF_MAX) {
      return { success: false, error: 'That period has ' + cashRows.length + ' entries, which is too many for a PDF (limit ' + PDF_MAX + '). Pick a shorter period, or download the CSV.' };
    }
    function g(n) { var v = _gsR2_(n), neg = v < 0; var p = Math.abs(v).toFixed(2).split('.'); p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ','); return (neg ? '-' : '') + 'GHS ' + p.join('.'); }
    function d(iso) { return iso ? _fmtDate_(iso) : ''; }
    var period = (from ? d(from) : 'the start') + ' to ' + (to ? d(to) : 'today');
    var title = 'StackUp Nest General Statement ' + (from || 'start') + ' to ' + (to || 'today');
    var cat = [];
    c.categories.forEach(function(k) { if (k.count) cat.push([k.label, k.dir === 'in' ? 'In' : 'Out', String(k.count), String(k.members), g(k.amount)]); });
    var ent = cashRows.map(function(e) {
      var isIn = _GS_KINDS[e.kind].dir === 'in';
      return [d(e.date), _GS_KINDS[e.kind].label, e.id, (e.name || '') + (e.memberId ? ' (' + e.memberId + ')' : ''),
        isIn ? g(e.amount) : '', isIn ? '' : g(e.amount), g(e.before), g(e.after)];
    });
    var blob = _docPdf_({
      kind: 'OFFICIAL STATEMENT', title: 'General Statement', small: true, ref: 'GS-' + (from || 'start') + '-' + (to || 'today'),
      meta: [['Period', period], ['Prepared by', _admin.name]],
      stats: [['Opening balance', g(c.opening)], ['Money in', g(c.totalIn)], ['Money out', g(c.totalOut), c.totalOut > 0], ['Closing balance', g(c.closing)]],
      sections: [
        { title: 'By type', headers: ['Type', 'Direction', 'Entries paid', 'Members', 'Amount'], align: ['l', 'l', 'r', 'r', 'r'], rows: cat, empty: 'No money moved in this period.',
          note: 'Of the loan repayments, ' + g(c.principalRecovered) + ' was principal and ' + g(c.interestEarned) + ' was interest.' },
        { title: 'Entries', headers: ['Date', 'Type', 'Ref', 'Member', 'In', 'Out', 'Balance before', 'Balance after'], align: ['l', 'l', 'l', 'l', 'r', 'r', 'r', 'r'], rows: ent,
          empty: 'No money moved in this period.', note: 'Built from the recorded ledgers. Voided entries and items not yet paid carry no cash and are left out of this PDF.' }
      ]
    }).setName(title + '.pdf');
    _logAction_('GENERAL_STATEMENT_PDF', period + ' — ' + cashRows.length + ' entries', _admin.name);
    return { success: true, base64: Utilities.base64Encode(blob.getBytes()), filename: 'StackUpNest_General_Statement_' + (from || 'start') + '_to_' + (to || 'today') + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}

function generateMemberStatementAdmin(sessionToken, memberId, fromDate, toDate) {
  // This exports a member's complete financial history as a PDF, so it needs the
  // same DATA_EXPORT permission exportData() requires - otherwise it was a
  // straight bypass of the export gate.
  var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var membersData = _getSheet_('MEMBERS').getDataRange().getValues();
    var memberRow   = null;
    for (var m = 1; m < membersData.length; m++) {
      if (membersData[m][0] === memberId) { memberRow = membersData[m]; break; }
    }
    if (!memberRow) return { success: false, error: 'Member not found.' };
    var from = new Date(fromDate); var to = new Date(toDate); to.setHours(23,59,59);
    function inRange(v) { var d = _safeDate_(v); return d && d >= from && d <= to; }
    function filter(name, mCol, dCol) {
      var d = _getSheet_(name).getDataRange().getValues();
      return d.slice(1).filter(function(r){ return String(r[mCol-1])===memberId && inRange(r[dCol-1]); });
    }
    var pdfBlob = generateMemberStatementPDF_(
      { name:memberRow[1], memberId:memberRow[0], phone:memberRow[2], status:memberRow[8] },
      filter('CONTRIBUTIONS',3,2), filter('LOANS',3,2),
      filter('REPAYMENTS',4,2),   filter('PENALTIES',3,2),
      _fmtDate_(fromDate), _fmtDate_(toDate)
    );
    return { success:true, base64:Utilities.base64Encode(pdfBlob.getBytes()),
             filename:'StackUp_Statement_' + _refTag_(memberId) + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}
