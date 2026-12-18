// AdminPortal (part 11): Duplicate guard, undo, bulk entry, attendance, dividends, expenses, monthly summary, reminders, group settings, one-off tools.
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── Duplicate payment guard ────────────────────────────────────────────────
function _findDuplicate_(kind, f) {
  try {
    var amt = parseFloat(f.amount !== undefined ? f.amount : f.amountPaid) || 0;
    var day = _isoDayValue_(f.date);
    var i, r, data;
    if (kind === 'contribution') {
      var mid = String(f.memberId || '').trim();
      data = _getSheet_('CONTRIBUTIONS').getDataRange().getValues();
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (_isVoidFlag_(r[8])) continue;
        if (String(r[2]).trim() === mid && Math.abs((parseFloat(r[4]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: ' + (r[3] || mid) + ' already has a GHS ' + amt.toFixed(2) +
            ' contribution on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    } else if (kind === 'repayment') {
      var lid = String(f.loanId || '').trim();
      data = _getSheet_('REPAYMENTS').getDataRange().getValues();
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (_isVoidFlag_(r[8])) continue;
        if (String(r[2]).trim() === lid && Math.abs((parseFloat(r[5]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: loan ' + lid + ' already has a GHS ' + amt.toFixed(2) +
            ' repayment on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    } else if (kind === 'penalty') {
      var pm = String(f.memberId || '').trim();
      data = _getSheet_('PENALTIES').getDataRange().getValues();
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (r[6] === 'Voided' || r[6] === 'Waived') continue;
        if (String(r[2]).trim() === pm && String(r[4]) === String(f.penaltyType) &&
            Math.abs((parseFloat(r[5]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: ' + (r[3] || pm) + ' already has a ' + r[4] + ' penalty of GHS ' +
            amt.toFixed(2) + ' on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    } else if (kind === 'dividend') {
      var dm = String(f.memberId || '').trim();
      data = _optSheetData_('DIVIDENDS');
      for (i = data.length - 1; i >= 1; i--) {
        r = data[i];
        if (_isVoidFlag_(r[9])) continue;
        if (String(r[2]).trim() === dm && Math.abs((parseFloat(r[4]) || 0) - amt) < 0.005 && _isoDayValue_(r[1]) === day) {
          return { id: r[0], text: 'This looks like a duplicate: ' + (r[3] || dm) + ' already has a GHS ' + amt.toFixed(2) +
            ' dividend payout on ' + _fmtDate_(r[1]) + ' (' + r[0] + '). Record it anyway?' };
        }
      }
    }
  } catch (e) { Logger.log('_findDuplicate failed: ' + e.message); }
  return null;
}

// ── Undo ───────────────────────────────────────────────────────────────────
var _UNDO_KEY = 'UNDO_STACK';
var _UNDO_WINDOW_MS = 60 * 60 * 1000; // 1 hour
function _undoRead_() { try { return JSON.parse(_SP.getProperty(_UNDO_KEY) || '[]'); } catch (e) { return []; } }
function _pushUndo_(adminName, type, ids, summary) {
  try {
    var st = _undoRead_();
    st.push({ t: Date.now(), by: adminName, type: type, ids: ids, summary: summary });
    if (st.length > 30) st = st.slice(-30);
    _SP.setProperty(_UNDO_KEY, JSON.stringify(st));
  } catch (e) { Logger.log('_pushUndo failed: ' + e.message); }
}
function _latestUndoFor_(adminName) {
  var st = _undoRead_();
  for (var i = st.length - 1; i >= 0; i--) {
    if (st[i].by === adminName && Date.now() - st[i].t <= _UNDO_WINDOW_MS) return { index: i, item: st[i], stack: st };
  }
  return null;
}

function getUndoItem(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'UNDO');
    if (_admin === 'FORBIDDEN') return { success: true, item: null };
    if (!_admin) return { success: false, sessionExpired: true };
    var f = _latestUndoFor_(_admin.name);
    return { success: true, item: f ? { summary: f.item.summary, type: f.item.type, minutesAgo: Math.round((Date.now() - f.item.t) / 60000) } : null };
  } catch (err) { return { success: false, error: err.message }; }
}

function undoLastAction(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'UNDO');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('UNDO') };
    if (!_admin) return { success: false, sessionExpired: true };
    var f = _latestUndoFor_(_admin.name);
    if (!f) return { success: false, error: 'Nothing to undo. Only your own entries from the last hour can be undone.' };
    var it = f.item, reason = 'Undone by ' + _admin.name, failed = '';
    (it.ids || []).forEach(function(id) {
      var r;
      if (it.type === 'contribution' || it.type === 'bulk') r = voidContribution(sessionToken, id, reason);
      else if (it.type === 'repayment') r = voidRepayment(sessionToken, id, reason);
      else if (it.type === 'penalty') r = voidPenalty(sessionToken, id, reason);
      else if (it.type === 'loan') r = voidLoan(sessionToken, id, reason);
      else if (it.type === 'dividend') r = voidDividend(sessionToken, id, reason);
      else if (it.type === 'expense') r = voidExpense(sessionToken, id, reason);
      else r = { success: false, error: 'This kind of entry can\'t be undone.' };
      if (r && !r.success && !/already/i.test(r.error || '')) failed = r.error || 'Could not undo.';
    });
    if (failed) return { success: false, error: failed };
    f.stack.splice(f.index, 1);
    _SP.setProperty(_UNDO_KEY, JSON.stringify(f.stack));
    _logAction_('UNDO', it.summary, _admin.name);
    _invalidateDashboardCache_();
    return { success: true, summary: it.summary };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Bulk entry with a different amount per member ─────────────────────────
function recordContributionList(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'BULK_ENTRY');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('BULK_ENTRY') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    try { _ledgerDate_(payload.date, 'Contribution date'); } catch (ve) { return { success: false, error: ve.message }; }
    var rows = (payload.rows || []).filter(function(r) { return r && r.memberId && parseFloat(r.amount) > 0; });
    if (!rows.length) return { success: false, error: 'Add at least one member with an amount.' };
    if (rows.length > 150) return { success: false, error: 'Please enter at most 150 members at a time.' };
    var recorded = [], skipped = [], errors = [], total = 0;
    rows.forEach(function(r) {
      try {
        var mid = String(r.memberId).trim();
        if (!_memberIndex_()[mid]) { errors.push(mid + ': member not found'); return; }
        if (!payload.allowDuplicates && _findDuplicate_('contribution', { memberId: mid, amount: r.amount, date: payload.date })) {
          skipped.push(mid); return;
        }
        var res = _recordContributionCore_({ memberId: mid, date: payload.date, amount: r.amount,
          paymentMethod: payload.paymentMethod || 'Cash', notes: payload.notes || 'Bulk contribution' }, adminName);
        if (res.success) { recorded.push(res.contributionId); total += parseFloat(r.amount) || 0; }
        else errors.push(mid + ': ' + res.error);
      } catch (e) { errors.push(String(r.memberId) + ': ' + e.message); }
    });
    if (recorded.length) {
      _logAction_('BULK_CONTRIBUTION', 'Bulk contribution: ' + recorded.length + ' members, GHS ' + total.toFixed(2), adminName);
      _pushUndo_(adminName, 'bulk', recorded, 'Bulk contribution of GHS ' + total.toFixed(2) + ' for ' + recorded.length + ' members');
    }
    return { success: true, recorded: recorded.length, total: Math.round(total * 100) / 100, skipped: skipped, errors: errors };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Member activity trail ──────────────────────────────────────────────────
function getMemberTrail(sessionToken, memberId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'REPORTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('REPORTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    memberId = String(memberId || '').trim();
    var mrow = _memberIndex_()[memberId];
    if (!mrow) return { success: false, error: 'Member not found.' };
    var name = String(mrow[1] || ''), phoneN = _normalizePhone_(mrow[2]);
    var ev = [];
    function add(d, type, icon, title, detail, amount, tone) {
      var dt = _safeDate_(d);
      ev.push({ ts: dt ? dt.getTime() : 0, date: dt ? _fmtDate_(dt) : '', type: type, icon: icon, title: title, detail: detail || '', amount: amount || 0, tone: tone || '' });
    }
    _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'contribution', 'savings', _isVoidFlag_(r[8]) ? 'Contribution (voided)' : 'Contribution', r[0] + ' · ' + r[5], parseFloat(r[4]) || 0, _isVoidFlag_(r[8]) ? 'muted' : 'in');
    });
    _getSheet_('REPAYMENTS').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[3]).trim() === memberId) add(r[1], 'repayment', 'payments', _isVoidFlag_(r[8]) ? 'Repayment (voided)' : 'Loan repayment', r[0] + ' · ' + r[2], parseFloat(r[5]) || 0, _isVoidFlag_(r[8]) ? 'muted' : 'out');
    });
    _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'loan', 'account_balance', 'Loan ' + r[0] + ' (' + r[11] + ')', 'Due ' + _fmtDate_(r[10]) + ' · balance GHS ' + (parseFloat(r[9]) || 0).toFixed(2), parseFloat(r[4]) || 0, 'in');
    });
    _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'penalty', 'warning', r[4] + ' penalty (' + r[6] + ')', r[0] + (r[7] ? ' · ' + r[7] : ''), parseFloat(r[5]) || 0, r[6] === 'Paid' ? 'muted' : 'bad');
    });
    _optSheetData_('DIVIDENDS').forEach(function(r, i) {
      if (i && String(r[2]).trim() === memberId) add(r[1], 'dividend', 'redeem', _isVoidFlag_(r[9]) ? 'Dividend (voided)' : 'Dividend payout', r[0] + ' · ' + r[5], parseFloat(r[4]) || 0, _isVoidFlag_(r[9]) ? 'muted' : 'in');
    });
    var meets = {};
    _optSheetData_('MEETINGS').forEach(function(r, i) { if (i) meets[r[0]] = r; });
    _optSheetData_('ATTENDANCE').forEach(function(r, i) {
      if (i && String(r[1]).trim() === memberId) { var m = meets[r[0]] || []; add(m[1], 'attendance', 'event_available', (m[2] || 'Meeting') + ': ' + r[3], '', 0, r[3] === 'Absent' ? 'bad' : ''); }
    });
    _optSheetData_('COMMUNICATIONS_LOG').forEach(function(r, i) {
      if (!i) return;
      var c = String(r[4] || '');
      if ((phoneN && _normalizePhone_(c) === phoneN) || String(r[2]) === name) {
        add(r[0], 'message', r[1] === 'Email' ? 'mail' : 'sms', (r[1] || 'Message') + ' sent', String(r[5] || r[7] || '').slice(0, 90), 0, 'muted');
      }
    });
    _optSheetData_('LOGS').forEach(function(r, i) {
      if (i && String(r[4] || '').indexOf(memberId) !== -1 && /VOID|CORRECT|UNDO|EDIT|WAIVE|UPDATED|LOCKOUT/i.test(String(r[3]))) {
        add(r[1], 'admin', 'admin_panel_settings', String(r[3]).replace(/_/g, ' ').toLowerCase(), 'by ' + r[2] + ' · ' + String(r[4]).slice(0, 80), 0, 'muted');
      }
    });
    ev.sort(function(a, b) { return b.ts - a.ts; });
    return { success: true, memberName: name, events: ev.slice(0, 300), total: ev.length };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Meeting attendance ─────────────────────────────────────────────────────
var _ATT_STATUSES = ['Present', 'Late', 'Excused', 'Absent'];
function _meetingsSheet_() { return _ensureSheet_('MEETINGS', ['Meeting ID', 'Date', 'Title', 'Absence Fine (GHS)', 'Created By', 'Created At']); }
function _attendanceSheet_() { return _ensureSheet_('ATTENDANCE', ['Meeting ID', 'Member ID', 'Member Name', 'Status', 'Penalty ID', 'Recorded By', 'Recorded At']); }

function getMeetings(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ATTENDANCE');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ATTENDANCE') };
    if (!_admin) return { success: false, sessionExpired: true };
    var counts = {};
    _optSheetData_('ATTENDANCE').forEach(function(r, i) {
      if (!i) return;
      var c = counts[r[0]] = counts[r[0]] || { Present: 0, Late: 0, Excused: 0, Absent: 0 };
      if (c[r[3]] !== undefined) c[r[3]]++;
    });
    var out = [];
    _optSheetData_('MEETINGS').forEach(function(r, i) {
      if (!i || !r[0]) return;
      out.push({ meetingId: r[0], date: _isoDayValue_(r[1]), dateLabel: _fmtDate_(r[1]), title: r[2], fine: parseFloat(r[3]) || 0, counts: counts[r[0]] || { Present: 0, Late: 0, Excused: 0, Absent: 0 } });
    });
    out.sort(function(a, b) { return a.date < b.date ? 1 : -1; });
    return { success: true, meetings: out.slice(0, 60) };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMeetingAttendance(sessionToken, meetingId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ATTENDANCE');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ATTENDANCE') };
    if (!_admin) return { success: false, sessionExpired: true };
    var status = {};
    _optSheetData_('ATTENDANCE').forEach(function(r, i) { if (i && r[0] === meetingId) status[String(r[1]).trim()] = { status: r[3], penaltyId: r[4] || '' }; });
    var members = [];
    _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(r, i) {
      if (!i || !r[0]) return;
      if (String(r[8]).trim().toLowerCase() !== 'active') return;
      var s = status[String(r[0]).trim()];
      members.push({ memberId: r[0], name: r[1], status: s ? s.status : 'Present', penaltyId: s ? s.penaltyId : '', recorded: !!s });
    });
    members.sort(function(a, b) { return String(a.name).localeCompare(String(b.name)); });
    return { success: true, members: members };
  } catch (err) { return { success: false, error: err.message }; }
}

// payload: {meetingId?, date, title, fine, applyPenalties, entries:[{memberId,status}]}
function saveAttendance(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ATTENDANCE');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ATTENDANCE') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var title = String(payload.title || '').trim() || 'Meeting';
    try { _ledgerDate_(payload.date, 'Meeting date'); } catch (ve) { return { success: false, error: ve.message }; }
    var fine = Math.max(0, parseFloat(payload.fine) || 0);
    var entries = (payload.entries || []).filter(function(e) { return e && e.memberId && _ATT_STATUSES.indexOf(e.status) !== -1; });
    if (!entries.length) return { success: false, error: 'Mark at least one member.' };
    var mSheet = _meetingsSheet_(), aSheet = _attendanceSheet_();
    var meetingId = String(payload.meetingId || '').trim();
    var tz = Session.getScriptTimeZone();
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var penaltiesApplied = 0, penaltyNote = '';

    var existing = {}; // memberId -> row number in ATTENDANCE
    var result = _withLock_(function() {
      if (!meetingId) {
        meetingId = _autoId_('MEETINGS', 'MTG-', 1);
        mSheet.appendRow([meetingId, payload.date, title, fine, adminName, nowStr]);
      } else {
        var md = mSheet.getDataRange().getValues();
        for (var m = 1; m < md.length; m++) if (md[m][0] === meetingId) { mSheet.getRange(m + 1, 2, 1, 3).setValues([[payload.date, title, fine]]); break; }
      }
      var ad = aSheet.getDataRange().getValues();
      for (var i = 1; i < ad.length; i++) if (ad[i][0] === meetingId) existing[String(ad[i][1]).trim()] = i + 1;
      entries.forEach(function(e) {
        var mid = String(e.memberId).trim();
        var mrow = _memberIndex_()[mid]; if (!mrow) return;
        if (existing[mid]) {
          aSheet.getRange(existing[mid], 4).setValue(e.status);
          aSheet.getRange(existing[mid], 6, 1, 2).setValues([[adminName, nowStr]]);
        } else {
          aSheet.appendRow([meetingId, mid, mrow[1], e.status, '', adminName, nowStr]);
          existing[mid] = aSheet.getLastRow();
        }
      });
      return true;
    });
    // Absence fines go through recordPenalty so members get the usual notice and everything is logged.
    if (payload.applyPenalties && fine > 0) {
      var ad2 = aSheet.getDataRange().getValues();
      var hasPen = {};
      for (var k = 1; k < ad2.length; k++) if (ad2[k][0] === meetingId && ad2[k][4]) hasPen[String(ad2[k][1]).trim()] = true;
      entries.forEach(function(e) {
        var mid = String(e.memberId).trim();
        if (e.status !== 'Absent' || hasPen[mid]) return;
        var pr = recordPenalty(sessionToken, { memberId: mid, date: payload.date, amount: fine, penaltyType: 'Missed Meeting',
          notes: 'Absent from ' + title + ' (' + meetingId + ')', confirmDuplicate: true });
        if (pr && pr.success) {
          aSheet.getRange(existing[mid], 5).setValue(pr.penaltyId);
          penaltiesApplied++;
        } else if (pr && pr.error && !penaltyNote) penaltyNote = pr.error;
      });
    }
    _logAction_('ATTENDANCE', meetingId + ' — ' + title + ': ' + entries.length + ' marked, ' + penaltiesApplied + ' fine(s)', adminName);
    return { success: true, meetingId: meetingId, penaltiesApplied: penaltiesApplied, penaltyNote: penaltyNote };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Dividends ──────────────────────────────────────────────────────────────
function _dividendsSheet_() {
  return _ensureSheet_('DIVIDENDS', ['Dividend ID', 'Date', 'Member ID', 'Member Name', 'Amount', 'Year', 'Method', 'Notes', 'Recorded By', 'Voided', 'Void Reason']);
}

function getDividendOverview(sessionToken, year) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DIVIDENDS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DIVIDENDS') };
    if (!_admin) return { success: false, sessionExpired: true };
    year = parseInt(year, 10) || new Date().getFullYear();
    var model = _peModelAdmin_(_ss_(), year);
    var paid = {}, history = [];
    _optSheetData_('DIVIDENDS').forEach(function(r, i) {
      if (!i || !r[0]) return;
      var voided = _isVoidFlag_(r[9]);
      if (!voided && parseInt(r[5], 10) === year) paid[String(r[2]).trim()] = (paid[String(r[2]).trim()] || 0) + (parseFloat(r[4]) || 0);
      history.push({ dividendId: r[0], date: _fmtDate_(r[1]), ts: (_safeDate_(r[1]) || new Date(0)).getTime(), memberId: r[2], memberName: r[3], amount: parseFloat(r[4]) || 0, year: r[5], method: r[6], notes: r[7], voided: voided });
    });
    var members = [], totEarn = 0, totPaid = 0;
    _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(r, i) {
      if (!i || !r[0]) return;
      var mid = String(r[0]).trim();
      var earn = _peGrossFor_(model, mid), p = Math.round((paid[mid] || 0) * 100) / 100;
      if (String(r[8]).trim().toLowerCase() !== 'active' && !earn && !p) return;
      members.push({ memberId: mid, name: r[1], savings: model.byMember[mid] || 0, earning: earn, paid: p, remaining: Math.max(0, Math.round((earn - p) * 100) / 100) });
      totEarn += earn; totPaid += p;
    });
    members.sort(function(a, b) { return String(a.name).localeCompare(String(b.name)); });
    history.sort(function(a, b) { return b.ts - a.ts; });
    return { success: true, year: year, revenue: model.revenue, defaultInterest: model.defaultInterest, pool: model.sharedPool, totalEarning: Math.round(totEarn * 100) / 100,
      totalPaid: Math.round(totPaid * 100) / 100, members: members, history: history.slice(0, 80) };
  } catch (err) { return { success: false, error: err.message }; }
}

// payload: {date, method, year, notes, rows:[{memberId, amount}], allowDuplicates}
function recordDividendPayouts(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DIVIDENDS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DIVIDENDS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    try { _ledgerDate_(payload.date, 'Payout date'); } catch (ve) { return { success: false, error: ve.message }; }
    var year = parseInt(payload.year, 10) || new Date().getFullYear();
    var rows = (payload.rows || []).filter(function(r) { return r && r.memberId && parseFloat(r.amount) > 0; });
    if (!rows.length) return { success: false, error: 'Enter an amount for at least one member.' };
    var sh = _dividendsSheet_();
    var ids = [], skipped = [], errors = [], total = 0;
    rows.forEach(function(r) {
      try {
        var mid = String(r.memberId).trim(), mrow = _memberIndex_()[mid];
        if (!mrow) { errors.push(mid + ': member not found'); return; }
        var amt = _money_(r.amount, 'Dividend amount');
        if (!payload.allowDuplicates && _findDuplicate_('dividend', { memberId: mid, amount: amt, date: payload.date })) { skipped.push(mid); return; }
        _withLock_(function() {
          var id = _autoId_('DIVIDENDS', 'DIV-', 1);
          sh.appendRow([id, payload.date, mid, mrow[1], amt, year, payload.method || 'Cash', payload.notes || '', adminName, false, '']);
          ids.push(id); total += amt;
          var ph = _getMemberPhone_(mid);
          if (ph) {
            try { _sendSms_(ph, sms_dividendPayout_({mrow: mrow, year: year, amt: amt, id: id}), 'Dividend Payout (Ref: ' + id + ')', mid, adminName); } catch (e2) {}
          }
        });
      } catch (e) { errors.push(String(r.memberId) + ': ' + e.message); }
    });
    if (ids.length) {
      _logAction_('DIVIDEND_PAID', year + ': ' + ids.length + ' payout(s), GHS ' + total.toFixed(2), adminName);
      _pushUndo_(adminName, 'dividend', ids, 'Dividend payouts of GHS ' + total.toFixed(2) + ' (' + ids.length + ')');
    }
    return { success: true, recorded: ids.length, total: Math.round(total * 100) / 100, skipped: skipped, errors: errors };
  } catch (err) { return { success: false, error: err.message }; }
}

function voidDividend() { return _locked_(_voidDividend_unlocked_, arguments); }
function _voidDividend_unlocked_(sessionToken, dividendId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DIVIDENDS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DIVIDENDS') };
    if (!_admin) return { success: false, sessionExpired: true };
    if (!reason || !String(reason).trim()) return { success: false, error: 'A reason is required to void a payout.' };
    var sh = _dividendsSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === dividendId) {
        if (_isVoidFlag_(data[i][9])) return { success: false, error: 'This payout has already been voided.' };
        sh.getRange(i + 1, 10, 1, 2).setValues([[true, reason]]);
        _logAction_('DIVIDEND_VOIDED', dividendId + ' — ' + data[i][3] + ' GHS ' + (parseFloat(data[i][4]) || 0).toFixed(2) + ' | Reason: ' + reason, _admin.name);
        return { success: true };
      }
    }
    return { success: false, error: 'Payout not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Expenses ─────────────────────────────────────────────────────────────
// Money the group spends running itself (SMS credits, data, printing, legal...).
// Kept in its own sheet and never touches member balances or dividends. Voiding
// keeps the row (with a reason) so the history stays auditable.
var EXPENSE_CATEGORIES = ['Airtime & SMS', 'Internet & data', 'Software & subscriptions', 'Transport', 'Printing & stationery',
  'Meetings & refreshments', 'Legal & registration', 'Bank & MoMo charges', 'Marketing', 'Equipment', 'Repairs', 'Other'];
var EXPENSE_METHODS = ['Mobile Money', 'Cash', 'Bank Transfer', 'Card'];

function _expErr_(err) {
  var m = String((err && err.message) || err);
  return /timed out|timeout/i.test(m) ? 'Google Sheets was slow to respond. Refresh the Expenses tab to see whether it saved before you try again.' : m;
}

function _expensesSheet_() {
  return _ensureSheet_('EXPENSES', ['Expense ID', 'Date', 'Category', 'Description', 'Amount', 'Paid To', 'Method', 'Reference', 'Recorded By', 'Recorded At', 'Voided', 'Void Reason']);
}

function getExpenseOverview(sessionToken, year) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var now = new Date(), curYear = now.getFullYear(), curMonth = now.getMonth();
    year = parseInt(year, 10) || curYear;
    _expensesSheet_(); // create it on first open so the first save isn't also creating a sheet
    var items = [], byCat = {}, byMonth = [0,0,0,0,0,0,0,0,0,0,0,0], yearTotal = 0, monthTotal = 0, allTime = 0, years = {};
    years[curYear] = true;
    _optSheetData_('EXPENSES').forEach(function(r, i) {
      if (!i || !r[0]) return;
      var d = _safeDate_(r[1]), amt = parseFloat(r[4]) || 0, voided = _isVoidFlag_(r[10]);
      var y = d ? d.getFullYear() : 0;
      if (y) years[y] = true;
      if (!voided) {
        allTime += amt;
        if (y === curYear && d.getMonth() === curMonth) monthTotal += amt;
      }
      if (y !== year) return;
      if (!voided) {
        yearTotal += amt; byMonth[d.getMonth()] += amt;
        byCat[r[2]] = (byCat[r[2]] || 0) + amt;
      }
      items.push({ id: r[0], date: _isoDayValue_(r[1]), ts: d ? d.getTime() : 0, category: r[2], description: r[3], amount: amt, paidTo: r[5] || '',
        method: r[6] || '', reference: r[7] || '', by: r[8] || '', voided: voided, voidReason: r[11] || '' });
    });
    items.sort(function(a, b) { return b.ts - a.ts; });
    var cats = Object.keys(byCat).map(function(k) { return { name: k, total: Math.round(byCat[k] * 100) / 100 }; })
      .sort(function(a, b) { return b.total - a.total; });
    var yrs = Object.keys(years).map(Number).sort(function(a, b) { return b - a; });
    return { success: true, year: year, years: yrs, categories: EXPENSE_CATEGORIES, methods: EXPENSE_METHODS,
      yearTotal: Math.round(yearTotal * 100) / 100, monthTotal: Math.round(monthTotal * 100) / 100, allTime: Math.round(allTime * 100) / 100,
      byMonth: byMonth.map(function(v) { return Math.round(v * 100) / 100; }),
      byCategory: cats, count: items.filter(function(x) { return !x.voided; }).length, items: items.slice(0, 1500) };
  } catch (err) { return { success: false, error: err.message }; }
}


// payload: {date, category, amount, description, paidTo, method, reference, confirmDuplicate}
function recordExpense() { return _locked_(_recordExpense_unlocked_, arguments); }
function _recordExpense_unlocked_(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    payload = payload || {};
    var d; try { d = _ledgerDate_(payload.date, 'Expense date'); } catch (ve) { return { success: false, error: ve.message }; }
    var amt; try { amt = _money_(payload.amount, 'Amount'); } catch (me) { return { success: false, error: me.message }; }
    var desc = String(payload.description || '').trim();
    if (!desc) return { success: false, error: 'Describe what the money was spent on.' };
    if (desc.length > 200) return { success: false, error: 'Keep the description under 200 characters.' };
    var cat = EXPENSE_CATEGORIES.indexOf(payload.category) >= 0 ? payload.category : 'Other';
    var method = EXPENSE_METHODS.indexOf(payload.method) >= 0 ? payload.method : 'Mobile Money';
    var day = _isoDayValue_(payload.date);
    if (!payload.confirmDuplicate) {
      var dup = false;
      _optSheetData_('EXPENSES').forEach(function(r, i) {
        if (i && r[0] && !_isVoidFlag_(r[10]) && _isoDayValue_(r[1]) === day && Math.abs((parseFloat(r[4]) || 0) - amt) < 0.005 &&
            String(r[3]).trim().toLowerCase() === desc.toLowerCase()) dup = true;
      });
      if (dup) return { success: false, duplicate: true, error: 'An expense with the same date, amount and description is already recorded. Record it again only if it is a separate payment.' };
    }
    var sh = _expensesSheet_();
    var id = _autoId_('EXPENSES', 'EXP-', 1);
    var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([id, day, cat, desc, amt, String(payload.paidTo || '').trim().slice(0, 80), method, String(payload.reference || '').trim().slice(0, 60), _admin.name, nowStr, false, '']);
    _logAction_('EXPENSE_RECORDED', id + ' — ' + cat + ': ' + desc + ' GHS ' + amt.toFixed(2), _admin.name);
    _pushUndo_(_admin.name, 'expense', [id], 'Expense of GHS ' + amt.toFixed(2) + ' — ' + desc);
    return { success: true, expenseId: id };
  } catch (err) { return { success: false, error: _expErr_(err) }; }
}

// Edit an existing (not voided) expense. The before/after goes to the log so the
// history stays auditable even though the row itself is overwritten.
// payload: {date, category, amount, description, paidTo, method, reference}
function editExpense() { return _locked_(_editExpense_unlocked_, arguments); }
function _editExpense_unlocked_(sessionToken, expenseId, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    payload = payload || {};
    try { _ledgerDate_(payload.date, 'Expense date'); } catch (ve) { return { success: false, error: ve.message }; }
    var amt; try { amt = _money_(payload.amount, 'Amount'); } catch (me) { return { success: false, error: me.message }; }
    var desc = String(payload.description || '').trim();
    if (!desc) return { success: false, error: 'Describe what the money was spent on.' };
    if (desc.length > 200) return { success: false, error: 'Keep the description under 200 characters.' };
    var cat = EXPENSE_CATEGORIES.indexOf(payload.category) >= 0 ? payload.category : 'Other';
    var method = EXPENSE_METHODS.indexOf(payload.method) >= 0 ? payload.method : 'Mobile Money';
    var sh = _expensesSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === expenseId) {
        if (_isVoidFlag_(data[i][10])) return { success: false, error: 'A voided expense cannot be edited.' };
        var before = _isoDayValue_(data[i][1]) + ' | ' + data[i][2] + ' | ' + data[i][3] + ' | GHS ' + (parseFloat(data[i][4]) || 0).toFixed(2);
        var day = _isoDayValue_(payload.date);
        sh.getRange(i + 1, 2, 1, 7).setValues([[day, cat, desc, amt, String(payload.paidTo || '').trim().slice(0, 80), method, String(payload.reference || '').trim().slice(0, 60)]]);
        _logAction_('EXPENSE_EDITED', expenseId + ' — was: ' + before + ' → now: ' + day + ' | ' + cat + ' | ' + desc + ' | GHS ' + amt.toFixed(2), _admin.name);
        return { success: true, expenseId: expenseId };
      }
    }
    return { success: false, error: 'Expense not found.' };
  } catch (err) { return { success: false, error: _expErr_(err) }; }
}

function voidExpense() { return _locked_(_voidExpense_unlocked_, arguments); }
function _voidExpense_unlocked_(sessionToken, expenseId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    if (!reason || !String(reason).trim()) return { success: false, error: 'A reason is required to void an expense.' };
    var sh = _expensesSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === expenseId) {
        if (_isVoidFlag_(data[i][10])) return { success: false, error: 'This expense has already been voided.' };
        sh.getRange(i + 1, 11, 1, 2).setValues([[true, reason]]);
        _logAction_('EXPENSE_VOIDED', expenseId + ' — ' + data[i][3] + ' GHS ' + (parseFloat(data[i][4]) || 0).toFixed(2) + ' | Reason: ' + reason, _admin.name);
        return { success: true };
      }
    }
    return { success: false, error: 'Expense not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// Delete an expense for good (for entries made by mistake). The row is removed, so the amount
// stops counting as money out and the group fund balance goes back up by the same amount.
// The full row and the reason go to the log, so the deletion stays traceable.
function deleteExpense() { return _locked_(_deleteExpense_unlocked_, arguments); }
function _deleteExpense_unlocked_(sessionToken, expenseId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'EXPENSES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('EXPENSES') };
    if (!_admin) return { success: false, sessionExpired: true };
    reason = String(reason || '').trim();
    if (!reason) return { success: false, error: 'A reason is required to delete an expense.' };
    var sh = _expensesSheet_(), data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === expenseId) {
        var amt = parseFloat(data[i][4]) || 0, voided = _isVoidFlag_(data[i][10]);
        sh.deleteRow(i + 1);
        _logAction_('EXPENSE_DELETED', expenseId + ' — ' + _isoDayValue_(data[i][1]) + ' | ' + data[i][2] + ' | ' + data[i][3] + ' | GHS ' + amt.toFixed(2) +
          ' | ' + (data[i][6] || '') + (voided ? ' | was voided' : '') + ' | Reason: ' + reason, _admin.name);
        return { success: true, amount: Math.round(amt * 100) / 100, wasVoided: voided };
      }
    }
    return { success: false, error: 'Expense not found. It may already have been deleted.' };
  } catch (err) { return { success: false, error: _expErr_(err) }; }
}

// Clears a member's own PIN so their Member ID works as the login again (they are asked to set a new PIN).
function resetMemberPin(sessionToken, memberId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    memberId = String(memberId || '').trim();
    if (!_memberIndex_()[memberId]) return { success: false, error: 'Member ' + memberId + ' was not found.' };
    return _withLock_(function() {
      var ss = _ss_(), had = false;
      var sh = ss.getSheetByName('MEMBER_PINS');
      if (sh && sh.getLastRow() > 1) {
        var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
        for (var i = rows.length - 1; i >= 0; i--) if (String(rows[i][0]).trim().toUpperCase() === memberId.toUpperCase()) { sh.deleteRow(i + 2); had = true; }
      }
      var dv = ss.getSheetByName('MEMBER_DEVICES');
      if (dv && dv.getLastRow() > 1) {
        var dr = dv.getRange(2, 1, dv.getLastRow() - 1, 1).getValues();
        for (var k = dr.length - 1; k >= 0; k--) if (String(dr[k][0]).trim().toUpperCase() === memberId.toUpperCase()) dv.deleteRow(k + 2);
      }
      var lk = ss.getSheetByName('LOGIN_LOCKOUTS');
      if (lk && lk.getLastRow() > 1) {
        var ld = lk.getDataRange().getValues();
        for (var j = 1; j < ld.length; j++) if (String(ld[j][0]).trim().toUpperCase() === memberId.toUpperCase()) { lk.getRange(j + 1, 2).setValue(0); lk.getRange(j + 1, 3).setValue(''); break; }
      }
      _logAction_('MEMBER_PIN_RESET', memberId + (had ? ' — own PIN cleared' : ' — no own PIN was set'), _admin.name);
      return { success: true, hadPin: had };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Monthly summary ────────────────────────────────────────────────────────
function _monthlySummaryData_(year, month) {
  var tz = Session.getScriptTimeZone();
  var start = new Date(year, month - 1, 1), end = new Date(year, month, 1);
  var pStart = new Date(year, month - 2, 1);
  function inR(v, a, b) { var d = _safeDate_(v); return !!d && d >= a && d < b; }
  var daysInMonth = new Date(year, month, 0).getDate();
  var byDay = []; for (var d0 = 0; d0 < daysInMonth; d0++) byDay.push(0);
  var contribTotal = 0, contribCount = 0, prevTotal = 0, methods = {}, payers = {};
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(r, i) {
    if (!i || _isVoidFlag_(r[8])) return;
    var amt = parseFloat(r[4]) || 0;
    if (inR(r[1], start, end)) {
      contribTotal += amt; contribCount++;
      byDay[_safeDate_(r[1]).getDate() - 1] += amt;
      methods[r[5] || 'Other'] = (methods[r[5] || 'Other'] || 0) + amt;
      payers[r[2]] = true;
    } else if (inR(r[1], pStart, start)) prevTotal += amt;
  });
  var loansN = 0, loansSum = 0;
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
    if (i && r[11] !== 'Voided' && inR(r[1], start, end)) { loansN++; loansSum += parseFloat(r[4]) || 0; }
  });
  var repSum = 0, repN = 0;
  _getSheet_('REPAYMENTS').getDataRange().getValues().forEach(function(r, i) {
    if (i && !_isVoidFlag_(r[8]) && inR(r[1], start, end)) { repSum += parseFloat(r[5]) || 0; repN++; }
  });
  var instSum = 0, instN = 0;
  _optSheetData_('MONTHLY_SPLIT_PAYMENTS').forEach(function(r, i) {
    if (i && r[11] === 'Paid' && inR(r[12], start, end)) { instSum += parseFloat(r[9]) || 0; instN++; }
  });
  var penN = 0, penSum = 0, penPaidSum = 0;
  _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(r, i) {
    if (!i || r[6] === 'Voided' || r[6] === 'Waived' || !inR(r[1], start, end)) return;
    penN++; penSum += parseFloat(r[5]) || 0; if (r[6] === 'Paid') penPaidSum += parseFloat(r[5]) || 0;
  });
  var newMembers = 0;
  _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(r, i) { if (i && r[0] && inR(r[5], start, end)) newMembers++; });
  var divSum = 0, divN = 0;
  _optSheetData_('DIVIDENDS').forEach(function(r, i) { if (i && !_isVoidFlag_(r[9]) && inR(r[1], start, end)) { divSum += parseFloat(r[4]) || 0; divN++; } });
  var odN = 0, odSum = 0;
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) { if (i && r[11] === 'Overdue') { odN++; odSum += parseFloat(r[9]) || 0; } });
  function R(x) { return Math.round(x * 100) / 100; }
  var months = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  return {
    year: year, month: month, label: months[month - 1] + ' ' + year,
    contributions: { total: R(contribTotal), count: contribCount, payers: Object.keys(payers).length, previous: R(prevTotal), byDay: byDay.map(R),
      methods: Object.keys(methods).map(function(k) { return { method: k, amount: R(methods[k]) }; }).sort(function(a, b) { return b.amount - a.amount; }) },
    loansIssued: { count: loansN, amount: R(loansSum) },
    repayments: { count: repN, amount: R(repSum), installmentCount: instN, installmentAmount: R(instSum), total: R(repSum) }, // installment payments are already REPAYMENTS rows
    penalties: { count: penN, amount: R(penSum), paid: R(penPaidSum) },
    newMembers: newMembers, dividends: { count: divN, amount: R(divSum) },
    overdueNow: { count: odN, amount: R(odSum) }
  };
}

function getMonthlySummary(sessionToken, year, month) {
  try {
    var _admin = _requirePermission_(sessionToken, 'REPORTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('REPORTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var now = new Date();
    year = parseInt(year, 10) || now.getFullYear(); month = parseInt(month, 10) || (now.getMonth() + 1);
    if (month < 1 || month > 12) return { success: false, error: 'Month must be 1–12.' };
    return { success: true, summary: _monthlySummaryData_(year, month) };
  } catch (err) { return { success: false, error: err.message }; }
}

function generateMonthlySummaryPdf(sessionToken, year, month) {
  try {
    var _admin = _requirePermission_(sessionToken, 'REPORTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('REPORTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var now = new Date();
    year = parseInt(year, 10) || now.getFullYear(); month = parseInt(month, 10) || (now.getMonth() + 1);
    var s = _monthlySummaryData_(year, month);
    function g(n) { return 'GHS ' + (Number(n) || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
    function esc(v) { return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
    var kv = [
      ['Contributions collected', g(s.contributions.total) + ' from ' + s.contributions.payers + ' member(s), ' + s.contributions.count + ' payment(s)'],
      ['Previous month collections', g(s.contributions.previous)],
      ['Loans issued', s.loansIssued.count + ' loan(s), ' + g(s.loansIssued.amount)],
      ['Repayments received', g(s.repayments.total) + ' (' + s.repayments.count + ' payment(s), including ' + s.repayments.installmentCount + ' instalment(s))'],
      ['Penalties raised', s.penalties.count + ' penalt' + (s.penalties.count === 1 ? 'y' : 'ies') + ', ' + g(s.penalties.amount) + ' (GHS ' + s.penalties.paid.toFixed(2) + ' paid so far)'],
      ['Dividends paid', s.dividends.count + ' payout(s), ' + g(s.dividends.amount)],
      ['New members', String(s.newMembers)],
      ['Overdue loans today', s.overdueNow.count + ' loan(s), ' + g(s.overdueNow.amount) + ' outstanding']
    ];
    var blob = _docPdf_({
      kind: 'MONTHLY SUMMARY', title: s.label, ref: 'MS-' + year + '-' + month,
      meta: [['Group', _getSetting_('Group Name') || 'StackUp Nest'], ['Prepared by', _admin.name]],
      stats: [['Collected', g(s.contributions.total)], ['Repaid', g(s.repayments.total)], ['Loans issued', g(s.loansIssued.amount)], ['Overdue now', g(s.overdueNow.amount), s.overdueNow.amount > 0]],
      kv: kv,
      sections: s.contributions.methods.length ? [{ title: 'Collections by payment method', headers: ['Method', 'Amount'], align: ['l', 'r'],
        rows: s.contributions.methods.map(function(m) { return [m.method, g(m.amount)]; }) }] : []
    });
    _logAction_('MONTHLY_SUMMARY', 'PDF for ' + s.label, _admin.name);
    return { success: true, base64: Utilities.base64Encode(blob.getBytes()), filename: 'Monthly-Summary-' + year + '-' + (month < 10 ? '0' : '') + month + '.pdf' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Due-soon payment reminders ────────────────────────────────────────────
// 3 days and 1 day before a loan (or Monthly Split instalment) is due. Runs
// inside the existing daily 6 AM job, and each reminder is only ever sent once.
function _runDueReminders_(dryRun, adminName) {
  var tz = Session.getScriptTimeZone();
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var logSheet = _ensureSheet_('DUE_REMINDER_LOG', ['Key', 'Member ID', 'Reference', 'Kind', 'Sent At']);
  var sent = {};
  logSheet.getDataRange().getValues().forEach(function(r, i) { if (i) sent[String(r[0])] = true; });
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  var items = [], toLog = [];
  function kindFor(days) { return days === 1 ? 'd1' : ((days >= 2 && days <= 3) ? 'd3' : ''); }

  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, i) {
    if (!i) return;
    var st = String(r[11] || '');
    if (st !== 'Active' && st !== 'Partial') return;
    if (String(r[17] || '') === 'Monthly Split') return;
    var due = _safeDate_(r[10]); if (!due) return; due.setHours(0, 0, 0, 0);
    var days = Math.round((due.getTime() - today.getTime()) / 86400000);
    var kind = kindFor(days); if (!kind) return;
    var key = 'L|' + r[0] + '|' + _isoDayValue_(r[10]) + '|' + kind;
    if (sent[key]) return;
    var bal = parseFloat(r[9]) || 0; if (bal <= 0) return;
    items.push({ key: key, memberId: String(r[2]).trim(), ref: r[0], kind: kind, days: days, what: 'loan ' + r[0], amount: bal, due: Utilities.formatDate(due, tz, 'dd MMM yyyy'), name: r[3] });
  });
  _optSheetData_('MONTHLY_SPLIT_PAYMENTS').forEach(function(r, i) {
    if (!i || !r[0]) return;
    var st = String(r[11] || '');
    if (st === 'Paid' || st === 'Voided') return;
    var due = _safeDate_(r[6]); if (!due) return; due.setHours(0, 0, 0, 0);
    var days = Math.round((due.getTime() - today.getTime()) / 86400000);
    var kind = kindFor(days); if (!kind) return;
    var key = 'I|' + r[0] + '|' + kind;
    if (sent[key]) return;
    items.push({ key: key, memberId: String(r[2]).trim(), ref: r[0], kind: kind, days: days, what: 'instalment ' + r[3] + ' of loan ' + r[1], amount: parseFloat(r[9]) || 0, due: Utilities.formatDate(due, tz, 'dd MMM yyyy'), name: '' });
  });

  var count = 0;
  items.forEach(function(it) {
    var mi = _getLoanContactInfo_(it.memberId);
    it.name = it.name || (mi ? mi.name : it.memberId);
    it.phone = mi ? mi.phone : '';
    if (dryRun) return;
    if (!it.phone) return;
    var first = String(it.name).split(' ')[0] || 'Member';
    var when = it.days === 1 ? 'tomorrow (' + it.due + ')' : 'in ' + it.days + ' days (' + it.due + ')';
    var msg = sms_dueReminder_({first: first, it: it, when: when});
    try {
      _sendSms_(it.phone, msg, 'Due Reminder (' + (it.kind === 'd1' ? '1-day' : '3-day') + ')', it.memberId, adminName);
      toLog.push([it.key, it.memberId, it.ref, it.kind, nowStr]); count++;
    } catch (e) { Logger.log('Due reminder failed for ' + it.memberId + ': ' + e.message); }
  });
  if (toLog.length) logSheet.getRange(logSheet.getLastRow() + 1, 1, toLog.length, 5).setValues(toLog);
  return { sent: count, items: items };
}

function previewDueReminders(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var r = _runDueReminders_(true, _admin.name);
    return { success: true, items: r.items.map(function(x) { return { memberId: x.memberId, name: x.name, what: x.what, amount: x.amount, due: x.due, days: x.days, hasPhone: !!x.phone }; }) };
  } catch (err) { return { success: false, error: err.message }; }
}

function sendDueRemindersNow(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var r = _withLock_(function() { return _runDueReminders_(false, _admin.name); });
    _logAction_('DUE_REMINDERS', r.sent + ' reminder(s) sent', _admin.name);
    return { success: true, sent: r.sent };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Group settings (the SETTINGS sheet, edited from the dashboard) ───────────
// Whitelist only: the Admin PIN and any other key never leave the sheet.
var _GROUP_SETTINGS = [
  { key: 'Group Name',                    type: 'text' },
  { key: 'Monthly Contribution Target',   type: 'num',  min: 0 },
  { key: 'Loan Limit %',                  type: 'num',  min: 1, max: 100 },
  { key: 'Interest Rate Default %',       type: 'num',  min: 0, max: 100 },
  { key: 'Penalty Rate %',                type: 'num',  min: 0, max: 100 },
  { key: 'Projected Earnings Rate %',     type: 'num',  min: 0, max: 100 },
  { key: 'Late Contribution Rate %',      type: 'num',  min: 0, max: 100 },
  { key: 'Projected Earnings Stop Date',  type: 'date' }
];

function getGroupSettings(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    var tz = Session.getScriptTimeZone(), values = {};
    _GROUP_SETTINGS.forEach(function(f) {
      var v = _getSetting_(f.key);
      if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      values[f.key] = v === null ? '' : v;
    });
    return { success: true, values: values };
  } catch (err) { return { success: false, error: err.message }; }
}

function saveGroupSettings(sessionToken, values) {
  try {
    var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
    if (!_admin) return { success: false, sessionExpired: true };
    values = values || {};
    var clean = {};
    for (var i = 0; i < _GROUP_SETTINGS.length; i++) {
      var f = _GROUP_SETTINGS[i];
      if (!Object.prototype.hasOwnProperty.call(values, f.key)) continue;
      var raw = String(values[f.key] == null ? '' : values[f.key]).trim();
      if (f.type === 'text') {
        if (!raw) return { success: false, error: f.key + ' cannot be empty.' };
        clean[f.key] = raw.slice(0, 80);
      } else if (f.type === 'num') {
        var n = parseFloat(raw);
        if (isNaN(n) || n < f.min || (f.max !== undefined && n > f.max)) return { success: false, error: f.key + ' must be a number between ' + f.min + ' and ' + (f.max !== undefined ? f.max : 'any amount') + '.' };
        clean[f.key] = n;
      } else if (f.type === 'date') {
        if (raw && !/^\d{4}-\d{2}-\d{2}$/.test(raw)) return { success: false, error: f.key + ' must be a date.' };
        clean[f.key] = raw;
      }
    }
    return _withLock_(function() {
      var sheet = _getSheet_('SETTINGS');
      var data = sheet.getDataRange().getValues();
      var tz = Session.getScriptTimeZone(), changes = [];
      Object.keys(clean).forEach(function(key) {
        var row = -1;
        for (var r = 1; r < data.length; r++) if (String(data[r][0]).trim() === key) { row = r; break; }
        var old = row === -1 ? '' : data[row][1];
        if (old instanceof Date) old = Utilities.formatDate(old, tz, 'yyyy-MM-dd');
        if (String(old) === String(clean[key])) return;
        if (row === -1) sheet.appendRow([key, clean[key]]); else sheet.getRange(row + 1, 2).setValue(clean[key]);
        changes.push(key + ': ' + old + ' → ' + clean[key]);
      });
      _SETTINGS_CACHE = null;
      if (changes.length) _logAction_('SETTINGS', changes.join('; '), _admin.name);
      return { success: true, changed: changes.length };
    });
  } catch (err) { return { success: false, error: err.message }; }
}
// One-off security tool: run from the Apps Script editor to sign every admin
// out (deletes all ADMIN_SESSION_* properties). Admins simply log in again.
function revokeAllSessions() {
  _assertPrivilegedContext_('revokeAllSessions');
  var props = PropertiesService.getScriptProperties(), all = props.getProperties(), n = 0;
  Object.keys(all).forEach(function(k) {
    if (k.indexOf('ADMIN_SESSION_') === 0) { props.deleteProperty(k); n++; }
  });
  Logger.log('Revoked ' + n + ' admin sessions/tokens.');
  return n;
}

// One-off check after the cashout/earnings fixes: run from the Apps Script
// editor. Writes a PHASE2_IMPACT sheet comparing, per member, the old
// all-time earnings figure with the new this-year figure, and all-time
// savings with savings still held (the new loan-limit base). It also lists
// past distributed cashouts that deducted a loan or penalties, which the old
// code never settled - review those and settle them by hand if still open.
function comparePhase2Changes() {
  _assertPrivilegedContext_('comparePhase2Changes');
  var ss = _ss_();
  var now = _peModelAdmin_(ss);
  // Old model: all-time revenue shared by all-time savings, no dividend offset.
  var oldRev = 0, oldSav = {}, oldTot = 0;
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(l, i) { if (i && l[11] === 'Paid') oldRev += parseFloat(l[6]) || 0; });
  _getSheet_('PENALTIES').getDataRange().getValues().forEach(function(p, i) { if (i && p[6] === 'Paid') oldRev += parseFloat(p[5]) || 0; });
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(c, i) {
    if (!i || c[8] === true || c[8] === 'TRUE') return;
    var a = parseFloat(c[4]) || 0, m = String(c[2]).trim();
    if (a > 0 && m) { oldSav[m] = (oldSav[m] || 0) + a; oldTot += a; }
  });
  var rows = [['Member ID', 'Name', 'Earnings shown before (all-time)', 'Earnings now (' + now.year + ', after dividends)',
               'Savings all-time', 'Savings held (loan-limit base)']];
  _getSheet_('MEMBERS').getDataRange().getValues().forEach(function(m, i) {
    if (!i || !m[0]) return;
    var id = String(m[0]).trim();
    var oldE = oldTot > 0 ? Math.round(oldRev * PE_SHARE_OF_REVENUE * ((oldSav[id] || 0) / oldTot) * 100) / 100 : 0;
    rows.push([id, m[1], oldE, _peEarningFor_(now, id), Math.round((oldSav[id] || 0) * 100) / 100, _heldSavings_(id)]);
  });
  rows.push(['', '', '', '', '', '']);
  rows.push(['Past distributed cashouts with deductions to review', '', 'Cashout ID', 'Year', 'Loan deducted', 'Penalties deducted']);
  _optSheetData_('CASHOUTS').forEach(function(r, i) {
    if (i && String(r[9]) === 'Distributed' && ((parseFloat(r[6]) || 0) > 0 || (parseFloat(r[7]) || 0) > 0))
      rows.push([r[3], r[4], r[0], r[2], parseFloat(r[6]) || 0, parseFloat(r[7]) || 0]);
  });
  var sh = ss.getSheetByName('PHASE2_IMPACT') || ss.insertSheet('PHASE2_IMPACT');
  sh.clear();
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  sh.getRange(1, 1, 1, 6).setFontWeight('bold');
  Logger.log('PHASE2_IMPACT written: ' + (rows.length - 1) + ' rows.');
  return rows.length - 1;
}


// One-off: run from the Apps Script editor. Protects the LOGS sheet so only
// the spreadsheet owner (and this script, which runs as the owner) can change
// it; other editors can still read it.
function protectLogsSheet() {
  _assertPrivilegedContext_('protectLogsSheet');
  var sh = _ss_().getSheetByName('LOGS');
  if (!sh) return 'No LOGS sheet.';
  var p = sh.protect().setDescription('Audit log: written by the app only');
  var me = Session.getEffectiveUser();
  p.addEditor(me);
  p.removeEditors(p.getEditors().filter(function(u) { return u.getEmail() !== me.getEmail(); }));
  if (p.canDomainEdit()) p.setDomainEdit(false);
  return 'LOGS protected.';
}

// ── Sheet header check (editor tool) ─────────────────────────────────────
// The code reads core sheets by column position. If someone inserts or moves
// a column in the spreadsheet, figures silently shift. Run this from the
// editor after any manual sheet change; it lists every column that no longer
// matches what the code expects. It never changes the sheets.
var _CORE_HEADER_EXPECT = {
  MEMBERS:       { 0: 'member id', 1: 'name', 2: 'phone', 6: 'contribution', 7: 'loan', 8: 'status' },
  CONTRIBUTIONS: { 0: 'id', 1: 'date', 2: 'member id', 4: 'amount' },
  LOANS:         { 0: 'loan id', 1: 'date', 2: 'member id', 4: 'principal', 7: 'total', 8: 'repaid', 9: 'balance', 10: 'due', 11: 'status' },
  REPAYMENTS:    { 0: 'id', 1: 'date', 2: 'loan id', 3: 'member id', 5: 'amount' },
  PENALTIES:     { 0: 'id', 2: 'member id', 5: 'amount', 6: 'status' }
};

function checkSheetHeaders() {
  _assertPrivilegedContext_('checkSheetHeaders');
  var ss = _ss_(), problems = [];
  Object.keys(_CORE_HEADER_EXPECT).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) { problems.push(name + ': sheet is missing'); return; }
    var want = _CORE_HEADER_EXPECT[name];
    var width = Math.max.apply(null, Object.keys(want).map(Number)) + 1;
    var head = sh.getRange(1, 1, 1, Math.max(width, sh.getLastColumn())).getValues()[0];
    Object.keys(want).forEach(function (i) {
      var got = String(head[i] || '').toLowerCase();
      if (got.indexOf(want[i]) === -1) {
        problems.push(name + ' column ' + String.fromCharCode(65 + Number(i)) + ': expected "' + want[i] + '", found "' + (head[i] || '(blank)') + '"');
      }
    });
  });
  var msg = problems.length ? 'Header problems:\n- ' + problems.join('\n- ') : 'All core sheet headers match.';
  Logger.log(msg);
  return { ok: !problems.length, problems: problems };
}

// ── Reconciliation check (read-only) ─────────────────────────────────────
// Compares the running totals the dashboard shows against the ledgers they
// come from, so a drifted figure is found before a member or a cashout does:
//   1. MEMBERS col G (total contributions) = sum of non-voided CONTRIBUTIONS
//   2. LOANS col I (amount repaid)        = sum of non-voided REPAYMENTS
//   3. LOANS col J (balance)              = total repayable - amount repaid
//   4. MEMBERS col H (loan balance)       = sum of the member's open LOANS balances
// It never writes. Differences under GHS 0.01 are ignored.
function getReconciliationReport(sessionToken) {
  try {
    var _admin = _requirePermission_(sessionToken, 'REPORTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('REPORTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var ss = _ss_();
    function rows(name) { var sh = ss.getSheetByName(name); return sh ? sh.getDataRange().getValues().slice(1) : []; }
    function num(v) { return Math.round((parseFloat(v) || 0) * 100) / 100; }
    function voided(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
    var members = rows('MEMBERS'), contribs = rows('CONTRIBUTIONS'), loans = rows('LOANS'), reps = rows('REPAYMENTS');
    var cSum = {}, rSum = {}, openBal = {}, issues = [];
    contribs.forEach(function (r) { if (!r[0] || voided(r[8])) return; var m = String(r[2]).trim(); cSum[m] = (cSum[m] || 0) + num(r[4]); });
    reps.forEach(function (r) { if (!r[0] || voided(r[8])) return; var l = String(r[2]).trim(); rSum[l] = (rSum[l] || 0) + num(r[5]); });
    loans.forEach(function (r) {
      if (!r[0]) return;
      var id = String(r[0]).trim(), st = String(r[11] || ''), total = num(r[7]), repaid = num(r[8]), bal = num(r[9]);
      if (st === 'Voided') return;
      var ledger = Math.round((rSum[id] || 0) * 100) / 100;
      if (Math.abs(repaid - ledger) >= 0.01) issues.push({ kind: 'Loan repaid', ref: id, name: r[3], shown: repaid, ledger: ledger,
        note: 'Amount repaid on the loan differs from its repayment records' });
      var expect = Math.max(0, Math.round((total - repaid) * 100) / 100);
      if (Math.abs(bal - expect) >= 0.01) issues.push({ kind: 'Loan balance', ref: id, name: r[3], shown: bal, ledger: expect,
        note: 'Balance is not total repayable minus amount repaid' });
      if (st !== 'Paid') { var m = String(r[2]).trim(); openBal[m] = (openBal[m] || 0) + bal; }
    });
    members.forEach(function (r) {
      if (!r[0]) return;
      var id = String(r[0]).trim();
      var g = num(r[6]), c = Math.round((cSum[id] || 0) * 100) / 100;
      if (Math.abs(g - c) >= 0.01) issues.push({ kind: 'Member savings', ref: id, name: r[1], shown: g, ledger: c,
        note: 'Total contributions differs from the contribution records' });
      var h = num(r[7]), o = Math.round((openBal[id] || 0) * 100) / 100;
      if (Math.abs(h - o) >= 0.01) issues.push({ kind: 'Member loan balance', ref: id, name: r[1], shown: h, ledger: o,
        note: 'Loan balance on the member differs from their open loans' });
    });
    _logAction_('RECONCILIATION_RUN', issues.length + ' difference(s)', _admin.name);
    return { success: true, checked: { members: members.length, loans: loans.length, contributions: contribs.length, repayments: reps.length },
             issues: issues.slice(0, 300), total: issues.length };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// One-time tidy-up: give a name to column headers that were left blank.
// Only empty header cells are filled; existing headers and all data are untouched.
// Run it once from the Apps Script editor (Run > nameBlankHeaders), then ignore it.
function nameBlankHeaders() {
  var wanted = {
    'AGREEMENT_SNAPSHOTS': { 11: 'Lender Name', 12: 'Lender Signature' },
    'LOAN_AGREEMENTS':     { 9: 'Agreement No' },
    'LOAN APPLICATIONS':   { 12: 'Repayment Method', 13: 'Tenure Months', 14: 'Repayment Schedule' },
    'APPLICATIONS':        { 25: 'Terms Accepted', 26: 'Referral Code' }
  };
  var ss = _ss_(), done = [];
  Object.keys(wanted).forEach(function(name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    Object.keys(wanted[name]).forEach(function(c) {
      c = Number(c);
      if (sh.getMaxColumns() < c) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
      var cell = sh.getRange(1, c);
      var cur = String(cell.getValue() || '').trim();
      if (cur === '' || /^Column \d+$/.test(cur)) {
        cell.setValue(wanted[name][c]).setFontWeight('bold');
        done.push(name + ' col ' + c + ' = ' + wanted[name][c]);
      }
    });
  });
  var adm = ss.getSheetByName('ADMINS');
  if (adm) _adminSheetReady_(adm);   // names the blank permission columns and moves Phone out of them
  Logger.log(done.length ? done.join('\n') : 'No blank headers left to name.');
  return done;
}
