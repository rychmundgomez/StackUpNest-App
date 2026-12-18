// AdminPortal (part 06): Projected earnings, overdue penalties, default interest, attention report.
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── Projected Earnings settings ──────────────────────────────────────────────
// The calculation itself lives in the Member Portal project (MemberPortal.gs)
// since that's what has the member session to compute a single member's
// figures for. This side only owns the ON/OFF/AUTO visibility switch — the
// AUTO cycle logic below is duplicated there (_peVisibleNow) since the two
// are separate Apps Script projects with no shared library. Keep both in
// sync if this ever changes.
function _projectedEarningsAutoVisibleNow_() {
  var anchorRaw = _getSetting_('Projected Earnings Auto Anchor Date');
  var anchor = anchorRaw ? new Date(anchorRaw) : new Date();
  anchor.setHours(0, 0, 0, 0);
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var daysSinceAnchor = Math.floor((today - anchor) / 86400000);
  if (daysSinceAnchor < 0) return true;
  return (Math.floor(daysSinceAnchor / 3) % 2) === 0; // 3 days on, 3 days off, repeating
}
function _projectedEarningsVisibleNow_() {
  var mode = String(_getSetting_('Projected Earnings Visibility Mode') || 'AUTO').toUpperCase();
  if (mode === 'ON') return true;
  if (mode === 'OFF') return false;
  return _projectedEarningsAutoVisibleNow_();
}

function getProjectedEarningsSettings(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
  if (!_admin) return { success: false, sessionExpired: true };
  var raw = parseFloat(_getSetting_('Projected Earnings Rate %'));
  return {
    success:    true,
    mode:       String(_getSetting_('Projected Earnings Visibility Mode') || 'AUTO').toUpperCase(),
    rate:       isNaN(raw) ? 10 : raw,
    visibleNow: _projectedEarningsVisibleNow_()
  };
}

// Compounding-freeze date only — never touches Rate %, Visibility Mode, or
// the Auto Anchor Date. Empty string clears the cutoff (compounding never
// freezes).
// ── Projected Earnings liability report ──────────────────────────────────
// Revenue sharing by savings. Duplicates the model in MemberPortal.gs
// (_peRevenue / _peSavingsByMember) - separate Apps Script projects, no shared
// library - keep both in sync if the rules ever change:
//   total revenue = interest on fully repaid loans + penalties paid
//                   + default interest paid
//   interest + penalties are split in two equal halves: one kept for
//   StackUp Nest, one shared among members. Paid default interest is never
//   split: all of it goes to StackUp Nest's half.
//   member earnings = (member savings / total savings of all members) x shared half
var PE_SHARE_OF_REVENUE = 0.5;

function _peModelAdmin_(ss, year) {
  // Earnings belong to one year: that year's revenue shared by that year's
  // savings. An all-time model paid the same revenue out again every year,
  // and again through dividends. Revenue counts when it is received:
  // a loan's interest in the year its final repayment landed, a penalty in
  // the year it was charged (paid ones only).
  year = parseInt(year, 10) || new Date().getFullYear();
  function yr(v) { var d = _safeDate_(v); return d ? d.getFullYear() : null; }
  var lastPay = {};
  var repSheet = ss.getSheetByName('REPAYMENTS');
  var reps = repSheet ? repSheet.getDataRange().getValues() : [];
  for (var r = 1; r < reps.length; r++) {
    if (reps[r][8] === true || reps[r][8] === 'TRUE') continue;
    var d = _safeDate_(reps[r][1]), lid = String(reps[r][2]).trim();
    if (d && (!lastPay[lid] || d > lastPay[lid])) lastPay[lid] = d;
  }
  var interest = 0, penalties = 0;
  var loanSheet = ss.getSheetByName('LOANS');
  var loans = loanSheet ? loanSheet.getDataRange().getValues() : [];
  for (var i = 1; i < loans.length; i++) {
    if (loans[i][11] !== 'Paid') continue;
    var settled = lastPay[String(loans[i][0]).trim()] || _safeDate_(loans[i][1]);
    if (settled && settled.getFullYear() === year) interest += parseFloat(loans[i][6]) || 0;
  }
  var penSheet = ss.getSheetByName('PENALTIES');
  var pens = penSheet ? penSheet.getDataRange().getValues() : [];
  for (var p = 1; p < pens.length; p++) {
    if (pens[p][6] === 'Paid' && yr(pens[p][1]) === year) penalties += parseFloat(pens[p][5]) || 0;
  }
  // Paid default interest, in the year it was settled (date from the
  // settlement note, else the charge date). StackUp Nest keeps all of it.
  var defaultInterest = 0;
  var diSheet = ss.getSheetByName('LOAN_DEFAULT_INTEREST');
  var dis = diSheet ? diSheet.getDataRange().getValues() : [];
  for (var q = 1; q < dis.length; q++) {
    if (!dis[q][0] || String(dis[q][10]) !== 'Paid') continue;
    var sm = String(dis[q][11] || '').match(/settled .*? on (\d{4})-\d{2}-\d{2}/);
    if ((sm ? parseInt(sm[1], 10) : yr(dis[q][1])) === year) defaultInterest += parseFloat(dis[q][9]) || 0;
  }
  var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
  var data = contribSheet ? contribSheet.getDataRange().getValues() : [];
  var byMember = {}, totalSavings = 0;
  for (var c = 1; c < data.length; c++) {
    var row = data[c];
    if (row[8] === true || row[8] === 'TRUE') continue; // voided
    if (yr(row[1]) !== year) continue;
    var amount = parseFloat(row[4]) || 0;
    var mid = String(row[2]).trim();
    if (amount <= 0 || !mid) continue;
    byMember[mid] = (byMember[mid] || 0) + amount;
    totalSavings += amount;
  }
  // Dividends already paid out of this year's earnings.
  var divPaid = {};
  var divSheet = ss.getSheetByName('DIVIDENDS');
  var divs = divSheet ? divSheet.getDataRange().getValues() : [];
  for (var v = 1; v < divs.length; v++) {
    if (_isVoidFlag_(divs[v][9]) || parseInt(divs[v][5], 10) !== year) continue;
    var dm = String(divs[v][2]).trim();
    divPaid[dm] = (divPaid[dm] || 0) + (parseFloat(divs[v][4]) || 0);
  }
  var splitRevenue = Math.round((interest + penalties) * 100) / 100;
  defaultInterest = Math.round(defaultInterest * 100) / 100;
  var revenue = Math.round((splitRevenue + defaultInterest) * 100) / 100;
  return { year: year, revenue: revenue, splitRevenue: splitRevenue, defaultInterest: defaultInterest,
           sharedPool: splitRevenue * PE_SHARE_OF_REVENUE, byMember: byMember,
           totalSavings: totalSavings, dividendsPaid: divPaid };
}

// A member's full share of the year's earnings, before any dividend.
function _peGrossFor_(model, memberId) {
  var mine = model.byMember[memberId] || 0;
  if (model.totalSavings <= 0) return 0;
  return Math.round(model.sharedPool * (mine / model.totalSavings) * 100) / 100;
}

// What is still owed: the share minus dividends already paid from it.
function _peEarningFor_(model, memberId) {
  var paid = (model.dividendsPaid && model.dividendsPaid[memberId]) || 0;
  return Math.max(0, Math.round((_peGrossFor_(model, memberId) - paid) * 100) / 100);
}


// Same visibility gate as the Overview tab — any logged-in admin, no extra
// permission — since this is informational and non-destructive.
function getProjectedEarningsLiabilityReport(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var ss = _ss_();
    var model = _peModelAdmin_(ss);

    var membersSheet = ss.getSheetByName('MEMBERS');
    var mData = membersSheet ? membersSheet.getDataRange().getValues() : [];
    var nameById = {};
    for (var i = 1; i < mData.length; i++) nameById[String(mData[i][0]).trim()] = mData[i][1];

    var rows = [];
    var totalLiability = 0;
    Object.keys(model.byMember).forEach(function(mid) {
      var earnings = _peEarningFor_(model, mid);
      totalLiability += earnings;
      rows.push({
        memberId: mid,
        name: nameById[mid] || mid,
        totalContributions: Math.round(model.byMember[mid] * 100) / 100,
        sharePct: model.totalSavings > 0 ? Math.round(model.byMember[mid] / model.totalSavings * 1000) / 10 : 0,
        accruedEarnings: earnings
      });
    });
    rows.sort(function(a, b) { return b.accruedEarnings - a.accruedEarnings; });

    return {
      success:             true,
      totalLiability:      Math.round(totalLiability * 100) / 100,
      totalContributions:  Math.round(model.totalSavings * 100) / 100,
      totalRevenue:        Math.round(model.revenue * 100) / 100,
      sharedPool:          Math.round(model.sharedPool * 100) / 100,
      year:                model.year,
      keptBack:            Math.round((model.revenue - model.sharedPool) * 100) / 100,
      defaultInterest:     model.defaultInterest,
      memberCount:         rows.length,
      members:             rows,
      trend:               []
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// Admin-facing switch only — never touches the Anchor Date, so the
// underlying 3-day cycle keeps running in the background the whole time
// a mode override is in effect. Switching back to AUTO just re-reads
// wherever that cycle currently sits rather than restarting it.
function updateProjectedEarningsMode(sessionToken, mode) {
  var _admin = _requirePermission_(sessionToken, 'ADMIN_MANAGEMENT');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('ADMIN_MANAGEMENT') };
  if (!_admin) return { success: false, sessionExpired: true };
  mode = String(mode || '').toUpperCase();
  if (['ON', 'OFF', 'AUTO'].indexOf(mode) === -1) return { success: false, error: 'Invalid mode.' };

  var sheet = _getSheet_('SETTINGS');
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'Projected Earnings Visibility Mode') {
      sheet.getRange(i + 1, 2).setValue(mode);
      _SETTINGS_CACHE = null; // this execution's cache only; each request gets a fresh one anyway
      _logAction_('Set Projected Earnings visibility', mode, _admin.name);
      return { success: true, mode: mode, visibleNow: _projectedEarningsVisibleNow_() };
    }
  }
  return { success: false, error: '"Projected Earnings Visibility Mode" not found in SETTINGS — run addNewFeatureSheets() once.' };
}

function getPortalUrl(sessionToken) {
  if (!_requireAdminSession_(sessionToken)) return { success: false, sessionExpired: true };
  return { url: MEMBER_PORTAL_URL };
}

// ── Overdue penalties ────────────────────────────────────────────────────────

// Manual entry point (the Admin Dashboard's "Apply Overdue Penalties"
// button) — requires a valid admin session.
function applyOverdueLoanPenalties(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
  var adminName = _admin.name;
  return _applyOverdueLoanPenaltiesCore_(adminName);
}

// Automated entry point for the daily trigger (no admin session to check).
//
// Overdue schedule: day 1 & 4 = grace-period warning SMS, no penalty yet.
// Day 5 = grace over — one-time "Loan Default" penalty applied plus the
// first escalation SMS. Every 3 days after = another escalation SMS.
// Column Q (Last Overdue Notice Date) makes every stage idempotent.
function _applyOverdueLoanPenaltiesCore_(adminNameForLog) {
  // Wrapped in the script lock: the daily trigger and the manual "Apply Overdue
  // Penalties" button could previously run concurrently, and because the
  // duplicate check reads a snapshot of PENALTIES taken before the loop, both
  // runs could apply the same penalty twice.
  return _withLock_(function() { return _applyOverdueLoanPenaltiesUnlocked_(adminNameForLog); });
}

function _applyOverdueLoanPenaltiesUnlocked_(adminNameForLog) {
  try {
    var loansSheet = _getSheet_('LOANS');
    var penSheet   = _getSheet_('PENALTIES');
    var today      = new Date(); today.setHours(0,0,0,0);
    var todayStr   = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var _rawPenRate= parseFloat(_getSetting_('Penalty Rate %'));
    var penRate    = isNaN(_rawPenRate) ? 0.15 : _rawPenRate / 100;
    var GRACE_DAYS = 4;
    var loansData  = loansSheet.getDataRange().getValues();
    var penData    = penSheet.getDataRange().getValues();
    var applied    = 0;
    var penaltyRunTruncated = false;
    var PENALTY_TIME_BUDGET_MS = 240000;
    var penStartedAt = Date.now();

    // Default-interest picture for the escalation SMS: what interest is still
    // unpaid per loan, and when the next charge lands. Built once per run from
    // the same traversal the charging engine uses, so the figures can't drift.
    // If the default-interest sheets aren't set up, the SMS simply omits them.
    var escDiData = null, escTargets = [];
    try {
      var _escDiSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
      var _escMspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
      if (_escDiSheet && _escMspSheet) {
        escDiData = _escDiSheet.getDataRange().getValues();
        escTargets = _collectDefaultInterestTargets_(loansData, _escMspSheet.getDataRange().getValues(), escDiData, today);
      }
    } catch (escErr) { escDiData = null; escTargets = []; }

    // No dedicated LOANS column for this — every column A-T is already
    // claimed by something (two collisions found doing this the column-FK
    // way: column P turned out to be the Member Portal's reminder flag, and
    // the column S replacement turned out to be tenureMonths, written at
    // loan issuance). Matching by the penalty's own notes text instead
    // needs no shared column at all, so it can't collide with anything
    // either project adds later. penData is already loaded once per run;
    // matching by notes is a linear scan over it per overdue loan, which is
    // trivial at this scale.
    function _findAutoPenaltyForLoan(loanId) {
      for (var pk = 1; pk < penData.length; pk++) {
        if (penData[pk][4] === 'Loan Default' && penData[pk][6] !== 'Voided' &&
            String(penData[pk][7]) === ('Auto-applied: Loan ' + loanId + ' overdue')) {
          return penData[pk];
        }
      }
      return null;
    }

    for (var i = 1; i < loansData.length; i++) {
      var row = loansData[i];
      if (row[11] === 'Paid' || row[11] === 'Voided') continue;
      var due = _safeDate_(row[10]);
      if (!due) continue;
      due.setHours(0,0,0,0);
      if (due >= today) continue;
      var loanId  = row[0]; var balance = parseFloat(row[9]) || 0;
      if (balance <= 0) continue;
      // Each loan here can trigger an SMS (UrlFetch) and an email; with a large
      // overdue book this loop would hit the 6-minute ceiling and die partway
      // with no record of where it stopped. Stop cleanly instead - column Q makes
      // the next run resume exactly where this one left off.
      if (Date.now() - penStartedAt > PENALTY_TIME_BUDGET_MS) { penaltyRunTruncated = true; break; }

      var daysOverdue    = Math.round((today.getTime() - due.getTime()) / 86400000);
      var lastNoticeDate = row[16] ? String(row[16]) : '';
      if (lastNoticeDate === todayStr) continue; // already handled today

      var mi = _getLoanContactInfo_(row[2]);

      // ── Days 1-4: grace-period warnings, no penalty yet ──
      // These were gated on an EXACT day match (=== 1 or === GRACE_DAYS), so a
      // single missed trigger run (quota, error, deploy) permanently skipped the
      // notice and a member could be penalised having never been warned. Now any
      // run inside the grace window that hasn't already notified today sends the
      // appropriate warning, so a missed day self-heals.
      if (daysOverdue >= 1 && daysOverdue <= GRACE_DAYS) {
        if (mi && mi.phone) {
          var graceMsg = sms_graceWarning_({graceDays: GRACE_DAYS, mi: mi, loanId: loanId, balance: balance, row: row, daysOverdue: daysOverdue, due: due});
          _sendSms_(mi.phone, graceMsg, 'Grace Period Warning', row[2]);
        }
        loansSheet.getRange(i + 1, 17).setValue(todayStr);
        continue;
      }


      // Day 5+: grace period over.
      // Dedupe matches the penalty's own notes text — see the note above
      // _findAutoPenaltyForLoan for why this doesn't use a dedicated LOANS
      // column. Editing that exact notes string in the sheet would let a
      // second penalty through, but that's an unlikely, deliberate edit,
      // versus the column approach which broke on its own twice.
      var already = !!_findAutoPenaltyForLoan(loanId);
      if (already && row[11] !== 'Overdue') {
        // A partial payment used to reset the status to Partial; restore it.
        loansSheet.getRange(i + 1, 12).setValue('Overdue');
        if (String(row[2]).indexOf('NM-') === 0) _syncNonMemberContactStatus_(row[2], 'Overdue');
      }

      if (!already) {
        // First day past the grace period: apply the one-time penalty.
        var penAmt = Math.round(balance * penRate * 100) / 100;
        var penId  = _autoId_('PENALTIES','PEN-',1);
        penSheet.appendRow([penId, todayStr, row[2], mi?mi.name:row[3],
          'Loan Default', penAmt, 'Unpaid', 'Auto-applied: Loan '+loanId+' overdue', '']);
        penData.push([penId, todayStr, row[2], mi?mi.name:row[3], 'Loan Default', penAmt, 'Unpaid', 'Auto-applied: Loan '+loanId+' overdue', '']);
        loansSheet.getRange(i+1,12).setValue('Overdue');
        if (String(row[2]).indexOf('NM-') === 0) _syncNonMemberContactStatus_(row[2], 'Overdue');
        if (mi && mi.email) {
          try {
            sendPenaltyNotificationEmail_({ email:mi.email, name:mi.name, memberId:row[2],
              penaltyId:penId, date:todayStr, penaltyType:'Loan Default', amount:penAmt,
              notes:'Loan '+loanId+' is overdue' });
          } catch(e) { _logEmailFailure_('Penalty Notification', mi.email, row[2], e.message); }
        }
        if (mi && mi.phone) {
          _sendSms_(mi.phone, sms_autoPenalty_({graceDays: GRACE_DAYS, balance: balance, loanId: loanId, penAmt: penAmt, row: row}), 'Auto Penalty Applied', row[2]);
        }
        loansSheet.getRange(i + 1, 17).setValue(todayStr);
        applied++;
        continue;
      }

      // Escalation: every 3 days after grace, no further penalty added —
      // just a firmer reminder, rotating variants. States the loan balance
      // and the penalty already charged separately, looked up by notes
      // match (see _findAutoPenaltyForLoan above) instead of a vague
      // "plus applicable penalties" — the borrower sees exactly what they
      // owe and why.
      // Escalation was also exact-day (`% 3 === 0`), so a missed run skipped that
      // reminder entirely. Now driven by days since the LAST notice actually sent.
      var daysSinceNotice = lastNoticeDate ? Math.round((today.getTime() - (_safeDate_(lastNoticeDate) || today).getTime()) / 86400000) : 99;
      if (daysOverdue > GRACE_DAYS + 1 && daysSinceNotice >= 3) {
        if (mi && mi.phone) {
          var escPen = _findAutoPenaltyForLoan(loanId);
          var escPenAmt = (escPen && escPen[6] !== 'Paid') ? (parseFloat(escPen[5]) || 0) : 0; // unpaid penalty only

          // Unpaid default interest: charges already posted (and not marked
          // Paid) plus any cycle that has fallen due but isn't posted yet.
          var escInt = 0, escNextDate = null, escNextAmt = 0, escRate = 0, escPrincipal = 0;
          if (escDiData) {
            escInt = _sumLoanDefaultInterest_(escDiData, loanId, null);
            for (var et = 0; et < escTargets.length; et++) {
              var etg = escTargets[et];
              if (String(etg.loanId) !== String(loanId)) continue;
              var pendingCycles = Math.max(0, etg.cyclesElapsed - etg.cyclesCharged);
              escInt += pendingCycles * Math.round(etg.principal * (etg.rate / 100) * 100) / 100;
              // Next charge = the first cycle boundary still ahead of today.
              var nd = new Date(etg.dueDate.getTime() + (Math.max(etg.cyclesElapsed, etg.cyclesCharged) + 1) * etg.cycleDays * 86400000);
              if (!escNextDate || nd < escNextDate) {
                escNextDate = nd; escRate = etg.rate; escPrincipal = etg.principal;
                escNextAmt = Math.round(etg.principal * (etg.rate / 100) * 100) / 100;
              }
            }
            escInt = Math.round(escInt * 100) / 100;
          }
          var escTotal = Math.round((balance + escPenAmt + escInt) * 100) / 100;

          var escMsg = sms_overdueEscalation_({loanId: loanId, daysOverdue: daysOverdue, balance: balance, escPenAmt: escPenAmt, escInt: escInt, escTotal: escTotal, escRate: escRate, escNextAmt: escNextAmt, escPrincipal: escPrincipal, escNextDate: escNextDate});
          _sendSms_(mi.phone, escMsg, 'Overdue Escalation Reminder', row[2]);
        }
        loansSheet.getRange(i + 1, 17).setValue(todayStr);
      }
    }
    _logAction_('OVERDUE_PENALTIES_APPLIED', applied + ' penalties applied' +
      (penaltyRunTruncated ? ' (run stopped early at the time limit - re-run to continue)' : ''), adminNameForLog);
    _invalidateDashboardCache_();
    return { success: true, applied: applied, truncated: penaltyRunTruncated };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Recurring Default Interest ───────────────────────────────────────────────
// A separate policy from the one-time "Loan Default" penalty above (that one
// still fires once, PENALTY_GRACE_DAYS after the due date, into PENALTIES,
// completely unaffected by any of this).
//
// This one instead re-charges for as long as a loan (or, for a Monthly Split
// loan, one of its installments) stays unpaid past its own due date:
//   - "Cycle length" = the number of days between when it was issued/became
//     due and its own due date. One-time loan: dateIssued -> dueDate. A
//     Monthly Split installment: the PREVIOUS installment's due date (or the
//     loan's dateIssued for installment #1) -> that installment's own due date.
//     Every loan/installment can have a different cycle length.
//   - The first charge lands exactly one cycle length AFTER the due date. If
//     still unpaid, another charge lands a further cycle length after that,
//     and so on for as long as it stays unpaid — this does not stop after
//     one or two cycles.
//   - Each charge = the loan's OWN original interest rate, applied to
//     whatever principal is still outstanding at that moment — never the
//     loan's total balance, and never compounded on top of interest already
//     charged (simple interest: always original-rate% of principal-only,
//     recalculated fresh each cycle).
//     - One-time loan: outstanding principal is taken pro-rata to the
//       loan's remaining balance (principal x balance/totalRepayable),
//       since repayments here aren't split into a principal portion and an
//       interest portion — so a partial payment shrinks every future charge.
//     - Monthly Split installment: installments are only ever fully paid or
//       not (no partial-installment payments in this system), so its own
//       fixed principal slice is charged in full for every missed cycle
//       until that installment is marked Paid, and then never again.
//   - Every charge is its own row in LOAN_DEFAULT_INTEREST (never PENALTIES),
//     so it never touches a loan's Balance/Amount Repaid columns — the
//     amount a member actually owes on a defaulting loan is its own balance
//     plus the running total from this sheet (getLoanDefaultInterestTotal
//     below adds the two together).
//
// addLoanDefaultInterestSheet() in Migration.gs must be run once first.

var LOAN_DEFAULT_INTEREST_TIME_BUDGET_MS = 240000;

// Sums LOAN_DEFAULT_INTEREST rows for one loan. Pass installment to total
// just that installment's own charges (Monthly Split); omit it for every
// charge on the loan, across all its installments.
function _sumLoanDefaultInterest_(diData, loanId, installment) {
  var total = 0;
  for (var i = 1; i < diData.length; i++) {
    if (String(diData[i][2]) !== String(loanId)) continue;
    if (installment != null && String(diData[i][5]) !== String(installment)) continue;
    if (diData[i][10] === 'Paid' || diData[i][10] === 'Voided') continue; // already settled by the admin -- not part of what's still owed
    total += parseFloat(diData[i][9]) || 0;
  }
  return Math.round(total * 100) / 100;
}

// Balance still owed on a loan including every default-interest charge
// logged against it so far — what a member actually needs to pay to clear
// an overdue loan, not just its LOANS-sheet balance.
function getLoanDefaultInterestTotal(sessionToken, loanId) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
  if (!diSheet) return 0;
  return _sumLoanDefaultInterest_(diSheet.getDataRange().getValues(), loanId, null);
}

// Manual entry point (an "Apply Default Interest" button, mirroring "Apply
// Overdue Penalties").
function applyLoanDefaultInterest(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _applyLoanDefaultInterestCore_(_admin.name, false, false); // manual run: charges only, never SMS
}

// Dry run — reports what would be charged without writing anything or
// sending any SMS. Exposes every overdue member's name, loan ID, and
// balance, so it's gated the same as the live run.
// To test from the script editor instead, call
// _applyLoanDefaultInterestCore('Preview', true) directly.
function previewLoanDefaultInterest(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _applyLoanDefaultInterestCore_('Preview', true);
}

function _applyLoanDefaultInterestCore_(adminNameForLog, dryRun, sendSms) {
  return _withLock_(function() { return _applyLoanDefaultInterestUnlocked_(adminNameForLog, dryRun, sendSms); });
}

// ── Shared: everyone currently overdue, one entry per loan (or, for Monthly
// Split, per missed installment) ─────────────────────────────────────────────
// This is the single traversal all three consumers below build on -- the
// charging engine, the live "Current Defaulters" list, and the advance-
// reminder check -- so their cycle math can never drift apart from each
// other again (that drift is exactly what caused the last two bugs).
function _lastChargedDefaultInterestCycles_(diData) {
  var lastCycle = {};
  for (var d = 1; d < diData.length; d++) {
    var key = String(diData[d][2]) + '|' + String(diData[d][5] || '');
    var cyc = parseInt(diData[d][6], 10) || 0;
    if (!lastCycle[key] || cyc > lastCycle[key]) lastCycle[key] = cyc;
  }
  return lastCycle;
}

function _collectDefaultInterestTargets_(loansData, mspData, diData, today) {
  var lastCycle = _lastChargedDefaultInterestCycles_(diData);
  var out = [];

  function add(loanId, memberId, memberName, installment, cycleDays, dueDate, principal, rate, baseInterest) {
    if (!(cycleDays > 0) || !(rate > 0) || !(principal > 0.005)) return;
    var cyclesElapsed = Math.max(0, Math.floor((today.getTime() - dueDate.getTime()) / (cycleDays * 86400000)));
    var key = loanId + '|' + String(installment || '');
    var cyclesCharged = lastCycle[key] || 0;
    var nextChargeDate = new Date(dueDate.getTime() + (cyclesCharged + 1) * cycleDays * 86400000);
    var firstDefaultDate = new Date(dueDate.getTime() + 1 * cycleDays * 86400000);
    out.push({
      loanId: loanId, memberId: memberId, memberName: memberName, installment: installment || null,
      cycleDays: cycleDays, dueDate: dueDate, principal: principal, rate: rate,
      cyclesElapsed: cyclesElapsed, cyclesCharged: cyclesCharged,
      chargePending: cyclesElapsed > cyclesCharged,
      nextChargeDate: nextChargeDate, firstDefaultDate: firstDefaultDate,
      totalAccrued: _sumLoanDefaultInterest_(diData, loanId, installment || null),
      baseInterest: Math.round((parseFloat(baseInterest) || 0) * 100) / 100
    });
  }

  // One-time loans
  for (var i = 1; i < loansData.length; i++) {
    var row = loansData[i];
    if (row[11] === 'Paid' || row[11] === 'Voided') continue;
    if (row[17] === 'Monthly Split') continue; // handled per-installment below
    var due = _safeDate_(row[10]);
    var issued = _safeDate_(row[1]);
    if (!due || !issued || due >= today) continue;
    var cycleDays = Math.round((due.getTime() - issued.getTime()) / 86400000);
    var rate = parseFloat(row[5]) || 0;
    var principal0 = parseFloat(row[4]) || 0;
    var totalRepayable = parseFloat(row[7]) || 0;
    var balance = parseFloat(row[9]) || 0;
    // Pro-rata: repayments here aren't split into principal vs interest, so
    // principal outstanding shrinks in the same proportion as balance.
    var principalNow = totalRepayable > 0 ? principal0 * (balance / totalRepayable) : 0;
    var mi = _getLoanContactInfo_(row[2]);
    add(row[0], row[2], mi ? mi.name : row[3], null, cycleDays, due, principalNow, rate, parseFloat(row[6]) || 0);
  }

  // Monthly Split installments -- grouped by loan, in installment order, so
  // each installment's "previous due date" (or the loan's issue date, for
  // installment #1) is known.
  var byLoan = {};
  for (var m = 1; m < mspData.length; m++) {
    var mrow = mspData[m];
    if (mrow[11] === 'Voided') continue;
    (byLoan[mrow[1]] = byLoan[mrow[1]] || []).push(mrow);
  }
  var loanById = {};
  for (var li = 1; li < loansData.length; li++) loanById[loansData[li][0]] = loansData[li];

  for (var loanKey in byLoan) {
    var loanRow = loanById[loanKey];
    if (!loanRow || loanRow[11] === 'Voided') continue;
    var issuedDate = _safeDate_(loanRow[1]);
    var rate2 = parseFloat(loanRow[5]) || 0;
    var mi2 = _getLoanContactInfo_(loanRow[2]);
    var installments = byLoan[loanKey].slice().sort(function(a, b) { return (parseInt(a[3], 10) || 0) - (parseInt(b[3], 10) || 0); });
    var prevDue = issuedDate;
    for (var k = 0; k < installments.length; k++) {
      var inst = installments[k];
      var instDue = _safeDate_(inst[6]);
      if (!instDue) continue;
      var cycleDays2 = prevDue ? Math.round((instDue.getTime() - prevDue.getTime()) / 86400000) : 0;
      prevDue = instDue; // next installment's "previous due date", regardless of this one's status
      if (inst[11] === 'Paid' || instDue >= today) continue;
      add(loanKey, loanRow[2], mi2 ? mi2.name : loanRow[3], inst[3], cycleDays2, instDue, parseFloat(inst[8]) || 0, rate2, parseFloat(inst[7]) || 0);
    }
  }

  return out;
}

function _applyLoanDefaultInterestUnlocked_(adminNameForLog, dryRun, sendSms) {
  try {
    var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
    var loansSheet = _getSheet_('LOANS');
    var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
    var today = new Date(); today.setHours(0, 0, 0, 0);
    var loansData = loansSheet.getDataRange().getValues();
    var mspData = mspSheet.getDataRange().getValues();
    var diData = diSheet.getDataRange().getValues();
    var targets = _collectDefaultInterestTargets_(loansData, mspData, diData, today);

    var newRows = [];              // rows to append to LOAN_DEFAULT_INTEREST
    var perLoanNewTotal = {};      // loanId -> sum of new charges this run
    var perLoanInfo = {};          // loanId -> { memberId, memberName }
    var truncated = false;
    var startedAt = Date.now();
    function overBudget() { return Date.now() - startedAt > LOAN_DEFAULT_INTEREST_TIME_BUDGET_MS; }

    for (var t = 0; t < targets.length; t++) {
      if (overBudget()) { truncated = true; break; }
      var tg = targets[t];
      if (!tg.chargePending) continue;
      for (var c = tg.cyclesCharged + 1; c <= tg.cyclesElapsed; c++) {
        var amount = Math.round(tg.principal * (tg.rate / 100) * 100) / 100;
        // This cycle's OWN calendar date -- dueDate + c cycles -- not the date
        // the job happens to run. A loan caught up on 3 missed cycles in one
        // run still gets 3 different, correctly-dated rows, starting from its
        // first default (dueDate + 1 cycle) and stepping forward from there.
        var cycleDate = new Date(tg.dueDate.getTime() + c * tg.cycleDays * 86400000);
        var cycleDateStr = Utilities.formatDate(cycleDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        newRows.push([
          '', cycleDateStr, tg.loanId, tg.memberId, tg.memberName, tg.installment || '', c,
          Math.round(tg.principal * 100) / 100, tg.rate, amount, 'Unpaid',
          'Cycle ' + c + ' (' + tg.cycleDays + '-day cycle) on ' + (tg.installment ? ('installment ' + tg.installment) : 'loan') + ' ' + tg.loanId
        ]);
        perLoanNewTotal[tg.loanId] = Math.round(((perLoanNewTotal[tg.loanId] || 0) + amount) * 100) / 100;
        perLoanInfo[tg.loanId] = { memberId: tg.memberId, memberName: tg.memberName };
      }
      // Bring this target's own cyclesCharged/nextChargeDate up to date for
      // the advance-reminder pass below -- otherwise it would still be
      // pointing at the cycle that was JUST charged (already in the past),
      // and the member would never get warned about the one after it.
      if (tg.cyclesElapsed > tg.cyclesCharged) {
        tg.cyclesCharged = tg.cyclesElapsed;
        tg.chargePending = false;
        tg.nextChargeDate = new Date(tg.dueDate.getTime() + (tg.cyclesCharged + 1) * tg.cycleDays * 86400000);
      }
    }

    if (!dryRun && newRows.length) {
      // Charge IDs assigned right before writing, so a truncated run never
      // burns IDs it didn't use.
      var startNum = _autoId_('LOAN_DEFAULT_INTEREST', 'DI-', 1);
      var startSeq = parseInt(String(startNum).replace(/\D/g, ''), 10) || 1;
      for (var r = 0; r < newRows.length; r++) {
        newRows[r][0] = 'DI-' + String(startSeq + r).padStart(4, '0');
      }
      diSheet.getRange(diSheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    }

    // The scheduled run (sendSms) texts the borrower once when a new charge is
    // posted, members and non-members alike. Manual runs never send SMS.
    var noticesSent = 0;
    if (!dryRun) {
      if (newRows.length) {
        _logAction_('LOAN_DEFAULT_INTEREST_APPLIED', newRows.length + ' charge(s) applied across ' + Object.keys(perLoanNewTotal).length + ' loan(s)' +
          (truncated ? ' (run stopped early at the time limit — re-run to continue)' : ''), adminNameForLog);
        _invalidateDashboardCache_();
        if (sendSms) {
          try { noticesSent = _sendDefaultInterestChargeNotices_(perLoanNewTotal, perLoanInfo, targets, adminNameForLog); }
          catch (eN) { Logger.log('Default interest charge notices failed: ' + eN.message); }
        }
      }
    }

    // Advance warnings (7-day / 3-day before the NEXT charge on anyone still
    // overdue) -- the same "warn ahead of the event" pattern as the loan
    // reminders sent when a loan is issued, just aimed at each loan/
    // installment's next default-interest cycle instead of its due date.
    var reminderResult = { sent: 0 };
    if (!dryRun && sendSms) {
      reminderResult = _sendDefaultInterestAdvanceReminders_(targets, today, adminNameForLog);
    }

    return {
      success: true, dryRun: !!dryRun, charged: newRows.length,
      loans: Object.keys(perLoanNewTotal).length, truncated: truncated,
      remindersSent: reminderResult.sent, noticesSent: noticesSent,
      preview: dryRun ? newRows.map(function(r) { return { loanId: r[2], installment: r[5], cycle: r[6], principalBase: r[7], rate: r[8], amount: r[9] }; }) : undefined
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// One text per loan when new default interest has just been posted: what was
// added, the total now outstanding and when the next charge lands. Works for
// members and non-members (non-members are looked up in NON_MEMBERS). A loan
// with no usable phone number shows up in the Failed list instead of being
// skipped silently.
function _sendDefaultInterestChargeNotices_(perLoanNew, perLoanInfo, targets, adminNameForLog) {
  var tz = Session.getScriptTimeZone();
  var loanById = {};
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, ix) { if (ix) loanById[r[0]] = r; });
  var penData = _getSheet_('PENALTIES').getDataRange().getValues();
  var diAll = _getSheet_('LOAN_DEFAULT_INTEREST').getDataRange().getValues();
  var sent = 0;
  Object.keys(perLoanNew).forEach(function(loanId) {
    var info = perLoanInfo[loanId] || {};
    var mi = _getLoanContactInfo_(info.memberId);
    if (!mi || !mi.phone) {
      _recordSmsFailure_('Default Interest Notice', mi ? mi.phone : '', info.memberId, 'No phone number on file for ' + (info.memberName || info.memberId));
      return;
    }
    var lr = loanById[loanId] || [];
    var balance = parseFloat(lr[9]) || 0;
    var penalty = _unpaidPenaltyFor_(penData, loanId);
    var accrued = _sumLoanDefaultInterest_(diAll, loanId, null);
    var totalDue = Math.round((balance + penalty + accrued) * 100) / 100;
    var next = null, rate = 0;
    targets.forEach(function(tg) {
      if (tg.loanId !== loanId) return;
      rate = tg.rate;
      if (!next || tg.nextChargeDate < next) next = tg.nextChargeDate;
    });
    var first = String(mi.name || '').split(' ')[0] || 'there';
    var msg = sms_defaultInterestNotice_({first: first, loanId: loanId, added: perLoanNew[loanId], rate: rate, accrued: accrued, totalDue: totalDue, balance: balance, penalty: penalty, next: next, tz: tz});
    try {
      var res = _sendSms_(mi.phone, msg, 'Default Interest Notice', info.memberId, adminNameForLog);
      if (res && res.success) sent++;
    } catch (e) { Logger.log('Default interest notice failed for ' + info.memberId + ': ' + e.message); }
  });
  return sent;
}

// Warns a defaulter 7 days and 3 days before their NEXT default-interest
// charge lands (including before the very first one) -- mirroring
// runDailyLoanReminders()'s 7-day/3-day-before-due pattern in Triggers.gs,
// just aimed at the next cycle boundary instead of the due date. Idempotent
// via DEFAULT_INTEREST_REMINDER_LOG, keyed to the SPECIFIC cycle being
// warned about, so once that cycle posts (or the member repays and it's no
// longer a target), the next cycle gets its own fresh pair of warnings.
// addDefaultInterestReminderLogSheet() in Migration.gs must be run once first.
function _sendDefaultInterestAdvanceReminders_(targets, today, adminNameForLog) {
  var logSheet = _getSheet_('DEFAULT_INTEREST_REMINDER_LOG');
  var logData = logSheet.getDataRange().getValues();
  var sent = {}; // "loanId|installment|targetCycle|kind" -> true
  for (var i = 1; i < logData.length; i++) {
    sent[String(logData[i][0]) + '|' + String(logData[i][1] || '') + '|' + String(logData[i][2]) + '|' + String(logData[i][3])] = true;
  }

  var toAppend = [];
  var count = 0;
  var tz = Session.getScriptTimeZone();
  var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  // Loan balance/repaid come from LOANS; the one-time overdue penalty from PENALTIES.
  var loanById = {};
  _getSheet_('LOANS').getDataRange().getValues().forEach(function(r, ix) { if (ix) loanById[r[0]] = r; });
  var penData = _getSheet_('PENALTIES').getDataRange().getValues();
  var diAll = _getSheet_('LOAN_DEFAULT_INTEREST').getDataRange().getValues();
  function unpaidPenalty(loanId) { return _unpaidPenaltyFor_(penData, loanId); }

  targets.forEach(function(tg) {
    var mi = _getLoanContactInfo_(tg.memberId);
    if (!mi || !mi.phone) return;
    var lr = loanById[tg.loanId] || [];
    var balance = parseFloat(lr[9]) || 0;
    var penalty = unpaidPenalty(tg.loanId);
    var accrued = _sumLoanDefaultInterest_(diAll, tg.loanId, null); // whole loan, not just this installment
    var totalDue = Math.round((balance + penalty + accrued) * 100) / 100;
    var figures = ' Default interest accrued so far: GHS ' + accrued.toFixed(2) + '. Total outstanding: GHS ' + totalDue.toFixed(2) +
      ' (loan balance GHS ' + balance.toFixed(2) + ' + penalty GHS ' + penalty.toFixed(2) + ' + default interest GHS ' + accrued.toFixed(2) + ').';
    var targetCycle = tg.cyclesCharged + 1; // the specific upcoming cycle these warnings are about
    var key = tg.loanId + '|' + String(tg.installment || '') + '|' + targetCycle;
    var sevenDate = new Date(tg.nextChargeDate.getTime() - 7 * 86400000);
    var threeDate = new Date(tg.nextChargeDate.getTime() - 3 * 86400000);
    var nextChargeStr = Utilities.formatDate(tg.nextChargeDate, tz, 'dd MMM yyyy');
    var who = tg.installment ? ('installment ' + tg.installment + ' of loan ' + tg.loanId) : ('loan ' + tg.loanId);
    var first = mi.name.split(' ')[0] || 'Member';

    // >= rather than === , same as the loan-issuance reminders: a skipped
    // day self-heals on the next run instead of silently losing the warning.
    if (!sent[key + '|seven'] && today.getTime() >= sevenDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) {
      var msg7 = sms_defaultInterestReminder7_({first: first, who: who, tg: tg, nextChargeStr: nextChargeStr, figures: figures});
      try {
        var r7 = _sendSms_(mi.phone, msg7, 'Default Interest Reminder (7-day)', tg.memberId, adminNameForLog);
        // Only log it as sent when it really went; a failed text is retried on the next run.
        if (r7 && r7.success) { toAppend.push([tg.loanId, tg.installment || '', targetCycle, 'seven', nowStr]); count++; }
      } catch (e) { Logger.log('Default interest 7-day reminder failed for ' + tg.memberId + ': ' + e.message); }
    }
    if (!sent[key + '|three'] && today.getTime() >= threeDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) {
      var msg3 = sms_defaultInterestReminder3_({first: first, who: who, tg: tg, nextChargeStr: nextChargeStr, figures: figures});
      try {
        var r3 = _sendSms_(mi.phone, msg3, 'Default Interest Reminder (3-day)', tg.memberId, adminNameForLog);
        if (r3 && r3.success) { toAppend.push([tg.loanId, tg.installment || '', targetCycle, 'three', nowStr]); count++; }
      } catch (e) { Logger.log('Default interest 3-day reminder failed for ' + tg.memberId + ': ' + e.message); }
    }
  });

  if (toAppend.length) {
    logSheet.getRange(logSheet.getLastRow() + 1, 1, toAppend.length, 5).setValues(toAppend);
  }
  return { sent: count };
}

// Dry run for the advance reminders alone -- logs who would be warned
// without sending anything or writing to the log.
function previewDefaultInterestReminders() {
  _assertPrivilegedContext_('previewDefaultInterestReminders');
  var loansSheet = _getSheet_('LOANS');
  var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
  var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
  var logSheet = _getSheet_('DEFAULT_INTEREST_REMINDER_LOG');
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var targets = _collectDefaultInterestTargets_(loansSheet.getDataRange().getValues(), mspSheet.getDataRange().getValues(), diSheet.getDataRange().getValues(), today);
  var logData = logSheet.getDataRange().getValues();
  var sent = {};
  for (var i = 1; i < logData.length; i++) {
    sent[String(logData[i][0]) + '|' + String(logData[i][1] || '') + '|' + String(logData[i][2]) + '|' + String(logData[i][3])] = true;
  }
  var would = [];
  targets.forEach(function(tg) {
    var targetCycle = tg.cyclesCharged + 1;
    var key = tg.loanId + '|' + String(tg.installment || '') + '|' + targetCycle;
    var sevenDate = new Date(tg.nextChargeDate.getTime() - 7 * 86400000);
    var threeDate = new Date(tg.nextChargeDate.getTime() - 3 * 86400000);
    if (!sent[key + '|seven'] && today.getTime() >= sevenDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) would.push(tg.loanId + ' (installment ' + (tg.installment || '-') + ') — 7-day warning, next charge ' + _fmtDate_(tg.nextChargeDate));
    if (!sent[key + '|three'] && today.getTime() >= threeDate.getTime() && today.getTime() < tg.nextChargeDate.getTime()) would.push(tg.loanId + ' (installment ' + (tg.installment || '-') + ') — 3-day warning, next charge ' + _fmtDate_(tg.nextChargeDate));
  });
  Logger.log(would.length ? would.join('\n') : 'No advance reminders due today.');
  return would;
}

// ── Attention report: who needs chasing ─────────────────────────────────────
// One call feeding the admin "Attention" tab:
//   - overdue: every overdue loan with the same total the escalation SMS uses
//     (balance + unpaid penalty + unpaid default interest, including cycles
//     that have fallen due but are not posted yet) and the next interest date.
//   - inactive: active members with no contribution for 60+ days.
//   - profiles: how many active members have completed their profile.
function getAttentionReport(sessionToken) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var today = new Date(); today.setHours(0, 0, 0, 0);
    var tz = Session.getScriptTimeZone();
    var loansData = _getSheet_('LOANS').getDataRange().getValues();
    var penData = _getSheet_('PENALTIES').getDataRange().getValues();
    function optSheet(n) { try { return _getSheet_(n); } catch (e) { return null; } } // optional sheets: missing = treat as empty
    var diSheet = optSheet('LOAN_DEFAULT_INTEREST');
    var mspSheet = optSheet('MONTHLY_SPLIT_PAYMENTS');
    var diData = diSheet ? diSheet.getDataRange().getValues() : [['h']];
    var targets = [];
    var mspData = mspSheet ? mspSheet.getDataRange().getValues() : [['h']];
    try { if (diSheet && mspSheet) targets = _collectDefaultInterestTargets_(loansData, mspData, diData, today); } catch (e0) { targets = []; }

    // Monthly Split loans: the LOANS due date is the LAST installment, so a
    // missed installment never made the loan look overdue. Collect every
    // unpaid installment that has already fallen due, per loan.
    var splitOverdue = {};
    for (var mi0 = 1; mi0 < mspData.length; mi0++) {
      var mr0 = mspData[mi0];
      if (!mr0[1] || mr0[11] === 'Paid' || mr0[11] === 'Voided') continue;
      var idue = _safeDate_(mr0[6]); if (!idue) continue;
      idue.setHours(0, 0, 0, 0);
      if (idue >= today) continue;
      (splitOverdue[mr0[1]] = splitOverdue[mr0[1]] || []).push({ n: parseInt(mr0[3], 10) || 0, due: idue, amount: parseFloat(mr0[9]) || 0 });
    }
    function incurredAll(loanId, inst) {
      var t = 0;
      for (var q = 1; q < diData.length; q++) {
        if (String(diData[q][2]) !== String(loanId) || diData[q][10] === 'Voided') continue;
        if (inst != null && String(diData[q][5]) !== String(inst)) continue;
        t += parseFloat(diData[q][9]) || 0;
      }
      return t;
    }

    function unpaidPenalty(loanId) { return _unpaidPenaltyFor_(penData, loanId); }

    var overdue = [];
    for (var i = 1; i < loansData.length; i++) {
      var row = loansData[i];
      if (row[11] === 'Paid' || row[11] === 'Voided') continue;
      var loanId = row[0];
      var isSplit = row[17] === 'Monthly Split' || !!splitOverdue[loanId];
      var due, dueNow = 0, instList = [];
      if (isSplit) {
        var od = (splitOverdue[loanId] || []).slice().sort(function(a, b) { return a.n - b.n; });
        if (!od.length) continue;
        due = od[0].due;
        od.forEach(function(x) { dueNow += x.amount; });
        instList = od;
      } else {
        due = _safeDate_(row[10]);
        if (!due) continue;
        due.setHours(0, 0, 0, 0);
        if (due >= today) continue;
      }
      var balance = parseFloat(row[9]) || 0;
      if (balance <= 0) continue;
      var interest = _sumLoanDefaultInterest_(diData, loanId, null);
      var pendingInterest = 0;
      var nextDate = null, nextAmt = 0, byInst = {};
      for (var t = 0; t < targets.length; t++) {
        var tg = targets[t];
        if (String(tg.loanId) !== String(loanId)) continue;
        var pending = Math.max(0, tg.cyclesElapsed - tg.cyclesCharged);
        var chargeEach = Math.round(tg.principal * (tg.rate / 100) * 100) / 100;
        interest += pending * chargeEach;
        pendingInterest += pending * chargeEach;
        if (tg.installment) byInst[tg.installment] = { cycles: tg.cyclesCharged + pending, interest: Math.round((incurredAll(loanId, tg.installment) + pending * chargeEach) * 100) / 100 };
        var nd = new Date(tg.dueDate.getTime() + (Math.max(tg.cyclesElapsed, tg.cyclesCharged) + 1) * tg.cycleDays * 86400000);
        if (!nextDate || nd < nextDate) { nextDate = nd; nextAmt = chargeEach; }
      }
      interest = Math.round(interest * 100) / 100;
      var incurred = Math.round((incurredAll(loanId) + pendingInterest) * 100) / 100;
      var pen = unpaidPenalty(loanId);
      var mi = _getLoanContactInfo_(row[2]);
      var owedBase = isSplit ? dueNow : balance;
      overdue.push({
        loanId: loanId, memberId: row[2], memberName: mi ? mi.name : row[3], phone: mi ? mi.phone : '',
        isSplit: isSplit, balance: balance, dueNow: Math.round(dueNow * 100) / 100,
        installments: instList.map(function(x) {
          var bi = byInst[x.n] || { cycles: 0, interest: 0 };
          return { n: x.n, due: Utilities.formatDate(x.due, tz, 'dd MMM yyyy'), amount: x.amount, cycles: bi.cycles, interest: bi.interest };
        }),
        penalty: pen, interest: interest, interestIncurred: incurred,
        total: Math.round((owedBase + pen + interest) * 100) / 100,
        dueDate: Utilities.formatDate(due, tz, 'dd MMM yyyy'),
        daysOverdue: Math.round((today.getTime() - due.getTime()) / 86400000),
        nextInterestDate: nextDate ? Utilities.formatDate(nextDate, tz, 'dd MMM yyyy') : '',
        nextInterestAmount: nextAmt
      });
    }
    overdue.sort(function(a, b) { return b.total - a.total; });

    // Members + last contribution
    var memData = _getSheet_('MEMBERS').getDataRange().getValues();
    var conData = _getSheet_('CONTRIBUTIONS').getDataRange().getValues();
    var lastContribution = {};
    for (var c = 1; c < conData.length; c++) {
      if (conData[c][8] === true || conData[c][8] === 'TRUE') continue;
      var cd = _safeDate_(conData[c][1]);
      if (!cd) continue;
      var mid = String(conData[c][2]).trim();
      if (!lastContribution[mid] || cd > lastContribution[mid]) lastContribution[mid] = cd;
    }
    var inactive = [];
    var activeMembers = [];
    for (var m = 1; m < memData.length; m++) {
      var mr = memData[m];
      if (mr[8] !== 'Active') continue;
      var id = String(mr[0]).trim();
      activeMembers.push({ id: id, name: mr[1], email: mr[4] });
      var joined = _safeDate_(mr[5]);
      var last = lastContribution[id] || null;
      var ref = last || joined;
      if (!ref) continue;
      var days = Math.round((today.getTime() - ref.getTime()) / 86400000);
      if (days >= 60) {
        inactive.push({ memberId: id, memberName: mr[1], phone: mr[2],
          lastContribution: last ? Utilities.formatDate(last, tz, 'dd MMM yyyy') : 'Never',
          daysSince: days });
      }
    }
    inactive.sort(function(a, b) { return b.daysSince - a.daysSince; });

    // Profile completion (MEMBER_PROFILES; email lives in MEMBERS)
    var profSheet = optSheet('MEMBER_PROFILES');
    var profData = profSheet ? profSheet.getDataRange().getValues() : [['h']];
    var profById = {};
    for (var pr = 1; pr < profData.length; pr++) profById[String(profData[pr][0]).trim()] = profData[pr];
    var requiredIdx = [1, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]; // every field except Other Name(s) and Last Updated
    var incomplete = [], completeCount = 0;
    activeMembers.forEach(function(am) {
      var rowP = profById[am.id];
      var missing = 0;
      requiredIdx.forEach(function(ix) { if (!rowP || String(rowP[ix] == null ? '' : rowP[ix]).trim() === '') missing++; });
      if (!am.email || String(am.email).trim() === '') missing++;
      if (missing === 0) completeCount++; else incomplete.push({ memberId: am.id, memberName: am.name, missing: missing });
    });
    incomplete.sort(function(a, b) { return b.missing - a.missing; });

    return {
      success: true,
      overdue: overdue,
      overdueTotal: Math.round(overdue.reduce(function(s, o) { return s + o.total; }, 0) * 100) / 100,
      interestIncurredTotal: Math.round(overdue.reduce(function(s, o) { return s + o.interestIncurred; }, 0) * 100) / 100,
      inactive: inactive,
      profiles: { complete: completeCount, total: activeMembers.length, incomplete: incomplete }
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// Automated entry point for the daily trigger — no admin session to check.
function scheduledLoanDefaultInterestCheck(e) {
  _assertTriggerContext_(e, 'scheduledLoanDefaultInterestCheck');
  try {
    try { var dr = _runDueReminders_(false, 'System (Scheduled)'); Logger.log('Due-soon reminders sent: ' + dr.sent); } catch (eDr) { Logger.log('Due reminders failed: ' + eDr.message); }
    var result = _applyLoanDefaultInterestCore_('System (Scheduled)', false, true); // only the scheduled run sends SMS reminders
    if (result.success) {
      Logger.log('scheduledLoanDefaultInterestCheck: ' + result.charged + ' charge(s) applied across ' + result.loans + ' loan(s), ' + result.noticesSent + ' charge notice(s) and ' + result.remindersSent + ' advance reminder(s) sent.');
    } else {
      throw new Error(result.error || 'Unknown error from applyLoanDefaultInterest()');
    }
    return result;
  } catch (err) {
    try {
      if (typeof ADMIN_EMAIL !== 'undefined' && ADMIN_EMAIL) {
        GmailApp.sendEmail(ADMIN_EMAIL, 'StackUp Nest — Automatic default interest check failed',
          'The scheduled default-interest check failed with error:\n\n' + err.message +
            '\n\nPlease check the spreadsheet, or run "Apply Default Interest" manually ' +
            'from the Admin Dashboard as a fallback.',
          { name: 'StackUp Nest', from: 'stackupnest@gmail.com' }
        );
      }
    } catch (e2) {}
    Logger.log('scheduledLoanDefaultInterestCheck error: ' + err.message);
    return { success: false, error: err.message };
  }
}

// Run once from the editor. Installs a daily trigger for
// scheduledLoanDefaultInterestCheck(). Safe to re-run — clears existing first.
function setupLoanDefaultInterestTrigger(sessionToken) {
  _assertPrivilegedContext_('setupLoanDefaultInterestTrigger', sessionToken);
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'scheduledLoanDefaultInterestCheck') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('scheduledLoanDefaultInterestCheck')
    .timeBased()
    .everyDays(1)
    .atHour(6) // fires sometime between 6-7 AM in the script's timezone
    .create();
  Logger.log('Daily default-interest trigger installed — runs once per day around 6 AM. It applies any overdue charges and sends the 7-day/3-day advance warnings in the same run.');
  return 'Trigger installed.';
}

// For the new "Default Interest" tab — every charge, newest first, with the
// same optional filters as the other list endpoints.
// Recurring default interest is a separate ledger from a loan's own balance
// (recordRepayment never touches it), so settling it is its own explicit
// step -- mark every currently-unpaid charge on this loan as Paid once the
// member has actually settled it (in person, by MoMo, however).
function markLoanDefaultInterestPaid(sessionToken, loanId, method) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _withLock_(function() {
    try {
      var sheet = _getSheet_('LOAN_DEFAULT_INTEREST');
      var data = sheet.getDataRange().getValues();
      var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      var count = 0, settled = 0, how = String(method || '').trim() || 'not stated';
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][2]) !== String(loanId) || data[i][10] === 'Paid' || data[i][10] === 'Voided') continue;
        var amt = Math.round((parseFloat(data[i][9]) || 0) * 100) / 100;
        sheet.getRange(i + 1, 11, 1, 2).setValues([['Paid', (data[i][11] || '') + ' -- settled GHS ' + amt.toFixed(2) + ' (' + how + ') by ' + _admin.name + ' on ' + today]]);
        settled += amt; count++;
      }
      settled = Math.round(settled * 100) / 100;
      if (count) { _logAction_('LOAN_DEFAULT_INTEREST_SETTLED', count + ' charge(s) on loan ' + loanId + ' settled, GHS ' + settled.toFixed(2) + ' (' + how + ')', _admin.name); _invalidateDashboardCache_(); }
      return { success: true, updated: count, amount: settled };
    } catch (err) { return { success: false, error: err.message }; }
  });
}


// Single chronological ledger for the Default Interest tab: every posted
// charge (Unpaid/Paid) for a loan or installment, plus one trailing row
// projecting its next charge -- 'Pending' if a cycle has already elapsed
// and is just waiting for the next "Apply Default Interest" run, or
// 'Upcoming' if the next cycle boundary hasn't been reached yet. Rows are
// grouped by loan/installment (so a loan's own history reads top to bottom,
// first default to upcoming) and groups are ordered by loan ID.
// Replaces the old separate getLoanDefaulters + getLoanDefaultInterestCharges
// split, which showed the same underlying data as two disconnected tables.
function getLoanDefaultInterestLedger(sessionToken, filters) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    filters = filters || {};
    var loansSheet = _getSheet_('LOANS');
    var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
    var diSheet = _getSheet_('LOAN_DEFAULT_INTEREST');
    var diData = diSheet.getDataRange().getValues();
    var today = new Date(); today.setHours(0, 0, 0, 0);
    var targets = _collectDefaultInterestTargets_(loansSheet.getDataRange().getValues(), mspSheet.getDataRange().getValues(), diData, today);

    function passesFilters(row) {
      if (filters.memberId && String(row.memberId) !== String(filters.memberId)) return false;
      if (filters.loanId && String(row.loanId) !== String(filters.loanId)) return false;
      if (filters.date && row.date !== filters.date) return false;
      if (filters.status && row.status !== filters.status) return false;
      return true;
    }

    var out = [];
    for (var i = 1; i < diData.length; i++) {
      var r = diData[i];
      if (!r[0]) continue;
      var d = _safeDate_(r[1]);
      var row = {
        chargeId: r[0], date: d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
        loanId: r[2], memberId: r[3], memberName: r[4], installment: r[5] || '', cycle: parseInt(r[6], 10) || 0,
        principalBase: parseFloat(r[7]) || 0, rate: parseFloat(r[8]) || 0,
        amount: parseFloat(r[9]) || 0, status: r[10] || 'Unpaid', notes: r[11] || ''
      };
      if (passesFilters(row)) { row.date = _fmtDate_(d); out.push(row); }
    }

    targets.forEach(function(tg) {
      // The loan's own original interest (its first cycle, issue date to due
      // date) is where the interest trail starts, before any default cycle.
      if (tg.baseInterest > 0) {
        var baseRow = {
          chargeId: '', date: Utilities.formatDate(tg.dueDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
          loanId: tg.loanId, memberId: tg.memberId, memberName: tg.memberName, installment: tg.installment || '',
          cycle: 0, principalBase: Math.round(tg.principal * 100) / 100, rate: tg.rate,
          amount: tg.baseInterest, status: 'Unpaid', notes: 'Original loan interest', base: true
        };
        if (passesFilters(baseRow)) { baseRow.date = _fmtDate_(tg.dueDate); out.push(baseRow); }
      }
      var projected = {
        chargeId: '', date: Utilities.formatDate(tg.nextChargeDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        loanId: tg.loanId, memberId: tg.memberId, memberName: tg.memberName, installment: tg.installment || '',
        cycle: tg.cyclesCharged + 1, principalBase: Math.round(tg.principal * 100) / 100, rate: tg.rate,
        amount: Math.round(tg.principal * (tg.rate / 100) * 100) / 100,
        status: tg.chargePending ? 'Pending' : 'Upcoming', notes: '', projected: true
      };
      if (passesFilters(projected)) { projected.date = _fmtDate_(tg.nextChargeDate); out.push(projected); }
    });

    out.sort(function(a, b) {
      if (a.loanId !== b.loanId) return String(a.loanId).localeCompare(String(b.loanId));
      if (a.installment !== b.installment) return String(a.installment).localeCompare(String(b.installment));
      return a.cycle - b.cycle;
    });

    var totalAccrued = out.reduce(function(s, r) { return (!r.projected && !r.base && r.status === 'Unpaid') ? s + r.amount : s; }, 0);
    return { success: true, charges: out, totalAccrued: Math.round(totalAccrued * 100) / 100 };
  } catch (err) { return { success: false, error: err.message, charges: [], totalAccrued: 0 }; }
}
