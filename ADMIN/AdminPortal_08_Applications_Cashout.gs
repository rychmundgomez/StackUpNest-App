// AdminPortal (part 08): Member applications and year-end cashout.
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── Member Applications (onboarding) ─────────────────────────────────────────
// APPLICATIONS columns: A App ID, B Date Applied, C Full Name, D Phone,
// E WhatsApp, F Email, G Ghana Card No, H Status, I Reviewed By,
// J Review Date, K Notes, L DOB, M Gender, N Location, O Occupation,
// P Next of Kin Name, Q Next of Kin Phone, R How Did You Hear,
// S Contribution Type, T Contribution Amount, U Cashout Method,
// V Loan Interest, W Profile Photo URL, X Ghana Card Doc URL

function getMemberApplications(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {

    // getDisplayValues() returns strings, avoiding an Apps Script bug where
    // Date objects in getValues() fail to JSON-encode and return null.
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (!ss) return { success: false, error: 'Could not open spreadsheet.' };

    var sheet = ss.getSheetByName('APPLICATIONS');
    if (!sheet) return {
      success: true, applications: [],
      notice: 'APPLICATIONS sheet not found. Run Migration.gs addNewFeatureSheets() first.'
    };

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow <= 1) return { success: true, notice: '', applications: [] };

    // Read all data rows as display strings — no Date objects, no nulls
    var values = sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 26)).getDisplayValues();

    function sc(row, i) {
      if (i >= row.length) return '';
      var v = row[i];
      return (v === null || v === undefined) ? '' : String(v);
    }

    var apps = [];
    for (var i = 0; i < values.length; i++) {
      var r = values[i];
      apps.push({
        appId:           sc(r, 0),
        dateApplied:     sc(r, 1),
        name:            sc(r, 2),
        phone:           sc(r, 3),
        whatsapp:        sc(r, 4),
        email:           sc(r, 5),
        ghanaCard:       sc(r, 6),
        status:          sc(r, 7),
        reviewedBy:      sc(r, 8),
        reviewDate:      sc(r, 9),
        notes:           sc(r, 10),
        extra:           sc(r, 10),  // same column — Admin.html appDetail reads a.extra
        dob:             sc(r, 11),
        gender:          sc(r, 12),
        location:        sc(r, 13),
        occupation:      sc(r, 14),
        nokName:         sc(r, 15),
        nokPhone:        sc(r, 16),
        howHeard:        sc(r, 17),
        contribType:     sc(r, 18),
        contribAmount:   parseFloat(sc(r, 19)) || 0,
        cashoutMethod:   sc(r, 20),
        loanInterest:    sc(r, 21),
        profilePhotoUrl: sc(r, 22),
        ghanaCardDocUrl: sc(r, 23),
        referralCode:    sc(r, 25)
      });
    }
    apps.forEach(function(a) {
      var rf = a.referralCode ? _memberByReferralCode_(a.referralCode) : null;
      a.referredBy = rf ? rf.name + ' (' + rf.id + ')' : '';
    });

    apps.reverse(); // newest first

    return { success: true, notice: '', applications: apps };

  } catch (err) {
    Logger.log('getMemberApplications error: ' + String(err.message || err));
    return { success: false, error: String(err.message || err) };
  }
}

function reviewMemberApplication() { return _locked_(_reviewMemberApplication_unlocked_, arguments); }
function _reviewMemberApplication_unlocked_(sessionToken, appId, decision) {
  try {
    var _admin = _requirePermission_(sessionToken, 'MEMBERS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _ss_().getSheetByName('APPLICATIONS');
    if (!sheet) return {
      success: false,
      error: 'APPLICATIONS sheet not found. Run Migration.gs addNewFeatureSheets() first.'
    };
    var data      = sheet.getDataRange().getValues();
    var reviewDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

    for (var i = 1; i < data.length; i++) {
      if (data[i][0] !== appId) continue;
      if (data[i][7] !== 'Pending') {
        return { success: false, error: 'This application has already been ' + String(data[i][7]).toLowerCase() + '.' };
      }

      // Read all fields from the application row
      var name         = data[i][2];
      var phone        = data[i][3];
      var whatsapp     = data[i][4];
      var email        = data[i][5];
      var ghanaCard    = data[i][6]  || '';
      var contribType  = _safeCol_(data[i], 18);
      var contribAmount= parseFloat(_safeCol_(data[i], 19, 0)) || 0;
      var cashoutMethod= _safeCol_(data[i], 20);
      var profilePhoto = _safeCol_(data[i], 22);
      var ghanaCardDoc = _safeCol_(data[i], 23);
      var referralCode = String(_safeCol_(data[i], 25) || '').trim();

      if (decision === 'Approved') {
        // Monthly target: derive from contribution type and amount.
        // MEMBERS stays lean — extended fields stay in APPLICATIONS.
        var monthlyTarget = contribType === 'Weekly'
          ? contribAmount * 4
          : contribAmount;

        // _addMemberCore(), not addMember() — already inside a verified
        // session, so it skips a second token check.
        var addResult = _addMemberCore_({
          name:            name,
          phone:           phone,
          whatsapp:        whatsapp,
          email:           email,
          status:          'Active',
          ghanaCard:       ghanaCard,
          monthlyTarget:   monthlyTarget,
          photoUrl:        profilePhoto,
          ghanaCardDocUrl: ghanaCardDoc,
          contribType:     contribType,
          contribAmount:   contribAmount,
          cashoutMethod:   cashoutMethod
        }, adminName);

        if (!addResult.success) {
          return { success: false, error: 'Could not create member account: ' + addResult.error };
        }

        sheet.getRange(i + 1, 8).setValue('Approved');
        sheet.getRange(i + 1, 9).setValue(adminName);
        sheet.getRange(i + 1, 10).setValue(reviewDate);
        sheet.getRange(i + 1, 11).setValue('Created as ' + addResult.memberId);
        _logAction_('MEMBER_APP_APPROVED', appId + ' — ' + name + ' ' + addResult.memberId, adminName);
        var referredBy = '';
        if (referralCode) {
          try { var rf = _awardReferralPoint_(appId, name, referralCode, adminName, phone, addResult.memberId, [whatsapp, _safeCol_(data[i], 16)]); if (rf) referredBy = rf.name; }
          catch (re) { Logger.log('Referral award error: ' + re.message); }
        }
        return { success: true, memberId: addResult.memberId, referredBy: referredBy };
      }

      // Rejected
      sheet.getRange(i + 1, 8).setValue('Rejected');
      sheet.getRange(i + 1, 9).setValue(adminName);
      sheet.getRange(i + 1, 10).setValue(reviewDate);
      if (email) {
        try {
          sendMemberApplicationDecisionEmail_({
            email: email, name: name, appId: appId,
            status: 'Rejected', reviewDate: _fmtDate_(reviewDate)
          });
        } catch (e) { _logEmailFailure_('Member Application Decision', email, appId, e.message); }
      }
      if (phone) {
        _sendSms_(phone, sms_applicationRejected_({appId: appId, name: name, reviewDate: reviewDate}), 'Membership Application: Rejected', null, adminName, name);
      }
      _logAction_('MEMBER_APP_REJECTED', appId + ' — ' + name, adminName);
      _invalidateDashboardCache_();
      return { success: true };
    }
    return { success: false, error: 'Application not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Year-End Cashout ─────────────────────────────────────────────────────────

function previewYearEndCashout(sessionToken, year) {
  // Exposes every member's full financial position and payout figure.
  var _admin = _requirePermission_(sessionToken, 'CASHOUTS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CASHOUTS') };
  if (!_admin) return { success: false, sessionExpired: true };
  return _previewYearEndCashoutData_(year);
}

function _previewYearEndCashoutData_(year) {
  try {
    year = parseInt(year) || new Date().getFullYear();
    var members   = _getSheet_('MEMBERS').getDataRange().getValues().slice(1);
    var contribs  = _getSheet_('CONTRIBUTIONS').getDataRange().getValues().slice(1)
      .filter(function(r){ return r[8] !== true && r[8] !== 'TRUE'; });
    var penalties = _getSheet_('PENALTIES').getDataRange().getValues().slice(1)
      .filter(function(r){ return r[6] !== 'Voided'; });

    // Was a nested filter per member (O(members x contributions)); now two
    // single passes build lookup maps first.
    var contribByMember = {};
    contribs.forEach(function(c) {
      var d = _safeDate_(c[1]);
      if (!d || d.getFullYear() !== year) return;
      var k = String(c[2]).trim();
      contribByMember[k] = (contribByMember[k] || 0) + (parseFloat(c[4]) || 0);
    });
    var penaltyByMember = {};
    penalties.forEach(function(p) {
      if (p[6] !== 'Unpaid') return;
      var k = String(p[2]).trim();
      penaltyByMember[k] = (penaltyByMember[k] || 0) + (parseFloat(p[5]) || 0);
    });
    // Loan deduction from the loans themselves (MEMBERS column H is a running
    // total that can drift), plus unpaid default interest, which the cashout
    // previously ignored.
    var loanByMember = {}, diByMember = {};
    _getSheet_('LOANS').getDataRange().getValues().slice(1).forEach(function(l) {
      var st = String(l[11] || '');
      if (st !== 'Active' && st !== 'Partial' && st !== 'Overdue') return;
      var k = String(l[2]).trim();
      loanByMember[k] = (loanByMember[k] || 0) + (parseFloat(l[9]) || 0);
    });
    _optSheetData_('LOAN_DEFAULT_INTEREST').forEach(function(d, i) {
      if (!i || !d[0] || d[10] === 'Paid' || d[10] === 'Voided') return;
      var k = String(d[3]).trim();
      diByMember[k] = (diByMember[k] || 0) + (parseFloat(d[9]) || 0);
    });

    // Members receive their Projected Earnings together with their savings
    // at cashout, so it's folded into netPayout below - same model as the
    // Projected Earnings Liability report (_peModelAdmin): half of total
    // revenue, shared by each member's savings relative to everyone's.
    var peModel = _peModelAdmin_(_ss_(), year);

    var preview = members
      .filter(function(m){ return m[8]==='Active'; })
      .map(function(m) {
        var memberId = m[0];
        var mKey = String(memberId).trim();
        var yearContrib     = Math.round((contribByMember[mKey] || 0) * 100) / 100;
        var loanBalance     = Math.round((loanByMember[mKey] || 0) * 100) / 100;
        var unpaidPenalties = Math.round((penaltyByMember[mKey] || 0) * 100) / 100;
        var unpaidDefaultInterest = Math.round((diByMember[mKey] || 0) * 100) / 100;
        var projectedEarnings = _peEarningFor_(peModel, mKey);
        var netPayout = Math.round((yearContrib - loanBalance - unpaidPenalties - unpaidDefaultInterest + projectedEarnings) * 100) / 100;
        return { memberId:memberId, name:m[1], yearContrib:yearContrib,
          loanBalance:loanBalance, unpaidPenalties:unpaidPenalties, unpaidDefaultInterest:unpaidDefaultInterest,
          projectedEarnings:projectedEarnings, netPayout:netPayout };
      });

    preview.sort(function(a,b){ return a.name.localeCompare(b.name); });
    var totalPool   = preview.reduce(function(s,p){ return s+p.yearContrib; }, 0);
    var totalPayout = preview.reduce(function(s,p){ return s+Math.max(0,p.netPayout); }, 0);
    var totalProjectedEarnings = preview.reduce(function(s,p){ return s+p.projectedEarnings; }, 0);
    // Negative net payouts were silently floored to zero, so pool - payout never
    // reconciled and the shortfall was invisible. Report it explicitly.
    var deficitCarried = preview.reduce(function(s,p){ return s + Math.min(0, p.netPayout); }, 0);
    var membersInDeficit = preview.filter(function(p){ return p.netPayout < 0; }).length;

    return { success:true, year:year, preview:preview,
      totalPool: Math.round(totalPool * 100) / 100,
      totalPayout: Math.round(totalPayout * 100) / 100,
      totalProjectedEarnings: Math.round(totalProjectedEarnings * 100) / 100,
      deficitCarried: Math.round(Math.abs(deficitCarried) * 100) / 100,
      membersInDeficit: membersInDeficit };
  } catch (err) { return { success: false, error: err.message }; }
}

function executeYearEndCashout(sessionToken, year, notes) {
  try {
    var _admin = _requirePermission_(sessionToken, 'CASHOUTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CASHOUTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    year = parseInt(year) || new Date().getFullYear();
    // This is the highest-stakes operation in the product, and it used to run
    // with no lock and no resume path:
    //   * the "already done for this year" check happened OUTSIDE any lock, so a
    //     double-click or a retry could execute the whole payout twice, sending
    //     every member two payout notifications;
    //   * per member it did _autoId() (a full CASHOUTS read), _getMemberEmail()
    //     and _getMemberPhone() (two full MEMBERS reads), an email send and an
    //     SMS send - which reliably blows Apps Script's 6-minute ceiling on a
    //     real roster. When it timed out mid-run, some members were recorded and
    //     notified, and re-running was then blocked outright.
    // Now: locked, ledger writes batched and committed BEFORE any notification,
    // per-member resumable, and it reports partial progress instead of stalling.
    var CASHOUT_TIME_BUDGET_MS = 240000; // stop cleanly at 4 min, well inside the 6 min limit
    var startedAt = Date.now();

    return _withLock_(function() {
      var cashoutSheet = _getSheet_('CASHOUTS');
      var existing     = cashoutSheet.getDataRange().getValues();

      // Which members already have a row for this year (resume support).
      var doneForYear = {};
      var anyForYear  = false;
      for (var e = 1; e < existing.length; e++) {
        if (parseInt(existing[e][2], 10) === year) {
          doneForYear[String(existing[e][3]).trim()] = String(existing[e][9] || 'Pending');
          anyForYear = true;
        }
      }

      var preview = _previewYearEndCashoutData_(year);
      if (!preview.success) return preview;

      var pending = preview.preview.filter(function(p) {
        return !Object.prototype.hasOwnProperty.call(doneForYear, String(p.memberId).trim());
      });

      if (anyForYear && !pending.length) {
        return { success:false, error:'A cashout for '+year+' has already been fully recorded for all '+
          Object.keys(doneForYear).length+' members.' };
      }

      var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(),'yyyy-MM-dd');
      var idBase = parseInt(String(_autoId_('CASHOUTS','CO-',1)).substring(3), 10) || 1;

      // 1. Commit every ledger row in ONE batched write first, so a later
      //    notification failure or timeout can never leave the ledger partial.
      var rows = pending.map(function(p, k) {
        return [ 'CO-' + String(idBase + k).padStart(3, '0'), date, year, p.memberId, p.name,
                 p.yearContrib, p.loanBalance, p.unpaidPenalties, p.netPayout, 'Pending', notes||'', p.projectedEarnings,
                 p.unpaidDefaultInterest ];
      });
      if (rows.length) {
        cashoutSheet.getRange(cashoutSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      }

      // 2. Notify, tracking how far we got. Ledger is already safe.
      var notified = 0, notifyFailed = 0, timedOut = false;
      for (var i = 0; i < pending.length; i++) {
        if (Date.now() - startedAt > CASHOUT_TIME_BUDGET_MS) { timedOut = true; break; }
        var p = pending[i];
        try {
          var cEmail = _getMemberEmail_(p.memberId); // O(1) against the cached member index
          if (cEmail) {
            try {
              sendCashoutNotificationEmail_({ email:cEmail, name:p.name, memberId:p.memberId, year:year,
                yearContrib:p.yearContrib, loanBalance:p.loanBalance, unpaidPenalties:p.unpaidPenalties,
                projectedEarnings:p.projectedEarnings, unpaidDefaultInterest:p.unpaidDefaultInterest,
                netPayout:p.netPayout, distributed:false });
            } catch(e) { notifyFailed++; _logEmailFailure_('Cashout Notification', cEmail, p.memberId, e.message); }
          }
          var cPhone = _getMemberPhone_(p.memberId);
          if (cPhone) {
            _sendSms_(cPhone, sms_cashoutCalculated_({p: p, year: year}), year + ' Cashout Calculated', p.memberId, adminName);
          }
          notified++;
        } catch (e) {
          notifyFailed++;
          Logger.log('Cashout notification failed for ' + p.memberId + ': ' + e.message);
        }
      }

      _logAction_('YEAR_END_CASHOUT',
        year+' — '+pending.length+' members recorded'+
        (anyForYear ? ' (resumed run)' : '')+
        ', pool: GHS '+preview.totalPool.toFixed(2)+
        ', notified: '+notified+(notifyFailed?(', notify failures: '+notifyFailed):'')+
        (timedOut?' | NOTIFICATIONS INCOMPLETE (time budget reached)':''), adminName);
      _invalidateDashboardCache_();

      return { success:true, count:pending.length, resumed: anyForYear,
        notified: notified, notifyFailed: notifyFailed, timedOut: timedOut,
        totalPool:preview.totalPool, totalPayout:preview.totalPayout,
        deficitCarried: preview.deficitCarried,
        message: timedOut
          ? ('All '+pending.length+' cashout records were saved, but notifications stopped early to stay inside the execution limit. Re-run to notify the rest - already-recorded members are skipped.')
          : ('Recorded '+pending.length+' cashout records and notified '+notified+' members.') };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function getCashoutHistory(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('CASHOUTS').getDataRange().getValues();
    return {
      success: true,
      records: data.slice(1).map(function(r){
        return { cashoutId:r[0], date:_fmtDate_(r[1]), year:r[2], memberId:r[3],
          memberName:r[4], yearContrib:parseFloat(r[5])||0, loanBalance:parseFloat(r[6])||0,
          penalties:parseFloat(r[7])||0, netPayout:parseFloat(r[8])||0,
          status:r[9], notes:r[10], projectedEarnings:parseFloat(r[11])||0, defaultInterest:parseFloat(r[12])||0 };
      })
    };
  } catch (err) { return { success: false, error: err.message }; }
}

// Settles what a cashout deducted. The payout already took the member's loan,
// default interest and penalties out of their savings, so on distribution
// those items are marked paid: loans first (oldest first), then default
// interest, then penalties. Only the part actually covered by savings is
// settled; a shortfall stays owed. Anything the deduction can no longer
// find (the member paid it some other way after the preview) is added back
// to their payout. Returns { settled, refund, notes }.
function _settleCashoutOffsets_(row, cashoutId, year, adminName) {
  var memberId = String(row[3]).trim();
  var deducted = (parseFloat(row[6]) || 0) + (parseFloat(row[7]) || 0) + (parseFloat(row[12]) || 0);
  var shortfall = Math.max(0, -(parseFloat(row[8]) || 0));
  var budget = Math.round(Math.max(0, deducted - shortfall) * 100) / 100;
  var start = budget, notes = [];
  if (budget <= 0) return { settled: 0, refund: 0, notes: notes };
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var tag = 'Cashout offset ' + year + ' (' + cashoutId + ')';

  // 1. Loans, oldest first.
  var lSheet = _getSheet_('LOANS'), lData = lSheet.getDataRange().getValues();
  var open = [];
  for (var i = 1; i < lData.length; i++) {
    var st = String(lData[i][11] || '');
    if (String(lData[i][2]).trim() === memberId && (st === 'Active' || st === 'Partial' || st === 'Overdue') && (parseFloat(lData[i][9]) || 0) > 0) open.push(i);
  }
  open.sort(function(x, y) { return (_safeDate_(lData[x][1]) || 0) - (_safeDate_(lData[y][1]) || 0); });
  var repSheet = _getSheet_('REPAYMENTS');
  open.forEach(function(i) {
    if (budget <= 0) return;
    var bal = parseFloat(lData[i][9]) || 0, pay = Math.min(bal, budget);
    pay = Math.round(pay * 100) / 100;
    var repaid = Math.round(((parseFloat(lData[i][8]) || 0) + pay) * 100) / 100;
    var newBal = Math.max(0, Math.round(((parseFloat(lData[i][7]) || 0) - repaid) * 100) / 100);
    repSheet.appendRow([_autoId_('REPAYMENTS', 'REP-', 1), today, lData[i][0], memberId, row[4], pay, 'Cashout offset', tag, false, '']);
    lSheet.getRange(i + 1, 9, 1, 2).setValues([[repaid, newBal]]);
    lSheet.getRange(i + 1, 12).setValue(_loanStatusAfter_(lData[i][11], newBal, repaid));
    // Monthly Split loans: mark the installments the offset fully covers.
    if (String(lData[i][17] || '') === 'Monthly Split') {
      var msp = _ss_().getSheetByName('MONTHLY_SPLIT_PAYMENTS');
      if (msp) {
        var mRows = msp.getDataRange().getValues(), left = pay;
        for (var k = 1; k < mRows.length && left > 0; k++) {
          if (String(mRows[k][1]).trim() !== String(lData[i][0]).trim() || mRows[k][11] === 'Paid' || mRows[k][11] === 'Voided') continue;
          var due = parseFloat(mRows[k][9]) || 0;
          if (due <= left + 0.004) { msp.getRange(k + 1, 12, 1, 2).setValues([['Paid', today]]); left = Math.round((left - due) * 100) / 100; }
          else { notes.push('installment ' + mRows[k][3] + ' of ' + lData[i][0] + ' part-covered (GHS ' + left.toFixed(2) + ')'); left = 0; }
        }
      }
    }
    _adjustMemberBalance_(memberId, 'loanBalance', -pay, true);
    budget = Math.round((budget - pay) * 100) / 100;
    notes.push(lData[i][0] + ' GHS ' + pay.toFixed(2));
  });

  // 2. Default interest, then 3. penalties: each charge settled only if fully covered.
  var diS = _ss_().getSheetByName('LOAN_DEFAULT_INTEREST');
  if (diS && budget > 0) {
    var dD = diS.getDataRange().getValues();
    for (var d = 1; d < dD.length && budget > 0; d++) {
      if (String(dD[d][3]).trim() !== memberId || dD[d][10] === 'Paid' || dD[d][10] === 'Voided') continue;
      var amt = Math.round((parseFloat(dD[d][9]) || 0) * 100) / 100;
      if (amt > budget + 0.004) continue;
      diS.getRange(d + 1, 11, 1, 2).setValues([['Paid', (dD[d][11] || '') + ' -- settled GHS ' + amt.toFixed(2) + ' (' + tag + ') by ' + adminName + ' on ' + today]]);
      budget = Math.round((budget - amt) * 100) / 100;
      notes.push(dD[d][0] + ' GHS ' + amt.toFixed(2));
    }
  }
  var pS = _getSheet_('PENALTIES'), pD = pS.getDataRange().getValues();
  for (var q = 1; q < pD.length && budget > 0; q++) {
    if (String(pD[q][2]).trim() !== memberId || pD[q][6] !== 'Unpaid') continue;
    var pa = Math.round((parseFloat(pD[q][5]) || 0) * 100) / 100;
    if (pa > budget + 0.004) continue;
    pS.getRange(q + 1, 7).setValue('Paid');
    pS.getRange(q + 1, 8).setValue((pD[q][7] || '') + (pD[q][7] ? ' | ' : '') + tag);
    budget = Math.round((budget - pa) * 100) / 100;
    notes.push(pD[q][0] + ' GHS ' + pa.toFixed(2));
  }
  return { settled: Math.round((start - budget) * 100) / 100, refund: budget, notes: notes };
}

function markCashoutDistributed() { return _locked_(_markCashoutDistributed_unlocked_, arguments); }
function _markCashoutDistributed_unlocked_(sessionToken, year) {
  try {
    var _admin = _requirePermission_(sessionToken, 'CASHOUTS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CASHOUTS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _getSheet_('CASHOUTS'); var data = sheet.getDataRange().getValues();
    var count = 0;
    for (var i = 1; i < data.length; i++) {
      if (parseInt(data[i][2])===parseInt(year) && data[i][9]==='Pending') {
        // Settle the deducted loan, default interest and penalties first; any
        // deduction that no longer has anything to settle goes back to the member.
        var off = _settleCashoutOffsets_(data[i], data[i][0], year, adminName);
        if (off.refund > 0) {
          data[i][8] = Math.round((Math.max(0, parseFloat(data[i][8]) || 0) + off.refund) * 100) / 100;
          sheet.getRange(i+1,9).setValue(data[i][8]);
          sheet.getRange(i+1,11).setValue((data[i][10] ? data[i][10] + ' | ' : '') + 'GHS ' + off.refund.toFixed(2) + ' added back: already paid since the preview');
        }
        sheet.getRange(i+1,10).setValue('Distributed');
        if (off.settled > 0 || off.refund > 0) {
          _logAction_('CASHOUT_OFFSET', data[i][0] + ' ' + data[i][3] + ' settled GHS ' + off.settled.toFixed(2) +
            (off.refund > 0 ? ', added back GHS ' + off.refund.toFixed(2) : '') + (off.notes.length ? ' | ' + off.notes.join('; ') : ''), adminName);
        }
        count++;

        var cMemberId = data[i][3], cName = data[i][4];
        var cEmail = _getMemberEmail_(cMemberId);
        if (cEmail) {
          try {
            sendCashoutNotificationEmail_({ email:cEmail, name:cName, memberId:cMemberId, year:year,
              yearContrib:parseFloat(data[i][5])||0, loanBalance:parseFloat(data[i][6])||0,
              unpaidPenalties:parseFloat(data[i][7])||0, projectedEarnings:parseFloat(data[i][11])||0,
              unpaidDefaultInterest:parseFloat(data[i][12])||0,
              netPayout:parseFloat(data[i][8])||0, distributed:true });
          } catch(e) { _logEmailFailure_('Cashout Notification', cEmail, cMemberId, e.message); }
        }
        var cPhone = _getMemberPhone_(cMemberId);
        if (cPhone) {
          var payout = parseFloat(data[i][8]) || 0;
          _sendSms_(cPhone, sms_cashoutDistributed_({cName: cName, payout: payout, year: year}), year + ' Cashout Distributed', cMemberId, adminName);
        }
      }
    }
    _logAction_('CASHOUT_DISTRIBUTED', year+' — '+count+' records marked distributed', adminName);
    _invalidateMemberIndex_();
    _invalidateDashboardCache_();
    return { success: true, count: count };
  } catch (err) { return { success: false, error: err.message }; }
}
