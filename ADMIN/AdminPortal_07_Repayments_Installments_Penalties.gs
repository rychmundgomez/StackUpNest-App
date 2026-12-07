// AdminPortal (part 07): Repayments, non-member history, monthly split payments, penalties, loan applications.
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── Repayments ───────────────────────────────────────────────────────────────

function getMemberActiveLoans(sessionToken, memberId) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('LOANS').getDataRange().getValues();
    var result = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][2]===memberId &&
          (data[i][11]==='Active'||data[i][11]==='Partial'||data[i][11]==='Overdue')) {
        result.push({ loanId:data[i][0], balance:parseFloat(data[i][9])||0,
          dueDate:_fmtDate_(data[i][10]), status:data[i][11] });
      }
    }
    return { success: true, loans: result };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Non-member borrower history ──────────────────────────────────────────────
// One place per borrower: every loan they have taken (any status), how they
// repaid, default interest, penalties, agreements and texts sent.
function _nmBorrowerStats_(nmId, loans, repays, dis) {
  var st = { loans: 0, borrowed: 0, repaid: 0, outstanding: 0, active: 0, paid: 0, paidOnTime: 0, paidLate: 0, overdueNow: 0, defaultInterest: 0 };
  var lastRepay = {};
  repays.forEach(function(r) {
    if (r[8] === true || r[8] === 'TRUE') return;
    var d = new Date(r[1]).getTime(); if (isNaN(d)) return;
    if (!lastRepay[r[2]] || d > lastRepay[r[2]]) lastRepay[r[2]] = d;
  });
  var today = new Date(); today.setHours(0, 0, 0, 0);
  loans.forEach(function(l) {
    if (l[11] === 'Voided') return;
    st.loans++; st.borrowed += parseFloat(l[4]) || 0; st.repaid += parseFloat(l[8]) || 0;
    var bal = parseFloat(l[9]) || 0, due = new Date(l[10]);
    if (l[11] === 'Paid') {
      st.paid++;
      var lr = lastRepay[l[0]];
      if (lr && !isNaN(due.getTime())) { if (lr <= due.getTime() + 86400000 - 1) st.paidOnTime++; else st.paidLate++; }
    } else {
      st.active++; st.outstanding += bal;
      if (!isNaN(due.getTime()) && due < today && bal > 0) st.overdueNow++;
    }
  });
  dis.forEach(function(d) { if (String(d[10]) !== 'Voided') st.defaultInterest += parseFloat(d[9]) || 0; });
  ['borrowed', 'repaid', 'outstanding', 'defaultInterest'].forEach(function(k) { st[k] = Math.round(st[k] * 100) / 100; });
  return st;
}

function _nmReadSheetSafe_(name) { try { return _getSheet_(name).getDataRange().getValues(); } catch (e) { return [[]]; } }

// List of every non-member with headline numbers.
function getNonMemberBorrowers(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var nm = _nmReadSheetSafe_('NON_MEMBERS');
    var loans = _nmReadSheetSafe_('LOANS'), repays = _nmReadSheetSafe_('REPAYMENTS'), dis = _nmReadSheetSafe_('LOAN_DEFAULT_INTEREST');
    var out = [];
    for (var i = 1; i < nm.length; i++) {
      var id = String(nm[i][0] || ''); if (!id) continue;
      var myLoans = loans.filter(function(r, k) { return k && String(r[2]) === id; });
      var ids = {}; myLoans.forEach(function(r) { ids[r[0]] = true; });
      var st = _nmBorrowerStats_(id,
        myLoans,
        repays.filter(function(r, k) { return k && ids[r[2]]; }),
        dis.filter(function(r, k) { return k && String(r[3]) === id; }));
      out.push({ id: id, name: nm[i][1], phone: nm[i][2], guarantor: nm[i][3], status: nm[i][6] || '', stats: st });
    }
    out.sort(function(a, b) { return (b.stats.outstanding - a.stats.outstanding) || String(a.name).localeCompare(String(b.name)); });
    return { success: true, borrowers: out };
  } catch (err) { return { success: false, error: err.message }; }
}

function getNonMemberHistory(sessionToken, nmId) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    nmId = String(nmId || '').trim();
    if (nmId.indexOf('NM-') !== 0) return { success: false, error: 'Not a non-member ID.' };
    var nm = _nmReadSheetSafe_('NON_MEMBERS'), contact = null;
    for (var i = 1; i < nm.length; i++) {
      if (String(nm[i][0]) === nmId) { contact = { id: nmId, name: nm[i][1], phone: nm[i][2], guarantor: nm[i][3], added: _fmtDate_(nm[i][4]), status: nm[i][6] || '', notes: nm[i][7] || '' }; break; }
    }
    if (!contact) return { success: false, error: 'Non-member not found.' };
    var loansAll = _nmReadSheetSafe_('LOANS'), repAll = _nmReadSheetSafe_('REPAYMENTS'), disAll = _nmReadSheetSafe_('LOAN_DEFAULT_INTEREST'), penAll = _nmReadSheetSafe_('PENALTIES');
    var myLoans = loansAll.filter(function(r, k) { return k && String(r[2]) === nmId; });
    var ids = {}; myLoans.forEach(function(r) { ids[r[0]] = true; });
    var myRep = repAll.filter(function(r, k) { return k && ids[r[2]]; });
    var myDis = disAll.filter(function(r, k) { return k && String(r[3]) === nmId; });
    var stats = _nmBorrowerStats_(nmId, myLoans, myRep, myDis);

    var diByLoan = {};
    myDis.forEach(function(d) { if (String(d[10]) !== 'Voided') diByLoan[d[2]] = (diByLoan[d[2]] || 0) + (parseFloat(d[9]) || 0); });
    var loans = myLoans.map(function(l) {
      return { loanId: l[0], dateIssued: _fmtDate_(l[1]), principal: parseFloat(l[4]) || 0, rate: l[5], interest: parseFloat(l[6]) || 0,
               totalRepayable: parseFloat(l[7]) || 0, repaid: parseFloat(l[8]) || 0, balance: parseFloat(l[9]) || 0,
               dueDate: _fmtDate_(l[10]), status: l[11], defaultInterest: Math.round((diByLoan[l[0]] || 0) * 100) / 100 };
    }).reverse();
    var repayments = myRep.filter(function(r) { return !(r[8] === true || r[8] === 'TRUE'); }).map(function(r) {
      return { date: _fmtDate_(r[1]), loanId: r[2], amount: parseFloat(r[5]) || 0, method: r[6] || '', _t: new Date(r[1]).getTime() || 0 };
    }).sort(function(a, b) { return b._t - a._t; }).slice(0, 100);
    repayments.forEach(function(r) { delete r._t; });
    var charges = myDis.map(function(d) {
      return { date: _fmtDate_(d[1]), loanId: d[2], cycle: d[6], amount: parseFloat(d[9]) || 0, status: d[10] };
    }).reverse();
    var penalties = penAll.filter(function(r, k) { return k && String(r[2]) === nmId; }).map(function(r) {
      return { date: _fmtDate_(r[1]), type: r[4], amount: parseFloat(r[5]) || 0, status: r[6] };
    }).reverse();

    // Texts sent to this borrower's number (latest 60; the page shows a few at a time).
    var texts = [];
    try {
      var digits = String(contact.phone || '').replace(/\D/g, '').slice(-9);
      var cl = _nmReadSheetSafe_('COMMUNICATIONS_LOG');
      for (var c = cl.length - 1; c >= 1 && texts.length < 60; c--) {
        if (cl[c][1] !== 'SMS' || !digits) continue;
        if (String(cl[c][4]).replace(/\D/g, '').slice(-9) !== digits) continue;
        texts.push({ when: Utilities.formatDate(new Date(cl[c][0]), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm'),
                     reason: cl[c][7] || '', message: String(cl[c][6] || ''), delivery: cl[c][10] || (cl[c][9] ? 'Sent' : '') });
      }
    } catch (e) {}
    return { success: true, contact: contact, stats: stats, loans: loans, repayments: repayments, charges: charges, penalties: penalties, texts: texts };
  } catch (err) { return { success: false, error: err.message }; }
}

function getNonMemberLoans(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('LOANS').getDataRange().getValues();
    var result = [];
    for (var i = 1; i < data.length; i++) {
      var mid = String(data[i][2]);
      if (mid.indexOf('NM-')===0 &&
          (data[i][11]==='Active'||data[i][11]==='Partial'||data[i][11]==='Overdue')) {
        result.push({ loanId:data[i][0], memberId:mid, memberName:data[i][3],
          balance:parseFloat(data[i][9])||0, dueDate:_fmtDate_(data[i][10]),
          status:data[i][11], notes:data[i][12]||'' });
      }
    }
    return { success: true, loans: result };
  } catch (err) { return { success: false, error: err.message }; }
}

function recordRepayment(sessionToken, formData) {
  var _a = _requireAdminSession_(sessionToken);
  if (!_a) return { success: false, sessionExpired: true };
  return _locked_(function() {
    if (!formData.confirmDuplicate) {
      var dup = _findDuplicate_('repayment', formData);
      if (dup) return { success: false, duplicate: true, error: dup.text };
    }
    var r = _recordRepaymentImpl_(sessionToken, formData);
    if (r && r.success) _pushUndo_(_a.name, 'repayment', [r.repaymentId],
      'Repayment of GHS ' + (parseFloat(formData.amountPaid) || 0).toFixed(2) + ' on ' + formData.loanId);
    return r;
  }, []);
}

function _recordRepaymentImpl_(sessionToken, formData) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var amountPaid = _money_(formData.amountPaid, 'Repayment amount');
    _ledgerDate_(formData.date, 'Repayment date');
    var loanIdIn = String(formData.loanId || '').trim();
    if (!loanIdIn) return { success: false, error: 'Select a loan.' };

    return _withLock_(function() {
      // Find and validate the loan FIRST. Previously, if the loan ID matched
      // nothing the loop just fell through: an orphan REPAYMENTS row was
      // written, the member's balance was still debited, and the member was
      // texted "This loan is now fully paid off" because newBal defaulted to 0.
      var lSheet = _getSheet_('LOANS');
      var lData  = lSheet.getDataRange().getValues();
      var li = -1;
      for (var i = 1; i < lData.length; i++) {
        if (String(lData[i][0]).trim() === loanIdIn) { li = i; break; }
      }
      if (li === -1) return { success: false, error: 'Loan ' + loanIdIn + ' was not found. Nothing has been recorded.' };

      var loanStatus = String(lData[li][11] || '');
      if (loanStatus === 'Voided') return { success: false, error: 'Loan ' + loanIdIn + ' is voided - it cannot take repayments.' };
      if (loanStatus === 'Paid')   return { success: false, error: 'Loan ' + loanIdIn + ' is already fully repaid.' };

      var totalRepayable = parseFloat(lData[li][7]) || 0;
      var alreadyRepaid  = parseFloat(lData[li][8]) || 0;
      var outstanding    = Math.round((totalRepayable - alreadyRepaid) * 100) / 100;
      if (amountPaid > outstanding + 0.005) {
        return { success: false, error: 'That payment (GHS ' + amountPaid.toFixed(2) +
          ') is more than the GHS ' + outstanding.toFixed(2) + ' still outstanding on ' + loanIdIn +
          '. Record the exact outstanding amount, or split the excess into a contribution.' };
      }

      // Monthly Split loans have their own installment ledger. Crediting the
      // loan from here as well would double-count the payment and leave the
      // installment stuck on 'Pending'.
      if (String(lData[li][17] || '') === 'Monthly Split') {
        return { success: false, error: 'Loan ' + loanIdIn + ' is a Monthly Split loan. Record this payment against the specific installment in the Monthly Split Payments tab so both ledgers stay in sync.' };
      }

      var repayId = _autoId_('REPAYMENTS','REP-',1);
      var repayMemberId   = String(lData[li][2] || '').trim();
      var repayMemberName = lData[li][3] || formData.memberName || repayMemberId;
      _getSheet_('REPAYMENTS').appendRow([repayId, formData.date, loanIdIn, repayMemberId,
        repayMemberName, amountPaid, formData.paymentMethod, formData.notes||'',
        false, '']);

      var amtR    = Math.round((alreadyRepaid + amountPaid) * 100) / 100;
      var newBal  = Math.max(0, Math.round((totalRepayable - amtR) * 100) / 100);
      var dueDate = _fmtDate_(lData[li][10]);
      // One batched write instead of three separate setValue round-trips.
      lSheet.getRange(li + 1, 9, 1, 2).setValues([[amtR, newBal]]);
      var repStatus = _loanStatusAfter_(lData[li][11], newBal, amtR);
      lSheet.getRange(li + 1, 12).setValue(repStatus);
      formData.memberId   = repayMemberId;
      formData.memberName = repayMemberName;
      var isNM = String(formData.memberId).indexOf('NM-')===0;
      if (isNM) {
        _syncNonMemberContactStatus_(formData.memberId, repStatus);
      } else {
        _invalidateMemberIndex_();
        _adjustMemberBalance_(formData.memberId, 'loanBalance', -amountPaid, true);
        var em = _getMemberEmail_(formData.memberId);
        if (em) {
          try {
            sendRepaymentConfirmationEmail_({ email:em, name:formData.memberName,
              memberId:formData.memberId, repaymentId:repayId, loanId:formData.loanId,
              amountPaid:amountPaid, remainingBalance:newBal, dueDate:dueDate, paymentMethod:formData.paymentMethod });
          } catch(e) { _logEmailFailure_('Repayment Confirmation', em, formData.memberId, e.message); }
        }
      }
      // SMS goes out for both members and non-members — it's the only
      // channel a non-member has on file.
      var repayContact = _getLoanContactInfo_(formData.memberId);
      if (repayContact && repayContact.phone) {
        var amtPaidNum = amountPaid;
        _sendSms_(repayContact.phone, sms_repaymentRecorded_({amtPaidNum: amtPaidNum, formData: formData, newBal: newBal, repayId: repayId}), 'Repayment Confirmation (Ref: ' + repayId + ')', formData.memberId, adminName);
      }
      _logAction_('REPAYMENT', repayId + ' — ' + formData.memberName + ' GHS ' +
        amountPaid.toFixed(2) + ' on ' + loanIdIn, adminName);
      _invalidateDashboardCache_();
      return { success: true, repaymentId: repayId };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// Resends the repayment confirmation SMS for an already-recorded repayment,
// without touching the ledger. Rebuilds the message from the repayment row +
// current loan balance instead of relying on the (not persisted) original text,
// so it stays accurate even if the loan moved on since (e.g. another payment
// landed in between).
function resendRepaymentSms(sessionToken, repaymentId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;

    var rData = _getSheet_('REPAYMENTS').getDataRange().getValues();
    var row = null;
    for (var i = 1; i < rData.length; i++) {
      if (String(rData[i][0]).trim() === String(repaymentId).trim()) { row = rData[i]; break; }
    }
    if (!row) return { success: false, error: 'Repayment ' + repaymentId + ' was not found.' };
    var isVoided = row[8] === true || row[8] === 'TRUE';
    if (isVoided) return { success: false, error: 'Repayment ' + repaymentId + ' was voided — not sending a confirmation for it.' };

    var loanId = String(row[2]).trim();
    var memberId = String(row[3]).trim();
    var memberName = row[4] || memberId;
    var amountPaid = parseFloat(row[5]) || 0;

    var lData = _getSheet_('LOANS').getDataRange().getValues();
    var newBal = null;
    for (var j = 1; j < lData.length; j++) {
      if (String(lData[j][0]).trim() === loanId) { newBal = parseFloat(lData[j][9]) || 0; break; }
    }
    if (newBal === null) return { success: false, error: 'Loan ' + loanId + ' was not found — cannot confirm the current balance.' };

    var contact = _getLoanContactInfo_(memberId);
    if (!contact || !contact.phone) return { success: false, error: 'No phone number on file for ' + memberName + '.' };

    var result = _sendSms_(contact.phone, sms_repaymentApplied_({amountPaid: amountPaid, loanId: loanId, newBal: newBal, repaymentId: repaymentId}), 'Repayment Confirmation (Ref: ' + repaymentId + ')', memberId, adminName);

    if (result.success) {
      _logAction_('REPAYMENT_SMS_RESENT', repaymentId + ' — ' + memberName, adminName);
      return { success: true };
    }
    return { success: false, error: result.error || 'SMS send failed.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Monthly Split Payments (installment loans) — Admin management ───────────
// Own ledger (MONTHLY_SPLIT_PAYMENTS), separate from REPAYMENTS, but every
// installment paid also writes a normal REPAYMENTS row and updates the
// parent loan balance the same way recordRepayment() does.

function getMonthlySplitPayments(sessionToken, filters) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    filters = filters || {};
    var data = _getSheet_('MONTHLY_SPLIT_PAYMENTS').getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      var r = data[i];
      if (filters.memberId && String(r[2]) !== String(filters.memberId)) continue;
      if (filters.loanId && String(r[1]) !== String(filters.loanId)) continue;
      if (filters.status && String(r[11]) !== String(filters.status)) continue;
      if (filters.dueDate) {
        var d = _safeDate_(r[6]);
        if (!d || Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') !== filters.dueDate) continue;
      }
      var mi = _getLoanContactInfo_(r[2]);
      out.push({
        scheduleId: r[0], loanId: r[1], memberId: r[2], memberName: mi?mi.name:r[2],
        installment: r[3], periodStart:_fmtDate_(r[4]), periodEnd:_fmtDate_(r[5]), dueDate:_fmtDate_(r[6]),
        interest: parseFloat(r[7])||0, principal: parseFloat(r[8])||0, totalPayable: parseFloat(r[9])||0,
        remainingBalance: parseFloat(r[10])||0, status: r[11], datePaid: r[12]?_fmtDate_(r[12]):'',
        reminderSent: r[13]===true||r[13]==='TRUE', reminderDate: r[14]?_fmtDate_(r[14]):''
      });
    }
    out.sort(function(a,b){ return new Date(a.dueDate) - new Date(b.dueDate); });
    return { success: true, installments: out };
  } catch (err) { return { success: false, error: err.message }; }
}

function markInstallmentPaid(sessionToken, scheduleId, formData) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    formData = formData || {};
    return _withLock_(function() {
      var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
      var mspData  = mspSheet.getDataRange().getValues();
      var found = -1;
      for (var i = 1; i < mspData.length; i++) { if (mspData[i][0] === scheduleId) { found = i; break; } }
      if (found === -1) return { success: false, error: 'Installment not found.' };
      var row = mspData[found];
      if (row[11] === 'Paid') return { success: false, error: 'This installment is already marked as paid.' };

      if (row[11] === 'Voided') return { success: false, error: 'This installment belongs to a voided loan.' };
      var loanId = row[1], memberId = row[2], amountPaid = parseFloat(row[9]) || 0;
      if (!(amountPaid > 0)) return { success: false, error: 'This installment has no valid amount recorded (GHS ' + row[9] + '). Fix the schedule before marking it paid.' };
      var mi = _getLoanContactInfo_(memberId);
      var memberName = mi ? mi.name : memberId;
      var payDate = formData.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

      // Find the parent loan before writing anything, so a missing loan can
      // never leave an installment marked Paid with no matching repayment.
      var lSheet = _getSheet_('LOANS'); var lData = lSheet.getDataRange().getValues();
      var lj = -1;
      for (var j = 1; j < lData.length; j++) {
        if (String(lData[j][0]).trim() === String(loanId).trim()) { lj = j; break; }
      }
      if (lj === -1) return { success: false, error: 'Parent loan ' + loanId + ' was not found. Nothing has been recorded.' };

      mspSheet.getRange(found+1,12,1,2).setValues([['Paid', payDate]]);

      var repayId = _autoId_('REPAYMENTS','REP-',1);
      _getSheet_('REPAYMENTS').appendRow([repayId, payDate, loanId, memberId, memberName,
        amountPaid, formData.paymentMethod||'Installment', 'Installment ' + row[3] + ' of loan ' + loanId + (formData.notes?(' — '+formData.notes):''),
        false, '']);

      var amtR  = Math.round(((parseFloat(lData[lj][8])||0) + amountPaid) * 100) / 100;
      var total = parseFloat(lData[lj][7])||0;
      var newBal = Math.max(0, Math.round((total - amtR) * 100) / 100);
      var dueDate = _fmtDate_(lData[lj][10]);
      var instStatus = _loanStatusAfter_(lData[lj][11], newBal, amtR);
      lSheet.getRange(lj+1, 9, 1, 2).setValues([[amtR, newBal]]);
      lSheet.getRange(lj+1,12).setValue(instStatus);
      _invalidateMemberIndex_();
      var isNM = String(memberId).indexOf('NM-')===0;
      if (isNM) {
        _syncNonMemberContactStatus_(memberId, instStatus);
      } else {
        _adjustMemberBalance_(memberId, 'loanBalance', -amountPaid, true);
        if (mi && mi.email) {
          try {
            sendRepaymentConfirmationEmail_({ email:mi.email, name:memberName, memberId:memberId,
              repaymentId:repayId, loanId:loanId, amountPaid:amountPaid, remainingBalance:newBal, dueDate:dueDate, paymentMethod:formData.paymentMethod||'Installment' });
          } catch(e) { _logEmailFailure_('Repayment Confirmation', mi.email, memberId, e.message); }
        }
      }
      if (mi && mi.phone) {
        _sendSms_(mi.phone, sms_installmentConfirmation_({amountPaid: amountPaid, loanId: loanId, newBal: newBal, row: row}), 'Installment Confirmation', memberId, adminName);
      }
      _logAction_('INSTALLMENT_PAID', scheduleId + ' — ' + memberName + ' GHS ' + amountPaid.toFixed(2) + ' on ' + loanId, adminName);
      _invalidateDashboardCache_();
      return { success: true, repaymentId: repayId, remainingBalance: newBal };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function resendInstallmentReminder(sessionToken, scheduleId) {
  try {
    var _admin = _requireAdminSession_(sessionToken);
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
    var mspData  = mspSheet.getDataRange().getValues();
    for (var i = 1; i < mspData.length; i++) {
      if (mspData[i][0] === scheduleId) {
        var row = mspData[i];
        if (row[11] === 'Paid') return { success: false, error: 'This installment is already paid.' };
        var mi = _getLoanContactInfo_(row[2]);
        if (!mi || !mi.phone) return { success: false, error: 'No phone number on file for this borrower.' };
        var ir = { n: row[3], loan: row[1], amt: (parseFloat(row[9])||0).toFixed(2), due: _fmtDate_(row[6]) };
        _sendSms_(mi.phone, sms_installmentReminder_({ir: ir}), 'Installment Reminder (resent)', row[2], adminName);
        var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
        mspSheet.getRange(i+1,14).setValue(true);
        mspSheet.getRange(i+1,15).setValue(todayStr);
        _logAction_('INSTALLMENT_REMINDER_RESENT', scheduleId + ' — ' + row[1], adminName);
        return { success: true };
      }
    }
    return { success: false, error: 'Installment not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// Savings the member still holds in the pool: every contribution except those
// from a year already paid back to them in a distributed cashout. The loan
// limit is based on this, not on all-time contributions.
function _heldSavings_(memberId) {
  memberId = String(memberId || '').trim();
  var paidYears = {};
  _optSheetData_('CASHOUTS').forEach(function(r, i) {
    if (i && String(r[3]).trim() === memberId && String(r[9]) === 'Distributed') paidYears[parseInt(r[2], 10)] = true;
  });
  var held = 0;
  _getSheet_('CONTRIBUTIONS').getDataRange().getValues().forEach(function(c, i) {
    if (!i || String(c[2]).trim() !== memberId || c[8] === true || c[8] === 'TRUE') return;
    var d = _safeDate_(c[1]);
    if (d && paidYears[d.getFullYear()]) return;
    held += parseFloat(c[4]) || 0;
  });
  return Math.round(held * 100) / 100;
}

// Status after a payment or reversal. A loan the overdue job has marked
// Overdue stays Overdue until it is fully paid or rescheduled; a partial
// payment no longer hides it from the defaulter counts.
function _loanStatusAfter_(oldStatus, balance, repaid) {
  if (balance <= 0) return 'Paid';
  if (String(oldStatus || '') === 'Overdue') return 'Overdue';
  return repaid > 0 ? 'Partial' : 'Active';
}

function voidRepayment(sessionToken, repaymentId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a repayment.' };
    }
    return _withLock_(function() {
      var repaySheet = _getSheet_('REPAYMENTS');
      var repayData  = repaySheet.getDataRange().getValues();
      var targetRow = -1, loanId, memberId, amountPaid;
      for (var i = 1; i < repayData.length; i++) {
        if (repayData[i][0] === repaymentId) {
          if (repayData[i][8] === true || repayData[i][8] === 'TRUE') {
            return { success: false, error: 'This repayment has already been voided.' };
          }
          targetRow  = i;
          loanId     = repayData[i][2];
          memberId   = repayData[i][3];
          amountPaid = parseFloat(repayData[i][5]) || 0;
          break;
        }
      }
      if (targetRow === -1) return { success: false, error: 'Repayment not found.' };

      var lSheet = _getSheet_('LOANS');
      var lData  = lSheet.getDataRange().getValues();
      var newLoanBalance = null;
      for (var j = 1; j < lData.length; j++) {
        if (lData[j][0] === loanId) {
          var totalRepayable  = parseFloat(lData[j][7]) || 0;
          var currentRepaid   = parseFloat(lData[j][8]) || 0;
          var newAmountRepaid = Math.max(0, Math.round((currentRepaid - amountPaid) * 100) / 100);
          newLoanBalance       = Math.max(0, Math.round((totalRepayable - newAmountRepaid) * 100) / 100);
          var newStatus = _loanStatusAfter_(lData[j][11], newLoanBalance, newAmountRepaid);
          lSheet.getRange(j + 1, 9).setValue(newAmountRepaid);
          lSheet.getRange(j + 1, 10).setValue(newLoanBalance);
          lSheet.getRange(j + 1, 12).setValue(newStatus);
          break;
        }
      }

      var isNM = String(memberId).indexOf('NM-') === 0;
      if (isNM) {
        _syncNonMemberContactStatus_(memberId, newStatus);
      } else {
        _adjustMemberBalance_(memberId, 'loanBalance', amountPaid, false);
      }

      repaySheet.getRange(targetRow + 1, 9, 1, 2).setValues([[true, reason]]);

      // An installment payment writes "Installment N of loan X" in the notes.
      // Voiding it must reopen that installment, or it stays Paid and can
      // never be collected again.
      var instMatch = String(repayData[targetRow][7] || '').match(/^Installment\s+(\d+)\s+of loan\s+(\S+)/);
      if (instMatch) {
        var msp = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
        if (msp) {
          var mspRows = msp.getDataRange().getValues();
          for (var k = 1; k < mspRows.length; k++) {
            if (String(mspRows[k][1]).trim() === instMatch[2] && String(mspRows[k][3]) === instMatch[1] && mspRows[k][11] === 'Paid') {
              msp.getRange(k + 1, 12, 1, 2).setValues([['Pending', '']]);
              break;
            }
          }
        }
      }

      _logAction_('REPAYMENT_VOIDED', repaymentId + ' — ' + repayData[targetRow][4] +
        ' GHS ' + amountPaid.toFixed(2) + ' on ' + loanId + ' | Reason: ' + reason, adminName);
      _invalidateDashboardCache_();
      return { success: true };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Penalties ────────────────────────────────────────────────────────────────

function recordPenalty() { return _locked_(_recordPenalty_unlocked_, arguments); }
function _recordPenalty_unlocked_(sessionToken, formData) {
  var _a = _requireAdminSession_(sessionToken);
  if (!_a) return { success: false, sessionExpired: true };
  if (!formData.confirmDuplicate) {
    var dup = _findDuplicate_('penalty', formData);
    if (dup) return { success: false, duplicate: true, error: dup.text };
  }
  var r = _recordPenaltyImpl_(sessionToken, formData);
  if (r && r.success) _pushUndo_(_a.name, 'penalty', [r.penaltyId],
    (formData.penaltyType || 'Penalty') + ' of GHS ' + (parseFloat(formData.amount) || 0).toFixed(2) + ' for ' + (formData.memberName || formData.memberId));
  return r;
}

function _recordPenaltyImpl_(sessionToken, formData) {
  try {
    // Charging a member money is not "routine data entry" - it now needs the
    // PENALTIES permission, matching waive/void.
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var penAmount = _money_(formData.amount, 'Penalty amount');
    if (!String(formData.penaltyType || '').trim()) return { success: false, error: 'Penalty type is required.' };
    _ledgerDate_(formData.date, 'Penalty date');
    var penMemberId = String(formData.memberId || '').trim();
    if (!penMemberId) return { success: false, error: 'Select a member.' };
    var penMemberName = _getMemberNameById_(penMemberId) || formData.memberName || penMemberId;
    var penId = _autoId_('PENALTIES','PEN-',1);
    _getSheet_('PENALTIES').appendRow([penId, formData.date, penMemberId, penMemberName,
      formData.penaltyType, penAmount, 'Unpaid', formData.notes||'', '']);
    var em = _getMemberEmail_(penMemberId);
    if (em) {
      try {
        sendPenaltyNotificationEmail_({ email:em, name:penMemberName,
          memberId:penMemberId, penaltyId:penId, date:_fmtDate_(formData.date),
          penaltyType:formData.penaltyType, amount:penAmount, notes:formData.notes });
      } catch(e) { _logEmailFailure_('Penalty Notification', em, penMemberId, e.message); }
    }
    var penPhone = _getMemberPhone_(penMemberId);
    if (penPhone) {
      var penReason = formData.notes ? ('Reason: ' + formData.notes + '. ') : '';
      _sendSms_(penPhone, sms_penaltyNotice_({formData: formData, penAmount: penAmount, penId: penId, penReason: penReason}), 'Penalty Notification (Ref: ' + penId + ')', penMemberId, adminName);
    }
    _logAction_('PENALTY_RECORDED', penId + ' — ' + penMemberName + ' ' +
      formData.penaltyType + ' GHS ' + penAmount.toFixed(2), adminName);
    _invalidateDashboardCache_();
    return { success: true, penaltyId: penId };
  } catch (err) { return { success: false, error: err.message }; }
}

function markPenaltyPaid() { return _locked_(_markPenaltyPaid_unlocked_, arguments); }
function _markPenaltyPaid_unlocked_(sessionToken, penaltyId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var sheet = _getSheet_('PENALTIES'); var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]===penaltyId) {
        if (data[i][6] === 'Voided') return { success: false, error: 'This penalty has been voided and cannot be marked paid.' };
        if (data[i][6] === 'Waived') return { success: false, error: 'This penalty was waived, so nothing is owed on it.' };
        if (data[i][6] === 'Paid') return { success: false, error: 'This penalty is already marked paid.' };
        sheet.getRange(i+1,7).setValue('Paid');
        _logAction_('PENALTY_PAID', penaltyId + ' — ' + data[i][3], adminName);
        _invalidateDashboardCache_();
        return { success: true };
      }
    }
    return { success: false, error: 'Penalty not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function waivePenalty() { return _locked_(_waivePenalty_unlocked_, arguments); }
function _waivePenalty_unlocked_(sessionToken, penaltyId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) return { success: false, error: 'A reason is required to waive a penalty.' };
    var sheet = _getSheet_('PENALTIES'); var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]===penaltyId) {
        if (data[i][6] === 'Voided') return { success: false, error: 'This penalty has been voided and cannot be waived.' };
        // Waiving a paid penalty would erase money the group actually received.
        if (data[i][6] === 'Paid') return { success: false, error: 'This penalty has already been paid. Void the payment instead if it was recorded by mistake.' };
        if (data[i][6] === 'Waived') return { success: false, error: 'This penalty is already waived.' };
        sheet.getRange(i+1,7).setValue('Waived');
        var existingNotes = data[i][7] || '';
        sheet.getRange(i+1,8).setValue(existingNotes + (existingNotes?' | ':'') + 'Waived: ' + reason);
        _logAction_('PENALTY_WAIVED', penaltyId + ' — ' + data[i][3] + ' | Reason: ' + reason, adminName);
        _invalidateDashboardCache_();
        return { success: true };
      }
    }
    return { success: false, error: 'Penalty not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function voidPenalty() { return _locked_(_voidPenalty_unlocked_, arguments); }
function _voidPenalty_unlocked_(sessionToken, penaltyId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'PENALTIES');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('PENALTIES') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a penalty.' };
    }
    var sheet = _getSheet_('PENALTIES'); var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === penaltyId) {
        if (data[i][6] === 'Voided') return { success: false, error: 'This penalty has already been voided.' };
        sheet.getRange(i + 1, 7).setValue('Voided');
        sheet.getRange(i + 1, 9).setValue(reason);
        _logAction_('PENALTY_VOIDED', penaltyId + ' — ' + data[i][3] +
          ' GHS ' + (parseFloat(data[i][5])||0).toFixed(2) + ' | Reason: ' + reason, adminName);
        _invalidateDashboardCache_();
        return { success: true };
      }
    }
    return { success: false, error: 'Penalty not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Loan Applications ────────────────────────────────────────────────────────

function reviewLoanApplication() { return _locked_(_reviewLoanApplication_unlocked_, arguments); }
function _reviewLoanApplication_unlocked_(sessionToken, appId, decision, reviewNote) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminEmail = _admin.name;
    var sheet = _getSheet_('LOAN APPLICATIONS'); var data = sheet.getDataRange().getValues();
    var reviewDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    reviewNote = (reviewNote || '').trim();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]===appId) {
        // Guards against a double-tap re-sending the decision email/SMS.
        if (data[i][7] && data[i][7] !== 'Pending') {
          return { success: false, error: 'This application has already been ' + String(data[i][7]).toLowerCase() + '.' };
        }
        sheet.getRange(i+1,8).setValue(decision);
        sheet.getRange(i+1,9).setValue(adminEmail);
        sheet.getRange(i+1,10).setValue(reviewDate);
        if (decision === 'Rejected' && reviewNote) sheet.getRange(i+1,15).setValue(reviewNote);
        var em = _getMemberEmail_(data[i][2]);
        if (em) {
          try {
            sendLoanDecisionEmail_({ email:em, name:data[i][3], memberId:data[i][2],
              appId:appId, amount:data[i][4], repaymentDate:_fmtDate_(data[i][5]),
              status:decision, reviewDate:_fmtDate_(reviewDate), reviewNote:reviewNote });
          } catch(e) { _logEmailFailure_('Loan Decision', em, data[i][2], e.message); }
        }
        var loanDecPhone = _getMemberPhone_(data[i][2]);
        if (loanDecPhone) {
          var loanAmtStr = (parseFloat(data[i][4])||0).toFixed(2);
          var loanDecMsg = sms_loanDecision_({decision: decision, loanAmtStr: loanAmtStr, repayDate: _fmtDate_(data[i][5]), reviewNote: reviewNote});
          _sendSms_(loanDecPhone, loanDecMsg, 'Loan Decision: ' + decision, data[i][2], adminEmail);
        }
        _logAction_('LOAN_APP_' + decision.toUpperCase(),
          appId + ' — ' + data[i][3] + ' GHS ' + (parseFloat(data[i][4])||0).toFixed(2), adminEmail);
        _invalidateDashboardCache_();
        return { success:true, application:{ appId:appId, memberId:data[i][2],
          memberName:data[i][3], amount:data[i][4], repaymentDate:_fmtDate_(data[i][5]),
          reason:data[i][6] } };
      }
    }
    return { success: false, error: 'Application not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}
