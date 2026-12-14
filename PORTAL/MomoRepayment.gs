// MoMo Loan Repayment — member self-service repayment via MTN MoMo,
// mirroring MomoContribution.gs's flow and reusing its config/helpers
// (same Apps Script project).
//   1. requestMomoRepayment() validates the amount server-side against
//      the loan/installment balance, then triggers the MoMo prompt
//   2. Frontend polls checkMomoRepaymentStatus() every few seconds
//   3. On SUCCESSFUL, writes the repayment like an admin's
//      recordRepayment()/markInstallmentPaid() would

// ── Step 1: trigger MoMo payment prompt ──
// scheduleId is required for a Monthly Split installment, omitted for a
// One-Time loan (full balance) — a split loan can't be paid as a lump
// sum here.
function requestMomoRepayment(sessionToken, memberId, loanId, scheduleId, phone, otp, network, refId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    if (!phone || phone.replace(/\D/g, '').length < 9) return { success: false, error: 'Enter a valid MoMo number.' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var loansSheet = ss.getSheetByName('LOANS');
    var loansData  = loansSheet.getDataRange().getValues();
    var loanRow = -1;
    for (var i = 1; i < loansData.length; i++) {
      if (loansData[i][0] === loanId && String(loansData[i][2]).trim() === memberId) { loanRow = i; break; }
    }
    if (loanRow === -1) return { success: false, error: 'Loan not found.' };
    var loan = loansData[loanRow];
    if (loan[11] === 'Paid' || loan[11] === 'Voided') return { success: false, error: 'This loan has no outstanding balance.' };

    var amount, description;
    if (scheduleId) {
      if (loan[17] !== 'Monthly Split') return { success: false, error: 'This loan is not on an installment plan.' };
      var mspSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
      var mspData  = mspSheet.getDataRange().getValues();
      var instRow = -1;
      for (var j = 1; j < mspData.length; j++) {
        if (mspData[j][0] === scheduleId && mspData[j][1] === loanId && String(mspData[j][2]).trim() === memberId) { instRow = j; break; }
      }
      if (instRow === -1) return { success: false, error: 'Installment not found.' };
      if (mspData[instRow][11] === 'Paid') return { success: false, error: 'This installment is already paid.' };
      amount = parseFloat(mspData[instRow][9]) || 0; // Total Payable
      description = 'Installment ' + mspData[instRow][3] + ' of loan ' + loanId;
    } else {
      if (loan[17] === 'Monthly Split') {
        return { success: false, error: 'This loan uses installment payments — please pay a specific installment from My Repayment Schedule instead.' };
      }
      amount = parseFloat(loan[9]) || 0; // Balance
      description = 'Loan ' + loanId;
    }
    if (amount <= 0) return { success: false, error: 'Nothing outstanding to pay.' };

    var r = _momoStartWithOtp_(refId, phone, amount, otp, network, description + ' ' + memberId);
    var lg = { memberId: memberId, type: 'Repayment ' + loanId, amount: amount, phone: _maskPhone_(phone), network: _moolreChannel_(phone, network) };
    if (r.state === 'otp') { lg.status = 'OTP_REQUIRED'; lg.detail = 'Verification code sent to payer'; _momoLog_(r.referenceId, lg); return { success: false, otpRequired: true, referenceId: r.referenceId }; }
    if (r.state !== 'started') { lg.status = 'ERROR'; lg.detail = (r.code || '') + ' ' + (r.raw || r.message || ''); _momoLog_(r.referenceId, lg); }
    if (r.state !== 'started') return { success: false, error: r.message || 'Payment request could not be started. Please try again or contact support.' };
    var referenceId = r.referenceId;

    var stored = _setMomoPending_('MOMOREP_PENDING_' + referenceId, {
      memberId: memberId, loanId: loanId, scheduleId: scheduleId || '', amount: amount
    });
    lg.status = stored ? 'PENDING' : 'ERROR'; lg.detail = stored ? 'Prompt sent; waiting for approval' : 'Could not save pending record'; _momoLog_(referenceId, lg);
    if (!stored) {
      return { success: false, error: 'Could not save the pending payment record. Please try again — do not complete the MoMo prompt if you see this.' };
    }

    return { success: true, referenceId: referenceId, amount: amount, description: description };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Step 2: poll payment status ──
// Frontend polls every ~3s. Writes the repayment exactly once on
// SUCCESSFUL — see the lock/remove-before-write note below.
function checkMomoRepaymentStatus(sessionToken, memberId, referenceId) {
  try {
    var verifiedId = _verifyMemberSession_(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };

    var st = _momoRequestStatus_(referenceId);

    if (st.status === 'SUCCESSFUL') {
      var result = _settleMomoRepayment_(referenceId);
      return { success: true, status: 'SUCCESSFUL', remainingBalance: (result && result.remainingBalance !== undefined) ? result.remainingBalance : null };
    }

    if (st.status === 'FAILED') {
      _getAndClearMomoPending_('MOMOREP_PENDING_' + referenceId);
      _momoLog_(referenceId, { status: 'FAILED', detail: st.reason || 'Declined or cancelled' });
      return { success: true, status: 'FAILED', reason: st.reason || 'Payment failed.' };
    }

    return { success: true, status: 'PENDING', detail: st.detail || '' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// Writes a confirmed repayment exactly once (pending record removed inside
// the lock first). Returns the write result, or false if already handled.
function _settleMomoRepayment_(referenceId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var pending = _getAndClearMomoPending_('MOMOREP_PENDING_' + referenceId);
    if (!pending) return false;
    try {
      var wr = _writeMomoRepayment_(pending.memberId, pending.loanId, pending.scheduleId, pending.amount) || true;
      _momoLog_(referenceId, { status: 'SUCCESSFUL', detail: 'Paid and recorded in REPAYMENTS' });
      _notifyAdminMomo_(true, 'Loan repayment (' + pending.loanId + ')', pending.memberId, pending.amount, referenceId, '');
      return wr;
    } catch (e) {
      _momoLog_(referenceId, { status: 'PAID_NOT_RECORDED', detail: 'Paid at Moolre but not recorded: ' + e.message });
      _notifyAdminMomo_(false, 'Loan repayment (' + pending.loanId + ')', pending.memberId, pending.amount, referenceId, 'Error: ' + e.message);
      _logMomoWriteFailure_('MoMo Repayment', pending.memberId, pending.loanId, parseFloat(pending.amount) || 0,
        'Confirmed by Moolre (ref ' + referenceId + ') but could not be recorded: ' + e.message + '. Record it manually.');
      return true;
    }
  } finally {
    lock.releaseLock();
  }
}

// ── Writes a confirmed MoMo repayment ──
// Mirrors AdminPortal.gs's recordRepayment()/markInstallmentPaid()
// (separate project, logic duplicated — keep both in sync): a REPAYMENTS
// row, updated LOANS balance/status, the MONTHLY_SPLIT_PAYMENTS row if
// applicable, and the member's Loan Balance.
function _writeMomoRepayment_(memberId, loanId, scheduleId, amount) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var loansSheet  = ss.getSheetByName('LOANS');
  var loansData   = loansSheet.getDataRange().getValues();
  var loanRow = -1;
  for (var i = 1; i < loansData.length; i++) {
    if (loansData[i][0] === loanId) { loanRow = i; break; }
  }
  if (loanRow === -1) {
    // MTN already confirmed this payment — money moved. If we can't find
    // the loan to record it against, that's not a "no-op", it's collected
    // money with nowhere to put it. Surface it on the same Failed Emails
    // panel the admin already checks, so it doesn't just vanish into logs.
    _logMomoWriteFailure_('MoMo Repayment', memberId, loanId, amount,
      'Loan not found — payment was confirmed by MTN but could not be recorded. Needs manual reconciliation.');
    return null;
  }

  var membersSheet = ss.getSheetByName('MEMBERS');
  var membersData  = membersSheet.getDataRange().getValues();
  var memberRowIdx = -1, memberName = memberId, memberEmail = '', memberPhone = '';
  for (var m = 1; m < membersData.length; m++) {
    if (String(membersData[m][0]).trim() === memberId) {
      memberRowIdx = m; memberName = membersData[m][1]; memberEmail = membersData[m][4]; memberPhone = membersData[m][2];
      break;
    }
  }

  // The balance may have changed since the member started the payment (an
  // admin may have recorded a cash payment meanwhile). Apply only what is
  // still owed and flag any excess for the admin to refund or re-record.
  var paidSoFar   = parseFloat(loansData[loanRow][8]) || 0;
  var totalDue    = parseFloat(loansData[loanRow][7]) || 0;
  var outstanding = Math.max(0, Math.round((totalDue - paidSoFar) * 100) / 100);
  amount = Math.round(amount * 100) / 100;
  if (amount > outstanding + 0.004) {
    var excess = Math.round((amount - outstanding) * 100) / 100;
    _logMomoWriteFailure_('MoMo Repayment', memberId, loanId, excess,
      'Overpayment: Moolre confirmed GHS ' + amount.toFixed(2) + ' but only GHS ' + outstanding.toFixed(2) +
      ' was still owed. Refund the GHS ' + excess.toFixed(2) + ' excess or record it as a contribution.');
    amount = outstanding;
    if (!(amount > 0)) return null;
  }

  var repayDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var repaySheet = ss.getSheetByName('REPAYMENTS');
  var repayId = _autoGenerateId_(repaySheet, 'MREP-', 1); // own prefix: the Admin project numbers REP- under a different lock
  var note = scheduleId
    ? 'Installment ' + (function(){
        var mspSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
        var mspData  = mspSheet.getDataRange().getValues();
        for (var j = 1; j < mspData.length; j++) { if (mspData[j][0] === scheduleId) return mspData[j][3]; }
        return '';
      })() + ' of loan ' + loanId + ' — paid via MoMo'
    : 'Paid via Member Portal (MoMo)';
  repaySheet.appendRow([repayId, repayDate, loanId, memberId, memberName, amount, 'MoMo', note, false, '']);

  var amtR  = Math.round((paidSoFar + amount) * 100) / 100;
  var newBal = Math.max(0, Math.round((totalDue - amtR) * 100) / 100);
  var newStatus = newBal <= 0 ? 'Paid' : (String(loansData[loanRow][11]) === 'Overdue' ? 'Overdue' : 'Partial');
  loansSheet.getRange(loanRow + 1, 9, 1, 2).setValues([[amtR, newBal]]);
  loansSheet.getRange(loanRow + 1, 12).setValue(newStatus);

  if (scheduleId) {
    var mspSheet2 = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
    var mspData2  = mspSheet2.getDataRange().getValues();
    for (var k = 1; k < mspData2.length; k++) {
      if (mspData2[k][0] === scheduleId) {
        mspSheet2.getRange(k + 1, 12, 1, 2).setValues([['Paid', repayDate]]);
        break;
      }
    }
  }

  if (memberRowIdx !== -1) {
    var newMemberLoanBal = Math.max(0, Math.round(((parseFloat(membersData[memberRowIdx][7]) || 0) - amount) * 100) / 100);
    membersSheet.getRange(memberRowIdx + 1, 8).setValue(newMemberLoanBal); // col H = Loan Balance
  }

  if (memberPhone) {
    _sendSms_(memberPhone, _pickVariant_([
      'Payment received: GHS ' + amount.toFixed(2) + ' towards loan ' + loanId + ' via MoMo. ' +
        (newBal <= 0 ? 'This loan is now fully paid off. Thank you!' : 'Remaining balance: GHS ' + newBal.toFixed(2) + '.'),
      'Thanks! Your GHS ' + amount.toFixed(2) + ' MoMo repayment on loan ' + loanId + ' has been recorded. ' +
        (newBal <= 0 ? 'Your loan is now fully settled.' : 'You still owe GHS ' + newBal.toFixed(2) + '.')
    ]), 'MoMo Repayment Confirmation', memberId, 'Member (self-service)');
  }
  if (memberEmail) {
    try {
      sendRepaymentConfirmationEmail_({ email: memberEmail, name: memberName, memberId: memberId,
        repaymentId: repayId, loanId: loanId, amountPaid: amount, remainingBalance: newBal,
        dueDate: _formatDate_(loansData[loanRow][10]), paymentMethod: 'Mobile Money' });
    } catch (e) { Logger.log('MoMo repayment confirmation email failed: ' + e.message); }
  }

  _logMemberAction_(memberId, memberName, 'MoMo Repayment', repayId + ' — GHS ' + amount.toFixed(2) + ' on ' + loanId);

  return { remainingBalance: newBal };
}

// Writes to the SAME EMAIL_FAILURES sheet the Admin Dashboard's Failed
// Emails panel already reads — repurposed here for something worse than an
// email bounce: money already collected via MoMo with nowhere recorded to
// put it. Needs a human to reconcile, so it must be visible, not just logged.
function _logMomoWriteFailure_(type, memberId, loanId, amount, errorMessage) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('EMAIL_FAILURES');
    if (!sheet) return;
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([timestamp, type + ' (Loan ' + loanId + ', GHS ' + (parseFloat(amount) || 0).toFixed(2) + ')', '', memberId, errorMessage]);
  } catch (e) { Logger.log('_logMomoWriteFailure error: ' + e.message); }
}