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
function requestMomoRepayment(sessionToken, memberId, loanId, scheduleId, phone) {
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

    var token = _getMomoAccessToken_();
    var referenceId = Utilities.getUuid();

    var url = MOMO_BASE_URL + '/collection/v1_0/requesttopay';
    var payload = {
      amount: String(amount),
      currency: MOMO_TARGET_ENV === 'sandbox' ? 'EUR' : 'GHS',
      externalId: referenceId,
      payer: { partyIdType: 'MSISDN', partyId: _toMomoMsisdn_(phone) },
      payerMessage: 'StackUp Nest loan repayment',
      payeeNote: description + ' - ' + memberId
    };

    var options = {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + token,
        'X-Reference-Id': referenceId,
        'X-Target-Environment': MOMO_TARGET_ENV,
        'Ocp-Apim-Subscription-Key': MOMO_SUBSCRIPTION_KEY
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    var response = UrlFetchApp.fetch(url, options);
    var code = response.getResponseCode();
    if (code !== 202) {
      Logger.log('MoMo repayment request failed. Code: ' + code + ' Body: ' + response.getContentText());
      return { success: false, error: 'Payment request could not be started. Please try again or contact support.' };
    }

    // Save pending payment details so we can write the row once confirmed.
    // Amount is server-computed — never trust a client-supplied repayment amount.
    var stored = _setMomoPending_('MOMOREP_PENDING_' + referenceId, {
      memberId: memberId, loanId: loanId, scheduleId: scheduleId || '', amount: amount
    });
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

    var token = _getMomoAccessToken_();
    var url = MOMO_BASE_URL + '/collection/v1_0/requesttopay/' + referenceId;
    var options = {
      method: 'get',
      headers: {
        'Authorization': 'Bearer ' + token,
        'X-Target-Environment': MOMO_TARGET_ENV,
        'Ocp-Apim-Subscription-Key': MOMO_SUBSCRIPTION_KEY
      },
      muteHttpExceptions: true
    };
    var response = UrlFetchApp.fetch(url, options);
    var data = JSON.parse(response.getContentText());

    if (data.status === 'SUCCESSFUL') {
      // Remove the cache entry BEFORE writing, inside a script lock, so
      // two overlapping polls can never both write the same payment.
      var lock = LockService.getScriptLock();
      lock.waitLock(10000);
      var remainingBalance = null;
      try {
        var pending = _getAndClearMomoPending_('MOMOREP_PENDING_' + referenceId);
        if (pending) {
          var result = _writeMomoRepayment_(pending.memberId, pending.loanId, pending.scheduleId, pending.amount);
          remainingBalance = result ? result.remainingBalance : null;
        } else {
          Logger.log('checkMomoRepaymentStatus: no pending record for ' + referenceId + ' — repayment not written (already handled by an earlier poll, or the request-time save failed).');
        }
      } finally {
        lock.releaseLock();
      }
      return { success: true, status: 'SUCCESSFUL', remainingBalance: remainingBalance };
    }

    if (data.status === 'FAILED') {
      return { success: true, status: 'FAILED', reason: data.reason ? data.reason.message : 'Payment failed.' };
    }

    return { success: true, status: 'PENDING' };
  } catch (err) {
    return { success: false, error: err.message };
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

  var repayDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var repaySheet = ss.getSheetByName('REPAYMENTS');
  var repayId = _autoGenerateId_(repaySheet, 'REP-', 1);
  var note = scheduleId
    ? 'Installment ' + (function(){
        var mspSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
        var mspData  = mspSheet.getDataRange().getValues();
        for (var j = 1; j < mspData.length; j++) { if (mspData[j][0] === scheduleId) return mspData[j][3]; }
        return '';
      })() + ' of loan ' + loanId + ' — paid via MoMo'
    : 'Paid via Member Portal (MoMo)';
  repaySheet.appendRow([repayId, repayDate, loanId, memberId, memberName, amount, 'MoMo', note, false, '']);

  var amtR  = (parseFloat(loansData[loanRow][8]) || 0) + amount;
  var total = parseFloat(loansData[loanRow][7]) || 0;
  var newBal = Math.max(0, total - amtR);
  loansSheet.getRange(loanRow + 1, 9).setValue(amtR);
  loansSheet.getRange(loanRow + 1, 10).setValue(newBal);
  loansSheet.getRange(loanRow + 1, 12).setValue(newBal <= 0 ? 'Paid' : 'Partial');

  if (scheduleId) {
    var mspSheet2 = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
    var mspData2  = mspSheet2.getDataRange().getValues();
    for (var k = 1; k < mspData2.length; k++) {
      if (mspData2[k][0] === scheduleId) {
        mspSheet2.getRange(k + 1, 12).setValue('Paid');
        mspSheet2.getRange(k + 1, 13).setValue(repayDate);
        break;
      }
    }
  }

  if (memberRowIdx !== -1) {
    var newMemberLoanBal = Math.max(0, (parseFloat(membersData[memberRowIdx][7]) || 0) - amount);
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