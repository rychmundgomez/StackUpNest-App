// AdminPortal (part 05): Contributions, loans, rescheduling and top-ups.
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── Contributions ────────────────────────────────────────────────────────────

function recordContribution(sessionToken, formData) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  var adminName = _admin.name;
  // The duplicate check runs inside the lock, so a double-click cannot slip a
  // second copy past it while the first is still being written.
  return _locked_(function() {
    if (!formData.confirmDuplicate) {
      var dup = _findDuplicate_('contribution', formData);
      if (dup) return { success: false, duplicate: true, error: dup.text };
    }
    var r = _recordContributionCore_(formData, adminName);
    if (r.success) _pushUndo_(adminName, 'contribution', [r.contributionId],
      'Contribution of GHS ' + (parseFloat(formData.amount) || 0).toFixed(2) + ' for ' + (formData.memberName || formData.memberId));
    return r;
  }, []);
}

// Core logic, reused by recordContributionList() per member without
// re-checking the session token each time.
function _recordContributionCore_(formData, adminName) {
  try {
    // Validate BEFORE writing anything. Previously parseFloat() ran unchecked,
    // so a blank or non-numeric amount wrote NaN into the ledger and into the
    // member's savings balance, and texted the member "GHS NaN".
    var amount   = _money_(formData.amount, 'Contribution amount');
    var memberId = String(formData.memberId || '').trim();
    if (!memberId) return { success: false, error: 'Select a member.' };
    if (!_memberIndex_()[memberId]) return { success: false, error: 'Member ' + memberId + ' was not found.' };
    _ledgerDate_(formData.date, 'Contribution date');
    var memberName = _getMemberNameById_(memberId) || formData.memberName || memberId;

    return _withLock_(function() {
      var contribId = _autoId_('CONTRIBUTIONS', 'CON-', 1);
      _getSheet_('CONTRIBUTIONS').appendRow([
        contribId, formData.date, memberId, memberName,
        amount, formData.paymentMethod, formData.notes || '',
        adminName, false, ''
      ]);
      _invalidateMemberIndex_();
      _adjustMemberBalance_(memberId, 'totalContributions', amount, false);
      var email = _getMemberEmail_(memberId);
      if (email) {
        try {
          sendContributionReceiptEmail_({ email:email, name:memberName,
            memberId:memberId, contributionId:contribId, date:_fmtDate_(formData.date),
            amount:amount, paymentMethod:formData.paymentMethod, notes:formData.notes });
        } catch(e) { _logEmailFailure_('Contribution Receipt', email, memberId, e.message); }
      }
      var contribPhone = _getMemberPhone_(memberId);
      if (contribPhone) {
        _sendSms_(contribPhone, sms_contributionReceipt_({amount: amount, contribId: contribId, formData: formData}), 'Contribution Receipt', memberId, adminName);
      }
      _logAction_('CONTRIBUTION', contribId + ' — ' + memberName + ' GHS ' + amount.toFixed(2), adminName);
      try { _settleReferrals_(); } catch (re) { Logger.log('Referral settle error: ' + re.message); }
      _invalidateDashboardCache_();
      return { success: true, contributionId: contribId };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function voidContribution(sessionToken, contributionId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'CONTRIBUTIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('CONTRIBUTIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a contribution.' };
    }
    return _withLock_(function() {
      var sheet = _getSheet_('CONTRIBUTIONS');
      var data  = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === contributionId) {
          if (data[i][8] === true || data[i][8] === 'TRUE') {
            return { success: false, error: 'This contribution has already been voided.' };
          }
          var memberId = data[i][2];
          var amount   = parseFloat(data[i][4]) || 0;

          sheet.getRange(i + 1, 9).setValue(true);
          sheet.getRange(i + 1, 10).setValue(reason);

          _adjustMemberBalance_(memberId, 'totalContributions', -amount, true);

          _logAction_('CONTRIBUTION_VOIDED', contributionId + ' — ' + data[i][3] +
            ' GHS ' + amount.toFixed(2) + ' | Reason: ' + reason, adminName);
          _invalidateDashboardCache_();
          return { success: true };
        }
      }
      return { success: false, error: 'Contribution not found.' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function sendCustomEmail(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    var subject    = payload.subject || '';
    var body       = payload.body   || '';
    var recipients = payload.recipients || [];

    if (!subject || !body || !recipients.length) {
      return { success: false, error: 'Missing subject, body or recipients.' };
    }

    var groupName = _getSetting_('Group Name') || 'StackUp Nest';
    var sent = 0, failed = 0;

    // Rate limit: max 50 per call (Gmail quota protection)
    var batch = recipients.slice(0, 50);

    batch.forEach(function(r) {
      if (!r.email) { failed++; return; }
      try {
        var firstName = String(r.name || '').split(' ')[0] || 'Member';
        var htmlBody = _wrapEmail_(
          '<p style="font-family:Arial,sans-serif;font-size:14px;color:#444;">Hi ' +
          firstName + ',</p>' +
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#444;line-height:1.6;">' +
          body +
          '</div>' +
          _emailDivider_()
        );

        GmailApp.sendEmail(r.email, subject, '', {
          name:     'StackUp Nest',
          htmlBody: htmlBody,
          from:     'stackupnest@gmail.com'
        });
        sent++;
        _logCommunication_('Email', r.name || r.email, String(r.id||'').indexOf('NM-') === 0 ? 'Non-Member' : 'Member',
          r.email, subject, body, 'Custom Email', adminName);
      } catch(e) {
        failed++;
        _logEmailFailure_('Custom Email', r.email, r.id, e.message);
      }
    });

    _logAction_('CUSTOM_EMAIL_SENT',
      'Subject: "' + subject + '" · ' + sent + ' sent, ' + failed + ' failed · Recipients: ' +
      batch.map(function(r){ return r.name + ' (' + r.id + ')'; }).join(', '), adminName);

    return { success: true, sent: sent, failed: failed };
  } catch(err) {
    return { success: false, error: err.message };
  }
}

// ── Loans ────────────────────────────────────────────────────────────────────
// Equal principal installments, interest on the declining balance each
// period, last installment absorbs rounding. Mirrored in the Member Portal
// project's MemberPortal.gs (separate projects — keep both in sync).
// Adds whole months, clamping to the last day of the target month, so a loan
// issued on 31 Jan falls due on 28/29 Feb rather than rolling into March.
function _addMonths_(start, n) {
  var d = new Date(start), day = d.getDate();
  d.setDate(1);
  d.setMonth(d.getMonth() + n);
  var last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
  d.setDate(Math.min(day, last));
  return d;
}

function _buildRepaymentSchedule_(principal, tenureMonths, startDate) {
  principal    = _money_(principal, 'Loan principal');
  tenureMonths = parseInt(tenureMonths, 10);
  if (!tenureMonths || tenureMonths < 1) throw new Error('Tenure must be at least 1 month.'); // guards a divide-by-zero below
  if (!_safeDate_(startDate)) throw new Error('The loan start date is not valid.');
  var rateSetting = parseFloat(_getSetting_('Interest Rate Default %'));
  var monthlyRate = (isNaN(rateSetting) ? 10 : rateSetting) / 100;
  var balance = principal;
  var principalPerInstallment = Math.round((principal / tenureMonths) * 100) / 100;
  var schedule = [];
  var totalInterest = 0, totalPrincipal = 0;
  var tz = Session.getScriptTimeZone();

  for (var n = 1; n <= tenureMonths; n++) {
    var periodStart = _addMonths_(startDate, n - 1);
    var dueDate      = _addMonths_(startDate, n);
    var periodEnd    = new Date(dueDate); periodEnd.setDate(periodEnd.getDate() - 1);

    var interest = Math.round(balance * monthlyRate * 100) / 100;
    var principalPay = (n === tenureMonths) ? Math.round(balance * 100) / 100 : principalPerInstallment;
    var totalPayable = Math.round((interest + principalPay) * 100) / 100;
    balance = Math.round((balance - principalPay) * 100) / 100;
    if (n === tenureMonths) balance = 0;

    totalInterest += interest;
    totalPrincipal += principalPay;

    schedule.push({
      installment:      n,
      periodStart:      Utilities.formatDate(periodStart, tz, 'yyyy-MM-dd'),
      periodEnd:        Utilities.formatDate(periodEnd, tz, 'yyyy-MM-dd'),
      dueDate:          Utilities.formatDate(dueDate, tz, 'yyyy-MM-dd'),
      interest:         interest,
      principal:        principalPay,
      totalPayable:     totalPayable,
      remainingBalance: balance
    });
  }

  return {
    principal:      principal,
    monthlyRate:    monthlyRate * 100,
    tenureMonths:   tenureMonths,
    schedule:       schedule,
    totalInterest:  Math.round(totalInterest * 100) / 100,
    totalPrincipal: Math.round(totalPrincipal * 100) / 100,
    totalRepayment: Math.round((principal + totalInterest) * 100) / 100
  };
}

// Client-facing "Generate Payment Schedule" for the Issue Loan form.
function calculateRepaymentScheduleAdmin(sessionToken, principal, tenureMonths, startDate) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };
  var p = parseFloat(principal) || 0;
  var t = parseInt(tenureMonths, 10) || 0;
  if (p <= 0) return { success: false, error: 'Enter a loan amount first.' };
  if (t < 1 || t > 5) return { success: false, error: 'Tenure must be between 1 and 5 months.' };
  return { success: true, data: _buildRepaymentSchedule_(p, t, _safeDate_(startDate) || new Date()) };
}

function issueLoan(sessionToken, formData) {
  var _a = _requireAdminSession_(sessionToken);
  var r = _issueLoanImpl_(sessionToken, formData);
  if (_a && r && r.success && r.loanId) _pushUndo_(_a.name, 'loan', [r.loanId],
    'Loan ' + r.loanId + ' of GHS ' + (parseFloat(formData.principal || formData.amount) || 0).toFixed(2));
  return r;
}

function _issueLoanImpl_(sessionToken, formData) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    return _withLock_(function() {
      var loanId         = _autoId_('LOANS', 'LN-', 1);
      // Unvalidated parseFloat() here used to let NaN reach the LOANS row, the
      // member's loanBalance and the disbursement SMS ("loan for GHS NaN").
      var principal      = _money_(formData.principal, 'Loan principal');
      var interestRate   = _money_(formData.interestRate, 'Interest rate', { allowZero: true, max: 100 });
      var repaymentMethod= (formData.repaymentMethod === 'Monthly Split') ? 'Monthly Split' : 'One-Time';
      var tenureMonths   = repaymentMethod === 'Monthly Split' ? (parseInt(formData.tenureMonths,10)||0) : 0;
      var schedule       = null;
      if (repaymentMethod === 'Monthly Split') {
        if (tenureMonths < 1 || tenureMonths > 5) {
          return { success: false, error: 'Monthly Split tenure must be between 1 and 5 months.' };
        }
        schedule = _buildRepaymentSchedule_(principal, tenureMonths, _safeDate_(formData.dateIssued) || new Date());
      }
      var interestAmt    = schedule ? schedule.totalInterest  : Math.round(principal * (interestRate / 100) * 100) / 100;
      var totalRepayable = schedule ? schedule.totalRepayment : principal + interestAmt;
      var dueDate         = schedule ? schedule.schedule[schedule.schedule.length-1].dueDate : formData.dueDate;
      // For a Monthly Split loan the schedule is built from the SETTINGS rate,
      // not the rate posted by the client - persist the rate actually used so
      // the stored rate and stored interest can never disagree, and so
      // regenerating the schedule later can't drift from the signed agreement.
      if (schedule) interestRate = schedule.monthlyRate;
      if (!schedule) {
        var dueCheck = _safeDate_(formData.dueDate);
        if (!dueCheck) return { success: false, error: 'A valid due date is required for a One-Time loan.' };
        var issuedCheck = _safeDate_(formData.dateIssued) || new Date();
        if (dueCheck < issuedCheck) return { success: false, error: 'The due date cannot be before the date issued.' };
      }
      var isNonMember    = formData.isNonMember === true || formData.isNonMember === 'true';
      var memberId       = isNonMember ? _upsertNonMemberContact_(formData, adminName) : formData.memberId;
      var memberName     = isNonMember ? formData.nonMemberName : formData.memberName;
      var notes;
      if (isNonMember) {
        var guarantorNote;
        if (formData.guarantorType === 'member' && formData.guarantorId) {
          guarantorNote = 'Guarantor: ' + _getMemberNameById_(formData.guarantorId) + ' (' + formData.guarantorId + ').';
        } else if (formData.guarantorType === 'custom' && formData.guarantorName) {
          guarantorNote = 'Guarantor (not a group member): ' + formData.guarantorName + ', Phone: ' + (formData.guarantorPhone || 'N/A') + '.';
        } else {
          guarantorNote = 'Guarantor: Not yet added — use "Add Guarantor" on this loan in the Loans tab to set one.';
        }
        notes = 'Non-Member Loan. Phone: ' + (formData.nonMemberPhone || 'N/A') + '. ' + guarantorNote;
      } else {
        notes = formData.notes || '';
      }
      if (formData.agreementRef) {
        notes += (notes ? ' ' : '') + 'Agreement Ref: ' + formData.agreementRef + '.';
      }

      {
        // Runs for members AND non-members now - previously non-member loans
        // skipped this entirely, so one contact could stack unlimited loans.
        var loansData = _getSheet_('LOANS').getDataRange().getValues();
        for (var li = 1; li < loansData.length; li++) {
          if (String(loansData[li][2]).trim() === String(memberId).trim()) {
            var loanStatus = String(loansData[li][11] || '');
            if (loanStatus === 'Active' || loanStatus === 'Partial' || loanStatus === 'Overdue') {
              return { success: false,
                error: 'This borrower already has an outstanding loan (' + loansData[li][0] +
                  ', balance: GHS ' + (parseFloat(loansData[li][9]) || 0).toFixed(2) +
                  '). The existing loan must be fully repaid before a new one can be issued.' };
            }
          }
        }
      }

      if (!isNonMember) {
        var _mRow = _memberIndex_()[String(formData.memberId || '').trim()];
        if (!_mRow) return { success: false, error: 'Member ' + formData.memberId + ' was not found.' };
        var memberContrib = _heldSavings_(formData.memberId);
        var _rawLimitPct = parseFloat(_getSetting_('Loan Limit %'));
        var limitPct     = isNaN(_rawLimitPct) ? 0.8 : _rawLimitPct / 100;
        var loanLimit  = memberContrib * limitPct;
        // Was `if (loanLimit > 0 && ...)`, which SKIPPED the check entirely for
        // members with zero contributions - the least eligible borrowers faced
        // no limit at all. Now the limit always applies when one is configured.
        if (limitPct > 0 && totalRepayable > loanLimit) {
          return { success: false,
            error: 'Total repayable (GHS ' + totalRepayable.toFixed(2) + ') exceeds the ' +
              (limitPct * 100) + '% loan limit of GHS ' + loanLimit.toFixed(2) +
              ' for this member (savings held: GHS ' + memberContrib.toFixed(2) + ').' +
              (memberContrib <= 0 ? ' This member has no recorded contributions yet, so they have no borrowing capacity.' : '') };
        }
      }

      _getSheet_('LOANS').appendRow([
        loanId, formData.dateIssued, memberId, memberName,
        principal, interestRate, interestAmt, totalRepayable, 0, totalRepayable,
        dueDate, 'Active', notes, '', '', '', '', repaymentMethod, tenureMonths || ''
      ]);
      if (formData.agreementRef) _linkAgreementToLoan_(formData.agreementRef, loanId, memberId, memberName);

      if (schedule) {
        // One ID scan + one batched write, instead of _autoId() (a sheet read)
        // and appendRow() (a round-trip) per installment.
        var mspSheet = _getSheet_('MONTHLY_SPLIT_PAYMENTS');
        var schedBase = parseInt(String(_autoId_('MONTHLY_SPLIT_PAYMENTS', 'SCH-', 1)).substring(4), 10) || 1;
        var mspRows = schedule.schedule.map(function(inst, k) {
          return [
            'SCH-' + String(schedBase + k).padStart(3, '0'), loanId, memberId, inst.installment,
            inst.periodStart, inst.periodEnd, inst.dueDate,
            inst.interest, inst.principal, inst.totalPayable, inst.remainingBalance,
            'Pending', '', '', ''
          ];
        });
        if (mspRows.length) {
          mspSheet.getRange(mspSheet.getLastRow() + 1, 1, mspRows.length, mspRows[0].length).setValues(mspRows);
        }
      }

      // Mark the source application as Issued. Prefer the explicit appId
      // (set via the "Issue Loan" quick-link); fall back to the member's
      // most recent Approved application with a matching principal.
      if (!isNonMember) {
        try {
          var laSheet = _getSheet_('LOAN APPLICATIONS');
          var laData  = laSheet.getDataRange().getValues();
          var matchedRow = -1;
          var appIdWasGiven = !!formData.appId;

          // Only trust an appId that belongs to this member and is still
          // Approved — guards against a stale appId marking the wrong
          // application as Issued.
          if (appIdWasGiven) {
            for (var ai = 1; ai < laData.length; ai++) {
              if (String(laData[ai][0]) === String(formData.appId) &&
                  String(laData[ai][2]) === String(formData.memberId) &&
                  laData[ai][7] === 'Approved') { matchedRow = ai; break; }
            }
          }

          // Only guess by member+amount when no appId was given at all.
          // A given-but-invalid appId leaves applications untouched.
          if (matchedRow === -1 && !appIdWasGiven) {
            var bestDate = null;
            for (var aj = 1; aj < laData.length; aj++) {
              var rowMemberId = String(laData[aj][2]);
              var rowStatus   = laData[aj][7];
              var rowAmount   = parseFloat(laData[aj][4]) || 0;
              if (rowMemberId !== formData.memberId) continue;
              if (rowStatus !== 'Approved') continue;
              if (Math.abs(rowAmount - principal) > 0.01) continue;
              var rowDate = _safeDate_(laData[aj][1]);
              if (!bestDate || (rowDate && rowDate > bestDate)) {
                bestDate = rowDate;
                matchedRow = aj;
              }
            }
          }

          if (matchedRow !== -1) {
            laSheet.getRange(matchedRow + 1, 8).setValue('Issued');
          }
        } catch(e) { Logger.log('Could not update loan application status: ' + e.message); }
      }

      if (!isNonMember) {
        _invalidateMemberIndex_();
        _adjustMemberBalance_(formData.memberId, 'loanBalance', totalRepayable, false);
        var email2 = _getMemberEmail_(formData.memberId);
        if (email2) {
          try {
            sendLoanDisbursementEmail_({ email:email2, name:formData.memberName,
              memberId:formData.memberId, loanId:loanId, principal:principal,
              interestRate:interestRate, interestAmount:interestAmt,
              totalRepayable:totalRepayable, dueDate:_fmtDate_(formData.dueDate) });
          } catch(e) { _logEmailFailure_('Loan Disbursement', email2, formData.memberId, e.message); }
        }
      }
      // SMS goes out for both members and non-members — it's the only
      // channel a non-member has on file.
      var loanContact = _getLoanContactInfo_(memberId);
      if (loanContact && loanContact.phone) {
        _sendSms_(loanContact.phone, sms_loanIssued_({formData: formData, loanId: loanId, memberName: memberName, principal: principal, totalRepayable: totalRepayable}), 'Loan Disbursement', memberId, adminName);
      }
      _logAction_('LOAN_ISSUED', loanId + ' — ' + memberName + ' GHS ' + principal.toFixed(2) +
        (isNonMember ? ' (Non-Member)' : ''), adminName);
      _invalidateDashboardCache_();
      return { success: true, loanId: loanId, memberId: memberId };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

// Attaches a guarantor to a non-member loan issued with "Add Later".
// Replaces the placeholder Notes text with the same guarantor format
// (and "contact of record only" language) issueLoan() uses.
// ── Loan rescheduling and top-up ─────────────────────────────────────────────
// Both act on an existing outstanding One-Time loan, keep the loan row, the
// member's loanBalance and the audit trail in step, and need the LOANS
// permission. Monthly Split loans have an installment ledger and are refused.
function _loanForChange_(data, loanId) {
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(loanId || '').trim()) return i;
  }
  return -1;
}
function _loanChangeCheck_(row) {
  var st = String(row[11] || '');
  if (st !== 'Active' && st !== 'Partial' && st !== 'Overdue') return 'Only an outstanding loan can be changed (this one is ' + (st || 'unknown') + ').';
  if (String(row[17] || '') === 'Monthly Split') return 'This is a Monthly Split loan. Its installments are fixed by the agreement, so it cannot be rescheduled or topped up here.';
  return '';
}
function _isoDay_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function _noteAppend_(old, line) { return (old ? String(old) + ' ' : '') + line; }

function rescheduleLoan(sessionToken, loanId, newDueDate, reason) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    return _withLock_(function() {
      var sheet = _getSheet_('LOANS'), data = sheet.getDataRange().getValues();
      var i = _loanForChange_(data, loanId);
      if (i === -1) return { success: false, error: 'Loan ' + loanId + ' was not found.' };
      var row = data[i], bad = _loanChangeCheck_(row);
      if (bad) return { success: false, error: bad };
      var nd = _safeDate_(newDueDate);
      if (!nd) return { success: false, error: 'Pick a valid new due date.' };
      var issued = _safeDate_(row[1]), oldDue = _safeDate_(row[10]);
      if (issued && nd < issued) return { success: false, error: 'The new due date cannot be before the date the loan was issued.' };
      if (oldDue && _isoDay_(nd) === _isoDay_(oldDue)) return { success: false, error: 'That is already the due date.' };
      var why = String(reason || '').replace(/\s+/g, ' ').trim().slice(0, 140);
      if (!why) return { success: false, error: 'Give a short reason for the change.' };
      var today = new Date(); today.setHours(0, 0, 0, 0);
      var paid = parseFloat(row[8]) || 0;
      var oldStatus = String(row[11]);
      var newStatus = oldStatus;
      if (oldStatus === 'Overdue' && nd >= today) newStatus = paid > 0 ? 'Partial' : 'Active';
      var oldTxt = _fmtDate_(row[10]), newTxt = _fmtDate_(nd);
      sheet.getRange(i + 1, 11).setValue(_isoDay_(nd));
      if (newStatus !== oldStatus) sheet.getRange(i + 1, 12).setValue(newStatus);
      // Restart the overdue-notice schedule from the new due date.
      if (nd >= today) sheet.getRange(i + 1, 17).setValue('');
      sheet.getRange(i + 1, 13).setValue(_noteAppend_(row[12], 'Rescheduled ' + _fmtDate_(new Date()) + ': due ' + oldTxt + ' to ' + newTxt + ' (' + why + ') by ' + _admin.name + '.'));
      var contact = _getLoanContactInfo_(String(row[2]).trim());
      if (contact && contact.phone) {
        var rsBal = (parseFloat(row[9]) || 0).toFixed(2), rsName = row[3] || '';
        _sendSms_(contact.phone, sms_loanRescheduled_({loanId: loanId, newTxt: newTxt, oldTxt: oldTxt, rsBal: rsBal, rsName: rsName}), 'Loan Rescheduled', row[2], _admin.name);
      }
      _logAction_('LOAN_RESCHEDULED', loanId + ' — due ' + oldTxt + ' to ' + newTxt + ' (' + why + ')', _admin.name);
      _invalidateDashboardCache_();
      return { success: true, loanId: loanId, dueDate: newTxt, status: newStatus,
        note: (parseFloat(row[9]) > 0 && oldStatus === 'Overdue') ? 'Penalties and default interest already charged are kept; use Penalties to waive them if needed.' : '' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function topUpLoan(sessionToken, loanId, amount, interestRate, newDueDate, reason) {
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    return _withLock_(function() {
      var sheet = _getSheet_('LOANS'), data = sheet.getDataRange().getValues();
      var i = _loanForChange_(data, loanId);
      if (i === -1) return { success: false, error: 'Loan ' + loanId + ' was not found.' };
      var row = data[i], bad = _loanChangeCheck_(row);
      if (bad) return { success: false, error: bad };
      var add = _money_(amount, 'Top-up amount');
      var rate = (interestRate === '' || interestRate === null || interestRate === undefined)
        ? (parseFloat(row[5]) || 0) : _money_(interestRate, 'Interest rate', { allowZero: true, max: 100 });
      var why = String(reason || '').replace(/\s+/g, ' ').trim().slice(0, 140);
      if (!why) return { success: false, error: 'Give a short reason for the top-up.' };
      var today = new Date(); today.setHours(0, 0, 0, 0);
      var nd = null;
      if (newDueDate) {
        nd = _safeDate_(newDueDate);
        if (!nd) return { success: false, error: 'The new due date is not valid.' };
        if (nd < today) return { success: false, error: 'The new due date cannot be in the past.' };
      }
      var oldStatus = String(row[11]);
      if (oldStatus === 'Overdue' && !nd) return { success: false, error: 'This loan is overdue. Set a new due date with the top-up (or reschedule it first).' };

      var principal = parseFloat(row[4]) || 0, interest = parseFloat(row[6]) || 0;
      var total = parseFloat(row[7]) || 0, paid = parseFloat(row[8]) || 0, bal = parseFloat(row[9]) || 0;
      var addInterest = Math.round(add * rate) / 100;
      var addTotal = Math.round((add + addInterest) * 100) / 100;
      var nPrincipal = Math.round((principal + add) * 100) / 100;
      var nInterest = Math.round((interest + addInterest) * 100) / 100;
      var nTotal = Math.round((total + addTotal) * 100) / 100;
      var nBal = Math.round((bal + addTotal) * 100) / 100;
      var nRate = nPrincipal > 0 ? Math.round(nInterest / nPrincipal * 10000) / 100 : rate;

      var memberId = String(row[2]).trim(), isNM = memberId.indexOf('NM-') === 0;
      if (!isNM) {
        var m = _memberIndex_()[memberId];
        if (!m) return { success: false, error: 'Member ' + memberId + ' was not found.' };
        var contrib = _heldSavings_(memberId);
        var rawPct = parseFloat(_getSetting_('Loan Limit %'));
        var limitPct = isNaN(rawPct) ? 0.8 : rawPct / 100;
        var limit = contrib * limitPct;
        if (limitPct > 0 && nTotal > limit) {
          return { success: false, error: 'After the top-up the total repayable would be GHS ' + nTotal.toFixed(2) +
            ', above this member\'s ' + (limitPct * 100) + '% loan limit of GHS ' + limit.toFixed(2) + '.' };
        }
      }

      sheet.getRange(i + 1, 5, 1, 6).setValues([[nPrincipal, nRate, nInterest, nTotal, paid, nBal]]);
      var newStatus = oldStatus;
      if (nd) {
        sheet.getRange(i + 1, 11).setValue(_isoDay_(nd));
        sheet.getRange(i + 1, 17).setValue('');
        if (oldStatus === 'Overdue') newStatus = paid > 0 ? 'Partial' : 'Active';
      }
      if (newStatus !== oldStatus) sheet.getRange(i + 1, 12).setValue(newStatus);
      sheet.getRange(i + 1, 13).setValue(_noteAppend_(row[12], 'Top-up ' + _fmtDate_(new Date()) + ': +GHS ' + add.toFixed(2) + ' principal at ' + rate + '% (+GHS ' + addTotal.toFixed(2) + ' repayable)' + (nd ? ', new due date ' + _fmtDate_(nd) : '') + ' (' + why + ') by ' + _admin.name + '.'));
      if (!isNM) {
        _invalidateMemberIndex_();
        _adjustMemberBalance_(memberId, 'loanBalance', addTotal, false);
      }
      var contact = _getLoanContactInfo_(memberId);
      if (contact && contact.phone) {
        var tuName = row[3] || '', tuDue = nd ? _fmtDate_(nd) : _fmtDate_(row[10]);
        _sendSms_(contact.phone, sms_loanTopUp_({add: add, loanId: loanId, nBal: nBal, tuDue: tuDue, tuName: tuName}), 'Loan Top-up', memberId, _admin.name);
      }
      _logAction_('LOAN_TOPUP', loanId + ' — +GHS ' + add.toFixed(2) + ' at ' + rate + '% (' + why + ')', _admin.name);
      _invalidateDashboardCache_();
      return { success: true, loanId: loanId, added: add, addedRepayable: addTotal, newBalance: nBal, newTotal: nTotal, status: newStatus };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function setLoanGuarantor() { return _locked_(_setLoanGuarantor_unlocked_, arguments); }
function _setLoanGuarantor_unlocked_(sessionToken, loanId, guarantorType, guarantorIdOrName, guarantorPhone) {
  // Changes the recorded guarantor on a loan - a lending decision, not data entry.
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var sheet = _getSheet_('LOANS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === loanId) {
        var guarantorNote;
        if (guarantorType === 'member') {
          if (!guarantorIdOrName) return { success: false, error: 'Please select a guarantor.' };
          guarantorNote = 'Guarantor: ' + _getMemberNameById_(guarantorIdOrName) + ' (' + guarantorIdOrName + ').';
        } else if (guarantorType === 'custom') {
          if (!guarantorIdOrName || !guarantorPhone) return { success: false, error: 'Guarantor name and phone are required.' };
          guarantorNote = 'Guarantor (not a group member): ' + guarantorIdOrName + ', Phone: ' + guarantorPhone + '.';
        } else {
          return { success: false, error: 'Unknown guarantor type.' };
        }

        var notes = String(data[i][12] || '');
        var placeholder = /Guarantor: Not yet added[^.]*\./;
        notes = placeholder.test(notes) ? notes.replace(placeholder, guarantorNote) : (notes ? notes + ' ' : '') + guarantorNote;
        sheet.getRange(i + 1, 13).setValue(notes);

        // Refresh the NON_MEMBERS contact's Guarantor Name directly by ID
        // (not via _upsertNonMemberContact, which matches by phone).
        var memberId = data[i][2];
        if (String(memberId).indexOf('NM-') === 0) {
          try {
            var nmSheet = _getSheet_('NON_MEMBERS');
            var nmData  = nmSheet.getDataRange().getValues();
            for (var j = 1; j < nmData.length; j++) {
              if (nmData[j][0] === memberId) {
                var gName = guarantorType === 'member' ? _getMemberNameById_(guarantorIdOrName) : guarantorIdOrName + ' (custom)';
                nmSheet.getRange(j + 1, 4).setValue(gName);
                break;
              }
            }
          } catch (e) { /* NON_MEMBERS sheet not present — non-fatal */ }
        }

        _logAction_('GUARANTOR_SET', 'Loan ' + loanId + ': ' + guarantorNote, _admin.name);
        return { success: true };
      }
    }
    return { success: false, error: 'Loan not found.' };
  } catch (err) { return { success: false, error: err.message }; }
}

function voidLoan(sessionToken, loanId, reason) {
  try {
    var _admin = _requirePermission_(sessionToken, 'LOANS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;
    if (!reason || !String(reason).trim()) {
      return { success: false, error: 'A reason is required to void a loan.' };
    }
    return _withLock_(function() {
      var sheet = _getSheet_('LOANS');
      var data  = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === loanId) {
          if (data[i][11] === 'Voided') {
            return { success: false, error: 'This loan has already been voided.' };
          }
          var amountRepaid = parseFloat(data[i][8]) || 0;
          if (amountRepaid > 0) {
            return { success: false, error: 'This loan already has repayments recorded against it, ' +
              'so it can\'t be safely voided automatically. Use Balance Correction on the member ' +
              'instead, and adjust the loan\'s notes manually to record what happened.' };
          }
          var memberId       = data[i][2];
          var totalRepayable = parseFloat(data[i][7]) || 0;
          var isNonMember     = String(memberId).indexOf('NM-') === 0;

          sheet.getRange(i + 1, 12).setValue('Voided');
          sheet.getRange(i + 1, 14).setValue(reason);

          // Voiding a Monthly Split loan used to leave its MONTHLY_SPLIT_PAYMENTS
          // rows on 'Pending', so the installments kept showing in the tab and
          // resendInstallmentReminder() kept chasing a cancelled loan.
          try {
            var mspS = _ss_().getSheetByName('MONTHLY_SPLIT_PAYMENTS');
            if (mspS && mspS.getLastRow() > 1) {
              var mspD = mspS.getDataRange().getValues();
              for (var mi2 = 1; mi2 < mspD.length; mi2++) {
                if (String(mspD[mi2][1]).trim() === String(loanId).trim() && mspD[mi2][11] !== 'Paid') {
                  mspS.getRange(mi2 + 1, 12).setValue('Voided');
                }
              }
            }
          } catch (e) { Logger.log('Could not void installment rows for ' + loanId + ': ' + e.message); }

          // The loan never existed, so its unpaid auto "Loan Default" penalty
          // and unpaid default-interest charges go with it. Paid ones are kept:
          // that money was received and is handled case by case.
          try {
            var penS = _getSheet_('PENALTIES'), penD = penS.getDataRange().getValues();
            for (var pv = 1; pv < penD.length; pv++) {
              if (penD[pv][4] === 'Loan Default' && penD[pv][6] === 'Unpaid' &&
                  String(penD[pv][7]) === ('Auto-applied: Loan ' + loanId + ' overdue')) {
                penS.getRange(pv + 1, 7).setValue('Voided');
                penS.getRange(pv + 1, 9).setValue('Loan ' + loanId + ' voided: ' + reason);
              }
            }
            var diS = _ss_().getSheetByName('LOAN_DEFAULT_INTEREST');
            if (diS && diS.getLastRow() > 1) {
              var diD = diS.getDataRange().getValues();
              for (var dv = 1; dv < diD.length; dv++) {
                if (String(diD[dv][2]) === String(loanId) && diD[dv][10] !== 'Paid' && diD[dv][10] !== 'Voided') {
                  diS.getRange(dv + 1, 11).setValue('Voided');
                }
              }
            }
          } catch (e) { Logger.log('Could not void charges for ' + loanId + ': ' + e.message); }

          if (isNonMember) {
            _syncNonMemberContactStatus_(memberId, 'Voided');
          }

          if (!isNonMember) {
            _adjustMemberBalance_(memberId, 'loanBalance', -totalRepayable, true);

            // Revert the source application back to Approved so it isn't
            // stuck at "Issued" for a voided loan. Same match logic as issueLoan().
            try {
              var laSheet = _getSheet_('LOAN APPLICATIONS');
              var laData  = laSheet.getDataRange().getValues();
              var principalAtVoid = parseFloat(data[i][4]) || 0;
              var matchedRow = -1;
              var bestDate = null;
              for (var ak = 1; ak < laData.length; ak++) {
                if (String(laData[ak][2]) !== memberId) continue;
                if (laData[ak][7] !== 'Issued') continue;
                if (Math.abs((parseFloat(laData[ak][4]) || 0) - principalAtVoid) > 0.01) continue;
                var rowDate = _safeDate_(laData[ak][1]);
                if (!bestDate || (rowDate && rowDate > bestDate)) {
                  bestDate = rowDate;
                  matchedRow = ak;
                }
              }
              if (matchedRow !== -1) {
                laSheet.getRange(matchedRow + 1, 8).setValue('Approved');
                laSheet.getRange(matchedRow + 1, 11).setValue(
                  (laData[matchedRow][10] ? laData[matchedRow][10] + ' | ' : '') +
                  'Loan ' + loanId + ' was voided: ' + reason
                );
              }
            } catch (e) { Logger.log('Could not revert application status on void: ' + e.message); }
          }

          _logAction_('LOAN_VOIDED', loanId + ' — ' + data[i][3] +
            ' GHS ' + totalRepayable.toFixed(2) + ' | Reason: ' + reason, adminName);
          _invalidateDashboardCache_();
          return { success: true };
        }
      }
      return { success: false, error: 'Loan not found.' };
    });
  } catch (err) { return { success: false, error: err.message }; }
}

function _autoNonMemberId_() {
  var max = 0;
  function scan(sheetName, col) {
    var sheet = _ss_().getSheetByName(sheetName);
    if (!sheet) return;
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var v = String(data[i][col]);
      if (v.indexOf('NM-') === 0) {
        var n = parseInt(v.replace('NM-',''),10);
        if (!isNaN(n) && n > max) max = n;
      }
    }
  }
  scan('LOANS', 2);       // Member ID column on existing loan rows
  scan('NON_MEMBERS', 0); // NonMember ID column, in case a contact was added with no loan yet
  return 'NM-' + String(max + 1).padStart(3, '0');
}

// Looks up a NON_MEMBERS contact by phone, refreshing details if found or
// creating a new row otherwise — called from issueLoan() so NON_MEMBERS
// stays in sync automatically.
// Syncs NON_MEMBERS.Status with their loan's status — called from every
// place a loan's status changes. No-op (never throws) if there's no
// matching non-member row.
function _syncNonMemberContactStatus_(memberId, status) {
  try {
    if (String(memberId).indexOf('NM-') !== 0) return;
    var sheet = _getSheet_('NON_MEMBERS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === memberId) {
        sheet.getRange(i + 1, 7).setValue(status); // column G = Status
        return;
      }
    }
  } catch (e) {
    Logger.log('_syncNonMemberContactStatus failed for ' + memberId + ': ' + e.message);
  }
}

function _upsertNonMemberContact_(formData, adminName) {
  var sheet = _getSheet_('NON_MEMBERS');
  var data  = sheet.getDataRange().getValues();
  var phone = _normalizePhone_(formData.nonMemberPhone || '');
  var name  = formData.nonMemberName || '';
  var guarantorName = '';
  if (formData.guarantorType === 'member' && formData.guarantorId) {
    guarantorName = _getMemberNameById_(formData.guarantorId);
  } else if (formData.guarantorType === 'custom' && formData.guarantorName) {
    guarantorName = formData.guarantorName + ' (custom)';
  }
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  if (phone) {
    for (var i = 1; i < data.length; i++) {
      if (_normalizePhone_(String(data[i][2])) === phone) {
        var rowNum = i + 1;
        // Refresh name/guarantor on each new loan — a changed detail is
        // more likely a correction than a different person.
        sheet.getRange(rowNum, 2).setValue(name);
        if (guarantorName) sheet.getRange(rowNum, 4).setValue(guarantorName);
        sheet.getRange(rowNum, 7).setValue('Active');
        return data[i][0];
      }
    }
  }

  var nonMemberId = _autoNonMemberId_();
  sheet.appendRow([
    nonMemberId, name, formData.nonMemberPhone || '', guarantorName, today, adminName, 'Active', ''
  ]);
  return nonMemberId;
}

// Non-member contacts for the SMS Center recipient picker — no email,
// non-members are SMS-only.
function getNonMemberContacts(sessionToken) {
  // Full name + phone list of non-member borrowers.
  var _admin = _requirePermission_(sessionToken, 'LOANS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('LOANS') };
  if (!_admin) return { success: false, sessionExpired: true };
  try {
    var data = _getSheet_('NON_MEMBERS').getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        id:     data[i][0],
        name:   data[i][1],
        phone:  data[i][2],
        status: data[i][6] || 'Active'
      });
    }
    return { success: true, contacts: out };
  } catch (err) { return { success: false, error: err.message }; }
}

// Bulk SMS to non-member contacts, mirroring sendCustomEmail()'s shape.
function sendCustomSms(sessionToken, payload) {
  try {
    var _admin = _requirePermission_(sessionToken, 'COMMUNICATIONS');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('COMMUNICATIONS') };
    if (!_admin) return { success: false, sessionExpired: true };
    var adminName = _admin.name;

    var message    = (payload.message || '').trim();
    var recipients = payload.recipients || [];

    if (!message) return { success: false, error: 'Please write a message.' };
    if (!recipients.length) return { success: false, error: 'Please select at least one recipient.' };
    if (message.length > 459) return { success: false, error: 'Message is too long (max ~3 SMS segments, 459 characters).' };

    // Same rate-limit reasoning as sendCustomEmail: cap a single click so
    // it can't silently burn through the whole Arkesel SMS balance.
    var batch = recipients.slice(0, 50);
    var sent = 0, failed = 0;
    batch.forEach(function(r) {
      if (!r.phone) { failed++; return; }
      var res = _sendSms_(r.phone, message, 'Bulk SMS', r.id, adminName);
      if (res.success) sent++; else failed++;
    });

    _logAction_('CUSTOM_SMS_SENT',
      sent + ' sent, ' + failed + ' failed. "' + message.substring(0, 60) + (message.length > 60 ? '…' : '') + '"', adminName);

    return { success: true, sent: sent, failed: failed };
  } catch (err) { return { success: false, error: err.message }; }
}

function getDefaultInterestRate(sessionToken) {
  if (!_requireAdminSession_(sessionToken)) return { success: false, sessionExpired: true };
  return _getDefaultInterestRateCore_();
}
function _getDefaultInterestRateCore_() {
  var raw = parseFloat(_getSetting_('Interest Rate Default %'));
  return { rate: isNaN(raw) ? 10 : raw };
}

function getDefaultPenaltyRate(sessionToken) {
  if (!_requireAdminSession_(sessionToken)) return { success: false, sessionExpired: true };
  return _getDefaultPenaltyRateCore_();
}
function _getDefaultPenaltyRateCore_() {
  var raw = parseFloat(_getSetting_('Penalty Rate %'));
  return { rate: isNaN(raw) ? 15 : raw };
}
