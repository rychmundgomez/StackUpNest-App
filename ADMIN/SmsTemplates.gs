// StackUp Nest — SmsTemplates.gs (Admin project)
// Every SMS the admin dashboard sends is worded HERE. To change or add a
// wording, edit the matching sms_* function below. Callers in AdminPortal.gs
// only collect the figures and pass them in; sending, logging and failure
// tracking stay in _sendSms() (AdminEmailService.gs).
//
// Most templates return one of several phrasings picked at random with
// _pickVariant([...]). Keep the SAME facts (amounts, dates, loan ID) in every
// variant of a template, and keep messages short (an SMS over 160 characters is
// billed as more than one).
//
// This file only builds text. It must not read sheets or send anything.

// ── Members and money in ──────────────────────────────────────────────────

function sms_welcome_(p) {
  var formData = p.formData, memberId = p.memberId;
  return _pickVariant_([
        'Welcome, ' + formData.name + '! Your membership is approved. Your Member ID is ' + memberId +
          '. Monthly target: GHS ' + (parseFloat(formData.monthlyTarget)||0).toFixed(2) +
          '. Log in at ' + MEMBER_PORTAL_URL + ' with your phone number and this ID, then change it to your own PIN when you first sign in. Keep it private.',
        'Hi ' + formData.name + ', you\'re now a StackUp Nest member! Member ID: ' + memberId +
          '. Your monthly target is GHS ' + (parseFloat(formData.monthlyTarget)||0).toFixed(2) +
          '. Sign in at ' + MEMBER_PORTAL_URL + ' with your phone number and this ID, and set your own PIN straight away. Do not share it.',
        formData.name + ', membership approved! Your Member ID is ' + memberId +
          ' (monthly target: GHS ' + (parseFloat(formData.monthlyTarget)||0).toFixed(2) + '). Log in at ' +
          MEMBER_PORTAL_URL + ' with your phone number and this ID, then change it to your own PIN on first login. Keep it private.'
      ]);
}

function sms_contributionReceipt_(p) {
  var amount = p.amount, contribId = p.contribId, formData = p.formData;
  return _pickVariant_([
          'Contribution of GHS ' + amount.toFixed(2) + ' received via ' + formData.paymentMethod +
            ' on ' + _fmtDate_(formData.date) + ' (Ref: ' + contribId + '). Thank you!',
          'We\'ve received your GHS ' + amount.toFixed(2) + ' contribution (' + formData.paymentMethod +
            ', ' + _fmtDate_(formData.date) + '). Ref: ' + contribId + '. Thanks for saving with us!',
          'GHS ' + amount.toFixed(2) + ' contribution recorded on ' + _fmtDate_(formData.date) +
            ' via ' + formData.paymentMethod + ' (Ref: ' + contribId + '). Keep it up!'
        ]);
}

function sms_loanIssued_(p) {
  var formData = p.formData, loanId = p.loanId, memberName = p.memberName, principal = p.principal, totalRepayable = p.totalRepayable;
  return _pickVariant_([
          'Hi ' + memberName + ', loan ' + loanId + ' for GHS ' + principal.toFixed(2) + ' has been issued. ' +
            'Total repayable (with interest): GHS ' + totalRepayable.toFixed(2) + ', due ' + _fmtDate_(formData.dueDate) + '.',
          memberName + ', your loan ' + loanId + ' of GHS ' + principal.toFixed(2) + ' is confirmed. You will repay GHS ' +
            totalRepayable.toFixed(2) + ' in total by ' + _fmtDate_(formData.dueDate) + '.',
          'Loan ' + loanId + ' (GHS ' + principal.toFixed(2) + ') has been disbursed to you. Total repayable is GHS ' +
            totalRepayable.toFixed(2) + ', due on ' + _fmtDate_(formData.dueDate) + '. Thank you.'
        ]);
}

function sms_loanRescheduled_(p) {
  var loanId = p.loanId, newTxt = p.newTxt, oldTxt = p.oldTxt, rsBal = p.rsBal, rsName = p.rsName;
  return _pickVariant_([
          'Hi ' + rsName + ', the due date for your loan ' + loanId + ' has been moved from ' + oldTxt + ' to ' + newTxt + '. Balance: GHS ' + rsBal + '.',
          'Hi ' + rsName + ', good news: your loan ' + loanId + ' now falls due on ' + newTxt + ' instead of ' + oldTxt + '. Balance: GHS ' + rsBal + '.',
          'Dear ' + rsName + ', we have rescheduled loan ' + loanId + '. The new due date is ' + newTxt + ' (it was ' + oldTxt + '). Balance: GHS ' + rsBal + '.'
        ]);
}

function sms_loanTopUp_(p) {
  var add = p.add, loanId = p.loanId, nBal = p.nBal, tuDue = p.tuDue, tuName = p.tuName;
  return _pickVariant_([
          'Hi ' + tuName + ', GHS ' + add.toFixed(2) + ' has been added to your loan ' + loanId + '. New balance: GHS ' + nBal.toFixed(2) + ', due ' + tuDue + '.',
          'Hi ' + tuName + ', your loan ' + loanId + ' has been topped up by GHS ' + add.toFixed(2) + '. You now owe GHS ' + nBal.toFixed(2) + ', due ' + tuDue + '.',
          'Dear ' + tuName + ', we have added GHS ' + add.toFixed(2) + ' to loan ' + loanId + '. The balance is now GHS ' + nBal.toFixed(2) + ' and the due date is ' + tuDue + '.'
        ]);
}

function sms_autoPenalty_(p) {
  var balance = p.balance, loanId = p.loanId, penAmt = p.penAmt, row = p.row, graceDays = p.graceDays;
  return _pickVariant_([
            'A Loan Default penalty of GHS ' + penAmt.toFixed(2) + ' has been applied to loan ' + loanId +
              ' (was due ' + _fmtDate_(row[10]) + ', ' + graceDays + '-day grace period has now passed). Outstanding balance is now GHS ' +
              (balance + penAmt).toFixed(2) + '. Please repay as soon as possible.',
            'Loan ' + loanId + ' was due ' + _fmtDate_(row[10]) + ' and the grace period has now passed — a penalty of GHS ' +
              penAmt.toFixed(2) + ' has been added. You now owe GHS ' + (balance + penAmt).toFixed(2) + '. Please settle this soon.',
            'Heads up: loan ' + loanId + ' missed its ' + _fmtDate_(row[10]) + ' due date and its grace period, so a GHS ' +
              penAmt.toFixed(2) + ' penalty was applied. Outstanding balance: GHS ' + (balance + penAmt).toFixed(2) + '. Please repay promptly.'
          ]);
}

function sms_repaymentRecorded_(p) {
  var amtPaidNum = p.amtPaidNum, formData = p.formData, newBal = p.newBal, repayId = p.repayId;
  return _pickVariant_([
          'Payment received: GHS ' + amtPaidNum.toFixed(2) + ' towards loan ' + formData.loanId + ' (Ref: ' + repayId + '). ' +
            (newBal<=0 ? 'This loan is now fully paid off. Thank you!' : 'Remaining balance: GHS ' + newBal.toFixed(2) + '.'),
          'Thanks! Your GHS ' + amtPaidNum.toFixed(2) + ' repayment on loan ' + formData.loanId + ' has been recorded (Ref: ' + repayId + '). ' +
            (newBal<=0 ? 'Your loan is now fully settled.' : 'You still owe GHS ' + newBal.toFixed(2) + '.'),
          'We\'ve recorded your GHS ' + amtPaidNum.toFixed(2) + ' payment on loan ' + formData.loanId + ' (Ref: ' + repayId + '). ' +
            (newBal<=0 ? 'Loan fully repaid — thank you!' : 'Outstanding balance: GHS ' + newBal.toFixed(2) + '.')
        ]);
}

function sms_repaymentApplied_(p) {
  var amountPaid = p.amountPaid, loanId = p.loanId, newBal = p.newBal, repaymentId = p.repaymentId;
  return _pickVariant_([
      'Payment received: GHS ' + amountPaid.toFixed(2) + ' towards loan ' + loanId + ' (Ref: ' + repaymentId + '). ' +
        (newBal <= 0 ? 'This loan is now fully paid off. Thank you!' : 'Remaining balance: GHS ' + newBal.toFixed(2) + '.'),
      'Thanks! Your GHS ' + amountPaid.toFixed(2) + ' repayment on loan ' + loanId + ' has been recorded (Ref: ' + repaymentId + '). ' +
        (newBal <= 0 ? 'Your loan is now fully settled.' : 'You still owe GHS ' + newBal.toFixed(2) + '.'),
      'We\'ve recorded your GHS ' + amountPaid.toFixed(2) + ' payment on loan ' + loanId + ' (Ref: ' + repaymentId + '). ' +
        (newBal <= 0 ? 'Loan fully repaid — thank you!' : 'Outstanding balance: GHS ' + newBal.toFixed(2) + '.')
    ]);
}

function sms_installmentConfirmation_(p) {
  var amountPaid = p.amountPaid, loanId = p.loanId, newBal = p.newBal, row = p.row;
  return _pickVariant_([
          'Payment received: GHS ' + amountPaid.toFixed(2) + ' (installment ' + row[3] + ') towards loan ' + loanId + '. ' +
            (newBal<=0 ? 'This loan is now fully paid off. Thank you!' : 'Remaining balance: GHS ' + newBal.toFixed(2) + '.'),
          'Thanks! Installment ' + row[3] + ' (GHS ' + amountPaid.toFixed(2) + ') on loan ' + loanId + ' has been recorded. ' +
            (newBal<=0 ? 'Your loan is now fully settled.' : 'You still owe GHS ' + newBal.toFixed(2) + '.')
        ]);
}

function sms_installmentReminder_(p) {
  var ir = p.ir;
  return _pickVariant_([
          'Reminder: installment ' + ir.n + ' of loan ' + ir.loan + ', GHS ' + ir.amt + ', is due ' + ir.due + '. Please arrange payment. Thank you.',
          'Hi, installment ' + ir.n + ' of your loan ' + ir.loan + ' (GHS ' + ir.amt + ') falls due on ' + ir.due + '. Please make your payment on time. Thank you.',
          'Friendly reminder: GHS ' + ir.amt + ' for installment ' + ir.n + ' of loan ' + ir.loan + ' is due on ' + ir.due + '. Kindly pay by then. Thank you.'
        ]);
}

function sms_penaltyNotice_(p) {
  var formData = p.formData, penAmount = p.penAmount, penId = p.penId, penReason = p.penReason;
  return _pickVariant_([
        'A ' + formData.penaltyType + ' penalty of GHS ' + penAmount.toFixed(2) +
          ' has been applied to your account on ' + _fmtDate_(formData.date) + '. ' + penReason + '(Ref: ' + penId + ').',
        'A ' + formData.penaltyType + ' penalty of GHS ' + penAmount.toFixed(2) +
          ' was recorded on ' + _fmtDate_(formData.date) + '. ' + penReason + '(Ref: ' + penId + ').',
        'Please note: a ' + formData.penaltyType + ' penalty of GHS ' + penAmount.toFixed(2) +
          ' (Ref: ' + penId + ') was applied on ' + _fmtDate_(formData.date) + '. ' + penReason
      ]);
}

function sms_applicationRejected_(p) {
  var appId = p.appId, name = p.name, reviewDate = p.reviewDate;
  return _pickVariant_([
          'Hi ' + name + ', your membership application (' + appId + ') reviewed on ' + _fmtDate_(reviewDate) +
            ' was not approved this time. Contact an admin if you have questions.',
          'Hi ' + name + ', after review on ' + _fmtDate_(reviewDate) + ', your application (' + appId +
            ') was not approved this time. Feel free to contact an admin.',
          name + ', your membership application (' + appId + ') was reviewed on ' + _fmtDate_(reviewDate) +
            ' and not approved. Reach out to an admin with any questions.'
        ]);
}

function sms_cashoutCalculated_(p) {
  var year = p.year; p = p.p;
  return _pickVariant_([
              'Hi ' + p.name + ', your ' + year + ' year-end cashout has been calculated: net payout GHS ' +
                p.netPayout.toFixed(2) + '. You will be notified once it is paid out.',
              p.name + ', your ' + year + ' StackUp Nest cashout is ready: GHS ' + p.netPayout.toFixed(2) +
                ' net payout. Distribution will be confirmed separately.',
              'Your ' + year + ' cashout has been recorded — net payout GHS ' + p.netPayout.toFixed(2) +
                '. We\'ll let you know once it\'s been paid out.'
            ]);
}

function sms_cashoutDistributed_(p) {
  var cName = p.cName, payout = p.payout, year = p.year;
  return _pickVariant_([
            'Hi ' + cName + ', your ' + year + ' StackUp Nest cashout of GHS ' + payout.toFixed(2) + ' has been distributed. Thank you for saving with us!',
            cName + ', your ' + year + ' net payout of GHS ' + payout.toFixed(2) + ' has now been paid out. Thanks for being part of StackUp Nest!',
            'Your ' + year + ' cashout (GHS ' + payout.toFixed(2) + ') has been distributed. Congratulations, and thank you for saving with us!'
          ]);
}

// ── Loan reminders, penalties and default interest ───────────────────────────

// Daily warning while a loan is inside its grace period (before any penalty).
function sms_graceWarning_(p) {
  var mi = p.mi, loanId = p.loanId, balance = p.balance, row = p.row, daysOverdue = p.daysOverdue, due = p.due, graceDays = p.graceDays;
  var graceEnd = _fmtDate_(new Date(due.getTime() + graceDays * 86400000));
  var dTxt = daysOverdue + ' day' + (daysOverdue === 1 ? '' : 's');
  var graceMsg = (daysOverdue < graceDays)
    ? _pickVariant_([
      'Hi ' + mi.name + ', loan ' + loanId + ' (balance GHS ' + balance.toFixed(2) + ') was due on ' +
        _fmtDate_(row[10]) + ' and is now ' + dTxt + ' overdue. You have a grace period until ' + graceEnd + ' to settle before a late penalty applies.',
      'Hi ' + mi.name + ', loan ' + loanId + ' is ' + dTxt + ' past its ' + _fmtDate_(row[10]) + ' due date (balance GHS ' + balance.toFixed(2) +
        '). Please pay by ' + graceEnd + ', the end of your grace period, to avoid a late penalty.',
      'Dear ' + mi.name + ', a reminder that loan ' + loanId + ' (GHS ' + balance.toFixed(2) + ' outstanding) was due ' + _fmtDate_(row[10]) +
        '. Settle it by ' + graceEnd + ' and no late penalty will be charged.',
      mi.name + ', your loan ' + loanId + ' is now ' + dTxt + ' overdue with GHS ' + balance.toFixed(2) + ' outstanding. A late penalty applies after ' + graceEnd + ', so please pay before then.'
    ])
    : _pickVariant_([
      'Hi ' + mi.name + ', reminder: loan ' + loanId + ' (balance GHS ' + balance.toFixed(2) + ') is now ' +
        graceDays + ' days overdue — today is the last day of the grace period. A late penalty will be applied from tomorrow if this is not settled today.',
      'Hi ' + mi.name + ', today is the last day of your grace period for loan ' + loanId + ' (GHS ' + balance.toFixed(2) +
        '). Please pay today; from tomorrow a late penalty will be added.',
      'Dear ' + mi.name + ', final day to avoid a penalty: loan ' + loanId + ' is ' + graceDays + ' days overdue with GHS ' + balance.toFixed(2) +
        ' outstanding. Pay today, or a late penalty applies from tomorrow.'
    ]);
  return graceMsg;
}

// Repeating reminder (every 3 days) once the grace period is over.
function sms_overdueEscalation_(p) {
  var loanId = p.loanId, daysOverdue = p.daysOverdue, balance = p.balance, escPenAmt = p.escPenAmt, escInt = p.escInt, escTotal = p.escTotal, escRate = p.escRate, escNextAmt = p.escNextAmt, escPrincipal = p.escPrincipal, escNextDate = p.escNextDate;
  var escOwed = 'Loan balance GHS ' + balance.toFixed(2) +
    (escPenAmt > 0 ? ' + penalty GHS ' + escPenAmt.toFixed(2) : '') +
    (escInt > 0 ? ' + unpaid interest GHS ' + escInt.toFixed(2) : '') +
    ' = GHS ' + escTotal.toFixed(2) + ' total owed.';
  var escNext = escNextDate
    ? ' Another ' + escRate + '% interest (GHS ' + escNextAmt.toFixed(2) + ' on the outstanding loan amount of GHS ' + escPrincipal.toFixed(2) +
      ') will be added on ' + _fmtDate_(escNextDate) + ' if unpaid.'
    : '';
  var escTail = _pickVariant_([
    ' Please settle as soon as possible.',
    ' Please make arrangements to repay immediately.',
    ' Kindly clear this at your earliest convenience.',
    ' Please contact us if you would like to discuss a repayment plan.'
  ]);
  var escLead = _pickVariant_([
    'Loan ' + loanId + ' is now ' + daysOverdue + ' days overdue. ',
    'Follow-up on loan ' + loanId + ', ' + daysOverdue + ' days past its due date. ',
    'Urgent: loan ' + loanId + ' remains unpaid ' + daysOverdue + ' days after its due date. ',
    'Reminder: loan ' + loanId + ' has been overdue for ' + daysOverdue + ' days. '
  ]);
  return escLead + escOwed + escNext + escTail;
}

// Sent once per loan when a default-interest charge posts.
function sms_defaultInterestNotice_(p) {
  var first = p.first, loanId = p.loanId, added = p.added, rate = p.rate, accrued = p.accrued, totalDue = p.totalDue, balance = p.balance, penalty = p.penalty, next = p.next, tz = p.tz;
  var addedTxt = 'GHS ' + added.toFixed(2);
  var rateTxt = rate ? ' (' + rate + '% of the outstanding principal)' : '';
  var splitTxt = 'loan balance GHS ' + balance.toFixed(2) + ' + penalty GHS ' + penalty.toFixed(2) + ' + default interest GHS ' + accrued.toFixed(2);
  var nextTxt = next ? ' Another charge follows on ' + Utilities.formatDate(next, tz, 'dd MMM yyyy') + ' if it stays unpaid.' : '';
  var msg = _pickVariant_([
    'Hi ' + first + ', your loan ' + loanId + ' is still unpaid, so default interest of ' + addedTxt + rateTxt + ' has been added. Default interest so far: GHS ' + accrued.toFixed(2) +
      '. Total outstanding: GHS ' + totalDue.toFixed(2) + ' (' + splitTxt + ').' + nextTxt + ' Please pay as soon as you can. — StackUp Nest',
    'Hi ' + first + ', loan ' + loanId + ' is still unpaid, so a further ' + addedTxt + ' default interest was added today' + rateTxt + '. Accrued so far: GHS ' + accrued.toFixed(2) +
      '. You now owe GHS ' + totalDue.toFixed(2) + ' in total (' + splitTxt + ').' + nextTxt + ' Please settle soon. — StackUp Nest',
    'Dear ' + first + ', because loan ' + loanId + ' remains unpaid, ' + addedTxt + ' default interest has been added' + rateTxt + '. Default interest to date is GHS ' + accrued.toFixed(2) +
      ', and the amount outstanding is GHS ' + totalDue.toFixed(2) + ' (' + splitTxt + ').' + nextTxt + ' Kindly pay as soon as possible. — StackUp Nest',
    first + ', notice for loan ' + loanId + ': it is still unpaid and ' + addedTxt + ' more default interest has been charged' + rateTxt + '. Interest so far: GHS ' + accrued.toFixed(2) +
      '. To clear the loan you need GHS ' + totalDue.toFixed(2) + ' (' + splitTxt + ').' + nextTxt + ' Please make a payment today. — StackUp Nest'
  ]);
  return msg;
}

// Sent 7 days before the next default-interest charge.
function sms_defaultInterestReminder7_(p) {
  var first = p.first, who = p.who, tg = p.tg, nextChargeStr = p.nextChargeStr, figures = p.figures;
  return _pickVariant_([
        'Hi ' + first + ', ' + who + ' is still unpaid. If it remains unpaid, a further ' + tg.rate + '% default interest will be added on the outstanding principal on ' + nextChargeStr + ' — that\'s in 7 days.' + figures + ' Please repay to avoid this. - StackUp Nest',
        'Hi ' + first + ', ' + who + ' is still unpaid. A further ' + tg.rate + '% default interest will be added on ' + nextChargeStr + ' (7 days from now) unless it is paid.' + figures + ' Please settle before then. - StackUp Nest',
        'Dear ' + first + ', a week from now (' + nextChargeStr + '), another ' + tg.rate + '% default interest will be charged on the outstanding principal of ' + who + ' if it is still unpaid.' + figures + ' Please arrange payment. - StackUp Nest',
        'Hi ' + first + ', early notice: ' + who + ' remains unpaid, and ' + tg.rate + '% default interest will be charged on the outstanding principal on ' + nextChargeStr + ' (7 days away).' + figures + ' Paying now avoids it. - StackUp Nest'
      ]);
}

// Sent 3 days before the next default-interest charge.
function sms_defaultInterestReminder3_(p) {
  var first = p.first, who = p.who, tg = p.tg, nextChargeStr = p.nextChargeStr, figures = p.figures;
  return _pickVariant_([
        'Hi ' + first + ', a reminder: ' + who + ' is still unpaid. ' + tg.rate + '% default interest will be added on the outstanding principal on ' + nextChargeStr + ' — that\'s in 3 days.' + figures + ' Please arrange repayment. - StackUp Nest',
        'Hi ' + first + ', only 3 days left: ' + who + ' is still unpaid and ' + tg.rate + '% default interest will be added on ' + nextChargeStr + '.' + figures + ' Please pay before then. - StackUp Nest',
        'Dear ' + first + ', this is a reminder that ' + who + ' remains unpaid. On ' + nextChargeStr + ' (in 3 days) another ' + tg.rate + '% default interest will be charged on the outstanding principal.' + figures + ' Kindly make a payment. - StackUp Nest',
        'Hi ' + first + ', final reminder: ' + who + ' is unpaid, and ' + tg.rate + '% default interest lands on ' + nextChargeStr + ' (3 days from now).' + figures + ' Please repay today to avoid it. - StackUp Nest'
      ]);
}

// Loan application approved / not approved.
function sms_loanDecision_(p) {
  var decision = p.decision, loanAmtStr = p.loanAmtStr, repayDate = p.repayDate, reviewNote = p.reviewNote;
  var loanDecMsg;
  if (decision === 'Approved') {
    loanDecMsg = _pickVariant_([
      'Your loan application (GHS ' + loanAmtStr + ') has been approved. Repayment due: ' + repayDate + '. Funds will be disbursed shortly.',
      'Good news — your GHS ' + loanAmtStr + ' loan application was approved! Repayment is due ' + repayDate + '. Funds are on the way.',
      'Your loan request for GHS ' + loanAmtStr + ' has been approved. Please note the repayment date: ' + repayDate + '. Disbursement coming shortly.'
    ]);
  } else if (reviewNote) {
    loanDecMsg = 'Your loan application (GHS ' + loanAmtStr + ') was not approved. Reason: ' + reviewNote;
  } else {
    loanDecMsg = _pickVariant_([
      'Your loan application (GHS ' + loanAmtStr + ') has been rejected. Contact an admin if you have questions.',
      'Your GHS ' + loanAmtStr + ' loan application was not approved this time. Reach out to an admin for more details.',
      'Unfortunately your loan request for GHS ' + loanAmtStr + ' was declined. Please contact an admin if you have questions.'
    ]);
  }
  return loanDecMsg;
}

// Dividend payout recorded.
function sms_dividendPayout_(p) {
  var mrow = p.mrow, year = p.year, amt = p.amt, id = p.id;
  return 'Hi ' + String(mrow[1]).split(' ')[0] + ', your ' + year + ' dividend payout of GHS ' + amt.toFixed(2) + ' has been recorded (Ref: ' + id + '). Thank you for saving with us. - StackUp Nest';
}

// 1-day / 3-day reminder before a loan or instalment falls due.
function sms_dueReminder_(p) {
  var first = p.first, it = p.it, when = p.when;
  return 'Hi ' + first + ', a friendly reminder: ' + it.what + ' is due ' + when + '. Amount to pay: GHS ' + it.amount.toFixed(2) + '. Paying on time helps you avoid penalties. - StackUp Nest';
}

// ── Agreement signing ───────────────────────────────────────────────────────
function sms_signRequest_(p) {
  var no = p.agreementNo ? ' (' + p.agreementNo + ')' : '';
  return _pickVariant_([
    'Hi ' + p.name + ', StackUp Nest has a loan agreement' + no + ' for you to sign as ' + p.role + '. Read and sign here: ' + p.link + ' The link expires in ' + p.days + ' days.',
    p.name + ', please review and sign your StackUp Nest loan agreement' + no + ' as ' + p.role + ': ' + p.link + ' (valid for ' + p.days + ' days).'
  ]);
}
function sms_adminOtp_(p) {
  return 'StackUp Nest admin code: ' + p.code + '. It expires in 10 minutes. Never share this code with anyone. If you did not ask for it, ignore this message.';
}
function sms_adminInvite_(p) {
  return 'Hi ' + p.first + ', you have been added as a StackUp Nest admin. Open the Admin Dashboard, tap "First time here? Activate your account" and enter this number to create your login.';
}
function sms_adminReset_(p) {
  return 'Hi ' + p.first + ', ' + p.by + ' reset your StackUp Nest admin PIN. Open the Admin Dashboard and tap "Forgot your PIN or password?" to set a new one. If this is unexpected, tell another admin.';
}
function sms_signOtp_(p) {
  var msg = 'StackUp Nest signing code: ' + p.code + '. It expires in ' + p.minutes + ' minutes. Never share this code with anyone.';
  // Last line lets Android/Chrome (and iOS) fill the code in by itself: "@<site host> #<code>".
  if (p.host) msg += '\n\n@' + p.host + ' #' + p.code;
  return msg;
}
