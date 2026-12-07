// ============================================================
// StackUp Nest — Triggers.gs  (Main Project)
// Installable and time-driven triggers.
// Run installTriggers() once after deploying the Main Project.
// ============================================================

// ── Install all triggers (run once) ─────────────────────────────────────────

function installTriggers() {
  _assertPrivilegedContext_('installTriggers');
  // Remove existing triggers to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(function(t) { ScriptApp.deleteTrigger(t); });

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Sheet change trigger
  ScriptApp.newTrigger('onSheetEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  // Daily loan reminders — 7–8am
  ScriptApp.newTrigger('runDailyLoanReminders')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();

  // Daily installment reminders (Monthly Split Payment loans) — 7–8am
  ScriptApp.newTrigger('runDailyInstallmentReminders')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();

  // Weekly savings reminders — every Monday 7–8am
  ScriptApp.newTrigger('runWeeklySavingsReminders')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(7)
    .create();

  // MoMo reconciler — hourly; settles payments whose browser closed early
  ScriptApp.newTrigger('reconcileMomoPayments')
    .timeBased()
    .everyHours(1)
    .create();

  // Monthly late contribution penalties — 11th of each month 7–8am
  ScriptApp.newTrigger('runMonthlyLateContributionPenalties')
    .timeBased()
    .onMonthDay(11)
    .atHour(7)
    .create();

  // Contribution reminders by SMS (3 days before the due day, on the due day,
  // and a behind-target nudge later in the month) — 8–9am daily; each kind
  // sends at most once per member per month.
  ScriptApp.newTrigger('runContributionReminders')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();

  Logger.log('All StackUp Nest triggers installed.');
}

// ── Sheet edit dispatcher ────────────────────────────────────────────────────

function onSheetEdit(e) {
  _assertTriggerContext_(e, 'onSheetEdit');
  if (!e) return;
  var sheet  = e.range.getSheet();
  var name   = sheet.getName();
  var col    = e.range.getColumn();
  var row    = e.range.getRow();
  if (row < 2) return; // skip header row

  // Trigger: new row appended to CONTRIBUTIONS
  if (name === 'CONTRIBUTIONS' && col === 1 && e.value && String(e.value).indexOf('CON-') === 0) {
    _handleNewContribution_(sheet, row);
  }

  // Trigger: new row appended to PENALTIES (status = Unpaid)
  if (name === 'PENALTIES' && col === 1 && e.value && String(e.value).indexOf('PEN-') === 0) {
    _handleNewPenalty_(sheet, row);
  }

  // Loan application decisions are NOT handled here — reviewLoanApplication()
  // in AdminPortal.gs already sends the decision email directly, and this
  // installable trigger also fired for that edit, double-sending it. Left
  // empty on purpose; don't re-add an email send here.

  // Trigger: LOANS column L (status) changes — update member loan balance
  if (name === 'LOANS' && col === 12) {
    _handleLoanStatusChange_(sheet, row);
  }
}

// ── Sheet trigger handlers ───────────────────────────────────────────────────

function _handleNewContribution_(sheet, row) {
  try {
    var rowData = sheet.getRange(row, 1, 1, 8).getValues()[0];
    var memberId = rowData[2];
    var memberInfo = _getMemberByIdFromSheet_(memberId);
    if (!memberInfo || !memberInfo.email) return;

    sendContributionReceiptEmail_({
      email:          memberInfo.email,
      name:           memberInfo.name,
      memberId:       memberId,
      contributionId: rowData[0],
      date:           _formatDate_(rowData[1]),
      amount:         rowData[4],
      paymentMethod:  rowData[5],
      notes:          rowData[6]
    });
  } catch (err) {
    Logger.log('_handleNewContribution error: ' + err.message);
  }
}

function _handleNewPenalty_(sheet, row) {
  try {
    var rowData = sheet.getRange(row, 1, 1, 8).getValues()[0];
    var memberId = rowData[2];
    var memberInfo = _getMemberByIdFromSheet_(memberId);
    if (!memberInfo || !memberInfo.email) return;

    sendPenaltyNotificationEmail_({
      email:       memberInfo.email,
      name:        memberInfo.name,
      memberId:    memberId,
      penaltyId:   rowData[0],
      date:        _formatDate_(rowData[1]),
      penaltyType: rowData[4],
      amount:      rowData[5],
      notes:       rowData[7]
    });
  } catch (err) {
    Logger.log('_handleNewPenalty error: ' + err.message);
  }
}

function _handleLoanStatusChange_(sheet, row) {
  try {
    var rowData = sheet.getRange(row, 1, 1, 12).getValues()[0];
    var memberId = rowData[2];
    var balance  = parseFloat(rowData[9]) || 0;
    // Loan voiding is handled by voidLoan() in AdminPortal.gs, which
    // already writes the reversed balance directly. Skip touching the
    // balance here to avoid double-counting if both paths fire.
    if (rowData[11] === 'Voided') return;
    _updateMemberLoanBalance_(memberId, balance);
  } catch (err) {
    Logger.log('_handleLoanStatusChange error: ' + err.message);
  }
}

// ── Time-driven: Daily Loan Reminders ────────────────────────────────────────
// One-Time loans only — Monthly Split loans get per-installment reminders
// from runDailyInstallmentReminders() instead.
//
// Up to three reminders per loan (SMS and/or email): 7 days before, 3 days
// before, and on the due date. Overdue handling (penalty + escalation SMS)
// is a separate job in AdminPortal.gs.
//
// Columns O/P/T on LOANS make each reminder idempotent.

function runDailyLoanReminders(e) {
  _assertTriggerContext_(e, 'runDailyLoanReminders');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var loansSheet = ss.getSheetByName('LOANS');
  if (!loansSheet) return;

  var today = new Date();
  today.setHours(0, 0, 0, 0);

  var loansData = loansSheet.getDataRange().getValues();

  for (var i = 1; i < loansData.length; i++) {
    if (_overBudget_('runDailyLoanReminders')) break;
    var row    = loansData[i];
    var loanId = row[0];
    var status = row[11];
    if (status === 'Paid' || status === 'Voided') continue;
    if (row[17] === 'Monthly Split') continue; // handled by the installment job instead

    var memberId = row[2];
    var contact  = _getLoanContact_(memberId);
    if (!contact || (!contact.phone && !contact.email)) continue;

    var dueDate = _safeTriggerDate_(row[10]);
    if (!dueDate) continue;

    var sevenDayDate = new Date(dueDate.getTime() - 7 * 86400000);
    var threeDayDate = new Date(dueDate.getTime() - 3 * 86400000);

    var sevenSent   = row[14] === true || row[14] === 'TRUE';
    var threeSent   = row[15] === true || row[15] === 'TRUE';
    var dueDateSent = row[19] === true || row[19] === 'TRUE';

    var loanInfo = {
      loanId:   loanId,
      memberId: memberId,
      balance:  parseFloat(row[9]) || 0,
      dueDate:  _formatDate_(row[10])
    };

    // >= rather than === : if a day's run is ever skipped entirely (a
    // trigger misfire, a mid-loop error, execution time-out), the exact-day
    // match would never come true again and that loan's reminder would be
    // silently lost forever. >= self-heals on the next run instead — each
    // one is still guarded by its own "already sent" flag, so nothing
    // double-sends, it just catches up instead of skipping.
    if (!sevenSent && today.getTime() >= sevenDayDate.getTime()) {
      _sendLoanReminder_(contact, loanInfo, 'seven');
      loansSheet.getRange(i + 1, 15).setValue(true);
    }

    if (!threeSent && today.getTime() >= threeDayDate.getTime()) {
      _sendLoanReminder_(contact, loanInfo, 'final');
      loansSheet.getRange(i + 1, 16).setValue(true);
    }

    if (!dueDateSent && today.getTime() >= dueDate.getTime()) {
      _sendLoanReminder_(contact, loanInfo, 'due');
      loansSheet.getRange(i + 1, 20).setValue(true);
    }
  }
}

// Sends one reminder through whichever channels the contact has. Never
// throws — one bad loan shouldn't stop the rest of the daily sweep.
function _sendLoanReminder_(contact, loanInfo, kind) {
  if (contact.phone) {
    try {
      var smsMsg;
      if (kind === 'due') {
        smsMsg = 'Hi ' + contact.name + ', loan ' + loanInfo.loanId + ' (balance GHS ' + loanInfo.balance.toFixed(2) +
          ') is due today, ' + loanInfo.dueDate + '. Please make your repayment today. Thank you.';
      } else if (kind === 'final') {
        smsMsg = 'Hi ' + contact.name + ', loan ' + loanInfo.loanId + ' (balance GHS ' + loanInfo.balance.toFixed(2) +
          ') is due on ' + loanInfo.dueDate + ' — that\'s in 3 days. Please arrange repayment. Thank you.';
      } else {
        smsMsg = 'Hi ' + contact.name + ', a reminder that loan ' + loanInfo.loanId + ' (balance GHS ' + loanInfo.balance.toFixed(2) +
          ') is due on ' + loanInfo.dueDate + ' — that\'s in 7 days. Thank you for staying on track.';
      }
      _sendSms_(contact.phone, smsMsg, 'Loan Reminder (' + kind + ')', loanInfo.memberId);
    } catch (err) {
      Logger.log('Loan reminder SMS failed for ' + loanInfo.memberId + ': ' + err.message);
    }
  }

  if (contact.email) {
    try {
      var emailData = {
        email:    contact.email,
        name:     contact.name,
        memberId: loanInfo.memberId,
        loanId:   loanInfo.loanId,
        balance:  loanInfo.balance,
        dueDate:  loanInfo.dueDate
      };
      if (kind === 'due' || kind === 'final') sendLoanReminder3Days_(emailData); else sendLoanMidpointReminder_(emailData);
    } catch (err) {
      Logger.log('Loan reminder email failed for ' + loanInfo.memberId + ': ' + err.message);
    }
  }
}

// ── Time-driven: Monthly Split installment reminders ────────────────────────
// 3 days before each installment's due date, plus marks it Overdue the day
// after if unpaid. Columns N/O on MONTHLY_SPLIT_PAYMENTS make this idempotent.
function runDailyInstallmentReminders(e) {
  _assertTriggerContext_(e, 'runDailyInstallmentReminders');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var mspSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
  if (!mspSheet) return;

  var today = new Date(); today.setHours(0, 0, 0, 0);
  var data = mspSheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (_overBudget_('runDailyInstallmentReminders')) break;
    var row = data[i];
    if (row[11] === 'Paid') continue;
    var dueDate = _safeTriggerDate_(row[6]);
    if (!dueDate) continue;

    // Mark overdue the day after due date, if still unpaid.
    if (row[11] !== 'Overdue' && dueDate.getTime() < today.getTime()) {
      mspSheet.getRange(i + 1, 12).setValue('Overdue');
    }

    var reminderSent = row[13] === true || row[13] === 'TRUE';
    if (reminderSent) continue;

    var threeDayDate = new Date(dueDate.getTime() - 3 * 86400000);
    // >= rather than === — see runDailyLoanReminders for why: an exact-day
    // match permanently loses the reminder if a single day's trigger run
    // doesn't fire. Already guarded above by `reminderSent`, so this only
    // ever fires once per installment either way.
    if (today.getTime() < threeDayDate.getTime()) continue;

    var contact = _getLoanContact_(row[2]);
    if (!contact) continue;
    var totalPayable = parseFloat(row[9]) || 0;

    if (contact.phone) {
      try {
        _sendSms_(contact.phone, 'Hi ' + contact.name + ', installment ' + row[3] + ' of loan ' + row[1] +
          ' (GHS ' + totalPayable.toFixed(2) + ') is due on ' + _formatDate_(row[6]) + ' — that\'s in 3 days. Please arrange payment. Thank you.',
          'Installment Reminder (3-day)', row[2]);
      } catch (err) { Logger.log('Installment reminder SMS failed for ' + row[2] + ': ' + err.message); }
    }
    if (contact.email) {
      try {
        sendLoanReminder3Days_({
          email: contact.email, name: contact.name, memberId: row[2],
          loanId: row[1] + ' (Installment ' + row[3] + ')', balance: totalPayable, dueDate: _formatDate_(row[6])
        });
      } catch (err) { Logger.log('Installment reminder email failed for ' + row[2] + ': ' + err.message); }
    }

    var todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    mspSheet.getRange(i + 1, 14).setValue(true);
    mspSheet.getRange(i + 1, 15).setValue(todayStr);
  }
}

// Member or non-member contact lookup, used only by the reminder job above.
function _getLoanContact_(memberId) {
  if (String(memberId).indexOf('NM-') === 0) {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('NON_MEMBERS');
    if (!sheet) return null;
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === memberId) return { name: data[i][1], phone: data[i][2], email: '' };
    }
    return null;
  }
  var m = _getMemberByIdFromSheet_(memberId);
  return m ? { name: m.name, phone: m.phone, email: m.email } : null;
}

// LOANS date cells can hold a real Date or a string — normalize both,
// return null for anything unparseable.
function _safeTriggerDate_(value) {
  if (!value) return null;
  var d = (value instanceof Date) ? new Date(value.getTime()) : new Date(value);
  if (isNaN(d.getTime())) return null;
  d.setHours(0, 0, 0, 0);
  return d;
}

// ── Time-driven: Weekly Savings Reminders ────────────────────────────────────

function runWeeklySavingsReminders(e) {
  _assertTriggerContext_(e, 'runWeeklySavingsReminders');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var membersSheet = ss.getSheetByName('MEMBERS');
  if (!membersSheet) return;

  var members = membersSheet.getDataRange().getValues();
  for (var i = 1; i < members.length; i++) {
    if (_overBudget_('runWeeklySavingsReminders')) break;
    var row = members[i];
    if (row[8] !== 'Active') continue;
    if (!row[4]) continue; // no email

    try {
      sendWeeklySavingsReminder_({
        name:              row[1],
        memberId:          row[0],
        email:             row[4],
        totalContributions:parseFloat(row[6]) || 0
      });
    } catch (err) {
      Logger.log('Weekly reminder error for ' + row[0] + ': ' + err.message);
    }
  }
}

// ── Time-driven: Monthly Late Contribution Penalties ─────────────────────────

function runMonthlyLateContributionPenalties(e) { _assertTriggerContext_(e, 'runMonthlyLateContributionPenalties'); return _locked_(_runMonthlyLateContributionPenalties_unlocked_, arguments); }
function _runMonthlyLateContributionPenalties_unlocked_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var membersSheet      = ss.getSheetByName('MEMBERS');
  var contributionsSheet= ss.getSheetByName('CONTRIBUTIONS');
  var penaltiesSheet    = ss.getSheetByName('PENALTIES');
  if (!membersSheet || !contributionsSheet || !penaltiesSheet) return;

  // Policy: monthly members have until the 10th to complete the PREVIOUS
  // month. Running on the 11th, the period checked is last month, and any
  // payment dated last month or 1st-10th of this month counts for it.
  var today  = new Date();
  var periodStart = new Date(today.getFullYear(), today.getMonth() - 1, 1);
  var graceEnd    = new Date(today.getFullYear(), today.getMonth(), CONTRIB_DUE_DAY, 23, 59, 59);
  var year   = periodStart.getFullYear();
  var month  = periodStart.getMonth(); // 0-based, the month being checked
  var periodLabel = Utilities.formatDate(periodStart, Session.getScriptTimeZone(), 'MMMM yyyy');

  var members = membersSheet.getDataRange().getValues();
  var contribs = contributionsSheet.getDataRange().getValues();
  var penalties = penaltiesSheet.getDataRange().getValues();
  var _rawLateRate = parseFloat(_getSetting_('Late Contribution Rate %'));
  var penaltyRate  = (_rawLateRate > 0) ? _rawLateRate / 100 : 0.10; // fallback: 10%

  for (var i = 1; i < members.length; i++) {
    var member = members[i];
    if (member[8] !== 'Active') continue;
    var memberId = member[0];

    // Members who joined after the month began weren't members for all of it.
    var joined = member[5] ? new Date(member[5]) : null;
    if (joined && !isNaN(joined.getTime()) && joined > periodStart) continue;

    // One penalty per member per month checked (matched on the notes label,
    // with the old "penalty dated in the same month" rule as a fallback).
    var alreadyPenalized = penalties.some(function(p) {
      if (p[2] !== memberId || p[4] !== 'Late Contribution' || p[6] === 'Voided') return false;
      if (String(p[7] || '').indexOf(periodLabel) !== -1) return true;
      var d = new Date(p[1]);
      return d.getFullYear() === today.getFullYear() && d.getMonth() === today.getMonth();
    });
    if (alreadyPenalized) continue;

    // Voided contributions don't count: a void means it never happened.
    var contributed = contribs.some(function(c) {
      if (c[2] !== memberId) return false;
      if (c[8] === true || c[8] === 'TRUE') return false;
      var d = new Date(c[1]);
      return !isNaN(d.getTime()) && d >= periodStart && d <= graceEnd;
    });
    if (contributed) continue;

    // Last known contribution amount, voided ones excluded for the same reason.
    var lastContribAmount = 0;
    for (var j = contribs.length - 1; j >= 1; j--) {
      if (contribs[j][2] === memberId && contribs[j][8] !== true && contribs[j][8] !== 'TRUE') {
        lastContribAmount = parseFloat(contribs[j][4]) || 0;
        break;
      }
    }
    // Penalty base is the member's own monthly target (MEMBERS col J); the last
    // payment is only a fallback when no target is set.
    var monthlyTarget = parseFloat(member[9]) || 0;
    var penaltyBase = monthlyTarget > 0 ? monthlyTarget : lastContribAmount;
    if (penaltyBase <= 0) continue;

    var penaltyAmount = Math.round(penaltyBase * penaltyRate * 100) / 100;
    var penId = _autoGenerateId_(penaltiesSheet, 'PENL-', 1); // own prefix: the Admin project numbers PEN- under a different lock
    var penDate = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');

    penaltiesSheet.appendRow([
      penId, penDate, memberId, member[1],
      'Late Contribution', penaltyAmount, 'Unpaid',
      'Auto-applied: No contribution recorded for ' + periodLabel
    ]);

    if (member[4]) {
      try {
        sendPenaltyNotificationEmail_({
          email:       member[4],
          name:        member[1],
          memberId:    memberId,
          penaltyId:   penId,
          date:        penDate,
          penaltyType: 'Late Contribution',
          amount:      penaltyAmount,
          notes:       'No contribution recorded for ' + periodLabel
        });
      } catch (err) {
        Logger.log('Monthly penalty email error for ' + memberId + ': ' + err.message);
      }
    }
  }
}

// ── Shared utilities used by triggers ────────────────────────────────────────

// Apps Script stops a run at 6 minutes. Each reminder costs an SMS call, so a
// growing member list would eventually be cut off mid-loop with no record.
// Loops stop cleanly at 5 minutes and log how far they got.
var _JOB_STARTED_AT = Date.now();
function _overBudget_(label) {
  if (Date.now() - _JOB_STARTED_AT < 300000) return false;
  Logger.log(label + ': stopped at the 5-minute budget; the rest are picked up on the next run.');
  return true;
}
// NOTE: _formatDate, _getSetting are declared in EmailService.gs (shared scope).
// Only trigger-specific helpers are defined here.

function _getMemberByIdFromSheet_(memberId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('MEMBERS');
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === memberId) {
      return {
        name:   data[i][1],
        phone:  data[i][2],
        email:  data[i][4],
        status: data[i][8]
      };
    }
  }
  return null;
}

function _updateMemberLoanBalance_(memberId, newBalance) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('MEMBERS');
  if (!sheet) return;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === memberId) {
      sheet.getRange(i + 1, 8).setValue(newBalance);
      return;
    }
  }
}

// NOTE: _autoGenerateId is declared in EmailService.gs — do not redeclare here.

// ── Time-driven: Contribution reminders (SMS) ────────────────────────────────
// Two kinds of contributor, each with their own schedule (each message goes
// out at most once per member per period — tracked in REMINDER_LOG, so
// re-runs and missed days never double-send):
//
//   Monthly contributors — the late-contribution penalty job above runs on the
//   11th, so the 10th is the last day to pay.
//     missed — from the 5th, if they had no contribution last month and have
//              not paid yet this month (members who have never contributed are
//              left out, the same as the penalty job)
//     due    — on the 10th, if nothing has been paid this month
//     target — from the 20th, if still below their own monthly target
//
//   Weekly contributors —
//     weekly — every Sunday, if nothing has been paid since Monday
//
// Who is weekly? MEMBERS column N ("Contribution Type") when filled, otherwise
// the type on their approved membership application (matched by phone),
// otherwise Monthly.
// Turn everything off without touching code: SETTINGS row
// "Contribution Reminders" = OFF. previewContributionReminders() logs who
// would get what without sending anything.
var CONTRIB_DUE_DAY            = 10;
var CONTRIB_FIRST_REMINDER_DAY = 5;
var CONTRIB_NUDGE_DAY          = 20;

function _ordinalSuffix_(n) {
  var v = n % 100;
  if (v >= 11 && v <= 13) return 'th';
  return ({ 1: 'st', 2: 'nd', 3: 'rd' })[n % 10] || 'th';
}

// { memberId: 'Weekly' | 'Monthly' }
function _contributionTypes_(ss) {
  var byPhone = {};
  var apps = ss.getSheetByName('APPLICATIONS');
  if (apps) {
    apps.getDataRange().getValues().slice(1).forEach(function(r) {
      if (String(r[7]) !== 'Approved') return;
      var t = String(r[18] || '').trim().toLowerCase();
      if (t === 'weekly' || t === 'monthly') byPhone[_normalizePhone_(r[3])] = t === 'weekly' ? 'Weekly' : 'Monthly';
    });
  }
  var map = {};
  ss.getSheetByName('MEMBERS').getDataRange().getValues().slice(1).forEach(function(m) {
    var own = String(m[13] || '').trim().toLowerCase();
    map[String(m[0]).trim()] = (own === 'weekly' || own === 'monthly')
      ? (own === 'weekly' ? 'Weekly' : 'Monthly')
      : (byPhone[_normalizePhone_(m[2])] || 'Monthly');
  });
  return map;
}

function runContributionReminders(e) { _assertTriggerContext_(e, 'runContributionReminders'); _contributionReminders_(false); }
function previewContributionReminders() { _assertPrivilegedContext_('previewContributionReminders'); _contributionReminders_(true); }

function _contributionReminders_(dryRun) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!dryRun) {
    var flag = String(_peGetSetting_(ss, 'Contribution Reminders') || 'ON').toUpperCase();
    if (flag === 'OFF') return;
  }

  var tz    = Session.getScriptTimeZone();
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var dom   = today.getDate();
  var monthlyKinds = [];
  if (dom >= CONTRIB_FIRST_REMINDER_DAY && dom < CONTRIB_DUE_DAY) monthlyKinds.push('missed');
  if (dom === CONTRIB_DUE_DAY) monthlyKinds.push('due');
  if (dom >= CONTRIB_NUDGE_DAY) monthlyKinds.push('target');
  var isSunday = today.getDay() === 0;
  if (!monthlyKinds.length && !isSunday) { Logger.log('Contribution reminders: nothing scheduled for day ' + dom + '.'); return; }

  var membersSheet = ss.getSheetByName('MEMBERS');
  var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
  if (!membersSheet || !contribSheet) return;

  var monthKey  = Utilities.formatDate(today, tz, 'yyyy-MM');
  var monthName = Utilities.formatDate(today, tz, 'MMMM');
  var prevStart = new Date(today.getFullYear(), today.getMonth() - 1, 1);
  var prevName  = Utilities.formatDate(prevStart, tz, 'MMMM');
  var weekKey   = Utilities.formatDate(today, tz, 'yyyy-MM-dd');   // the Sunday itself
  var weekStart = new Date(today.getTime() - 6 * 86400000);         // Monday of this week

  // Paid so far: this month and, for weekly contributors, since Monday.
  // Voided contributions never count.
  var paidMonth = {}, paidWeek = {}, paidPrev = {}, hadBefore = {};
  contribSheet.getDataRange().getValues().slice(1).forEach(function(c) {
    if (c[8] === true || c[8] === 'TRUE') return;
    var d = new Date(c[1]);
    if (isNaN(d.getTime())) return;
    var k = String(c[2]).trim(), amt = parseFloat(c[4]) || 0;
    if (d.getFullYear() === today.getFullYear() && d.getMonth() === today.getMonth()) paidMonth[k] = (paidMonth[k] || 0) + amt;
    if (d.getFullYear() === prevStart.getFullYear() && d.getMonth() === prevStart.getMonth()) paidPrev[k] = (paidPrev[k] || 0) + amt;
    if (d < new Date(today.getFullYear(), today.getMonth(), 1)) hadBefore[k] = true;
    if (d >= weekStart && d <= today) paidWeek[k] = (paidWeek[k] || 0) + amt;
  });

  var logSheet = ss.getSheetByName('REMINDER_LOG');
  if (!logSheet && !dryRun) {
    logSheet = ss.insertSheet('REMINDER_LOG');
    logSheet.appendRow(['Member ID', 'Period', 'Kind', 'Sent At']);
  }
  var sent = {};
  if (logSheet) {
    logSheet.getDataRange().getValues().slice(1).forEach(function(r) { sent[r[0] + '|' + r[1] + '|' + r[2]] = true; });
  }

  var types   = _contributionTypes_(ss);
  var members = membersSheet.getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < members.length; i++) {
    if (_overBudget_('_contributionReminders_')) break;
    var m = members[i];
    if (m[8] !== 'Active' || !m[2]) continue;
    var memberId = String(m[0]).trim();
    var first    = String(m[1] || '').split(' ')[0] || 'Member';
    var target   = parseFloat(m[9]) || 0;
    var weekly   = types[memberId] === 'Weekly';

    var todo = [];   // [kind, periodKey, message]
    if (weekly) {
      if (isSunday && !(paidWeek[memberId] > 0)) {
        var each = target > 0 ? ' of GHS ' + (target / 4).toFixed(2) : '';
        todo.push(['weekly', weekKey, 'Hi ' + first + ', your weekly contribution' + each + ' is due today (Sunday). Please pay via the portal or MoMo. - StackUp Nest']);
      }
    } else {
      var paid = paidMonth[memberId] || 0;
      monthlyKinds.forEach(function(kind) {
        var msg = null;
        if (kind === 'missed' && paid <= 0 && hadBefore[memberId] && !(paidPrev[memberId] > 0)) {
          msg = 'Hi ' + first + ', we have no contribution from you for ' + prevName + '. Please pay via the portal or MoMo. Your ' + monthName +
            ' contribution is due by the ' + CONTRIB_DUE_DAY + _ordinalSuffix_(CONTRIB_DUE_DAY) + '. - StackUp Nest';
        } else if (kind === 'due' && paid <= 0) {
          msg = 'Hi ' + first + ', your ' + monthName + ' contribution is due today. Late contributions attract a penalty from tomorrow. Please pay via the portal or MoMo. - StackUp Nest';
        } else if (kind === 'target' && target > 0 && paid < target) {
          msg = paid > 0
            ? 'Hi ' + first + ', you have paid GHS ' + paid.toFixed(2) + ' of your GHS ' + target.toFixed(2) + ' ' + monthName + ' target. GHS ' + (target - paid).toFixed(2) + ' to go before month end. - StackUp Nest'
            : 'Hi ' + first + ', you have not contributed yet this month. Your ' + monthName + ' target is GHS ' + target.toFixed(2) + '. - StackUp Nest';
        }
        if (msg) todo.push([kind, monthKey, msg]);
      });
    }

    todo.forEach(function(t) {
      var kind = t[0], period = t[1], msg = t[2];
      if (sent[memberId + '|' + period + '|' + kind]) return;
      if (dryRun) {
        Logger.log('[preview] ' + kind + ' -> ' + m[1] + ' (' + m[2] + '): ' + msg);
        count++;
        return;
      }
      try {
        var res = _sendSms_(m[2], msg, 'Contribution Reminder (' + kind + ')', memberId);
        if (res && res.success) {
          logSheet.appendRow([memberId, period, kind, Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss')]);
          sent[memberId + '|' + period + '|' + kind] = true;
          count++;
        }
      } catch (err) {
        Logger.log('Contribution reminder failed for ' + memberId + ': ' + err.message);
      }
    });
  }
  Logger.log('Contribution reminders: ' + count + (dryRun ? ' would be sent.' : ' sent.'));
}