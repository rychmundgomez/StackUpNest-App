// AdminPortal (part 02): Admin sessions, dashboard data and caching, exports.
// All AdminPortal_*.gs files share one global scope; order does not matter.

// ── Admin sessions ────────────────────────────────────────────────────────
// Per-login session tokens, not one shared "current admin" cache key (which
// let concurrent logins overwrite each other's identity). The client passes
// its token to every sensitive function via _requireAdminSession().
//
// Storage: PropertiesService, not CacheService. CacheService writes were
// silently not persisting in this deployment (put() didn't throw, but a
// read-back right after found nothing) — every login "succeeded" and then
// died on the very next call. PropertiesService is a separate service with
// strong read-after-write consistency; it has no built-in TTL, so expiry is
// tracked manually via an `exp` timestamp on each stored session.
var _ADMIN_SESSION_TTL_SECONDS = 21600; // 6 hours, unchanged

function _adminSessionProps_() {
  return _SP; // reuse the script's existing PropertiesService handle
}

function _createAdminSession_(adminName, permissions) {
  var name  = String(adminName || '').trim() || 'Admin (unspecified)';
  var perms = _normalizePermissions_(permissions);
  var token = Utilities.getUuid();
  var key = 'ADMIN_SESSION_' + token;
  var props = _adminSessionProps_();
  var payload = JSON.stringify({ name: name, permissions: perms, exp: Date.now() + (_ADMIN_SESSION_TTL_SECONDS * 1000) });
  props.setProperty(key, payload);
  // Read-back guard, same reasoning as before — cheap insurance against any
  // storage layer silently not persisting a write.
  if (props.getProperty(key) !== payload) {
    throw new Error('Could not start a session (storage unavailable). Please try again in a moment.');
  }
  _cleanupExpiredAdminSessions_(props);
  return token;
}

// PropertiesService has no auto-expiry, so stale session entries would
// otherwise accumulate forever. Runs opportunistically on every new login
// rather than on a timer — logins are infrequent enough that this is cheap,
// and it means no separate trigger to maintain.
function _cleanupExpiredAdminSessions_(props) {
  try {
    var all = props.getProperties();
    var now = Date.now();
    for (var key in all) {
      if (key.indexOf('ADMIN_SESSION_') !== 0) continue;
      try {
        var s = JSON.parse(all[key]);
        if (!s.exp || now > s.exp) props.deleteProperty(key);
      } catch (e) {
        props.deleteProperty(key); // unparseable — not a valid session, drop it
      }
    }
  } catch (e) {
    Logger.log('_cleanupExpiredAdminSessions: ' + e.message);
  }
}

// Returns { name, permissions } for a valid session, or null — callers
// should return { success:false, sessionExpired:true } on null.
function _requireAdminSession_(sessionToken) {
  if (!sessionToken) return null;
  try {
    var key = 'ADMIN_SESSION_' + sessionToken;
    var props = _adminSessionProps_();
    var raw = props.getProperty(key);
    if (!raw) return null;
    var session;
    try {
      session = JSON.parse(raw);
    } catch (e) {
      // FAIL CLOSED: an unparseable session entry is not a valid session.
      Logger.log('_requireAdminSession: unparseable session payload - rejecting.');
      return null;
    }
    if (!session || typeof session !== 'object' || !session.name) return null;
    if (session.exp && Date.now() > session.exp) {
      props.deleteProperty(key);
      return null;
    }
    if (!session.permissions) {
      // Old-format entries mid-deploy: honour an explicit legacy role,
      // otherwise grant nothing.
      session.permissions = (session.role === 'Full') ? _allPermissionsTrue_() : _allPermissionsFalse_();
    }
    // Sliding expiry — an active admin's session stays alive.
    session.exp = Date.now() + (_ADMIN_SESSION_TTL_SECONDS * 1000);
    props.setProperty(key, JSON.stringify(session));
    return session;
  } catch (e) {
    return null;
  }
}

// Like _requireAdminSession() but also requires one permission. Returns
// 'FORBIDDEN' if logged in but lacking it, null if not logged in at all.
function _requirePermission_(sessionToken, permKey) {
  var session = _requireAdminSession_(sessionToken);
  if (!session) return null;
  var has = session.permissions ? session.permissions[permKey] : false;
  if (has === undefined && session.permissions && _PERM_PARENT[permKey]) has = session.permissions[_PERM_PARENT[permKey]];
  if (!has) return 'FORBIDDEN';
  if (session.permissions && session.permissions[permKey] === undefined) session.permissions[permKey] = true;
  return session;
}
function _forbiddenMsg_(permKey) {
  return 'You don\'t have permission to do this — it needs the "' + (ADMIN_PERMISSION_LABELS[permKey] || permKey) + '" permission. Ask an admin with Admin Management access to grant it.';
}

function endAdminSession(sessionToken) {
  try {
    if (sessionToken) _adminSessionProps_().deleteProperty('ADMIN_SESSION_' + sessionToken);
  } catch (e) {}
  return { success: true };
}

// Fallback identity for scheduled/automated code with no admin session.
// Interactive functions should use _requireAdminSession() instead.
function _getCurrentAdminName_() {
  try {
    var email = Session.getActiveUser().getEmail();
    if (email) return email;
  } catch (e) {}
  return 'System';
}

// ── Dashboard data ───────────────────────────────────────────────────────────

// ── Dashboard caching ─────────────────────────────────────────────────────
// getAdminData() is cached briefly since it's called on every load/tab
// switch/refresh. Filtered views aren't cached (arbitrary date ranges,
// rarely reused). Cache is invalidated on every write.
var DASHBOARD_CACHE_KEY = 'ADMIN_DASHBOARD_DATA_V2'; // V2: payload shape changed
var DASHBOARD_CACHE_SECONDS = 45;
// How many recent ledger rows the dashboard ships to the client. Raised from a
// hard-coded 20 so the table pager and in-page search actually cover a useful
// window; the Export tab remains the route to complete history.
var DASHBOARD_ROW_CAP = 400;

function getAdminData(sessionToken) {
  var _admin = _requireAdminSession_(sessionToken);
  if (!_admin) return { success: false, sessionExpired: true };

  try {
    var cached = _bigCacheGet_(DASHBOARD_CACHE_KEY);
    if (cached) {
      var parsed = JSON.parse(cached);
      parsed._cached = true; // harmless debug marker, not used by the frontend
      return parsed;
    }
  } catch (e) {
    Logger.log('Dashboard cache read failed, falling back to live data: ' + e.message);
  }

  var data = _buildDashboardData_(null, null);

  try {
    if (data.success) {
      // CacheService caps a single value at 100KB, and once the group grew past
      // that the old code silently stopped caching, so every dashboard load
      // re-read all six sheets. The payload is now gzipped and split across
      // several keys, so caching keeps working as the data grows.
      _bigCachePut_(DASHBOARD_CACHE_KEY, JSON.stringify(data), DASHBOARD_CACHE_SECONDS);
    }
  } catch (e) {
    Logger.log('Dashboard cache write failed (non-fatal): ' + e.message);
  }

  return data;
}

function _invalidateDashboardCache_() {
  try { _bigCacheRemove_(DASHBOARD_CACHE_KEY); } catch (e) {}
}

// ── Large-value cache: gzip + base64, split into <=90KB chunks ────────────────
var _BIG_CACHE_CHUNK = 90000;
function _bigCachePut_(key, str, seconds) {
  var cache = CacheService.getScriptCache();
  var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(str, 'application/json', 'd.json')).getBytes());
  var n = Math.ceil(b64.length / _BIG_CACHE_CHUNK);
  if (n > 40) return; // absurdly large: don't cache
  var obj = {};
  for (var i = 0; i < n; i++) obj[key + '_' + i] = b64.substr(i * _BIG_CACHE_CHUNK, _BIG_CACHE_CHUNK);
  obj[key + '_n'] = String(n);
  cache.putAll(obj, seconds);
}
function _bigCacheGet_(key) {
  var cache = CacheService.getScriptCache();
  var n = parseInt(cache.get(key + '_n'), 10);
  if (!(n > 0)) return null;
  var keys = [];
  for (var i = 0; i < n; i++) keys.push(key + '_' + i);
  var got = cache.getAll(keys), b64 = '';
  for (var j = 0; j < n; j++) {
    var part = got[key + '_' + j];
    if (part == null) return null; // a chunk expired: treat as a miss
    b64 += part;
  }
  return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip', 'd.gz')).getDataAsString();
}
function _bigCacheRemove_(key) {
  var cache = CacheService.getScriptCache();
  var n = parseInt(cache.get(key + '_n'), 10) || 40;
  var keys = [key + '_n'];
  for (var i = 0; i < n; i++) keys.push(key + '_' + i);
  cache.removeAll(keys);
}

function _buildDashboardData_(fromDate, toDate) {
  try {
    var now   = new Date();
    var year  = now.getFullYear();
    var month = now.getMonth();

    var members      = _getSheet_('MEMBERS').getDataRange().getValues().slice(1);
    var contributions= _getSheet_('CONTRIBUTIONS').getDataRange().getValues().slice(1);
    var loans        = _getSheet_('LOANS').getDataRange().getValues().slice(1);
    var repayments   = _getSheet_('REPAYMENTS').getDataRange().getValues().slice(1);
    var penalties    = _getSheet_('PENALTIES').getDataRange().getValues().slice(1);
    var applications = _getSheet_('LOAN APPLICATIONS').getDataRange().getValues().slice(1);

    var activeContributions = contributions.filter(function(r){ return r[8] !== true && r[8] !== 'TRUE'; });
    var activeRepayments    = repayments.filter(function(r){ return r[8] !== true && r[8] !== 'TRUE'; });
    var activePenalties     = penalties.filter(function(r){ return r[6] !== 'Voided'; });
    var activeLoansAll      = loans.filter(function(r){ return r[11] !== 'Voided'; });

    function inRange(dateVal) {
      if (!fromDate && !toDate) return true;
      var d = _safeDate_(dateVal);
      if (!d) return false;
      if (fromDate && d < fromDate) return false;
      if (toDate) {
        var end = new Date(toDate); end.setHours(23,59,59);
        if (d > end) return false;
      }
      return true;
    }

    // Was keyed on `fromDate` alone, so a To-date-only range was accepted by the
    // UI and then silently ignored by the server.
    var hasRange = !!(fromDate || toDate);
    var filteredContribs  = hasRange ? activeContributions.filter(function(r){ return inRange(r[1]); }) : activeContributions;
    var filteredLoans     = hasRange ? activeLoansAll.filter(function(r){ return inRange(r[1]); }) : activeLoansAll;
    var filteredRepay     = hasRange ? activeRepayments.filter(function(r){ return inRange(r[1]); }) : activeRepayments;
    var filteredPenalties = hasRange ? activePenalties.filter(function(r){ return inRange(r[1]); }) : activePenalties;

    var activeMembers   = members.filter(function(r){ return r[8]==='Active'; }).length;
    var inactiveMembers = members.filter(function(r){ return r[8]!=='Active'; }).length;

    var yearContribs  = activeContributions.filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear()===year; });
    var monthContribs = activeContributions.filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear()===year&&d.getMonth()===month; });

    function sum(arr, col) { return arr.reduce(function(s,r){ return s+(parseFloat(r[col])||0); },0); }

    var totalSavingsYear = hasRange ? sum(filteredContribs, 4) : sum(yearContribs, 4);
    var thisMonth        = sum(monthContribs, 4);
    // All-time savings. netPosition previously subtracted ALL-TIME outstanding
    // principal from THIS-CALENDAR-YEAR contributions, so the headline "Overall
    // Financial Health" figure reset every 1 January and then read deeply
    // negative for the rest of the year. Net position must compare like with
    // like, so it now uses the all-time figure.
    var totalSavingsAllTime = sum(activeContributions, 4);

    var activeLoans      = activeLoansAll.filter(function(r){ return r[11]==='Active'||r[11]==='Partial'||r[11]==='Overdue'; });
    var loansOutstanding = sum(activeLoans, 9);
    var totalLoansIssued = sum(hasRange ? filteredLoans : activeLoansAll, 4);
    var interestCollected= activeLoansAll.filter(function(r){ return r[11]==='Paid'; }).reduce(function(s,r){ return s+(parseFloat(r[6])||0); },0);
    // Principal still unrecovered on active loans (repayments applied to
    // principal first) — used for Net Position / Financial Health instead
    // of loansOutstanding, which is principal + full interest and would
    // otherwise treat interest nobody has paid yet as cash already gone
    // from the pool, on top of the interest already excluded from
    // interestCollected until a loan is fully Paid off. loansOutstanding
    // itself (the card showing what members actually owe) is unaffected.
    var principalOutstanding = activeLoans.reduce(function(s, r) {
      var principal = parseFloat(r[4]) || 0;
      var amountRepaid = parseFloat(r[8]) || 0;
      return s + Math.max(0, principal - amountRepaid);
    }, 0);
    // How much has actually come back into the pool so far on loans that
    // are still outstanding — the flip side of "Loans Outstanding" (which
    // shows what's still owed): this shows what's already been repaid on
    // that same set of loans, for a direct read on real repayment progress.
    var actualOutstandingCollected = sum(activeLoans, 8);

    var penaltiesIssued      = sum(hasRange ? filteredPenalties : activePenalties, 5);
    var penaltiesPaid        = sum((hasRange?filteredPenalties:activePenalties).filter(function(r){ return r[6]==='Paid'; }), 5);
    var penaltiesOutstanding = sum(activePenalties.filter(function(r){ return r[6]==='Unpaid'; }), 5);
    // 'Waived' penalties were counted in Issued but in neither Paid nor
    // Outstanding, so the three cards never added up. Report waived explicitly.
    var penaltiesWaived = sum((hasRange?filteredPenalties:activePenalties).filter(function(r){ return r[6]==='Waived'; }), 5);

    var monthlyChart = [];
    for (var m = 0; m < 12; m++) {
      var mo = activeContributions.filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear()===year&&d.getMonth()===m; });
      monthlyChart.push(sum(mo, 4));
    }

    var monthlyTarget = members
      .filter(function(r){ return r[8]==='Active'; })
      .reduce(function(s,r){ return s + (parseFloat(r[9]) || 0); }, 0);

    var prevMonthDate = new Date(year, month - 1, 1);
    var prevMonth      = prevMonthDate.getMonth();
    var prevMonthYear  = prevMonthDate.getFullYear();
    var prevMonthContribs = activeContributions.filter(function(r) {
      var d = _safeDate_(r[1]);
      return d && d.getFullYear() === prevMonthYear && d.getMonth() === prevMonth;
    });
    // Compare like with like: the first N days of last month against the first
    // N days of this month (N = today's day, capped at last month's length).
    var _cmpDay = Math.min(new Date().getDate(), new Date(prevMonthYear, prevMonth + 1, 0).getDate());
    var thisMonthLastPeriod = sum(prevMonthContribs.filter(function (r) {
      var d = _safeDate_(r[1]); return d && d.getDate() <= _cmpDay;
    }), 4);
    var prevMonthFull = sum(prevMonthContribs, 4);

    var prevYearContribs = activeContributions.filter(function(r) {
      var d = _safeDate_(r[1]);
      return d && d.getFullYear() === (year - 1);
    });
    var totalSavingsYearLastPeriod = sum(prevYearContribs, 4);

    var thirtyDaysAgo = new Date(now.getTime() - 30 * 86400000);
    thirtyDaysAgo.setHours(23, 59, 59, 999);

    var repaidByLoanAsOf30 = {};
    activeRepayments.forEach(function(r) {
      var loanId = r[2];
      var repayDate = _safeDate_(r[1]);
      if (repayDate && repayDate <= thirtyDaysAgo) {
        repaidByLoanAsOf30[loanId] = (repaidByLoanAsOf30[loanId] || 0) + (parseFloat(r[5]) || 0);
      }
    });

    var loansOutstanding30dAgo = 0;
    activeLoansAll.forEach(function(l) {
      var loanId         = l[0];
      var dateIssued      = _safeDate_(l[1]);
      var totalRepayable = parseFloat(l[7]) || 0;
      if (!dateIssued || dateIssued > thirtyDaysAgo) return;
      var repaidAsOf30 = repaidByLoanAsOf30[loanId] || 0;
      var balanceAsOf30 = totalRepayable - repaidAsOf30;
      if (balanceAsOf30 > 0) {
        loansOutstanding30dAgo += balanceAsOf30;
      }
    });
    loansOutstanding30dAgo = Math.round(loansOutstanding30dAgo * 100) / 100;

    var sparklineDays = 14;
    var savingsSparkline = [];
    for (var d2 = sparklineDays - 1; d2 >= 0; d2--) {
      var dayDate = new Date(now.getTime() - d2 * 86400000);
      dayDate.setHours(23,59,59,999);
      var cumulative = activeContributions
        .filter(function(r){ var d=_safeDate_(r[1]); return d && d.getFullYear() === dayDate.getFullYear() && d <= dayDate; })
        .reduce(function(s,r){ return s + (parseFloat(r[4])||0); }, 0);
      savingsSparkline.push(Math.round(cumulative));
    }

    var paidLoanKeys = {};
    activeLoansAll.forEach(function(l){
      if (l[11]==='Paid') {
        paidLoanKeys[String(l[2]) + '_' + parseFloat(l[4]).toFixed(2)] = true;
      }
    });

    var emailStatus = _getEmailFailureStatusData_();

    // Paid default interest is revenue too (StackUp Nest's alone, never shared).
    var defaultInterestPaid = 0;
    _optSheetData_('LOAN_DEFAULT_INTEREST').forEach(function(r, i) { if (i && r[0] && String(r[10]) === 'Paid') defaultInterestPaid += parseFloat(r[9]) || 0; });
    defaultInterestPaid = Math.round(defaultInterestPaid * 100) / 100;
    var totalCollected = Math.round((interestCollected + penaltiesPaid + defaultInterestPaid) * 100) / 100;
    // Money that has left the pool for good: distributed cashouts, dividends
    // and group expenses. Without this the position still counted savings
    // already paid back to members.
    var paidOut = 0;
    _optSheetData_('CASHOUTS').forEach(function(r, i) { if (i && String(r[9]) === 'Distributed') paidOut += Math.max(0, parseFloat(r[8]) || 0); });
    _optSheetData_('DIVIDENDS').forEach(function(r, i) { if (i && r[0] && !_isVoidFlag_(r[9])) paidOut += parseFloat(r[4]) || 0; });
    _optSheetData_('EXPENSES').forEach(function(r, i) { if (i && r[0] && !_isVoidFlag_(r[10])) paidOut += parseFloat(r[4]) || 0; });
    // Matches the card: savings + revenue - principal out - money paid out.
    var netPosition   = totalSavingsAllTime + totalCollected - principalOutstanding - paidOut;

    var _contribSet  = hasRange ? filteredContribs  : activeContributions;
    var _repaySet    = hasRange ? filteredRepay     : activeRepayments;
    var _penaltySet  = hasRange ? filteredPenalties : activePenalties;
    var _loanSet     = activeLoansAll.filter(function(r){ return r[11]!=='Paid'; });

    return {
      success:              true,
      isFiltered:           hasRange,
      activeMembers:        activeMembers,
      inactiveMembers:      inactiveMembers,
      totalSavingsYear:     totalSavingsYear,
      totalSavingsAllTime:  Math.round(totalSavingsAllTime * 100) / 100,
      thisMonth:            thisMonth,
      monthlyTarget:        monthlyTarget,
      loansOutstanding:     loansOutstanding,
      principalOutstanding: principalOutstanding,
      actualOutstandingCollected: actualOutstandingCollected,
      totalLoansIssued:     totalLoansIssued,
      interestCollected:    interestCollected,
      penaltiesIssued:      penaltiesIssued,
      penaltiesPaid:        penaltiesPaid,
      penaltiesWaived:      Math.round(penaltiesWaived * 100) / 100,
      penaltiesOutstanding: penaltiesOutstanding,
      monthlyChart:         monthlyChart,
      thisMonthLastPeriod:        thisMonthLastPeriod,
      thisMonthCompareDay:        _cmpDay,
      prevMonthFull:              prevMonthFull,
      totalSavingsYearLastPeriod: totalSavingsYearLastPeriod,
      loansOutstanding30dAgo:     loansOutstanding30dAgo,
      savingsSparkline:           savingsSparkline,
      emailFailureCount:    emailStatus.count || 0,
      netPosition:          netPosition,
      paidOut:              Math.round(paidOut * 100) / 100,
      totalCollected:       totalCollected,
      defaultInterestPaid:  defaultInterestPaid,
      members:              members.map(_mapMember_),
      contributions:        _contribSet.slice(-DASHBOARD_ROW_CAP).reverse().map(_mapContribution_),
      loans:                _loanSet.map(_mapLoan_),
      repayments:           _repaySet.slice(-DASHBOARD_ROW_CAP).reverse().map(_mapRepayment_),
      penalties:            _penaltySet.slice(-DASHBOARD_ROW_CAP).reverse().map(_mapPenalty_),
      // The client paginates and searches only what it has been sent. The cap was
      // 20 rows while the client page size was 50, so the pager never rendered and
      // "no matches for your search" was reported for records that plainly exist.
      // These counts let the UI say what it actually holds.
      truncation: {
        rowCap:            DASHBOARD_ROW_CAP,
        contributionsShown: Math.min(_contribSet.length, DASHBOARD_ROW_CAP),
        contributionsTotal: _contribSet.length,
        repaymentsShown:    Math.min(_repaySet.length, DASHBOARD_ROW_CAP),
        repaymentsTotal:    _repaySet.length,
        penaltiesShown:     Math.min(_penaltySet.length, DASHBOARD_ROW_CAP),
        penaltiesTotal:     _penaltySet.length,
        loansShown:         _loanSet.length,
        loansTotal:         activeLoansAll.length,
        loansExcludePaid:   true
      },
      applications:         applications.map(function(r){ return _mapApplication_(r, paidLoanKeys); }).reverse()
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Row mappers ──────────────────────────────────────────────────────────────
// MEMBERS columns: A Member ID, B Name, C Phone, D WhatsApp, E Email,
// F Join Date, G Total Contributions, H Loan Balance, I Status,
// J Monthly Target, K Photo URL, L Ghana Card, M Ghana Card Doc URL,
// N Contribution Type (Weekly / Monthly - drives who gets which reminder SMS)

function _mapMember_(r) {
  return {
    memberId:           r[0],
    name:               r[1],
    phone:              r[2],
    whatsapp:           r[3],
    email:              r[4],
    joinDate:           _fmtDate_(r[5]),
    totalContributions: parseFloat(r[6]) || 0,
    loanBalance:        parseFloat(r[7]) || 0,
    status:             r[8],
    monthlyTarget:      parseFloat(r[9]) || 0,
    photoUrl:           r[10] || '',
    contribType:        String(r[13] || '')
    // Ghana Card number and its document URL are deliberately NOT included.
    // This mapper feeds the bulk dashboard payload, so every admin's browser was
    // receiving every member's national ID number and a link to a scan of it,
    // regardless of permissions. Fetch them per-member, behind a permission
    // check, via getMemberIdentityDocs() instead.
  };
}

// Permission-gated, single-member accessor for identity data.
function getMemberIdentityDocs(sessionToken, memberId) {
  var _admin = _requirePermission_(sessionToken, 'MEMBERS');
  if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('MEMBERS') };
  if (!_admin) return { success: false, sessionExpired: true };
  var row = _memberIndex_()[String(memberId || '').trim()];
  if (!row) return { success: false, error: 'Member not found.' };
  _logAction_('MEMBER_ID_DOCS_VIEWED', memberId + ' — identity details opened', _admin.name);
  return { success: true, ghanaCard: row[11] || '', ghanaCardDocUrl: row[12] || '' };
}

function _mapContribution_(r) {
  return { contributionId:r[0], date:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    amount:parseFloat(r[4])||0, paymentMethod:r[5], notes:r[6], recordedBy:r[7],
    voided: r[8]===true || r[8]==='TRUE', voidReason: r[9]||'' };
}

function _mapLoan_(r) {
  // A loan is guaranteed once its notes name an actual guarantor — not just
  // the "Not yet added" placeholder that's set when a non-member loan is
  // issued without one.
  var _notesStr = String(r[12]||'');
  var isGuaranteed = /Guarantor(?:\s*\(not a group member\))?:\s/.test(_notesStr)
    && _notesStr.indexOf('Not yet added') === -1;
  return { loanId:r[0], dateIssued:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    principal:parseFloat(r[4])||0, interestRate:r[5], interestAmount:parseFloat(r[6])||0,
    totalRepayable:parseFloat(r[7])||0, amountRepaid:parseFloat(r[8])||0,
    balance:parseFloat(r[9])||0, dueDate:_fmtDate_(r[10]), status:r[11],
    notes:r[12] || '', hasGuarantor: isGuaranteed, voidReason: r[13]||'', method: r[17]||'' };
}

function _mapRepayment_(r) {
  return { repaymentId:r[0], date:_fmtDate_(r[1]), loanId:r[2], memberId:r[3],
    memberName:r[4], amountPaid:parseFloat(r[5])||0, paymentMethod:r[6], notes:r[7],
    voided: r[8]===true || r[8]==='TRUE', voidReason: r[9]||'' };
}

function _mapPenalty_(r) {
  return { penaltyId:r[0], date:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    penaltyType:r[4], amount:parseFloat(r[5])||0, status:r[6], notes:r[7], voidReason: r[8]||'' };
}

function _mapApplication_(r, paidLoanKeys) {
  var status = r[7];
  if (status === 'Approved' && paidLoanKeys) {
    var key = String(r[2]) + '_' + parseFloat(r[4]).toFixed(2);
    if (paidLoanKeys[key]) status = 'Paid';
  }
  var disbursement = null;
  if (r[10]) {
    try { disbursement = JSON.parse(r[10]); } catch(e) { disbursement = r[10]; }
  }
  return { appId:r[0], dateApplied:_fmtDate_(r[1]), memberId:r[2], memberName:r[3],
    email:_getMemberEmail_(r[2]), // now an O(1) hit against the cached member index
    amount:parseFloat(r[4])||0, repaymentDate:_fmtDate_(r[5]),
    reason:r[6], status:status, reviewedBy:r[8], reviewDate:_fmtDate_(r[9]),
    disbursement:disbursement, repaymentMethod:r[11]||'One-Time', tenureMonths:r[12]?parseInt(r[12],10):0 };
}

// ── Bulk export (Export tab) ─────────────────────────────────────────────────
// Separate from the dashboard functions, which cap history for a small
// payload. Reads full history with no cap, including voided records, for
// AGM/audit exports.
// dataType: 'contributions' | 'loans' | 'repayments' | 'penalties' | 'members' | 'requests' | 'logs'
// fromDate/toDate: 'yyyy-MM-dd', or omit for all-time.
function exportData(sessionToken, dataType, fromDate, toDate, memberId) {
  try {
    var _admin = _requirePermission_(sessionToken, 'DATA_EXPORT');
    if (_admin === 'FORBIDDEN') return { success: false, error: _forbiddenMsg_('DATA_EXPORT') };
    if (!_admin) return { success: false, sessionExpired: true };

    var from = fromDate ? new Date(fromDate) : null;
    var to   = toDate   ? new Date(toDate)   : null;
    if (to) to.setHours(23, 59, 59, 999);
    var mid  = memberId ? String(memberId).trim() : '';

    function inRange(dateVal) {
      if (!from && !to) return true;
      var d = _safeDate_(dateVal);
      if (!d) return false;
      if (from && d < from) return false;
      if (to   && d > to)   return false;
      return true;
    }

    var rows;
    if (dataType === 'contributions') {
      rows = _getSheet_('CONTRIBUTIONS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); }).map(_mapContribution_);
    } else if (dataType === 'loans') {
      rows = _getSheet_('LOANS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); }).map(_mapLoan_);
    } else if (dataType === 'repayments') {
      rows = _getSheet_('REPAYMENTS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[3] === mid); }).map(_mapRepayment_);
    } else if (dataType === 'penalties') {
      rows = _getSheet_('PENALTIES').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); }).map(_mapPenalty_);
    } else if (dataType === 'members') {
      rows = _getSheet_('MEMBERS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[5]) && (!mid || r[0] === mid); }).map(_mapMember_);
    } else if (dataType === 'requests') {
      var paidLoanKeys = {};
      _getSheet_('LOANS').getDataRange().getValues().slice(1).forEach(function(l){
        if (l[11] === 'Paid') paidLoanKeys[String(l[2]) + '_' + parseFloat(l[4]).toFixed(2)] = true;
      });
      rows = _getSheet_('LOAN APPLICATIONS').getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]) && (!mid || r[2] === mid); })
        .map(function(r){ return _mapApplication_(r, paidLoanKeys); });
    } else if (dataType === 'logs') {
      var logSheet = _ss_().getSheetByName('LOGS');
      // LOGS has no memberId column — a member filter on this type is a no-op.
      rows = logSheet ? logSheet.getDataRange().getValues().slice(1)
        .filter(function(r){ return inRange(r[1]); })
        .map(function(r){ return { logId:r[0], timestamp:r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') : String(r[1]), admin:r[2], action:r[3], details:r[4] }; }) : [];
    } else {
      return { success: false, error: 'Unknown export type: ' + dataType };
    }

    _logAction_('DATA_EXPORTED', dataType + (mid ? ' — member ' + mid : ' — all members') + ' — ' + rows.length + ' rows' + (from||to ? ' (' + (fromDate||'…') + ' to ' + (toDate||'…') + ')' : ' (all time)'), _admin.name);
    return { success: true, rows: rows };
  } catch (err) { return { success: false, error: err.message }; }
}

function _getMemberEmail_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? row[4] : '';
}

function _getMemberPhone_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? row[2] : '';
}

// Loan contact info for a member or non-member ID. Non-members have no
// email, so email is always '' for them.
function _getLoanContactInfo_(memberId) {
  if (String(memberId).indexOf('NM-') === 0) {
    try {
      var data = _getSheet_('NON_MEMBERS').getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === memberId) return { name: data[i][1], phone: data[i][2], email: '' };
      }
    } catch (e) { /* NON_MEMBERS sheet not present yet — fall through to null */ }
    return null;
  }
  return _getMemberRowById_(memberId);
}

function _getMemberRowById_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? { name: row[1], email: row[4], phone: row[2] } : null;
}

function _getMemberNameById_(memberId) {
  var row = _memberIndex_()[String(memberId || '').trim()];
  return row ? row[1] : memberId;
}
