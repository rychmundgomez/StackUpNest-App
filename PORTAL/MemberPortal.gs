// StackUp Nest — MemberPortal.gs (Main Project)
// Backend for the Member Portal web app. Execute as Me, Access: Anyone.
// ADMIN_EMAIL, LOGO_URL, PORTAL_URL are declared in EmailService.gs.


// ── Entry point ──────────────────────────────────────────────────────────────

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('StackUp Nest — Member Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, viewport-fit=cover');
}

// ── Logo URL (Script Property, same pattern as Admin Dashboard) ─────────────
// LOGO_URL itself is declared in EmailService.gs — do NOT redeclare it here.
function getLogoUrl() {
  return {
    url:      typeof LOGO_URL_MAIN  !== 'undefined' ? LOGO_URL_MAIN  : (typeof LOGO_URL !== 'undefined' ? LOGO_URL : ''), // kept for backward compatibility
    loginUrl: typeof LOGO_URL_LOGIN !== 'undefined' ? LOGO_URL_LOGIN : (typeof LOGO_URL !== 'undefined' ? LOGO_URL : ''),
    mainUrl:  typeof LOGO_URL_MAIN  !== 'undefined' ? LOGO_URL_MAIN  : (typeof LOGO_URL !== 'undefined' ? LOGO_URL : '')
  };
}

// ── Public application intake (doPost) ───────────────────────────────────────
// Handles "Apply Now" submissions from the marketing site (separate static
// site, not served by Apps Script) — it POSTs here since google.script.run
// isn't available cross-origin.
//
// CORS: Apps Script doesn't support the OPTIONS preflight browsers require
// for JSON POSTs. The marketing site's fetch() MUST use
// Content-Type: text/plain (body can still be a JSON string) — switching
// back to application/json will silently break submissions with a CORS error.
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return _jsonResponse({ success: false, error: 'No data received.' });
    }
    var data = JSON.parse(e.postData.contents);

    if (data.action === 'submitMemberApplication') {
      return _jsonResponse(submitMemberApplication(data));
    }

    // File upload is a separate request from the main submission, so a
    // network failure on the upload never blocks the application itself
    // from being recorded.
    if (data.action === 'uploadApplicationFiles') {
      return _jsonResponse(uploadApplicationFiles(data));
    }

    return _jsonResponse({ success: false, error: 'Unknown action.' });
  } catch (err) {
    return _jsonResponse({ success: false, error: 'Server error: ' + err.message });
  }
}

function _jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


// ── submitMemberApplication ──────────────────────────────────────────────────
// New member application from the public two-step "Apply Now" form.
// Validates required fields, runs spam/duplicate checks, writes a Pending
// row to APPLICATIONS.
//
// APPLICATIONS columns: A App ID, B Date Applied, C Full Name, D Phone,
// E WhatsApp, F Email, G Ghana Card, H Status, I Reviewed By, J Review Date,
// K Notes, L DOB, M Gender, N Location, O Occupation, P Next of Kin Name,
// Q Next of Kin Phone, R How Did You Hear, S Contribution Type,
// T Contribution Amount, U Cashout Method, V Loan Interest,
// W Profile Photo URL, X Ghana Card Doc URL (W/X written by uploadApplicationFiles())

function submitMemberApplication(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var appsSheet = ss.getSheetByName('APPLICATIONS');
    if (!appsSheet) {
      return { success: false, error: 'Applications are not set up yet. Please contact the admin directly.' };
    }

    // ── Spam check 1: honeypot ──
    if (data.website) {
      return { success: true, appId: null }; // silently no-op
    }

    // ── Spam check 2: minimum time-on-page ──
    if (data.formLoadedAt) {
      var elapsedSeconds = (Date.now() - parseInt(data.formLoadedAt, 10)) / 1000;
      if (elapsedSeconds >= 0 && elapsedSeconds < 3) {
        return { success: false, error: 'Please take a moment to review your details before submitting.' };
      }
    }

    // ── Step 1 fields ──
    var name      = String(data.name      || '').trim();
    var phone     = String(data.phone     || '').trim();
    var email     = String(data.email     || '').replace(/[<>]/g, '').trim();
    var whatsapp  = String(data.whatsapp  || '').trim();
    var dob       = String(data.dob       || '').trim();
    var gender    = String(data.gender    || '').trim();
    var location  = String(data.location  || '').trim();
    var occupation= String(data.occupation|| '').trim();
    var nokName   = String(data.nokName   || '').trim();
    var nokPhone  = String(data.nokPhone  || '').trim();
    var howHeard  = String(data.howHeard  || '').trim();

    // ── Step 2 fields ──
    var ghanaCard    = String(data.ghanaCard    || '').trim();
    var contribType  = String(data.contribType  || '').trim();
    var contribAmount= String(data.contribAmount|| '').trim();
    var cashoutMethod= String(data.cashoutMethod|| '').trim();
    var loanInterest = String(data.loanInterest || '').trim();
    var extra        = String(data.extra        || '').trim();

    // ── Required field validation ──
    if (!name)  return { success: false, error: 'Full name is required.' };
    if (!phone) return { success: false, error: 'Phone number is required.' };
    if (!email || email.indexOf('@') === -1) return { success: false, error: 'A valid email address is required.' };
    if (!contribType)   return { success: false, error: 'Please select a contribution type.' };
    if (!contribAmount || isNaN(parseFloat(contribAmount)) || parseFloat(contribAmount) <= 0) {
      return { success: false, error: 'Please enter a valid contribution amount.' };
    }

    var normalizedPhone = _normalizePhone(phone);

    // ── Duplicate check: already a member? ──
    var membersSheet = ss.getSheetByName('MEMBERS');
    var membersData  = membersSheet ? membersSheet.getDataRange().getValues() : [];
    for (var m = 1; m < membersData.length; m++) {
      if (_normalizePhone(String(membersData[m][2])) === normalizedPhone) {
        return { success: false, error: 'This phone number is already registered as a member. If you\'re trying to log in, use the Member Portal instead.' };
      }
    }

    // ── Duplicate check: already a pending application? ──
    var appsData = appsSheet.getDataRange().getValues();
    for (var a = 1; a < appsData.length; a++) {
      if (_normalizePhone(String(appsData[a][3])) === normalizedPhone && appsData[a][7] === 'Pending') {
        return { success: false, error: 'You already have a pending application (' + appsData[a][0] + '). We\'ll be in touch soon — no need to apply again.' };
      }
    }

    // ── Write the application row (24 columns) ──
    var appId = _autoGenerateId(appsSheet, 'MA-', 1);
    var now   = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    appsSheet.appendRow([
      appId,          // A  - App ID
      now,            // B  - Date Applied
      name,           // C  - Full Name
      normalizedPhone,// D  - Phone
      whatsapp,       // E  - WhatsApp
      email,          // F  - Email
      ghanaCard,      // G  - Ghana Card number
      'Pending',      // H  - Status
      '',             // I  - Reviewed By
      '',             // J  - Review Date
      extra,          // K  - Notes (applicant's optional message)
      dob,            // L  - Date of Birth
      gender,         // M  - Gender
      location,       // N  - Location
      occupation,     // O  - Occupation
      nokName,        // P  - Next of Kin Name
      nokPhone,       // Q  - Next of Kin Phone
      howHeard,       // R  - How Did You Hear
      contribType,    // S  - Contribution Type
      parseFloat(contribAmount) || 0, // T - Contribution Amount
      cashoutMethod,  // U  - Cashout Method
      loanInterest,   // V  - Loan Interest
      '',             // W  - Profile Photo URL (filled by uploadApplicationFiles)
      ''              // X  - Ghana Card Doc URL (filled by uploadApplicationFiles)
    ]);

    // ── Notify admin ──
    try {
      sendMemberApplicationAdminEmail({
        adminEmail:    ADMIN_EMAIL,
        applicantName: name,
        appId:         appId,
        phone:         normalizedPhone,
        email:         email,
        dateApplied:   now
      });
    } catch (emailErr) {
      Logger.log('Member application admin email error: ' + emailErr.message);
    }

    // One-time upload token — appIds are sequential/guessable (MA-001,
    // MA-002...), so without this, anyone could POST arbitrary image data
    // to overwrite any application's files. The marketing site's frontend
    // must send this back as uploadToken on the upload call.
    var uploadToken = Utilities.getUuid();
    try {
      CacheService.getScriptCache().put('UPLOAD_TOKEN_' + appId, uploadToken, 900); // 15 min
    } catch (tokenErr) {
      Logger.log('Could not store upload token: ' + tokenErr.message);
    }

    return { success: true, appId: appId, uploadToken: uploadToken };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── uploadApplicationFiles ───────────────────────────────────────────────────
// Second POST from the marketing site after submitMemberApplication()
// returns an appId. Saves base64 profile photo / Ghana Card image to
// Drive, writes thumbnail URLs to columns W/X.
//
// Split from the main submission since combined text+images could exceed
// fetch limits on slow connections, and an image failure shouldn't block
// the application text from being recorded.

function uploadApplicationFiles(data) {
  try {
    var appId = String(data.appId || '').trim();
    if (!appId) return { success: false, error: 'App ID is required.' };

    // Verify one-time upload token — without it, a guessable appId alone
    // could overwrite any application's files.
    var providedToken = String(data.uploadToken || '').trim();
    var storedToken = '';
    try { storedToken = CacheService.getScriptCache().get('UPLOAD_TOKEN_' + appId) || ''; } catch (e) {}
    if (!storedToken || !providedToken || providedToken !== storedToken) {
      return { success: false, error: 'Upload session expired or invalid. Please resubmit your application.' };
    }

    var ss        = SpreadsheetApp.getActiveSpreadsheet();
    var appsSheet = ss.getSheetByName('APPLICATIONS');
    if (!appsSheet) return { success: false, error: 'APPLICATIONS sheet not found.' };

    // Find the application row
    var appsData = appsSheet.getDataRange().getValues();
    var appRowIndex = -1;
    for (var i = 1; i < appsData.length; i++) {
      if (String(appsData[i][0]).trim() === appId) { appRowIndex = i + 1; break; }
    }
    if (appRowIndex === -1) return { success: false, error: 'Application ' + appId + ' not found.' };

    // ── Get or create the Drive folder for this application ──
    var docsFolderId = PropertiesService.getScriptProperties().getProperty('DOCS_FOLDER_ID');
    if (!docsFolderId) {
      return { success: false, error: 'Documents folder is not configured. Run setupDocumentsFolder() once.' };
    }
    var rootFolder = DriveApp.getFolderById(docsFolderId);

    // Per-application subfolders live under "Applications", alongside
    // Member Photos/ and Backups/ from the Admin project.
    var appsFolderIter = rootFolder.getFoldersByName('Applications');
    var appsFolder      = appsFolderIter.hasNext()
      ? appsFolderIter.next()
      : rootFolder.createFolder('Applications');

    var memberFolderName = appId;
    var memberFolderIter = appsFolder.getFoldersByName(memberFolderName);
    var memberFolder     = memberFolderIter.hasNext()
      ? memberFolderIter.next()
      : appsFolder.createFolder(memberFolderName);

    var profilePhotoUrl  = '';
    var ghanaCardDocUrl  = '';
    var errors           = [];

    // ── Save profile photo ──
    if (data.profilePhotoBase64 && data.profilePhotoMime) {
      try {
        var photoBlob = Utilities.newBlob(
          Utilities.base64Decode(data.profilePhotoBase64),
          data.profilePhotoMime,
          appId + '_profile'
        );
        // Trash any existing file with the same name (re-upload case)
        var existingPhoto = memberFolder.getFilesByName(appId + '_profile');
        while (existingPhoto.hasNext()) { existingPhoto.next().setTrashed(true); }

        var photoFile = memberFolder.createFile(photoBlob);
        photoFile.setName(appId + '_profile');
        photoFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        profilePhotoUrl = 'https://drive.google.com/thumbnail?id=' + photoFile.getId() + '&sz=w300';
        appsSheet.getRange(appRowIndex, 23).setValue(profilePhotoUrl); // col W
      } catch (photoErr) {
        errors.push('Profile photo: ' + photoErr.message);
        Logger.log('uploadApplicationFiles — profile photo error: ' + photoErr.message);
      }
    }

    // ── Save Ghana Card image ──
    if (data.ghanaCardBase64 && data.ghanaCardMime) {
      try {
        var cardBlob = Utilities.newBlob(
          Utilities.base64Decode(data.ghanaCardBase64),
          data.ghanaCardMime,
          appId + '_ghanacard'
        );
        var existingCard = memberFolder.getFilesByName(appId + '_ghanacard');
        while (existingCard.hasNext()) { existingCard.next().setTrashed(true); }

        var cardFile = memberFolder.createFile(cardBlob);
        cardFile.setName(appId + '_ghanacard');
        cardFile.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
        _grantGhanaCardAccess(cardFile);
        // /thumbnail returns actual image bytes (works in <img>); /view is
        // Drive's HTML viewer and can't be embedded. Still respects the
        // PRIVATE sharing + addViewer() grant above.
        ghanaCardDocUrl = 'https://drive.google.com/thumbnail?id=' + cardFile.getId() + '&sz=w800';
        appsSheet.getRange(appRowIndex, 24).setValue(ghanaCardDocUrl); // col X
      } catch (cardErr) {
        errors.push('Ghana Card: ' + cardErr.message);
        Logger.log('uploadApplicationFiles — Ghana Card error: ' + cardErr.message);
      }
    }

    function _grantGhanaCardAccess(file) {
      try {
        if (typeof ADMIN_EMAIL !== 'undefined' && ADMIN_EMAIL) {
          file.addViewer(ADMIN_EMAIL);
        }
      } catch (e) {
        Logger.log('_grantGhanaCardAccess error: ' + e.message);
    }
}

    // Single-use — prevent replay once the upload has succeeded.
    try { CacheService.getScriptCache().remove('UPLOAD_TOKEN_' + appId); } catch (e) {}

    return {
      success:         true,
      profilePhotoUrl: profilePhotoUrl,
      ghanaCardDocUrl: ghanaCardDocUrl,
      warnings:        errors.length > 0 ? errors : null
    };

  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── Re-fetch fresh member data from sheet ────────────────────────────────────

function getMemberProfile(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('MEMBERS');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[0]).trim() === memberId) {
        return {
          success: true,
          member: {
            memberId:           row[0],
            name:               row[1],
            phone:              row[2],
            whatsapp:           row[3],
            email:              row[4],
            joinDate:           _formatDate(row[5]),
            totalContributions: parseFloat(row[6]) || 0,
            loanBalance:        parseFloat(row[7]) || 0,
            status:             row[8],
            monthlyTarget:      parseFloat(row[9]) || 0,
            photoUrl:           row[10] || ''
          }
        };
      }
    }
    return { success: false, error: 'Member not found.' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── Auth: Login lockout ──────────────────────────────────────────────────────
// Previously the only failed-attempt counter was client-side JS, reset by
// reloading the page — no real protection against brute-forcing a phone
// number against a guessable, sequential Member ID.
//
// Keyed by Member ID specifically (not ID+phone, not globally): keeps
// repeated wrong guesses against the same member accumulating toward
// their lockout, without letting a brute-forcer rotate IDs to dodge it or
// locking out unrelated members.
//
// State lives in a LOGIN_LOCKOUTS sheet, not CacheService — the Admin
// Dashboard is a separate Apps Script project, and the spreadsheet is the
// only resource both share, which is what lets an admin clear a lockout.

var _MAX_LOGIN_ATTEMPTS = 5;

function memberLogin(memberId, phone) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // ── Check lockout before touching member data ──
    var lockSheet = ss.getSheetByName('LOGIN_LOCKOUTS');
    if (lockSheet) {
      var lockData = lockSheet.getDataRange().getValues();
      var idUpper  = String(memberId).trim().toUpperCase();
      for (var li = 1; li < lockData.length; li++) {
        if (String(lockData[li][0]).trim().toUpperCase() === idUpper) {
          var lockedUntil = lockData[li][2] ? new Date(lockData[li][2]) : null;
          if (lockedUntil && Date.now() < lockedUntil.getTime()) {
            var mins = Math.ceil((lockedUntil.getTime() - Date.now()) / 60000);
            return { success: false, locked: true,
              error: 'Too many failed attempts. This account is locked for ' + mins + ' more minute' + (mins > 1 ? 's' : '') + '.' };
          }
          break;
        }
      }
    }

    var sheet = ss.getSheetByName('MEMBERS');
    var data  = sheet.getDataRange().getValues();
    var normalizedInput = _normalizePhone(phone);

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[0]).trim() === memberId.trim()) {
        var storedPhone = _normalizePhone(String(row[2]));
        if (storedPhone === normalizedInput) {
          if (row[8] !== 'Active') {
            return { success: false, error: 'Your account is not active. Please contact the admin.' };
          }
          // ── Successful login — clear any lockout record ──
          _clearMemberLockout(ss, memberId);
          // ── Start session ──
          var sessionToken;
          try {
            sessionToken = _createMemberSession(memberId);
          } catch (sessErr) {
            return { success: false, error: sessErr.message };
          }
          _logMemberAction(memberId, row[1], 'Login', '');
          return {
            success:      true,
            sessionToken: sessionToken,
            member: {
              memberId:           row[0],
              name:               row[1],
              phone:              row[2],
              whatsapp:           row[3],
              email:              row[4],
              joinDate:           _formatDate(row[5]),
              totalContributions: parseFloat(row[6]) || 0,
              loanBalance:        parseFloat(row[7]) || 0,
              status:             row[8],
              monthlyTarget:      parseFloat(row[9]) || 0,
              photoUrl:           row[10] || ''
            }
          };
        }
        // ── Wrong phone — record failure ──
        _recordMemberLoginFailure(ss, memberId);
        _logMemberAction(memberId, row[1], 'Login Failed', 'Incorrect phone number');
        return { success: false, error: 'Incorrect phone number. Please try again.' };
      }
    }
    return { success: false, error: 'Member ID not found.' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Sessions: PropertiesService, not CacheService ────────────────────────────
// CacheService.put() can silently fail to persist without throwing — the
// exact bug that made admin logins fail with a false "session expired"
// immediately after a "successful" PIN entry (fixed by moving admin
// sessions to PropertiesService). Member login had the identical shape.
// Properties are strongly consistent and have no built-in TTL, so expiry
// is tracked manually via an `exp` timestamp on each stored session.
var _MEMBER_SESSION_TTL_SECONDS = 7200; // 2 hours, unchanged

function _memberSessionProps() { return PropertiesService.getScriptProperties(); }

function _createMemberSession(memberId) {
  var token = Utilities.getUuid();
  var key = 'MEMBER_SESSION_' + token;
  var props = _memberSessionProps();
  var payload = JSON.stringify({ memberId: memberId, exp: Date.now() + (_MEMBER_SESSION_TTL_SECONDS * 1000) });
  props.setProperty(key, payload);
  // Read-back guard — some failure modes don't throw on setProperty() but
  // also don't persist the value.
  if (props.getProperty(key) !== payload) {
    throw new Error('Could not start a session (storage unavailable). Please try again in a moment.');
  }
  _cleanupExpiredMemberSessions(props);
  return token;
}

// PropertiesService has no auto-expiry, so stale sessions would otherwise
// accumulate forever. Runs opportunistically on every new login rather than
// on a timer.
function _cleanupExpiredMemberSessions(props) {
  try {
    var all = props.getProperties();
    var now = Date.now();
    for (var key in all) {
      if (key.indexOf('MEMBER_SESSION_') !== 0) continue;
      try {
        var s = JSON.parse(all[key]);
        if (!s.exp || now > s.exp) props.deleteProperty(key);
      } catch (e) { props.deleteProperty(key); }
    }
  } catch (e) { Logger.log('_cleanupExpiredMemberSessions: ' + e.message); }
}

function _verifyMemberSession(sessionToken) {
  if (!sessionToken) return null;
  try {
    var key = 'MEMBER_SESSION_' + sessionToken;
    var props = _memberSessionProps();
    var raw = props.getProperty(key);
    if (!raw) return null;
    var session;
    try { session = JSON.parse(raw); } catch (e) { return null; }
    if (!session || typeof session !== 'object' || !session.memberId) return null;
    if (session.exp && Date.now() > session.exp) { props.deleteProperty(key); return null; }
    // Sliding expiry — an active member's session stays alive.
    session.exp = Date.now() + (_MEMBER_SESSION_TTL_SECONDS * 1000);
    props.setProperty(key, JSON.stringify(session));
    return session.memberId;
  } catch (e) { return null; }
}

function endMemberSession(sessionToken) {
  try {
    if (sessionToken) {
      var props = _memberSessionProps();
      var key = 'MEMBER_SESSION_' + sessionToken;
      var raw = props.getProperty(key);
      if (raw) {
        try {
          var session = JSON.parse(raw);
          if (session && session.memberId) _logMemberAction(session.memberId, '', 'Logout', '');
        } catch (e) {}
      }
      props.deleteProperty(key);
    }
    return { success: true };
  } catch (e) { return { success: true }; }
}

function _recordMemberLoginFailure(ss, memberId) {
  try {
    var sheet  = ss.getSheetByName('LOGIN_LOCKOUTS');
    if (!sheet) return;
    var id     = String(memberId).trim().toUpperCase();
    var data   = sheet.getDataRange().getValues();
    var now    = new Date();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === id) {
        var attempts = (parseInt(data[i][1], 10) || 0) + 1;
        sheet.getRange(i + 1, 2).setValue(attempts);
        sheet.getRange(i + 1, 4).setValue(now);
        if (attempts >= _MAX_LOGIN_ATTEMPTS) {
          var lockUntil = new Date(now.getTime() + 30 * 60 * 1000); // 30-min lockout
          sheet.getRange(i + 1, 3).setValue(lockUntil);
        }
        return;
      }
    }
    // First failure — create the row
    sheet.appendRow([id, 1, '', now]);
  } catch (e) { Logger.log('_recordMemberLoginFailure error: ' + e.message); }
}

function _clearMemberLockout(ss, memberId) {
  try {
    var sheet = ss.getSheetByName('LOGIN_LOCKOUTS');
    if (!sheet) return;
    var id    = String(memberId).trim().toUpperCase();
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === id) {
        sheet.getRange(i + 1, 2).setValue(0);
        sheet.getRange(i + 1, 3).setValue('');
        return;
      }
    }
  } catch (e) { Logger.log('_clearMemberLockout error: ' + e.message); }
}


// ── Session-gated member data functions ──────────────────────────────────────

function getMemberContributions(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('CONTRIBUTIONS');
    var data  = sheet.getDataRange().getValues();
    var rows  = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[8] === true || row[8] === 'TRUE') continue;
      rows.push({
        contributionId: row[0],
        date:           _formatDate(row[1]),
        amount:         parseFloat(row[4]) || 0,
        paymentMethod:  row[5],
        notes:          row[6]
      });
    }
    rows.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    return { success: true, contributions: rows };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMemberLoanData(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss         = SpreadsheetApp.getActiveSpreadsheet();
    var loansSheet = ss.getSheetByName('LOANS');
    var repSheet   = ss.getSheetByName('REPAYMENTS');
    var loanData   = loansSheet.getDataRange().getValues();
    var repData    = repSheet.getDataRange().getValues();
    // Recurring default interest (separate from the loan's own balance --
    // see AdminPortal.gs applyLoanDefaultInterest) is looked up per loan so
    // an overdue loan's card can show it alongside the balance.
    var diSheet = ss.getSheetByName('LOAN_DEFAULT_INTEREST');
    var diData  = diSheet ? diSheet.getDataRange().getValues() : [];
    function defaultInterestFor(loanId) {
      var total = 0;
      for (var d = 1; d < diData.length; d++) {
        if (String(diData[d][2]) !== String(loanId)) continue;
        if (diData[d][10] === 'Paid') continue;
        total += parseFloat(diData[d][9]) || 0;
      }
      return Math.round(total * 100) / 100;
    }
    var loans      = [];
    for (var i = 1; i < loanData.length; i++) {
      var row = loanData[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[11] === 'Voided') continue;
      loans.push({
        loanId:        row[0],
        dateIssued:    _formatDate(row[1]),
        principal:     parseFloat(row[4]) || 0,
        interestRate:  parseFloat(row[5]) || 0,
        interestAmount:parseFloat(row[6]) || 0,
        totalRepayable:parseFloat(row[7]) || 0,
        amountRepaid:  parseFloat(row[8]) || 0,
        balance:       parseFloat(row[9]) || 0,
        dueDate:       _formatDate(row[10]),
        status:        row[11],
        repaymentMethod: row[17] || 'One-Time',
        tenureMonths:  row[18] ? parseInt(row[18], 10) : 0,
        defaultInterest: defaultInterestFor(row[0])
      });
    }
    var repayments = [];
    for (var j = 1; j < repData.length; j++) {
      var rRow = repData[j];
      if (String(rRow[3]).trim() !== memberId) continue;
      if (rRow[8] === true || rRow[8] === 'TRUE') continue;
      repayments.push({
        repaymentId:   rRow[0],
        date:          _formatDate(rRow[1]),
        loanId:        rRow[2],
        amountPaid:    parseFloat(rRow[5]) || 0,
        paymentMethod: rRow[6],
        notes:         rRow[7]
      });
    }
    repayments.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    var appSheet = ss.getSheetByName('LOAN APPLICATIONS');
    var appData  = appSheet ? appSheet.getDataRange().getValues().slice(1) : [];
    var applications = [];
    for (var k = 0; k < appData.length; k++) {
      var ar = appData[k];
      if (String(ar[2]).trim() !== memberId) continue;
      var dis = null;
      if (ar[10]) { try { dis = JSON.parse(ar[10]); } catch(e) {} }
      applications.push({
        appId:         ar[0],
        dateApplied:   _formatDate(ar[1]),
        amount:        parseFloat(ar[4]) || 0,
        repaymentDate: _formatDate(ar[5]),
        reason:        ar[6],
        status:        ar[7],
        disbursement:  dis,
        repaymentMethod: ar[11] || 'One-Time',
        tenureMonths:  ar[12] ? parseInt(ar[12], 10) : 0,
        reviewNote:    ar[14] || ''
      });
    }
    applications.reverse();
    return { success: true, loans: loans, repayments: repayments, applications: applications };
  } catch (err) { return { success: false, error: err.message }; }
}

function submitLoanApplication(sessionToken, memberId, formData) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss       = SpreadsheetApp.getActiveSpreadsheet();
    var sheet    = ss.getSheetByName('LOAN APPLICATIONS');
    var members  = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    var memberRow = null;
    for (var m = 1; m < members.length; m++) {
      if (members[m][0] === memberId) { memberRow = members[m]; break; }
    }
    if (!memberRow) return { success: false, error: 'Member not found.' };
    // Block if member has an active, partial or overdue loan
    var loansSheet = ss.getSheetByName('LOANS');
    var loansData  = loansSheet ? loansSheet.getDataRange().getValues() : [];
    for (var li = 1; li < loansData.length; li++) {
      if (String(loansData[li][2]).trim() === memberId) {
        var loanStatus = String(loansData[li][11] || '');
        if (loanStatus === 'Active' || loanStatus === 'Partial' || loanStatus === 'Overdue') {
          return { success: false, error: 'You have an outstanding loan (' + loansData[li][0] +
            ') with a balance of GHS ' + (parseFloat(loansData[li][9]) || 0).toFixed(2) +
            '. Please clear your current loan before applying for a new one.' };
        }
      }
    }

    // Block if member already has a pending application
    var existing = sheet.getDataRange().getValues();
    for (var i = 1; i < existing.length; i++) {
      if (existing[i][2] === memberId && existing[i][7] === 'Pending') {
        return { success: false, error: 'You already have a pending loan application. Please wait for it to be reviewed before applying again.' };
      }
    }

    // Repayment method + November loan-cycle validation — server-side,
    // never trusts the client-side selectors.
    var constraints = _loanCycleConstraints();
    if (constraints.blocked) {
      return { success: false, error: 'Loan applications are closed for this cycle — all loans must be fully ' +
        'repaid by November ' + constraints.year + '. Applications reopen in January.' };
    }
    var method = (formData.repaymentMethod === 'Monthly Split') ? 'Monthly Split' : 'One-Time';
    var tenureMonths = 0, scheduleJson = '', repaymentDate = formData.repaymentDate;
    var principal = parseFloat(formData.amount) || 0;

    if (method === 'Monthly Split') {
      if (constraints.oneTimeOnly) {
        return { success: false, error: 'Monthly Split Payment is not available for applications made in November — ' +
          'only One-Time Payment is available this month.' };
      }
      tenureMonths = parseInt(formData.tenureMonths, 10) || 0;
      if (tenureMonths < 1 || tenureMonths > constraints.maxTenure) {
        return { success: false, error: 'For an application made this month, the repayment period must be between ' +
          '1 and ' + constraints.maxTenure + ' month(s) so the loan is fully repaid by November ' + constraints.year + '.' };
      }
      var built = _buildRepaymentSchedule(principal, tenureMonths, new Date());
      scheduleJson = JSON.stringify(built);
      repaymentDate = built.schedule[built.schedule.length - 1].dueDate; // final installment due date
    } else {
      // One-Time: the member-picked due date still can't fall after the
      // November cutoff — the whole group's loan cycle closes then.
      var oneTimeDue = new Date(formData.repaymentDate);
      if (isNaN(oneTimeDue.getTime())) return { success: false, error: 'Please choose a valid repayment date.' };
      if (oneTimeDue.getTime() > constraints.novemberCutoff.getTime()) {
        return { success: false, error: 'Repayment date can\'t be later than ' + _formatDate(constraints.novemberCutoff) +
          ' — all loans must be fully repaid by November ' + constraints.year + '.' };
      }
    }

    var appId = _autoGenerateId(sheet, 'LAN-', 1);
    var now   = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var disbursementJson = formData.disbursement ? JSON.stringify(formData.disbursement) : '';
    sheet.appendRow([appId, now, memberId, memberRow[1],
      principal, repaymentDate, formData.reason, 'Pending', '', '', disbursementJson,
      method, tenureMonths || '', scheduleJson]);
    try {
      if (memberRow[1] && appId && formData.amount) {
        sendLoanApplicationAdminEmail({
          adminEmail:    ADMIN_EMAIL,
          memberId:      memberId,
          applicantName: memberRow[1],
          appId:         appId,
          amount:        formData.amount,
          repaymentDate: repaymentDate,
          reason:        formData.reason,
          dateApplied:   now
        });
      }
    } catch (e) { Logger.log('Loan app admin email error: ' + e.message); }
    _logMemberAction(memberId, memberRow[1], 'Loan Application Submitted', appId + ' — GHS ' + principal.toFixed(2));
    return { success: true, appId: appId };
  } catch (err) { return { success: false, error: err.message }; }
}

// ── Repayment method / November loan-cycle rules ─────────────────────────────
// All loans must be fully repaid by November of the current year. Monthly
// Split's max tenure is whatever whole months remain until November
// (capped at 5). November itself: One-Time only. December: cycle closed.
function _loanCycleConstraints() {
  var today = new Date();
  var year  = today.getFullYear();
  var month = today.getMonth(); // 0=Jan ... 10=Nov, 11=Dec
  var novemberCutoff = new Date(year, 10, 30); // Nov 30, this year
  if (month === 11) { // December — cycle closed
    return { blocked: true, oneTimeOnly: true, maxTenure: 0, year: year, novemberCutoff: novemberCutoff };
  }
  var monthsToNov = 10 - month; // Nov=10 zero-indexed
  var maxTenure = Math.max(0, Math.min(5, monthsToNov));
  return {
    blocked: false,
    oneTimeOnly: month === 10, // applying in November itself
    maxTenure: maxTenure,
    year: year,
    novemberCutoff: novemberCutoff
  };
}

// Client-facing wrapper — the member portal calls this to know which
// repayment options to show before the member picks anything.
function getLoanApplicationConstraints(sessionToken) {
  var verifiedId = _verifyMemberSession(sessionToken);
  if (!verifiedId) return { success: false, sessionExpired: true };
  var c = _loanCycleConstraints();
  return { success: true, blocked: c.blocked, oneTimeOnly: c.oneTimeOnly,
    maxTenure: c.maxTenure, year: c.year, novemberCutoff: _formatDate(c.novemberCutoff) };
}

// "Generate Payment Schedule" — recomputed fresh each time, nothing
// written until the application (or loan issuance) actually happens.
function calculateRepaymentSchedule(sessionToken, memberId, amount, tenureMonths) {
  var verifiedId = _verifyMemberSession(sessionToken);
  if (!verifiedId) return { success: false, sessionExpired: true };
  if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
  var principal = parseFloat(amount) || 0;
  var tenure    = parseInt(tenureMonths, 10) || 0;
  if (principal <= 0) return { success: false, error: 'Enter a loan amount first.' };
  var constraints = _loanCycleConstraints();
  if (constraints.blocked) return { success: false, error: 'Loan applications are closed for this cycle.' };
  if (tenure < 1 || tenure > constraints.maxTenure) {
    return { success: false, error: 'Repayment period must be between 1 and ' + constraints.maxTenure + ' month(s) right now.' };
  }
  return { success: true, data: _buildRepaymentSchedule(principal, tenure, new Date()) };
}

// Equal principal installments, interest on the declining balance each
// period, last installment absorbs rounding. Mirrored in the Admin
// Project's AdminPortal.gs (separate projects — keep both in sync).
function _buildRepaymentSchedule(principal, tenureMonths, startDate) {
  var rateSetting = parseFloat(_getSetting('Interest Rate Default %'));
  var monthlyRate = (isNaN(rateSetting) ? 10 : rateSetting) / 100;
  var balance = principal;
  var principalPerInstallment = Math.round((principal / tenureMonths) * 100) / 100;
  var schedule = [];
  var totalInterest = 0, totalPrincipal = 0;
  var tz = Session.getScriptTimeZone();

  for (var n = 1; n <= tenureMonths; n++) {
    var periodStart = new Date(startDate); periodStart.setMonth(periodStart.getMonth() + (n - 1));
    var dueDate      = new Date(startDate); dueDate.setMonth(dueDate.getMonth() + n);
    var periodEnd    = new Date(dueDate); periodEnd.setDate(periodEnd.getDate() - 1);

    var interest = Math.round(balance * monthlyRate * 100) / 100;
    var principalPay = (n === tenureMonths) ? Math.round(balance * 100) / 100 : principalPerInstallment;
    var totalPayable = Math.round((interest + principalPay) * 100) / 100;
    balance = Math.round((balance - principalPay) * 100) / 100;
    if (n === tenureMonths) balance = 0; // guard against a stray fraction of a pesewa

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

// ── "My Repayment Schedule" ──────────────────────────────────────────────────
// All active installment schedules for this member (parent loan not yet
// Paid/Voided), grouped by loan with summary totals.
function getMemberRepaymentSchedule(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var mspSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
    if (!mspSheet) return { success: true, loans: [] };
    var mspData = mspSheet.getDataRange().getValues();
    var loansSheet = ss.getSheetByName('LOANS');
    var loansData  = loansSheet.getDataRange().getValues();
    var loanStatusById = {};
    loansData.slice(1).forEach(function(r){ loanStatusById[r[0]] = r[11]; });

    var byLoan = {};
    for (var i = 1; i < mspData.length; i++) {
      var row = mspData[i];
      if (String(row[2]).trim() !== memberId) continue;
      var loanId = row[1];
      var loanStatus = loanStatusById[loanId];
      if (loanStatus === 'Paid' || loanStatus === 'Voided') continue; // not "active"
      if (!byLoan[loanId]) byLoan[loanId] = [];
      byLoan[loanId].push({
        scheduleId:      row[0],
        installment:     row[3],
        periodStart:     _formatDate(row[4]),
        periodEnd:       _formatDate(row[5]),
        dueDate:         _formatDate(row[6]),
        interest:        parseFloat(row[7]) || 0,
        principal:       parseFloat(row[8]) || 0,
        totalPayable:    parseFloat(row[9]) || 0,
        remainingBalance:parseFloat(row[10]) || 0,
        status:          row[11],
        datePaid:        row[12] ? _formatDate(row[12]) : ''
      });
    }

    var result = [];
    Object.keys(byLoan).forEach(function(loanId) {
      var installments = byLoan[loanId].sort(function(a,b){ return a.installment - b.installment; });
      var totalInterest = installments.reduce(function(s,x){ return s + x.interest; }, 0);
      var totalPrincipal = installments.reduce(function(s,x){ return s + x.principal; }, 0);
      var paidCount = installments.filter(function(x){ return x.status === 'Paid'; }).length;
      var lastPaid = installments.filter(function(x){ return x.status === 'Paid'; })
        .sort(function(a,b){ return b.installment - a.installment; })[0];
      var nextDue = installments.filter(function(x){ return x.status !== 'Paid'; })
        .sort(function(a,b){ return new Date(a.dueDate) - new Date(b.dueDate); })[0];
      result.push({
        loanId: loanId,
        originalAmount: Math.round(totalPrincipal * 100) / 100,
        totalInterest: Math.round(totalInterest * 100) / 100,
        totalRepayment: Math.round((totalPrincipal + totalInterest) * 100) / 100,
        numInstallments: installments.length,
        paymentsCompleted: paidCount,
        remainingBalance: lastPaid ? lastPaid.remainingBalance : Math.round(totalPrincipal * 100) / 100,
        nextDueDate: nextDue ? nextDue.dueDate : '',
        installments: installments
      });
    });
    return { success: true, loans: result };
  } catch (err) { return { success: false, error: err.message }; }
}

// Returns the most recent penalties regardless of status (Paid/Unpaid),
// for the Overview activity feed. Deliberately separate from
// getMemberPenalties, which only returns outstanding ones for the
// Penalties tab — merging those two purposes would change what that tab
// shows.
function getRecentPenalties(sessionToken, memberId, limit) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PENALTIES');
    var data  = sheet.getDataRange().getValues();
    var penalties = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[6] === 'Voided') continue;
      penalties.push({
        penaltyId:   row[0],
        date:        _formatDate(row[1]),
        penaltyType: row[4],
        amount:      parseFloat(row[5]) || 0,
        status:      row[6]
      });
    }
    penalties.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    return { success: true, penalties: penalties.slice(0, limit || 10) };
  } catch (err) { return { success: false, error: err.message }; }
}

function getMemberPenalties(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== memberId) return { success: false, error: 'Unauthorised.' };
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PENALTIES');
    var data  = sheet.getDataRange().getValues();
    var outstanding = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (String(row[2]).trim() !== memberId) continue;
      if (row[6] === 'Paid' || row[6] === 'Voided') continue;
      outstanding.push({
        penaltyId:   row[0],
        date:        _formatDate(row[1]),
        penaltyType: row[4],
        amount:      parseFloat(row[5]) || 0,
        status:      row[6],
        notes:       row[7]
      });
    }
    outstanding.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    return { success: true, penalties: outstanding };
  } catch (err) { return { success: false, error: err.message }; }
}


// ── Statement Tab: Generate PDF ──────────────────────────────────────────────

function generateMemberStatement(sessionToken, memberId, fromDate, toDate) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var membersSheet = ss.getSheetByName('MEMBERS');
    var membersData  = membersSheet.getDataRange().getValues();
    var memberRow    = null;
    for (var m = 1; m < membersData.length; m++) {
      if (membersData[m][0] === memberId) { memberRow = membersData[m]; break; }
    }
    if (!memberRow) return { success: false, error: 'Member not found.' };
    var from = new Date(fromDate);
    var to   = new Date(toDate);
    to.setHours(23, 59, 59);
    function inRange(dateVal) {
      var d = new Date(dateVal);
      return d >= from && d <= to;
    }
    function filterByMemberAndDate(sheetName, memberCol, dateCol) {
      var sheet = ss.getSheetByName(sheetName);
      if (!sheet) return [];
      var data = sheet.getDataRange().getValues();
      var out  = [];
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][memberCol - 1]).trim() === memberId && inRange(data[i][dateCol - 1])) {
          out.push(data[i]);
        }
      }
      return out;
    }
    var contributions = filterByMemberAndDate('CONTRIBUTIONS', 3, 2);
    var loans         = filterByMemberAndDate('LOANS',         3, 2);
    var repayments    = filterByMemberAndDate('REPAYMENTS',    4, 2);
    var penalties     = filterByMemberAndDate('PENALTIES',     3, 2);
    var memberData = {
      name:     memberRow[1],
      memberId: memberRow[0],
      phone:    memberRow[2],
      status:   memberRow[8]
    };
    var pdfBlob = generateMemberStatementPDF(
      memberData, contributions, loans, repayments, penalties,
      _formatDate(fromDate), _formatDate(toDate)
    );
    var base64 = Utilities.base64Encode(pdfBlob.getBytes());
    return { success: true, base64: base64, filename: 'StackUp_Nest_Statement_' + memberId + '.pdf' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


// ── Shared utilities ─────────────────────────────────────────────────────────
// _formatDate, _getSetting, _autoGenerateId are declared in EmailService.gs.

function _normalizePhone(phone) {
  var p = String(phone).replace(/\D/g, '');
  if (p.startsWith('233')) p = p.slice(3);
  if (p.startsWith('0'))   p = p.slice(1);
  return p;
}

// ── Member activity log ──────────────────────────────────────────────────
// MEMBER_LOGS sheet (created by Migration.gs), read by the Admin Dashboard's
// Logs tab — a separate Apps Script project, so the spreadsheet is the only
// resource both share, same reasoning as LOGIN_LOCKOUTS. Name is looked up
// when not passed in (logout only has a memberId on hand).
function _logMemberAction(memberId, memberName, action, details) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('MEMBER_LOGS');
    if (!sheet) return;
    var name = memberName;
    if (!name) {
      var m = _getMemberByIdFromSheet(memberId);
      name = m ? m.name : '';
    }
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([timestamp, memberId, name || '', action, details || '']);
  } catch (e) {
    Logger.log('_logMemberAction error: ' + e.message);
  }
}

function getAdminUrl() {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SETTINGS');
    if (!sheet) return { url: '' };
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().indexOf('admin dashboard') !== -1) {
        return { url: String(data[i][1]) };
      }
    }
    return { url: '' };
  } catch (err) { return { url: '' }; }
}

// ── Contribution month status ────────────────────────────────────────────
// A contribution counts toward whichever calendar month it's made in — no
// rolling window. "Closes" simply means the end of the current month.
// Returns only aggregate counts (never other members' identities) so it's
// safe for any authenticated member to see.
function getCycleStatus(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var now = new Date(); now.setHours(0, 0, 0, 0);
    var monthStart = new Date(now.getFullYear(), now.getMonth(), 1);
    var monthEnd   = new Date(now.getFullYear(), now.getMonth() + 1, 0); // last day of this month

    var monthNames = ['January','February','March','April','May','June','July','August','September','October','November','December'];
    var cycleLabel    = monthNames[now.getMonth()];
    var closesInDays  = Math.max(0, Math.round((monthEnd - now) / 86400000));

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var membersData = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    var activeMemberIds = {};
    for (var i = 1; i < membersData.length; i++) {
      if (membersData[i][8] === 'Active') activeMemberIds[String(membersData[i][0]).trim()] = true;
    }
    var totalActive = Object.keys(activeMemberIds).length;

    var paidThisMonth = {};
    var memberHasPaid = false;
    var contribData = ss.getSheetByName('CONTRIBUTIONS').getDataRange().getValues();
    for (var k = 1; k < contribData.length; k++) {
      var row = contribData[k];
      if (row[8] === true || row[8] === 'TRUE') continue; // voided
      var cid = String(row[2]).trim();
      if (!activeMemberIds[cid]) continue;
      var d = new Date(row[1]); d.setHours(0, 0, 0, 0);
      if (d >= monthStart && d <= monthEnd) {
        paidThisMonth[cid] = true;
        if (cid === verifiedId) memberHasPaid = true;
      }
    }

    return {
      success:        true,
      cycleLabel:     cycleLabel,
      closesInDays:   closesInDays,
      totalActive:    totalActive,
      paidCount:      Object.keys(paidThisMonth).length,
      memberHasPaid:  memberHasPaid
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function getNotificationCounts(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true, penalties: 0, loanAlerts: 0, monthContrib: 0, monthTarget: 0 };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.', penalties: 0, loanAlerts: 0, monthContrib: 0, monthTarget: 0 };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var penSheet  = ss.getSheetByName('PENALTIES');
    var penData   = penSheet ? penSheet.getDataRange().getValues() : [];
    var penalties = 0;
    for (var i = 1; i < penData.length; i++) {
      if (String(penData[i][2]).trim() === memberId && penData[i][6] === 'Unpaid') penalties++;
    }
    var loansSheet = ss.getSheetByName('LOANS');
    var loansData  = loansSheet ? loansSheet.getDataRange().getValues() : [];
    var today      = new Date(); today.setHours(0,0,0,0);
    var loanAlerts = 0;
    for (var j = 1; j < loansData.length; j++) {
      var lr = loansData[j];
      if (String(lr[2]).trim() !== memberId) continue;
      if (lr[11] === 'Paid' || lr[11] === 'Voided') continue;
      var due = new Date(lr[10]); due.setHours(0,0,0,0);
      var diff = Math.round((due - today) / 86400000);
      if (diff <= 3) loanAlerts++;
    }
    var membersSheet = ss.getSheetByName('MEMBERS');
    var membersData  = membersSheet ? membersSheet.getDataRange().getValues() : [];
    var monthTarget  = 0;
    for (var m = 1; m < membersData.length; m++) {
      if (String(membersData[m][0]).trim() === memberId) {
        monthTarget = parseFloat(membersData[m][9]) || 0; break;
      }
    }
    var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
    var contribData  = contribSheet ? contribSheet.getDataRange().getValues() : [];
    var now          = new Date();
    var monthContrib = 0;
    for (var k = 1; k < contribData.length; k++) {
      var cr = contribData[k];
      if (String(cr[2]).trim() !== memberId) continue;
      if (cr[8] === true || cr[8] === 'TRUE') continue;
      var d = new Date(cr[1]);
      if (d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth()) {
        monthContrib += parseFloat(cr[4]) || 0;
      }
    }
    return {
      success:      true,
      penalties:    penalties,
      loanAlerts:   loanAlerts,
      monthContrib: monthContrib,
      monthTarget:  monthTarget
    };
  } catch (err) {
    return { success: false, penalties: 0, loanAlerts: 0, monthContrib: 0, monthTarget: 0 };
  }
}
// ── Projected Earnings ───────────────────────────────────────────────────────
// Members earn a fixed yearly rate on their savings, credited gradually (like
// bank interest) and weighted by time: the earlier a deposit enters the pool,
// the more of the year's rate it earns. See "Earnings model" below for the
// exact rules. New deposits join automatically from the date they're recorded.
//
// Visibility (ON/OFF/AUTO) is an Admin Dashboard setting — see
// _projectedEarningsVisibleNow() in AdminPortal.gs for the mirrored
// logic. It only ever gates what this function RETURNS to the client;
// the calculation below always runs in full regardless, so nothing is
// lost or paused while the section is hidden.
function _peGetSetting(ss, key) {
  var sheet = ss.getSheetByName('SETTINGS');
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) return data[i][1];
  }
  return null;
}

// Mirrors _projectedEarningsVisibleNow() in the Admin Dashboard project —
// duplicated rather than shared because the two are separate Apps Script
// projects with no common library. Keep both in sync if this ever changes.
function _peVisibleNow(ss) {
  var mode = String(_peGetSetting(ss, 'Projected Earnings Visibility Mode') || 'AUTO').toUpperCase();
  if (mode === 'ON') return true;
  if (mode === 'OFF') return false;
  var anchorRaw = _peGetSetting(ss, 'Projected Earnings Auto Anchor Date');
  var anchor = anchorRaw ? new Date(anchorRaw) : new Date();
  anchor.setHours(0, 0, 0, 0);
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var daysSinceAnchor = Math.floor((today - anchor) / 86400000);
  if (daysSinceAnchor < 0) return true;
  return (Math.floor(daysSinceAnchor / 3) % 2) === 0; // 3 days on, 3 days off, repeating
}

// ── Earnings model ───────────────────────────────────────────────────────
// Time-weighted accrual: every cedi earns the annual rate for the time it has
// actually been held inside the earning window, so earlier money earns more.
//   - The window runs from 1 Jan to the day before the freeze date (default 31 Oct).
//   - A deposit made on day d earns  rate x amount x (windowEnd - d) / windowLength
//     by the time the window closes, building up a little each day from d.
//     1 Jan = the full rate for the window; the last day = nothing for that year.
//   - Money already held when the window opens (earlier years' savings, the
//     earnings on them, and deposits that waited through the freeze) earns the
//     full rate for the window.
//   - When the window closes the year's earnings are locked in and growth pauses
//     (no loans are issued Nov/Dec, so no income funds more growth). Deposits
//     made during the freeze wait and join on 1 Jan.
//   - Each 1 Jan, savings + every earning so far start earning again (annual compounding).
//
// Only the month/day of "Projected Earnings Stop Date" is used - the year is
// ignored, so this recurs yearly. Blank = no freeze (window = whole calendar year).
// A duplicate of this engine lives in AdminPortal.gs (_peComputeAsOfAdmin) for the
// liability report and cashout - the two projects share no library, keep them in sync.
function _peFreezeMonthDay(ss) {
  var raw = _peGetSetting(ss, 'Projected Earnings Stop Date');
  if (!raw) return null;
  var d = raw instanceof Date ? raw : new Date(raw);
  if (isNaN(d.getTime())) return null;
  return { month: d.getMonth(), day: d.getDate() };
}
function _peYearWindow(year, freeze) {
  var start = new Date(year, 0, 1);
  var end = freeze ? new Date(year, freeze.month, freeze.day - 1) : new Date(year, 11, 31);
  end.setHours(0, 0, 0, 0);
  return { start: start, end: end };
}

// Runs the model up to `asOf`. `contribs` = this member's non-voided deposits sorted
// by date ascending. Only deposits dated on/before asOf exist as of that day, which
// keeps the historical trend points honest. Returns:
//   principal              savings counted so far + all earnings so far
//   includedContributions  the savings part of that (earnings = principal - this)
//   yearTarget             what today's money will have earned by the window close
//                          if nothing more is added (a projection)
//   pctThisYear            share of yearTarget already earned
function _peComputeAsOf(contribs, rate, freeze, asOf) {
  var present = [];
  for (var k = 0; k < contribs.length; k++) if (contribs[k].date <= asOf) present.push(contribs[k]);
  contribs = present;
  var totalContributions = 0;
  for (var j = 0; j < contribs.length; j++) totalContributions += contribs[j].amount;
  if (!contribs.length) return { totalContributions: 0, includedContributions: 0, principal: 0, yearTarget: 0, pctThisYear: 0, frozen: false };

  var firstYear = contribs[0].date.getFullYear();
  var currentYear = asOf.getFullYear();
  var principal = 0, idx = 0, includedContributions = 0;
  var yearTarget = 0, pctThisYear = 0, frozen = false;

  for (var year = firstYear; year <= currentYear; year++) {
    var win = _peYearWindow(year, freeze);
    var span = win.end - win.start; if (span <= 0) span = 1;

    // Already in the pool when the window opens: earns the full window.
    while (idx < contribs.length && contribs[idx].date < win.start) {
      principal += contribs[idx].amount;
      includedContributions += contribs[idx].amount;
      idx++;
    }
    var opening = principal;

    // Deposits inside the window: each earns from its own date to the close.
    var winTotal = 0, toClose = 0, heldSoFar = 0;
    var upTo = asOf < win.end ? asOf : win.end;
    while (idx < contribs.length && contribs[idx].date <= win.end) {
      var c = contribs[idx];
      winTotal  += c.amount;
      toClose   += c.amount * (win.end - c.date) / span;
      heldSoFar += c.amount * Math.max(0, upTo - c.date) / span;
      idx++;
    }
    includedContributions += winTotal;
    var fullYear = rate * (opening + toClose);

    if (year < currentYear) {
      principal += winTotal + fullYear;                       // year finished: locked in, compounds from 1 Jan
    } else if (asOf <= win.end) {
      var openFrac = Math.max(0, Math.min(1, (asOf - win.start) / span));
      var accrued = rate * (opening * openFrac + heldSoFar);  // earned so far
      yearTarget = fullYear;
      pctThisYear = fullYear > 0 ? Math.min(100, Math.round(accrued / fullYear * 1000) / 10) : 0;
      principal += winTotal + accrued;
    } else {
      yearTarget = fullYear; pctThisYear = 100; frozen = true; // window closed: locked in, paused until 1 Jan
      principal += winTotal + fullYear;
    }
  }
  return { totalContributions: totalContributions, includedContributions: includedContributions, principal: principal, yearTarget: yearTarget, pctThisYear: pctThisYear, frozen: frozen };
}

function _peContributionsForMember(ss, memberId) {
  var contribSheet = ss.getSheetByName('CONTRIBUTIONS');
  var contribData  = contribSheet ? contribSheet.getDataRange().getValues() : [];
  var contribs = [];
  for (var i = 1; i < contribData.length; i++) {
    var row = contribData[i];
    if (String(row[2]).trim() !== memberId) continue;
    if (row[8] === true || row[8] === 'TRUE') continue; // voided
    var amount = parseFloat(row[4]) || 0;
    if (amount <= 0) continue;
    var d = new Date(row[1]); d.setHours(0, 0, 0, 0);
    contribs.push({ date: d, amount: amount });
  }
  contribs.sort(function(a, b) { return a.date - b.date; });
  return contribs;
}

function _peRate(ss) {
  var rate = parseFloat(_peGetSetting(ss, 'Projected Earnings Rate %'));
  if (isNaN(rate)) rate = 10;
  return rate / 100;
}

function _peAccruedForMember(ss, memberId) {
  var rate      = _peRate(ss);
  var freeze    = _peFreezeMonthDay(ss);
  var contribs  = _peContributionsForMember(ss, memberId);
  var today     = new Date(); today.setHours(0, 0, 0, 0);
  var r = _peComputeAsOf(contribs, rate, freeze, today);
  return {
    totalContributions: Math.round(r.totalContributions * 100) / 100,
    yearTarget:      Math.round(r.yearTarget * 100) / 100,
    accruedEarnings: Math.round((r.principal - r.includedContributions) * 100) / 100,
    pctThisYear:     r.pctThisYear,
    rate:   rate * 100,
    frozen: r.frozen
  };
}

// Accrued earnings at the end of each of the last N months, for a simple
// trend line on the member's Projected Earnings tab. Skips months before
// the member's first contribution.
function _peHistoryForMember(ss, memberId, months) {
  var rate     = _peRate(ss);
  var freeze   = _peFreezeMonthDay(ss);
  var contribs = _peContributionsForMember(ss, memberId);
  if (!contribs.length) return [];

  var out = [];
  var now = new Date(); now.setHours(0, 0, 0, 0);
  for (var m = months - 1; m >= 0; m--) {
    var asOf = new Date(now.getFullYear(), now.getMonth() - m + 1, 0); // last day of that month
    if (asOf < contribs[0].date) continue;
    if (asOf > now) asOf = now;
    var r = _peComputeAsOf(contribs, rate, freeze, asOf);
    out.push({
      label:           Utilities.formatDate(asOf, Session.getScriptTimeZone(), 'MMM yyyy'),
      accruedEarnings: Math.round((r.principal - r.includedContributions) * 100) / 100
    });
  }
  return out;
}

function getProjectedEarnings(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var visible = _peVisibleNow(ss);
    var figures = _peAccruedForMember(ss, verifiedId); // always computed — visibility never pauses this

    if (!visible) {
      return {
        success: true,
        visible: false,
        message: 'Projected Earnings are temporarily hidden.'
      };
    }

    return {
      success: true,
      visible: true,
      totalContributions: figures.totalContributions,
      yearTarget:          figures.yearTarget,
      accruedEarnings:     figures.accruedEarnings,
      pctThisYear:         figures.pctThisYear,
      rate:                figures.rate,
      frozen:              figures.frozen
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function getProjectedEarningsHistory(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!_peVisibleNow(ss)) return { success: true, visible: false, history: [] };
    return { success: true, visible: true, history: _peHistoryForMember(ss, verifiedId, 12) };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── Pool health (mirrors the Admin Dashboard's "Overall Financial Health") ──
// Independently computed here — Member Portal and Admin Dashboard are
// separate Apps Script projects with no shared library, so this duplicates
// AdminPortal.gs's _buildDashboardData formula rather than calling it.
// netPosition = all-time savings + total revenue (interest + penalties
// paid) − principal still outstanding on active loans. Verified against
// the LOANS/PENALTIES column layout in SetupScript.gs. Any member can call
// this — it's an aggregate, not personal data.
function getPoolHealth(sessionToken) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };

    function _safeDate(value) {
      if (!value) return null;
      var d = (value instanceof Date) ? value : new Date(value);
      return isNaN(d.getTime()) ? null : d;
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();

    var contribData = ss.getSheetByName('CONTRIBUTIONS').getDataRange().getValues();
    var monthContributionsAllMembers = 0;
    for (var i = 1; i < contribData.length; i++) {
      var cRow = contribData[i];
      if (cRow[8] === true || cRow[8] === 'TRUE') continue; // voided
      var amt = parseFloat(cRow[4]) || 0;
      if (amt <= 0) continue;
      var cDate = _safeDate(cRow[1]);
      if (cDate && cDate.getFullYear() === now.getFullYear() && cDate.getMonth() === now.getMonth()) {
        monthContributionsAllMembers += amt;
      }
    }

    var membersData = ss.getSheetByName('MEMBERS').getDataRange().getValues();
    var monthlyTarget = 0;
    for (var m = 1; m < membersData.length; m++) {
      if (membersData[m][8] === 'Active') monthlyTarget += parseFloat(membersData[m][9]) || 0;
    }

    var daysInMonth   = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
    var daysLeftInMonth = daysInMonth - now.getDate();

    return {
      success: true,
      monthContributionsAllMembers: Math.round(monthContributionsAllMembers * 100) / 100,
      monthlyTarget:      Math.round(monthlyTarget * 100) / 100,
      monthLabel:         Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMMM yyyy'),
      daysLeftInMonth:    daysLeftInMonth
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ── In-app notifications ─────────────────────────────────────────────────────
// Built on demand from the sheets (nothing new to keep in sync when an admin
// records a payment, adds a penalty or reviews an application). "Unread" is
// per member: the ids they have already opened are kept in a Script
// Property, so a new item is unread until the notifications tab is viewed.
var NOTIF_WINDOW_DAYS = 30;   // how far back activity items go
var NOTIF_UNREAD_DAYS = 7;    // older items are never flagged unread
var NOTIF_MAX_ITEMS   = 25;

function _notifSeenKey(memberId) { return 'notifSeen_' + memberId; }

function _notifSeenSet(memberId) {
  var set = {};
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(_notifSeenKey(memberId));
    (raw ? JSON.parse(raw) : []).forEach(function(id) { set[id] = true; });
  } catch (e) {}
  return set;
}

function _notifBuildItems(ss, memberId) {
  var now      = new Date();
  var today    = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  var cutoff   = now.getTime() - NOTIF_WINDOW_DAYS * 86400000;
  var items    = [];
  function gh(v) { return 'GHS ' + (parseFloat(v) || 0).toFixed(2); }
  function within(d) { return d && !isNaN(d.getTime()) && d.getTime() >= cutoff && d.getTime() <= now.getTime() + 86400000; }

  // Contributions received
  var cSheet = ss.getSheetByName('CONTRIBUTIONS');
  var cData  = cSheet ? cSheet.getDataRange().getValues() : [];
  var monthPaid = 0, weekPaid = 0, prevPaid = 0, hadBefore = false;
  var prevStart = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  var thisStart = new Date(now.getFullYear(), now.getMonth(), 1);
  var weekStart = new Date(today.getTime() - 6 * 86400000);
  for (var i = 1; i < cData.length; i++) {
    var c = cData[i];
    if (String(c[2]).trim() !== memberId) continue;
    if (c[8] === true || c[8] === 'TRUE') continue;
    var cd = new Date(c[1]);
    if (!isNaN(cd.getTime()) && cd.getFullYear() === now.getFullYear() && cd.getMonth() === now.getMonth()) monthPaid += parseFloat(c[4]) || 0;
    if (!isNaN(cd.getTime()) && cd >= weekStart && cd <= now) weekPaid += parseFloat(c[4]) || 0;
    if (!isNaN(cd.getTime()) && cd.getFullYear() === prevStart.getFullYear() && cd.getMonth() === prevStart.getMonth()) prevPaid += parseFloat(c[4]) || 0;
    if (!isNaN(cd.getTime()) && cd < thisStart) hadBefore = true;
    if (!within(cd)) continue;
    items.push({ id: 'con-' + c[0], type: 'contribution', title: 'Contribution received',
      message: gh(c[4]) + (c[5] ? ' via ' + c[5] : ''), ts: cd.getTime() });
  }

  // Loan repayments recorded
  var rSheet = ss.getSheetByName('REPAYMENTS');
  var rData  = rSheet ? rSheet.getDataRange().getValues() : [];
  for (var r = 1; r < rData.length; r++) {
    var rr = rData[r];
    if (String(rr[3]).trim() !== memberId) continue;
    if (rr[8] === true || rr[8] === 'TRUE') continue;
    var rd = new Date(rr[1]);
    if (!within(rd)) continue;
    items.push({ id: 'rep-' + rr[0], type: 'repayment', title: 'Repayment received',
      message: gh(rr[5]) + ' paid on loan ' + rr[2], ts: rd.getTime() });
  }

  // Penalties added
  var pSheet = ss.getSheetByName('PENALTIES');
  var pData  = pSheet ? pSheet.getDataRange().getValues() : [];
  for (var p = 1; p < pData.length; p++) {
    var pr = pData[p];
    if (String(pr[2]).trim() !== memberId || pr[6] === 'Voided') continue;
    var pd = new Date(pr[1]);
    if (!within(pd)) continue;
    items.push({ id: 'pen-' + pr[0], type: 'penalty', title: 'Penalty added',
      message: (pr[4] || 'Penalty') + ' — ' + gh(pr[5]) + (pr[6] === 'Paid' ? ' (paid)' : ''), ts: pd.getTime() });
  }

  // Loans issued, and unpaid one-time loans that are due soon or overdue
  var lSheet = ss.getSheetByName('LOANS');
  var lData  = lSheet ? lSheet.getDataRange().getValues() : [];
  for (var l = 1; l < lData.length; l++) {
    var lr = lData[l];
    if (String(lr[2]).trim() !== memberId || lr[11] === 'Voided') continue;
    var ld = new Date(lr[1]);
    if (within(ld)) {
      items.push({ id: 'loan-' + lr[0], type: 'loan', title: 'Loan issued',
        message: gh(lr[4]) + ' loan ' + lr[0] + ' is now active.', ts: ld.getTime() });
    }
    if (lr[11] === 'Paid' || lr[17] === 'Monthly Split') continue;
    var due = new Date(lr[10]);
    if (isNaN(due.getTime())) continue;
    due = new Date(due.getFullYear(), due.getMonth(), due.getDate());
    var diff = Math.round((due - today) / 86400000);
    if (diff > 7) continue;
    var dueTitle = diff < 0 ? 'Loan overdue' : (diff === 0 ? 'Loan due today' : 'Loan due in ' + diff + ' day' + (diff === 1 ? '' : 's'));
    items.push({ id: 'due-' + lr[0] + '-' + Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyyMMdd'),
      type: 'reminder', title: dueTitle,
      message: 'Loan ' + lr[0] + ' — balance ' + gh(lr[9]) + ', due ' + _formatDate(lr[10]) + '.', ts: now.getTime() });
  }

  // Monthly Split installments due soon or overdue
  var sSheet = ss.getSheetByName('MONTHLY_SPLIT_PAYMENTS');
  var sData  = sSheet ? sSheet.getDataRange().getValues() : [];
  for (var s = 1; s < sData.length; s++) {
    var sr = sData[s];
    if (String(sr[2]).trim() !== memberId || sr[11] === 'Paid') continue;
    var sdue = new Date(sr[6]);
    if (isNaN(sdue.getTime())) continue;
    sdue = new Date(sdue.getFullYear(), sdue.getMonth(), sdue.getDate());
    var sdiff = Math.round((sdue - today) / 86400000);
    if (sdiff > 7) continue;
    var sTitle = sdiff < 0 ? 'Installment overdue' : (sdiff === 0 ? 'Installment due today' : 'Installment due in ' + sdiff + ' day' + (sdiff === 1 ? '' : 's'));
    items.push({ id: 'inst-' + sr[1] + '-' + sr[3] + '-' + Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyyMMdd'),
      type: 'reminder', title: sTitle,
      message: 'Installment ' + sr[3] + ' of loan ' + sr[1] + ' — ' + gh(sr[9]) + ', due ' + _formatDate(sr[6]) + '.', ts: now.getTime() });
  }

  // Loan applications that were decided
  var aSheet = ss.getSheetByName('LOAN APPLICATIONS');
  var aData  = aSheet ? aSheet.getDataRange().getValues() : [];
  for (var a = 1; a < aData.length; a++) {
    var ar = aData[a];
    if (String(ar[2]).trim() !== memberId) continue;
    var status = String(ar[7]);
    if (status !== 'Approved' && status !== 'Rejected') continue;
    var ad = new Date(ar[9]);
    if (!within(ad)) continue;
    items.push({ id: 'app-' + ar[0] + '-' + status, type: 'application',
      title: status === 'Approved' ? 'Loan application approved' : 'Loan application declined',
      message: gh(ar[4]) + ' application ' + ar[0] + (status === 'Rejected' && ar[14] ? ' — ' + ar[14] : '.'), ts: ad.getTime() });
  }

  // Contribution reminders (same schedule as the SMS job in Triggers.gs)
  var dom = now.getDate();
  var mRow = null;
  var mData = ss.getSheetByName('MEMBERS').getDataRange().getValues();
  for (var m = 1; m < mData.length; m++) { if (String(mData[m][0]).trim() === memberId) { mRow = mData[m]; break; } }
  if (mRow && mRow[8] === 'Active') {
    var monthKey  = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMM');
    var monthName = Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMMM');
    var target = parseFloat(mRow[9]) || 0;
    if (_contributionTypes(ss)[memberId] === 'Weekly') {
      if (now.getDay() === 0 && weekPaid <= 0) {
        items.push({ id: 'rem-week-' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd'), type: 'reminder',
          title: 'Weekly contribution due today',
          message: (target > 0 ? gh(target / 4) : 'Your weekly contribution') + ' is due today (Sunday).', ts: now.getTime() });
      }
    } else {
      if (monthPaid <= 0 && hadBefore && prevPaid <= 0 && dom >= CONTRIB_FIRST_REMINDER_DAY) {
        items.push({ id: 'rem-missed-' + monthKey, type: 'reminder', title: 'Missed last month\'s contribution',
          message: 'We have no contribution from you for ' + Utilities.formatDate(prevStart, Session.getScriptTimeZone(), 'MMMM') + '. Your ' + monthName + ' contribution is due by the ' + CONTRIB_DUE_DAY + _ordinalSuffix(CONTRIB_DUE_DAY) + '.', ts: now.getTime() });
      }
      if (monthPaid <= 0 && dom >= CONTRIB_DUE_DAY - 3 && dom <= CONTRIB_DUE_DAY) {
        var left = CONTRIB_DUE_DAY - dom;
        items.push({ id: 'rem-due-' + monthKey, type: 'reminder',
          title: left === 0 ? 'Contribution due today' : 'Contribution due in ' + left + ' day' + (left === 1 ? '' : 's'),
          message: 'Your ' + monthName + ' contribution is due by the ' + CONTRIB_DUE_DAY + _ordinalSuffix(CONTRIB_DUE_DAY) + '.', ts: now.getTime() });
      }
      if (target > 0 && monthPaid < target && dom >= CONTRIB_NUDGE_DAY) {
        items.push({ id: 'rem-target-' + monthKey, type: 'reminder', title: 'Behind your monthly target',
          message: gh(target - monthPaid) + ' to go to reach your ' + monthName + ' target of ' + gh(target) + '.', ts: now.getTime() });
      }
    }
  }

  items.sort(function(x, y) { return y.ts - x.ts; });
  return items.slice(0, NOTIF_MAX_ITEMS);
}

function getMemberNotifications(sessionToken, memberId) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true, items: [], unreadCount: 0 };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.', items: [], unreadCount: 0 };

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var items = _notifBuildItems(ss, verifiedId);
    var seen  = _notifSeenSet(verifiedId);
    var recent = Date.now() - NOTIF_UNREAD_DAYS * 86400000;
    var unread = 0;
    items.forEach(function(it) {
      it.unread = !seen[it.id] && it.ts >= recent;
      if (it.unread) unread++;
    });
    return { success: true, items: items, unreadCount: unread };
  } catch (err) { return { success: false, error: err.message, items: [], unreadCount: 0 }; }
}

// Called by the notifications tab with the ids it just displayed.
function markNotificationsSeen(sessionToken, memberId, ids) {
  try {
    var verifiedId = _verifyMemberSession(sessionToken);
    if (!verifiedId) return { success: false, sessionExpired: true };
    if (verifiedId !== String(memberId).trim()) return { success: false, error: 'Not authorized.' };
    var clean = (ids || []).filter(function(id) { return typeof id === 'string' && id.length <= 80; }).slice(0, 60);
    var seen = Object.keys(_notifSeenSet(verifiedId));
    clean.forEach(function(id) { if (seen.indexOf(id) === -1) seen.push(id); });
    PropertiesService.getScriptProperties().setProperty(_notifSeenKey(verifiedId), JSON.stringify(seen.slice(-80)));
    return { success: true };
  } catch (err) { return { success: false, error: err.message }; }
}