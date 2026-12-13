/**
 * @fileoverview Server-side controller, caching, validation, and Google Sheets persistence
 * for Sir Parashurambhau College (Empowered Autonomous), Pune — Employee Work Distribution System.
 */

var CACHE_KEYS = {
  MASTER_DATA: 'SP_COLLEGE_MASTER_DATA_V2'
};
var CACHE_TTL_SECONDS = 300; // 5 minutes for master reference tables
var HOD_SESSION_PREFIX = 'SP_HOD_SESSION_';
var HOD_SESSION_TTL_SECONDS = 21600; // 6 hours
var DEFAULT_TEST_SPREADSHEET_ID = '1oWtGmFqAMnUj6vnluD0GlavsOHEog6erT231p5nrmcg';

var SUPPORTED_WORK_CATEGORIES = [
  'Office Peon',
  'Lab Attendant',
  'Lab Assistant',
  'Library Attendant',
  'Library Clerk',
  'Office Clerk'
];

/**
 * Web App entry point.
 */
function doGet() {
  var template = HtmlService.createTemplateFromFile('Index');
  return template
    .evaluate()
    .setTitle('SP College Pune | Employee Work Distribution System')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Includes partial HTML files (Stylesheet, JavaScript) inside Index.html.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Optional helper for standalone deployments: stores the target Spreadsheet ID in Script Properties.
 * Run once from Apps Script editor if this project is not container-bound to the Google Sheet.
 *
 * @param {string} spreadsheetId
 */
function setTargetSpreadsheetId(spreadsheetId) {
  if (!spreadsheetId || typeof spreadsheetId !== 'string') {
    throw new Error('Please provide a valid Google Spreadsheet ID.');
  }
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', spreadsheetId.trim());
  invalidateAppCache();
}

/**
 * Resolves the active or configured Google Spreadsheet.
 * Falls back to DEFAULT_TEST_SPREADSHEET_ID when running standalone without Script Properties.
 * @private
 */
function getWorkbook_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  var propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (propId) {
    return SpreadsheetApp.openById(propId);
  }
  if (DEFAULT_TEST_SPREADSHEET_ID) {
    return SpreadsheetApp.openById(DEFAULT_TEST_SPREADSHEET_ID);
  }
  throw new Error(
    'No active spreadsheet found. Bind this script to your Google Sheet or call setTargetSpreadsheetId(id).'
  );
}

/**
 * Convenience helper to explicitly bind Script Properties to the Test Sheet.
 */
function useTestSpreadsheet() {
  setTargetSpreadsheetId(DEFAULT_TEST_SPREADSHEET_ID);
}

/**
 * Clears cached master data so admin edits in Google Sheets take effect immediately.
 */
function invalidateAppCache() {
  try {
    CacheService.getScriptCache().remove(CACHE_KEYS.MASTER_DATA);
  } catch (err) {
    Logger.log('Cache clear warning: ' + err.message);
  }
}

/**
 * Returns reference data and — ONLY when authenticated via session token or Authorized_Email —
 * returns the logged-in HOD's own previous submissions, strength/drafts, and department tracking.
 *
 * @param {string} sessionToken Optional existing session token
 */
function getInitialAppData(sessionToken) {
  try {
    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);

    var masterData = getCachedMasterData_(ss);
    var defaultYear = normalizeSpaces_(masterData.config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var yearOptions = parseAcademicYearOptions_(masterData.config.ACADEMIC_YEAR_OPTIONS, defaultYear);
    var activeEmail = getSafeActiveUserEmail_();
    var auth = verifyHodSession_(ss, '', sessionToken, masterData.hodMappings);

    var scopedPayload = {
      requiresLogin: !auth.ok,
      authenticatedHod: auth.ok ? auth.hodName : '',
      hodSessionToken: auth.ok ? auth.token : '',
      departmentStrengths: {},
      departmentDrafts: {},
      departmentTracking: [],
      recentSubmissions: []
    };

    if (auth.ok) {
      var hodScoped = buildHodScopedBundle_(ss, masterData, auth.hodName, defaultYear);
      scopedPayload.departmentStrengths = hodScoped.departmentStrengths;
      scopedPayload.departmentDrafts = hodScoped.departmentDrafts;
      scopedPayload.departmentTracking = hodScoped.departmentTracking;
      scopedPayload.recentSubmissions = hodScoped.recentSubmissions;
    }

    return {
      ok: true,
      data: {
        config: masterData.config,
        academicYears: yearOptions,
        defaultAcademicYear: defaultYear,
        hodMappings: masterData.hodMappings,
        employees: masterData.employees,
        activitiesByCategory: masterData.activitiesByCategory,
        supportedCategories: SUPPORTED_WORK_CATEGORIES,
        strengthLevels: CONSOLIDATED_STRENGTH_LEVELS,
        requiresLogin: scopedPayload.requiresLogin,
        authenticatedHod: scopedPayload.authenticatedHod,
        hodSessionToken: scopedPayload.hodSessionToken,
        departmentStrengths: scopedPayload.departmentStrengths,
        departmentDrafts: scopedPayload.departmentDrafts,
        departmentTracking: scopedPayload.departmentTracking,
        recentSubmissions: scopedPayload.recentSubmissions,
        currentUserEmail: activeEmail
      }
    };
  } catch (err) {
    Logger.log('getInitialAppData error: ' + err.stack);
    return {
      ok: false,
      messageEn: 'Failed to load application data: ' + err.message,
      messageMr: 'अॅप डेटा लोड करण्यात अडचण आली: ' + err.message
    };
  }
}

/**
 * Authenticates an HOD using HOD_Credentials (Access_PIN or Authorized_Email) and returns
 * a session token plus data strictly scoped to that HOD's own department(s).
 *
 * @param {Object} payload { hodName, pin }
 */
function authenticateHodLogin(payload) {
  try {
    var cleanHod = normalizeSpaces_(payload && payload.hodName);
    var cleanPin = String(payload && payload.pin !== undefined && payload.pin !== null ? payload.pin : '').trim();
    if (!cleanHod) {
      return buildValidationError_(
        'HOD_REQUIRED',
        'Please select your HOD / Authority Name to sign in.',
        'लॉगिन करण्यासाठी कृपया प्रथम तुमचे नाव (विभागप्रमुख) निवडा.'
      );
    }

    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);
    var masterData = getCachedMasterData_(ss);
    var hodMappings = masterData.hodMappings || [];

    var canonicalHod = '';
    for (var m = 0; m < hodMappings.length; m++) {
      if (hodMappings[m].hodName.toLowerCase() === cleanHod.toLowerCase()) {
        canonicalHod = hodMappings[m].hodName;
        break;
      }
    }
    if (!canonicalHod) {
      return buildValidationError_(
        'INVALID_HOD',
        'Selected HOD / Authority is not active in HOD_Department_Map.',
        'निवडलेले विभागप्रमुख अधिकृत यादीत सक्रिय नाहीत.'
      );
    }

    var creds = readHodCredentialsDirect_(ss);
    var credRow = null;
    for (var c = 0; c < creds.length; c++) {
      if (creds[c].hodName.toLowerCase() === canonicalHod.toLowerCase()) {
        credRow = creds[c];
        break;
      }
    }
    if (!credRow || !credRow.isActive) {
      return buildValidationError_(
        'HOD_CREDENTIAL_DISABLED',
        'Login is not active for ' + canonicalHod + '. Please contact College Admin.',
        canonicalHod + ' यांच्यासाठी लॉगिन सक्रिय नाही. कृपया महाविद्यालय प्रशासनाशी संपर्क साधा.'
      );
    }

    var activeEmail = getSafeActiveUserEmail_().toLowerCase();
    var emailAuthorized = Boolean(activeEmail && credRow.authorizedEmail && credRow.authorizedEmail.toLowerCase() === activeEmail);
    var pinMatched = Boolean(cleanPin && credRow.accessPin && cleanPin === credRow.accessPin);

    if (!pinMatched && !(emailAuthorized && !cleanPin)) {
      return buildValidationError_(
        'INVALID_CREDENTIALS',
        'Invalid Access PIN for ' + canonicalHod + '. Verify your PIN from College Office / HOD_Credentials sheet.',
        canonicalHod + ' यांच्यासाठी पिन (Access PIN) चुकीचा आहे. कृपया कार्यालयातून पिन तपासा.',
        { loginPin: 'Invalid PIN / पिन चुकीचा आहे' }
      );
    }

    var token = createHodSession_(canonicalHod, activeEmail);
    recordHodLastLogin_(ss, credRow.rowIndex);

    var defaultYear = normalizeSpaces_(masterData.config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var scoped = buildHodScopedBundle_(ss, masterData, canonicalHod, defaultYear);

    return {
      ok: true,
      authenticatedHod: canonicalHod,
      hodSessionToken: token,
      departmentStrengths: scoped.departmentStrengths,
      departmentDrafts: scoped.departmentDrafts,
      departmentTracking: scoped.departmentTracking,
      recentSubmissions: scoped.recentSubmissions,
      messageEn: 'Signed in as ' + canonicalHod + '. Loaded your department data.',
      messageMr: canonicalHod + ' म्हणून यशस्वी लॉगिन झाले. तुमचा विभाग डेटा लोड केला आहे.'
    };
  } catch (err) {
    Logger.log('authenticateHodLogin error: ' + err.stack);
    return {
      ok: false,
      errorCode: 'SERVER_ERROR',
      messageEn: 'Login failed: ' + err.message,
      messageMr: 'लॉगिन करताना त्रुटी आली: ' + err.message
    };
  }
}

/**
 * Invalidates an active HOD session token.
 *
 * @param {string} sessionToken
 */
function logoutHodSession(sessionToken) {
  try {
    var clean = normalizeSpaces_(sessionToken);
    if (clean) {
      CacheService.getScriptCache().remove(HOD_SESSION_PREFIX + clean);
    }
  } catch (err) {
    Logger.log('logoutHodSession warning: ' + err.message);
  }
  return { ok: true };
}

/**
 * Returns active employees for a specific department (live lookup helper).
 *
 * @param {string} departmentName
 */
function getEmployeesByDepartment(departmentName) {
  try {
    var ss = getWorkbook_();
    var masterData = getCachedMasterData_(ss);
    var target = normalizeSpaces_(departmentName).toLowerCase();
    var filtered = masterData.employees.filter(function(emp) {
      return emp.department.toLowerCase() === target;
    });
    return { ok: true, employees: filtered };
  } catch (err) {
    return { ok: false, messageEn: err.message, messageMr: err.message };
  }
}

/**
 * Fetches live recent submissions strictly scoped to the authenticated HOD (and optional department).
 *
 * @param {string} hodName
 * @param {string} departmentFilter
 * @param {string} sessionToken
 */
function getRecentSubmissions(hodName, departmentFilter, sessionToken) {
  try {
    var cleanHod = normalizeSpaces_(hodName);
    if (!cleanHod) {
      return { ok: true, recentSubmissions: [] };
    }
    var ss = getWorkbook_();
    var auth = verifyHodSession_(ss, cleanHod, sessionToken);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN to view previous departmental submissions.',
        'मागील विभाग नोंदी पाहण्यासाठी कृपया प्रथम विभागप्रमुख पिनने लॉगिन करा.'
      );
    }
    var rows = readRecentSubmissions_(ss, auth.hodName, departmentFilter || '', 500);
    return { ok: true, recentSubmissions: rows };
  } catch (err) {
    return { ok: false, messageEn: err.message, messageMr: err.message };
  }
}

/**
 * Validates and persists a work distribution submission.
 * Performs authoritative server-side verification, total calculation, lock synchronization,
 * duplicate detection, and append-only historical recording.
 *
 * @param {Object} payload
 */
function submitWorkDistribution(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return {
      ok: false,
      errorCode: 'LOCK_TIMEOUT',
      messageEn: 'System is busy processing another submission. Please try again in a few seconds.',
      messageMr: 'प्रणाली सध्या दुसरी नोंद जतन करत आहे. कृपया काही सेकंदांनी पुन्हा प्रयत्न करा.'
    };
  }

  try {
    if (!payload || typeof payload !== 'object') {
      return buildValidationError_(
        'INVALID_PAYLOAD',
        'Invalid submission payload.',
        'अवैध फॉर्म डेटा प्राप्त झाला आहे.'
      );
    }

    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);

    // Always read live uncached tables during submission validation
    var config = readConfigMapDirect_(ss);
    var hodMappings = readHodMappingsDirect_(ss);
    var employees = readEmployeesDirect_(ss);
    var activitiesByCategory = readActivitiesDirect_(ss);

    var maxWeeklyHours = parsePositiveNumber_(config.MAX_WEEKLY_HOURS, 100);
    var maxSessionalHours = parseNonNegativeNumber_(config.MAX_SESSIONAL_HOURS, 0); // 0 = no limit
    var minTotalHours = parsePositiveNumber_(config.MIN_TOTAL_HOURS, 0.5);
    var allowZeroActivity = String(config.ALLOW_ZERO_ACTIVITY_HOURS || 'TRUE').toUpperCase() === 'TRUE';
    var duplicateMode = String(config.DUPLICATE_CHECK_MODE || 'PER_PERIOD').toUpperCase();

    var hodName = normalizeSpaces_(payload.hodName);
    var department = normalizeSpaces_(payload.department);
    var employeeRecordId = normalizeSpaces_(payload.employeeRecordId);
    var employeeName = normalizeSpaces_(payload.employeeName);
    var biometricNo = normalizeSpaces_(payload.biometricNo);
    var rawDesignation = normalizeSpaces_(payload.rawDesignation);
    var inTime = formatTimeDisplay_(payload.inTime);
    var outTime = formatTimeDisplay_(payload.outTime);
    var workPeriod = normalizeSpaces_(payload.workPeriod) || normalizeSpaces_(config.DEFAULT_WORK_PERIOD) || 'Weekly / Regular Cycle';
    var remarks = normalizeSpaces_(payload.remarks).slice(0, 500);
    var languageUsed = payload.language === 'mr' ? 'Marathi' : 'English';
    var confirmedDeclaration = payload.confirmedDeclaration === true;

    var fieldErrors = {};
    if (!hodName) fieldErrors.hodName = 'HOD Name is required / विभागप्रमुखांचे नाव आवश्यक आहे.';
    if (!department) fieldErrors.department = 'Department is required / विभाग आवश्यक आहे.';
    if (!employeeRecordId || !employeeName) fieldErrors.employeeName = 'Employee selection is required / कर्मचाऱ्याची निवड आवश्यक आहे.';
    if (!biometricNo) fieldErrors.biometricNo = 'Biometric Number is required / बायोमेट्रिक क्रमांक आवश्यक आहे.';
    if (!rawDesignation) fieldErrors.rawDesignation = 'Designation is required / पदनाम आवश्यक आहे.';
    if (!inTime) fieldErrors.inTime = 'Valid In Time is required / कामावर येण्याची वैध वेळ आवश्यक आहे.';
    if (!outTime) fieldErrors.outTime = 'Valid Out Time is required / कामावरून जाण्याची वैध वेळ आवश्यक आहे.';
    if (!confirmedDeclaration) {
      fieldErrors.confirmedDeclaration = 'Please confirm the verification checkbox / कृपया पडताळणी संमती तपासा.';
    }

    if (Object.keys(fieldErrors).length > 0) {
      return buildValidationError_(
        'REQUIRED_FIELDS_MISSING',
        'Please complete all required fields before submitting.',
        'कृपया सबमिट करण्यापूर्वी सर्व आवश्यक माहिती भरा.',
        fieldErrors
      );
    }

    // 1. Verify HOD authentication & Department authorization
    var auth = verifyHodSession_(ss, hodName, payload.hodSessionToken, hodMappings);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Session expired or not signed in. Please log in with your HOD Access PIN first.',
        'सत्र कालबाह्य झाले आहे किंवा लॉगिन केलेले नाही. कृपया प्रथम विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var hodMatch = findHodMapping_(hodMappings, auth.hodName, department);
    if (!hodMatch) {
      return buildValidationError_(
        'INVALID_HOD_DEPARTMENT',
        'Selected HOD and Department combination is not active in HOD_Department_Map.',
        'निवडलेले विभागप्रमुख आणि विभाग यांची नोंद अधिकृत यादीत सक्रिय नाही.',
        { hodName: 'Invalid HOD-Department mapping', department: 'Invalid HOD-Department mapping' }
      );
    }

    // 1b. Finalized Department Student Strength must be saved and NOT permanently locked
    var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var academicYear = normalizeSpaces_(payload.academicYear) || defaultYear;
    var strengthState = readDepartmentStrengthState_(ss, defaultYear);
    var strengthKey = buildDeptYearKey_(hodMatch.department, academicYear);
    if (strengthState.lockedByKey[strengthKey]) {
      return buildValidationError_(
        'DEPARTMENT_LOCKED',
        'Final submission is already completed and permanently locked for ' + hodMatch.department + ' (' + academicYear + '). No further employee entries or edits are allowed.',
        hodMatch.department + ' (' + academicYear + ') विभागाची अंतिम नोंद आधीच पूर्ण व लॉक झाली आहे. यापुढे कोणतीही नोंद किंवा बदल करता येणार नाही.'
      );
    }
    if (!strengthState.finalByKey[strengthKey]) {
      return buildValidationError_(
        'DEPT_STRENGTH_REQUIRED',
        'Please save & finalize the Department Student Strength & Staffing (Step 2) for ' + hodMatch.department + ' (' + academicYear + ') first.',
        'कृपया प्रथम ' + hodMatch.department + ' (' + academicYear + ') विभागाची विद्यार्थी संख्या व कर्मचारी माहिती (टप्पा २) अंतिम जतन करा.'
      );
    }

    // 2. Verify Employee against Employee_Master (all active employees are available across HODs/departments)
    var empMatch = findVerifiedEmployee_(employees, employeeRecordId, employeeName, biometricNo, rawDesignation);
    if (!empMatch) {
      return buildValidationError_(
        'EMPLOYEE_VERIFICATION_FAILED',
        'Employee details (Name, Biometric No, Designation) do not match active database records.',
        'कर्मचाऱ्याची माहिती (नाव, बायोमेट्रिक क्रमांक, पदनाम) डेटाबेसमधील सक्रिय नोंदींशी जुळत नाही.',
        { employeeName: 'Verification mismatch' }
      );
    }

    var workCategory = empMatch.workCategory;
    if (SUPPORTED_WORK_CATEGORIES.indexOf(workCategory) === -1) {
      return buildValidationError_(
        'UNSUPPORTED_CATEGORY',
        'This designation (' + empMatch.rawDesignation + ') does not have a standard 6-category work distribution template.',
        'या पदनामासाठी (' + empMatch.rawDesignation + ') मानक ६-श्रेणी कार्य वाटप तक्ता लागू नाही.'
      );
    }

    var categoryActivities = activitiesByCategory[workCategory] || [];
    if (categoryActivities.length === 0) {
      return buildValidationError_(
        'NO_ACTIVITIES_CONFIGURED',
        'No active work activities are configured for category: ' + workCategory,
        'या श्रेणीसाठी कोणतीही सक्रिय कामे कॉन्फिगर केलेली नाहीत: ' + workCategory
      );
    }

    // 3. Validate submitted activity hours and recompute totals strictly on server
    var clientHoursMap = payload.activityHours;
    if (!clientHoursMap || typeof clientHoursMap !== 'object' || Array.isArray(clientHoursMap)) {
      return buildValidationError_(
        'INVALID_HOURS_MAP',
        'Activity hours data is missing or malformed.',
        'कामाच्या तासांची माहिती अवैध आहे.'
      );
    }

    var allowedActivityIds = {};
    for (var i = 0; i < categoryActivities.length; i++) {
      allowedActivityIds[categoryActivities[i].activityId] = categoryActivities[i];
    }

    // Reject any unexpected or foreign activity IDs
    var submittedKeys = Object.keys(clientHoursMap);
    for (var k = 0; k < submittedKeys.length; k++) {
      if (!allowedActivityIds[submittedKeys[k]]) {
        return buildValidationError_(
          'INVALID_ACTIVITY_ID',
          'Irrelevant or unauthorized activity ID submitted: ' + submittedKeys[k],
          'असंबंधित किंवा अवैध काम क्रमांक पाठवला गेला आहे: ' + submittedKeys[k]
        );
      }
    }

    var regularHoursTotal = 0;
    var sessionalHoursTotal = 0;
    var totalWorkingHours = 0;
    var validatedBreakdown = [];
    var textParts = [];
    var activityErrors = {};

    for (var j = 0; j < categoryActivities.length; j++) {
      var act = categoryActivities[j];
      var rawVal = clientHoursMap.hasOwnProperty(act.activityId) ? clientHoursMap[act.activityId] : 0;
      if (rawVal === '' || rawVal === null || typeof rawVal === 'undefined') {
        rawVal = 0;
      }

      var numVal = Number(rawVal);
      if (typeof rawVal === 'boolean' || isNaN(numVal) || !isFinite(numVal)) {
        activityErrors[act.activityId] = 'Must be a valid number / वैध संख्या आवश्यक आहे.';
        continue;
      }
      if (numVal < 0) {
        activityErrors[act.activityId] = 'Negative hours are not allowed / ऋण तास अनुमत नाहीत.';
        continue;
      }
      if (act.sectionType !== 'Sessional' && numVal > maxWeeklyHours) {
        activityErrors[act.activityId] =
          'Exceeds maximum allowed weekly hours (' + maxWeeklyHours + ' hrs) / साप्ताहिक कमाल मर्यादेपेक्षा (' + maxWeeklyHours + ' तास) जास्त आहे.';
        continue;
      }
      if (act.sectionType === 'Sessional' && maxSessionalHours > 0 && numVal > maxSessionalHours) {
        activityErrors[act.activityId] =
          'Exceeds maximum allowed sessional hours (' + maxSessionalHours + ' hrs) / सत्रनिहाय मर्यादेपेक्षा (' + maxSessionalHours + ' तास) जास्त आहे.';
        continue;
      }
      if (!allowZeroActivity && numVal === 0) {
        activityErrors[act.activityId] = 'Hours must be greater than 0 / तास ० पेक्षा जास्त असणे आवश्यक आहे.';
        continue;
      }

      var cleanHours = roundHours_(numVal);
      if (act.sectionType === 'Sessional') {
        sessionalHoursTotal = roundHours_(sessionalHoursTotal + cleanHours);
      } else {
        regularHoursTotal = roundHours_(regularHoursTotal + cleanHours);
      }
      totalWorkingHours = roundHours_(totalWorkingHours + cleanHours);

      validatedBreakdown.push({
        activityId: act.activityId,
        sectionType: act.sectionType,
        activityEn: act.activityEn,
        activityMr: act.activityMr,
        hours: cleanHours
      });
      textParts.push(act.activityId + ' (' + act.activityEn + '): ' + cleanHours + 'h');
    }

    if (Object.keys(activityErrors).length > 0) {
      return buildValidationError_(
        'INVALID_ACTIVITY_HOURS',
        'One or more activity hour entries are invalid. Please review highlighted fields.',
        'एक किंवा अधिक कामांच्या तासांची नोंद चुकीची आहे. कृपया अधोरेखित रकाने तपासा.',
        activityErrors
      );
    }

    if (totalWorkingHours < minTotalHours) {
      return buildValidationError_(
        'MIN_TOTAL_NOT_MET',
        'Total working hours must be at least ' + minTotalHours + ' hours.',
        'एकूण कामाचे तास किमान ' + minTotalHours + ' तास असणे आवश्यक आहे.'
      );
    }
    if (regularHoursTotal > maxWeeklyHours) {
      return buildValidationError_(
        'MAX_WEEKLY_EXCEEDED',
        'Total weekly/regular hours (' + regularHoursTotal + ') exceed the configured maximum limit of ' + maxWeeklyHours + ' hours.',
        'एकूण साप्ताहिक / नियमित कामाचे तास (' + regularHoursTotal + ') निर्धारित कमाल मर्यादेपेक्षा (' + maxWeeklyHours + ' तास) जास्त आहेत.'
      );
    }
    if (maxSessionalHours > 0 && sessionalHoursTotal > maxSessionalHours) {
      return buildValidationError_(
        'MAX_SESSIONAL_EXCEEDED',
        'Total sessional hours (' + sessionalHoursTotal + ') exceed the configured limit of ' + maxSessionalHours + ' hours.',
        'एकूण सत्रनिहाय तास (' + sessionalHoursTotal + ') निर्धारित मर्यादेपेक्षा (' + maxSessionalHours + ' तास) जास्त आहेत.'
      );
    }

    // 4. Duplicate submission prevention (append-only safe check)
    var subSheet = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
    var duplicateMatch = checkDuplicateSubmission_(
      subSheet,
      empMatch.biometricNo,
      empMatch.employeeName,
      hodMatch.department,
      workPeriod,
      duplicateMode
    );
    if (duplicateMatch) {
      return buildValidationError_(
        'DUPLICATE_SUBMISSION',
        'Duplicate prevented: A submission for ' +
          empMatch.employeeName +
          ' (Biometric: ' +
          empMatch.biometricNo +
          ') for period "' +
          workPeriod +
          '" already exists (ID: ' +
          duplicateMatch.submissionId +
          ' at ' +
          duplicateMatch.timestamp +
          ').',
        'दुहेरी नोंद प्रतिबंधित: ' +
          empMatch.employeeName +
          ' (बायोमेट्रिक: ' +
          empMatch.biometricNo +
          ') यांची "' +
          workPeriod +
          '" कालावधीसाठी नोंद आधीच जतन आहे (नोंद क्र.: ' +
          duplicateMatch.submissionId +
          ', वेळ: ' +
          duplicateMatch.timestamp +
          ').'
      );
    }

    // 5. Persist append-only records
    var now = new Date();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var timestampFormatted = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss');
    var submissionId =
      'SUB-' +
      Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') +
      '-' +
      String(Math.floor(1000 + Math.random() * 9000));
    var submittedByUser = getSafeActiveUserEmail_() || 'WebApp User';

    var summaryRow = [
      submissionId,
      now,
      workPeriod,
      hodMatch.hodName,
      hodMatch.hodRole,
      hodMatch.department,
      empMatch.employeeRecordId,
      empMatch.employeeName,
      "'" + empMatch.biometricNo, // preserve exact string / leading zeros
      empMatch.rawDesignation,
      workCategory,
      regularHoursTotal,
      sessionalHoursTotal,
      totalWorkingHours,
      textParts.join(' | '),
      JSON.stringify(validatedBreakdown),
      remarks,
      languageUsed,
      submittedByUser,
      'SUBMITTED',
      inTime,
      outTime
    ];

    var nextSubRow = subSheet.getLastRow() + 1;
    subSheet.getRange(nextSubRow, 1, 1, summaryRow.length).setValues([summaryRow]);

    var detailSheet = ss.getSheetByName(SHEET_NAMES.SUBMISSION_DETAILS);
    var detailRows = [];
    for (var d = 0; d < validatedBreakdown.length; d++) {
      var item = validatedBreakdown[d];
      detailRows.push([
        submissionId + '-' + String(d + 1).padStart(2, '0'),
        submissionId,
        now,
        workPeriod,
        hodMatch.hodName,
        hodMatch.department,
        empMatch.employeeName,
        "'" + empMatch.biometricNo,
        empMatch.rawDesignation,
        workCategory,
        item.sectionType,
        item.activityId,
        item.activityEn,
        item.activityMr,
        item.hours,
        inTime,
        outTime
      ]);
    }
    if (detailRows.length > 0) {
      var nextDetailRow = detailSheet.getLastRow() + 1;
      detailSheet.getRange(nextDetailRow, 1, detailRows.length, detailRows[0].length).setValues(detailRows);
    }

    // Clear pending employee work-entry draft while preserving finalized Department_Strength, then refresh summary
    syncDepartmentSummarySheet_(ss);
    var updatedRecent = readRecentSubmissions_(ss, hodMatch.hodName, '', 500);
    var updatedState = readDepartmentStrengthState_(ss, defaultYear);
    var updatedTracking = buildDepartmentTrackingList_(ss, { hodMappings: hodMappings, config: config }, updatedState, academicYear, hodMatch.hodName);

    return {
      ok: true,
      submission: {
        submissionId: submissionId,
        timestamp: timestampFormatted,
        workPeriod: workPeriod,
        hodName: hodMatch.hodName,
        department: hodMatch.department,
        employeeName: empMatch.employeeName,
        biometricNo: empMatch.biometricNo,
        rawDesignation: empMatch.rawDesignation,
        workCategory: workCategory,
        inTime: inTime,
        outTime: outTime,
        regularHoursTotal: regularHoursTotal,
        sessionalHoursTotal: sessionalHoursTotal,
        totalWorkingHours: totalWorkingHours,
        remarks: remarks,
        breakdown: validatedBreakdown
      },
      recentSubmissions: updatedRecent,
      departmentTracking: updatedTracking,
      messageEn: 'Work distribution saved successfully (ID: ' + submissionId + ').',
      messageMr: 'कार्य वाटप नोंद यशस्वीरित्या जतन करण्यात आली (नोंद क्र.: ' + submissionId + ').'
    };
  } catch (err) {
    Logger.log('submitWorkDistribution error: ' + err.stack);
    return {
      ok: false,
      errorCode: 'SERVER_ERROR',
      messageEn: 'Server error while saving submission: ' + err.message,
      messageMr: 'नोंद जतन करताना सर्व्हर त्रुटी आली: ' + err.message
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // ignore release errors
    }
  }
}

/* ============================================================================
 * CONSOLIDATED DEPARTMENT STUDENT STRENGTH, STAFFING & DRAFT TRACKING
 * Supports simultaneous Grant & Non-Grant entry for FY, SY, TY, PG Part I, PG Part II,
 * consolidated Non-Teaching Staff, autosave/drafts, and executive summary sync.
 * Student-Staff Ratio is stored in Sheets & rendered in Final PDF only (never in UI form/draft).
 * ========================================================================== */

var STRENGTH_LIMITS = {
  MAX_STUDENTS: 100000,
  MAX_BATCHES: 500,
  MAX_BATCH_STRENGTH: 500,
  MAX_STAFF: 1000
};

var DEPT_SHORT_CODES = {
  'marathi': 'MAR',
  'political science': 'POL',
  'history': 'HIS',
  'german': 'GER',
  'electronics': 'ELE',
  'examination': 'EXM',
  'sociology': 'SOC',
  'hindi': 'HIN',
  'economics': 'ECO',
  'sanskrit': 'SAN',
  'psychology': 'PSY',
  'english': 'ENG',
  'physical education': 'PED',
  'philosophy': 'PHI',
  'zoology': 'ZOO',
  'chemistry': 'CHE',
  'geography': 'GEO',
  'mathematics': 'MAT',
  'physics': 'PHY',
  'botany': 'BOT',
  'statistics': 'STA',
  'business economics and banking': 'BEB',
  'commerce': 'COM',
  'computer science': 'CSC',
  'b.b.a': 'BBA',
  'biotechnology': 'BIO',
  'microbiology': 'MIC',
  'vice principal arts office': 'VPA',
  'vice principal science office': 'VPS',
  'vice principal jr college office': 'VPJ',
  'principal office': 'PRI',
  'girls hostel': 'GHO',
  'boys hostel': 'BHO',
  'administration': 'ADM',
  'accounts': 'ACC',
  'library': 'LIB',
  'vocational': 'VOC',
  'civil service': 'CIV'
};

function getDepartmentCode_(department, mappingId) {
  var key = normalizeSpaces_(department).toLowerCase();
  if (DEPT_SHORT_CODES[key]) return DEPT_SHORT_CODES[key];
  var clean = normalizeSpaces_(department).replace(/[^a-zA-Z0-9]/g, '').toUpperCase().slice(0, 4);
  return clean || normalizeSpaces_(mappingId) || 'DEP';
}

function buildDeptYearKey_(department, academicYear) {
  return normalizeSpaces_(department).toLowerCase() + '||' + (normalizeSpaces_(academicYear) || '2026-27').toLowerCase();
}

function parseAcademicYearOptions_(raw, defaultYear) {
  var list = String(raw || '')
    .split(',')
    .map(function(s) { return normalizeSpaces_(s); })
    .filter(Boolean);
  if (list.indexOf(defaultYear) === -1) list.unshift(defaultYear);
  return list;
}

/**
 * Validates and saves (or updates) finalized consolidated department student strength & staffing.
 *
 * @param {Object} payload
 */
function saveDepartmentStrength(payload) {
  return persistDepartmentStrengthOrDraft_(payload, false);
}

/**
 * Saves an autosaved / partial draft for a department (Step 2 strength + optional employee work draft).
 * Drafts never overwrite finalized submissions and remain searchable in the HOD Dashboard.
 *
 * @param {Object} payload
 */
function saveDepartmentDraft(payload) {
  return persistDepartmentStrengthOrDraft_(payload, true);
}

/**
 * Returns live departmental tracking dashboard items strictly for the authenticated HOD.
 * Excludes Student-Staff Ratio from dashboard payloads cleanly.
 *
 * @param {string} academicYearFilter
 * @param {string} sessionToken
 * @param {string} hodName
 */
function getDepartmentTrackingData(academicYearFilter, sessionToken, hodName) {
  try {
    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);
    var masterData = getCachedMasterData_(ss);
    var auth = verifyHodSession_(ss, hodName || '', sessionToken, masterData.hodMappings);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please log in as an HOD to view departmental tracking.',
        'विभाग ट्रॅकिंग पाहण्यासाठी कृपया विभागप्रमुख लॉगिन करा.'
      );
    }
    var defaultYear = normalizeSpaces_(masterData.config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var state = readDepartmentStrengthState_(ss, defaultYear);
    var targetYear = normalizeSpaces_(academicYearFilter) || defaultYear;
    var tracking = buildDepartmentTrackingList_(ss, masterData, state, targetYear, auth.hodName);
    return {
      ok: true,
      departmentStrengths: filterStrengthMapByHod_(sanitizeStrengthMapForClient_(state.effectiveByKey), auth.hodName, masterData.hodMappings),
      departmentDrafts: filterStrengthMapByHod_(sanitizeDraftMapForClient_(state.draftByKey), auth.hodName, masterData.hodMappings),
      departmentTracking: tracking
    };
  } catch (err) {
    Logger.log('getDepartmentTrackingData error: ' + err.stack);
    return { ok: false, messageEn: err.message, messageMr: err.message };
  }
}

/**
 * Permanently finalizes and locks a department's data (Strength, Batches, Staff, and Employee Work Entries)
 * so that no further edits or submissions are allowed and the Official Final Departmental PDF unlocks.
 *
 * @param {Object} payload { hodName, department, academicYear, hodSessionToken, confirmedFinal }
 */
function finalizeDepartmentSubmission(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return {
      ok: false,
      errorCode: 'LOCK_TIMEOUT',
      messageEn: 'System is busy. Please try again in a few seconds.',
      messageMr: 'प्रणाली व्यस्त आहे. कृपया काही सेकंदांनी पुन्हा प्रयत्न करा.'
    };
  }

  try {
    if (!payload || typeof payload !== 'object' || payload.confirmedFinal !== true) {
      return buildValidationError_(
        'CONFIRMATION_REQUIRED',
        'Please confirm that all departmental data is complete before final locking.',
        'अंतिम लॉक करण्यापूर्वी कृपया सर्व विभाग माहिती पूर्ण असल्याची खात्री करा.'
      );
    }

    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);
    var config = readConfigMapDirect_(ss);
    var hodMappings = readHodMappingsDirect_(ss);
    var auth = verifyHodSession_(ss, payload.hodName, payload.hodSessionToken, hodMappings);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN before final submission.',
        'अंतिम सबमिट करण्यापूर्वी कृपया विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var department = normalizeSpaces_(payload.department);
    var hodMatch = findHodMapping_(hodMappings, auth.hodName, department);
    if (!hodMatch) {
      return buildValidationError_(
        'INVALID_HOD_DEPARTMENT',
        'Selected HOD and Department combination is not active.',
        'निवडलेले विभागप्रमुख व विभाग सक्रिय नाहीत.'
      );
    }

    var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var academicYear = normalizeSpaces_(payload.academicYear) || defaultYear;
    var deptYearKey = buildDeptYearKey_(hodMatch.department, academicYear);
    var state = readDepartmentStrengthState_(ss, defaultYear);

    if (state.lockedByKey[deptYearKey]) {
      return buildValidationError_(
        'DEPARTMENT_LOCKED',
        hodMatch.department + ' (' + academicYear + ') is already finally submitted and locked.',
        hodMatch.department + ' (' + academicYear + ') आधीच अंतिम सबमिट व लॉक केलेला आहे.'
      );
    }

    var finalRec = state.finalByKey[deptYearKey];
    if (!finalRec) {
      return buildValidationError_(
        'DEPT_STRENGTH_REQUIRED',
        'Please save Step 2 (Department Student Strength & Staffing) before Final Submit & Lock.',
        'अंतिम सबमिट व लॉक करण्यापूर्वी कृपया टप्पा २ (विद्यार्थी संख्या व कर्मचारी माहिती) जतन करा.'
      );
    }

    var subStats = readSubmissionCountsByDept_(ss);
    var deptStat = subStats[hodMatch.department.toLowerCase()] || { count: 0, totalHours: 0 };
    if (finalRec.staffAvailable > 0 && deptStat.count === 0) {
      return buildValidationError_(
        'EMPLOYEE_SUBMISSION_REQUIRED',
        'Please submit work distribution for at least one non-teaching employee in ' + hodMatch.department + ' before Final Submit & Lock.',
        'अंतिम सबमिट व लॉक करण्यापूर्वी कृपया ' + hodMatch.department + ' विभागातील किमान एका शिक्षकेतर कर्मचाऱ्याची कार्य नोंद सबमिट करा.'
      );
    }

    var now = new Date();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var lockedTs = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss');
    var recordId =
      'FIN-' + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') + '-' + String(Math.floor(1000 + Math.random() * 9000));
    var submittedBy = getSafeActiveUserEmail_() || 'WebApp User';

    var lockedSnapshot = JSON.parse(JSON.stringify(finalRec));
    lockedSnapshot.recordId = recordId;
    lockedSnapshot.timestamp = lockedTs;
    lockedSnapshot.hodName = hodMatch.hodName;
    lockedSnapshot.department = hodMatch.department;
    lockedSnapshot.deptCode = hodMatch.deptCode || getDepartmentCode_(hodMatch.department, hodMatch.mappingId);
    lockedSnapshot.academicYear = academicYear;
    lockedSnapshot.status = 'FINAL_SUBMITTED';
    lockedSnapshot.recordType = 'FINAL';
    lockedSnapshot.isLocked = true;
    lockedSnapshot.lockedTimestamp = lockedTs;
    lockedSnapshot.lockedByHod = hodMatch.hodName;

    var rowValuesByHeader = buildStrengthSheetRowMap_(lockedSnapshot, now, 'FINAL_SUBMITTED', 'FINAL', submittedBy, finalRec.languageUsed || 'English');
    var sheet = ensureDepartmentStrengthSheet_(ss);
    appendRowByHeaderMap_(sheet, rowValuesByHeader);
    syncDepartmentSummarySheet_(ss);

    var updatedState = readDepartmentStrengthState_(ss, defaultYear);
    var updatedTracking = buildDepartmentTrackingList_(ss, { hodMappings: hodMappings, config: config }, updatedState, academicYear, hodMatch.hodName);

    return {
      ok: true,
      isLocked: true,
      record: sanitizeStrengthRecordForClient_(lockedSnapshot),
      departmentStrengths: filterStrengthMapByHod_(sanitizeStrengthMapForClient_(updatedState.effectiveByKey), hodMatch.hodName, hodMappings),
      departmentDrafts: filterStrengthMapByHod_(sanitizeDraftMapForClient_(updatedState.draftByKey), hodMatch.hodName, hodMappings),
      departmentTracking: updatedTracking,
      messageEn: 'Departmental data for ' + hodMatch.department + ' (' + academicYear + ') has been permanently finalized & locked. Official Final Departmental PDF is now unlocked.',
      messageMr: hodMatch.department + ' (' + academicYear + ') विभागाची सर्व माहिती कायमची अंतिम सबमिट व लॉक झाली आहे. आता अंतिम विभाग पीडीएफ डाउनलोड/प्रिंट करता येईल.'
    };
  } catch (err) {
    Logger.log('finalizeDepartmentSubmission error: ' + err.stack);
    return {
      ok: false,
      errorCode: 'SERVER_ERROR',
      messageEn: 'Failed to lock final submission: ' + err.message,
      messageMr: 'अंतिम नोंद लॉक करताना त्रुटी आली: ' + err.message
    };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Returns authoritative print data (submissions + finalized strength with calculated dual ratios)
 * exclusively after completion & final locking for printing the official departmental PDF.
 *
 * @param {string} hodName
 * @param {string} departmentFilter
 * @param {string} academicYearFilter
 * @param {string} sessionToken
 */
function getDepartmentPrintData(hodName, departmentFilter, academicYearFilter, sessionToken) {
  try {
    var cleanHod = normalizeSpaces_(hodName);
    if (!cleanHod) {
      return { ok: false, messageEn: 'Select an HOD first.', messageMr: 'कृपया प्रथम विभागप्रमुख निवडा.' };
    }
    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);
    var auth = verifyHodSession_(ss, cleanHod, sessionToken);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN to generate the Final Departmental PDF.',
        'अंतिम विभाग पीडीएफ काढण्यासाठी कृपया विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var config = readConfigMapDirect_(ss);
    var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var targetYear = normalizeSpaces_(academicYearFilter) || defaultYear;
    var deptSummaries = collectHodFinalStrengthSummaries_(ss, auth.hodName, departmentFilter || '', targetYear, defaultYear, false);

    if (deptSummaries.length === 0) {
      return buildValidationError_(
        'NOT_FINALIZED',
        'Departmental PDF is available once Step 2 (Student Strength & Staffing) is saved for this department.',
        'या विभागाची टप्पा २ (विद्यार्थी संख्या व कर्मचारी) माहिती जतन केल्यानंतर विभाग पीडीएफ उपलब्ध होईल.'
      );
    }

    var lockedDeptMap = {};
    for (var sIdx = 0; sIdx < deptSummaries.length; sIdx++) {
      lockedDeptMap[deptSummaries[sIdx].department.toLowerCase()] = true;
    }
    var allSubs = readRecentSubmissions_(ss, auth.hodName, departmentFilter || '', 500).slice().reverse();
    var submissions = allSubs.filter(function(sub) {
      return Boolean(sub.department && lockedDeptMap[sub.department.toLowerCase()]);
    });

    return {
      ok: true,
      hodName: auth.hodName,
      departmentFilter: departmentFilter || '',
      academicYear: targetYear,
      deptSummaries: deptSummaries,
      submissions: submissions
    };
  } catch (err) {
    return { ok: false, messageEn: err.message, messageMr: err.message };
  }
}

/**
 * Core persistence engine for finalized strength records and partial/autosave drafts.
 * @private
 */
function persistDepartmentStrengthOrDraft_(payload, isDraft) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return {
      ok: false,
      errorCode: 'LOCK_TIMEOUT',
      messageEn: 'System is busy. Please try again in a few seconds.',
      messageMr: 'प्रणाली व्यस्त आहे. कृपया काही सेकंदांनी पुन्हा प्रयत्न करा.'
    };
  }

  try {
    if (!payload || typeof payload !== 'object') {
      return buildValidationError_('INVALID_PAYLOAD', 'Invalid strength data.', 'अवैध माहिती प्राप्त झाली आहे.');
    }

    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);
    var config = readConfigMapDirect_(ss);
    var hodMappings = readHodMappingsDirect_(ss);

    var hodName = normalizeSpaces_(payload.hodName);
    var department = normalizeSpaces_(payload.department);
    var auth = verifyHodSession_(ss, hodName, payload.hodSessionToken, hodMappings);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN before saving or modifying department records.',
        'विभाग माहिती जतन करण्यापूर्वी कृपया विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var hodMatch = department ? findHodMapping_(hodMappings, auth.hodName, department) : null;
    if (!hodMatch) {
      return buildValidationError_(
        'INVALID_HOD_DEPARTMENT',
        'Please select a valid HOD and Department first.',
        'कृपया प्रथम वैध विभागप्रमुख व विभाग निवडा.',
        { hodName: 'Required', department: 'Required' }
      );
    }

    var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var academicYear = normalizeSpaces_(payload.academicYear) || defaultYear;
    var deptCode = hodMatch.deptCode || getDepartmentCode_(hodMatch.department, hodMatch.mappingId);
    var deptYearKey = buildDeptYearKey_(hodMatch.department, academicYear);
    var priorState = readDepartmentStrengthState_(ss, defaultYear);

    if (priorState.lockedByKey[deptYearKey]) {
      return buildValidationError_(
        'DEPARTMENT_LOCKED',
        'Final submission is already completed and permanently locked for ' + hodMatch.department + ' (' + academicYear + '). No further editing is permitted.',
        hodMatch.department + ' (' + academicYear + ') विभागाची अंतिम नोंद पूर्ण व लॉक झालेली आहे. यापुढे कोणताही बदल करता येणार नाही.'
      );
    }

    var hasPracticals = payload.hasPracticals === true;
    var levelsIn = payload.levels && typeof payload.levels === 'object' ? payload.levels : {};
    var fieldErrors = {};
    var levelsOut = {};
    var classTotals = {};
    var totals = { grant: 0, nonGrant: 0, batchesGrant: 0, batchesNonGrant: 0, batches: 0 };
    var juniorGrant = 0;
    var juniorNonGrant = 0;
    var seniorGrant = 0;
    var seniorNonGrant = 0;

    for (var l = 0; l < STRENGTH_LEVELS.length; l++) {
      var lvDef = STRENGTH_LEVELS[l];
      var lvKey = lvDef.key;
      var isJunior = lvDef.tier === 'JUNIOR';
      levelsOut[lvKey] = {};
      var rowGrant = 0;
      var rowNonGrant = 0;
      var rowBatchesGrant = 0;
      var rowBatchesNonGrant = 0;

      for (var f = 0; f < STRENGTH_FUNDING.length; f++) {
        var fKey = STRENGTH_FUNDING[f].key;
        var cell = levelsIn[lvKey] && levelsIn[lvKey][fKey] ? levelsIn[lvKey][fKey] : {};
        var base = 'str-' + lvKey + '-' + fKey + '-';

        var students = parseCount_(cell.students, STRENGTH_LIMITS.MAX_STUDENTS);
        var batches = hasPracticals ? parseCount_(cell.batches, STRENGTH_LIMITS.MAX_BATCHES) : 0;
        var batchStrength = hasPracticals ? parseCount_(cell.batchStrength, STRENGTH_LIMITS.MAX_BATCH_STRENGTH) : 0;

        if (!isDraft) {
          if (students === null) fieldErrors[base + 'students'] = countErrorText_(STRENGTH_LIMITS.MAX_STUDENTS);
          if (batches === null) fieldErrors[base + 'batches'] = countErrorText_(STRENGTH_LIMITS.MAX_BATCHES);
          if (batchStrength === null) fieldErrors[base + 'batchStrength'] = countErrorText_(STRENGTH_LIMITS.MAX_BATCH_STRENGTH);
          if (batches !== null && batchStrength !== null) {
            if (batches > 0 && batchStrength === 0) {
              fieldErrors[base + 'batchStrength'] = 'Enter students per batch / प्रति बॅच विद्यार्थी संख्या भरा.';
            } else if (batchStrength > 0 && batches === 0) {
              fieldErrors[base + 'batches'] = 'Enter number of batches / बॅचेसची संख्या भरा.';
            }
          }
        }

        var safeStudents = students === null ? 0 : students;
        var safeBatches = batches === null ? 0 : batches;
        var safeBatchStr = batchStrength === null ? 0 : batchStrength;

        levelsOut[lvKey][fKey] = {
          students: safeStudents,
          batches: safeBatches,
          batchStrength: safeBatchStr
        };
        if (fKey === 'GRANT') {
          rowGrant = safeStudents;
          rowBatchesGrant = safeBatches;
          totals.grant += safeStudents;
          totals.batchesGrant += safeBatches;
          if (isJunior) juniorGrant += safeStudents;
          else seniorGrant += safeStudents;
        } else {
          rowNonGrant = safeStudents;
          rowBatchesNonGrant = safeBatches;
          totals.nonGrant += safeStudents;
          totals.batchesNonGrant += safeBatches;
          if (isJunior) juniorNonGrant += safeStudents;
          else seniorNonGrant += safeStudents;
        }
        totals.batches += safeBatches;
      }
      classTotals[lvKey] = {
        grant: rowGrant,
        nonGrant: rowNonGrant,
        total: rowGrant + rowNonGrant,
        batchesGrant: rowBatchesGrant,
        batchesNonGrant: rowBatchesNonGrant,
        batchesTotal: rowBatchesGrant + rowBatchesNonGrant
      };
    }

    var rawStaffAvail = normalizeSpaces_(payload.staffAvailable);
    var rawAdditionalStaff = normalizeSpaces_(payload.additionalStaffRequired);
    var staffAvailable = parseCount_(rawStaffAvail, STRENGTH_LIMITS.MAX_STAFF);
    var additionalStaff = parseCount_(rawAdditionalStaff, STRENGTH_LIMITS.MAX_STAFF);

    if (!isDraft) {
      if (staffAvailable === null) fieldErrors['str-staffAvailable'] = countErrorText_(STRENGTH_LIMITS.MAX_STAFF);
      if (additionalStaff === null) fieldErrors['str-additionalStaff'] = countErrorText_(STRENGTH_LIMITS.MAX_STAFF);
      if (rawStaffAvail === '') {
        fieldErrors['str-staffAvailable'] = 'Required / आवश्यक.';
      }
      if (rawAdditionalStaff === '') {
        fieldErrors['str-additionalStaff'] = 'Required (enter 0 if none) / आवश्यक (नसल्यास ० भरा).';
      }
    }

    if (!isDraft && Object.keys(fieldErrors).length > 0) {
      return buildValidationError_(
        'INVALID_STRENGTH',
        'Please correct the highlighted student strength / staffing fields.',
        'कृपया अधोरेखित विद्यार्थी संख्या / कर्मचारी रकाने दुरुस्त करा.',
        fieldErrors
      );
    }

    var safeStaffAvail = staffAvailable === null ? 0 : staffAvailable;
    var safeAdditional = additionalStaff === null ? 0 : additionalStaff;
    var totalStaffPlanned = safeStaffAvail + safeAdditional;
    var juniorTotal = juniorGrant + juniorNonGrant;
    var seniorTotal = seniorGrant + seniorNonGrant;
    var totalStudents = juniorTotal + seniorTotal;
    var ratioSeniorOnly = formatStaffStudentRatio_(seniorTotal, safeStaffAvail);
    var ratioSeniorOnlyAfter = formatStaffStudentRatio_(seniorTotal, totalStaffPlanned);
    var ratioNow = formatStaffStudentRatio_(totalStudents, safeStaffAvail);
    var ratioAfter = formatStaffStudentRatio_(totalStudents, totalStaffPlanned);
    var remarks = normalizeSpaces_(payload.remarks).slice(0, 500);
    var languageUsed = payload.language === 'mr' ? 'Marathi' : 'English';

    var workDraft = payload.workDraft && typeof payload.workDraft === 'object' ? payload.workDraft : null;

    var hadPriorFinal = Boolean(priorState.finalByKey[deptYearKey]);
    var rowStatus = isDraft ? 'DRAFT' : (hadPriorFinal ? 'UPDATED' : 'SUBMITTED');
    var recordType = isDraft ? 'DRAFT' : 'FINAL';

    var now = new Date();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var prefix = isDraft ? 'DRF-' : 'STR-';
    var recordId =
      prefix + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') + '-' + String(Math.floor(1000 + Math.random() * 9000));
    var submittedBy = getSafeActiveUserEmail_() || 'WebApp User';

    var record = {
      recordId: recordId,
      timestamp: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'),
      hodName: hodMatch.hodName,
      department: hodMatch.department,
      deptCode: deptCode,
      academicYear: academicYear,
      hasPracticals: hasPracticals,
      fundingType: 'CONSOLIDATED',
      mode: 'CONSOLIDATED',
      status: rowStatus,
      recordType: recordType,
      isLocked: false,
      lockedTimestamp: '',
      lockedByHod: '',
      levels: levelsOut,
      classTotals: classTotals,
      juniorGrant: juniorGrant,
      juniorNonGrant: juniorNonGrant,
      juniorTotal: juniorTotal,
      seniorGrant: seniorGrant,
      seniorNonGrant: seniorNonGrant,
      seniorTotal: seniorTotal,
      totalStudentsGrant: totals.grant,
      totalStudentsNonGrant: totals.nonGrant,
      totalStudents: totalStudents,
      totalBatchesGrant: totals.batchesGrant,
      totalBatchesNonGrant: totals.batchesNonGrant,
      totalPracticalBatches: totals.batches,
      staffAvailable: safeStaffAvail,
      staffAvailableInput: rawStaffAvail,
      additionalStaffRequired: safeAdditional,
      additionalStaffInput: rawAdditionalStaff,
      totalStaffPlanned: totalStaffPlanned,
      seniorOnlyRatio: ratioSeniorOnly,
      seniorOnlyRatioAfter: ratioSeniorOnlyAfter,
      staffStudentRatio: ratioNow,
      ratioAfterAdditional: ratioAfter,
      remarks: remarks,
      workDraft: workDraft,
      languageUsed: languageUsed
    };

    var rowValuesByHeader = buildStrengthSheetRowMap_(record, now, rowStatus, recordType, submittedBy, languageUsed);
    var sheet = ensureDepartmentStrengthSheet_(ss);
    appendRowByHeaderMap_(sheet, rowValuesByHeader);
    syncDepartmentSummarySheet_(ss);

    var updatedState = readDepartmentStrengthState_(ss, defaultYear);
    var updatedTracking = buildDepartmentTrackingList_(ss, { hodMappings: hodMappings, config: config }, updatedState, academicYear, hodMatch.hodName);

    return {
      ok: true,
      isDraft: isDraft,
      record: sanitizeStrengthRecordForClient_(record),
      departmentStrengths: filterStrengthMapByHod_(sanitizeStrengthMapForClient_(updatedState.effectiveByKey), hodMatch.hodName, hodMappings),
      departmentDrafts: filterStrengthMapByHod_(sanitizeDraftMapForClient_(updatedState.draftByKey), hodMatch.hodName, hodMappings),
      departmentTracking: updatedTracking,
      messageEn: isDraft
        ? 'Draft saved for ' + hodMatch.department + ' (' + academicYear + ').'
        : (hadPriorFinal
          ? 'Updated consolidated student strength & staffing saved for ' + hodMatch.department + ' (' + academicYear + ').'
          : 'Consolidated student strength & staffing saved for ' + hodMatch.department + ' (' + academicYear + ').'),
      messageMr: isDraft
        ? hodMatch.department + ' (' + academicYear + ') विभागाचा मसुदा (Draft) जतन झाला.'
        : hodMatch.department + ' (' + academicYear + ') विभागाची एकत्रित विद्यार्थी संख्या व कर्मचारी माहिती जतन झाली.'
    };
  } catch (err) {
    Logger.log('persistDepartmentStrengthOrDraft_ error: ' + err.stack);
    return {
      ok: false,
      errorCode: 'SERVER_ERROR',
      messageEn: 'Server error while saving department data: ' + err.message,
      messageMr: 'विभाग माहिती जतन करताना सर्व्हर त्रुटी आली: ' + err.message
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // ignore release errors
    }
  }
}

/**
 * Builds the Department_Strength header->value map cleanly for both Save Strength and Final Submit & Lock.
 * @private
 */
function buildStrengthSheetRowMap_(record, nowDate, rowStatus, recordType, submittedBy, languageUsed) {
  var ct = record.classTotals || {};
  var map = {
    Record_ID: record.recordId,
    Timestamp: nowDate,
    HOD_Name: record.hodName,
    Department: record.department,
    Has_Practicals: record.hasPracticals ? 'YES' : 'NO',
    Funding_Type: 'Consolidated',
    Total_Students_Grant: record.totalStudentsGrant,
    Total_Students_NonGrant: record.totalStudentsNonGrant,
    Total_Students: record.totalStudents,
    Total_Practical_Batches: record.totalPracticalBatches,
    Staff_Available: record.staffAvailable,
    Additional_Staff_Required: record.additionalStaffRequired,
    Staff_Student_Ratio: record.staffStudentRatio,
    Ratio_After_Additional_Staff: record.ratioAfterAdditional,
    Remarks: record.remarks || '',
    Language_Used: languageUsed || 'English',
    Submitted_By_User: submittedBy || 'WebApp User',
    Status: rowStatus,
    Strength_JSON: JSON.stringify(record),
    Academic_Year: record.academicYear,
    Department_Code: record.deptCode,
    FY_Total: ct.FY ? ct.FY.total : 0,
    SY_Total: ct.SY ? ct.SY.total : 0,
    TY_Total: ct.TY ? ct.TY.total : 0,
    PG1_Total: ct.PG1 ? ct.PG1.total : 0,
    PG2_Total: ct.PG2 ? ct.PG2.total : 0,
    Total_Staff_Planned: record.totalStaffPlanned,
    Record_Type: recordType,
    Work_Draft_JSON: record.workDraft ? JSON.stringify(record.workDraft) : '',
    XI_Total: ct.XI ? ct.XI.total : 0,
    XII_Total: ct.XII ? ct.XII.total : 0,
    Junior_Students_Grant: record.juniorGrant || 0,
    Junior_Students_NonGrant: record.juniorNonGrant || 0,
    Junior_Students_Total: record.juniorTotal || 0,
    Senior_Students_Grant: record.seniorGrant || 0,
    Senior_Students_NonGrant: record.seniorNonGrant || 0,
    Senior_Students_Total: record.seniorTotal || 0,
    Senior_Only_Ratio: record.seniorOnlyRatio || 'N/A',
    Senior_Only_Ratio_After: record.seniorOnlyRatioAfter || 'N/A',
    Is_Locked: record.isLocked ? 'TRUE' : 'FALSE',
    Locked_Timestamp: record.lockedTimestamp || '',
    Locked_By_Hod: record.lockedByHod || ''
  };
  for (var rl = 0; rl < STRENGTH_LEVELS.length; rl++) {
    var lv = STRENGTH_LEVELS[rl].key;
    for (var rf = 0; rf < STRENGTH_FUNDING.length; rf++) {
      var colPart = STRENGTH_FUNDING[rf].colPart;
      var c = record.levels && record.levels[lv] && record.levels[lv][STRENGTH_FUNDING[rf].key]
        ? record.levels[lv][STRENGTH_FUNDING[rf].key]
        : { students: 0, batches: 0, batchStrength: 0 };
      map[lv + '_' + colPart + '_Students'] = c.students;
      map[lv + '_' + colPart + '_Practical_Batches'] = c.batches;
      map[lv + '_' + colPart + '_Batch_Strength'] = c.batchStrength;
    }
  }
  return map;
}

/**
 * Appends a row aligning every value dynamically with the sheet's existing column headers.
 * @private
 */
function appendRowByHeaderMap_(sheet, map) {
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var row = [];
  for (var i = 0; i < headers.length; i++) {
    var col = normalizeSpaces_(headers[i]);
    row.push(map.hasOwnProperty(col) ? map[col] : '');
  }
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}

/**
 * Strips all Student-Staff Ratio fields before sending strength or draft records to browser form/UI.
 * Ratios are preserved in Google Sheets and only rendered inside Final PDF exports/printing.
 * @private
 */
function sanitizeStrengthRecordForClient_(rec) {
  if (!rec) return null;
  var copy = JSON.parse(JSON.stringify(rec));
  delete copy.staffStudentRatio;
  delete copy.ratioAfterAdditional;
  delete copy.seniorOnlyRatio;
  delete copy.seniorOnlyRatioAfter;
  return copy;
}

function sanitizeStrengthMapForClient_(map) {
  var out = {};
  var keys = Object.keys(map || {});
  for (var i = 0; i < keys.length; i++) {
    out[keys[i]] = sanitizeStrengthRecordForClient_(map[keys[i]]);
  }
  return out;
}

function sanitizeDraftMapForClient_(map) {
  return sanitizeStrengthMapForClient_(map);
}

/**
 * Reads all rows from Department_Strength and consolidates legacy Grant / Non-Grant rows cleanly
 * without losing historical data. Also maintains per-(dept, academicYear) drafts.
 * @private
 */
function readDepartmentStrengthState_(ss, defaultAcademicYear) {
  var defYear = normalizeSpaces_(defaultAcademicYear) || '2026-27';
  var sheet = ss.getSheetByName(SHEET_NAMES.DEPT_STRENGTH);
  var out = {
    finalByKey: {},
    draftByKey: {},
    effectiveByKey: {},
    lockedByKey: {},
    finalByDeptFallback: {}
  };
  if (!sheet || sheet.getLastRow() <= 1) return out;

  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function(h) { return normalizeSpaces_(h); });
  var idx = {};
  for (var h = 0; h < headers.length; h++) {
    if (headers[h]) idx[headers[h]] = h;
  }

  var deptIdx = idx.Department !== undefined ? idx.Department : 3;
  var statusIdx = idx.Status !== undefined ? idx.Status : 59;
  var jsonIdx = idx.Strength_JSON !== undefined ? idx.Strength_JSON : 60;
  var yearIdx = idx.Academic_Year !== undefined ? idx.Academic_Year : -1;
  var recTypeIdx = idx.Record_Type !== undefined ? idx.Record_Type : -1;
  var tsIdx = idx.Timestamp !== undefined ? idx.Timestamp : 1;
  var fundingIdx = idx.Funding_Type !== undefined ? idx.Funding_Type : 5;
  var workDraftIdx = idx.Work_Draft_JSON !== undefined ? idx.Work_Draft_JSON : -1;
  var isLockedIdx = idx.Is_Locked !== undefined ? idx.Is_Locked : -1;
  var lockedTsIdx = idx.Locked_Timestamp !== undefined ? idx.Locked_Timestamp : -1;
  var lockedByIdx = idx.Locked_By_Hod !== undefined ? idx.Locked_By_Hod : -1;

  // Group chronologically so we can merge legacy single-funding rows cleanly
  var buckets = {};
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var dept = normalizeSpaces_(row[deptIdx]);
    if (!dept) continue;

    var status = normalizeSpaces_(row[statusIdx] || 'SUBMITTED').toUpperCase();
    if (status === 'VOID' || status === 'CANCELLED') continue;

    var parsed = null;
    try {
      parsed = JSON.parse(String(row[jsonIdx] || '{}'));
    } catch (e) {
      parsed = {};
    }
    var year = (yearIdx >= 0 ? normalizeSpaces_(row[yearIdx]) : '') || normalizeSpaces_(parsed.academicYear) || defYear;
    var recType = (recTypeIdx >= 0 ? normalizeSpaces_(row[recTypeIdx]).toUpperCase() : '') ||
      (status === 'DRAFT' ? 'DRAFT' : 'FINAL');
    var tsVal = row[tsIdx];
    var tsFormatted = parsed.timestamp || (tsVal instanceof Date ? Utilities.formatDate(tsVal, tz, 'dd/MM/yyyy HH:mm') : normalizeSpaces_(tsVal));
    var fundingRaw = normalizeSpaces_(parsed.fundingType || row[fundingIdx]).toUpperCase();
    var workDraft = parsed.workDraft || null;
    if (!workDraft && workDraftIdx >= 0 && row[workDraftIdx]) {
      try { workDraft = JSON.parse(String(row[workDraftIdx])); } catch (e2) { workDraft = null; }
    }
    var rowIsLocked = (isLockedIdx >= 0 && String(row[isLockedIdx] || '').trim().toUpperCase() === 'TRUE') ||
      status === 'FINAL_SUBMITTED' ||
      parsed.isLocked === true;
    var rowLockedTs = (lockedTsIdx >= 0 ? normalizeSpaces_(row[lockedTsIdx]) : '') || normalizeSpaces_(parsed.lockedTimestamp) || (rowIsLocked ? tsFormatted : '');
    var rowLockedBy = (lockedByIdx >= 0 ? normalizeSpaces_(row[lockedByIdx]) : '') || normalizeSpaces_(parsed.lockedByHod) || normalizeSpaces_(parsed.hodName);

    var key = buildDeptYearKey_(dept, year);
    if (!buckets[key]) {
      buckets[key] = {
        dept: dept,
        academicYear: year,
        legacyGrant: null,
        legacyNonGrant: null,
        consolidatedFinal: null,
        finalCount: 0,
        lastFinalSeq: 0,
        latestDraft: null,
        lastDraftSeq: 0,
        isLocked: false,
        lockedTimestamp: '',
        lockedByHod: ''
      };
    }
    var b = buckets[key];
    var normRec = normalizeStrengthRecordObject_(parsed, dept, year, tsFormatted, status, workDraft);

    if (recType === 'DRAFT' || status === 'DRAFT') {
      b.latestDraft = normRec;
      b.lastDraftSeq = r;
    } else {
      b.finalCount++;
      b.lastFinalSeq = r;
      if (rowIsLocked) {
        b.isLocked = true;
        b.lockedTimestamp = rowLockedTs;
        b.lockedByHod = rowLockedBy;
      }
      if (fundingRaw === 'CONSOLIDATED' || fundingRaw === 'BOTH' || normRec.mode === 'CONSOLIDATED') {
        b.consolidatedFinal = normRec;
      } else if (fundingRaw === 'NONGRANT' || fundingRaw === 'NON-GRANT') {
        b.legacyNonGrant = normRec;
      } else {
        b.legacyGrant = normRec;
      }
    }
  }

  var keys = Object.keys(buckets);
  for (var k = 0; k < keys.length; k++) {
    var bKey = keys[k];
    var bucket = buckets[bKey];
    var finalRec = null;

    if (bucket.consolidatedFinal) {
      finalRec = bucket.consolidatedFinal;
      finalRec.status = bucket.isLocked ? 'FINAL_SUBMITTED' : (bucket.finalCount > 1 ? 'UPDATED' : 'SUBMITTED');
      finalRec.versionCount = bucket.finalCount;
    } else if (bucket.legacyGrant || bucket.legacyNonGrant) {
      finalRec = mergeLegacyGrantAndNonGrantRecords_(bucket.legacyGrant, bucket.legacyNonGrant, bucket.finalCount);
    }

    if (finalRec) {
      if (bucket.isLocked) {
        finalRec.isLocked = true;
        finalRec.status = 'FINAL_SUBMITTED';
        finalRec.lockedTimestamp = bucket.lockedTimestamp;
        finalRec.lockedByHod = bucket.lockedByHod;
        out.lockedByKey[bKey] = finalRec;
      }
      out.finalByKey[bKey] = finalRec;
      out.finalByDeptFallback[bucket.dept.toLowerCase()] = finalRec;
    }
    if (!bucket.isLocked && bucket.latestDraft && bucket.lastDraftSeq > bucket.lastFinalSeq) {
      bucket.latestDraft.status = 'DRAFT';
      out.draftByKey[bKey] = bucket.latestDraft;
    }

    if (finalRec) {
      out.effectiveByKey[bKey] = finalRec;
    }
  }
  return out;
}

/**
 * Ensures consistent fields (classTotals, Junior/Senior subtotals, dual ratios, lock state).
 * @private
 */
function normalizeStrengthRecordObject_(parsed, dept, year, timestampStr, status, workDraft) {
  var levels = parsed && parsed.levels ? JSON.parse(JSON.stringify(parsed.levels)) : {};
  var classTotals = {};
  var totalGrant = 0;
  var totalNonGrant = 0;
  var totalBatchesGrant = 0;
  var totalBatchesNonGrant = 0;
  var juniorGrant = 0;
  var juniorNonGrant = 0;
  var seniorGrant = 0;
  var seniorNonGrant = 0;
  var hasPracticals = Boolean(parsed && parsed.hasPracticals);

  for (var l = 0; l < STRENGTH_LEVELS.length; l++) {
    var lvDef = STRENGTH_LEVELS[l];
    var lv = lvDef.key;
    var isJunior = lvDef.tier === 'JUNIOR';
    if (!levels[lv]) levels[lv] = {};
    if (!levels[lv].GRANT) levels[lv].GRANT = { students: 0, batches: 0, batchStrength: 0 };
    if (!levels[lv].NONGRANT) levels[lv].NONGRANT = { students: 0, batches: 0, batchStrength: 0 };

    var gS = Number(levels[lv].GRANT.students || 0);
    var ngS = Number(levels[lv].NONGRANT.students || 0);
    var gB = hasPracticals ? Number(levels[lv].GRANT.batches || 0) : 0;
    var ngB = hasPracticals ? Number(levels[lv].NONGRANT.batches || 0) : 0;

    levels[lv].GRANT.students = gS;
    levels[lv].GRANT.batches = gB;
    levels[lv].GRANT.batchStrength = hasPracticals ? Number(levels[lv].GRANT.batchStrength || 0) : 0;
    levels[lv].NONGRANT.students = ngS;
    levels[lv].NONGRANT.batches = ngB;
    levels[lv].NONGRANT.batchStrength = hasPracticals ? Number(levels[lv].NONGRANT.batchStrength || 0) : 0;

    totalGrant += gS;
    totalNonGrant += ngS;
    totalBatchesGrant += gB;
    totalBatchesNonGrant += ngB;
    if (isJunior) {
      juniorGrant += gS;
      juniorNonGrant += ngS;
    } else {
      seniorGrant += gS;
      seniorNonGrant += ngS;
    }
    classTotals[lv] = {
      grant: gS,
      nonGrant: ngS,
      total: gS + ngS,
      batchesGrant: gB,
      batchesNonGrant: ngB,
      batchesTotal: gB + ngB
    };
  }

  var staffAvail = Number(parsed && parsed.staffAvailable !== undefined ? parsed.staffAvailable : 0);
  var additionalStaff = Number(parsed && parsed.additionalStaffRequired !== undefined ? parsed.additionalStaffRequired : 0);
  var totalStaffPlanned = staffAvail + additionalStaff;
  var juniorTotal = juniorGrant + juniorNonGrant;
  var seniorTotal = seniorGrant + seniorNonGrant;
  var totalStudents = juniorTotal + seniorTotal;
  var isLocked = status === 'FINAL_SUBMITTED' || Boolean(parsed && parsed.isLocked);

  return {
    recordId: parsed.recordId || '',
    timestamp: timestampStr || parsed.timestamp || '',
    hodName: parsed.hodName || '',
    department: parsed.department || dept,
    deptCode: parsed.deptCode || getDepartmentCode_(dept, ''),
    academicYear: parsed.academicYear || year,
    hasPracticals: hasPracticals,
    fundingType: parsed.fundingType || 'CONSOLIDATED',
    mode: parsed.mode || '',
    status: isLocked ? 'FINAL_SUBMITTED' : (status || parsed.status || 'SUBMITTED'),
    isLocked: isLocked,
    lockedTimestamp: parsed.lockedTimestamp || (isLocked ? timestampStr : ''),
    lockedByHod: parsed.lockedByHod || (isLocked ? (parsed.hodName || '') : ''),
    levels: levels,
    classTotals: classTotals,
    juniorGrant: juniorGrant,
    juniorNonGrant: juniorNonGrant,
    juniorTotal: juniorTotal,
    seniorGrant: seniorGrant,
    seniorNonGrant: seniorNonGrant,
    seniorTotal: seniorTotal,
    totalStudentsGrant: totalGrant,
    totalStudentsNonGrant: totalNonGrant,
    totalStudents: totalStudents,
    totalBatchesGrant: totalBatchesGrant,
    totalBatchesNonGrant: totalBatchesNonGrant,
    totalPracticalBatches: totalBatchesGrant + totalBatchesNonGrant,
    staffAvailable: staffAvail,
    staffAvailableInput: parsed.staffAvailableInput !== undefined ? String(parsed.staffAvailableInput) : String(staffAvail),
    additionalStaffRequired: additionalStaff,
    additionalStaffInput: parsed.additionalStaffInput !== undefined ? String(parsed.additionalStaffInput) : String(additionalStaff),
    totalStaffPlanned: totalStaffPlanned,
    seniorOnlyRatio: formatStaffStudentRatio_(seniorTotal, staffAvail),
    seniorOnlyRatioAfter: formatStaffStudentRatio_(seniorTotal, totalStaffPlanned),
    staffStudentRatio: formatStaffStudentRatio_(totalStudents, staffAvail),
    ratioAfterAdditional: formatStaffStudentRatio_(totalStudents, totalStaffPlanned),
    remarks: parsed.remarks || '',
    workDraft: workDraft || parsed.workDraft || null,
    languageUsed: parsed.languageUsed || 'English'
  };
}

/**
 * Merges legacy separate Grant and Non-Grant records for the same department & year
 * into one unified consolidated view without altering or deleting sheet history.
 * @private
 */
function mergeLegacyGrantAndNonGrantRecords_(grantRec, nonGrantRec, finalCount) {
  var latest = nonGrantRec && (!grantRec || String(nonGrantRec.recordId) >= String(grantRec.recordId)) ? nonGrantRec : grantRec;
  var mergedLevels = {};
  for (var l = 0; l < STRENGTH_LEVELS.length; l++) {
    var lv = STRENGTH_LEVELS[l].key;
    mergedLevels[lv] = {
      GRANT: grantRec && grantRec.levels && grantRec.levels[lv] && grantRec.levels[lv].GRANT
        ? JSON.parse(JSON.stringify(grantRec.levels[lv].GRANT))
        : { students: 0, batches: 0, batchStrength: 0 },
      NONGRANT: nonGrantRec && nonGrantRec.levels && nonGrantRec.levels[lv] && nonGrantRec.levels[lv].NONGRANT
        ? JSON.parse(JSON.stringify(nonGrantRec.levels[lv].NONGRANT))
        : { students: 0, batches: 0, batchStrength: 0 }
    };
  }
  var mergedSeed = {
    recordId: latest.recordId,
    timestamp: latest.timestamp,
    hodName: latest.hodName,
    department: latest.department,
    deptCode: latest.deptCode,
    academicYear: latest.academicYear,
    hasPracticals: Boolean((grantRec && grantRec.hasPracticals) || (nonGrantRec && nonGrantRec.hasPracticals)),
    fundingType: 'CONSOLIDATED',
    mode: 'MERGED_LEGACY',
    levels: mergedLevels,
    staffAvailable: latest.staffAvailable,
    additionalStaffRequired: latest.additionalStaffRequired,
    remarks: [grantRec && grantRec.remarks, nonGrantRec && nonGrantRec.remarks].filter(Boolean).join(' | ')
  };
  var norm = normalizeStrengthRecordObject_(mergedSeed, latest.department, latest.academicYear, latest.timestamp, 'SUBMITTED', null);
  norm.status = finalCount > 1 && !(grantRec && nonGrantRec && finalCount === 2) ? 'UPDATED' : 'SUBMITTED';
  norm.mergedLegacy = Boolean(grantRec && nonGrantRec);
  return norm;
}

/**
 * Reads per-department submission stats from Work_Submissions for dashboard tracking & summary sheet.
 * @private
 */
function readSubmissionCountsByDept_(ss) {
  var stats = {};
  var sheet = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
  if (!sheet || sheet.getLastRow() <= 1) return stats;

  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var status = normalizeSpaces_(row[19]).toUpperCase();
    if (status === 'VOID' || status === 'CANCELLED') continue;
    var dept = normalizeSpaces_(row[5]).toLowerCase();
    if (!dept) continue;
    if (!stats[dept]) {
      stats[dept] = { count: 0, totalHours: 0, lastUpdated: '' };
    }
    stats[dept].count++;
    stats[dept].totalHours = roundHours_(stats[dept].totalHours + Number(row[13] || 0));
    var ts = row[1];
    stats[dept].lastUpdated = ts instanceof Date ? Utilities.formatDate(ts, tz, 'dd/MM/yyyy HH:mm') : String(ts || '');
  }
  return stats;
}

/**
 * Builds the searchable HOD tracking dashboard list across all departments in HOD_Department_Map.
 * Includes Not Started, Draft / Partially Filled, Submitted, and Updated statuses.
 * Never exposes Student-Staff Ratio.
 * @private
 */
function buildDepartmentTrackingList_(ss, masterData, state, academicYear, hodFilter) {
  var config = masterData && masterData.config ? masterData.config : readConfigMapDirect_(ss);
  var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
  var targetYear = normalizeSpaces_(academicYear) || defaultYear;
  var hodMappings = masterData && masterData.hodMappings ? masterData.hodMappings : readHodMappingsDirect_(ss);
  var subStats = readSubmissionCountsByDept_(ss);
  var targetHod = normalizeSpaces_(hodFilter).toLowerCase();

  var seenDept = {};
  var list = [];
  for (var i = 0; i < hodMappings.length; i++) {
    var m = hodMappings[i];
    if (targetHod && m.hodName.toLowerCase() !== targetHod) continue;
    var deptKey = m.department.toLowerCase();
    if (seenDept[deptKey]) continue;
    seenDept[deptKey] = true;

    var key = buildDeptYearKey_(m.department, targetYear);
    var fin = state.finalByKey[key] || null;
    var drf = state.draftByKey[key] || null;
    var subStat = subStats[deptKey] || { count: 0, totalHours: 0, lastUpdated: '' };
    var isLocked = Boolean((fin && fin.isLocked) || state.lockedByKey[key]);

    var statusCode = 'NOT_STARTED';
    if (isLocked) {
      statusCode = 'FINAL_SUBMITTED';
    } else if (drf && !fin) {
      statusCode = 'DRAFT';
    } else if (fin) {
      statusCode = fin.status === 'UPDATED' ? 'UPDATED' : 'SUBMITTED';
    } else if (subStat.count > 0) {
      statusCode = 'DRAFT';
    }

    var activeRec = drf || fin;
    var lastUpdated = (drf && drf.timestamp) || (fin && fin.timestamp) || subStat.lastUpdated || '';
    var hasGrant = Boolean(activeRec && activeRec.totalStudentsGrant > 0);
    var hasNonGrant = Boolean(activeRec && activeRec.totalStudentsNonGrant > 0);
    var fundingCategory = hasGrant && hasNonGrant ? 'BOTH' : hasGrant ? 'GRANT' : hasNonGrant ? 'NONGRANT' : 'NONE';
    var readyForFinalLock = Boolean(!isLocked && fin && !drf && (subStat.count > 0 || fin.staffAvailable === 0));

    list.push({
      deptCode: m.deptCode || getDepartmentCode_(m.department, m.mappingId),
      mappingId: m.mappingId,
      department: m.department,
      departmentMr: m.departmentMr || m.department,
      hodName: m.hodName,
      hodRole: m.hodRole,
      academicYear: targetYear,
      statusCode: statusCode,
      isLocked: isLocked,
      lockedTimestamp: fin && fin.lockedTimestamp ? fin.lockedTimestamp : '',
      readyForFinalLock: readyForFinalLock,
      hasPendingDraft: Boolean(drf),
      fundingCategory: fundingCategory,
      hasGrant: hasGrant,
      hasNonGrant: hasNonGrant,
      lastUpdated: lastUpdated,
      juniorTotal: activeRec ? (activeRec.juniorTotal || 0) : 0,
      seniorTotal: activeRec ? (activeRec.seniorTotal || 0) : 0,
      totalStudentsGrant: activeRec ? activeRec.totalStudentsGrant : 0,
      totalStudentsNonGrant: activeRec ? activeRec.totalStudentsNonGrant : 0,
      totalStudents: activeRec ? activeRec.totalStudents : 0,
      totalPracticalBatches: activeRec ? (activeRec.totalPracticalBatches || 0) : 0,
      staffAvailable: activeRec ? activeRec.staffAvailable : 0,
      additionalStaffRequired: activeRec ? activeRec.additionalStaffRequired : 0,
      totalStaffPlanned: activeRec ? activeRec.totalStaffPlanned : 0,
      workSubmissionsCount: subStat.count,
      totalAssignedHours: subStat.totalHours
    });
  }

  list.sort(function(a, b) {
    return a.department.localeCompare(b.department);
  });
  return list;
}

/**
 * Rebuilds the clean executive Department_Master_Summary tab from live sheet data.
 * Aligns 44 columns cleanly (XI, XII, Junior Total, FY..PG2, Senior Total, Dual Ratios, Lock Status).
 * @private
 */
function syncDepartmentSummarySheet_(ss) {
  var sheet = ensureDepartmentSummarySheet_(ss);
  var config = readConfigMapDirect_(ss);
  var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
  var hodMappings = readHodMappingsDirect_(ss);
  var state = readDepartmentStrengthState_(ss, defaultYear);
  var subStats = readSubmissionCountsByDept_(ss);

  var seenDept = {};
  var deptList = [];
  for (var i = 0; i < hodMappings.length; i++) {
    var m = hodMappings[i];
    var dk = m.department.toLowerCase();
    if (seenDept[dk]) continue;
    seenDept[dk] = true;
    deptList.push(m);
  }
  deptList.sort(function(a, b) { return a.department.localeCompare(b.department); });

  var statusLabels = {
    NOT_STARTED: 'Not Started',
    DRAFT: 'Draft / Partially Filled',
    SUBMITTED: 'Submitted (Editable)',
    UPDATED: 'Updated (Editable)',
    FINAL_SUBMITTED: 'Final Submitted & Locked'
  };

  var rows = [];
  for (var j = 0; j < deptList.length; j++) {
    var dm = deptList[j];
    var key = buildDeptYearKey_(dm.department, defaultYear);
    var fin = state.finalByKey[key] || null;
    var drf = state.draftByKey[key] || null;
    var rec = fin || drf;
    var isLocked = Boolean((fin && fin.isLocked) || state.lockedByKey[key]);
    var subStat = subStats[dm.department.toLowerCase()] || { count: 0, totalHours: 0, lastUpdated: '' };

    var stCode = 'NOT_STARTED';
    if (isLocked) stCode = 'FINAL_SUBMITTED';
    else if (drf && !fin) stCode = 'DRAFT';
    else if (fin) stCode = fin.status === 'UPDATED' ? 'UPDATED' : 'SUBMITTED';
    else if (subStat.count > 0) stCode = 'DRAFT';

    function cg(lv, field) {
      return rec && rec.classTotals && rec.classTotals[lv] ? Number(rec.classTotals[lv][field] || 0) : 0;
    }

    rows.push([
      dm.deptCode || getDepartmentCode_(dm.department, dm.mappingId),
      dm.department,
      dm.hodName,
      defaultYear,
      !isLocked && drf && fin ? 'Updated (Draft Pending)' : statusLabels[stCode],
      isLocked ? 'LOCKED' : 'OPEN',
      (rec && rec.timestamp) || subStat.lastUpdated || '',
      cg('XI', 'grant'), cg('XI', 'nonGrant'), cg('XI', 'total'),
      cg('XII', 'grant'), cg('XII', 'nonGrant'), cg('XII', 'total'),
      rec ? (rec.juniorTotal || 0) : 0,
      cg('FY', 'grant'), cg('FY', 'nonGrant'), cg('FY', 'total'),
      cg('SY', 'grant'), cg('SY', 'nonGrant'), cg('SY', 'total'),
      cg('TY', 'grant'), cg('TY', 'nonGrant'), cg('TY', 'total'),
      cg('PG1', 'grant'), cg('PG1', 'nonGrant'), cg('PG1', 'total'),
      cg('PG2', 'grant'), cg('PG2', 'nonGrant'), cg('PG2', 'total'),
      rec ? (rec.seniorTotal || 0) : 0,
      rec ? rec.totalStudentsGrant : 0,
      rec ? rec.totalStudentsNonGrant : 0,
      rec ? rec.totalStudents : 0,
      rec ? (rec.hasPracticals ? 'YES' : 'NO') : 'NO',
      rec ? rec.totalPracticalBatches : 0,
      rec ? rec.staffAvailable : 0,
      rec ? rec.additionalStaffRequired : 0,
      rec ? rec.totalStaffPlanned : 0,
      rec ? (rec.seniorOnlyRatio || 'N/A') : 'N/A',
      rec ? (rec.seniorOnlyRatioAfter || 'N/A') : 'N/A',
      rec ? (rec.staffStudentRatio || 'N/A') : 'N/A',
      rec ? (rec.ratioAfterAdditional || 'N/A') : 'N/A',
      subStat.count,
      subStat.totalHours
    ]);
  }

  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
  }
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    sheet.autoResizeColumns(1, rows[0].length);
  }
}

/**
 * Collects finalized (and optionally only locked) Department_Strength records for an HOD's PDF report.
 * @private
 */
function collectHodFinalStrengthSummaries_(ss, hodName, departmentFilter, academicYear, defaultYear, requireLocked) {
  var mappings = readHodMappingsDirect_(ss);
  var state = readDepartmentStrengthState_(ss, defaultYear);
  var hTarget = normalizeSpaces_(hodName).toLowerCase();
  var dTarget = normalizeSpaces_(departmentFilter).toLowerCase();
  var targetYear = normalizeSpaces_(academicYear) || defaultYear;
  var seen = {};
  var list = [];

  for (var i = 0; i < mappings.length; i++) {
    var m = mappings[i];
    if (m.hodName.toLowerCase() !== hTarget) continue;
    if (dTarget && m.department.toLowerCase() !== dTarget) continue;
    var dk = m.department.toLowerCase();
    if (seen[dk]) continue;
    seen[dk] = true;

    var key = buildDeptYearKey_(m.department, targetYear);
    var rec = state.finalByKey[key] || state.finalByDeptFallback[dk] || null;
    if (!rec) continue;
    if (requireLocked && !rec.isLocked) continue;
    list.push(rec);
  }
  return list;
}

/**
 * Parses a whole-number count in [0, max]. Blank counts as 0. Returns null when invalid.
 * @private
 */
function parseCount_(val, max) {
  if (val === '' || val === null || typeof val === 'undefined') return 0;
  if (typeof val === 'boolean') return null;
  var n = Number(val);
  if (isNaN(n) || !isFinite(n) || n < 0 || n > max || Math.floor(n) !== n) return null;
  return n;
}

/** @private */
function countErrorText_(max) {
  return 'Enter a whole number from 0 to ' + max + ' / ० ते ' + max + ' मधील पूर्ण संख्या भरा.';
}

/**
 * Staff : Student ratio as "1 : N" (students per staff member). Guards against division by zero.
 * @private
 */
function formatStaffStudentRatio_(students, staff) {
  var totalStudents = Number(students || 0);
  var totalStaff = Number(staff || 0);
  if (!isFinite(totalStudents) || totalStudents < 0) totalStudents = 0;
  if (!isFinite(totalStaff) || totalStaff <= 0) return 'N/A (No Staff)';
  return '1 : ' + String(Math.round((totalStudents / totalStaff) * 10) / 10);
}

/* ============================================================================
 * CACHING & SHEET DATA READERS (Batch reads for optimal performance)
 * ========================================================================== */

/**
 * Reads master reference tables with CacheService fallback.
 * @private
 */
function getCachedMasterData_(ss) {
  var cache = CacheService.getScriptCache();
  try {
    var cachedJson = cache.get(CACHE_KEYS.MASTER_DATA);
    if (cachedJson) {
      return JSON.parse(cachedJson);
    }
  } catch (e) {
    Logger.log('Cache read skipped: ' + e.message);
  }

  var data = {
    config: readConfigMapDirect_(ss),
    hodMappings: readHodMappingsDirect_(ss),
    employees: readEmployeesDirect_(ss),
    activitiesByCategory: readActivitiesDirect_(ss)
  };

  try {
    var serialized = JSON.stringify(data);
    if (serialized.length < 95000) {
      cache.put(CACHE_KEYS.MASTER_DATA, serialized, CACHE_TTL_SECONDS);
    }
  } catch (e) {
    Logger.log('Cache write skipped: ' + e.message);
  }

  return data;
}

/**
 * Reads Config tab into a key-value object.
 * @private
 */
function readConfigMapDirect_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  var map = {};
  if (!sheet || sheet.getLastRow() <= 1) return map;

  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    var k = normalizeSpaces_(values[i][0]);
    if (k) {
      map[k] = String(values[i][1] === null || typeof values[i][1] === 'undefined' ? '' : values[i][1]).trim();
    }
  }
  return map;
}

/**
 * Reads active HOD-to-Department mappings.
 * @private
 */
function readHodMappingsDirect_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.HOD_MAP);
  var list = [];
  if (!sheet || sheet.getLastRow() <= 1) return list;

  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(normalizeSpaces_);
  var idx = {};
  for (var h = 0; h < headers.length; h++) {
    if (headers[h]) idx[headers[h]] = h;
  }
  var hasPin = idx.HOD_PINs !== undefined || idx.HOD_PIN !== undefined;
  var cId = idx.Mapping_ID !== undefined ? idx.Mapping_ID : 0;
  var cSr = idx.Sr_No !== undefined ? idx.Sr_No : 1;
  var cHod = idx.HOD_Name !== undefined ? idx.HOD_Name : 2;
  var cRole = idx.HOD_Role_Designation !== undefined ? idx.HOD_Role_Designation : (hasPin ? 4 : 3);
  var cDept = idx.Department_Name !== undefined ? idx.Department_Name : (hasPin ? 5 : 4);
  var cDeptMr = idx.Department_Name_MR !== undefined ? idx.Department_Name_MR : (hasPin ? 6 : 5);
  var cAlias = idx.Sheet_Department_Aliases !== undefined ? idx.Sheet_Department_Aliases : (hasPin ? 7 : 6);
  var cGroup = idx.Authority_Group !== undefined ? idx.Authority_Group : (hasPin ? 8 : 7);
  var cActive = idx.Is_Active !== undefined ? idx.Is_Active : (hasPin ? 9 : 8);

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var isActive = String(row[cActive] || 'TRUE').trim().toUpperCase() !== 'FALSE';
    if (!isActive) continue;

    var hodName = normalizeSpaces_(row[cHod]);
    var department = normalizeSpaces_(row[cDept]);
    if (!hodName || !department) continue;

    list.push({
      mappingId: normalizeSpaces_(row[cId]),
      srNo: normalizeSpaces_(row[cSr]),
      deptCode: getDepartmentCode_(department, row[cId]),
      hodName: hodName,
      hodRole: normalizeSpaces_(row[cRole]),
      department: department,
      departmentMr: normalizeSpaces_(row[cDeptMr]) || department,
      aliases: String(row[cAlias] || '')
        .split(',')
        .map(function(s) { return normalizeSpaces_(s); })
        .filter(Boolean),
      authorityGroup: normalizeSpaces_(row[cGroup])
    });
  }
  list.sort(function(a, b) {
    var byHod = a.hodName.localeCompare(b.hodName);
    if (byHod !== 0) return byHod;
    return a.department.localeCompare(b.department);
  });
  return list;
}

/**
 * Reads active employee records from Employee_Master.
 * @private
 */
function readEmployeesDirect_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.EMPLOYEE_MASTER);
  var list = [];
  if (!sheet || sheet.getLastRow() <= 1) return list;

  var values = sheet.getDataRange().getValues();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var headers = values[0].map(function(h) { return normalizeSpaces_(h); });
  var inTimeIdx = headers.indexOf('In_Time');
  var outTimeIdx = headers.indexOf('Out_Time');
  var isActiveIdx = headers.indexOf('Is_Active');
  if (isActiveIdx === -1) isActiveIdx = 11;

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var isActive = String(row[isActiveIdx] || 'TRUE').trim().toUpperCase() !== 'FALSE';
    if (!isActive) continue;

    var empName = normalizeSpaces_(row[1]);
    var dept = normalizeSpaces_(row[2]);
    var bio = normalizeSpaces_(row[4]);
    var rawDesig = normalizeSpaces_(row[5]);
    if (!empName || !dept) continue;

    // Person override wins (applies even before the next Employee_Master sync)
    var workCategory = PERSON_CATEGORY_OVERRIDES[bio] || normalizeSpaces_(row[6]) || resolveWorkCategory_(bio, rawDesig, dept);
    list.push({
      employeeRecordId: normalizeSpaces_(row[0]),
      employeeName: empName,
      department: dept,
      rawDepartment: normalizeSpaces_(row[3]),
      biometricNo: bio,
      rawDesignation: rawDesig,
      workCategory: workCategory,
      employmentType: normalizeSpaces_(row[7]),
      gender: normalizeSpaces_(row[8]),
      inTime: inTimeIdx >= 0 ? formatSheetTimeTo24h_(row[inTimeIdx], tz) : '',
      outTime: outTimeIdx >= 0 ? formatSheetTimeTo24h_(row[outTimeIdx], tz) : ''
    });
  }

  list.sort(function(a, b) {
    return a.employeeName.localeCompare(b.employeeName);
  });
  return list;
}

/**
 * Reads active work activities grouped by Work_Category.
 * @private
 */
function readActivitiesDirect_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.WORK_ACTIVITIES);
  var grouped = {};
  if (!sheet || sheet.getLastRow() <= 1) return grouped;

  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var isActive = String(row[10] || 'TRUE').trim().toUpperCase() !== 'FALSE';
    if (!isActive) continue;

    var category = normalizeSpaces_(row[1]);
    var activityId = normalizeSpaces_(row[0]);
    if (!category || !activityId) continue;

    if (!grouped[category]) grouped[category] = [];
    grouped[category].push({
      activityId: activityId,
      workCategory: category,
      workCategoryMr: normalizeSpaces_(row[2]),
      sectionType: normalizeSpaces_(row[3]) || 'Regular',
      sectionLabelEn: normalizeSpaces_(row[4]),
      sectionLabelMr: normalizeSpaces_(row[5]),
      displayOrder: Number(row[6] || 0),
      activityEn: normalizeSpaces_(row[7]),
      activityMr: normalizeSpaces_(row[8]),
      sessionRef: normalizeSpaces_(row[9])
    });
  }

  Object.keys(grouped).forEach(function(cat) {
    grouped[cat].sort(function(a, b) {
      return a.displayOrder - b.displayOrder;
    });
  });

  return grouped;
}

/**
 * Reads active historical submissions (newest first) strictly for a specific HOD.
 * @private
 */
function readRecentSubmissions_(ss, hodFilter, departmentFilter, limit) {
  var sheet = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
  var hodTarget = normalizeSpaces_(hodFilter).toLowerCase();
  if (!sheet || sheet.getLastRow() <= 1 || !hodTarget) return [];

  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var values = sheet.getDataRange().getValues();
  var deptTarget = normalizeSpaces_(departmentFilter).toLowerCase();
  var maxRows = limit || 500;
  var out = [];

  for (var i = values.length - 1; i >= 1; i--) {
    var row = values[i];
    var status = normalizeSpaces_(row[19]).toUpperCase();
    if (status === 'VOID' || status === 'CANCELLED') continue;

    var rowHod = normalizeSpaces_(row[3]);
    if (rowHod.toLowerCase() !== hodTarget) continue;

    var dept = normalizeSpaces_(row[5]);
    if (deptTarget && dept.toLowerCase() !== deptTarget) continue;

    var ts = row[1];
    var tsText = ts instanceof Date
      ? Utilities.formatDate(ts, tz, 'dd/MM/yyyy HH:mm')
      : String(ts || '');

    var breakdown = [];
    try {
      breakdown = JSON.parse(String(row[15] || '[]'));
    } catch (e) {
      breakdown = [];
    }

    out.push({
      submissionId: normalizeSpaces_(row[0]),
      timestamp: tsText,
      workPeriod: normalizeSpaces_(row[2]),
      hodName: rowHod,
      hodRole: normalizeSpaces_(row[4]),
      department: dept,
      employeeRecordId: normalizeSpaces_(row[6]),
      employeeName: normalizeSpaces_(row[7]),
      biometricNo: normalizeSpaces_(row[8]),
      rawDesignation: normalizeSpaces_(row[9]),
      workCategory: normalizeSpaces_(row[10]),
      regularHoursTotal: Number(row[11] || 0),
      sessionalHoursTotal: Number(row[12] || 0),
      totalWorkingHours: Number(row[13] || 0),
      remarks: normalizeSpaces_(row[16]),
      status: normalizeSpaces_(row[19]) || 'SUBMITTED',
      inTime: normalizeSpaces_(row[20]),
      outTime: normalizeSpaces_(row[21]),
      breakdown: breakdown
    });

    if (out.length >= maxRows) break;
  }
  return out;
}

/* ============================================================================
 * SERVER-SIDE VERIFICATION & DUPLICATE PREVENTION HELPERS
 * ========================================================================== */

/**
 * @private
 */
function findHodMapping_(mappings, hodName, department) {
  var hTarget = hodName.toLowerCase();
  var dTarget = department.toLowerCase();
  for (var i = 0; i < mappings.length; i++) {
    var m = mappings[i];
    if (m.hodName.toLowerCase() !== hTarget) continue;
    if (m.department.toLowerCase() === dTarget) return m;
    for (var a = 0; a < m.aliases.length; a++) {
      if (m.aliases[a].toLowerCase() === dTarget) return m;
    }
  }
  return null;
}

/**
 * @private
 */
function findVerifiedEmployee_(employees, recordId, employeeName, biometricNo, rawDesignation) {
  var idTarget = recordId.toLowerCase();
  var nTarget = employeeName.toLowerCase();
  var bTarget = biometricNo.toLowerCase();
  var desigTarget = rawDesignation.toLowerCase();

  for (var i = 0; i < employees.length; i++) {
    var e = employees[i];
    if (e.employeeRecordId.toLowerCase() !== idTarget) continue;
    if (
      e.employeeName.toLowerCase() === nTarget &&
      e.biometricNo.toLowerCase() === bTarget &&
      e.rawDesignation.toLowerCase() === desigTarget
    ) {
      return e;
    }
  }
  return null;
}

/**
 * Checks Work_Submissions for duplicate submission in the same period or rapid double-submit.
 * @private
 */
function checkDuplicateSubmission_(subSheet, biometricNo, employeeName, department, workPeriod, mode) {
  if (!subSheet || subSheet.getLastRow() <= 1) return null;

  var values = subSheet.getDataRange().getValues();
  var tz = subSheet.getParent().getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var nowMs = new Date().getTime();
  var bioKey = biometricNo.toLowerCase();
  var nameKey = employeeName.toLowerCase();
  var deptKey = department.toLowerCase();
  var periodKey = workPeriod.toLowerCase();

  for (var i = values.length - 1; i >= 1; i--) {
    var row = values[i];
    var status = normalizeSpaces_(row[19]).toUpperCase();
    if (status === 'VOID' || status === 'CANCELLED') continue;

    var rowBio = normalizeSpaces_(row[8]).toLowerCase();
    var rowName = normalizeSpaces_(row[7]).toLowerCase();
    var rowDept = normalizeSpaces_(row[5]).toLowerCase();
    var rowPeriod = normalizeSpaces_(row[2]).toLowerCase();

    if (rowBio === bioKey && rowName === nameKey && rowDept === deptKey) {
      var ts = row[1];
      var tsMs = ts instanceof Date ? ts.getTime() : 0;
      var tsText = ts instanceof Date
        ? Utilities.formatDate(ts, tz, 'dd/MM/yyyy HH:mm:ss')
        : String(ts || '');

      if (mode === 'PER_PERIOD' && rowPeriod === periodKey) {
        return { submissionId: normalizeSpaces_(row[0]), timestamp: tsText };
      }

      // Rapid double-submit guard (within 30 seconds) for the same period when PER_PERIOD is disabled
      if (mode !== 'PER_PERIOD' && rowPeriod === periodKey && tsMs && nowMs - tsMs < 30000) {
        return { submissionId: normalizeSpaces_(row[0]), timestamp: tsText };
      }
    }
  }
  return null;
}

/**
 * @private
 */
function buildValidationError_(code, messageEn, messageMr, fieldErrors) {
  return {
    ok: false,
    errorCode: code,
    messageEn: messageEn,
    messageMr: messageMr,
    fieldErrors: fieldErrors || {}
  };
}

/**
 * @private
 */
function normalizeSpaces_(val) {
  if (val === null || typeof val === 'undefined') return '';
  return String(val).replace(/\s+/g, ' ').trim();
}

/**
 * @private
 */
function roundHours_(num) {
  return Math.round(num * 100) / 100;
}

/**
 * @private
 */
function parsePositiveNumber_(val, fallback) {
  var n = Number(val);
  return !isNaN(n) && isFinite(n) && n > 0 ? n : fallback;
}

/**
 * @private
 */
function parseNonNegativeNumber_(val, fallback) {
  if (val === '' || val === null || typeof val === 'undefined') return fallback;
  var n = Number(val);
  return !isNaN(n) && isFinite(n) && n >= 0 ? n : fallback;
}

/**
 * Parses HH:mm or hh:mm AM/PM into clean display format (e.g. "10:00 AM", "05:30 PM").
 * Returns empty string if invalid.
 * @private
 */
function formatTimeDisplay_(val) {
  var s = normalizeSpaces_(val);
  if (!s) return '';
  var m12 = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)$/i);
  if (m12) {
    var h12 = parseInt(m12[1], 10);
    var mins12 = m12[2];
    var mer = m12[3].toUpperCase();
    if (h12 < 1 || h12 > 12 || parseInt(mins12, 10) > 59) return '';
    return String(h12).padStart(2, '0') + ':' + mins12 + ' ' + mer;
  }
  var m24 = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (m24) {
    var h24 = parseInt(m24[1], 10);
    var mins24 = m24[2];
    if (h24 < 0 || h24 > 23 || parseInt(mins24, 10) > 59) return '';
    var suffix = h24 >= 12 ? 'PM' : 'AM';
    var dispH = h24 % 12;
    if (dispH === 0) dispH = 12;
    return String(dispH).padStart(2, '0') + ':' + mins24 + ' ' + suffix;
  }
  return '';
}

/**
 * @private
 */
function getSafeActiveUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}

/* ============================================================================
 * HOD AUTHENTICATION, SESSION TOKENS & STRICT PER-HOD SCOPING
 * Ensures every HOD only views and modifies their own departmental records.
 * ========================================================================== */

/**
 * Reads per-HOD PIN / Authorized_Email credentials dynamically by header name.
 * Never exposed to client JS.
 * @private
 */
function readHodCredentialsDirect_(ss) {
  // Also read live HOD_PINs right beside HOD_Name in HOD_Department_Map so direct edits take effect immediately
  var pinFromMapByHod = {};
  var hodMapSheet = ss.getSheetByName(SHEET_NAMES.HOD_MAP);
  if (hodMapSheet && hodMapSheet.getLastRow() > 1) {
    var mVals = hodMapSheet.getDataRange().getValues();
    var mHeaders = mVals[0].map(normalizeSpaces_);
    var mIdx = {};
    for (var mh = 0; mh < mHeaders.length; mh++) {
      if (mHeaders[mh]) mIdx[mHeaders[mh]] = mh;
    }
    var mPinCol = mIdx.HOD_PINs !== undefined ? mIdx.HOD_PINs : (mIdx.HOD_PIN !== undefined ? mIdx.HOD_PIN : -1);
    if (mPinCol >= 0) {
      var mHodCol = mIdx.HOD_Name !== undefined ? mIdx.HOD_Name : 2;
      for (var mr = 1; mr < mVals.length; mr++) {
        var mHod = normalizeSpaces_(mVals[mr][mHodCol]);
        var mPin = String(mVals[mr][mPinCol] === null || mVals[mr][mPinCol] === undefined ? '' : mVals[mr][mPinCol]).replace(/^'/, '').trim();
        if (mHod && mPin && !pinFromMapByHod[mHod.toLowerCase()]) {
          pinFromMapByHod[mHod.toLowerCase()] = mPin;
        }
      }
    }
  }

  var sheet = ensureHodCredentialsSheet_(ss);
  var list = [];
  if (!sheet || sheet.getLastRow() <= 1) return list;

  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function(h) { return normalizeSpaces_(h); });
  var idx = {};
  for (var h = 0; h < headers.length; h++) {
    if (headers[h]) idx[headers[h]] = h;
  }

  var hodIdx = idx.HOD_Name !== undefined ? idx.HOD_Name : 1;
  var pinIdx = idx.Access_PIN !== undefined ? idx.Access_PIN : 4;
  var emailIdx = idx.Authorized_Email !== undefined ? idx.Authorized_Email : 5;
  var activeIdx = idx.Is_Active !== undefined ? idx.Is_Active : 7;

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var hodName = normalizeSpaces_(row[hodIdx]);
    if (!hodName) continue;
    var activeVal = String(row[activeIdx] === undefined || row[activeIdx] === '' ? 'TRUE' : row[activeIdx]).trim().toUpperCase();
    var credPin = String(row[pinIdx] === null || row[pinIdx] === undefined ? '' : row[pinIdx]).replace(/^'/, '').trim();
    var livePin = pinFromMapByHod[hodName.toLowerCase()] || credPin;
    list.push({
      rowIndex: r + 1,
      hodName: hodName,
      accessPin: livePin,
      authorizedEmail: normalizeSpaces_(row[emailIdx]).toLowerCase(),
      isActive: activeVal !== 'FALSE' && activeVal !== 'NO' && activeVal !== '0'
    });
  }
  return list;
}

/** @private */
function generateHodSessionToken_() {
  return 'HOD-' + new Date().getTime().toString(36) + '-' + Math.floor(1e6 + Math.random() * 9e8).toString(36);
}

/** @private */
function createHodSession_(hodName, email) {
  var token = generateHodSessionToken_();
  var payload = JSON.stringify({
    hodName: hodName,
    email: email || '',
    issuedAt: new Date().getTime()
  });
  try {
    CacheService.getScriptCache().put(HOD_SESSION_PREFIX + token, payload, HOD_SESSION_TTL_SECONDS);
  } catch (err) {
    Logger.log('Session cache write warning: ' + err.message);
  }
  return token;
}

/**
 * Validates either an issued session token or a matching Authorized_Email from Google Session.
 * @private
 */
function verifyHodSession_(ss, expectedHodName, sessionToken, optHodMappings) {
  var targetHod = normalizeSpaces_(expectedHodName).toLowerCase();
  var cleanToken = normalizeSpaces_(sessionToken);

  if (cleanToken) {
    try {
      var raw = CacheService.getScriptCache().get(HOD_SESSION_PREFIX + cleanToken);
      if (raw) {
        var parsed = JSON.parse(raw);
        var tokHod = normalizeSpaces_(parsed.hodName);
        if (tokHod && (!targetHod || tokHod.toLowerCase() === targetHod)) {
          return { ok: true, hodName: tokHod, token: cleanToken, method: 'TOKEN' };
        }
      }
    } catch (e) {
      Logger.log('Session token verify error: ' + e.message);
    }
  }

  // Automatic Google-account verification when Authorized_Email matches HOD_Credentials
  var activeEmail = getSafeActiveUserEmail_().toLowerCase();
  if (activeEmail) {
    var creds = readHodCredentialsDirect_(ss);
    for (var i = 0; i < creds.length; i++) {
      if (!creds[i].isActive || !creds[i].authorizedEmail) continue;
      if (creds[i].authorizedEmail === activeEmail) {
        if (!targetHod || creds[i].hodName.toLowerCase() === targetHod) {
          var issuedToken = cleanToken || createHodSession_(creds[i].hodName, activeEmail);
          return { ok: true, hodName: creds[i].hodName, token: issuedToken, method: 'EMAIL' };
        }
      }
    }
  }

  return { ok: false, hodName: '', token: '' };
}

/** @private */
function recordHodLastLogin_(ss, rowIndex) {
  try {
    if (!rowIndex || rowIndex < 2) return;
    var sheet = ss.getSheetByName(SHEET_NAMES.HOD_CREDENTIALS);
    if (!sheet) return;
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    sheet.getRange(rowIndex, 7).setValue(Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss'));
  } catch (e) {
    Logger.log('recordHodLastLogin_ warning: ' + e.message);
  }
}

/**
 * Keeps only strength/draft map entries belonging to departments headed by hodName.
 * @private
 */
function filterStrengthMapByHod_(strengthMap, hodName, hodMappings) {
  var hTarget = normalizeSpaces_(hodName).toLowerCase();
  var allowedDepts = {};
  for (var i = 0; i < (hodMappings || []).length; i++) {
    if (hodMappings[i].hodName.toLowerCase() === hTarget) {
      allowedDepts[hodMappings[i].department.toLowerCase()] = true;
    }
  }
  var out = {};
  var keys = Object.keys(strengthMap || {});
  for (var k = 0; k < keys.length; k++) {
    var rec = strengthMap[keys[k]];
    var deptKey = normalizeSpaces_(rec && rec.department).toLowerCase();
    if (deptKey && allowedDepts[deptKey]) {
      out[keys[k]] = rec;
    }
  }
  return out;
}

/** @private */
function buildHodScopedBundle_(ss, masterData, hodName, defaultYear) {
  var strengthState = readDepartmentStrengthState_(ss, defaultYear);
  return {
    departmentStrengths: filterStrengthMapByHod_(sanitizeStrengthMapForClient_(strengthState.effectiveByKey), hodName, masterData.hodMappings),
    departmentDrafts: filterStrengthMapByHod_(sanitizeDraftMapForClient_(strengthState.draftByKey), hodName, masterData.hodMappings),
    departmentTracking: buildDepartmentTrackingList_(ss, masterData, strengthState, defaultYear, hodName),
    recentSubmissions: readRecentSubmissions_(ss, hodName, '', 500)
  };
}

/* ============================================================================
 * PDF REPORT & EXCEL (.XLSX) EXPORT ENDPOINTS
 * ========================================================================== */

/**
 * Generates a downloadable PDF report for a committed submission ID.
 *
 * @param {string} submissionId
 */
function exportSubmissionPdf(submissionId, sessionToken) {
  try {
    var ss = getWorkbook_();
    var sub = findSubmissionById_(ss, submissionId);
    if (!sub) {
      return {
        ok: false,
        messageEn: 'Submission record not found: ' + submissionId,
        messageMr: 'नोंद आढळली नाही: ' + submissionId
      };
    }
    var auth = verifyHodSession_(ss, sub.hodName, sessionToken);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN to download individual reports.',
        'वैयक्तिक अहवाल डाउनलोड करण्यासाठी कृपया विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var html = buildSubmissionReportHtml_(sub);
    var pdfBlob = HtmlService.createHtmlOutput(html)
      .getAs('application/pdf')
      .setName('SP_College_Work_Report_' + sub.submissionId + '.pdf');

    return {
      ok: true,
      fileName: pdfBlob.getName(),
      mimeType: 'application/pdf',
      base64Data: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    Logger.log('exportSubmissionPdf error: ' + err.stack);
    return {
      ok: false,
      messageEn: 'Failed to generate PDF report: ' + err.message,
      messageMr: 'पीडीएफ अहवाल तयार करताना त्रुटी आली: ' + err.message
    };
  }
}

/**
 * Generates a 2-sheet Excel (.xlsx) workbook for a single committed submission.
 *
 * @param {string} submissionId
 * @param {string} sessionToken
 */
function exportSubmissionExcel(submissionId, sessionToken) {
  try {
    var ss = getWorkbook_();
    var sub = findSubmissionById_(ss, submissionId);
    if (!sub) {
      return {
        ok: false,
        messageEn: 'Submission record not found: ' + submissionId,
        messageMr: 'नोंद आढळली नाही: ' + submissionId
      };
    }
    var auth = verifyHodSession_(ss, sub.hodName, sessionToken);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN to download Excel reports.',
        'एक्सेल अहवाल डाउनलोड करण्यासाठी कृपया विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var summaryRows = [
      ['Sir Parashurambhau College, Pune (Empowered Autonomous) - Work Distribution Report', ''],
      ['Submission ID', sub.submissionId],
      ['Timestamp', sub.timestamp],
      ['Work Period', sub.workPeriod],
      ['HOD / Authority Name', sub.hodName],
      ['HOD Role', sub.hodRole],
      ['Department', sub.department],
      ['Employee Record ID', sub.employeeRecordId],
      ['Employee Name', sub.employeeName],
      ['Biometric Number', sub.biometricNo],
      ['Designation', sub.rawDesignation],
      ['Work Category', sub.workCategory],
      ['In Time', sub.inTime || '-'],
      ['Out Time', sub.outTime || '-'],
      ['Regular / Weekly Hours Total', sub.regularHoursTotal],
      ['Sessional / Annual Hours Total', sub.sessionalHoursTotal],
      ['Total Working Hours', sub.totalWorkingHours],
      ['Remarks', sub.remarks || '-'],
      ['Language Used', sub.languageUsed],
      ['Submitted By', sub.submittedByUser],
      ['Status', sub.status]
    ];

    var detailRows = [
      ['Sr. No', 'Activity ID', 'Section Type', 'Activity (English)', 'Activity (Marathi)', 'Assigned Hours']
    ];
    for (var i = 0; i < sub.breakdown.length; i++) {
      var item = sub.breakdown[i];
      detailRows.push([
        i + 1,
        item.activityId,
        item.sectionType,
        item.activityEn,
        item.activityMr,
        Number(item.hours || 0)
      ]);
    }
    detailRows.push(['', '', '', 'TOTAL WORKING HOURS', 'एकूण कामाचे तास', sub.totalWorkingHours]);

    var xlsxBlob = buildXlsxBlob_(
      [
        { name: 'Submission_Summary', rows: summaryRows, colWidths: [34, 48] },
        { name: 'Activity_Hours', rows: detailRows, colWidths: [8, 14, 14, 46, 48, 16] }
      ],
      'SP_College_Work_Report_' + sub.submissionId + '.xlsx'
    );

    return {
      ok: true,
      fileName: xlsxBlob.getName(),
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      base64Data: Utilities.base64Encode(xlsxBlob.getBytes())
    };
  } catch (err) {
    Logger.log('exportSubmissionExcel error: ' + err.stack);
    return {
      ok: false,
      messageEn: 'Failed to generate Excel file: ' + err.message,
      messageMr: 'एक्सेल फाइल तयार करताना त्रुटी आली: ' + err.message
    };
  }
}

/**
 * Generates a multi-page Department PDF Report for the selected HOD:
 *  - Page 1: Summary table of all saved employee submissions for that HOD's department(s)
 *  - Page 2..N+1: One dedicated single-page report per employee submission
 *
 * @param {string} hodName
 * @param {string} departmentFilter Optional department filter
 */
function exportHodDepartmentPdf(hodName, departmentFilter, academicYear, sessionToken) {
  try {
    var cleanHod = normalizeSpaces_(hodName);
    if (!cleanHod) {
      return {
        ok: false,
        messageEn: 'Please select an HOD first to generate the Department PDF report.',
        messageMr: 'विभाग पीडीएफ अहवाल तयार करण्यासाठी कृपया प्रथम विभागप्रमुख निवडा.'
      };
    }

    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);
    var auth = verifyHodSession_(ss, cleanHod, sessionToken);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN before downloading the Official Department PDF.',
        'अधिकृत विभाग पीडीएफ डाउनलोड करण्यापूर्वी कृपया विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var config = readConfigMapDirect_(ss);
    var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var targetYear = normalizeSpaces_(academicYear) || defaultYear;
    var deptSummaries = collectHodFinalStrengthSummaries_(ss, auth.hodName, departmentFilter || '', targetYear, defaultYear, false);
    if (deptSummaries.length === 0) {
      return buildValidationError_(
        'NOT_FINALIZED',
        'Departmental PDF is available once Step 2 (Student Strength & Staffing) is saved for this department.',
        'या विभागाची टप्पा २ (विद्यार्थी संख्या व कर्मचारी) माहिती जतन केल्यानंतर विभाग पीडीएफ उपलब्ध होईल.'
      );
    }

    var lockedDeptMap = {};
    for (var d = 0; d < deptSummaries.length; d++) {
      lockedDeptMap[deptSummaries[d].department.toLowerCase()] = true;
    }
    var submissions = readRecentSubmissions_(ss, auth.hodName, departmentFilter || '', 500).filter(function(sub) {
      return Boolean(sub.department && lockedDeptMap[sub.department.toLowerCase()]);
    });

    // Order chronologically (oldest to newest) for official department report pages
    var ordered = submissions.slice().reverse();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var generatedOn = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss');
    var stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd_HHmm');
    var safeHodSlug = auth.hodName.replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 32);

    var html = buildHodDepartmentPdfHtml_(auth.hodName, departmentFilter || '', ordered, deptSummaries, targetYear, generatedOn);
    var pdfBlob = HtmlService.createHtmlOutput(html)
      .getAs('application/pdf')
      .setName('SP_College_Dept_Report_' + safeHodSlug + '_' + stamp + '.pdf');

    return {
      ok: true,
      fileName: pdfBlob.getName(),
      mimeType: 'application/pdf',
      base64Data: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    Logger.log('exportHodDepartmentPdf error: ' + err.stack);
    return {
      ok: false,
      messageEn: 'Failed to generate Department PDF report: ' + err.message,
      messageMr: 'विभाग पीडीएफ अहवाल तयार करताना त्रुटी आली: ' + err.message
    };
  }
}

/**
 * Exports all committed submissions strictly for the authenticated HOD (and optional department)
 * as a multi-sheet .xlsx workbook.
 *
 * @param {string} hodName
 * @param {string} departmentFilter Optional department filter
 * @param {string} sessionToken
 */
function exportAllCommittedExcel(hodName, departmentFilter, sessionToken) {
  try {
    var cleanHod = normalizeSpaces_(hodName);
    if (!cleanHod) {
      return {
        ok: false,
        messageEn: 'Please select an HOD first to export your department Excel file.',
        messageMr: 'तुमच्या विभागाची एक्सेल फाइल काढण्यासाठी कृपया प्रथम विभागप्रमुख निवडा.'
      };
    }

    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);
    var auth = verifyHodSession_(ss, cleanHod, sessionToken);
    if (!auth.ok) {
      return buildValidationError_(
        'AUTH_REQUIRED',
        'Please sign in with your HOD Access PIN before exporting Excel files.',
        'एक्सेल फाइल काढण्यापूर्वी कृपया विभागप्रमुख पिनने लॉगिन करा.'
      );
    }

    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var hodTarget = auth.hodName.toLowerCase();
    var deptTarget = normalizeSpaces_(departmentFilter).toLowerCase();

    var subSheet = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
    var subValues = subSheet && subSheet.getLastRow() > 0 ? subSheet.getDataRange().getValues() : [];
    var filteredSubs = [];
    var allowedIds = {};

    if (subValues.length > 0) {
      filteredSubs.push(subValues[0]);
      for (var i = 1; i < subValues.length; i++) {
        var row = subValues[i].slice();
        var status = normalizeSpaces_(row[19]).toUpperCase();
        if (status === 'VOID' || status === 'CANCELLED') continue;
        var rowHod = normalizeSpaces_(row[3]).toLowerCase();
        if (rowHod !== hodTarget) continue;
        var dept = normalizeSpaces_(row[5]);
        if (deptTarget && dept.toLowerCase() !== deptTarget) continue;
        if (row[1] instanceof Date) {
          row[1] = Utilities.formatDate(row[1], tz, 'dd/MM/yyyy HH:mm:ss');
        }
        filteredSubs.push(row);
        allowedIds[normalizeSpaces_(row[0])] = true;
      }
    }

    var detSheet = ss.getSheetByName(SHEET_NAMES.SUBMISSION_DETAILS);
    var detValues = detSheet && detSheet.getLastRow() > 0 ? detSheet.getDataRange().getValues() : [];
    var filteredDetails = [];

    if (detValues.length > 0) {
      filteredDetails.push(detValues[0]);
      for (var j = 1; j < detValues.length; j++) {
        var dRow = detValues[j].slice();
        var subId = normalizeSpaces_(dRow[1]);
        if (!allowedIds[subId]) continue;
        if (dRow[2] instanceof Date) {
          dRow[2] = Utilities.formatDate(dRow[2], tz, 'dd/MM/yyyy HH:mm:ss');
        }
        filteredDetails.push(dRow);
      }
    }

    var config = readConfigMapDirect_(ss);
    var defaultYear = normalizeSpaces_(config.DEFAULT_ACADEMIC_YEAR) || '2026-27';
    var deptSummaries = collectHodFinalStrengthSummaries_(ss, auth.hodName, departmentFilter || '', defaultYear, defaultYear, false);
    var strengthSheetRows = [[
      'Dept_Code', 'Department', 'Academic_Year', 'Lock_Status',
      'XI_Grant', 'XI_NonGrant', 'XI_Total',
      'XII_Grant', 'XII_NonGrant', 'XII_Total', 'Junior_Total',
      'FY_Grant', 'FY_NonGrant', 'FY_Total',
      'SY_Grant', 'SY_NonGrant', 'SY_Total', 'TY_Grant', 'TY_NonGrant', 'TY_Total',
      'PG1_Grant', 'PG1_NonGrant', 'PG1_Total', 'PG2_Grant', 'PG2_NonGrant', 'PG2_Total', 'Senior_Total',
      'Total_Grant', 'Total_NonGrant', 'Grand_Total', 'Total_Practical_Batches',
      'Staff_Available', 'Additional_Staff', 'Total_Staff_Planned',
      'Senior_Only_Ratio', 'Junior_Plus_Senior_Ratio'
    ]];
    for (var sIdx = 0; sIdx < deptSummaries.length; sIdx++) {
      var sr = deptSummaries[sIdx];
      var ct = sr.classTotals || {};
      strengthSheetRows.push([
        sr.deptCode || getDepartmentCode_(sr.department, ''),
        sr.department,
        sr.academicYear || defaultYear,
        sr.isLocked ? 'LOCKED' : 'OPEN',
        ct.XI ? ct.XI.grant : 0, ct.XI ? ct.XI.nonGrant : 0, ct.XI ? ct.XI.total : 0,
        ct.XII ? ct.XII.grant : 0, ct.XII ? ct.XII.nonGrant : 0, ct.XII ? ct.XII.total : 0, sr.juniorTotal || 0,
        ct.FY ? ct.FY.grant : 0, ct.FY ? ct.FY.nonGrant : 0, ct.FY ? ct.FY.total : 0,
        ct.SY ? ct.SY.grant : 0, ct.SY ? ct.SY.nonGrant : 0, ct.SY ? ct.SY.total : 0,
        ct.TY ? ct.TY.grant : 0, ct.TY ? ct.TY.nonGrant : 0, ct.TY ? ct.TY.total : 0,
        ct.PG1 ? ct.PG1.grant : 0, ct.PG1 ? ct.PG1.nonGrant : 0, ct.PG1 ? ct.PG1.total : 0,
        ct.PG2 ? ct.PG2.grant : 0, ct.PG2 ? ct.PG2.nonGrant : 0, ct.PG2 ? ct.PG2.total : 0, sr.seniorTotal || 0,
        sr.totalStudentsGrant || 0, sr.totalStudentsNonGrant || 0, sr.totalStudents || 0, sr.totalPracticalBatches || 0,
        sr.staffAvailable || 0, sr.additionalStaffRequired || 0, sr.totalStaffPlanned || 0,
        sr.seniorOnlyRatio || 'N/A', sr.staffStudentRatio || 'N/A'
      ]);
    }

    if (filteredSubs.length <= 1 && strengthSheetRows.length <= 1) {
      return {
        ok: false,
        messageEn: 'No committed submissions found for ' + auth.hodName + '.',
        messageMr: auth.hodName + ' यांच्यासाठी कोणतीही जतन केलेली नोंद आढळली नाही.'
      };
    }

    var stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd_HHmm');
    var safeHodSlug = auth.hodName.replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 32);
    var fileName = 'SP_College_' + safeHodSlug + '_' + stamp + '.xlsx';
    var xlsxBlob = buildXlsxBlob_(
      [
        { name: 'Work_Submissions', rows: filteredSubs, colWidths: [24, 20, 24, 26, 24, 24, 16, 28, 16, 18, 18, 16, 16, 16, 48, 36, 28, 12, 26, 12, 14, 14] },
        { name: 'Activity_Details', rows: filteredDetails, colWidths: [26, 24, 20, 24, 26, 24, 28, 16, 18, 18, 14, 14, 42, 42, 12, 14, 14] },
        { name: 'Department_Strength', rows: strengthSheetRows, colWidths: [10, 24, 12, 12, 10, 11, 10, 10, 11, 10, 12, 10, 11, 10, 10, 11, 10, 10, 11, 10, 10, 11, 10, 10, 11, 10, 12, 12, 14, 12, 16, 14, 14, 16, 16, 18] }
      ],
      fileName
    );

    return {
      ok: true,
      fileName: xlsxBlob.getName(),
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      base64Data: Utilities.base64Encode(xlsxBlob.getBytes())
    };
  } catch (err) {
    Logger.log('exportAllCommittedExcel error: ' + err.stack);
    return {
      ok: false,
      messageEn: 'Failed to export Excel workbook: ' + err.message,
      messageMr: 'एक्सेल वर्कबुक तयार करताना त्रुटी आली: ' + err.message
    };
  }
}

/**
 * Looks up a saved submission by Submission_ID from Work_Submissions.
 * @private
 */
function findSubmissionById_(ss, submissionId) {
  var sheet = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
  if (!sheet || sheet.getLastRow() <= 1) return null;

  var target = normalizeSpaces_(submissionId);
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var values = sheet.getDataRange().getValues();

  for (var i = values.length - 1; i >= 1; i--) {
    var row = values[i];
    if (normalizeSpaces_(row[0]) !== target) continue;

    var ts = row[1];
    var tsText = ts instanceof Date
      ? Utilities.formatDate(ts, tz, 'dd/MM/yyyy HH:mm:ss')
      : String(ts || '');

    var breakdown = [];
    try {
      breakdown = JSON.parse(String(row[15] || '[]'));
    } catch (e) {
      breakdown = [];
    }

    return {
      submissionId: normalizeSpaces_(row[0]),
      timestamp: tsText,
      workPeriod: normalizeSpaces_(row[2]),
      hodName: normalizeSpaces_(row[3]),
      hodRole: normalizeSpaces_(row[4]),
      department: normalizeSpaces_(row[5]),
      employeeRecordId: normalizeSpaces_(row[6]),
      employeeName: normalizeSpaces_(row[7]),
      biometricNo: normalizeSpaces_(row[8]),
      rawDesignation: normalizeSpaces_(row[9]),
      workCategory: normalizeSpaces_(row[10]),
      regularHoursTotal: Number(row[11] || 0),
      sessionalHoursTotal: Number(row[12] || 0),
      totalWorkingHours: Number(row[13] || 0),
      remarks: normalizeSpaces_(row[16]),
      languageUsed: normalizeSpaces_(row[17]),
      submittedByUser: normalizeSpaces_(row[18]),
      status: normalizeSpaces_(row[19]) || 'SUBMITTED',
      inTime: normalizeSpaces_(row[20]),
      outTime: normalizeSpaces_(row[21]),
      breakdown: breakdown
    };
  }
  return null;
}

/**
 * Returns HTML <link> tags loading Noto Sans Devanagari so Marathi Unicode renders cleanly
 * without glyph mashup in browser printouts and Google Apps Script PDF exports.
 * @private
 */
function getReportPdfHeadLinks_() {
  return (
    '<link rel="preconnect" href="https://fonts.googleapis.com"/>' +
    '<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin/>' +
    '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+Devanagari:wght@400;600;700&display=swap"/>'
  );
}

/**
 * Shared PDF stylesheet for single-employee and multi-page department PDF reports.
 * Configures Devanagari font fallbacks, generous line-height, and clean non-overlapping Devanagari text.
 * @private
 */
function getReportPdfCss_() {
  return (
    '@page{size:A4 portrait;margin:9mm 11mm;}' +
    'body{font-family:"Noto Sans Devanagari","Lohit Devanagari","Nirmala UI","Mangal","FreeSans",Arial,Helvetica,sans-serif;color:#1f2937;font-size:9.5px;line-height:1.34;margin:0;padding:0;-webkit-font-smoothing:antialiased;text-rendering:geometricPrecision;}' +
    '.mr-line{display:block;margin-top:2px;font-family:"Noto Sans Devanagari","Lohit Devanagari","Nirmala UI","Mangal","FreeSans",Arial,Helvetica,sans-serif;font-weight:400;font-size:9.3px;line-height:1.48;letter-spacing:0;color:#374151;}' +
    '.page-break{page-break-before:always;break-before:page;}' +
    '.single-page{page-break-inside:avoid;break-inside:avoid;}' +
    '.hdr{border-bottom:2.5px solid #7A1C24;padding-bottom:5px;margin-bottom:7px;}' +
    '.hdr h1{margin:1px 0;font-size:13.2px;color:#581118;}' +
    '.hdr p{margin:1px 0;font-size:9.3px;color:#4b5563;}' +
    '.meta{width:100%;border-collapse:collapse;margin-bottom:7px;}' +
    '.meta td{border:1px solid #d1d5db;padding:3.2px 6px;vertical-align:top;font-size:9.1px;line-height:1.32;}' +
    '.meta td.lbl{background:#f9ebec;font-weight:bold;width:21%;color:#581118;}' +
    '.tbl{width:100%;border-collapse:collapse;margin-bottom:7px;}' +
    '.tbl tr{page-break-inside:avoid;break-inside:avoid;}' +
    '.tbl th{background:#7A1C24;color:#fff;padding:4px 5.5px;text-align:left;border:1px solid #7A1C24;font-size:9px;line-height:1.25;}' +
    '.tbl td{border:1px solid #d1d5db;padding:3.2px 5.5px;vertical-align:top;font-size:9px;line-height:1.3;}' +
    '.tbl tr.subtot td{background:#f3f4f6;font-weight:600;color:#1f2937;}' +
    '.tbl tfoot td{background:#f9ebec;font-weight:bold;color:#581118;}' +
    '.totals{background:#f8fafc;border:1.5px solid #7A1C24;padding:6px 9px;margin-bottom:7px;font-size:9.4px;line-height:1.36;}' +
    '.stat-grid{width:100%;border-collapse:collapse;margin-bottom:7px;}' +
    '.stat-grid td{width:50%;vertical-align:top;padding:0;}' +
    '.stat-box{border:1px solid #d1d5db;background:#f8fafc;padding:5px 7px;font-size:8.9px;line-height:1.36;}' +
    '.stat-box h4{margin:0 0 4px;font-size:9.4px;color:#581118;border-bottom:1px solid #e5e7eb;padding-bottom:2px;}' +
    '.sigs{width:100%;margin-top:8px;border-collapse:collapse;page-break-inside:avoid;break-inside:avoid;}' +
    '.sigs td{width:50%;padding-top:18px;text-align:center;font-size:9.3px;}' +
    '.sig-line{border-top:1px solid #374151;width:72%;margin:0 auto 3px;}' +
    '.meta tr.emp-hl td{background:#fff4c2;font-weight:bold;font-size:11.2px;color:#111827;border-color:#d97706;}' +
    '.meta tr.emp-hl td.lbl{background:#fde68a;color:#581118;}' +
    '.meta tr.emp-hl td.emp-name{font-size:12.6px;color:#581118;}' +
    '.tbl td.emp-cell{background:#fff4c2;font-size:10.2px;}' +
    '.tbl td.emp-cell strong{font-size:10.6px;color:#111827;}' +
    '.ratio-tbl{width:100%;border-collapse:collapse;margin-bottom:7px;border:2px solid #d97706;}' +
    '.ratio-tbl caption{caption-side:top;text-align:left;font-weight:bold;color:#581118;font-size:9.8px;padding:0 0 3px;}' +
    '.ratio-tbl th{background:#b45309;color:#fff;padding:4px 5.5px;border:1px solid #b45309;font-size:9px;text-align:right;}' +
    '.ratio-tbl th:first-child{text-align:left;}' +
    '.ratio-tbl td{border:1px solid #f0c674;background:#fffbeb;padding:4px 5.5px;font-size:9.6px;text-align:right;}' +
    '.ratio-tbl td:first-child{text-align:left;font-weight:bold;color:#1f2937;}' +
    '.ratio-tbl td.ratio{font-weight:bold;font-size:11px;color:#581118;background:#fde68a;}'
  );
}

/**
 * Builds the inner HTML for a single employee's one-page PDF report.
 * @private
 */
function buildSingleEmployeeReportBodyHtml_(sub) {
  var rowsHtml = '';
  for (var i = 0; i < sub.breakdown.length; i++) {
    var item = sub.breakdown[i];
    rowsHtml +=
      '<tr>' +
      '<td style="text-align:center;">' + (i + 1) + '</td>' +
      '<td>' + escapeHtml_(item.sectionType) + '</td>' +
      '<td><strong>' + escapeHtml_(item.activityEn) + '</strong>' +
      '<span class="mr-line">' + escapeHtml_(item.activityMr) + '</span></td>' +
      '<td style="text-align:right;font-weight:bold;white-space:nowrap;">' + Number(item.hours || 0).toFixed(2) + '</td>' +
      '</tr>';
  }

  return (
    '<div class="single-page">' +
    '<div class="hdr">' +
    '<p style="color:#93242e;font-weight:bold;">Shikshana Prasaraka Mandali\'s</p>' +
    '<h1>Sir Parashurambhau College, Pune (Empowered Autonomous)</h1>' +
    '<p>Official Non-Teaching Employee Work Distribution Report — Individual Sheet</p>' +
    '</div>' +
    '<table class="meta">' +
    '<tr><td class="lbl">Submission ID</td><td>' + escapeHtml_(sub.submissionId) + '</td><td class="lbl">Timestamp</td><td>' + escapeHtml_(sub.timestamp) + '</td></tr>' +
    '<tr><td class="lbl">HOD / Authority</td><td>' + escapeHtml_(sub.hodName) + '</td><td class="lbl">Department</td><td>' + escapeHtml_(sub.department) + '</td></tr>' +
    '<tr class="emp-hl"><td class="lbl">Employee Name</td><td class="emp-name">' + escapeHtml_(sub.employeeName) + '</td><td class="lbl">Biometric No</td><td>' + escapeHtml_(sub.biometricNo) + '</td></tr>' +
    '<tr class="emp-hl"><td class="lbl">Designation</td><td>' + escapeHtml_(sub.rawDesignation) + '</td><td class="lbl">Work Category</td><td>' + escapeHtml_(sub.workCategory) + '</td></tr>' +
    '<tr><td class="lbl">In Time</td><td>' + escapeHtml_(sub.inTime || '-') + '</td><td class="lbl">Out Time</td><td>' + escapeHtml_(sub.outTime || '-') + '</td></tr>' +
    '</table>' +
    '<table class="tbl"><thead><tr><th style="width:6%;">#</th><th style="width:14%;">Section</th><th>Work Activity</th><th style="width:14%;text-align:right;">Hours</th></tr></thead><tbody>' +
    rowsHtml +
    '</tbody></table>' +
    '<div class="totals">' +
    '<strong>Weekly Subtotal:</strong> ' + Number(sub.regularHoursTotal).toFixed(2) + ' hrs &nbsp;|&nbsp; ' +
    '<strong>Sessional Subtotal:</strong> ' + Number(sub.sessionalHoursTotal).toFixed(2) + ' hrs &nbsp;|&nbsp; ' +
    '<strong style="color:#581118;font-size:12px;">Total Working Hours: ' + Number(sub.totalWorkingHours).toFixed(2) + ' hrs</strong>' +
    (sub.remarks ? '<br/><span style="display:inline-block;margin-top:5px;"><strong>Remarks:</strong> ' + escapeHtml_(sub.remarks) + '</span>' : '') +
    '</div>' +
    '<table class="sigs"><tr>' +
    '<td><div class="sig-line"></div>Employee Signature<br/>(' + escapeHtml_(sub.employeeName) + ')</td>' +
    '<td><div class="sig-line"></div>HOD / Authority Signature<br/>(' + escapeHtml_(sub.hodName) + ')</td>' +
    '</tr></table>' +
    '</div>'
  );
}

/**
 * Builds institutional HTML for a single submission PDF report.
 * @private
 */
function buildSubmissionReportHtml_(sub) {
  return (
    '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    getReportPdfHeadLinks_() +
    '<style>' +
    getReportPdfCss_() +
    '</style></head><body>' +
    buildSingleEmployeeReportBodyHtml_(sub) +
    '</body></html>'
  );
}

/**
 * Builds multi-page institutional HTML for an HOD's Official Final Department PDF report:
 *  - Page 1: Consolidated Summary (Student Strength XI..PG2, Junior/Senior subtotals, Batches,
 *    Consolidated Non-Teaching Staff, Statistical Data & Dual Student:Staff Ratios, Employee Summary)
 *    signed ONLY by the Department / HOD.
 *  - Pages 2..N+1: Individual single-page report for each non-teaching employee.
 * @private
 */
/**
 * Highlighted Student : Staff ratio table for the Department PDF:
 * Junior College only, Senior College only, and Jr + Sr combined — now and with additional staff.
 * @private
 */
function buildRatioTableHtml_(rec) {
  var staffNow = Number(rec.staffAvailable || 0);
  var staffPlanned = Number(rec.totalStaffPlanned || 0) || (staffNow + Number(rec.additionalStaffRequired || 0));
  var juniorTotal = Number(rec.juniorTotal || 0);
  var rows = [
    ['Junior College Only (XI–XII)', juniorTotal,
      formatStaffStudentRatio_(juniorTotal, staffNow), formatStaffStudentRatio_(juniorTotal, staffPlanned)],
    ['Senior College Only (FY–PG II)', Number(rec.seniorTotal || 0),
      rec.seniorOnlyRatio || 'N/A', rec.seniorOnlyRatioAfter || 'N/A'],
    ['Jr + Sr Combined (XI–PG II)', Number(rec.totalStudents || 0),
      rec.staffStudentRatio || 'N/A', rec.ratioAfterAdditional || 'N/A']
  ];
  var body = '';
  for (var i = 0; i < rows.length; i++) {
    body +=
      '<tr><td>' + rows[i][0] + '</td>' +
      '<td>' + rows[i][1] + '</td>' +
      '<td>' + staffNow + '</td>' +
      '<td class="ratio">' + escapeHtml_(rows[i][2]) + '</td>' +
      '<td>' + staffPlanned + '</td>' +
      '<td class="ratio">' + escapeHtml_(rows[i][3]) + '</td></tr>';
  }
  return (
    '<table class="ratio-tbl">' +
    '<caption>Student : Staff Ratios (Staff : Students)</caption>' +
    '<thead><tr><th>Level</th><th>Students</th><th>Staff Available</th><th>Ratio (Now)</th>' +
    '<th>Staff incl. Additional</th><th>Ratio (With Additional)</th></tr></thead>' +
    '<tbody>' + body + '</tbody></table>'
  );
}

function buildHodDepartmentPdfHtml_(hodName, departmentFilter, submissions, deptSummaries, academicYear, generatedOn) {
  var totalWeekly = 0;
  var totalSessional = 0;
  var totalGrand = 0;
  var deptSet = {};
  var summaryRowsHtml = '';

  for (var i = 0; i < submissions.length; i++) {
    var s = submissions[i];
    totalWeekly = roundHours_(totalWeekly + Number(s.regularHoursTotal || 0));
    totalSessional = roundHours_(totalSessional + Number(s.sessionalHoursTotal || 0));
    totalGrand = roundHours_(totalGrand + Number(s.totalWorkingHours || 0));
    if (s.department) deptSet[s.department] = true;

    summaryRowsHtml +=
      '<tr>' +
      '<td style="text-align:center;">' + (i + 1) + '</td>' +
      '<td>' + escapeHtml_(s.submissionId) + '</td>' +
      '<td>' + escapeHtml_(s.department) + '</td>' +
      '<td class="emp-cell"><strong>' + escapeHtml_(s.employeeName) + '</strong><br/><span>Bio: ' + escapeHtml_(s.biometricNo) + '</span></td>' +
      '<td class="emp-cell"><strong>' + escapeHtml_(s.rawDesignation) + '</strong></td>' +
      '<td>' + escapeHtml_((s.inTime || '-') + ' / ' + (s.outTime || '-')) + '</td>' +
      '<td style="text-align:right;">' + Number(s.regularHoursTotal || 0).toFixed(2) + '</td>' +
      '<td style="text-align:right;">' + Number(s.sessionalHoursTotal || 0).toFixed(2) + '</td>' +
      '<td style="text-align:right;font-weight:bold;">' + Number(s.totalWorkingHours || 0).toFixed(2) + '</td>' +
      '</tr>';
  }
  if (!submissions.length) {
    summaryRowsHtml =
      '<tr><td colspan="9" style="text-align:center;color:#6b7280;padding:6px;">No employee work distribution entries applicable (0 non-teaching staff entries).</td></tr>';
  }

  var strengthBlocksHtml = '';
  var summaries = deptSummaries || [];
  var lockStampDisplay = '';
  var allLocked = summaries.length > 0;
  for (var d = 0; d < summaries.length; d++) {
    var rec = summaries[d];
    if (rec.department) deptSet[rec.department] = true;
    if (rec.lockedTimestamp) lockStampDisplay = rec.lockedTimestamp;
    if (!rec.isLocked) allLocked = false;
    var juniorRowsHtml = '';
    var seniorRowsHtml = '';

    for (var lv = 0; lv < CONSOLIDATED_STRENGTH_LEVELS.length; lv++) {
      var lvObj = CONSOLIDATED_STRENGTH_LEVELS[lv];
      var ct = rec.classTotals && rec.classTotals[lvObj.key]
        ? rec.classTotals[lvObj.key]
        : { grant: 0, nonGrant: 0, total: 0, batchesGrant: 0, batchesNonGrant: 0, batchesTotal: 0 };
      var batchesCell = rec.hasPracticals
        ? (ct.batchesTotal + ' (' + ct.batchesGrant + 'G/' + ct.batchesNonGrant + 'NG)')
        : '—';
      var rowHtml =
        '<tr>' +
        '<td><strong>' + escapeHtml_(lvObj.labelEn) + '</strong></td>' +
        '<td style="text-align:right;">' + ct.grant + '</td>' +
        '<td style="text-align:right;">' + ct.nonGrant + '</td>' +
        '<td style="text-align:right;font-weight:bold;">' + ct.total + '</td>' +
        '<td style="text-align:right;">' + batchesCell + '</td>' +
        '</tr>';
      if (lvObj.tier === 'JUNIOR') juniorRowsHtml += rowHtml;
      else seniorRowsHtml += rowHtml;
    }

    var jSubBatches = rec.hasPracticals
      ? (Number((rec.classTotals.XI || {}).batchesTotal || 0) + Number((rec.classTotals.XII || {}).batchesTotal || 0))
      : '—';
    var sSubBatches = rec.hasPracticals
      ? (Number(rec.totalPracticalBatches || 0) - Number((rec.classTotals.XI || {}).batchesTotal || 0) - Number((rec.classTotals.XII || {}).batchesTotal || 0))
      : '—';
    var allBatchesCell = rec.hasPracticals
      ? (Number(rec.totalPracticalBatches || 0) + ' (' + Number(rec.totalBatchesGrant || 0) + 'G/' + Number(rec.totalBatchesNonGrant || 0) + 'NG)')
      : '0 (N/A)';

    var lockBadge = rec.isLocked
      ? 'FINAL LOCKED' + (rec.lockedTimestamp ? ' (' + escapeHtml_(rec.lockedTimestamp) + ')' : '')
      : escapeHtml_(rec.status || 'SUBMITTED');

    strengthBlocksHtml +=
      '<div style="margin-bottom:7px;">' +
      '<p style="margin:0 0 3px;font-weight:bold;color:#581118;font-size:9.6px;">' +
      '1. Department Student Strength &amp; Number of Practical Batches — ' + escapeHtml_(rec.department) +
      ' (' + escapeHtml_(rec.deptCode || getDepartmentCode_(rec.department, '')) + ', AY ' + escapeHtml_(rec.academicYear || academicYear) + ') [' + lockBadge + ']' +
      '</p>' +
      '<table class="tbl" style="margin-bottom:5px;">' +
      '<thead><tr>' +
      '<th>Class / Level</th>' +
      '<th style="text-align:right;width:16%;">Grant Students</th>' +
      '<th style="text-align:right;width:18%;">Non-Grant Students</th>' +
      '<th style="text-align:right;width:16%;">Total Students</th>' +
      '<th style="text-align:right;width:22%;">Practical Batches</th>' +
      '</tr></thead>' +
      '<tbody>' +
      juniorRowsHtml +
      '<tr class="subtot"><td>Junior College Subtotal (XI + XII)</td>' +
      '<td style="text-align:right;">' + Number(rec.juniorGrant || 0) + '</td>' +
      '<td style="text-align:right;">' + Number(rec.juniorNonGrant || 0) + '</td>' +
      '<td style="text-align:right;">' + Number(rec.juniorTotal || 0) + '</td>' +
      '<td style="text-align:right;">' + jSubBatches + '</td></tr>' +
      seniorRowsHtml +
      '<tr class="subtot"><td>Senior College Subtotal (FY to PG II)</td>' +
      '<td style="text-align:right;">' + Number(rec.seniorGrant || 0) + '</td>' +
      '<td style="text-align:right;">' + Number(rec.seniorNonGrant || 0) + '</td>' +
      '<td style="text-align:right;">' + Number(rec.seniorTotal || 0) + '</td>' +
      '<td style="text-align:right;">' + sSubBatches + '</td></tr>' +
      '</tbody>' +
      '<tfoot><tr>' +
      '<td>Grand Total (Junior + Senior)</td>' +
      '<td style="text-align:right;">' + Number(rec.totalStudentsGrant || 0) + '</td>' +
      '<td style="text-align:right;">' + Number(rec.totalStudentsNonGrant || 0) + '</td>' +
      '<td style="text-align:right;">' + Number(rec.totalStudents || 0) + '</td>' +
      '<td style="text-align:right;">' + allBatchesCell + '</td>' +
      '</tr></tfoot>' +
      '</table>' +
      '<table class="stat-grid"><tr>' +
      '<td style="padding-right:4px;"><div class="stat-box">' +
      '<h4>2. Consolidated Non-Teaching Staff Data</h4>' +
      '<strong>Staff Currently Available:</strong> ' + Number(rec.staffAvailable || 0) + '<br/>' +
      '<strong>Additional Staff Required:</strong> ' + Number(rec.additionalStaffRequired || 0) + '<br/>' +
      '<strong>Total Consolidated Staff (Planned):</strong> ' + Number(rec.totalStaffPlanned || 0) + '<br/>' +
      '<strong>Work Entries Filed / Total Hrs:</strong> ' + submissions.length + ' entries / ' + totalGrand.toFixed(2) + ' hrs' +
      '</div></td>' +
      '<td style="padding-left:4px;"><div class="stat-box">' +
      '<h4>3. Statistical Data &amp; Student : Staff Ratios</h4>' +
      '<strong>Total Practical Batches:</strong> ' + Number(rec.totalPracticalBatches || 0) +
      ' (Grant: ' + Number(rec.totalBatchesGrant || 0) + ', Non-Grant: ' + Number(rec.totalBatchesNonGrant || 0) + ')<br/>' +
      '<strong>Student Split:</strong> Jr ' + Number(rec.juniorTotal || 0) + ' + Sr ' + Number(rec.seniorTotal || 0) + ' = ' + Number(rec.totalStudents || 0) +
      '</div></td>' +
      '</tr></table>' +
      buildRatioTableHtml_(rec) +
      (rec.remarks ? '<p style="margin:2px 0 4px;font-size:8.9px;color:#374151;"><strong>Department Remarks:</strong> ' + escapeHtml_(rec.remarks) + '</p>' : '') +
      '</div>';
  }

  var deptLabel = departmentFilter || Object.keys(deptSet).join(', ') || '-';

  var page1Html =
    '<div class="single-page">' +
    '<div class="hdr">' +
    '<p style="color:#93242e;font-weight:bold;">Shikshana Prasaraka Mandali\'s</p>' +
    '<h1>Sir Parashurambhau College, Pune (Empowered Autonomous)</h1>' +
    '<p>Official Final Departmental Summary — Student Strength, Batches, Consolidated Non-Teaching Staff &amp; Statistical Report</p>' +
    '</div>' +
    '<table class="meta">' +
    '<tr><td class="lbl">HOD / Authority</td><td>' + escapeHtml_(hodName) + '</td><td class="lbl">Department(s)</td><td>' + escapeHtml_(deptLabel) + '</td></tr>' +
    '<tr><td class="lbl">Academic Year</td><td>' + escapeHtml_(academicYear || '2026-27') + '</td><td class="lbl">Submission Status</td><td>' + (allLocked ? 'FINAL SUBMITTED &amp; LOCKED' + (lockStampDisplay ? ' (' + escapeHtml_(lockStampDisplay) + ')' : '') : 'SUBMITTED') + ' | Printed: ' + escapeHtml_(generatedOn) + '</td></tr>' +
    '</table>' +
    strengthBlocksHtml +
    '<p style="margin:4px 0 3px;font-weight:bold;color:#581118;font-size:9.6px;">4. Non-Teaching Employee Work Distribution Summary</p>' +
    '<table class="tbl">' +
    '<thead><tr>' +
    '<th style="width:4%;">#</th>' +
    '<th>Submission ID</th>' +
    '<th>Department</th>' +
    '<th>Employee (Biometric)</th>' +
    '<th>Designation</th>' +
    '<th>In / Out</th>' +
    '<th style="text-align:right;">Weekly</th>' +
    '<th style="text-align:right;">Sessional</th>' +
    '<th style="text-align:right;">Total Hrs</th>' +
    '</tr></thead>' +
    '<tbody>' + summaryRowsHtml + '</tbody>' +
    '<tfoot><tr>' +
    '<td colspan="6" style="text-align:right;">DEPARTMENT WORKLOAD TOTALS</td>' +
    '<td style="text-align:right;">' + totalWeekly.toFixed(2) + '</td>' +
    '<td style="text-align:right;">' + totalSessional.toFixed(2) + '</td>' +
    '<td style="text-align:right;">' + totalGrand.toFixed(2) + '</td>' +
    '</tr></tfoot>' +
    '</table>' +
    '<table class="sigs"><tr>' +
    '<td></td>' +
    '<td><div class="sig-line"></div><strong>Signature of HOD / Department Head</strong><br/>' + escapeHtml_(hodName) + '<br/><span style="font-size:8.4px;color:#4b5563;">Department: ' + escapeHtml_(deptLabel) + '</span></td>' +
    '</tr></table>' +
    '</div>';

  var individualPagesHtml = '';
  for (var k = 0; k < submissions.length; k++) {
    individualPagesHtml += '<div class="page-break"></div>' + buildSingleEmployeeReportBodyHtml_(submissions[k]);
  }

  return (
    '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    getReportPdfHeadLinks_() +
    '<style>' +
    getReportPdfCss_() +
    '</style></head><body>' +
    page1Html +
    individualPagesHtml +
    '</body></html>'
  );
}

/**
 * Pure Apps Script OOXML (.xlsx) workbook generator using Utilities.zip().
 * Produces genuine multi-sheet .xlsx files with full UTF-8 Marathi Unicode support.
 * @private
 */
function buildXlsxBlob_(sheetsSpec, fileName) {
  var blobs = [];
  var contentTypesSheets = '';
  var workbookSheets = '';
  var workbookRels = '';

  for (var s = 0; s < sheetsSpec.length; s++) {
    var idx = s + 1;
    var spec = sheetsSpec[s];
    var cleanName = sanitizeSheetTabName_(spec.name, 'Sheet' + idx);
    contentTypesSheets +=
      '<Override PartName="/xl/worksheets/sheet' + idx + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
    workbookSheets +=
      '<sheet name="' + escapeXmlAttr_(cleanName) + '" sheetId="' + idx + '" r:id="rId' + idx + '"/>';
    workbookRels +=
      '<Relationship Id="rId' + idx + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + idx + '.xml"/>';

    var sheetXml = buildWorksheetXml_(spec.rows || [], spec.colWidths || []);
    blobs.push(Utilities.newBlob(sheetXml, 'application/xml', 'xl/worksheets/sheet' + idx + '.xml'));
  }

  var stylesRelId = 'rId' + (sheetsSpec.length + 1);
  workbookRels +=
    '<Relationship Id="' + stylesRelId + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';

  var contentTypesXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package+relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    contentTypesSheets +
    '</Types>';

  var rootRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>';

  var workbookXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets>' + workbookSheets + '</sheets>' +
    '</workbook>';

  var workbookRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    workbookRels +
    '</Relationships>';

  var stylesXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2">' +
    '<font><sz val="11"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
    '</fonts>' +
    '<fills count="3">' +
    '<fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF7A1C24"/></patternFill></fill>' +
    '</fills>' +
    '<borders count="2">' +
    '<border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left style="thin"><color rgb="FFD1D5DB"/></left><right style="thin"><color rgb="FFD1D5DB"/></right>' +
    '<top style="thin"><color rgb="FFD1D5DB"/></top><bottom style="thin"><color rgb="FFD1D5DB"/></bottom><diagonal/></border>' +
    '</borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>' +
    '</cellXfs>' +
    '</styleSheet>';

  blobs.push(Utilities.newBlob(contentTypesXml, 'application/xml', '[Content_Types].xml'));
  blobs.push(Utilities.newBlob(rootRelsXml, 'application/xml', '_rels/.rels'));
  blobs.push(Utilities.newBlob(workbookXml, 'application/xml', 'xl/workbook.xml'));
  blobs.push(Utilities.newBlob(workbookRelsXml, 'application/xml', 'xl/_rels/workbook.xml.rels'));
  blobs.push(Utilities.newBlob(stylesXml, 'application/xml', 'xl/styles.xml'));

  return Utilities.zip(blobs, fileName);
}

/**
 * @private
 */
function buildWorksheetXml_(rows, colWidths) {
  var colsXml = '';
  if (colWidths && colWidths.length > 0) {
    colsXml = '<cols>';
    for (var c = 0; c < colWidths.length; c++) {
      colsXml += '<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="' + colWidths[c] + '" customWidth="1"/>';
    }
    colsXml += '</cols>';
  }

  var rowsXml = '';
  for (var r = 0; r < rows.length; r++) {
    var rowNum = r + 1;
    var row = rows[r] || [];
    var styleId = r === 0 ? '1' : '0';
    rowsXml += '<row r="' + rowNum + '">';
    for (var colIdx = 0; colIdx < row.length; colIdx++) {
      var ref = colIndexToLetter_(colIdx) + rowNum;
      var val = row[colIdx];
      if (typeof val === 'number' && !isNaN(val) && isFinite(val)) {
        rowsXml += '<c r="' + ref + '" s="' + styleId + '" t="n"><v>' + val + '</v></c>';
      } else {
        var str = val === null || typeof val === 'undefined' ? '' : String(val);
        rowsXml += '<c r="' + ref + '" s="' + styleId + '" t="inlineStr"><is><t xml:space="preserve">' + escapeXmlText_(str) + '</t></is></c>';
      }
    }
    rowsXml += '</row>';
  }

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    colsXml +
    '<sheetData>' + rowsXml + '</sheetData>' +
    '</worksheet>'
  );
}

/**
 * @private
 */
function colIndexToLetter_(idx) {
  var s = '';
  var n = idx;
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

/**
 * @private
 */
function sanitizeSheetTabName_(name, fallback) {
  var cleaned = String(name || fallback).replace(/[\\/*?:[\]]/g, '_').trim();
  return (cleaned || fallback).slice(0, 31);
}

/**
 * @private
 */
function escapeXmlText_(str) {
  return String(str)
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * @private
 */
function escapeXmlAttr_(str) {
  return escapeXmlText_(str).replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

/**
 * @private
 */
function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
