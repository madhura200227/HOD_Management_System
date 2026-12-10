/**
 * @fileoverview Server-side controller, caching, validation, and Google Sheets persistence
 * for Sir Parashurambhau College (Empowered Autonomous), Pune — Employee Work Distribution System.
 */

var CACHE_KEYS = {
  MASTER_DATA: 'SP_COLLEGE_MASTER_DATA_V2'
};
var CACHE_TTL_SECONDS = 300; // 5 minutes for master reference tables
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
 * Returns all initial reference data and recent submissions needed by the UI in a single RPC call.
 */
function getInitialAppData() {
  try {
    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);

    var masterData = getCachedMasterData_(ss);

    return {
      ok: true,
      data: {
        config: masterData.config,
        hodMappings: masterData.hodMappings,
        employees: masterData.employees,
        activitiesByCategory: masterData.activitiesByCategory,
        supportedCategories: SUPPORTED_WORK_CATEGORIES,
        strengthLevels: STRENGTH_LEVELS,
        departmentStrengths: readLatestDepartmentStrengths_(ss),
        recentSubmissions: [],
        currentUserEmail: getSafeActiveUserEmail_()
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
 * Fetches live recent submissions strictly scoped to the selected HOD (and optional department).
 *
 * @param {string} hodName
 * @param {string} departmentFilter
 */
function getRecentSubmissions(hodName, departmentFilter) {
  try {
    var cleanHod = normalizeSpaces_(hodName);
    if (!cleanHod) {
      return { ok: true, recentSubmissions: [] };
    }
    var ss = getWorkbook_();
    var rows = readRecentSubmissions_(ss, cleanHod, departmentFilter || '', 500);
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

    // 1. Verify HOD -> Department authorization
    var hodMatch = findHodMapping_(hodMappings, hodName, department);
    if (!hodMatch) {
      return buildValidationError_(
        'INVALID_HOD_DEPARTMENT',
        'Selected HOD and Department combination is not active in HOD_Department_Map.',
        'निवडलेले विभागप्रमुख आणि विभाग यांची नोंद अधिकृत यादीत सक्रिय नाही.',
        { hodName: 'Invalid HOD-Department mapping', department: 'Invalid HOD-Department mapping' }
      );
    }

    // 1b. One-time Department Student Strength must be saved before employee work entries
    var savedStrengths = readLatestDepartmentStrengths_(ss);
    if (!savedStrengths[hodMatch.department.toLowerCase()]) {
      return buildValidationError_(
        'DEPT_STRENGTH_REQUIRED',
        'Please save the Department Student Strength & Staffing (Step 2) for ' + hodMatch.department + ' first.',
        'कृपया प्रथम ' + hodMatch.department + ' विभागाची विद्यार्थी संख्या व कर्मचारी माहिती (टप्पा २) जतन करा.'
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

    var updatedRecent = readRecentSubmissions_(ss, hodMatch.hodName, '', 500);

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
 * ONE-TIME DEPARTMENT STUDENT STRENGTH & STAFFING
 * Asked the first time an HOD works on a department. Stored append-only in
 * Department_Strength; the latest active row per department is the current one.
 * ========================================================================== */

var STRENGTH_LIMITS = {
  MAX_STUDENTS: 100000,
  MAX_BATCHES: 500,
  MAX_BATCH_STRENGTH: 500,
  MAX_STAFF: 1000
};

/**
 * Validates and saves (or updates) a department's student strength and staffing.
 *
 * Payload: { hodName, department, hasPracticals, levels: { XI: { GRANT: {students, batches, batchStrength},
 *            NONGRANT: {...} }, ... }, staffAvailable, additionalStaffRequired, remarks, language }
 *
 * @param {Object} payload
 */
function saveDepartmentStrength(payload) {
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

    var hodName = normalizeSpaces_(payload.hodName);
    var department = normalizeSpaces_(payload.department);
    var hodMatch = hodName && department ? findHodMapping_(readHodMappingsDirect_(ss), hodName, department) : null;
    if (!hodMatch) {
      return buildValidationError_(
        'INVALID_HOD_DEPARTMENT',
        'Please select a valid HOD and Department first.',
        'कृपया प्रथम वैध विभागप्रमुख व विभाग निवडा.',
        { hodName: 'Required', department: 'Required' }
      );
    }

    var hasPracticals = payload.hasPracticals === true;
    // A department is either Grant or Non-Grant; only that division's figures are stored.
    var fundingType = payload.fundingType === 'GRANT' || payload.fundingType === 'NONGRANT' ? payload.fundingType : '';
    var levelsIn = payload.levels && typeof payload.levels === 'object' ? payload.levels : {};
    var fieldErrors = {};
    if (!fundingType) {
      fieldErrors['str-fundingType'] = 'Select Grant or Non-Grant / अनुदानित किंवा विनाअनुदानित निवडा.';
    }
    var levelsOut = {};
    var totals = { grant: 0, nonGrant: 0, batches: 0 };

    for (var l = 0; l < STRENGTH_LEVELS.length; l++) {
      var lvKey = STRENGTH_LEVELS[l].key;
      levelsOut[lvKey] = {};
      for (var f = 0; f < STRENGTH_FUNDING.length; f++) {
        var fKey = STRENGTH_FUNDING[f].key;
        var cell = fKey === fundingType && levelsIn[lvKey] && levelsIn[lvKey][fKey] ? levelsIn[lvKey][fKey] : {};
        var base = 'str-' + lvKey + '-' + fKey + '-';

        var students = parseCount_(cell.students, STRENGTH_LIMITS.MAX_STUDENTS);
        var batches = hasPracticals ? parseCount_(cell.batches, STRENGTH_LIMITS.MAX_BATCHES) : 0;
        var batchStrength = hasPracticals ? parseCount_(cell.batchStrength, STRENGTH_LIMITS.MAX_BATCH_STRENGTH) : 0;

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

        levelsOut[lvKey][fKey] = {
          students: students || 0,
          batches: batches || 0,
          batchStrength: batchStrength || 0
        };
        if (fKey === 'GRANT') totals.grant += students || 0;
        else totals.nonGrant += students || 0;
        totals.batches += batches || 0;
      }
    }

    var staffAvailable = parseCount_(payload.staffAvailable, STRENGTH_LIMITS.MAX_STAFF);
    var additionalStaff = parseCount_(payload.additionalStaffRequired, STRENGTH_LIMITS.MAX_STAFF);
    if (staffAvailable === null) fieldErrors['str-staffAvailable'] = countErrorText_(STRENGTH_LIMITS.MAX_STAFF);
    if (additionalStaff === null) fieldErrors['str-additionalStaff'] = countErrorText_(STRENGTH_LIMITS.MAX_STAFF);
    if (normalizeSpaces_(payload.staffAvailable) === '') {
      fieldErrors['str-staffAvailable'] = 'Required / आवश्यक.';
    }
    if (normalizeSpaces_(payload.additionalStaffRequired) === '') {
      fieldErrors['str-additionalStaff'] = 'Required (enter 0 if none) / आवश्यक (नसल्यास ० भरा).';
    }

    if (Object.keys(fieldErrors).length > 0) {
      return buildValidationError_(
        'INVALID_STRENGTH',
        'Please correct the highlighted student strength / staffing fields.',
        'कृपया अधोरेखित विद्यार्थी संख्या / कर्मचारी रकाने दुरुस्त करा.',
        fieldErrors
      );
    }

    var totalStudents = totals.grant + totals.nonGrant;
    var ratioNow = formatStaffStudentRatio_(totalStudents, staffAvailable);
    var ratioAfter = formatStaffStudentRatio_(totalStudents, staffAvailable + additionalStaff);
    var remarks = normalizeSpaces_(payload.remarks).slice(0, 500);
    var languageUsed = payload.language === 'mr' ? 'Marathi' : 'English';

    var now = new Date();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var recordId =
      'STR-' + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') + '-' + String(Math.floor(1000 + Math.random() * 9000));
    var submittedBy = getSafeActiveUserEmail_() || 'WebApp User';

    var record = {
      recordId: recordId,
      timestamp: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'),
      hodName: hodMatch.hodName,
      department: hodMatch.department,
      hasPracticals: hasPracticals,
      fundingType: fundingType,
      levels: levelsOut,
      totalStudentsGrant: totals.grant,
      totalStudentsNonGrant: totals.nonGrant,
      totalStudents: totalStudents,
      totalPracticalBatches: totals.batches,
      staffAvailable: staffAvailable,
      additionalStaffRequired: additionalStaff,
      staffStudentRatio: ratioNow,
      ratioAfterAdditional: ratioAfter,
      remarks: remarks
    };

    var row = [
      recordId,
      now,
      hodMatch.hodName,
      hodMatch.department,
      hasPracticals ? 'YES' : 'NO',
      fundingType === 'GRANT' ? 'Grant' : 'Non-Grant'
    ];
    for (var rl = 0; rl < STRENGTH_LEVELS.length; rl++) {
      for (var rf = 0; rf < STRENGTH_FUNDING.length; rf++) {
        var c = levelsOut[STRENGTH_LEVELS[rl].key][STRENGTH_FUNDING[rf].key];
        row.push(c.students, c.batches, c.batchStrength);
      }
    }
    row.push(
      totals.grant,
      totals.nonGrant,
      totalStudents,
      totals.batches,
      staffAvailable,
      additionalStaff,
      ratioNow,
      ratioAfter,
      remarks,
      languageUsed,
      submittedBy,
      'ACTIVE',
      JSON.stringify(record)
    );

    var sheet = ss.getSheetByName(SHEET_NAMES.DEPT_STRENGTH);
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);

    return {
      ok: true,
      record: record,
      messageEn: 'Student strength and staffing saved for ' + hodMatch.department + '.',
      messageMr: hodMatch.department + ' विभागाची विद्यार्थी संख्या व कर्मचारी माहिती जतन झाली.'
    };
  } catch (err) {
    Logger.log('saveDepartmentStrength error: ' + err.stack);
    return {
      ok: false,
      errorCode: 'SERVER_ERROR',
      messageEn: 'Server error while saving student strength: ' + err.message,
      messageMr: 'विद्यार्थी संख्या जतन करताना सर्व्हर त्रुटी आली: ' + err.message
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
 * Returns the latest active Department_Strength record per department, keyed by lowercase department name.
 * @private
 */
function readLatestDepartmentStrengths_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.DEPT_STRENGTH);
  var out = {};
  if (!sheet || sheet.getLastRow() <= 1) return out;

  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function(h) { return normalizeSpaces_(h); });
  var deptIdx = headers.indexOf('Department');
  var statusIdx = headers.indexOf('Status');
  var jsonIdx = headers.indexOf('Strength_JSON');
  if (deptIdx === -1 || jsonIdx === -1) return out;

  for (var i = values.length - 1; i >= 1; i--) {
    var dept = normalizeSpaces_(values[i][deptIdx]).toLowerCase();
    if (!dept || out[dept]) continue;
    var status = statusIdx >= 0 ? normalizeSpaces_(values[i][statusIdx]).toUpperCase() : 'ACTIVE';
    if (status === 'VOID' || status === 'CANCELLED') continue;
    try {
      out[dept] = JSON.parse(String(values[i][jsonIdx] || ''));
    } catch (e) {
      // skip unreadable rows
    }
  }
  return out;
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
 * Staff : Student ratio as "1 : N" (students per staff member). "N/A" when no staff.
 * @private
 */
function formatStaffStudentRatio_(students, staff) {
  if (!staff) return 'N/A';
  return '1 : ' + String(Math.round((students / staff) * 10) / 10);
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
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var isActive = String(row[8] || 'TRUE').trim().toUpperCase() !== 'FALSE';
    if (!isActive) continue;

    var hodName = normalizeSpaces_(row[2]);
    var department = normalizeSpaces_(row[4]);
    if (!hodName || !department) continue;

    list.push({
      mappingId: normalizeSpaces_(row[0]),
      srNo: normalizeSpaces_(row[1]),
      hodName: hodName,
      hodRole: normalizeSpaces_(row[3]),
      department: department,
      departmentMr: normalizeSpaces_(row[5]) || department,
      aliases: String(row[6] || '')
        .split(',')
        .map(function(s) { return normalizeSpaces_(s); })
        .filter(Boolean),
      authorityGroup: normalizeSpaces_(row[7])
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

    var workCategory = normalizeSpaces_(row[6]) || mapDesignationToCategory_(rawDesig, dept);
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
 * PDF REPORT & EXCEL (.XLSX) EXPORT ENDPOINTS
 * ========================================================================== */

/**
 * Generates a downloadable PDF report for a committed submission ID.
 *
 * @param {string} submissionId
 */
function exportSubmissionPdf(submissionId) {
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
 */
function exportSubmissionExcel(submissionId) {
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
function exportHodDepartmentPdf(hodName, departmentFilter) {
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
    var submissions = readRecentSubmissions_(ss, cleanHod, departmentFilter || '', 500);
    if (submissions.length === 0) {
      return {
        ok: false,
        messageEn: 'No saved submissions found for ' + cleanHod + '.',
        messageMr: cleanHod + ' यांच्यासाठी कोणतीही जतन केलेली नोंद आढळली नाही.'
      };
    }

    // Order chronologically (oldest to newest) for official department report pages
    var ordered = submissions.slice().reverse();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var generatedOn = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss');
    var stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd_HHmm');
    var safeHodSlug = cleanHod.replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 32);

    var html = buildHodDepartmentPdfHtml_(cleanHod, departmentFilter || '', ordered, generatedOn);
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
 * Exports all committed submissions strictly for the selected HOD (and optional department)
 * as a multi-sheet .xlsx workbook.
 *
 * @param {string} hodName
 * @param {string} departmentFilter Optional department filter
 */
function exportAllCommittedExcel(hodName, departmentFilter) {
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

    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var hodTarget = cleanHod.toLowerCase();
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

    if (filteredSubs.length <= 1) {
      return {
        ok: false,
        messageEn: 'No committed submissions found for ' + cleanHod + '.',
        messageMr: cleanHod + ' यांच्यासाठी कोणतीही जतन केलेली नोंद आढळली नाही.'
      };
    }

    var stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd_HHmm');
    var safeHodSlug = cleanHod.replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 32);
    var fileName = 'SP_College_' + safeHodSlug + '_' + stamp + '.xlsx';
    var xlsxBlob = buildXlsxBlob_(
      [
        { name: 'Work_Submissions', rows: filteredSubs, colWidths: [24, 20, 24, 26, 24, 24, 16, 28, 16, 18, 18, 16, 16, 16, 48, 36, 28, 12, 26, 12, 14, 14] },
        { name: 'Activity_Details', rows: filteredDetails, colWidths: [26, 24, 20, 24, 26, 24, 28, 16, 18, 18, 14, 14, 42, 42, 12, 14, 14] }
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
 * Shared PDF stylesheet for single-employee and multi-page department PDF reports.
 * @private
 */
function getReportPdfCss_() {
  return (
    '@page{size:A4 portrait;margin:9mm 11mm;}' +
    'body{font-family:Arial,Helvetica,sans-serif;color:#1f2937;font-size:9.8px;line-height:1.26;margin:0;padding:0;}' +
    '.page-break{page-break-before:always;break-before:page;}' +
    '.single-page{page-break-inside:avoid;break-inside:avoid;}' +
    '.hdr{border-bottom:2.5px solid #7A1C24;padding-bottom:5px;margin-bottom:8px;}' +
    '.hdr h1{margin:1px 0;font-size:13.5px;color:#581118;}' +
    '.hdr p{margin:1px 0;font-size:9.5px;color:#4b5563;}' +
    '.meta{width:100%;border-collapse:collapse;margin-bottom:8px;}' +
    '.meta td{border:1px solid #d1d5db;padding:3.5px 6px;vertical-align:top;font-size:9.4px;}' +
    '.meta td.lbl{background:#f9ebec;font-weight:bold;width:20%;color:#581118;}' +
    '.tbl{width:100%;border-collapse:collapse;margin-bottom:8px;}' +
    '.tbl tr{page-break-inside:avoid;break-inside:avoid;}' +
    '.tbl th{background:#7A1C24;color:#fff;padding:4.5px 6px;text-align:left;border:1px solid #7A1C24;font-size:9.4px;}' +
    '.tbl td{border:1px solid #d1d5db;padding:3.5px 6px;vertical-align:top;font-size:9.2px;line-height:1.24;}' +
    '.tbl tfoot td{background:#f9ebec;font-weight:bold;color:#581118;}' +
    '.totals{background:#f8fafc;border:1.5px solid #7A1C24;padding:6px 9px;margin-bottom:8px;font-size:9.6px;}' +
    '.sigs{width:100%;margin-top:8px;border-collapse:collapse;page-break-inside:avoid;break-inside:avoid;}' +
    '.sigs td{width:50%;padding-top:18px;text-align:center;font-size:9.5px;}' +
    '.sig-line{border-top:1px solid #374151;width:72%;margin:0 auto 3px;}'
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
      '<td><strong>' + escapeHtml_(item.activityEn) + '</strong><br/>' +
      '<span style="color:#4b5563;font-size:8.8px;">' + escapeHtml_(item.activityMr) + '</span></td>' +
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
    '<tr><td class="lbl">Employee Name</td><td>' + escapeHtml_(sub.employeeName) + '</td><td class="lbl">Biometric No</td><td>' + escapeHtml_(sub.biometricNo) + '</td></tr>' +
    '<tr><td class="lbl">Designation</td><td>' + escapeHtml_(sub.rawDesignation) + '</td><td class="lbl">Work Category</td><td>' + escapeHtml_(sub.workCategory) + '</td></tr>' +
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
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
    getReportPdfCss_() +
    '</style></head><body>' +
    buildSingleEmployeeReportBodyHtml_(sub) +
    '</body></html>'
  );
}

/**
 * Builds multi-page institutional HTML for an HOD's Department PDF report:
 * Page 1 = Summary table of all employees submitted by that HOD/department;
 * Pages 2..N+1 = Individual single-page report for each employee.
 * @private
 */
function buildHodDepartmentPdfHtml_(hodName, departmentFilter, submissions, generatedOn) {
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
      '<td>' + escapeHtml_(s.timestamp) + '</td>' +
      '<td>' + escapeHtml_(s.department) + '</td>' +
      '<td><strong>' + escapeHtml_(s.employeeName) + '</strong><br/><span style="color:#4b5563;">Bio: ' + escapeHtml_(s.biometricNo) + '</span></td>' +
      '<td>' + escapeHtml_(s.rawDesignation) + '</td>' +
      '<td>' + escapeHtml_((s.inTime || '-') + ' / ' + (s.outTime || '-')) + '</td>' +
      '<td style="text-align:right;">' + Number(s.regularHoursTotal || 0).toFixed(2) + '</td>' +
      '<td style="text-align:right;">' + Number(s.sessionalHoursTotal || 0).toFixed(2) + '</td>' +
      '<td style="text-align:right;font-weight:bold;">' + Number(s.totalWorkingHours || 0).toFixed(2) + '</td>' +
      '</tr>';
  }

  var deptLabel = departmentFilter || Object.keys(deptSet).join(', ') || '-';

  var page1Html =
    '<div class="single-page">' +
    '<div class="hdr">' +
    '<p style="color:#93242e;font-weight:bold;">Shikshana Prasaraka Mandali\'s</p>' +
    '<h1>Sir Parashurambhau College, Pune (Empowered Autonomous)</h1>' +
    '<p>Department Work Distribution Summary Report — All Saved Employees</p>' +
    '</div>' +
    '<table class="meta">' +
    '<tr><td class="lbl">HOD / Authority</td><td>' + escapeHtml_(hodName) + '</td><td class="lbl">Department(s)</td><td>' + escapeHtml_(deptLabel) + '</td></tr>' +
    '<tr><td class="lbl">Total Employees</td><td>' + submissions.length + '</td><td class="lbl">Generated On</td><td>' + escapeHtml_(generatedOn) + '</td></tr>' +
    '</table>' +
    '<table class="tbl">' +
    '<thead><tr>' +
    '<th style="width:4%;">#</th>' +
    '<th>Submission ID</th>' +
    '<th>Date/Time</th>' +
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
    '<td colspan="7" style="text-align:right;">DEPARTMENT TOTALS</td>' +
    '<td style="text-align:right;">' + totalWeekly.toFixed(2) + '</td>' +
    '<td style="text-align:right;">' + totalSessional.toFixed(2) + '</td>' +
    '<td style="text-align:right;">' + totalGrand.toFixed(2) + '</td>' +
    '</tr></tfoot>' +
    '</table>' +
    '<table class="sigs"><tr>' +
    '<td></td>' +
    '<td><div class="sig-line"></div>HOD / Authority Signature<br/>(' + escapeHtml_(hodName) + ')</td>' +
    '</tr></table>' +
    '</div>';

  var individualPagesHtml = '';
  for (var k = 0; k < submissions.length; k++) {
    individualPagesHtml += '<div class="page-break"></div>' + buildSingleEmployeeReportBodyHtml_(submissions[k]);
  }

  return (
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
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
