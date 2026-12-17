/**
 * @fileoverview Server-side controller, caching, validation, and Google Sheets persistence
 * for Sir Parashurambhau College (Empowered Autonomous), Pune —
 * Non-Teaching Staff Work Entry Portal (staff self-entry).
 *
 * Same structure as the HOD Work Distribution System, but:
 *  - No HOD selection and no HOD privileges (no history list, no department reports, no Excel export).
 *  - The staff member picks their own name from the full staff list (no search bar);
 *    Department, Biometric No, Designation and timings are auto-filled from Employee_Master.
 *  - Saved records go to separate tabs (Staff_Work_Submissions / Staff_Submission_Activity_Details)
 *    in the same Google Sheet, so HOD records and staff self-entries never mix.
 *  - The PDF download is limited to the staff member's own saved record.
 */

var CACHE_KEYS = {
  MASTER_DATA: 'SP_COLLEGE_STAFF_MASTER_DATA_V1'
};
var CACHE_TTL_SECONDS = 300; // 5 minutes for master reference tables
var DEFAULT_TEST_SPREADSHEET_ID = '1oWtGmFqAMnUj6vnluD0GlavsOHEog6erT231p5nrmcg';

var SUPPORTED_WORK_CATEGORIES = [
  'Office Peon',
  'Lab Attendant',
  'Lab Assistant',
  'Library Attendant',
  'Library Clerk',
  'Office Clerk',
  'System Administrator',
  'Examination Staff'
];

/**
 * Web App entry point.
 */
function doGet() {
  var template = HtmlService.createTemplateFromFile('Index');
  return template
    .evaluate()
    .setTitle('SP College Pune | Non-Teaching Staff Work Entry')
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
 * Stores the target Spreadsheet ID in Script Properties.
 * Run once from the Apps Script editor (this portal is normally deployed standalone,
 * pointing at the same Google Sheet that the HOD system uses).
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
    'No spreadsheet configured. Call setTargetSpreadsheetId(id) once from the Apps Script editor.'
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
 * Returns all reference data needed by the staff UI in a single RPC call.
 * Only the fields the form needs are sent to the browser (no email, gender or source rows).
 */
function getInitialAppData() {
  try {
    var ss = getWorkbook_();
    ensureWorkbookReady_(ss);

    var masterData = getCachedMasterData_(ss);
    var employees = masterData.employees.map(toPublicEmployee_);

    return {
      ok: true,
      data: {
        config: masterData.config,
        departments: buildDepartmentList_(employees, masterData.hodMappings),
        employees: employees,
        activitiesByCategory: masterData.activitiesByCategory,
        supportedCategories: SUPPORTED_WORK_CATEGORIES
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
 * Strips an Employee_Master record down to what the staff form displays.
 * @private
 */
function toPublicEmployee_(emp) {
  return {
    employeeRecordId: emp.employeeRecordId,
    employeeName: emp.employeeName,
    department: emp.department,
    biometricNo: emp.biometricNo,
    rawDesignation: emp.rawDesignation,
    workCategory: emp.workCategory,
    employmentType: emp.employmentType,
    inTime: emp.inTime,
    outTime: emp.outTime
  };
}

/**
 * Builds the Department dropdown list from active employees, so every department shown
 * has at least one staff member. Marathi names come from HOD_Department_Map when available.
 * @private
 */
function buildDepartmentList_(employees, hodMappings) {
  var mrByDept = {};
  for (var m = 0; m < hodMappings.length; m++) {
    var key = hodMappings[m].department.toLowerCase();
    if (!mrByDept[key] && hodMappings[m].departmentMr) {
      mrByDept[key] = hodMappings[m].departmentMr;
    }
  }

  var counts = {};
  var names = {};
  for (var i = 0; i < employees.length; i++) {
    var dept = employees[i].department;
    var k = dept.toLowerCase();
    if (!names[k]) names[k] = dept;
    counts[k] = (counts[k] || 0) + 1;
  }

  var list = Object.keys(names).map(function(k) {
    return {
      department: names[k],
      departmentMr: mrByDept[k] || names[k],
      employeeCount: counts[k]
    };
  });
  list.sort(function(a, b) {
    return a.department.localeCompare(b.department);
  });
  return list;
}

/**
 * Validates and persists a staff member's own work entry.
 * Server-side checks: employee exists, belongs to the selected department, valid hours,
 * totals recomputed on the server, lock synchronization, duplicate prevention, append-only storage.
 *
 * @param {Object} payload
 */
function submitStaffWorkEntry(payload) {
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
    var employees = readEmployeesDirect_(ss);
    var activitiesByCategory = readActivitiesDirect_(ss);

    var maxWeeklyHours = parsePositiveNumber_(config.MAX_WEEKLY_HOURS, 100);
    var maxSessionalHours = parseNonNegativeNumber_(config.MAX_SESSIONAL_HOURS, 0); // 0 = no limit
    var minTotalHours = parsePositiveNumber_(config.MIN_TOTAL_HOURS, 0.5);
    var allowZeroActivity = String(config.ALLOW_ZERO_ACTIVITY_HOURS || 'TRUE').toUpperCase() === 'TRUE';
    var duplicateMode = String(config.DUPLICATE_CHECK_MODE || 'PER_PERIOD').toUpperCase();

    var department = normalizeSpaces_(payload.department);
    var employeeRecordId = normalizeSpaces_(payload.employeeRecordId);
    var employeeName = normalizeSpaces_(payload.employeeName);
    var biometricNo = normalizeSpaces_(payload.biometricNo);
    var rawDesignation = normalizeSpaces_(payload.rawDesignation);
    var inTime = formatTimeDisplay_(payload.inTime);
    var outTime = formatTimeDisplay_(payload.outTime);
    var workPeriod = normalizeSpaces_(config.DEFAULT_WORK_PERIOD) || 'Weekly / Regular Cycle';
    var remarks = normalizeSpaces_(payload.remarks).slice(0, 500);
    var languageUsed = payload.language === 'mr' ? 'Marathi' : 'English';
    var confirmedDeclaration = payload.confirmedDeclaration === true;

    var fieldErrors = {};
    if (!department) fieldErrors.department = 'Department is required / विभाग आवश्यक आहे.';
    if (!employeeRecordId || !employeeName) fieldErrors.employeeName = 'Please select your name / कृपया आपले नाव निवडा.';
    if (!biometricNo) fieldErrors.biometricNo = 'Biometric Number is required / बायोमेट्रिक क्रमांक आवश्यक आहे.';
    if (!rawDesignation) fieldErrors.rawDesignation = 'Designation is required / पदनाम आवश्यक आहे.';
    if (!inTime) fieldErrors.inTime = 'College In Time (when you enter college) is compulsory / महाविद्यालयात येण्याची वेळ भरणे अनिवार्य आहे.';
    if (!outTime) fieldErrors.outTime = 'College Out Time (when you leave college) is compulsory / महाविद्यालयातून जाण्याची वेळ भरणे अनिवार्य आहे.';
    if (!confirmedDeclaration) {
      fieldErrors.confirmedDeclaration = 'Please confirm the declaration / कृपया घोषणापत्राला संमती द्या.';
    }

    if (Object.keys(fieldErrors).length > 0) {
      return buildValidationError_(
        'REQUIRED_FIELDS_MISSING',
        'Please complete all required fields before submitting.',
        'कृपया सबमिट करण्यापूर्वी सर्व आवश्यक माहिती भरा.',
        fieldErrors
      );
    }

    // 1. Verify employee against Employee_Master
    var empMatch = findVerifiedEmployee_(employees, employeeRecordId, employeeName, biometricNo, rawDesignation);
    if (!empMatch) {
      return buildValidationError_(
        'EMPLOYEE_VERIFICATION_FAILED',
        'Your details (Name, Biometric No, Designation) do not match active database records.',
        'आपली माहिती (नाव, बायोमेट्रिक क्रमांक, पदनाम) डेटाबेसमधील सक्रिय नोंदींशी जुळत नाही.',
        { employeeName: 'Verification mismatch' }
      );
    }

    // 2. The employee must belong to the department they selected
    if (empMatch.department.toLowerCase() !== department.toLowerCase()) {
      return buildValidationError_(
        'DEPARTMENT_MISMATCH',
        'The selected name is not listed under the selected department.',
        'निवडलेले नाव निवडलेल्या विभागाच्या यादीत नाही.',
        { department: 'Department mismatch', employeeName: 'Department mismatch' }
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

    // Cleaning Work – Yes / No: compulsory for peons and attendants only
    var cleaningWork = '';
    if (cleaningQuestionCategory_(workCategory, empMatch.rawDesignation)) {
      cleaningWork = normalizeCleaningAnswer_(payload.cleaningWork);
      if (!cleaningWork) {
        return buildValidationError_(
          'REQUIRED_FIELDS_MISSING',
          'Please answer the Cleaning Work question (Yes / No).',
          'कृपया स्वच्छतेच्या कामाच्या प्रश्नाचे उत्तर (होय / नाही) द्या.',
          { cleaningWork: 'Please select Yes or No / कृपया होय किंवा नाही निवडा.' }
        );
      }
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

    // 4. Duplicate prevention: one self-entry per employee + department + work period
    var subSheet = ss.getSheetByName(SHEET_NAMES.STAFF_SUBMISSIONS);
    var duplicateMatch = checkDuplicateStaffSubmission_(
      subSheet,
      empMatch.biometricNo,
      empMatch.employeeName,
      empMatch.department,
      workPeriod,
      duplicateMode
    );
    if (duplicateMatch) {
      var dupResult = buildValidationError_(
        'DUPLICATE_SUBMISSION',
        'You have already submitted your work entry for "' + workPeriod + '" (ID: ' +
          duplicateMatch.submissionId + ' at ' + duplicateMatch.timestamp +
          '). You can download your saved PDF below. Contact your HOD / office if a correction is needed.',
        'आपण "' + workPeriod + '" कालावधीसाठी आपली नोंद आधीच जतन केली आहे (नोंद क्र.: ' +
          duplicateMatch.submissionId + ', वेळ: ' + duplicateMatch.timestamp +
          '). खालील बटणावरून आपली जतन केलेली पीडीएफ डाउनलोड करा. दुरुस्ती आवश्यक असल्यास विभागप्रमुख / कार्यालयाशी संपर्क साधा.'
      );
      dupResult.existingSubmissionId = duplicateMatch.submissionId;
      return dupResult;
    }

    // 5. Persist append-only records
    var now = new Date();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var timestampFormatted = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss');
    var submissionId =
      'STF-' +
      Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') +
      '-' +
      String(Math.floor(1000 + Math.random() * 9000));
    var submittedByUser = getSafeActiveUserEmail_() || 'Staff Web Form';

    var summaryRow = [
      submissionId,
      now,
      workPeriod,
      empMatch.department,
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
      outTime,
      cleaningWork
    ];

    var nextSubRow = subSheet.getLastRow() + 1;
    subSheet.getRange(nextSubRow, 1, 1, summaryRow.length).setValues([summaryRow]);

    var detailSheet = ss.getSheetByName(SHEET_NAMES.STAFF_SUBMISSION_DETAILS);
    var detailRows = [];
    for (var d = 0; d < validatedBreakdown.length; d++) {
      var item = validatedBreakdown[d];
      detailRows.push([
        submissionId + '-' + String(d + 1).padStart(2, '0'),
        submissionId,
        now,
        workPeriod,
        empMatch.department,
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

    return {
      ok: true,
      submission: {
        submissionId: submissionId,
        timestamp: timestampFormatted,
        workPeriod: workPeriod,
        department: empMatch.department,
        employeeName: empMatch.employeeName,
        biometricNo: empMatch.biometricNo,
        rawDesignation: empMatch.rawDesignation,
        workCategory: workCategory,
        inTime: inTime,
        outTime: outTime,
        cleaningWork: cleaningWork,
        regularHoursTotal: regularHoursTotal,
        sessionalHoursTotal: sessionalHoursTotal,
        totalWorkingHours: totalWorkingHours,
        remarks: remarks,
        breakdown: validatedBreakdown
      },
      messageEn: 'Your work entry was saved successfully (ID: ' + submissionId + ').',
      messageMr: 'आपली कामाची नोंद यशस्वीरित्या जतन करण्यात आली (नोंद क्र.: ' + submissionId + ').'
    };
  } catch (err) {
    Logger.log('submitStaffWorkEntry error: ' + err.stack);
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

/**
 * Checks Staff_Work_Submissions for an existing entry in the same period, or a rapid double-submit.
 * Column layout: see ensureStaffSubmissionsSheet_ in Setup.gs.
 * @private
 */
function checkDuplicateStaffSubmission_(subSheet, biometricNo, employeeName, department, workPeriod, mode) {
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
    var status = normalizeSpaces_(row[STAFF_COL.STATUS]).toUpperCase();
    if (status === 'VOID' || status === 'CANCELLED') continue;

    var rowBio = normalizeSpaces_(row[STAFF_COL.BIOMETRIC]).toLowerCase();
    var rowName = normalizeSpaces_(row[STAFF_COL.EMPLOYEE_NAME]).toLowerCase();
    var rowDept = normalizeSpaces_(row[STAFF_COL.DEPARTMENT]).toLowerCase();
    var rowPeriod = normalizeSpaces_(row[STAFF_COL.WORK_PERIOD]).toLowerCase();

    if (rowBio === bioKey && rowName === nameKey && rowDept === deptKey && rowPeriod === periodKey) {
      var ts = row[STAFF_COL.TIMESTAMP];
      var tsMs = ts instanceof Date ? ts.getTime() : 0;
      var tsText = ts instanceof Date
        ? Utilities.formatDate(ts, tz, 'dd/MM/yyyy HH:mm:ss')
        : String(ts || '');

      if (mode === 'PER_PERIOD') {
        return { submissionId: normalizeSpaces_(row[STAFF_COL.SUBMISSION_ID]), timestamp: tsText };
      }
      // Rapid double-submit guard (within 30 seconds) when PER_PERIOD is disabled
      if (tsMs && nowMs - tsMs < 30000) {
        return { submissionId: normalizeSpaces_(row[STAFF_COL.SUBMISSION_ID]), timestamp: tsText };
      }
    }
  }
  return null;
}

/* ============================================================================
 * OWN PDF REPORT (the only export in the staff portal)
 * ========================================================================== */

/**
 * Generates the staff member's own PDF. Both the Submission ID and the Biometric Number
 * must match the saved record, so one staff member cannot download another's report by ID alone.
 *
 * @param {string} submissionId
 * @param {string} biometricNo
 */
function exportMyWorkPdf(submissionId, biometricNo) {
  try {
    var ss = getWorkbook_();
    var sub = findStaffSubmissionById_(ss, submissionId);
    var bioKey = normalizeSpaces_(biometricNo).toLowerCase();
    if (!sub || !bioKey || sub.biometricNo.toLowerCase() !== bioKey) {
      return {
        ok: false,
        messageEn: 'Your saved record was not found: ' + normalizeSpaces_(submissionId),
        messageMr: 'आपली जतन केलेली नोंद आढळली नाही: ' + normalizeSpaces_(submissionId)
      };
    }

    var html = buildStaffReportHtml_(sub);
    var safeBio = sub.biometricNo.replace(/[^a-zA-Z0-9]+/g, '');
    var pdfBlob = HtmlService.createHtmlOutput(html)
      .getAs('application/pdf')
      .setName('SP_College_My_Work_Report_' + safeBio + '_' + sub.submissionId + '.pdf');

    return {
      ok: true,
      fileName: pdfBlob.getName(),
      mimeType: pdfBlob.getContentType() || 'application/pdf',
      base64Data: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    Logger.log('exportMyWorkPdf error: ' + err.stack);
    return {
      ok: false,
      messageEn: 'Failed to generate PDF report: ' + err.message,
      messageMr: 'पीडीएफ अहवाल तयार करताना त्रुटी आली: ' + err.message
    };
  }
}

/**
 * Looks up a saved staff submission by Submission_ID.
 * @private
 */
function findStaffSubmissionById_(ss, submissionId) {
  var sheet = ss.getSheetByName(SHEET_NAMES.STAFF_SUBMISSIONS);
  if (!sheet || sheet.getLastRow() <= 1) return null;

  var target = normalizeSpaces_(submissionId);
  if (!target) return null;
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var values = sheet.getDataRange().getValues();
  var C = STAFF_COL;

  for (var i = values.length - 1; i >= 1; i--) {
    var row = values[i];
    if (normalizeSpaces_(row[C.SUBMISSION_ID]) !== target) continue;

    var ts = row[C.TIMESTAMP];
    var tsText = ts instanceof Date
      ? Utilities.formatDate(ts, tz, 'dd/MM/yyyy HH:mm:ss')
      : String(ts || '');

    var breakdown = [];
    try {
      breakdown = JSON.parse(String(row[C.BREAKDOWN_JSON] || '[]'));
    } catch (e) {
      breakdown = [];
    }

    return {
      submissionId: normalizeSpaces_(row[C.SUBMISSION_ID]),
      timestamp: tsText,
      workPeriod: normalizeSpaces_(row[C.WORK_PERIOD]),
      department: normalizeSpaces_(row[C.DEPARTMENT]),
      employeeRecordId: normalizeSpaces_(row[C.EMPLOYEE_RECORD_ID]),
      employeeName: normalizeSpaces_(row[C.EMPLOYEE_NAME]),
      biometricNo: normalizeSpaces_(row[C.BIOMETRIC]).replace(/^'/, ''),
      rawDesignation: normalizeSpaces_(row[C.DESIGNATION]),
      workCategory: normalizeSpaces_(row[C.WORK_CATEGORY]),
      regularHoursTotal: Number(row[C.REGULAR_TOTAL] || 0),
      sessionalHoursTotal: Number(row[C.SESSIONAL_TOTAL] || 0),
      totalWorkingHours: Number(row[C.GRAND_TOTAL] || 0),
      remarks: normalizeSpaces_(row[C.REMARKS]),
      status: normalizeSpaces_(row[C.STATUS]) || 'SUBMITTED',
      inTime: normalizeSpaces_(row[C.IN_TIME]),
      outTime: normalizeSpaces_(row[C.OUT_TIME]),
      cleaningWork: normalizeSpaces_(row[C.CLEANING_WORK]),
      breakdown: breakdown
    };
  }
  return null;
}

/**
 * Builds the bilingual one-page PDF HTML for a staff member's own work entry.
 * @private
 */
function buildStaffReportHtml_(sub) {
  var rowsHtml = '';
  for (var i = 0; i < sub.breakdown.length; i++) {
    var item = sub.breakdown[i];
    var sectionLabel = item.sectionType === 'Sessional'
      ? 'Sessional / सत्रनिहाय'
      : 'Regular / नियमित';
    rowsHtml +=
      '<tr>' +
      '<td style="text-align:center;">' + (i + 1) + '</td>' +
      '<td>' + escapeHtml_(sectionLabel) + '</td>' +
      '<td><strong>' + escapeHtml_(item.activityEn) + '</strong>' +
      '<span class="mr-line">' + escapeHtml_(item.activityMr) + '</span></td>' +
      '<td style="text-align:right;font-weight:bold;white-space:nowrap;">' + Number(item.hours || 0).toFixed(2) + '</td>' +
      '</tr>';
  }

  var body =
    '<div class="single-page">' +
    '<div class="hdr">' +
    '<p style="color:#93242e;font-weight:bold;">Shikshana Prasaraka Mandali\'s / शिक्षण प्रसारक मंडळीचे</p>' +
    '<h1>Sir Parashurambhau College, Pune (Empowered Autonomous)</h1>' +
    '<p>Non-Teaching Staff Work Entry Report — Individual Sheet / शिक्षकेतर कर्मचारी कामाची नोंद — वैयक्तिक अहवाल</p>' +
    '</div>' +
    '<table class="meta">' +
    '<tr><td class="lbl">Submission ID / नोंद क्र.</td><td>' + escapeHtml_(sub.submissionId) + '</td>' +
    '<td class="lbl">Date &amp; Time / वेळ</td><td>' + escapeHtml_(sub.timestamp) + '</td></tr>' +
    '<tr><td class="lbl">Employee Name / नाव</td><td>' + escapeHtml_(sub.employeeName) + '</td>' +
    '<td class="lbl">Department / विभाग</td><td>' + escapeHtml_(sub.department) + '</td></tr>' +
    '<tr><td class="lbl">Biometric No / बायोमेट्रिक क्र.</td><td>' + escapeHtml_(sub.biometricNo) + '</td>' +
    '<td class="lbl">Designation / पदनाम</td><td>' + escapeHtml_(sub.rawDesignation) + '</td></tr>' +
    '<tr><td class="lbl">Work Category / कार्य श्रेणी</td><td>' + escapeHtml_(sub.workCategory) + '</td>' +
    '<td class="lbl">College In / Out Time / महाविद्यालयात येण्याची / जाण्याची वेळ</td><td>' + escapeHtml_((sub.inTime || '-') + ' — ' + (sub.outTime || '-')) + '</td></tr>' +
    (cleaningPdfText_(sub) ? '<tr><td class="lbl">Cleaning Work / स्वच्छतेचे काम</td><td colspan="3">' + escapeHtml_(cleaningPdfText_(sub)) + '</td></tr>' : '') +
    '</table>' +
    '<table class="tbl"><thead><tr><th style="width:6%;">#</th><th style="width:16%;">Section / प्रकार</th>' +
    '<th>Work Activity / काम</th><th style="width:14%;text-align:right;">Hours / तास</th></tr></thead><tbody>' +
    rowsHtml +
    '</tbody></table>' +
    '<div class="totals">' +
    '<strong>Weekly Subtotal / साप्ताहिक:</strong> ' + Number(sub.regularHoursTotal).toFixed(2) + ' hrs &nbsp;|&nbsp; ' +
    '<strong>Sessional Subtotal / सत्रनिहाय:</strong> ' + Number(sub.sessionalHoursTotal).toFixed(2) + ' hrs &nbsp;|&nbsp; ' +
    '<strong style="color:#581118;font-size:12px;">Total Working Hours / एकूण तास: ' + Number(sub.totalWorkingHours).toFixed(2) + ' hrs</strong>' +
    (sub.remarks ? '<br/><span style="display:inline-block;margin-top:5px;"><strong>Remarks / शेरा:</strong> ' + escapeHtml_(sub.remarks) + '</span>' : '') +
    '</div>' +
    '<p style="font-size:10px;color:#4b5563;">I declare that the above details and working hours are true and correct to the best of my knowledge. / ' +
    'वरील माहिती व कामाचे तास माझ्या माहितीनुसार खरे व अचूक आहेत असे मी जाहीर करतो / करते.</p>' +
    '<table class="sigs"><tr>' +
    '<td><div class="sig-line"></div>Employee Signature / कर्मचाऱ्याची स्वाक्षरी<br/>(' + escapeHtml_(sub.employeeName) + ')</td>' +
    '<td><div class="sig-line"></div>Verified by HOD / Section Head<br/>विभागप्रमुख / विभाग अधिकारी पडताळणी</td>' +
    '</tr></table>' +
    '</div>';

  return (
    '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    '<link rel="preconnect" href="https://fonts.googleapis.com"/>' +
    '<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin/>' +
    '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+Devanagari:wght@400;600;700&display=swap"/>' +
    '<style>' +
    getReportPdfCss_() +
    '</style></head><body>' +
    body +
    '</body></html>'
  );
}

/* ============================================================================
 * SHARED HELPERS (same as the HOD Work Distribution System)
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
 * Cleaning Work – Yes / No question, asked only of peons and attendants (chosen by work category).
 * The answer is stored as 'Yes' / 'No' in the Cleaning_Work column of the submissions sheet.
 */
var CLEANING_QUESTIONS = {
  'Office Peon': {
    en: 'Do you clean classrooms (झाडू मारणे व फरशी पुसणे)?',
    mr: 'आपण वर्गखोल्यांची स्वच्छता (झाडू मारणे व फरशी पुसणे) करता का?'
  },
  'Library Attendant': {
    en: 'Do you clean the library or study room (झाडू मारणे व फरशी पुसणे)?',
    mr: 'आपण ग्रंथालय किंवा अभ्यासिकेची स्वच्छता (झाडू मारणे व फरशी पुसणे) करता का?'
  },
  'Lab Attendant': {
    en: 'Do you clean the laboratory or departmental classrooms (झाडू मारणे व फरशी पुसणे)?',
    mr: 'आपण प्रयोगशाळा किंवा विभागातील वर्गखोल्यांची स्वच्छता (झाडू मारणे व फरशी पुसणे) करता का?'
  }
};

/**
 * Which cleaning question applies: the employee's own category, or the classroom question
 * (Office Peon) for peons in the Examination department. '' means no question.
 * @private
 */
function cleaningQuestionCategory_(workCategory, rawDesignation) {
  if (CLEANING_QUESTIONS[workCategory]) return workCategory;
  if (workCategory === 'Examination Staff' && /peon/i.test(normalizeSpaces_(rawDesignation))) return 'Office Peon';
  return '';
}

/** @private */
function normalizeCleaningAnswer_(value) {
  var v = normalizeSpaces_(value).toLowerCase();
  if (v === 'yes') return 'Yes';
  if (v === 'no') return 'No';
  return '';
}

/** Question and answer as one line for PDFs, e.g. "Do you clean classrooms (…)? — Yes / होय". @private */
function cleaningPdfText_(sub) {
  var q = CLEANING_QUESTIONS[cleaningQuestionCategory_(sub.workCategory, sub.rawDesignation)];
  var ans = normalizeCleaningAnswer_(sub.cleaningWork);
  if (!q || !ans) return '';
  return q.en + ' — ' + ans + ' / ' + (ans === 'Yes' ? 'होय' : 'नाही');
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

/**
 * Shared PDF stylesheet for single-employee and multi-page department PDF reports.
 * @private
 */
function getReportPdfCss_() {
  return (
    '@page{size:A4 portrait;margin:9mm 11mm;}' +
    'body{font-family:"Noto Sans Devanagari","Lohit Devanagari","Nirmala UI","Mangal","FreeSans",Arial,Helvetica,sans-serif;color:#1f2937;font-size:9.5px;line-height:1.34;margin:0;padding:0;-webkit-font-smoothing:antialiased;text-rendering:geometricPrecision;}' +
    '.mr-line{display:block;margin-top:2px;font-family:"Noto Sans Devanagari","Lohit Devanagari","Nirmala UI","Mangal","FreeSans",Arial,Helvetica,sans-serif;font-weight:400;font-size:9.3px;line-height:1.48;letter-spacing:0;color:#374151;}' +
    '.page-break{page-break-before:always;break-before:page;}' +
    '.single-page{page-break-inside:avoid;break-inside:avoid;}' +
    '.hdr{border-bottom:2.5px solid #7A1C24;padding-bottom:5px;margin-bottom:8px;}' +
    '.hdr h1{margin:1px 0;font-size:13.2px;color:#581118;}' +
    '.hdr p{margin:1px 0;font-size:9.3px;color:#4b5563;}' +
    '.meta{width:100%;border-collapse:collapse;margin-bottom:8px;}' +
    '.meta td{border:1px solid #d1d5db;padding:3.5px 6px;vertical-align:top;font-size:9.2px;line-height:1.34;}' +
    '.meta td.lbl{background:#f9ebec;font-weight:bold;width:21%;color:#581118;}' +
    '.tbl{width:100%;border-collapse:collapse;margin-bottom:8px;}' +
    '.tbl tr{page-break-inside:avoid;break-inside:avoid;}' +
    '.tbl th{background:#7A1C24;color:#fff;padding:4.5px 6px;text-align:left;border:1px solid #7A1C24;font-size:9.2px;line-height:1.3;}' +
    '.tbl td{border:1px solid #d1d5db;padding:3.5px 6px;vertical-align:top;font-size:9.1px;line-height:1.34;}' +
    '.tbl tfoot td{background:#f9ebec;font-weight:bold;color:#581118;}' +
    '.totals{background:#f8fafc;border:1.5px solid #7A1C24;padding:6px 9px;margin-bottom:8px;font-size:9.4px;line-height:1.38;}' +
    '.sigs{width:100%;margin-top:8px;border-collapse:collapse;page-break-inside:avoid;break-inside:avoid;}' +
    '.sigs td{width:50%;padding-top:18px;text-align:center;font-size:9.3px;}' +
    '.sig-line{border-top:1px solid #374151;width:72%;margin:0 auto 3px;}'
  );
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
