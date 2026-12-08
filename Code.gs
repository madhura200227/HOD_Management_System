/**
 * @fileoverview Server-side controller, caching, validation, and Google Sheets persistence
 * for Sir Parashurambhau College (Empowered Autonomous), Pune — Employee Work Distribution System.
 */

var CACHE_KEYS = {
  MASTER_DATA: 'SP_COLLEGE_MASTER_DATA_V1'
};
var CACHE_TTL_SECONDS = 300; // 5 minutes for master reference tables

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
 * @private
 */
function getWorkbook_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  var propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (propId) {
    return SpreadsheetApp.openById(propId);
  }
  throw new Error(
    'No active spreadsheet found. Bind this script to your Google Sheet or call setTargetSpreadsheetId(id).'
  );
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
    var recentLimit = Number(masterData.config.RECENT_SUBMISSIONS_LIMIT || 25);
    var recentSubmissions = readRecentSubmissions_(ss, '', recentLimit);

    return {
      ok: true,
      data: {
        config: masterData.config,
        hodMappings: masterData.hodMappings,
        employees: masterData.employees,
        activitiesByCategory: masterData.activitiesByCategory,
        supportedCategories: SUPPORTED_WORK_CATEGORIES,
        recentSubmissions: recentSubmissions,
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
 * Fetches live recent submissions (optionally filtered by department).
 *
 * @param {string} departmentFilter
 */
function getRecentSubmissions(departmentFilter) {
  try {
    var ss = getWorkbook_();
    var config = readConfigMapDirect_(ss);
    var limit = Number(config.RECENT_SUBMISSIONS_LIMIT || 25);
    var rows = readRecentSubmissions_(ss, departmentFilter || '', limit);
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

    var maxPerActivity = parsePositiveNumber_(config.MAX_HOURS_PER_ACTIVITY, 48);
    var maxTotalHours = parsePositiveNumber_(config.MAX_TOTAL_HOURS, 120);
    var minTotalHours = parsePositiveNumber_(config.MIN_TOTAL_HOURS, 0.5);
    var allowZeroActivity = String(config.ALLOW_ZERO_ACTIVITY_HOURS || 'TRUE').toUpperCase() === 'TRUE';
    var duplicateMode = String(config.DUPLICATE_CHECK_MODE || 'PER_PERIOD').toUpperCase();

    var hodName = normalizeSpaces_(payload.hodName);
    var department = normalizeSpaces_(payload.department);
    var employeeRecordId = normalizeSpaces_(payload.employeeRecordId);
    var employeeName = normalizeSpaces_(payload.employeeName);
    var biometricNo = normalizeSpaces_(payload.biometricNo);
    var rawDesignation = normalizeSpaces_(payload.rawDesignation);
    var workPeriod = normalizeSpaces_(payload.workPeriod);
    var remarks = normalizeSpaces_(payload.remarks).slice(0, 500);
    var languageUsed = payload.language === 'mr' ? 'Marathi' : 'English';
    var confirmedDeclaration = payload.confirmedDeclaration === true;

    var fieldErrors = {};
    if (!hodName) fieldErrors.hodName = 'HOD Name is required / विभागप्रमुखांचे नाव आवश्यक आहे.';
    if (!department) fieldErrors.department = 'Department is required / विभाग आवश्यक आहे.';
    if (!employeeRecordId || !employeeName) fieldErrors.employeeName = 'Employee selection is required / कर्मचाऱ्याची निवड आवश्यक आहे.';
    if (!biometricNo) fieldErrors.biometricNo = 'Biometric Number is required / बायोमेट्रिक क्रमांक आवश्यक आहे.';
    if (!rawDesignation) fieldErrors.rawDesignation = 'Designation is required / पदनाम आवश्यक आहे.';
    if (!workPeriod) fieldErrors.workPeriod = 'Work Period / Cycle is required / कामाचा कालावधी आवश्यक आहे.';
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

    // 2. Verify Employee against Employee_Master
    var empMatch = findVerifiedEmployee_(employees, employeeRecordId, department, employeeName, biometricNo, rawDesignation);
    if (!empMatch) {
      return buildValidationError_(
        'EMPLOYEE_VERIFICATION_FAILED',
        'Employee details (Name, Department, Biometric No, Designation) do not match active database records.',
        'कर्मचाऱ्याची माहिती (नाव, विभाग, बायोमेट्रिक क्रमांक, पदनाम) डेटाबेसमधील सक्रिय नोंदींशी जुळत नाही.',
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
      if (numVal > maxPerActivity) {
        activityErrors[act.activityId] =
          'Exceeds maximum allowed per activity (' + maxPerActivity + ' hrs) / कमाल मर्यादेपेक्षा (' + maxPerActivity + ' तास) जास्त आहे.';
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
    if (totalWorkingHours > maxTotalHours) {
      return buildValidationError_(
        'MAX_TOTAL_EXCEEDED',
        'Total working hours (' + totalWorkingHours + ') exceed the configured maximum limit of ' + maxTotalHours + ' hours.',
        'एकूण कामाचे तास (' + totalWorkingHours + ') निर्धारित कमाल मर्यादेपेक्षा (' + maxTotalHours + ' तास) जास्त आहेत.'
      );
    }

    // 4. Duplicate submission prevention (append-only safe check)
    var subSheet = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
    var duplicateMatch = checkDuplicateSubmission_(
      subSheet,
      empMatch.biometricNo,
      empMatch.employeeName,
      empMatch.department,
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
      'SUBMITTED'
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
        empMatch.department,
        empMatch.employeeName,
        "'" + empMatch.biometricNo,
        empMatch.rawDesignation,
        workCategory,
        item.sectionType,
        item.activityId,
        item.activityEn,
        item.activityMr,
        item.hours
      ]);
    }
    if (detailRows.length > 0) {
      var nextDetailRow = detailSheet.getLastRow() + 1;
      detailSheet.getRange(nextDetailRow, 1, detailRows.length, detailRows[0].length).setValues(detailRows);
    }

    var recentLimit = Number(config.RECENT_SUBMISSIONS_LIMIT || 25);
    var updatedRecent = readRecentSubmissions_(ss, '', recentLimit);

    return {
      ok: true,
      submission: {
        submissionId: submissionId,
        timestamp: timestampFormatted,
        workPeriod: workPeriod,
        hodName: hodMatch.hodName,
        department: empMatch.department,
        employeeName: empMatch.employeeName,
        biometricNo: empMatch.biometricNo,
        rawDesignation: empMatch.rawDesignation,
        workCategory: workCategory,
        regularHoursTotal: regularHoursTotal,
        sessionalHoursTotal: sessionalHoursTotal,
        totalWorkingHours: totalWorkingHours,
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
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var isActive = String(row[11] || 'TRUE').trim().toUpperCase() !== 'FALSE';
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
      gender: normalizeSpaces_(row[8])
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
 * Reads recent historical submissions (newest first) from Work_Submissions.
 * @private
 */
function readRecentSubmissions_(ss, departmentFilter, limit) {
  var sheet = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  var values = sheet.getDataRange().getValues();
  var deptTarget = normalizeSpaces_(departmentFilter).toLowerCase();
  var out = [];

  for (var i = values.length - 1; i >= 1; i--) {
    var row = values[i];
    var dept = normalizeSpaces_(row[5]);
    if (deptTarget && dept.toLowerCase() !== deptTarget) continue;

    var ts = row[1];
    var tsText = ts instanceof Date
      ? Utilities.formatDate(ts, tz, 'dd/MM/yyyy HH:mm')
      : String(ts || '');

    out.push({
      submissionId: normalizeSpaces_(row[0]),
      timestamp: tsText,
      workPeriod: normalizeSpaces_(row[2]),
      hodName: normalizeSpaces_(row[3]),
      department: dept,
      employeeName: normalizeSpaces_(row[7]),
      biometricNo: normalizeSpaces_(row[8]),
      rawDesignation: normalizeSpaces_(row[9]),
      workCategory: normalizeSpaces_(row[10]),
      regularHoursTotal: Number(row[11] || 0),
      sessionalHoursTotal: Number(row[12] || 0),
      totalWorkingHours: Number(row[13] || 0),
      status: normalizeSpaces_(row[19]) || 'SUBMITTED'
    });

    if (out.length >= limit) break;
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
function findVerifiedEmployee_(employees, recordId, department, employeeName, biometricNo, rawDesignation) {
  var idTarget = recordId.toLowerCase();
  var dTarget = department.toLowerCase();
  var nTarget = employeeName.toLowerCase();
  var bTarget = biometricNo.toLowerCase();
  var desigTarget = rawDesignation.toLowerCase();

  for (var i = 0; i < employees.length; i++) {
    var e = employees[i];
    if (e.employeeRecordId.toLowerCase() !== idTarget) continue;
    if (
      e.department.toLowerCase() === dTarget &&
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
function getSafeActiveUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}
