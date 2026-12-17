/**
 * @fileoverview Spreadsheet setup, schema initialization, and synchronization utilities
 * for Sir Parashurambhau College (Empowered Autonomous), Pune — Employee Work Distribution System.
 *
 * Tabs managed:
 *  - Config
 *  - HOD_Department_Map
 *  - Employee_Master (dynamically synchronized from "Form responses 1")
 *  - Work_Activities (seeded from Work Distribution PDF for the 6 categories)
 *  - Work_Submissions (append-only master log)
 *  - Submission_Activity_Details (append-only per-activity hours log)
 *  - Department_Strength (append-only; student strength, drafts & consolidated staffing per department)
 *  - HOD_Credentials (per-HOD access PIN & authorized email for strict login isolation)
 *  - Department_Master_Summary (executive 1-row-per-department sheet with class totals, batches & ratios)
 */

/**
 * Primary class levels shown in the consolidated HOD student strength table and Final PDF.
 * Includes Junior College (XI, XII) and Senior College (FY, SY, TY, PG Part I, PG Part II).
 */
var CONSOLIDATED_STRENGTH_LEVELS = [
  { key: 'XI', group: 'JR', tier: 'JUNIOR', labelEn: 'XI (11th Std)', labelMr: 'इयत्ता ११ वी (XI)' },
  { key: 'XII', group: 'JR', tier: 'JUNIOR', labelEn: 'XII (12th Std)', labelMr: 'इयत्ता १२ वी (XII)' },
  { key: 'FY', group: 'UG', tier: 'SENIOR', labelEn: 'FY', labelMr: 'प्रथम वर्ष (FY)' },
  { key: 'SY', group: 'UG', tier: 'SENIOR', labelEn: 'SY', labelMr: 'द्वितीय वर्ष (SY)' },
  { key: 'TY', group: 'UG', tier: 'SENIOR', labelEn: 'TY', labelMr: 'तृतीय वर्ष (TY)' },
  { key: 'PG1', group: 'PG', tier: 'SENIOR', labelEn: 'PG Part I', labelMr: 'पदव्युत्तर भाग १ (PG Part I)' },
  { key: 'PG2', group: 'PG', tier: 'SENIOR', labelEn: 'PG Part II', labelMr: 'पदव्युत्तर भाग २ (PG Part II)' }
];

/**
 * Full column level list stored in Department_Strength (preserves legacy XI/XII columns cleanly).
 */
var STRENGTH_LEVELS = [
  { key: 'XI', group: 'JR', tier: 'JUNIOR', labelEn: 'XI (11th Std)', labelMr: 'इयत्ता ११ वी (XI)' },
  { key: 'XII', group: 'JR', tier: 'JUNIOR', labelEn: 'XII (12th Std)', labelMr: 'इयत्ता १२ वी (XII)' },
  { key: 'FY', group: 'UG', tier: 'SENIOR', labelEn: 'FY', labelMr: 'प्रथम वर्ष (FY)' },
  { key: 'SY', group: 'UG', tier: 'SENIOR', labelEn: 'SY', labelMr: 'द्वितीय वर्ष (SY)' },
  { key: 'TY', group: 'UG', tier: 'SENIOR', labelEn: 'TY', labelMr: 'तृतीय वर्ष (TY)' },
  { key: 'PG1', group: 'PG', tier: 'SENIOR', labelEn: 'PG Part I', labelMr: 'पदव्युत्तर भाग १ (PG Part I)' },
  { key: 'PG2', group: 'PG', tier: 'SENIOR', labelEn: 'PG Part II', labelMr: 'पदव्युत्तर भाग २ (PG Part II)' }
];
var STRENGTH_FUNDING = [
  { key: 'GRANT', colPart: 'Grant' },
  { key: 'NONGRANT', colPart: 'NonGrant' }
];
var DEPT_STRENGTH_EXTRA_HEADERS = [
  'Academic_Year',
  'Department_Code',
  'FY_Total',
  'SY_Total',
  'TY_Total',
  'PG1_Total',
  'PG2_Total',
  'Total_Staff_Planned',
  'Record_Type',
  'Work_Draft_JSON',
  'XI_Total',
  'XII_Total',
  'Junior_Students_Grant',
  'Junior_Students_NonGrant',
  'Junior_Students_Total',
  'Senior_Students_Grant',
  'Senior_Students_NonGrant',
  'Senior_Students_Total',
  'Senior_Only_Ratio',
  'Senior_Only_Ratio_After',
  'Is_Locked',
  'Locked_Timestamp',
  'Locked_By_Hod'
];

/**
 * Header row for Department_Strength. Readers look columns up by header name.
 */
function getDepartmentStrengthHeaders_() {
  var headers = ['Record_ID', 'Timestamp', 'HOD_Name', 'Department', 'Has_Practicals', 'Funding_Type'];
  for (var l = 0; l < STRENGTH_LEVELS.length; l++) {
    for (var f = 0; f < STRENGTH_FUNDING.length; f++) {
      var prefix = STRENGTH_LEVELS[l].key + '_' + STRENGTH_FUNDING[f].colPart + '_';
      headers.push(prefix + 'Students', prefix + 'Practical_Batches', prefix + 'Batch_Strength');
    }
  }
  return headers.concat([
    'Total_Students_Grant',
    'Total_Students_NonGrant',
    'Total_Students',
    'Total_Practical_Batches',
    'Staff_Available',
    'Additional_Staff_Required',
    'Staff_Student_Ratio',
    'Ratio_After_Additional_Staff',
    'Remarks',
    'Language_Used',
    'Submitted_By_User',
    'Status',
    'Strength_JSON'
  ], DEPT_STRENGTH_EXTRA_HEADERS);
}

var SHEET_NAMES = {
  CONFIG: 'Config',
  HOD_MAP: 'HOD_Department_Map',
  EMPLOYEE_MASTER: 'Employee_Master',
  WORK_ACTIVITIES: 'Work_Activities',
  SUBMISSIONS: 'Work_Submissions',
  SUBMISSION_DETAILS: 'Submission_Activity_Details',
  DEPT_STRENGTH: 'Department_Strength',
  DEPT_SUMMARY: 'Department_Master_Summary',
  HOD_CREDENTIALS: 'HOD_Credentials',
  DEFAULT_SOURCE_RESPONSES: 'Form responses 1'
};

/**
 * Adds an admin menu inside Google Sheets for non-technical maintenance.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('SP College Admin')
    .addItem('Initialize / Verify All Sheets', 'setupSpreadsheet')
    .addItem('Sync Employees from Form Responses', 'syncEmployeesMenuAction')
    .addItem('Reset HOD Map to Latest PDF List', 'syncHodMapMenuAction')
    .addItem('Sync HOD Login Credentials', 'syncHodCredentialsMenuAction')
    .addItem('Refresh Web App Cache', 'invalidateAppCacheMenuAction')
    .addToUi();
}

/**
 * Menu wrapper for ensuring every active HOD has a login PIN row in HOD_Credentials.
 */
function syncHodCredentialsMenuAction() {
  var ss = getWorkbook_();
  var sheet = ensureHodCredentialsSheet_(ss);
  invalidateAppCache();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Verified HOD_Credentials (' + (sheet.getLastRow() - 1) + ' HOD accounts).',
    'HOD Credentials Synced',
    5
  );
}

/**
 * Menu wrapper for resetting HOD_Department_Map to the current seed list.
 */
function syncHodMapMenuAction() {
  var ss = getWorkbook_();
  var sheet = ensureHodMapSheet_(ss, true);
  invalidateAppCache();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Updated HOD_Department_Map (' + (sheet.getLastRow() - 1) + ' entries).',
    'HOD Map Updated',
    5
  );
}

/**
 * Menu wrapper for syncing employees with UI toast feedback.
 */
function syncEmployeesMenuAction() {
  var ss = getWorkbook_();
  var count = syncEmployeesFromFormResponses_(ss);
  invalidateAppCache();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Synced ' + count + ' employee records into Employee_Master.',
    'Sync Complete',
    5
  );
}

/**
 * Menu wrapper for clearing script cache.
 */
function invalidateAppCacheMenuAction() {
  invalidateAppCache();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Web App cache refreshed. Latest sheet data will load immediately.',
    'Cache Refreshed',
    4
  );
}

/**
 * Initializes all required admin sheets idempotently without overwriting existing submissions.
 * Safe to run multiple times.
 */
function setupSpreadsheet() {
  var ss = getWorkbook_();
  ensureConfigSheet_(ss);
  ensureHodMapSheet_(ss);
  var empSheet = ensureEmployeeMasterSheet_(ss);
  ensureWorkActivitiesSheet_(ss);
  ensureSubmissionsSheet_(ss);
  ensureSubmissionDetailsSheet_(ss);
  ensureDepartmentStrengthSheet_(ss);
  ensureDepartmentSummarySheet_(ss);
  ensureHodCredentialsSheet_(ss);

  if (empSheet.getLastRow() <= 1) {
    syncEmployeesFromFormResponses_(ss);
  }
  if (typeof syncDepartmentSummarySheet_ === 'function') {
    syncDepartmentSummarySheet_(ss);
  }

  invalidateAppCache();
  return {
    ok: true,
    message: 'All sheets initialized successfully.'
  };
}

/**
 * Ensures required sheets exist during runtime if the script has not been manually initialized yet.
 * Does not overwrite existing admin-edited data.
 */
function ensureWorkbookReady_(ss) {
  var required = [
    SHEET_NAMES.CONFIG,
    SHEET_NAMES.HOD_MAP,
    SHEET_NAMES.EMPLOYEE_MASTER,
    SHEET_NAMES.WORK_ACTIVITIES,
    SHEET_NAMES.SUBMISSIONS,
    SHEET_NAMES.SUBMISSION_DETAILS,
    SHEET_NAMES.DEPT_STRENGTH,
    SHEET_NAMES.DEPT_SUMMARY,
    SHEET_NAMES.HOD_CREDENTIALS
  ];
  var missing = required.some(function(name) {
    return !ss.getSheetByName(name);
  });
  if (missing) {
    setupSpreadsheet();
  }
}

/**
 * Creates or retrieves a sheet and formats its header row if empty.
 * @private
 */
function getOrCreateSheetWithHeaders_(ss, title, headers, headerBg) {
  var sheet = ss.getSheetByName(title);
  if (!sheet) {
    sheet = ss.insertSheet(title);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange
      .setFontWeight('bold')
      .setBackground(headerBg || '#7A1C24')
      .setFontColor('#FFFFFF')
      .setWrap(true)
      .setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 32);
  }
  return sheet;
}

/**
 * Ensures the Config sheet exists and populates default settings if empty.
 * @private
 */
function ensureConfigSheet_(ss) {
  var headers = ['Key', 'Value', 'Description'];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.CONFIG, headers, '#5B161C');
  var defaults = [
    ['INSTITUTION_NAME_EN', "Shikshana Prasaraka Mandali's Sir Parashurambhau College, Pune (Empowered Autonomous)", 'Institution header in English'],
    ['INSTITUTION_NAME_MR', 'शिक्षण प्रसारक मंडळीचे सर परशुरामभाऊ महाविद्यालय, पुणे (अधिकारप्रदत्त स्वायत्त)', 'Institution header in Marathi'],
    ['APP_TITLE_EN', 'Employee Work Distribution Management System', 'Application title in English'],
    ['APP_TITLE_MR', 'कर्मचारी कार्य वाटप व्यवस्थापन प्रणाली', 'Application title in Marathi'],
    ['SOURCE_RESPONSES_SHEET', SHEET_NAMES.DEFAULT_SOURCE_RESPONSES, 'Source Google Form responses tab for Employee_Master sync'],
    ['MAX_WEEKLY_HOURS', '100', 'Maximum allowed Weekly / Regular working hours (per activity & total)'],
    ['MAX_SESSIONAL_HOURS', '0', 'Maximum allowed Sessional / Annual hours (0 = No limit)'],
    ['MIN_TOTAL_HOURS', '0.5', 'Minimum required total working hours per submission'],
    ['ALLOW_ZERO_ACTIVITY_HOURS', 'TRUE', 'Allow 0 hours on individual activities as long as total meets MIN_TOTAL_HOURS'],
    ['DUPLICATE_CHECK_MODE', 'PER_PERIOD', 'PER_PERIOD prevents duplicate submission for same Biometric + Department + Work Period; NONE disables'],
    ['DEFAULT_WORK_PERIOD', 'Weekly / Regular Cycle', 'Default internal work period label'],
    ['DEFAULT_ACADEMIC_YEAR', '2026-27', 'Default academic year for departmental strength & tracking'],
    ['ACADEMIC_YEAR_OPTIONS', '2025-26,2026-27,2027-28', 'Comma-separated academic years selectable in HOD dashboard'],
    ['RECENT_SUBMISSIONS_LIMIT', '25', 'Number of recent submissions shown in the history drawer']
  ];

  if (sheet.getLastRow() <= 1) {
    sheet.getRange(2, 1, defaults.length, 3).setValues(defaults);
    sheet.autoResizeColumns(1, 3);
    return sheet;
  }

  // Upgrade existing Config sheet with MAX_WEEKLY_HOURS / MAX_SESSIONAL_HOURS if missing
  var existing = sheet.getDataRange().getValues();
  var keyRow = {};
  for (var i = 1; i < existing.length; i++) {
    var k = normalizeSpaces_(existing[i][0]);
    if (k) keyRow[k] = i;
  }
  var toAppend = [];
  var upsertKeys = { MAX_WEEKLY_HOURS: '100', MAX_SESSIONAL_HOURS: '0' };
  for (var d = 0; d < defaults.length; d++) {
    var defKey = defaults[d][0];
    if (!keyRow.hasOwnProperty(defKey)) {
      toAppend.push(defaults[d]);
    } else if (upsertKeys.hasOwnProperty(defKey)) {
      // Keep existing if user customized, only ensure it exists
    }
  }
  if (toAppend.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, 3).setValues(toAppend);
  }
  return sheet;
}

/**
 * Ensures HOD_Department_Map exists and seeds rows from the provided HOD PDF
 * plus administrative/section tabs present in the employee sheet.
 * @private
 */
function computeDefaultHodPinMap_(seedRows) {
  var names = {};
  var order = [];
  for (var i = 0; i < seedRows.length; i++) {
    if (String(seedRows[i][8] || 'TRUE').trim().toUpperCase() === 'FALSE') continue;
    var n = normalizeSpaces_(seedRows[i][2]);
    if (n && !names[n]) {
      names[n] = true;
      order.push(n);
    }
  }
  order.sort(function(a, b) { return a.localeCompare(b); });
  var map = {};
  for (var j = 0; j < order.length; j++) {
    map[order[j]] = String(4101 + j);
  }
  return map;
}

/**
 * Ensures HOD_Department_Map exists and seeds rows with HOD_PINs right beside HOD_Name,
 * preserving custom rows and admin-edited PINs cleanly.
 * @private
 */
function ensureHodMapSheet_(ss, forceReset) {
  var headers = [
    'Mapping_ID',
    'Sr_No',
    'HOD_Name',
    'HOD_PINs',
    'HOD_Role_Designation',
    'Department_Name',
    'Department_Name_MR',
    'Sheet_Department_Aliases',
    'Authority_Group',
    'Is_Active'
  ];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.HOD_MAP, headers, '#7A1C24');
  var seedRows = getHodSeedData_();
  var defaultPins = computeDefaultHodPinMap_(seedRows);

  // Read any existing admin-edited PINs from HOD_Department_Map or HOD_Credentials before rebuilding
  var existingPinByHod = {};
  var credSheet = ss.getSheetByName(SHEET_NAMES.HOD_CREDENTIALS);
  if (credSheet && credSheet.getLastRow() > 1) {
    var cVals = credSheet.getDataRange().getValues();
    for (var c = 1; c < cVals.length; c++) {
      var cHod = normalizeSpaces_(cVals[c][1]);
      var cPin = String(cVals[c][4] === undefined || cVals[c][4] === null ? '' : cVals[c][4]).replace(/^'/, '').trim();
      if (cHod && cPin) existingPinByHod[cHod] = cPin;
    }
  }

  var existing = sheet.getLastRow() > 1 ? sheet.getDataRange().getValues() : [];
  var existingHeaders = sheet.getLastColumn() > 0 ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(normalizeSpaces_) : [];
  var eIdx = {};
  for (var eh = 0; eh < existingHeaders.length; eh++) {
    if (existingHeaders[eh]) eIdx[existingHeaders[eh]] = eh;
  }
  var ePinCol = eIdx.HOD_PINs !== undefined ? eIdx.HOD_PINs : (eIdx.HOD_PIN !== undefined ? eIdx.HOD_PIN : -1);
  if (ePinCol >= 0) {
    var eHodCol = eIdx.HOD_Name !== undefined ? eIdx.HOD_Name : 2;
    for (var p = 1; p < existing.length; p++) {
      var pHod = normalizeSpaces_(existing[p][eHodCol]);
      var pVal = String(existing[p][ePinCol] === undefined || existing[p][ePinCol] === null ? '' : existing[p][ePinCol]).replace(/^'/, '').trim();
      if (pHod && pVal) existingPinByHod[pHod] = pVal;
    }
  }

  var expandedSeeds = [];
  for (var s = 0; s < seedRows.length; s++) {
    var sr = seedRows[s];
    var pinVal = existingPinByHod[sr[2]] || defaultPins[sr[2]] || String(4101 + s);
    expandedSeeds.push([
      sr[0], sr[1], sr[2], "'" + pinVal, sr[3], sr[4], sr[5], sr[6], sr[7], sr[8]
    ]);
  }

  if (existing.length > 1 && !forceReset) {
    var seedById = {};
    for (var sb = 0; sb < expandedSeeds.length; sb++) {
      seedById[expandedSeeds[sb][0]] = expandedSeeds[sb];
    }
    var removedIds = {
      'HOD-008': true,
      'HOD-009': true,
      'HOD-010': true,
      'HOD-011': true
    };
    var customRows = [];
    var hasPinHeader = ePinCol >= 0;

    for (var i = 1; i < existing.length; i++) {
      var er = existing[i];
      var id = normalizeSpaces_(er[0]);
      if (!id || removedIds[id] || seedById[id]) continue;
      if (hasPinHeader) {
        var r2 = er.slice(0, headers.length);
        while (r2.length < headers.length) r2.push('');
        var custHod = normalizeSpaces_(r2[2]);
        var custPin = String(r2[ePinCol] || '').replace(/^'/, '').trim() || existingPinByHod[custHod] || String(4150 + customRows.length);
        r2[3] = "'" + custPin;
        customRows.push(r2);
      } else {
        var cName = normalizeSpaces_(er[2]);
        var cPin2 = existingPinByHod[cName] || String(4150 + customRows.length);
        customRows.push([er[0], er[1], er[2], "'" + cPin2, er[3], er[4], er[5], er[6], er[7], er[8]]);
      }
    }

    var finalRows = expandedSeeds.concat(customRows);
    sheet.clearContents();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#7A1C24')
      .setFontColor('#FFFFFF')
      .setWrap(true)
      .setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 32);
    sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
    sheet.autoResizeColumns(1, headers.length);
    return sheet;
  }

  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#7A1C24')
    .setFontColor('#FFFFFF')
    .setWrap(true)
    .setVerticalAlignment('middle');
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 32);
  sheet.getRange(2, 1, expandedSeeds.length, headers.length).setValues(expandedSeeds);
  sheet.autoResizeColumns(1, headers.length);
  return sheet;
}

/**
 * Ensures Employee_Master exists with structured columns (including In_Time and Out_Time).
 * Upgrades header in place if needed (clearing old rows so setupSpreadsheet re-syncs cleanly).
 * @private
 */
function ensureEmployeeMasterSheet_(ss) {
  var headers = [
    'Employee_Record_ID',
    'Employee_Name',
    'Department',
    'Raw_Sheet_Department',
    'Biometric_No',
    'Raw_Designation',
    'Work_Category',
    'Employment_Type',
    'Gender',
    'Email',
    'In_Time',
    'Out_Time',
    'Source_Row',
    'Is_Active',
    'Notes'
  ];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.EMPLOYEE_MASTER, headers, '#7A1C24');
  var existingHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var hasInTime = existingHeader.some(function(h) { return normalizeSpaces_(h) === 'In_Time'; });
  if (!hasInTime) {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#7A1C24')
      .setFontColor('#FFFFFF')
      .setWrap(true)
      .setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Ensures Work_Activities exists and seeds exact activities from the Work Distribution PDF.
 * @private
 */
function ensureWorkActivitiesSheet_(ss) {
  var headers = [
    'Activity_ID',
    'Work_Category',
    'Work_Category_MR',
    'Section_Type',
    'Section_Label_EN',
    'Section_Label_MR',
    'Display_Order',
    'Activity_EN',
    'Activity_MR',
    'Session_Ref',
    'Is_Active'
  ];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.WORK_ACTIVITIES, headers, '#7A1C24');
  if (sheet.getLastRow() > 1) {
    // Append any seed activities added since the sheet was first filled; existing rows are left untouched
    var existingIds = {};
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().forEach(function(r) {
      existingIds[normalizeSpaces_(r[0])] = true;
    });
    var missing = getWorkActivitiesSeedData_().filter(function(r) {
      return !existingIds[r[0]];
    });
    if (missing.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, missing.length, headers.length).setValues(missing);
    }
    return sheet;
  }

  var rows = getWorkActivitiesSeedData_();
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sheet.autoResizeColumns(1, headers.length);
  return sheet;
}

/**
 * Ensures Work_Submissions (append-only master submission log) exists.
 * @private
 */
function ensureSubmissionsSheet_(ss) {
  var headers = [
    'Submission_ID',
    'Timestamp',
    'Work_Period',
    'HOD_Name',
    'HOD_Role',
    'Department',
    'Employee_Record_ID',
    'Employee_Name',
    'Biometric_No',
    'Raw_Designation',
    'Work_Category',
    'Regular_Hours_Total',
    'Sessional_Hours_Total',
    'Total_Working_Hours',
    'Activity_Breakdown_Text',
    'Activity_Breakdown_JSON',
    'Remarks',
    'Language_Used',
    'Submitted_By_User',
    'Status',
    'In_Time',
    'Out_Time',
    'Cleaning_Work'
  ];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.SUBMISSIONS, headers, '#1E3A5F');
  ensureTrailingHeaders_(sheet, ['In_Time', 'Out_Time', 'Cleaning_Work'], 20, '#1E3A5F');
  return sheet;
}

/**
 * Ensures Submission_Activity_Details (append-only normalized activity hours) exists.
 * @private
 */
function ensureSubmissionDetailsSheet_(ss) {
  var headers = [
    'Detail_ID',
    'Submission_ID',
    'Timestamp',
    'Work_Period',
    'HOD_Name',
    'Department',
    'Employee_Name',
    'Biometric_No',
    'Raw_Designation',
    'Work_Category',
    'Section_Type',
    'Activity_ID',
    'Activity_EN',
    'Activity_MR',
    'Hours',
    'In_Time',
    'Out_Time'
  ];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.SUBMISSION_DETAILS, headers, '#1E3A5F');
  ensureTrailingHeaders_(sheet, ['In_Time', 'Out_Time'], 15, '#1E3A5F');
  return sheet;
}

/**
 * Ensures Department_Strength (append-only one-time student strength & staffing) exists.
 * @private
 */
function ensureDepartmentStrengthSheet_(ss) {
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.DEPT_STRENGTH, getDepartmentStrengthHeaders_(), '#2E5E3A');
  ensureTrailingHeaders_(sheet, DEPT_STRENGTH_EXTRA_HEADERS, 61, '#2E5E3A');
  return sheet;
}

/**
 * Ensures Department_Master_Summary (executive formatted 1-row-per-department overview) exists.
 * @private
 */
function ensureDepartmentSummarySheet_(ss) {
  var headers = [
    'Dept_Code',
    'Department',
    'HOD_Name',
    'Academic_Year',
    'Submission_Status',
    'Lock_Status',
    'Last_Updated',
    'XI_Grant',
    'XI_NonGrant',
    'XI_Total',
    'XII_Grant',
    'XII_NonGrant',
    'XII_Total',
    'Junior_Total',
    'FY_Grant',
    'FY_NonGrant',
    'FY_Total',
    'SY_Grant',
    'SY_NonGrant',
    'SY_Total',
    'TY_Grant',
    'TY_NonGrant',
    'TY_Total',
    'PG_Part_I_Grant',
    'PG_Part_I_NonGrant',
    'PG_Part_I_Total',
    'PG_Part_II_Grant',
    'PG_Part_II_NonGrant',
    'PG_Part_II_Total',
    'Senior_Total',
    'Total_Grant_Students',
    'Total_NonGrant_Students',
    'Department_Grand_Total',
    'Has_Practicals',
    'Total_Practical_Batches',
    'Staff_Available',
    'Additional_Staff_Required',
    'Total_Consolidated_Staff',
    'Senior_Only_Ratio',
    'Senior_Only_Ratio_After',
    'Junior_Plus_Senior_Ratio',
    'Junior_Plus_Senior_Ratio_After',
    'Work_Submissions_Count',
    'Total_Assigned_Hours'
  ];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.DEPT_SUMMARY, headers, '#5B161C');
  var existingHeader = sheet.getLastColumn() > 0 ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
  var hasLockStatus = existingHeader.some(function(h) { return normalizeSpaces_(h) === 'Lock_Status'; });
  if (!hasLockStatus) {
    sheet.clearContents();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#5B161C')
      .setFontColor('#FFFFFF')
      .setWrap(true)
      .setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 32);
  }
  return sheet;
}

/**
 * Ensures HOD_Credentials exists and seeds unique per-HOD Access PINs without overwriting existing entries.
 * Admins can inspect or edit Access_PIN and Authorized_Email directly in Google Sheets.
 * @private
 */
function ensureHodCredentialsSheet_(ss) {
  var headers = [
    'Credential_ID',
    'HOD_Name',
    'HOD_Role',
    'Departments',
    'Access_PIN',
    'Authorized_Email',
    'Last_Login_At',
    'Is_Active'
  ];
  var sheet = getOrCreateSheetWithHeaders_(ss, SHEET_NAMES.HOD_CREDENTIALS, headers, '#1E3A5F');
  var hodSheet = ss.getSheetByName(SHEET_NAMES.HOD_MAP);
  var hodRows = [];
  var hIdx = { name: 2, pin: -1, role: 3, dept: 4, active: 8 };
  if (hodSheet && hodSheet.getLastRow() > 1) {
    var rawHodAll = hodSheet.getDataRange().getValues();
    var hHeads = rawHodAll[0].map(normalizeSpaces_);
    var hMap = {};
    for (var hh = 0; hh < hHeads.length; hh++) {
      if (hHeads[hh]) hMap[hHeads[hh]] = hh;
    }
    hIdx.name = hMap.HOD_Name !== undefined ? hMap.HOD_Name : 2;
    hIdx.pin = hMap.HOD_PINs !== undefined ? hMap.HOD_PINs : (hMap.HOD_PIN !== undefined ? hMap.HOD_PIN : -1);
    hIdx.role = hMap.HOD_Role_Designation !== undefined ? hMap.HOD_Role_Designation : (hIdx.pin >= 0 ? 4 : 3);
    hIdx.dept = hMap.Department_Name !== undefined ? hMap.Department_Name : (hIdx.pin >= 0 ? 5 : 4);
    hIdx.active = hMap.Is_Active !== undefined ? hMap.Is_Active : (hIdx.pin >= 0 ? 9 : 8);
    hodRows = rawHodAll.slice(1);
  } else {
    hodRows = getHodSeedData_();
  }

  // Build unique active HOD directory
  var hodGroups = {};
  var hodOrder = [];
  for (var i = 0; i < hodRows.length; i++) {
    var r = hodRows[i];
    if (String(r[hIdx.active] || 'TRUE').trim().toUpperCase() === 'FALSE') continue;
    var name = normalizeSpaces_(r[hIdx.name]);
    var pinInMap = hIdx.pin >= 0 ? String(r[hIdx.pin] === undefined || r[hIdx.pin] === null ? '' : r[hIdx.pin]).replace(/^'/, '').trim() : '';
    var role = normalizeSpaces_(r[hIdx.role]);
    var dept = normalizeSpaces_(r[hIdx.dept]);
    if (!name) continue;
    if (!hodGroups[name]) {
      hodGroups[name] = { name: name, role: role, pin: pinInMap, depts: [] };
      hodOrder.push(name);
    } else if (!hodGroups[name].pin && pinInMap) {
      hodGroups[name].pin = pinInMap;
    }
    if (dept && hodGroups[name].depts.indexOf(dept) === -1) {
      hodGroups[name].depts.push(dept);
    }
  }
  hodOrder.sort(function(a, b) { return a.localeCompare(b); });

  var existingVals = sheet.getLastRow() > 1 ? sheet.getDataRange().getValues() : [];
  var existingByHod = {};
  for (var e = 1; e < existingVals.length; e++) {
    var hName = normalizeSpaces_(existingVals[e][1]);
    if (hName) existingByHod[hName] = e + 1;
  }

  var toAppend = [];
  for (var h = 0; h < hodOrder.length; h++) {
    var hodName = hodOrder[h];
    var info = hodGroups[hodName];
    var resolvedPin = info.pin || String(4101 + h);
    if (existingByHod[hodName]) {
      if (info.pin) {
        var rNum = existingByHod[hodName];
        var curCredPin = String(existingVals[rNum - 1][4] || '').replace(/^'/, '').trim();
        if (curCredPin !== info.pin) {
          sheet.getRange(rNum, 5).setValue("'" + info.pin);
        }
      }
      continue;
    }
    var credId = 'HODAUTH-' + String(h + 1).padStart(3, '0');
    toAppend.push([
      credId,
      info.name,
      info.role,
      info.depts.join(', '),
      "'" + resolvedPin,
      '',
      '',
      'TRUE'
    ]);
  }
  if (toAppend.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, headers.length).setValues(toAppend);
    sheet.autoResizeColumns(1, headers.length);
  }
  return sheet;
}

/**
 * Safely appends missing trailing columns to existing sheets without shifting old rows.
 * @private
 */
function ensureTrailingHeaders_(sheet, extraHeaders, baseColCount, headerBg) {
  var lastCol = sheet.getLastColumn();
  var row1 = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  var existingSet = {};
  for (var i = 0; i < row1.length; i++) {
    var colName = normalizeSpaces_(row1[i]);
    if (colName) existingSet[colName] = true;
  }
  var nextCol = Math.max(lastCol, baseColCount || 0) + 1;
  for (var e = 0; e < extraHeaders.length; e++) {
    if (!existingSet[extraHeaders[e]]) {
      sheet.getRange(1, nextCol, 1, 1)
        .setValue(extraHeaders[e])
        .setFontWeight('bold')
        .setBackground(headerBg || '#1E3A5F')
        .setFontColor('#FFFFFF')
        .setWrap(true)
        .setVerticalAlignment('middle');
      nextCol++;
    }
  }
}

/**
 * Reads employee rows dynamically from "Form responses 1" and populates Employee_Master.
 * Never hardcodes employee names or biometric numbers.
 * Preserves traceability to source rows and flags duplicate/superseded test entries cleanly.
 * @private
 */
function syncEmployeesFromFormResponses_(ss) {
  var config = readConfigMapDirect_(ss);
  var sourceName = config.SOURCE_RESPONSES_SHEET || SHEET_NAMES.DEFAULT_SOURCE_RESPONSES;
  var sourceSheet = ss.getSheetByName(sourceName);
  if (!sourceSheet || sourceSheet.getLastRow() <= 1) {
    return 0;
  }

  var empSheet = ensureEmployeeMasterSheet_(ss);
  var rawValues = sourceSheet.getDataRange().getValues();
  if (rawValues.length <= 1) return 0;

  var headers = rawValues[0].map(function(h) { return String(h || '').trim(); });
  var colIdx = detectResponseColumns_(headers);
  var deptAliasMap = buildDepartmentAliasLookup_(ss);

  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';

  // First pass: collect normalized candidate rows and detect December (real rollout) names
  var decNames = {};
  var parsed = [];
  for (var r = 1; r < rawValues.length; r++) {
    var row = rawValues[r];
    var empName = normalizeSpaces_(row[colIdx.name]);
    var rawDept = normalizeSpaces_(row[colIdx.dept]);
    var bio = normalizeSpaces_(row[colIdx.bio]);
    var rawDesig = normalizeSpaces_(row[colIdx.desig]);
    if (!empName && !rawDept && !bio) continue;

    var tsVal = row[colIdx.timestamp];
    var isNovemberTest = isNovember2026Entry_(tsVal);
    var nameKey = empName.toUpperCase();
    if (!isNovemberTest && nameKey) {
      decNames[nameKey] = r + 1;
    }

    var canonicalDept = deptAliasMap[rawDept.toLowerCase()] || rawDept;
    var workCategory = resolveWorkCategory_(bio, rawDesig, canonicalDept);

    parsed.push({
      sourceRow: r + 1,
      tsVal: tsVal,
      isNovemberTest: isNovemberTest,
      email: normalizeSpaces_(row[colIdx.email]),
      rawDept: rawDept,
      canonicalDept: canonicalDept,
      empName: empName,
      nameKey: nameKey,
      bio: bio,
      rawDesig: rawDesig,
      workCategory: workCategory,
      empType: normalizeSpaces_(row[colIdx.empType]),
      gender: colIdx.gender >= 0 ? normalizeSpaces_(row[colIdx.gender]) : '',
      inTime: formatSheetTimeTo24h_(colIdx.inTime >= 0 ? row[colIdx.inTime] : '', tz),
      outTime: formatSheetTimeTo24h_(colIdx.outTime >= 0 ? row[colIdx.outTime] : '', tz)
    });
  }

  var seenUnique = {};
  var outputRows = [];
  for (var i = 0; i < parsed.length; i++) {
    var item = parsed[i];
    var uniqueKey = [
      item.nameKey,
      item.canonicalDept.toLowerCase(),
      item.bio.toLowerCase()
    ].join('|');

    var isActive = 'TRUE';
    var notes = '';

    if (item.isNovemberTest && decNames[item.nameKey]) {
      isActive = 'FALSE';
      notes = 'Superseded Nov 2026 test entry; active record at source row ' + decNames[item.nameKey];
    } else if (seenUnique[uniqueKey]) {
      isActive = 'FALSE';
      notes = 'Exact duplicate of source row ' + seenUnique[uniqueKey];
    } else {
      seenUnique[uniqueKey] = item.sourceRow;
    }

    var recId = 'EMP-' + String(i + 1).padStart(3, '0');
    outputRows.push([
      recId,
      item.empName,
      item.canonicalDept,
      item.rawDept,
      item.bio ? "'" + item.bio : '',
      item.rawDesig,
      item.workCategory,
      item.empType,
      item.gender,
      item.email,
      item.inTime ? "'" + item.inTime : '',
      item.outTime ? "'" + item.outTime : '',
      item.sourceRow,
      isActive,
      notes
    ]);
  }

  // Clear existing rows below header in Employee_Master before writing synced master list
  var lastRow = empSheet.getLastRow();
  if (lastRow > 1) {
    empSheet.getRange(2, 1, lastRow - 1, empSheet.getLastColumn()).clearContent();
  }
  if (outputRows.length > 0) {
    empSheet.getRange(2, 1, outputRows.length, outputRows[0].length).setValues(outputRows);
    empSheet.autoResizeColumns(1, outputRows[0].length);
  }
  return outputRows.length;
}

/**
 * Detects column indices in Form responses 1 by header prefix/keywords.
 * @private
 */
function detectResponseColumns_(headers) {
  function findCol(patterns, fallback) {
    for (var i = 0; i < headers.length; i++) {
      var h = headers[i].toLowerCase();
      for (var p = 0; p < patterns.length; p++) {
        if (h.indexOf(patterns[p]) !== -1) return i;
      }
    }
    return fallback;
  }
  return {
    timestamp: findCol(['timestamp'], 0),
    email: findCol(['email'], 1),
    dept: findCol(['विभाग', 'department'], 2),
    name: findCol(['कर्मचाऱ्याचे पूर्ण नाव', 'employee name'], 3),
    bio: findCol(['बायोमेट्रिक', 'biometric'], 4),
    desig: findCol(['पदनाम', 'designation'], 5),
    empType: findCol(['नेमणूक प्रकार', 'permanent'], 6),
    inTime: findCol(['कामावर येण्याची वेळ', 'in time'], 8),
    outTime: findCol(['कामावरून जाण्याची वेळ', 'out time'], 9),
    gender: findCol(['gender'], -1)
  };
}

/**
 * Formats Date/string time values from Google Sheets into 24h HH:mm for HTML time inputs.
 * @private
 */
function formatSheetTimeTo24h_(val, tz) {
  if (!val && val !== 0) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz || 'Asia/Kolkata', 'HH:mm');
  }
  var s = normalizeSpaces_(val);
  if (!s) return '';
  var m12 = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)$/i);
  if (m12) {
    var h = parseInt(m12[1], 10);
    var mins = m12[2];
    var mer = m12[3].toUpperCase();
    if (mer === 'PM' && h < 12) h += 12;
    if (mer === 'AM' && h === 12) h = 0;
    return String(h).padStart(2, '0') + ':' + mins;
  }
  var m24 = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (m24) {
    var hh = parseInt(m24[1], 10);
    if (hh >= 0 && hh <= 23) {
      return String(hh).padStart(2, '0') + ':' + m24[2];
    }
  }
  return '';
}

/**
 * Identifies Nov 2026 pre-rollout test entries (25/11/2026 - 26/11/2026).
 * @private
 */
function isNovember2026Entry_(tsVal) {
  if (tsVal instanceof Date && !isNaN(tsVal.getTime())) {
    return tsVal.getFullYear() === 2026 && tsVal.getMonth() === 10; // Month 10 = November
  }
  var s = String(tsVal || '');
  return s.indexOf('/11/2026') !== -1 || s.indexOf('2026-11-') !== -1;
}

/**
 * Maps raw employee designation + department to one of the 8 work categories.
 */
/**
 * Person-specific job type overrides, keyed by Biometric No.
 * The designation label stays as recorded; only the work category (and so the activities) changes.
 */
var PERSON_CATEGORY_OVERRIDES = {
  // Bharat Shidhappa Gadekar — Estate Officer, Administration Office: works as Clerk
  '80111': 'Office Clerk',
  // Ravindra Jayram Joshi — recorded as Lab Attendant, Accounts: works as Peon
  '4061': 'Office Peon'
};

/**
 * Returns the work category for an employee: person override first, else designation mapping.
 * @private
 */
function resolveWorkCategory_(biometricNo, rawDesignation, department) {
  var bioKey = normalizeSpaces_(biometricNo);
  if (bioKey && PERSON_CATEGORY_OVERRIDES[bioKey]) {
    return PERSON_CATEGORY_OVERRIDES[bioKey];
  }
  return mapDesignationToCategory_(rawDesignation, department);
}

/**
 * Lab / science departments. A Peon or Clerk posted in one of these departments does the lab work
 * (Peon -> Lab Attendant duties, Clerk -> Lab Assistant duties); their designation label stays unchanged.
 * Office / administrative peons and clerks outside these departments keep their original categories.
 */
var LAB_DEPARTMENTS = [
  'botany',
  'chemistry',
  'computer science',
  'electronics',
  'geography',
  'mathematics',
  'physics',
  'psychology',
  'zoology',
  'biotechnology',
  'microbiology',
  'statistics'
];

function mapDesignationToCategory_(rawDesignation, department) {
  var d = normalizeSpaces_(rawDesignation).toLowerCase();
  var dept = normalizeSpaces_(department).toLowerCase();
  var isLabDept = LAB_DEPARTMENTS.indexOf(dept) !== -1;

  // Everyone in the Examination department does examination work (label stays as recorded)
  if (dept === 'examination') {
    return 'Examination Staff';
  }
  if (d === 'system administrator' || d === 'system admin') {
    return 'System Administrator';
  }
  // Peons / attendants posted in the Library do Library Attendant work (label stays as recorded)
  if (dept === 'library' && (d === 'peon' || d === 'office peon' || d === 'lab attendant')) {
    return 'Library Attendant';
  }

  // Departmental Peon / Clerk in a lab department -> lab duties (label stays Peon / Clerk)
  if (isLabDept && (d === 'peon' || d === 'office peon')) {
    return 'Lab Attendant';
  }
  if (isLabDept && (d === 'clerk' || d === 'junior clerk' || d === 'senior clerk' || d === 'head clerk')) {
    return 'Lab Assistant';
  }

  if (
    d === 'peon' ||
    d === 'office peon' ||
    d === 'girls hostel peon' ||
    d === 'hostel peon' ||
    d === 'gymkhana peon'
  ) {
    return 'Office Peon';
  }
  if (d === 'lab attendant') {
    return 'Lab Attendant';
  }
  if (d === 'lab assistant') {
    return 'Lab Assistant';
  }
  if (d === 'library attendant') {
    return 'Library Attendant';
  }
  if (
    d === 'clerk' ||
    d === 'junior clerk' ||
    d === 'senior clerk' ||
    d === 'head clerk' ||
    d === 'library clerk' ||
    d === 'office clerk'
  ) {
    if (d === 'library clerk' || dept === 'library') {
      return 'Library Clerk';
    }
    return 'Office Clerk';
  }
  return 'Other (Not Mapped)';
}

/**
 * Builds department alias lookup from HOD_Department_Map.
 * @private
 */
function buildDepartmentAliasLookup_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.HOD_MAP);
  var lookup = {};
  if (!sheet || sheet.getLastRow() <= 1) return lookup;

  var rows = sheet.getDataRange().getValues();
  var headers = rows[0].map(normalizeSpaces_);
  var idx = {};
  for (var h = 0; h < headers.length; h++) {
    if (headers[h]) idx[headers[h]] = h;
  }
  var deptCol = idx.Department_Name !== undefined ? idx.Department_Name : 4;
  var aliasCol = idx.Sheet_Department_Aliases !== undefined ? idx.Sheet_Department_Aliases : 6;

  for (var i = 1; i < rows.length; i++) {
    var canonical = normalizeSpaces_(rows[i][deptCol]);
    var aliases = String(rows[i][aliasCol] || '').split(',');
    if (canonical) {
      lookup[canonical.toLowerCase()] = canonical;
    }
    for (var a = 0; a < aliases.length; a++) {
      var alias = normalizeSpaces_(aliases[a]);
      if (alias) {
        lookup[alias.toLowerCase()] = canonical;
      }
    }
  }
  return lookup;
}

/**
 * Seed data from the provided HOD PDF (Sir Parashurambhau College, Pune)
 * plus administrative sections present in the employee database.
 * @private
 */
function getHodSeedData_() {
  return [
    // Top Leadership / Multi-Department Authorities (Updated HOD PDF Page 1)
    ['HOD-001', '1', 'Dr. Ramdas Kolekar', 'Vice Principal, Arts Faculty & HOD', 'Marathi', 'मराठी', 'Marathi', 'Vice Principal & HOD', 'TRUE'],
    ['HOD-002', '1', 'Dr. Ramdas Kolekar', 'Vice Principal, Arts Faculty & HOD', 'Political Science', 'राज्यशास्त्र', 'Political Science,Pol. Sci', 'Vice Principal & HOD', 'TRUE'],
    ['HOD-003', '1', 'Dr. Ramdas Kolekar', 'Vice Principal, Arts Faculty & HOD', 'History', 'इतिहास', 'History', 'Vice Principal & HOD', 'TRUE'],
    ['HOD-004', '1', 'Dr. Ramdas Kolekar', 'Vice Principal, Arts Faculty & HOD', 'German', 'जर्मन', 'German', 'Vice Principal & HOD', 'TRUE'],
    ['HOD-005', '1', 'Dr. Ramdas Kolekar', 'Vice Principal, Arts Faculty & HOD', 'Vice Principal Arts office', 'उपप्राचार्य कार्यालय (कला)', 'Vice Principal Arts office', 'Vice Principal & HOD', 'TRUE'],
    ['HOD-006', '2', 'Prof. Dr. Pravin Mhaske', 'Vice Principal, Science Faculty & HOD', 'Electronics', 'इलेक्ट्रॉनिक्स', 'Electronics', 'Vice Principal & HOD', 'TRUE'],
    ['HOD-007', '2', 'Prof. Dr. Pravin Mhaske', 'Vice Principal, Science Faculty & HOD', 'Vice Principal Science office', 'उपप्राचार्य कार्यालय (विज्ञान)', 'Vice Principal Science office', 'Vice Principal & HOD', 'TRUE'],
    ['HOD-012', '7', 'Prof. Dr. Nitin Pagar', 'C.O.E', 'Examination', 'परीक्षा विभाग', 'Examination', 'Examination', 'TRUE'],

    // Department HODs (Updated HOD PDF Pages 1-2, Sr. No 1-23)
    ['HOD-013', 'HOD-1', 'Prof. Dr. Vidya Avachat', 'HOD', 'Sociology', 'समाजशास्त्र', 'Sociology', 'HOD', 'TRUE'],
    ['HOD-014', 'HOD-2', 'Prof. Dr. Gorakh Thorat', 'HOD', 'Hindi', 'हिंदी', 'Hindi', 'HOD', 'TRUE'],
    ['HOD-042', 'HOD-3', 'Prof. Dr. Pravin Ransure', 'HOD', 'Economics', 'अर्थशास्त्र', 'Economics', 'HOD', 'TRUE'],
    ['HOD-015', 'HOD-4', 'Prof. Dr. Bharati Balte', 'HOD', 'Sanskrit', 'संस्कृत', 'Sanskrit', 'HOD', 'TRUE'],
    ['HOD-016', 'HOD-5', 'Prof. Dr. Meenakshi Gokhale', 'HOD', 'Psychology', 'मानसशास्त्र', 'Psychology', 'HOD', 'TRUE'],
    ['HOD-017', 'HOD-6', 'Dr. Smital Pawar', 'HOD', 'English', 'इंग्रजी', 'English', 'HOD', 'TRUE'],
    ['HOD-018', 'HOD-7', 'Shri. Ranjit Chamle', 'HOD', 'Physical Education', 'शारीरिक शिक्षण', 'Physical Education', 'HOD', 'TRUE'],
    ['HOD-019', 'HOD-8', 'Dr. Rekha Sherkar', 'HOD', 'Philosophy', 'तत्त्वज्ञान', 'Philosophy', 'HOD', 'TRUE'],
    ['HOD-020', 'HOD-9', 'Prof. Dr. Sunita Jadhav', 'HOD', 'Zoology', 'प्राणिशास्त्र', 'Zoology', 'HOD', 'TRUE'],
    ['HOD-021', 'HOD-10', 'Dr. Rasika Torane', 'HOD', 'Chemistry', 'रसायनशास्त्र', 'Chemistry', 'HOD', 'TRUE'],
    ['HOD-022', 'HOD-11', 'Prof. Dr. Nitin Mundhe', 'HOD', 'Geography', 'भूगोल', 'Geography', 'HOD', 'TRUE'],
    ['HOD-023', 'HOD-12', 'Dr. Geetanjali Phatak', 'HOD', 'Mathematics', 'गणित', 'Mathematics', 'HOD', 'TRUE'],
    ['HOD-024', 'HOD-13', 'Prof. Dr. Anil Garje', 'HOD', 'Physics', 'भौतिकशास्त्र', 'Physics', 'HOD', 'TRUE'],
    ['HOD-025', 'HOD-14', 'Prof. Dr. Govind Dhulgande', 'HOD', 'Botany', 'वनस्पतीशास्त्र', 'Botany', 'HOD', 'TRUE'],
    ['HOD-026', 'HOD-15', 'Smt. Tai Turkunde', 'HOD', 'Statistics', 'सांख्यिकी', 'Statistics', 'HOD', 'TRUE'],
    ['HOD-027', 'HOD-16', 'Prof. Dr. Ramdas Gadage', 'HOD', 'Business Economics and Banking', 'व्यवसाय अर्थशास्त्र व बँकिंग', 'Business Economics and Banking', 'HOD', 'TRUE'],
    ['HOD-028', 'HOD-17', 'Dr. Dipraj Sankla', 'HOD', 'Commerce', 'वाणिज्य', 'Commerce,COMMERCE', 'HOD', 'TRUE'],
    ['HOD-029', 'HOD-18', 'Shri. Pramod Chandanshive', 'HOD', 'Computer Science', 'संगणकशास्त्र', 'Computer Science', 'HOD', 'TRUE'],
    ['HOD-030', 'HOD-19', 'Dr. Shilpa Kulkarni', 'HOD', 'B.B.A', 'बी.बी.ए. (BBA)', 'B.B.A,BBA', 'HOD', 'TRUE'],
    ['HOD-031', 'HOD-20', 'Dr. Poojadevi Sharma', 'HOD', 'Biotechnology', 'जैवप्रौद्योगिकी', 'Biotechnology', 'HOD', 'TRUE'],
    ['HOD-032', 'HOD-21', 'Dr. Pallavi Umraji', 'HOD', 'Microbiology', 'सूक्ष्मजीवशास्त्र', 'Microbiology', 'HOD', 'TRUE'],
    ['HOD-033', 'HOD-22', 'Dr. Mrunal Risbud', 'Vice Principal Science and Rector', 'Girls Hostel', 'मुलींचे वसतिगृह', 'Girls Hostel,Hostel Girls,Hostel', 'Vice Principal Science and Rector', 'TRUE'],
    ['HOD-034', 'HOD-23', 'Shri. Nitin Rakh', 'Vice Principal Commerce and Rector', 'Boys Hostel', 'मुलांचे वसतिगृह', 'Boys Hostel,Hostel Boys', 'Vice Principal Commerce and Rector', 'TRUE'],

    // Additional Departments present in Employee Sheet (editable in HOD_Department_Map)
    ['HOD-035', 'SEC-1', 'Section Head - Administration', 'Administrative Authority', 'Administration', 'प्रशासन', 'Administration,Administration Office', 'Administration', 'TRUE'],
    ['HOD-036', 'SEC-2', 'Section Head - Accounts', 'Accounts Authority', 'Accounts', 'लेखा विभाग', 'Accounts', 'Administration', 'TRUE'],
    ['HOD-037', 'SEC-3', 'Section Head - Library', 'Librarian / Library Authority', 'Library', 'ग्रंथालय', 'Library', 'Library', 'TRUE'],
    ['HOD-038', 'SEC-4', 'Section Head - Principal Office', 'Principal Office Authority', 'Principal Office', 'प्राचार्य कार्यालय', 'Principal Office', 'Administration', 'TRUE'],
    ['HOD-039', 'SEC-5', 'Section Head - Vice Principal Jr. College', 'Vice Principal (Jr. College)', 'Vice Principal Jr College office', 'उपप्राचार्य कार्यालय (कनिष्ठ महाविद्यालय)', 'Vice Principal Jr College office', 'Vice Principal', 'TRUE'],
    ['HOD-040', 'SEC-6', 'Section Head - Vocational', 'Vocational Coordinator', 'Vocational', 'व्यावसायिक अभ्यासक्रम विभाग', 'Vocational', 'Academic Section', 'TRUE'],
    ['HOD-041', 'SEC-7', 'Section Head - Civil Service', 'Civil Service Coordinator', 'Civil Service', 'नागरी सेवा विभाग', 'Civil Service', 'Academic Section', 'TRUE']
  ];
}

/**
 * Exact bilingual work activities extracted from the Work Distribution PDF (Sessions 1-6).
 * @private
 */
function getWorkActivitiesSeedData_() {
  var REG_EN = 'Regular / Weekly Duties';
  var REG_MR = 'नियमित / साप्ताहिक कामे';
  var SES_EN = 'Sessional / Annual Duties';
  var SES_MR = 'सत्रनिहाय / वार्षिक कामे';

  return [
    // 1. Office Peon (Session 1)
    ['OP-01', 'Office Peon', 'कार्यालय परिचर', 'Regular', REG_EN, REG_MR, 1,
      'Opening and closing the office and classrooms',
      'कार्यालय व वर्गखोल्या उघडणे / बंद करणे', 'Session 1', 'TRUE'],
    ['OP-02', 'Office Peon', 'कार्यालय परिचर', 'Regular', REG_EN, REG_MR, 2,
      'Maintaining cleanliness of office tables and chairs',
      'कार्यालयातील टेबल, खुर्च्या स्वच्छता राखणे', 'Session 1', 'TRUE'],
    ['OP-03', 'Office Peon', 'कार्यालय परिचर', 'Regular', REG_EN, REG_MR, 3,
      'Assisting in office work',
      'कार्यालयीन कामकाजात सहाय्य करणे', 'Session 1', 'TRUE'],
    ['OP-04', 'Office Peon', 'कार्यालय परिचर', 'Regular', REG_EN, REG_MR, 4,
      'Tea and meal service',
      'चहा व भोजना', 'Session 1', 'TRUE'],

    // 2. Lab Attendant (Session 2 + Session 2a)
    ['LA-01', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Regular', REG_EN, REG_MR, 1,
      'Opening and closing the department / laboratory',
      'विभाग / प्रयोगशाळा उघडणे / बंद करणे', 'Session 2', 'TRUE'],
    ['LA-02', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Regular', REG_EN, REG_MR, 2,
      'Carrying out necessary preparation for practical experiments',
      'प्रात्यक्षिक प्रयोगांसाठी आवश्यक पूर्वतयारी करणे', 'Session 2', 'TRUE'],
    ['LA-03', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Regular', REG_EN, REG_MR, 3,
      'Distributing equipment and materials to students',
      'उपकरणे व साहित्य विद्यार्थ्यांना वितरित करणे', 'Session 2', 'TRUE'],
    ['LA-04', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Regular', REG_EN, REG_MR, 4,
      'Assisting during practical sessions',
      'प्रात्यक्षिक दरम्यान सहाय्य करणे', 'Session 2', 'TRUE'],
    ['LA-05', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Regular', REG_EN, REG_MR, 5,
      'Maintaining cleanliness and neatness of the laboratory',
      'प्रयोगशाळेची स्वच्छता व नीटनेटकेपणा राखणे', 'Session 2', 'TRUE'],
    ['LA-06', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Regular', REG_EN, REG_MR, 6,
      'Performing department-related office work',
      'विभागाशी संबंधित कार्यालयीन कामकाज पार पाडणे', 'Session 2', 'TRUE'],
    ['LA-07', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Regular', REG_EN, REG_MR, 7,
      'Tea and meal service',
      'चहा व भोजना', 'Session 2', 'TRUE'],
    ['LA-08', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Sessional', SES_EN, SES_MR, 8,
      'Preparation and technical assistance for practical examinations',
      'प्रात्यक्षिक परीक्षांसाठी पूर्वतयारी व तांत्रिक सहाय्य', 'Session 2a', 'TRUE'],
    ['LA-09', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Sessional', SES_EN, SES_MR, 9,
      'Laboratory material & stock management (organizing chemicals, glassware, equipment and other materials)',
      'प्रयोगशाळा साहित्य व साठा व्यवस्थापन (रसायने, काचसामान, उपकरणे व इतर साहित्याचा साठा व्यवस्थित ठेवणे)', 'Session 2a', 'TRUE'],
    ['LA-10', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Sessional', SES_EN, SES_MR, 10,
      'Laboratory safety & maintenance (safe disposal of chemicals and hazardous waste as per SOP; proper care of lab equipment and materials)',
      'प्रयोगशाळा सुरक्षा व देखभाल (रसायने व घातक कचऱ्याची निर्धारित कार्यपद्धतीनुसार सुरक्षित विल्हेवाट लावणे; प्रयोगशाळेतील उपकरणे व साहित्याची योग्य निगा राखणे)', 'Session 2a', 'TRUE'],
    ['LA-11', 'Lab Attendant', 'प्रयोगशाळा परिचर', 'Sessional', SES_EN, SES_MR, 11,
      'Office & administrative work (assisting in annual stock verification and updating records; lab-related office work; other academic and administrative duties assigned by HOD)',
      'कार्यालयीन व प्रशासकीय कामकाज (वार्षिक साठा पडताळणी व संबंधित नोंदी अद्ययावत करण्यास सहाय्य करणे; प्रयोगशाळेशी संबंधित आवश्यक कार्यालयीन कामकाज; विभागप्रमुखांनी वेळोवेळी सोपविलेली इतर शैक्षणिक व प्रशासकीय कामे)', 'Session 2a', 'TRUE'],

    // 3. Lab Assistant (Session 3 + Session 3a)
    ['LS-01', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Regular', REG_EN, REG_MR, 1,
      'Practical preparation & technical assistance (preparing required chemicals, solutions, equipment & materials; assisting teachers during practical sessions; providing required materials to students)',
      'प्रात्यक्षिकांची पूर्वतयारी व तांत्रिक सहाय्य (प्रात्यक्षिकांसाठी आवश्यक रसायने, द्रावणे, उपकरणे व साहित्य यांची पूर्वतयारी करणे; प्रात्यक्षिक सत्रादरम्यान शिक्षकांना आवश्यक तांत्रिक सहाय्य करणे; विद्यार्थ्यांना आवश्यक साहित्य उपलब्ध करून देणे)', 'Session 3', 'TRUE'],
    ['LS-02', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Regular', REG_EN, REG_MR, 2,
      'Laboratory material & stock management (organizing stock of chemicals, glassware & equipment; updating stock registers & records; maintaining equipment; assisting in preparing purchase indents)',
      'प्रयोगशाळा साहित्य व साठा व्यवस्थापन (रसायने, काचसामान, उपकरणे व इतर साहित्याचा साठा व्यवस्थित ठेवणे; साठा नोंदवही व संबंधित अभिलेख अद्ययावत ठेवणे; उपकरणांची देखभाल व सुस्थिती राखणे; खरेदीसाठी मागणीपत्र तयार करण्यास सहाय्य करणे)', 'Session 3', 'TRUE'],
    ['LS-03', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Regular', REG_EN, REG_MR, 3,
      'Laboratory safety, cleanliness & maintenance (maintaining lab cleanliness & safety; safe disposal of chemicals & hazardous waste as per SOP; proper care of equipment & materials)',
      'प्रयोगशाळा सुरक्षा, स्वच्छता व देखभाल (प्रयोगशाळेतील स्वच्छता व सुरक्षितता राखण्यास सहाय्य करणे; रसायने व घातक कचऱ्याची निर्धारित कार्यपद्धतीनुसार सुरक्षित विल्हेवाट लावणे; उपकरणे व साहित्याची योग्य निगा राखणे)', 'Session 3', 'TRUE'],
    ['LS-04', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Regular', REG_EN, REG_MR, 4,
      'Office & administrative work (assisting in annual stock verification & updating records; lab-related office work; other academic & administrative duties assigned by HOD)',
      'कार्यालयीन व प्रशासकीय कामकाज (वार्षिक साठा पडताळणी व संबंधित नोंदी अद्ययावत करण्यास सहाय्य करणे; प्रयोगशाळेशी संबंधित आवश्यक कार्यालयीन कामकाज पार पाडणे; विभागप्रमुखांनी वेळोवेळी सोपविलेली इतर शैक्षणिक व प्रशासकीय कामे)', 'Session 3', 'TRUE'],
    ['LS-05', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Regular', REG_EN, REG_MR, 5,
      'Tea and meal service',
      'चहा व भोजना', 'Session 3', 'TRUE'],
    ['LS-06', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Sessional', SES_EN, SES_MR, 6,
      'Preparation and technical assistance for practical examinations (Sessional / Annual)',
      'प्रात्यक्षिक परीक्षांसाठी पूर्वतयारी व तांत्रिक सहाय्य (सत्रनिहाय / वार्षिक)', 'Session 3a', 'TRUE'],
    ['LS-07', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Sessional', SES_EN, SES_MR, 7,
      'Laboratory material and stock management (Sessional / Annual)',
      'प्रयोगशाळा साहित्य व साठा व्यवस्थापन (सत्रनिहाय / वार्षिक)', 'Session 3a', 'TRUE'],
    ['LS-08', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Sessional', SES_EN, SES_MR, 8,
      'Examination-related work',
      'परीक्षा विषयक कामकाज', 'Session 3a', 'TRUE'],
    ['LS-09', 'Lab Assistant', 'प्रयोगशाळा सहाय्यक', 'Sessional', SES_EN, SES_MR, 9,
      'Office & ancillary duties (preparing documents for purchase of chemicals, equipment & materials; other academic & administrative duties assigned by HOD)',
      'कार्यालयीन व इतर अनुषंगिक कामे (रसायने, उपकरणे व साहित्याच्या खरेदीसंबंधी आवश्यक कागदपत्रे तयार करणे; विभागप्रमुखांनी वेळोवेळी सोपविलेली इतर शैक्षणिक व प्रशासकीय कामे पार पाडणे)', 'Session 3a', 'TRUE'],

    // 4. Library Attendant (Session 4)
    ['LIBA-01', 'Library Attendant', 'ग्रंथालय परिचर', 'Regular', REG_EN, REG_MR, 1,
      'Opening and closing the library',
      'ग्रंथालय उघडणे व बंद करणे', 'Session 4', 'TRUE'],
    ['LIBA-02', 'Library Attendant', 'ग्रंथालय परिचर', 'Regular', REG_EN, REG_MR, 2,
      'Cleaning and dusting books',
      'पुस्तकांची स्वच्छता करणे', 'Session 4', 'TRUE'],
    ['LIBA-03', 'Library Attendant', 'ग्रंथालय परिचर', 'Regular', REG_EN, REG_MR, 3,
      'Cleaning tables and chairs in the reading room',
      'वाचन कक्षातील टेबल व खुर्च्यांची स्वच्छता करणे', 'Session 4', 'TRUE'],
    ['LIBA-04', 'Library Attendant', 'ग्रंथालय परिचर', 'Regular', REG_EN, REG_MR, 4,
      'Maintaining entry/exit register of library visitors',
      'ग्रंथालयाच्या येणाऱ्या-जाणाऱ्या व्यक्तींची नोंद ठेवणे', 'Session 4', 'TRUE'],
    ['LIBA-05', 'Library Attendant', 'ग्रंथालय परिचर', 'Regular', REG_EN, REG_MR, 5,
      'Distributing Identity Cards (I-Cards)',
      'ओळखपत्रांचे (I-Card) वितरण करणे', 'Session 4', 'TRUE'],
    ['LIBA-06', 'Library Attendant', 'ग्रंथालय परिचर', 'Regular', REG_EN, REG_MR, 6,
      'Assisting in office work',
      'कार्यालयीन कामकाजात सहाय्य करणे', 'Session 4', 'TRUE'],

    // 5. Library Clerk (Session 5)
    ['LIBC-01', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 1,
      'Issuing and returning books (circulation)',
      'पुस्तकांची देवाणघेवाण करणे', 'Session 5', 'TRUE'],
    ['LIBC-02', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 2,
      'Preparing Identity Cards (I-Cards)',
      'ओळखपत्रे तयार करणे', 'Session 5', 'TRUE'],
    ['LIBC-03', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 3,
      'Preparing library membership cards',
      'ग्रंथालय सभासद कार्ड तयार करणे', 'Session 5', 'TRUE'],
    ['LIBC-04', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 4,
      'Entering data and making required entries in the computer system',
      'संगणकीय प्रणालीमध्ये माहिती भरणे व आवश्यक नोंदी करणे', 'Session 5', 'TRUE'],
    ['LIBC-05', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 5,
      'Recording new books in the inward / accession register',
      'आवक नोंदवहीमध्ये नवीन पुस्तकांची नोंद करणे', 'Session 5', 'TRUE'],
    ['LIBC-06', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 6,
      'Classification and arrangement / shelving of books',
      'पुस्तकांचे वर्गीकरण व मांडणी करणे', 'Session 5', 'TRUE'],
    ['LIBC-07', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 7,
      'Performing library-related office work',
      'ग्रंथालयाशी संबंधित कार्यालयीन कामकाज पार पाडणे', 'Session 5', 'TRUE'],
    ['LIBC-08', 'Library Clerk', 'ग्रंथालय लिपिक', 'Regular', REG_EN, REG_MR, 8,
      'Tea and meal service',
      'चहा व भोजना', 'Session 5', 'TRUE'],

    // 6. Office Clerk (Session 6)
    ['OC-01', 'Office Clerk', 'कार्यालयीन लिपिक', 'Regular', REG_EN, REG_MR, 1,
      'Day-to-day office work',
      'दैनंदिन कार्यालयीन कामकाज', 'Session 6', 'TRUE'],
    ['OC-02', 'Office Clerk', 'कार्यालयीन लिपिक', 'Regular', REG_EN, REG_MR, 2,
      'Student and admission-related work',
      'विद्यार्थी व प्रवेशासंबंधी कामकाज', 'Session 6', 'TRUE'],
    ['OC-03', 'Office Clerk', 'कार्यालयीन लिपिक', 'Regular', REG_EN, REG_MR, 3,
      'Examination and academic work',
      'परीक्षा व शैक्षणिक कामकाज', 'Session 6', 'TRUE'],
    ['OC-04', 'Office Clerk', 'कार्यालयीन लिपिक', 'Regular', REG_EN, REG_MR, 4,
      'Records, reports, and administrative work',
      'अभिलेख, अहवाल व प्रशासकीय कामकाज', 'Session 6', 'TRUE'],
    ['OC-05', 'Office Clerk', 'कार्यालयीन लिपिक', 'Regular', REG_EN, REG_MR, 5,
      'Tea and meal service',
      'चहा व भोजना', 'Session 6', 'TRUE'],

    // 7. System Administrator
    ['SA-01', 'System Administrator', 'प्रणाली प्रशासक', 'Regular', REG_EN, REG_MR, 1,
      'ERP management, monitoring & implementation',
      'ERP व्यवस्थापन, देखरेख व अंमलबजावणी', 'System Admin', 'TRUE'],
    ['SA-02', 'System Administrator', 'प्रणाली प्रशासक', 'Regular', REG_EN, REG_MR, 2,
      'Student, faculty & administrative data operations',
      'विद्यार्थी, प्राध्यापक व प्रशासकीय माहितीचे कामकाज', 'System Admin', 'TRUE'],
    ['SA-03', 'System Administrator', 'प्रणाली प्रशासक', 'Regular', REG_EN, REG_MR, 3,
      'Student support & institutional coordination',
      'विद्यार्थी सहाय्य व संस्थात्मक समन्वय', 'System Admin', 'TRUE'],
    ['SA-04', 'System Administrator', 'प्रणाली प्रशासक', 'Regular', REG_EN, REG_MR, 4,
      'Website, social media & digital communication',
      'संकेतस्थळ, समाजमाध्यमे व डिजिटल संवाद', 'System Admin', 'TRUE'],
    ['SA-05', 'System Administrator', 'प्रणाली प्रशासक', 'Regular', REG_EN, REG_MR, 5,
      'Tea and lunch',
      'चहा व भोजन', 'System Admin', 'TRUE'],

    // 8. Examination Staff (everyone in the Examination department)
    ['EX-01', 'Examination Staff', 'परीक्षा विभाग कर्मचारी', 'Regular', REG_EN, REG_MR, 1,
      'Work before examination',
      'परीक्षेपूर्वीचे कामकाज', 'Examination', 'TRUE'],
    ['EX-02', 'Examination Staff', 'परीक्षा विभाग कर्मचारी', 'Regular', REG_EN, REG_MR, 2,
      'Examination work',
      'परीक्षा कालावधीतील कामकाज', 'Examination', 'TRUE'],
    ['EX-03', 'Examination Staff', 'परीक्षा विभाग कर्मचारी', 'Regular', REG_EN, REG_MR, 3,
      'Work after examination',
      'परीक्षेनंतरचे कामकाज', 'Examination', 'TRUE']
  ];
}
