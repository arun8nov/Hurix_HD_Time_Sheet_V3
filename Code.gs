const EXTERNAL_SUMMARY_CONFIG = {
  SPREADSHEET_ID: '1gF1SXav2UYAfygX9ZHR2dTteU5_Pawuoev-5MXtQmqA',
  TAB_NAME: 'Daily_Summary_Records'
};

/**
 * HURIX DIGITAL - ATTENDANCE & PRODUCTIVITY HUB
 * Complete Backend Server Architecture (Code.gs)
 */

const SHEET_NAMES = {
  ATTENDANCE: 'Attendance_Shift_Logs',
  PROJECT_LOGS: 'Project_Task_Logs',
  USER_MASTER: 'User_Master',
  CLIENT_MASTER: 'Client_Project_Master',
  BREAK_LOGS: 'Break_Logs'
};

const PROJECT_LOGS_COLUMNS = [
  'task_log_id', 'log_id', 'date', 'emp_id', 'emp_name', 'email',
  'active_client', 'active_project', 'activity_type',
  'actual_worked_hours', 'attendance_status', 'leave_hours',
  'user_remarks', 'created_at'
];

/**
 * HELPER: Safely migrates/upgrades Project_Task_Logs to the clean 14-column structure.
 * Removes unused legacy columns (including work_start_time/work_end_time) in batch without losing existing rows.
 */
function projectLogsHeadersNeedSync(headers) {
  if (!headers || !headers.length) return true;
  if (headers.length !== PROJECT_LOGS_COLUMNS.length) return true;
  for (var i = 0; i < PROJECT_LOGS_COLUMNS.length; i++) {
    var normActual = String(headers[i] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    var normTarget = PROJECT_LOGS_COLUMNS[i].toLowerCase().replace(/[\s_-]/g, '');
    if (normActual !== normTarget) return true;
  }
  return false;
}

function getScriptTimeZoneSafe(ss) {
  try {
    if (ss && typeof ss.getSpreadsheetTimeZone === 'function') {
      var tz = ss.getSpreadsheetTimeZone();
      if (tz) return tz;
    }
  } catch (e) {}
  try {
    if (typeof Session !== 'undefined' && Session && typeof Session.getScriptTimeZone === 'function') {
      var sTz = Session.getScriptTimeZone();
      if (sTz) return sTz;
    }
  } catch (e2) {}
  return 'Asia/Kolkata';
}

function ensureProjectLogsHeaders(sheet) {
  if (!sheet) return PROJECT_LOGS_COLUMNS.slice();
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) {
    sheet.getRange(1, 1, 1, PROJECT_LOGS_COLUMNS.length).setValues([PROJECT_LOGS_COLUMNS]);
    SpreadsheetApp.flush();
    return PROJECT_LOGS_COLUMNS.slice();
  }

  var lastCol = Math.max(1, sheet.getLastColumn());
  var oldHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  if (!projectLogsHeadersNeedSync(oldHeaders)) return PROJECT_LOGS_COLUMNS.slice();

  // Remap all existing rows safely by column name into PROJECT_LOGS_COLUMNS
  var ss = getSpreadsheet();
  var timeZone = (ss && ss.getSpreadsheetTimeZone()) || Session.getScriptTimeZone() || 'Asia/Kolkata';
  var allData = sheet.getDataRange().getValues();
  var oldMap = getProjectLogsHeaderMap(oldHeaders);

  // Build emp_name lookup from User_Master if old sheet did not have emp_name
  var empNameLookup = {};
  if (oldMap.emp_name === -1 && ss) {
    try {
      var uSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
      if (uSheet && uSheet.getLastRow() > 1) {
        var uVals = uSheet.getDataRange().getValues();
        var uMap = getUserMasterColumnMap(uVals[0]);
        for (var ui = 1; ui < uVals.length; ui++) {
          var uEmp = uMap.emp_id !== -1 ? String(uVals[ui][uMap.emp_id] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '') : '';
          var uNm = uMap.emp_name !== -1 ? String(uVals[ui][uMap.emp_name] || '').trim() : '';
          if (uEmp && uNm) empNameLookup[uEmp] = uNm;
        }
      }
    } catch (ue) {}
  }

  var migratedMatrix = [PROJECT_LOGS_COLUMNS.slice()];
  for (var r = 1; r < allData.length; r++) {
    var src = allData[r];
    var empVal = oldMap.emp_id !== -1 ? String(src[oldMap.emp_id] || '').trim() : '';
    var cleanEmpVal = empVal.toLowerCase().replace(/[^a-z0-9]/g, '');
    var rawLegacyStart = oldMap.work_start_time !== -1 ? src[oldMap.work_start_time] : '';
    var rawCreated = oldMap.created_at !== -1 ? src[oldMap.created_at] : '';
    var resolvedDate = (oldMap.date !== -1 && src[oldMap.date]) ? normalizeDateStr(src[oldMap.date], timeZone) : '';
    if (!resolvedDate) resolvedDate = normalizeDateStr(rawLegacyStart, timeZone) || normalizeDateStr(rawCreated, timeZone);

    var resolvedName = (oldMap.emp_name !== -1 && src[oldMap.emp_name]) ? String(src[oldMap.emp_name]).trim() : (empNameLookup[cleanEmpVal] || '');
    var rawWorked = oldMap.actual_worked_hours !== -1 ? src[oldMap.actual_worked_hours] : '';
    var resolvedWorked = (rawWorked === '' || rawWorked === null || rawWorked === undefined) ? '' : (Number(rawWorked) || 0);
    var rawLeave = oldMap.leave_hours !== -1 ? src[oldMap.leave_hours] : '';
    var resolvedLeave = (rawLeave === '' || rawLeave === null || rawLeave === undefined) ? '' : (Number(rawLeave) || 0);

    migratedMatrix.push([
      oldMap.task_log_id !== -1 ? src[oldMap.task_log_id] : '',
      oldMap.log_id !== -1 ? src[oldMap.log_id] : '',
      resolvedDate,
      oldMap.emp_id !== -1 ? src[oldMap.emp_id] : '',
      resolvedName,
      oldMap.email !== -1 ? src[oldMap.email] : '',
      oldMap.active_client !== -1 ? src[oldMap.active_client] : '',
      oldMap.active_project !== -1 ? src[oldMap.active_project] : '',
      oldMap.activity_type !== -1 ? src[oldMap.activity_type] : '',
      resolvedWorked,
      oldMap.attendance_status !== -1 ? src[oldMap.attendance_status] : '',
      resolvedLeave,
      oldMap.user_remarks !== -1 ? src[oldMap.user_remarks] : '',
      rawCreated
    ]);
  }

  sheet.getRange(1, 1, migratedMatrix.length, PROJECT_LOGS_COLUMNS.length).setValues(migratedMatrix);
  if (lastCol > PROJECT_LOGS_COLUMNS.length) {
    try {
      sheet.deleteColumns(PROJECT_LOGS_COLUMNS.length + 1, lastCol - PROJECT_LOGS_COLUMNS.length);
    } catch (delColErr) {
      try {
        sheet.getRange(1, PROJECT_LOGS_COLUMNS.length + 1, sheet.getMaxColumns() > 0 ? allData.length : 1, lastCol - PROJECT_LOGS_COLUMNS.length).clearContent();
      } catch (cErr) {}
    }
  }
  SpreadsheetApp.flush();
  return PROJECT_LOGS_COLUMNS.slice();
}

function migrateProjectTaskLogsStructure() {
  var ss = getSpreadsheet();
  if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
  var sheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS);
  if (!sheet) return { success: false, message: 'Project_Task_Logs sheet not found.' };
  ensureProjectLogsHeaders(sheet);
  return { success: true, columns: PROJECT_LOGS_COLUMNS, message: 'Project_Task_Logs migrated cleanly to ' + PROJECT_LOGS_COLUMNS.length + ' columns.' };
}

/**
 * HELPER: Normalizes any date value (Date object, ISO string, DD-MM-YYYY, DD/MM/YYYY, YYYY/MM/DD) into 'yyyy-MM-dd' ISO string format.
 */
function normalizeDateStr(raw, timeZone) {
  if (!raw) return '';
  timeZone = timeZone || getScriptTimeZoneSafe();
  if (raw instanceof Date) {
    if (isNaN(raw.getTime())) return '';
    return Utilities.formatDate(raw, timeZone, 'yyyy-MM-dd');
  }
  var s = String(raw).trim();
  if (!s) return '';

  // Case 1: YYYY-MM-DD or YYYY/MM/DD (e.g., "2026-08-04" or "2026/08/04 10:30:00")
  var ymdMatch = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (ymdMatch) {
    var y = ymdMatch[1];
    var m = ymdMatch[2].length === 1 ? '0' + ymdMatch[2] : ymdMatch[2];
    var d = ymdMatch[3].length === 1 ? '0' + ymdMatch[3] : ymdMatch[3];
    return y + '-' + m + '-' + d;
  }

  // Case 2: DD-MM-YYYY or DD/MM/YYYY (e.g., "04-08-2026" or "4/8/2026")
  var dmyMatch = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  if (dmyMatch) {
    var d = dmyMatch[1].length === 1 ? '0' + dmyMatch[1] : dmyMatch[1];
    var m = dmyMatch[2].length === 1 ? '0' + dmyMatch[2] : dmyMatch[2];
    var y = dmyMatch[3];
    return y + '-' + m + '-' + d;
  }

  // Case 3: Standard JS Date string parse fallback
  try {
    var dt = new Date(s);
    if (!isNaN(dt.getTime())) {
      return Utilities.formatDate(dt, timeZone, 'yyyy-MM-dd');
    }
  } catch(e) {}

  return s.length >= 10 ? s.substring(0, 10) : '';
}

/**
 * EXACT WORK ACTIVITIES REQUIRED ACROSS SYSTEM (Includes Support)
 */
const ALLOWED_ACTIVITIES = [
  'Production',
  'Support',
  'Client Meeting',
  'Internal Meeting',
  'Training (Material Go-Through)',
  'Idle',
  'Down Time'
];

/**
 * Normalizes any activity string to one of the allowed activities
 */
function normalizeActivityType(raw) {
  if (!raw) return 'Production';
  var s = String(raw).trim();
  for (var i = 0; i < ALLOWED_ACTIVITIES.length; i++) {
    if (ALLOWED_ACTIVITIES[i].toLowerCase() === s.toLowerCase()) {
      return ALLOWED_ACTIVITIES[i];
    }
  }
  var lower = s.toLowerCase();
  if (lower.indexOf('support') !== -1) return 'Support';
  if (lower.indexOf('client meet') !== -1) return 'Client Meeting';
  if (lower.indexOf('internal meet') !== -1 || lower.indexOf('meeting') !== -1) return 'Internal Meeting';
  if (lower.indexOf('train') !== -1 || lower.indexOf('upskill') !== -1 || lower.indexOf('material') !== -1 || lower.indexOf('bench') !== -1) return 'Training (Material Go-Through)';
  if (lower.indexOf('idle') !== -1 || lower.indexOf('waiting') !== -1 || lower.indexOf('allocation') !== -1) return 'Idle';
  if (lower.indexOf('downtime') !== -1 || lower.indexOf('down time') !== -1) return 'Down Time';
  return 'Production';
}

/**
 * Calculates start and end dates and label for day, week, and month periods
 */
function getDateRangeForPeriod(targetDateStr, period, timeZone) {
  timeZone = timeZone || getScriptTimeZoneSafe();
  var normalized = normalizeDateStr(targetDateStr, timeZone) || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  var parts = normalized.split('-');
  var y = parseInt(parts[0], 10);
  var m = parseInt(parts[1], 10) - 1;
  var d = parseInt(parts[2], 10);
  var dt = new Date(y, m, d);

  if (period === 'week') {
    var dayOfWeek = dt.getDay(); // 0 is Sunday, 1 is Monday
    var diffToMonday = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
    var monday = new Date(y, m, d + diffToMonday);
    var sunday = new Date(y, m, d + diffToMonday + 6);
    return {
      startDate: Utilities.formatDate(monday, timeZone, 'yyyy-MM-dd'),
      endDate: Utilities.formatDate(sunday, timeZone, 'yyyy-MM-dd'),
      label: 'Week: ' + Utilities.formatDate(monday, timeZone, 'dd MMM') + ' - ' + Utilities.formatDate(sunday, timeZone, 'dd MMM yyyy')
    };
  } else if (period === 'month') {
    var firstDay = new Date(y, m, 1);
    var lastDay = new Date(y, m + 1, 0);
    return {
      startDate: Utilities.formatDate(firstDay, timeZone, 'yyyy-MM-dd'),
      endDate: Utilities.formatDate(lastDay, timeZone, 'yyyy-MM-dd'),
      label: Utilities.formatDate(firstDay, timeZone, 'MMMM yyyy')
    };
  } else {
    // 'day'
    return {
      startDate: normalized,
      endDate: normalized,
      label: Utilities.formatDate(dt, timeZone, 'EEE, dd MMM yyyy')
    };
  }
}

/**
 * Returns the active Spreadsheet object
 */
function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Serves the HTML Web App interface
 */
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');
  template.userRole = 'User';
  template.userEmail = '';
  template.empName = '';
  template.empId = '';

  return template.evaluate()
    .setTitle('Hurix Digital - Attendance & Productivity Hub')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper to include HTML sub-files cleanly
 */
function include(filename) {
  try {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
  } catch (err) {
    Logger.log('Include file missing: ' + filename + '. Error: ' + err.toString());
    return '<!-- Sub-file ' + filename + ' not found in Apps Script project -->';
  }
}

/**
 * HELPER: Safely converts any sheet cell value (especially Date) into a Apps Script
 * google.script.run JSON-serializable primitive so responses never collapse to null.
 */
function getScriptCacheSafe() {
  try {
    return (typeof CacheService !== 'undefined' && CacheService.getScriptCache) ? CacheService.getScriptCache() : null;
  } catch (e) {
    return null;
  }
}

function invalidateClientMasterCache() {
  var cache = getScriptCacheSafe();
  if (!cache) return;
  try { cache.remove('cm_master_v1'); } catch (e) {}
}

function invalidateUserProfileCache(empId, email) {
  var cache = getScriptCacheSafe();
  if (!cache) return;
  try {
    cache.remove('u_dir_active_v1');
    if (empId) {
      var eLow = String(empId).trim().toLowerCase();
      cache.remove('u_emp_' + eLow);
      cache.remove('u_emp_' + eLow.replace(/[^a-z0-9]/g, ''));
    }
    if (email) {
      cache.remove('u_mail_' + String(email).trim().toLowerCase());
    }
  } catch (e) {}
}

function findLastContentRowIndex(dataMatrix) {
  if (!dataMatrix || dataMatrix.length === 0) return 0;
  for (var r = dataMatrix.length - 1; r >= 1; r--) {
    var row = dataMatrix[r];
    for (var c = 0; c < row.length; c++) {
      var v = row[c];
      if (v !== null && v !== undefined && String(v).trim() !== '') {
        return r + 1;
      }
    }
  }
  return 1;
}

function writeRowAtLastContent(sheet, dataMatrix, newRow) {
  if (!sheet || !newRow || !newRow.length) return 1;
  var insertRow = findLastContentRowIndex(dataMatrix) + 1;
  if (insertRow < 2) insertRow = Math.max(1, sheet.getLastRow()) + 1;
  sheet.getRange(insertRow, 1, 1, newRow.length).setValues([newRow]);
  return insertRow;
}

function getAttendanceTailData(sheet, maxTailRows) {
  if (!sheet) return { data: [], rowOffset: 0, headers: [] };
  var lastRow = sheet.getLastRow();
  var lastCol = Math.max(1, sheet.getLastColumn());
  if (lastRow === 0) {
    var initHeaders = ensureAttendanceHeaders(sheet);
    return { data: [initHeaders], rowOffset: 0, headers: initHeaders };
  }
  var tailLimit = maxTailRows || 450;
  var data;
  var rowOffset = 0;
  if (lastRow <= tailLimit + 1) {
    data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    rowOffset = 0;
  } else {
    var headersRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var startRow = Math.max(2, lastRow - tailLimit + 1);
    var numRows = lastRow - startRow + 1;
    var tailRows = sheet.getRange(startRow, 1, numRows, lastCol).getValues();
    data = [headersRow].concat(tailRows);
    rowOffset = startRow - 2; // Wait: if startRow=2 -> rowOffset=0 -> row = i + 1 + 0 = i + 1. If startRow=551 -> i=1 is sheet row 551 -> 1 + 1 + 549 = 551!
  }
  // Only append missing attendance headers if row 1 actually lacks them (avoids extra write RPCs)
  if (attendanceHeadersNeedSync(data[0])) {
    var updatedHeaders = ensureAttendanceHeaders(sheet);
    if (updatedHeaders && updatedHeaders.length > data[0].length) {
      var diffCols = updatedHeaders.length - data[0].length;
      data[0] = updatedHeaders;
      for (var r = 1; r < data.length; r++) {
        for (var d = 0; d < diffCols; d++) data[r].push('');
      }
    }
  }
  return { data: data, rowOffset: rowOffset, headers: data[0] };
}

function serializeSheetCell(val, timeZone, isTimeOnly) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    timeZone = timeZone || getScriptTimeZoneSafe();
    if (isTimeOnly) return Utilities.formatDate(val, timeZone, 'HH:mm:ss.SSS');
    // Sheets stores pure time-of-day with year 1899 (epoch Dec 30 1899)
    if (val.getFullYear() < 1970) return Utilities.formatDate(val, timeZone, 'HH:mm:ss.SSS');
    return Utilities.formatDate(val, timeZone, 'yyyy-MM-dd');
  }
  if (typeof val === 'number') {
    return isFinite(val) ? val : '';
  }
  if (typeof val === 'string') return val.trim();
  return String(val);
}

function isUserRowActive(userObj) {
  if (!userObj) return false;
  var raw = userObj.is_active;
  if (raw === undefined || raw === null || raw === '') return true;
  if (raw === false) return false;
  if (raw === true) return true;
  var actVal = String(raw).trim().toUpperCase();
  return (actVal === 'TRUE' || actVal === '1' || actVal === 'ACTIVE' || actVal === 'YES');
}

function stripSensitiveUserFields(userObj) {
  if (!userObj || typeof userObj !== 'object') return userObj;
  var copy = {};
  Object.keys(userObj).forEach(function(k) {
    var norm = String(k || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (norm === 'password' || norm === 'pwd' || norm === 'pass' || norm === 'userpassword' || norm === 'userpwd' || norm === 'loginpassword' || norm === 'passcode' || norm === 'pin') {
      return;
    }
    copy[k] = userObj[k];
  });
  return copy;
}

function buildHeaderKeyMeta(headers) {
  var meta = [];
  if (!headers) return meta;
  for (var i = 0; i < headers.length; i++) {
    var cleanHeader = String(headers[i] || '').trim();
    if (!cleanHeader) {
      meta.push(null);
      continue;
    }
    var lowerKey = cleanHeader.toLowerCase();
    var snakeKey = lowerKey.replace(/[\s-]+/g, '_');
    meta.push({
      raw: cleanHeader,
      lower: lowerKey,
      snake: snakeKey,
      norm: lowerKey.replace(/[\s_-]/g, '')
    });
  }
  return meta;
}

function buildSanitizedRowObjectWithMeta(keyMeta, row, timeZone) {
  var obj = {};
  for (var idx = 0; idx < keyMeta.length; idx++) {
    var km = keyMeta[idx];
    if (!km) continue;
    var val = serializeSheetCell(row[idx], timeZone, false);
    obj[km.raw] = val;
    if (km.lower !== km.raw) obj[km.lower] = val;
    if (km.snake !== km.lower && km.snake !== km.raw) obj[km.snake] = val;
  }
  // Normalize common User_Master / shared variations if canonical snake_case key is absent
  if (!obj.emp_id) obj.emp_id = obj.employee_id || obj.empid || obj.eid || obj.user_emp_id || obj.emp_code || obj.employee_code || '';
  if (!obj.emp_name) obj.emp_name = obj.employee_name || obj.empname || obj.full_name || obj.name || obj.associate || '';
  if (!obj.email) obj.email = obj.user_email || obj.mail || obj.work_email || obj.official_email || obj.email_id || obj.mail_id || obj.email_address || '';
  if (!obj.app_role) obj.app_role = obj.role || obj.user_role || obj.access_role || '';
  if (!obj.default_client) obj.default_client = obj.client || obj.client_name || '';
  if (!obj.default_project) obj.default_project = obj.project || obj.project_name || '';
  if (!obj.default_shift) obj.default_shift = obj.shift || obj.shift_type || '';
  if (obj.is_active === undefined) {
    if (obj.active !== undefined) obj.is_active = obj.active;
    else if (obj.status !== undefined) obj.is_active = obj.status;
  }
  return obj;
}

function buildSanitizedRowObject(headers, row, timeZone) {
  return buildSanitizedRowObjectWithMeta(buildHeaderKeyMeta(headers), row, timeZone);
}

/**
 * CACHED ACTIVE USER DIRECTORY (120s CacheService TTL, stripped of passwords)
 */
function getActiveUsersDirectoryCached(ss, timeZone) {
  var cache = getScriptCacheSafe();
  if (cache) {
    try {
      var cachedJson = cache.get('u_dir_active_v1');
      if (cachedJson) {
        var parsed = JSON.parse(cachedJson);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch (ce) {}
  }

  ss = ss || getSpreadsheet();
  if (!ss) return [];
  var uSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
  if (!uSheet) return [];

  timeZone = timeZone || getScriptTimeZoneSafe(ss);
  var uData = uSheet.getDataRange().getValues();
  var users = [];
  if (uData.length > 1) {
    var keyMeta = buildHeaderKeyMeta(uData[0]);
    var userIndexByKey = {};
    for (var i = 1; i < uData.length; i++) {
      var uObj = stripSensitiveUserFields(buildSanitizedRowObjectWithMeta(keyMeta, uData[i], timeZone));
      if (!uObj.emp_id && !uObj.emp_name && !uObj.email) continue;
      if (!isUserRowActive(uObj)) continue;
      var rawKey = String(uObj.emp_id || uObj.email || uObj.emp_name || '').trim().toLowerCase();
      var cleanKey = rawKey.replace(/[^a-z0-9]/g, '') || rawKey;
      if (userIndexByKey[cleanKey] !== undefined) {
        users[userIndexByKey[cleanKey]] = uObj;
      } else {
        userIndexByKey[cleanKey] = users.length;
        users.push(uObj);
      }
    }
  }
  if (cache && users.length > 0) {
    try {
      var serialized = JSON.stringify(users);
      if (serialized.length < 90000) cache.put('u_dir_active_v1', serialized, 120);
    } catch (ce2) {}
  }
  return users;
}

/**
 * USER LOOKUP & AUTHENTICATION ENGINES
 */
function getUserByEmail(email) {
  if (!email) return null;
  var currentEmail = String(email).trim().toLowerCase();
  if (!currentEmail) return null;

  var cache = getScriptCacheSafe();
  var cacheKey = 'u_mail_' + currentEmail;
  if (cache && cacheKey.length <= 200) {
    try {
      var cachedJson = cache.get(cacheKey);
      if (cachedJson) {
        var parsedUser = JSON.parse(cachedJson);
        if (parsedUser && (parsedUser.email || parsedUser.emp_id)) return parsedUser;
      }
    } catch (ce) {}
  }

  var ss = getSpreadsheet();
  if (!ss) return null;
  var timeZone = getScriptTimeZoneSafe(ss);

  // Fast O(N in-memory / cached) lookup against stripped active user directory
  var dirUsers = getActiveUsersDirectoryCached(ss, timeZone);
  for (var di = 0; di < dirUsers.length; di++) {
    if (String(dirUsers[di].email || '').trim().toLowerCase() === currentEmail) {
      if (cache && cacheKey.length <= 200) {
        try { cache.put(cacheKey, JSON.stringify(dirUsers[di]), 120); } catch (ce2) {}
      }
      return dirUsers[di];
    }
  }

  // Fallback sheet scan (detects inactive accounts or newly pasted uncached rows)
  var sheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return null;

  var headers = data[0];
  var emailIdx = -1;
  for (var h = 0; h < headers.length; h++) {
    var hn = String(headers[h] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (hn === 'email') { emailIdx = h; break; }
  }
  if (emailIdx === -1) {
    for (var h2 = 0; h2 < headers.length; h2++) {
      var hn2 = String(headers[h2] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
      if (hn2 === 'useremail' || hn2 === 'mail' || hn2 === 'workemail' || hn2 === 'officialemail' || hn2 === 'emailid' || hn2 === 'mailid' || hn2 === 'emailaddress') {
        emailIdx = h2;
        break;
      }
    }
  }
  if (emailIdx === -1) return null;

  var keyMeta = buildHeaderKeyMeta(headers);
  var fallbackMatch = null;
  for (var i = 1; i < data.length; i++) {
    var sheetEmail = String(data[i][emailIdx] || '').trim().toLowerCase();
    if (sheetEmail === currentEmail) {
      var candidate = stripSensitiveUserFields(buildSanitizedRowObjectWithMeta(keyMeta, data[i], timeZone));
      if (isUserRowActive(candidate)) {
        if (cache && cacheKey.length <= 200) {
          try { cache.put(cacheKey, JSON.stringify(candidate), 120); } catch (ce3) {}
        }
        return candidate;
      }
      if (!fallbackMatch) fallbackMatch = candidate;
    }
  }
  return fallbackMatch;
}

/**
 * REFRESH USER PROFILE DIRECTLY FROM USER_MASTER TAB
 */
function refreshUserProfile(identifier, fallbackIdentifier) {
  if (!identifier && !fallbackIdentifier) {
    return { success: false, notFound: true, message: 'No user identifier provided.' };
  }
  var user = null;
  if (identifier) {
    user = getUserByEmpId(identifier) || getUserByEmail(identifier);
  }
  if (!user && fallbackIdentifier) {
    user = getUserByEmpId(fallbackIdentifier) || getUserByEmail(fallbackIdentifier);
  }
  if (user) {
    if (!isUserRowActive(user)) {
      return { success: false, inactive: true, message: 'Your account has been deactivated. Contact Admin.' };
    }
    return { success: true, user: stripSensitiveUserFields(user) };
  }
  return { success: false, notFound: true, message: 'Your account has been removed from User_Master. Access revoked.' };
}


/**
 * INITIAL APP DATA LOADER
 */
function getInitialAppData() {
  var activeEmail = '';
  try { activeEmail = Session.getActiveUser().getEmail() || ''; } catch (e) { activeEmail = ''; }
  var user = null;

  if (activeEmail) {
    try {
      var candidate = getUserByEmail(activeEmail);
      if (candidate && isUserRowActive(candidate)) {
        user = stripSensitiveUserFields(candidate);
      }
    } catch (e) { user = null; }
  }

  var activeShift = null;
  if (user && user.emp_id) {
    try { activeShift = getActiveUserShiftState(user.emp_id); } catch (e) { activeShift = null; }
  }

  var clientMaster = [];
  try { clientMaster = getClientMasterData(); } catch (e) { clientMaster = []; }

  return {
    success: true,
    authenticated: Boolean(user),
    user: user,
    activeShift: activeShift,
    activeEmail: activeEmail,
    clientMaster: clientMaster
  };
}

/**
 * AUTHENTICATION: Email or Emp ID & Password
 */
function authenticateUserWithPassword(email, password) {
  try {
    var rawLogin = (email !== null && email !== undefined) ? String(email).trim() : '';
    var rawPwd = (password !== null && password !== undefined) ? String(password) : '';
    if (!rawLogin || !rawPwd.trim()) {
      return { success: false, message: 'Please enter both Email/Employee ID and Password.' };
    }

    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
    if (!sheet) return { success: false, message: 'User database not initialized.' };

    var range = sheet.getDataRange();
    var data = range.getValues();
    if (data.length <= 1) return { success: false, message: 'No registered employees found.' };

    var displayData = [];
    try { displayData = range.getDisplayValues(); } catch (dispErr) { displayData = []; }

    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
    var headers = data[0];
    var emailIdx = -1;
    var empIdIdx = -1;
    var passIdx = -1;
    var activeIdx = -1;

    // Pass 1: exact canonical headers
    for (var h = 0; h < headers.length; h++) {
      var hn = String(headers[h] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
      if (hn === 'email' && emailIdx === -1) emailIdx = h;
      else if (hn === 'empid' && empIdIdx === -1) empIdIdx = h;
      else if (hn === 'password' && passIdx === -1) passIdx = h;
      else if (hn === 'isactive' && activeIdx === -1) activeIdx = h;
    }
    // Pass 2: fallback header aliases
    for (var h2 = 0; h2 < headers.length; h2++) {
      var hn2 = String(headers[h2] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
      if (emailIdx === -1 && (hn2 === 'useremail' || hn2 === 'mail' || hn2 === 'workemail' || hn2 === 'officialemail' || hn2 === 'emailid' || hn2 === 'mailid' || hn2 === 'emailaddress')) emailIdx = h2;
      if (empIdIdx === -1 && (hn2 === 'employeeid' || hn2 === 'eid' || hn2 === 'empcode' || hn2 === 'employeecode' || hn2 === 'empno' || hn2 === 'employeeno' || hn2 === 'staffid' || hn2 === 'userid')) empIdIdx = h2;
      if (passIdx === -1 && (hn2 === 'userpassword' || hn2 === 'pass' || hn2 === 'pwd' || hn2 === 'passcode' || hn2 === 'userpwd' || hn2 === 'loginpassword' || hn2 === 'pin')) passIdx = h2;
      if (activeIdx === -1 && hn2 === 'active') activeIdx = h2;
    }

    if ((emailIdx === -1 && empIdIdx === -1) || passIdx === -1) {
      return { success: false, message: 'User database headers missing email/emp_id or password column.' };
    }

    var cleanInputEmail = rawLogin.toLowerCase();
    var cleanInputAlpha = cleanInputEmail.indexOf('@') === -1 ? cleanInputEmail.replace(/[^a-z0-9]/g, '') : '';
    var cleanInputPass = rawPwd.trim();

    function passwordCellMatches(rawCell, dispCell) {
      var candidates = [];
      if (rawCell !== null && rawCell !== undefined && rawCell !== '') {
        if (rawCell instanceof Date && !isNaN(rawCell.getTime())) {
          candidates.push(Utilities.formatDate(rawCell, timeZone, 'yyyy-MM-dd'));
          candidates.push(Utilities.formatDate(rawCell, timeZone, 'dd-MM-yyyy'));
          candidates.push(Utilities.formatDate(rawCell, timeZone, 'MM-dd-yyyy'));
          candidates.push(Utilities.formatDate(rawCell, timeZone, 'dd/MM/yyyy'));
          candidates.push(Utilities.formatDate(rawCell, timeZone, 'MM/dd/yyyy'));
          candidates.push(Utilities.formatDate(rawCell, timeZone, 'd/M/yyyy'));
          candidates.push(Utilities.formatDate(rawCell, timeZone, 'd-M-yyyy'));
        } else {
          candidates.push(String(rawCell).trim());
        }
      }
      if (dispCell !== null && dispCell !== undefined && dispCell !== '') {
        candidates.push(String(dispCell).trim());
      }
      for (var c = 0; c < candidates.length; c++) {
        if (candidates[c] && (candidates[c] === rawPwd || candidates[c] === cleanInputPass)) {
          return true;
        }
      }
      return false;
    }

    var matchedActiveWrongPass = false;
    var matchedInactive = false;

    for (var i = 1; i < data.length; i++) {
      var rowEmail = emailIdx !== -1 ? String(data[i][emailIdx] || '').trim().toLowerCase() : '';
      var rowEmp = empIdIdx !== -1 ? String(data[i][empIdIdx] || '').trim().toLowerCase() : '';
      var cleanRowEmp = rowEmp.replace(/[^a-z0-9]/g, '');

      var isIdentityMatch = (rowEmail && rowEmail === cleanInputEmail) ||
                            (rowEmp && rowEmp === cleanInputEmail) ||
                            (cleanInputAlpha && cleanRowEmp && cleanRowEmp === cleanInputAlpha);
      if (!isIdentityMatch) continue;

      var rowActive = true;
      if (activeIdx !== -1) {
        var rawActive = data[i][activeIdx];
        if (rawActive === false) {
          rowActive = false;
        } else if (rawActive !== '' && rawActive !== null && rawActive !== undefined) {
          var activeVal = String(rawActive).trim().toUpperCase();
          rowActive = (activeVal === 'TRUE' || activeVal === '1' || activeVal === 'ACTIVE' || activeVal === 'YES' || rawActive === true);
        }
      }

      if (!rowActive) {
        matchedInactive = true;
        continue;
      }

      var dispPass = (displayData[i] && displayData[i][passIdx] !== undefined) ? displayData[i][passIdx] : '';
      if (passwordCellMatches(data[i][passIdx], dispPass)) {
        var userObj = stripSensitiveUserFields(buildSanitizedRowObject(headers, data[i], timeZone));
        var activeShift = null;
        try {
          activeShift = getActiveUserShiftState(userObj.emp_id || userObj.email);
        } catch (shiftErr) {
          Logger.log('Non-fatal getActiveUserShiftState error during login: ' + shiftErr.toString());
        }
        var clientMaster = [];
        try {
          clientMaster = getClientMasterData();
        } catch (cmErr) {
          Logger.log('Non-fatal getClientMasterData error during login: ' + cmErr.toString());
        }
        return {
          success: true,
          user: userObj,
          activeShift: activeShift,
          clientMaster: clientMaster,
          message: 'Authentication successful.'
        };
      } else {
        matchedActiveWrongPass = true;
      }
    }

    if (matchedActiveWrongPass) {
      return { success: false, message: 'Invalid password. Please verify and try again.' };
    }
    if (matchedInactive) {
      return { success: false, message: 'Access Denied: Your account is deactivated. Contact Administrator.' };
    }
    return { success: false, message: 'Email or Employee ID not found in system directory.' };
  } catch (err) {
    Logger.log('authenticateUserWithPassword error: ' + err.toString());
    return { success: false, message: 'Login server error: ' + err.toString() };
  }
}

/**
 * CLIENT & PROJECT MASTER DATA ENGINE
 */
function getClientMasterData() {
  var cache = getScriptCacheSafe();
  if (cache) {
    try {
      var cachedCm = cache.get('cm_master_v1');
      if (cachedCm) {
        var parsedCm = JSON.parse(cachedCm);
        if (Array.isArray(parsedCm) && parsedCm.length > 0) return parsedCm;
      }
    } catch (ce) {}
  }

  var ss = getSpreadsheet();
  if (!ss) return [];
  var sheet = ss.getSheetByName(SHEET_NAMES.CLIENT_MASTER);
  var list = [];
  if (!sheet) return list;

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return list;

  var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
  var headers = data[0];
  var activeIdx = -1;
  for (var h = 0; h < headers.length; h++) {
    var cleanH = String(headers[h] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (cleanH === 'isactive' || cleanH === 'active') activeIdx = h;
  }

  for (var i = 1; i < data.length; i++) {
    if (activeIdx !== -1) {
      var actVal = String(data[i][activeIdx] || 'TRUE').trim().toUpperCase();
      if (actVal !== 'TRUE' && actVal !== '1' && actVal !== 'ACTIVE' && actVal !== 'YES' && data[i][activeIdx] !== true) continue;
    }

    var obj = buildSanitizedRowObject(headers, data[i], timeZone);
    if (!obj.client_name && obj.client) obj.client_name = obj.client;
    if (!obj.project_name && obj.project) obj.project_name = obj.project;

    if (obj.client_name && obj.project_name) {
      list.push(obj);
    }
  }
  if (cache && list.length > 0) {
    try {
      var serialized = JSON.stringify(list);
      if (serialized.length < 90000) cache.put('cm_master_v1', serialized, 120);
    } catch (ce2) {}
  }
  return list;
}

/**
 * SHIFT DEFINITIONS & PRODUCTION HOUR RULES
 * General: 8 hours
 * 1st, Afternoon, 2nd: 7 hours
 */
var SHIFT_TYPES = {
  GENERAL: 'General',
  SHIFT_1ST: '1st',
  AFTERNOON: 'Afternoon',
  SHIFT_2ND: '2nd'
};

var ALLOWED_SHIFTS = ['General', '1st', 'Afternoon', '2nd'];

function normalizeShiftType(shift) {
  if (!shift) return 'General';
  var s = String(shift).trim().toLowerCase();
  if (s === '1st' || s === '1' || s.indexOf('1st') !== -1) return '1st';
  if (s === 'afternoon' || s.indexOf('afternoon') !== -1) return 'Afternoon';
  if (s === '2nd' || s === '2' || s.indexOf('2nd') !== -1) return '2nd';
  return 'General';
}

function getShiftStandardHours(shiftType) {
  var s = normalizeShiftType(shiftType);
  if (s === '1st' || s === 'Afternoon' || s === '2nd') return 7.0;
  return 8.0; // General is 8 hours
}

function hasValidPunchTime(val) {
  if (val === null || val === undefined || val === '') return false;
  if (val instanceof Date) return !isNaN(val.getTime());
  var s = String(val).trim().toUpperCase();
  if (!s || s === '--' || s === '--:--' || s === '--:--:--' || s === '-' || s === 'N/A' || s === 'NA' || s === 'NULL' || s === 'UNDEFINED' || s === 'NOT CLOCKED IN') {
    return false;
  }
  return true;
}

function normalizeLeaveAttendanceCode(rawAttStatus, rawShiftStatus) {
  var att = String(rawAttStatus || '').trim().toUpperCase();
  var sh = String(rawShiftStatus || '').trim().toUpperCase();
  if (att === 'WO' || sh === 'WO' || att.indexOf('WEEK OFF') !== -1 || att.indexOf('WEEKOFF') !== -1) return 'WO';
  if (att === 'HOLIDAY' || sh === 'HOLIDAY' || att === 'HOL') return 'HOLIDAY';
  if (att === 'PL' || att.indexOf('PLANNED LEAVE') !== -1) return 'PL';
  if (att === 'UL' || att.indexOf('UNPLANNED LEAVE') !== -1) return 'UL';
  if (att === 'HL' || att.indexOf('HALF DAY') !== -1 || att.indexOf('HALF-DAY') !== -1 || att === 'HALF_DAY') return 'HL';
  if (att === 'SL' || att.indexOf('SICK LEAVE') !== -1) return 'SL';
  if (att === 'CL' || att.indexOf('CASUAL LEAVE') !== -1) return 'CL';
  if (att === 'EL' || att.indexOf('EARNED LEAVE') !== -1) return 'EL';
  if (att === 'PERMISSION' || att === 'PERM' || att === 'OD' || att.indexOf('PERMISSION') !== -1 || att.indexOf('ON DUTY') !== -1) return 'PERMISSION';
  if (att === 'ABSENT' || sh === 'ABSENT') return 'ABSENT';
  if (att.indexOf('LEAVE') !== -1 || sh === 'LEAVE' || sh === 'ON LEAVE') return 'LEAVE';
  if (sh === 'LEAVE_CLOSED') return 'LEAVE_CLOSED';
  if (att === 'PRESENT' || sh === 'OPEN' || sh === 'CLOSED' || sh === 'AUTO_CLOSED') return 'PRESENT';
  return 'NOT_CLOCKED_IN';
}

function isScheduleOffCode(code, rawShiftStatus) {
  var c = String(code || '').toUpperCase();
  var s = String(rawShiftStatus || '').toUpperCase();
  return c === 'WO' || c === 'HOLIDAY' || s === 'WO' || s === 'HOLIDAY';
}

function isLeaveCodeFullDay(code, rawShiftStatus) {
  var c = String(code || '').toUpperCase();
  var s = String(rawShiftStatus || '').toUpperCase();
  return (
    c === 'PL' || c === 'UL' || c === 'SL' || c === 'CL' || c === 'EL' ||
    c === 'LEAVE' || c === 'LEAVE_CLOSED' || s === 'LEAVE_CLOSED'
  );
}

function isLeaveCodePartialDay(code) {
  var c = String(code || '').toUpperCase();
  return c === 'HL' || c === 'PERMISSION';
}

function parsePositiveHours(val) {
  if (val === null || val === undefined || val === '') return 0;
  var n = Number(val);
  if (!isNaN(n) && isFinite(n) && n > 0 && n <= 24) return n;
  return 0;
}

/**
 * Resolves applicable full-day working hours without assuming fixed 8h if sheet already contains them.
 */
function getApplicableWorkingHours(userObj, attObj) {
  var attHrs = attObj ? (
    parsePositiveHours(attObj.working_hours) ||
    parsePositiveHours(attObj.applicable_working_hours) ||
    parsePositiveHours(attObj.expected_hours) ||
    parsePositiveHours(attObj.shift_duration)
  ) : 0;
  if (attHrs > 0) return Number(attHrs.toFixed(2));

  var userHrs = userObj ? (
    parsePositiveHours(userObj.working_hours) ||
    parsePositiveHours(userObj.applicable_working_hours) ||
    parsePositiveHours(userObj.shift_hours) ||
    parsePositiveHours(userObj.shift_duration)
  ) : 0;
  if (userHrs > 0) return Number(userHrs.toFixed(2));

  var shiftName = (attObj && attObj.shift_type) ? attObj.shift_type : ((userObj && userObj.default_shift) ? userObj.default_shift : 'General');
  return getShiftStandardHours(shiftName);
}

/**
 * Idempotently calculates leave hours from existing attendance/leave fields and applicable working hours.
 * Never double-calculates when leave_hours is already populated on the sheet row.
 */
function resolveAttendanceLeaveHours(userObj, attObj, workedHoursOverride) {
  var applicableHours = getApplicableWorkingHours(userObj, attObj);
  if (!attObj) {
    return {
      isLeave: false, isFullDayLeave: false, isPartialLeave: false, isScheduleOff: false,
      leaveCode: 'NOT_CLOCKED_IN', applicableHours: applicableHours, leaveHours: 0, shouldUpdateSheet: false
    };
  }
  var rawAtt = String(attObj.attendance_status || '').trim().toUpperCase();
  var rawSh = String(attObj.shift_status || '').trim().toUpperCase();
  var code = normalizeLeaveAttendanceCode(rawAtt, rawSh);
  var schedOff = isScheduleOffCode(code, rawSh);
  var existingLeave = Number(attObj.leave_hours) || 0;
  var existingPerm = Number(attObj.permission_hours) || 0;
  var workedHrs = (workedHoursOverride !== undefined && workedHoursOverride !== null)
    ? (Number(workedHoursOverride) || 0)
    : (Number(attObj.total_shift_hours || attObj.net_shift_hours) || 0);

  if (schedOff) {
    return {
      isLeave: false, isFullDayLeave: false, isPartialLeave: false, isScheduleOff: true,
      leaveCode: code, applicableHours: applicableHours, leaveHours: 0, shouldUpdateSheet: false
    };
  }

  var fullDay = isLeaveCodeFullDay(code, rawSh) || (code === 'ABSENT' && (rawSh === 'LEAVE_CLOSED' || existingLeave > 0));
  var partialDay = !fullDay && isLeaveCodePartialDay(code);
  var isAnyLeave = fullDay || partialDay || existingLeave > 0 || existingPerm > 0;

  if (!isAnyLeave) {
    return {
      isLeave: false, isFullDayLeave: false, isPartialLeave: false, isScheduleOff: false,
      leaveCode: code, applicableHours: applicableHours, leaveHours: 0, shouldUpdateSheet: false
    };
  }

  // Idempotency: preserve existing positive leave hours so re-running never double-counts or overwrites manual approvals
  if (existingLeave > 0) {
    var safeExisting = Math.min(applicableHours > 0 ? applicableHours : 24, Number(existingLeave.toFixed(2)));
    return {
      isLeave: true, isFullDayLeave: fullDay, isPartialLeave: partialDay, isScheduleOff: false,
      leaveCode: code, applicableHours: applicableHours, leaveHours: safeExisting, shouldUpdateSheet: false
    };
  }

  var computed = 0;
  if (fullDay) {
    computed = (workedHrs > 0 && workedHrs < applicableHours)
      ? Number(Math.max(0, applicableHours - workedHrs).toFixed(2))
      : applicableHours;
  } else if (code === 'HL') {
    if (existingPerm > 0) {
      computed = Number(Math.min(applicableHours, existingPerm).toFixed(2));
    } else if (workedHrs > 0 && workedHrs < applicableHours) {
      computed = Number(Math.max(0, applicableHours - workedHrs).toFixed(2));
    } else {
      computed = Number((applicableHours / 2.0).toFixed(2));
    }
  } else if (code === 'PERMISSION' || existingPerm > 0) {
    if (existingPerm > 0) {
      computed = Number(Math.min(applicableHours, existingPerm).toFixed(2));
    } else if (workedHrs > 0 && workedHrs < applicableHours) {
      computed = Number(Math.max(0, applicableHours - workedHrs).toFixed(2));
    }
  }

  return {
    isLeave: isAnyLeave,
    isFullDayLeave: fullDay,
    isPartialLeave: partialDay,
    isScheduleOff: false,
    leaveCode: code,
    applicableHours: applicableHours,
    leaveHours: Number(computed.toFixed(2)),
    shouldUpdateSheet: computed > 0
  };
}

/**
 * Classifies resource into exact Clock-In Monitoring scenario:
 * CLOCKED_IN_OPEN (In - Not Out), COMPLETED (In & Out), NOT_CLOCKED_IN, ON_LEAVE, WO_HOLIDAY.
 */
function classifyClockMonitoringStatus(shiftStatus, attStatus, startTimeVal, endTimeVal, leaveInfo, workedDaysCount, taskCount) {
  var sh = String(shiftStatus || '').trim().toUpperCase();
  var code = normalizeLeaveAttendanceCode(attStatus, sh);
  if (isScheduleOffCode(code, sh)) return 'WO_HOLIDAY';

  var hasStart = hasValidPunchTime(startTimeVal);
  var hasEnd = hasValidPunchTime(endTimeVal);
  var isClocked = (sh === 'OPEN' || sh === 'CLOSED' || sh === 'AUTO_CLOSED' || hasStart || (code === 'PRESENT' && Number(workedDaysCount || 0) > 0));

  if (!isClocked && leaveInfo && leaveInfo.isFullDayLeave) {
    return 'ON_LEAVE';
  }
  if (sh === 'CLOSED' || sh === 'AUTO_CLOSED' || (hasStart && hasEnd)) {
    return 'COMPLETED';
  }
  if (sh === 'OPEN' || (hasStart && !hasEnd) || isClocked) {
    return 'CLOCKED_IN_OPEN';
  }
  if (leaveInfo && leaveInfo.isLeave && !leaveInfo.isPartialLeave) {
    return 'ON_LEAVE';
  }
  return 'NOT_CLOCKED_IN';
}

/**
 * Compares employee against timesheet entries (Project_Task_Logs) and returns Submitted / Incomplete / Not Submitted.
 */
function classifyTimesheetStatus(tasks, applicableWorkingHours, approvedLeaveHours, isFullDayLeave, isScheduleOff, hasClockedIn) {
  var list = Array.isArray(tasks) ? tasks : [];
  var count = list.length;
  var totalHrs = 0;
  var hasIncompleteFields = false;
  var hasOpenStatus = false;

  for (var i = 0; i < list.length; i++) {
    var t = list[i] || {};
    var hrs = Number(t.actual_worked_hours) || Number(t.hours_worked) || 0;
    totalHrs += hrs;
    var cl = String(t.active_client || '').trim();
    var pr = String(t.active_project || '').trim();
    var act = String(t.activity_type || '').trim();
    var st = String(t.task_status || '').trim().toUpperCase();
    var pct = (t.completion_pct !== '' && t.completion_pct !== null && t.completion_pct !== undefined) ? Number(t.completion_pct) : 100;
    if (!cl || !pr || !act || hrs <= 0) {
      hasIncompleteFields = true;
    }
    if (st === 'OPEN' || st === 'IN_PROGRESS' || st === 'IN PROGRESS' || st === 'PENDING' || st === 'INCOMPLETE' || st === 'DRAFT' || (!isNaN(pct) && pct > 0 && pct < 100)) {
      hasOpenStatus = true;
    }
  }

  totalHrs = Number(totalHrs.toFixed(2));
  var stdHrs = Number(applicableWorkingHours) || 8.0;
  var leaveHrs = Number(approvedLeaveHours) || 0;
  var requiredHrs = (isScheduleOff || isFullDayLeave) ? 0 : Math.max(0, Number((stdHrs - leaveHrs).toFixed(2)));

  if ((isScheduleOff || (isFullDayLeave && !hasClockedIn)) && count === 0) {
    return {
      status: 'EXEMPT_LEAVE_OFF',
      reason: isScheduleOff ? 'Week Off / Holiday (0h required)' : 'Approved Full-Day Leave (' + leaveHrs.toFixed(1) + 'h)',
      tasksCount: 0,
      totalTaskHours: 0,
      requiredHours: 0
    };
  }

  if (count === 0) {
    return {
      status: 'NOT_SUBMITTED',
      reason: 'No timesheet entries logged (' + requiredHrs.toFixed(2) + 'h expected)',
      tasksCount: 0,
      totalTaskHours: 0,
      requiredHours: requiredHrs
    };
  }

  if (hasIncompleteFields || hasOpenStatus || (requiredHrs > 0 && totalHrs + 0.25 < requiredHrs)) {
    var reasons = [];
    if (hasIncompleteFields) reasons.push('Missing client/project/hours');
    if (hasOpenStatus) reasons.push('Open/In-Progress entry');
    if (requiredHrs > 0 && totalHrs + 0.25 < requiredHrs) reasons.push(totalHrs.toFixed(2) + 'h / ' + requiredHrs.toFixed(2) + 'h logged');
    return {
      status: 'INCOMPLETE',
      reason: reasons.join(' | '),
      tasksCount: count,
      totalTaskHours: totalHrs,
      requiredHours: requiredHrs
    };
  }

  return {
    status: 'SUBMITTED',
    reason: totalHrs.toFixed(2) + 'h / ' + requiredHrs.toFixed(2) + 'h logged',
    tasksCount: count,
    totalTaskHours: totalHrs,
    requiredHours: requiredHrs
  };
}

function attendanceHeadersNeedSync(headers) {
  if (!headers || !headers.length) return true;
  var hasShiftType = false, hasLeaveHours = false, hasUserRemarks = false;
  for (var i = 0; i < headers.length; i++) {
    var c = String(headers[i] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (c === 'shifttype') hasShiftType = true;
    else if (c === 'leavehours') hasLeaveHours = true;
    else if (c === 'userremarks') hasUserRemarks = true;
  }
  return !(hasShiftType && hasLeaveHours && hasUserRemarks);
}

function ensureAttendanceHeaders(sheet) {
  if (!sheet) return [];
  if (sheet.getLastRow() === 0) {
    var defaultHeaders = [
      'log_id', 'date', 'emp_id', 'emp_name', 'attendance_status', 'permission_hours',
      'shift_start_time', 'shift_end_time', 'total_shift_hours', 'shrinkage_hours',
      'proof_url', 'shift_status', 'created_at', 'total_break_minutes',
      'active_client', 'active_project', 'shift_type', 'leave_hours', 'user_remarks'
    ];
    sheet.appendRow(defaultHeaders);
    SpreadsheetApp.flush();
    return defaultHeaders;
  }
  var headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  var headerCleanList = headers.map(function(h) { return String(h || '').trim().toLowerCase().replace(/[\s_-]/g, ''); });
  var needed = ['shift_type', 'leave_hours', 'user_remarks'];
  var added = false;
  needed.forEach(function(col) {
    var cleanCol = col.toLowerCase().replace(/[\s_-]/g, '');
    if (headerCleanList.indexOf(cleanCol) === -1) {
      sheet.getRange(1, headers.length + 1).setValue(col);
      headers.push(col);
      headerCleanList.push(cleanCol);
      added = true;
    }
  });
  if (added) SpreadsheetApp.flush();
  return headers;
}

/**
 * HELPER: Robust Attendance Sheet Header Index Resolver
 * Handles all whitespace, uppercase, underscores, and alternate naming conventions
 */
function getAttendanceHeaderMap(headers) {
  var map = {
    log_id: -1,
    date: -1,
    emp_id: -1,
    emp_name: -1,
    email: -1,
    attendance_status: -1,
    permission_hours: -1,
    shift_start_time: -1,
    shift_end_time: -1,
    total_shift_hours: -1,
    shrinkage_hours: -1,
    proof_url: -1,
    shift_status: -1,
    created_at: -1,
    break_start_time: -1,
    total_break_minutes: -1,
    active_client: -1,
    active_project: -1,
    shift_type: -1,
    leave_hours: -1,
    user_remarks: -1,
    working_hours: -1
  };
  if (!headers || !headers.length) return map;
  // Pass 1: exact canonical names first so trailing auxiliary columns (e.g. "id", "status") never shadow them
  for (var i = 0; i < headers.length; i++) {
    var cleanExact = String(headers[i] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (cleanExact === 'logid' && map.log_id === -1) map.log_id = i;
    else if (cleanExact === 'date' && map.date === -1) map.date = i;
    else if (cleanExact === 'empid' && map.emp_id === -1) map.emp_id = i;
    else if (cleanExact === 'empname' && map.emp_name === -1) map.emp_name = i;
    else if (cleanExact === 'email' && map.email === -1) map.email = i;
    else if (cleanExact === 'attendancestatus' && map.attendance_status === -1) map.attendance_status = i;
    else if (cleanExact === 'permissionhours' && map.permission_hours === -1) map.permission_hours = i;
    else if (cleanExact === 'shiftstarttime' && map.shift_start_time === -1) map.shift_start_time = i;
    else if (cleanExact === 'shiftendtime' && map.shift_end_time === -1) map.shift_end_time = i;
    else if (cleanExact === 'totalshifthours' && map.total_shift_hours === -1) map.total_shift_hours = i;
    else if (cleanExact === 'shrinkagehours' && map.shrinkage_hours === -1) map.shrinkage_hours = i;
    else if (cleanExact === 'proofurl' && map.proof_url === -1) map.proof_url = i;
    else if (cleanExact === 'shiftstatus' && map.shift_status === -1) map.shift_status = i;
    else if (cleanExact === 'createdat' && map.created_at === -1) map.created_at = i;
    else if (cleanExact === 'breakstarttime' && map.break_start_time === -1) map.break_start_time = i;
    else if (cleanExact === 'totalbreakminutes' && map.total_break_minutes === -1) map.total_break_minutes = i;
    else if (cleanExact === 'activeclient' && map.active_client === -1) map.active_client = i;
    else if (cleanExact === 'activeproject' && map.active_project === -1) map.active_project = i;
    else if (cleanExact === 'shifttype' && map.shift_type === -1) map.shift_type = i;
    else if (cleanExact === 'leavehours' && map.leave_hours === -1) map.leave_hours = i;
    else if (cleanExact === 'userremarks' && map.user_remarks === -1) map.user_remarks = i;
  }
  // Pass 2: fallback aliases for any columns still unresolved
  for (var j = 0; j < headers.length; j++) {
    var clean = String(headers[j] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (map.date === -1 && (clean === 'shiftdate' || clean === 'attendancedate')) map.date = j;
    else if (map.emp_id === -1 && (clean === 'employeeid' || clean === 'userempid' || clean === 'eid' || clean === 'id')) map.emp_id = j;
    else if (map.emp_name === -1 && (clean === 'employeename' || clean === 'name' || clean === 'associate')) map.emp_name = j;
    else if (map.email === -1 && (clean === 'useremail' || clean === 'mail')) map.email = j;
    else if (map.attendance_status === -1 && clean === 'attstatus') map.attendance_status = j;
    else if (map.permission_hours === -1 && clean === 'permhours') map.permission_hours = j;
    else if (map.shift_start_time === -1 && (clean === 'starttime' || clean === 'clockin')) map.shift_start_time = j;
    else if (map.shift_end_time === -1 && (clean === 'endtime' || clean === 'clockout')) map.shift_end_time = j;
    else if (map.total_shift_hours === -1 && (clean === 'shifthours' || clean === 'totalhours' || clean === 'workedhours')) map.total_shift_hours = j;
    else if (map.proof_url === -1 && clean === 'proof') map.proof_url = j;
    else if (map.shift_status === -1 && clean === 'status') map.shift_status = j;
    else if (map.total_break_minutes === -1 && clean === 'breakminutes') map.total_break_minutes = j;
    else if (map.active_client === -1 && clean === 'client') map.active_client = j;
    else if (map.active_project === -1 && clean === 'project') map.active_project = j;
    else if (map.shift_type === -1 && clean === 'shift') map.shift_type = j;
    else if (map.user_remarks === -1 && clean === 'remarks') map.user_remarks = j;
    else if (map.working_hours === -1 && (clean === 'workinghours' || clean === 'applicableworkinghours' || clean === 'expectedhours' || clean === 'shiftduration')) map.working_hours = j;
  }
  return map;
}

/**
 * HELPER: Robust Project Task Logs Sheet Header Index Resolver
 */
function getProjectLogsHeaderMap(headers) {
  var map = {
    task_log_id: -1,
    log_id: -1,
    date: -1,
    emp_id: -1,
    emp_name: -1,
    email: -1,
    active_client: -1,
    active_project: -1,
    activity_type: -1,
    work_start_time: -1,
    work_end_time: -1,
    actual_worked_hours: -1,
    attendance_status: -1,
    leave_hours: -1,
    user_remarks: -1,
    created_at: -1
  };
  if (!headers || !headers.length) return map;
  for (var i = 0; i < headers.length; i++) {
    var clean = String(headers[i] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (clean === 'tasklogid') map.task_log_id = i;
    else if (clean === 'logid') map.log_id = i;
    else if (clean === 'date' || clean === 'logdate' || clean === 'taskdate') map.date = i;
    else if (clean === 'empid' || clean === 'employeeid') map.emp_id = i;
    else if (clean === 'empname' || clean === 'employeename' || clean === 'name') map.emp_name = i;
    else if (clean === 'email' || clean === 'useremail') map.email = i;
    else if (clean === 'activeclient' || clean === 'client') map.active_client = i;
    else if (clean === 'activeproject' || clean === 'project') map.active_project = i;
    else if (clean === 'activitytype' || clean === 'activity') map.activity_type = i;
    else if (clean === 'workstarttime' || clean === 'starttime') map.work_start_time = i;
    else if (clean === 'workendtime' || clean === 'endtime') map.work_end_time = i;
    else if (clean === 'actualworkedhours' || clean === 'hoursworked' || clean === 'workedhours') map.actual_worked_hours = i;
    else if (clean === 'attendancestatus' || clean === 'attstatus' || clean === 'status') map.attendance_status = i;
    else if (clean === 'leavehours') map.leave_hours = i;
    else if (clean === 'userremarks' || clean === 'remarks') map.user_remarks = i;
    else if (clean === 'createdat') map.created_at = i;
  }
  return map;
}

/**
 * Returns true only if a Project_Task_Logs row represents an employee's actual submitted work entry,
 * ignoring empty unsubmitted baseline rows or pure leave/off placeholder rows.
 */
function isRealWorkLogEntry(rowObj) {
  if (!rowObj) return false;
  var worked = Number(rowObj.actual_worked_hours);
  if (!isNaN(worked) && worked > 0) return true;
  var cl = String(rowObj.active_client || '').trim();
  var pr = String(rowObj.active_project || '').trim();
  var act = String(rowObj.activity_type || '').trim();
  if ((cl || pr) && act.toUpperCase() !== 'LEAVE') return true;
  return false;
}

/**
 * HELPER: Fetch Today's Shift State for Employee
 */
function getActiveUserShiftState(empId) {
  if (!empId) return null;
  var ss = getSpreadsheet();
  if (!ss) return null;
  var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
  var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
  if (!attSheet) return null;

  var tail = getAttendanceTailData(attSheet, 450);
  var aData = tail.data;
  if (!aData || aData.length <= 1) return null;

  var aHeaders = aData[0];
  var map = getAttendanceHeaderMap(aHeaders);
  var empIdx = map.emp_id;
  var dateIdx = map.date !== -1 ? map.date : 1;
  var emailIdx = map.email;

  var userCanonical = getUserByEmpId(empId) || getUserByEmail(empId);
  var targetEmpId = (userCanonical && userCanonical.emp_id ? userCanonical.emp_id : empId).toString().trim().toLowerCase();
  var targetEmail = (userCanonical && userCanonical.email ? userCanonical.email : (String(empId).indexOf('@') !== -1 ? empId : '')).toString().trim().toLowerCase();
  var cleanTargetEmp = targetEmpId.replace(/[^a-z0-9]/g, '');

  function isEmpMatch(cellEmp, cellEmail) {
    var cEmp = String(cellEmp || '').trim().toLowerCase();
    var cEmail = String(cellEmail || '').trim().toLowerCase();
    if (cEmp && targetEmpId && cEmp === targetEmpId) return true;
    if (targetEmail && ((cEmail && cEmail === targetEmail) || (cEmp && cEmp === targetEmail))) return true;
    var cleanC = cEmp.replace(/[^a-z0-9]/g, '');
    if (cleanC && cleanTargetEmp && cleanC === cleanTargetEmp) return true;
    return false;
  }

  var bestPriority = -1;
  var bestShiftObj = null;

  for (var j = aData.length - 1; j >= 1; j--) {
    var rowDate = normalizeDateStr(aData[j][dateIdx], timeZone);
    var rowEmp = empIdx !== -1 ? aData[j][empIdx] : '';
    var rowEmail = emailIdx !== -1 ? aData[j][emailIdx] : '';

    if (rowDate === todayStr && isEmpMatch(rowEmp, rowEmail)) {
      var shiftObj = {};
      aHeaders.forEach(function(h, idx) {
        var cleanH = String(h || '').trim();
        if (!cleanH) return;
        var cleanLower = cleanH.toLowerCase().replace(/[\s_-]/g, '');
        var val = aData[j][idx];
        if (val instanceof Date) {
          if (isNaN(val.getTime())) {
            shiftObj[cleanH] = '';
          } else if (cleanLower === 'date' || cleanLower === 'createdat') {
            shiftObj[cleanH] = Utilities.formatDate(val, timeZone, 'yyyy-MM-dd');
          } else {
            shiftObj[cleanH] = Utilities.formatDate(val, timeZone, 'HH:mm:ss.SSS');
          }
        } else if (typeof val === 'number') {
          shiftObj[cleanH] = isFinite(val) ? val : '';
        } else {
          shiftObj[cleanH] = val !== null && val !== undefined ? String(val).trim() : '';
        }
        var snake = cleanH.toLowerCase().replace(/[\s-]+/g, '_');
        if (snake && shiftObj[snake] === undefined) shiftObj[snake] = shiftObj[cleanH];
      });

      // Synchronize manager edits: auto-normalize shift_status and attendance_status
      var rawStatus = String(shiftObj.shift_status || '').trim().toUpperCase();
      var rawAttStatus = String(shiftObj.attendance_status || '').trim().toUpperCase();
      var hasStart = Boolean(shiftObj.shift_start_time && shiftObj.shift_start_time !== '--:--');
      var hasEnd = Boolean(shiftObj.shift_end_time && shiftObj.shift_end_time !== '--:--');

      if (!rawStatus) {
        if (['PL', 'UL', 'ABSENT', 'LEAVE_CLOSED'].indexOf(rawAttStatus) !== -1) {
          shiftObj.shift_status = 'LEAVE_CLOSED';
        } else if (rawAttStatus === 'WO' || rawAttStatus === 'HOLIDAY') {
          shiftObj.shift_status = rawAttStatus;
        } else if (hasEnd) {
          shiftObj.shift_status = 'CLOSED';
        } else if (hasStart) {
          shiftObj.shift_status = 'OPEN';
        } else {
          shiftObj.shift_status = 'NOT_CLOCKED_IN';
        }
      } else if (rawStatus === 'PRESENT') {
        shiftObj.shift_status = hasEnd ? 'CLOSED' : 'OPEN';
      } else if (rawStatus === 'NOT_CLOCKED_IN' && hasStart && !hasEnd && ['PL', 'UL', 'ABSENT', 'WO', 'HOLIDAY'].indexOf(rawAttStatus) === -1) {
        shiftObj.shift_status = 'OPEN';
      }

      var normStat = String(shiftObj.shift_status || '').trim().toUpperCase();
      var prio = 10;
      if (normStat === 'OPEN' || (rawAttStatus === 'PRESENT' && !hasEnd)) prio = 50;
      else if (normStat === 'CLOSED' || normStat === 'AUTO_CLOSED') prio = 40;
      else if (normStat === 'LEAVE_CLOSED' || ['PL', 'UL', 'HL', 'ABSENT'].indexOf(rawAttStatus) !== -1) prio = 30;
      else if (normStat === 'WO' || normStat === 'HOLIDAY' || rawAttStatus === 'WO' || rawAttStatus === 'HOLIDAY') prio = 20;

      // Calculate or preserve net worked hours if manager provided times but left hours empty
      var hrsNum = Number(shiftObj.total_shift_hours) || 0;
      if (hrsNum <= 0 && hasStart && hasEnd) {
        try {
          var st = parseTimeStringToDate(shiftObj.shift_start_time, rowDate || todayStr, timeZone);
          var et = parseTimeStringToDate(shiftObj.shift_end_time, rowDate || todayStr, timeZone);
          if (st && et) {
            if (et < st) et.setDate(et.getDate() + 1);
            var grossH = (et.getTime() - st.getTime()) / (1000 * 60 * 60);
            hrsNum = Math.max(0, grossH - 1.0); // 1h break automatically excluded
            shiftObj.total_shift_hours = hrsNum.toFixed(2);
          }
        } catch(e) {}
      }

      // Fixed 1-hour daily break applied automatically for every user
      shiftObj.total_break_minutes = 60;
      shiftObj.shift_type = normalizeShiftType(shiftObj.shift_type || (userCanonical ? userCanonical.default_shift : 'General'));
      shiftObj.leave_hours = Number(shiftObj.leave_hours) || 0;

      if (prio > bestPriority) {
        bestPriority = prio;
        bestShiftObj = shiftObj;
        if (prio === 50) break;
      }
    }
  }
  return bestShiftObj;
}

/**
 * FETCH USER TODAY TASKS
 */
function getUserTodayTasks(empId, logId, dateOverride) {
  var ss = getSpreadsheet();
  if (!ss) return [];
  var sheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS);
  var tasks = [];
  if (!sheet) return tasks;

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    if (data.length === 0 || projectLogsHeadersNeedSync(data[0])) {
      ensureProjectLogsHeaders(sheet);
    }
    return tasks;
  }
  if (projectLogsHeadersNeedSync(data[0])) {
    ensureProjectLogsHeaders(sheet);
    data = sheet.getDataRange().getValues();
    if (data.length <= 1) return tasks;
  }

  var headers = data[0];
  var tMap = getProjectLogsHeaderMap(headers);
  var empIdx = tMap.emp_id;
  var emailIdx = tMap.email;
  var logIdIdx = tMap.log_id;
  var dateColIdx = tMap.date;
  var createdAtIdx = tMap.created_at;
  var wsIdx = tMap.work_start_time;

  var timeZone = getScriptTimeZoneSafe(ss);
  var todayStr = dateOverride ? (normalizeDateStr(dateOverride, timeZone) || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd')) : Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

  var userCanonical = getUserByEmpId(empId) || getUserByEmail(empId);
  var targetEmpId = (userCanonical && userCanonical.emp_id ? userCanonical.emp_id : empId || '').toString().trim().toLowerCase();
  var cleanTargetEmp = targetEmpId.replace(/[^a-z0-9]/g, '');
  var targetEmail = (userCanonical && userCanonical.email ? userCanonical.email : empId || '').toString().trim().toLowerCase();
  var reqLogIdStr = (!dateOverride && logId && logId !== 'ATT-OPT') ? String(logId).trim() : '';
  var tKeyMeta = buildHeaderKeyMeta(headers);

  for (var i = 1; i < data.length; i++) {
    var rowEmpId = empIdx !== -1 ? String(data[i][empIdx]).trim().toLowerCase() : '';
    var cleanRowEmp = rowEmpId.replace(/[^a-z0-9]/g, '');
    var rowEmail = emailIdx !== -1 ? String(data[i][emailIdx]).trim().toLowerCase() : '';

    var matchEmp = (targetEmpId && rowEmpId === targetEmpId) ||
                   (cleanTargetEmp && cleanRowEmp === cleanTargetEmp) ||
                   (targetEmail && rowEmail === targetEmail) ||
                   (targetEmail && rowEmpId === targetEmail);
    if (!matchEmp) continue;

    var rowLogId = logIdIdx !== -1 ? String(data[i][logIdIdx]).trim() : '';
    var matchLog = Boolean(reqLogIdStr && rowLogId && rowLogId === reqLogIdStr);

    var rawDateCol = dateColIdx !== -1 ? data[i][dateColIdx] : '';
    var rawDateVal = (createdAtIdx !== -1 && data[i][createdAtIdx]) ? data[i][createdAtIdx] : (wsIdx !== -1 ? data[i][wsIdx] : '');
    var rowDateStr = normalizeDateStr(rawDateCol, timeZone) || normalizeDateStr(rawDateVal, timeZone);

    var isTodayTask = !rowDateStr || rowDateStr === todayStr;

    if (matchLog || isTodayTask) {
      var task = {};
      for (var col = 0; col < headers.length; col++) {
        var km = tKeyMeta[col];
        if (!km) continue;
        var val = data[i][col];
        if (val instanceof Date) {
          task[km.raw] = !isNaN(val.getTime())
            ? Utilities.formatDate(val, timeZone, (km.lower === 'date') ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss')
            : '';
        } else if (typeof val === 'number') {
          task[km.raw] = isFinite(val) ? val : '';
        } else {
          task[km.raw] = val !== null && val !== undefined ? val : '';
        }
        if (km.snake && task[km.snake] === undefined) task[km.snake] = task[km.raw];
      }

      if (!isRealWorkLogEntry(task)) continue;

      var rawAct = task.activity_type || (tMap.activity_type !== -1 ? data[i][tMap.activity_type] : '');
      task.activity_type = normalizeActivityType(rawAct);
      task.actual_worked_hours = Number(task.actual_worked_hours) || 0;

      tasks.push(task);
    }
  }
  return tasks;
}

/**
 * ATTENDANCE & SHIFT CLOCK-IN ENGINE
 */
function clockInUser(payload) {
  var lock = LockService.getScriptLock();
  try { 
    lock.waitLock(20000); 
  } catch (e) {
    return { success: false, message: 'Server busy. Another check-in is processing, please retry in a moment.' };
  }

  var todayStr = '';
  var userEmpId = '';
  var timeZone = getScriptTimeZoneSafe();

  try {
    payload = payload || {};
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    timeZone = getScriptTimeZoneSafe(ss);
    var sheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!sheet) return { success: false, message: 'Attendance sheet not found.' };

    var email = payload.email || Session.getActiveUser().getEmail();
    // Resolve explicit emp_id first so blank/shared emails or Chrome Google SSO never clock in the wrong user
    var user = (payload.emp_id ? getUserByEmpId(payload.emp_id) : null) || getUserByEmail(email);
    if (!user) {
      return { success: false, message: 'Access Denied: Your account has been removed from User_Master. Contact Admin.' };
    }
    if (!isUserRowActive(user)) {
      return { success: false, message: 'Access Denied: Your account is currently inactive. Contact Admin.' };
    }

    userEmpId = user.emp_id;
    todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

    var tail = getAttendanceTailData(sheet, 450);
    var data = tail.data;
    var rowOffset = tail.rowOffset;
    var headers = tail.headers;
    var map = getAttendanceHeaderMap(headers);

    var empIdx = map.emp_id;
    var dateIdx = map.date;
    var statusIdx = map.shift_status;
    var attIdx = map.attendance_status;
    var startIdx = map.shift_start_time;
    var endIdx = map.shift_end_time;
    var shiftTypeIdx = map.shift_type;
    var logIdIdx = map.log_id;
    var permHrsIdx = map.permission_hours;
    var hrsIdx = map.total_shift_hours;

    var shiftType = normalizeShiftType(payload.shift_type || payload.shift || user.default_shift || 'General');
    var userEmpIdLower = String(user.emp_id || '').trim().toLowerCase();
    var cleanUserEmp = userEmpIdLower.replace(/[^a-z0-9]/g, '');

    var now = new Date();
    var timeStr = Utilities.formatDate(now, timeZone, 'HH:mm:ss.SSS');
    var targetRowIndex = -1;
    var existingRowValues = null;

    // Search from bottom up for speed (today's rows are at the bottom!)
    for (var i = data.length - 1; i >= 1; i--) {
      var rowEmp = empIdx !== -1 ? String(data[i][empIdx]).trim().toLowerCase() : '';
      var cleanRowEmp = rowEmp.replace(/[^a-z0-9]/g, '');
      var isEmpMatch = (rowEmp === userEmpIdLower || (cleanUserEmp && cleanRowEmp === cleanUserEmp));
      if (!isEmpMatch) continue;

      var rowDate = normalizeDateStr(data[i][dateIdx], timeZone);
      var actualSheetRow = i + 1 + rowOffset;

      // Inline auto-close for previous days' open shifts for this employee (single batch row write)
      if (rowDate && rowDate !== todayStr) {
        var prevStatus = statusIdx !== -1 ? String(data[i][statusIdx]).toUpperCase() : '';
        if (prevStatus === 'OPEN' || prevStatus === 'ON_BREAK') {
          var prevShiftType = (shiftTypeIdx !== -1 && data[i][shiftTypeIdx]) ? normalizeShiftType(data[i][shiftTypeIdx]) : 'General';
          var prevStdHrs = getShiftStandardHours(prevShiftType);
          var autoRow = data[i].slice();
          if (statusIdx !== -1) autoRow[statusIdx] = 'AUTO_CLOSED';
          if (endIdx !== -1) autoRow[endIdx] = '20:00:00';
          if (hrsIdx !== -1) autoRow[hrsIdx] = prevStdHrs;
          sheet.getRange(actualSheetRow, 1, 1, autoRow.length).setValues([autoRow]);
        }
      }

      if (rowDate === todayStr) {
        var candStatus = statusIdx !== -1 ? String(data[i][statusIdx]).toUpperCase() : '';
        if (targetRowIndex === -1 || candStatus === 'OPEN' || candStatus === 'LEAVE_CLOSED') {
          targetRowIndex = actualSheetRow;
          existingRowValues = data[i];
          if (candStatus === 'OPEN') break;
        }
      }
    }

    var resultPayload = null;

    if (targetRowIndex !== -1 && existingRowValues) {
      var statusVal = statusIdx !== -1 ? String(existingRowValues[statusIdx]).toUpperCase() : '';
      var attVal = attIdx !== -1 ? String(existingRowValues[attIdx]).toUpperCase() : '';
      // Full-day leave / Week Off / Holiday block accidental clock-in unless overridden.
      // Half-Day (HL) and Permission (PERM/PERMISSION/OD) MUST allow clock-in for working hours!
      var isFullDayBlockingLeave = (statusVal === 'LEAVE_CLOSED' || ['PL', 'UL', 'ABSENT', 'WO', 'HOLIDAY'].indexOf(attVal) !== -1 || statusVal === 'WO' || statusVal === 'HOLIDAY');
      var isPartialLeave = (attVal === 'HL' || attVal === 'PERMISSION' || attVal === 'PERM' || attVal === 'OD');

      // Preserve approved full-day leaves / schedule off unless explicitly overridden
      if (isFullDayBlockingLeave && !payload.override_leave) {
        lock.releaseLock();
        return {
          success: true,
          is_leave: true,
          shift_status: String(statusVal || 'LEAVE_CLOSED'),
          attendance_status: String(attVal || 'PL'),
          shift_type: normalizeShiftType((shiftTypeIdx !== -1 && existingRowValues[shiftTypeIdx]) ? existingRowValues[shiftTypeIdx] : shiftType),
          total_break_minutes: 60,
          message: 'Approved leave or schedule (' + (attVal || statusVal) + ') recorded for today.'
        };
      }

      // If ALREADY OPEN, ensure attendance_status is recorded (not blank) and return!
      if (statusVal === 'OPEN') {
        var needsFix = false;
        var currentShiftName = normalizeShiftType((shiftTypeIdx !== -1 && existingRowValues[shiftTypeIdx]) ? existingRowValues[shiftTypeIdx] : shiftType);
        var resolvedAtt = attVal;
        if (!resolvedAtt || resolvedAtt === 'NOT_CLOCKED_IN' || resolvedAtt === 'ABSENT') {
          resolvedAtt = 'Present';
          if (attIdx !== -1) {
            existingRowValues[attIdx] = 'Present';
            needsFix = true;
          }
        } else if (resolvedAtt === 'PRESENT') {
          resolvedAtt = 'Present';
        }
        var exStart = startIdx !== -1 ? existingRowValues[startIdx] : '';
        var exStartStr = exStart ? (exStart instanceof Date ? Utilities.formatDate(exStart, timeZone, 'HH:mm:ss.SSS') : String(exStart)) : timeStr;
        if (startIdx !== -1 && (!exStart || exStart === '--:--')) {
          existingRowValues[startIdx] = timeStr;
          exStartStr = timeStr;
          needsFix = true;
        }
        if (needsFix) {
          if (startIdx !== -1) sheet.getRange(targetRowIndex, startIdx + 1).setNumberFormat('@');
          sheet.getRange(targetRowIndex, 1, 1, existingRowValues.length).setValues([existingRowValues]);
          SpreadsheetApp.flush();
        }
        
        lock.releaseLock(); // RELEASE SCRIPT LOCK IMMEDIATELY!
        
        return {
          success: true,
          already_open: true,
          log_id: logIdIdx !== -1 ? String(existingRowValues[logIdIdx] || '') : '',
          shift_start_time: String(exStartStr || timeStr),
          shift_status: 'OPEN',
          attendance_status: String(resolvedAtt || 'Present'),
          is_leave: resolvedAtt === 'HL',
          leave_hours: map.leave_hours !== -1 ? (Number(existingRowValues[map.leave_hours]) || 0) : 0,
          permission_hours: permHrsIdx !== -1 ? (Number(existingRowValues[permHrsIdx]) || 0) : 0,
          shift_type: currentShiftName,
          total_break_minutes: 60
        };
      }

      // If CLOSED, AUTO_CLOSED, HL/Permission partial, or NOT_CLOCKED_IN -> activate / reopen today's shift
      var rowValues = existingRowValues;
      var updatedAttStatus = isPartialLeave ? (attVal === 'HL' ? 'HL' : 'Present') : 'Present';
      if (statusIdx !== -1) rowValues[statusIdx] = 'OPEN';
      if (endIdx !== -1) rowValues[endIdx] = '';
      if (attIdx !== -1) rowValues[attIdx] = updatedAttStatus;

      var existingStart = startIdx !== -1 ? rowValues[startIdx] : null;
      var startTimeVal = (existingStart && existingStart !== '--:--' && statusVal !== 'NOT_CLOCKED_IN' && statusVal !== 'HL') ?
        (existingStart instanceof Date ? Utilities.formatDate(existingStart, timeZone, 'HH:mm:ss.SSS') : String(existingStart)) :
        timeStr;

      if (startIdx !== -1) {
        sheet.getRange(targetRowIndex, startIdx + 1).setNumberFormat('@');
        rowValues[startIdx] = startTimeVal;
      }

      var existingPermHrs = permHrsIdx !== -1 ? (Number(rowValues[permHrsIdx]) || 0) : 0;
      if (shiftTypeIdx !== -1 && (payload.shift_type || payload.shift)) {
        rowValues[shiftTypeIdx] = shiftType;
      }
      if (map.email !== -1 && !rowValues[map.email] && user.email) {
        rowValues[map.email] = user.email;
      }

      sheet.getRange(targetRowIndex, 1, 1, rowValues.length).setValues([rowValues]);
      SpreadsheetApp.flush();

      // RELEASE SCRIPT LOCK RIGHT HERE! DO NOT HOLD LOCK DURING EXTERNAL SYNC!
      lock.releaseLock();

      var activeShiftName = String((shiftTypeIdx !== -1 && rowValues[shiftTypeIdx]) ? rowValues[shiftTypeIdx] : shiftType || 'General');
      resultPayload = {
        success: true,
        log_id: logIdIdx !== -1 ? String(rowValues[logIdIdx] || '') : '',
        shift_start_time: String(startTimeVal || ''),
        shift_status: 'OPEN',
        shift_type: activeShiftName,
        is_leave: updatedAttStatus === 'HL',
        permission_hours: existingPermHrs,
        leave_hours: map.leave_hours !== -1 ? (Number(rowValues[map.leave_hours]) || 0) : 0,
        attendance_status: updatedAttStatus,
        total_break_minutes: 60
      };
    } else {
      // New row creation
      var cleanEmpId = String(user.emp_id || '').trim().replace(/[^a-zA-Z0-9]/g, '');
      var logId = 'ATT-' + todayStr.replace(/-/g, '') + (cleanEmpId ? '-' + cleanEmpId : '') + '-' + Math.floor(100000 + Math.random() * 900000);

      var newRow = new Array(headers.length);
      for (var h = 0; h < headers.length; h++) newRow[h] = '';

      if (map.log_id !== -1) newRow[map.log_id] = logId;
      if (map.date !== -1) newRow[map.date] = todayStr;
      if (map.emp_id !== -1) newRow[map.emp_id] = user.emp_id;
      if (map.emp_name !== -1) newRow[map.emp_name] = user.emp_name;
      if (map.email !== -1) newRow[map.email] = user.email || '';
      if (map.attendance_status !== -1) newRow[map.attendance_status] = 'Present';
      if (map.permission_hours !== -1) newRow[map.permission_hours] = 0;
      if (map.shift_start_time !== -1) newRow[map.shift_start_time] = timeStr;
      if (map.shift_end_time !== -1) newRow[map.shift_end_time] = '';
      if (map.total_shift_hours !== -1) newRow[map.total_shift_hours] = 0;
      if (map.shrinkage_hours !== -1) newRow[map.shrinkage_hours] = 0;
      if (map.proof_url !== -1) newRow[map.proof_url] = '';
      if (map.shift_status !== -1) newRow[map.shift_status] = 'OPEN';
      if (map.created_at !== -1) newRow[map.created_at] = now;
      if (map.break_start_time !== -1) newRow[map.break_start_time] = '';
      if (map.total_break_minutes !== -1) newRow[map.total_break_minutes] = 60;
      if (map.active_client !== -1) newRow[map.active_client] = user.default_client || 'iMerit';
      if (map.active_project !== -1) newRow[map.active_project] = user.default_project || 'Pravah';
      if (map.shift_type !== -1) newRow[map.shift_type] = shiftType;
      if (map.leave_hours !== -1) newRow[map.leave_hours] = 0;

      var insertRowNum = sheet.getLastRow() + 1;
      if (startIdx !== -1) sheet.getRange(insertRowNum, startIdx + 1).setNumberFormat('@');
      if (endIdx !== -1) sheet.getRange(insertRowNum, endIdx + 1).setNumberFormat('@');
      sheet.getRange(insertRowNum, 1, 1, newRow.length).setValues([newRow]);
      SpreadsheetApp.flush();

      // RELEASE SCRIPT LOCK RIGHT HERE! DO NOT HOLD LOCK DURING EXTERNAL SYNC!
      lock.releaseLock();

      resultPayload = {
        success: true,
        log_id: logId,
        shift_start_time: timeStr,
        shift_status: 'OPEN',
        shift_type: shiftType,
        attendance_status: 'Present',
        total_break_minutes: 60
      };
    }

    // Run external sync OUTSIDE the script lock (unless deferred asynchronously by client for instant response!)
    if (!payload.defer_external_sync) {
      try {
        syncExternalDailySummaryRecords(todayStr, userEmpId);
      } catch (syncErr) {
        Logger.log('Non-fatal external sync error during clockIn: ' + syncErr.toString());
      }
    }

    return resultPayload;

  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * SAVE / UPDATE USER'S SHIFT SELECTION FOR TODAY (General, 1st, Afternoon, 2nd)
 */
function saveUserTodayShift(payload) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) {
    return { success: false, message: 'Server busy. Please try again.' };
  }

  try {
    payload = payload || {};
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!sheet) return { success: false, message: 'Attendance sheet not found.' };

    var user = getUserByEmpId(payload.emp_id) || getUserByEmail(payload.email || Session.getActiveUser().getEmail());
    if (!user) return { success: false, message: 'User not found in User_Master.' };

    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var shiftType = normalizeShiftType(payload.shift_type || payload.shift || 'General');
    var stdShiftHours = getShiftStandardHours(shiftType);
    var now = new Date();
    var timeStr = Utilities.formatDate(now, timeZone, 'HH:mm:ss.SSS');

    var tail = getAttendanceTailData(sheet, 450);
    var data = tail.data;
    var rowOffset = tail.rowOffset;
    var headers = tail.headers;
    var map = getAttendanceHeaderMap(headers);

    var empIdx = map.emp_id;
    var dateIdx = map.date !== -1 ? map.date : 1;
    var shiftTypeIdx = map.shift_type;
    var statusIdx = map.shift_status;
    var attIdx = map.attendance_status;
    var startIdx = map.shift_start_time;
    var leaveHrsIdx = map.leave_hours;
    var logIdIdx = map.log_id;

    var userEmpLower = String(user.emp_id || '').trim().toLowerCase();
    var cleanUserEmpLower = userEmpLower.replace(/[^a-z0-9]/g, '');
    var foundIndex = -1;
    var existingRow = null;

    for (var i = data.length - 1; i >= 1; i--) {
      var rDate = normalizeDateStr(data[i][dateIdx], timeZone);
      var rEmp = empIdx !== -1 ? String(data[i][empIdx]).trim().toLowerCase() : '';
      var cleanREmp = rEmp.replace(/[^a-z0-9]/g, '');

      if ((rEmp === userEmpLower || (cleanUserEmpLower && cleanREmp === cleanUserEmpLower)) && rDate === todayStr) {
        var rStat = statusIdx !== -1 ? String(data[i][statusIdx] || '').trim().toUpperCase() : '';
        if (foundIndex === -1 || rStat === 'OPEN' || rStat === 'LEAVE_CLOSED') {
          foundIndex = i + 1 + rowOffset;
          existingRow = data[i];
          if (rStat === 'OPEN') break;
        }
      }
    }

    var resultShiftStatus = 'OPEN';
    var resultAttStatus = 'Present';
    var resultStartTime = timeStr;
    var resultLogId = '';
    var resultLeaveHrs = 0;
    var resultPermHrs = 0;

    if (foundIndex !== -1 && existingRow) {
      var rowValues = existingRow;
      if (shiftTypeIdx !== -1) rowValues[shiftTypeIdx] = shiftType;
      resultLogId = logIdIdx !== -1 ? String(rowValues[logIdIdx] || '') : '';
      resultPermHrs = map.permission_hours !== -1 ? (Number(rowValues[map.permission_hours]) || 0) : 0;
      resultLeaveHrs = leaveHrsIdx !== -1 ? (Number(rowValues[leaveHrsIdx]) || 0) : 0;

      var curStatus = statusIdx !== -1 ? String(rowValues[statusIdx] || '').trim().toUpperCase() : '';
      var curAtt = attIdx !== -1 ? String(rowValues[attIdx] || '').trim().toUpperCase() : '';
      var isBlockingLeave = (curStatus === 'LEAVE_CLOSED' || ['PL', 'UL', 'ABSENT', 'WO', 'HOLIDAY'].indexOf(curAtt) !== -1 || curStatus === 'WO' || curStatus === 'HOLIDAY');
      var isPartialLeave = (curAtt === 'HL' || curAtt === 'PERMISSION' || curAtt === 'PERM' || curAtt === 'OD');

      if (isBlockingLeave) {
        // Keep approved full-day leave or schedule-off intact, adjust benchmark if needed
        resultShiftStatus = curStatus || 'LEAVE_CLOSED';
        resultAttStatus = curAtt || 'PL';
        resultStartTime = startIdx !== -1 ? String(rowValues[startIdx] || '') : '';
        if (leaveHrsIdx !== -1 && (curAtt === 'PL' || curAtt === 'UL' || curAtt === 'ABSENT' || curStatus === 'LEAVE_CLOSED')) {
          rowValues[leaveHrsIdx] = stdShiftHours;
          resultLeaveHrs = stdShiftHours;
        }
      } else if (curStatus === 'CLOSED' || curStatus === 'AUTO_CLOSED') {
        resultShiftStatus = curStatus;
        resultAttStatus = curAtt || 'Present';
        resultStartTime = startIdx !== -1 ? String(rowValues[startIdx] || '') : '';
      } else if (curStatus === 'OPEN') {
        resultShiftStatus = 'OPEN';
        if (!curAtt || curAtt === 'NOT_CLOCKED_IN' || curAtt === 'ABSENT') {
          resultAttStatus = 'Present';
          if (attIdx !== -1) rowValues[attIdx] = 'Present';
        } else {
          resultAttStatus = (curAtt === 'HL') ? 'HL' : 'Present';
        }
        var exStart = startIdx !== -1 ? rowValues[startIdx] : '';
        resultStartTime = (exStart && exStart !== '--:--') ? (exStart instanceof Date ? Utilities.formatDate(exStart, timeZone, 'HH:mm:ss.SSS') : String(exStart)) : timeStr;
        if (startIdx !== -1 && (!exStart || exStart === '--:--')) {
          sheet.getRange(foundIndex, startIdx + 1).setNumberFormat('@');
          rowValues[startIdx] = timeStr;
        }
      } else {
        // Was NOT_CLOCKED_IN, empty, HL (not yet clocked in), or PERMISSION -> ACTIVATE as OPEN!
        resultShiftStatus = 'OPEN';
        resultAttStatus = isPartialLeave ? (curAtt === 'HL' ? 'HL' : 'Present') : 'Present';
        resultStartTime = timeStr;
        if (statusIdx !== -1) rowValues[statusIdx] = 'OPEN';
        if (attIdx !== -1) rowValues[attIdx] = resultAttStatus;
        if (startIdx !== -1) {
          sheet.getRange(foundIndex, startIdx + 1).setNumberFormat('@');
          rowValues[startIdx] = timeStr;
        }
        if (isPartialLeave && curAtt === 'HL' && leaveHrsIdx !== -1) {
          rowValues[leaveHrsIdx] = stdShiftHours / 2.0;
          resultLeaveHrs = stdShiftHours / 2.0;
        }
      }

      if (map.email !== -1 && !rowValues[map.email] && user.email) {
        rowValues[map.email] = user.email;
      }

      sheet.getRange(foundIndex, 1, 1, rowValues.length).setValues([rowValues]);
      SpreadsheetApp.flush();
    } else {
      // New row creation: Activate as OPEN and Present! NEVER NOT_CLOCKED_IN!
      var cleanEmpId = String(user.emp_id || '').trim().replace(/[^a-zA-Z0-9]/g, '');
      resultLogId = 'ATT-' + todayStr.replace(/-/g, '') + (cleanEmpId ? '-' + cleanEmpId : '') + '-' + Math.floor(100000 + Math.random() * 900000);
      var newRow = new Array(headers.length);
      for (var h = 0; h < headers.length; h++) newRow[h] = '';

      if (map.log_id !== -1) newRow[map.log_id] = resultLogId;
      if (map.date !== -1) newRow[map.date] = todayStr;
      if (map.emp_id !== -1) newRow[map.emp_id] = user.emp_id;
      if (map.emp_name !== -1) newRow[map.emp_name] = user.emp_name;
      if (map.email !== -1) newRow[map.email] = user.email || '';
      if (map.attendance_status !== -1) newRow[map.attendance_status] = 'Present';
      if (map.shift_status !== -1) newRow[map.shift_status] = 'OPEN';
      if (map.shift_start_time !== -1) newRow[map.shift_start_time] = timeStr;
      if (map.shift_end_time !== -1) newRow[map.shift_end_time] = '';
      if (map.total_shift_hours !== -1) newRow[map.total_shift_hours] = 0;
      if (map.total_break_minutes !== -1) newRow[map.total_break_minutes] = 60;
      if (map.shift_type !== -1) newRow[map.shift_type] = shiftType;
      if (map.created_at !== -1) newRow[map.created_at] = now;
      if (map.active_client !== -1) newRow[map.active_client] = user.default_client || 'iMerit';
      if (map.active_project !== -1) newRow[map.active_project] = user.default_project || 'Pravah';

      var insertRowNum = sheet.getLastRow() + 1;
      if (startIdx !== -1) sheet.getRange(insertRowNum, startIdx + 1).setNumberFormat('@');
      sheet.getRange(insertRowNum, 1, 1, newRow.length).setValues([newRow]);
      SpreadsheetApp.flush();
    }

    try { lock.releaseLock(); } catch (e) {}

    if (!payload.defer_external_sync) {
      try {
        syncExternalDailySummaryRecords(todayStr, user.emp_id);
      } catch (e) {}
    }

    return {
      success: true,
      log_id: resultLogId,
      shift_type: shiftType,
      shift_status: resultShiftStatus,
      attendance_status: resultAttStatus,
      is_leave: (resultShiftStatus === 'LEAVE_CLOSED' || ['PL', 'UL', 'HL', 'ABSENT'].indexOf(String(resultAttStatus).toUpperCase()) !== -1),
      leave_hours: resultLeaveHrs,
      permission_hours: resultPermHrs,
      shift_start_time: resultStartTime,
      total_break_minutes: 60
    };
  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * HELPER: Parses time strings, datetime-local strings, ISO strings with TZ, or Date objects
 * into a valid Date object in the script timezone (preserving milliseconds).
 */
function parseTimeStringToDate(timeVal, dateStr, timeZone) {
  if (!timeVal) return null;
  timeZone = timeZone || getScriptTimeZoneSafe();

  if (timeVal instanceof Date) {
    if (!isNaN(timeVal.getTime())) {
      // If pure Google Sheets time-of-day (year < 1970), anchor onto dateStr
      if (timeVal.getFullYear() < 1970 && dateStr) {
        var normD = normalizeDateStr(dateStr, timeZone);
        var parts = normD ? normD.split('-') : [];
        if (parts.length === 3) {
          return new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10),
            timeVal.getHours(), timeVal.getMinutes(), timeVal.getSeconds(), timeVal.getMilliseconds());
        }
      }
      return timeVal;
    }
    return null;
  }

  var str = String(timeVal).trim();
  if (!str) return null;

  // Handle ISO-8601 strings carrying explicit timezone ('Z' or '+HH:MM' / '-HH:MM') properly!
  if (/^\d{4}-\d{2}-\d{2}T.*(?:[Zz]|[+-]\d{2}:?\d{2})$/.test(str)) {
    var isoDt = new Date(str);
    if (!isNaN(isoDt.getTime())) return isoDt;
  }

  // Handle explicit full local date + time strings ('YYYY-MM-DD HH:mm:ss[.SSS]')
  var fullLocalMatch = str.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2})(?:\.(\d{1,3}))?)?\s*(AM|PM)?/i);
  if (fullLocalMatch) {
    var fy = parseInt(fullLocalMatch[1], 10);
    var fm = parseInt(fullLocalMatch[2], 10) - 1;
    var fd = parseInt(fullLocalMatch[3], 10);
    var fh = parseInt(fullLocalMatch[4], 10);
    var fmin = parseInt(fullLocalMatch[5], 10);
    var fs = fullLocalMatch[6] ? parseInt(fullLocalMatch[6], 10) : 0;
    var fms = fullLocalMatch[7] ? parseInt((fullLocalMatch[7] + '00').substring(0, 3), 10) : 0;
    var fAp = (fullLocalMatch[8] || '').toUpperCase();
    if (fAp === 'PM' && fh < 12) fh += 12;
    if (fAp === 'AM' && fh === 12) fh = 0;
    var fullDt = new Date(fy, fm, fd, fh, fmin, fs, fms);
    if (!isNaN(fullDt.getTime())) return fullDt;
  }

  var normalizedDate = normalizeDateStr(dateStr, timeZone) || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  var dParts = normalizedDate.split('-');
  if (dParts.length !== 3) return null;
  var y = parseInt(dParts[0], 10);
  var m = parseInt(dParts[1], 10) - 1;
  var d = parseInt(dParts[2], 10);

  // Search for HH:mm[:ss[.SSS]] with optional AM/PM
  var tmMatch = str.match(/(\d{1,2}):(\d{1,2})(?::(\d{1,2})(?:\.(\d{1,3}))?)?\s*(AM|PM)?/i);
  if (tmMatch) {
    var hh = parseInt(tmMatch[1], 10);
    var mm = parseInt(tmMatch[2], 10);
    var ss = tmMatch[3] ? parseInt(tmMatch[3], 10) : 0;
    var ms = tmMatch[4] ? parseInt((tmMatch[4] + '00').substring(0, 3), 10) : 0;
    var ap = (tmMatch[5] || '').toUpperCase();
    if (ap === 'PM' && hh < 12) hh += 12;
    if (ap === 'AM' && hh === 12) hh = 0;
    var dt = new Date(y, m, d, hh, mm, ss, ms);
    if (!isNaN(dt.getTime())) return dt;
  }

  return null;
}

/**
 * PAUSE / RESUME SHIFT (DEPRECATED - Fixed 1-hour break is automatically accounted for)
 */
function toggleShiftPause(payload) {
  return {
    success: true,
    shift_status: 'OPEN',
    total_break_minutes: 60,
    message: 'Break-time logging is removed. A fixed 1-hour break per day is automatically accounted for.'
  };
}

/**
 * HELPER: Calculate and Sync Break Durations
 * Fixed 1-hour (60 minutes) daily break applied automatically.
 */
function calculateAndSyncBreakDurations(ss, logId) {
  return 60;
}

/**
 * HELPER: Fetch Itemized Break Logs for Employee / Log ID
 * Deprecated: itemized break logs are removed.
 */
function getEmpBreakLogs(logId, empId, targetDate) {
  return [];
}

/**
 * CLOCK OUT ENGINE
 */
function clockOutUser(payload) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {
    return { success: false, message: 'Server busy.' };
  }

  try {
    payload = payload || {};
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!sheet) return { success: false, message: 'Attendance sheet not found.' };

    var tail = getAttendanceTailData(sheet, 450);
    var data = tail.data;
    var rowOffset = tail.rowOffset;
    if (!data || data.length <= 1) return { success: false, message: 'Active shift log not found.' };
    var headers = tail.headers;
    var map = getAttendanceHeaderMap(headers);

    var logIdIdx = map.log_id;
    var empIdx = map.emp_id;
    var emailIdx = map.email;
    var dateIdx = map.date !== -1 ? map.date : 1;
    var statusIdx = map.shift_status;
    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
    var now = new Date();
    var endStr = Utilities.formatDate(now, timeZone, 'HH:mm:ss.SSS');
    var todayStr = Utilities.formatDate(now, timeZone, 'yyyy-MM-dd');

    var reqLogId = payload && payload.log_id ? String(payload.log_id).trim() : '';
    var rowIndex = -1;
    var rowData = null;

    function scanDataForClockOut(scanRows, scanOffset) {
      var foundSheetRow = -1;
      var foundArr = null;
      // 1. Primary lookup by valid log_id
      if (reqLogId && reqLogId !== 'ATT-OPT' && logIdIdx !== -1) {
        for (var i = scanRows.length - 1; i >= 1; i--) {
          if (String(scanRows[i][logIdIdx]).trim() === reqLogId) {
            foundSheetRow = i + 1 + scanOffset;
            foundArr = scanRows[i];
            break;
          }
        }
      }

      // 2. Fallback lookup by emp_id / email (handles missing log_id, ATT-OPT, or sheet-entered rows)
      if (foundSheetRow === -1 && payload) {
        var user = getUserByEmpId(payload.emp_id) || getUserByEmail(payload.email || Session.getActiveUser().getEmail());
        var targetEmp = String((user && user.emp_id) || payload.emp_id || '').trim().toLowerCase();
        var cleanTargetEmp = targetEmp.replace(/[^a-z0-9]/g, '');
        var targetEmail = String((user && user.email) || payload.email || '').trim().toLowerCase();

        if (targetEmp || targetEmail) {
          for (var j = scanRows.length - 1; j >= 1; j--) {
            var rEmp = empIdx !== -1 ? String(scanRows[j][empIdx]).trim().toLowerCase() : '';
            var cleanREmp = rEmp.replace(/[^a-z0-9]/g, '');
            var rEmail = emailIdx !== -1 ? String(scanRows[j][emailIdx]).trim().toLowerCase() : '';
            var empOk = (targetEmp && rEmp === targetEmp) || (cleanTargetEmp && cleanREmp === cleanTargetEmp) || (targetEmail && (rEmail === targetEmail || rEmp === targetEmail));
            if (!empOk) continue;

            var rStat = statusIdx !== -1 ? String(scanRows[j][statusIdx]).trim().toUpperCase() : '';
            var rDate = normalizeDateStr(scanRows[j][dateIdx], timeZone);
            if (rStat === 'OPEN' || rDate === todayStr) {
              foundSheetRow = j + 1 + scanOffset;
              foundArr = scanRows[j];
              break;
            }
          }
        }
      }
      return { rowIndex: foundSheetRow, rowData: foundArr };
    }

    var scanRes = scanDataForClockOut(data, rowOffset);
    // Rare fallback: if sheet > tail and log wasn't in tail, scan full sheet
    if (scanRes.rowIndex === -1 && rowOffset > 0) {
      var fullData = sheet.getDataRange().getValues();
      scanRes = scanDataForClockOut(fullData, 0);
    }

    rowIndex = scanRes.rowIndex;
    rowData = scanRes.rowData;
    if (rowIndex === -1 || !rowData) return { success: false, message: 'Active shift log not found.' };

    var startIdx = map.shift_start_time;
    var rowDate = normalizeDateStr(rowData[dateIdx], timeZone) || todayStr;
    var startRaw = startIdx !== -1 ? rowData[startIdx] : '';

    var startStr = startRaw ? (startRaw instanceof Date ? Utilities.formatDate(startRaw, timeZone, 'HH:mm:ss.SSS') : String(startRaw)) : '';

    // Detect partial-day leave (HL / PERMISSION) so partial half-day shifts (e.g. 4h) aren't shortchanged by full 1h break
    var curAttPre = map.attendance_status !== -1 ? String(rowData[map.attendance_status] || '').trim().toUpperCase() : '';
    var existingLeavePre = map.leave_hours !== -1 ? (Number(rowData[map.leave_hours]) || 0) : 0;
    var isPartialLeaveRow = (curAttPre === 'HL' || curAttPre === 'PERMISSION' || curAttPre === 'PERM' || curAttPre === 'OD' || existingLeavePre > 0);

    var grossHours = 0;
    if (startStr) {
      var startTime = parseTimeStringToDate(startStr, rowDate, timeZone);
      if (startTime && !isNaN(startTime.getTime())) {
        grossHours = Math.max(0, ((now.getTime() - startTime.getTime()) / (1000 * 60 * 60)));
      }
    }

    // Standard 1-hour daily break applied automatically for regular full shifts (partial shifts <= 5.5h keep actual worked hours)
    var breakHours = (isPartialLeaveRow && grossHours > 0 && grossHours <= 5.5) ? 0.0 : 1.0;
    var totalBreakMins = breakHours * 60;
    var netWorkedHours = Math.max(0, grossHours - breakHours).toFixed(2);

    var permHrsInput = Number(payload.permission_hours);
    var existingPermIdx = map.permission_hours;
    var existingPermHrs = (existingPermIdx !== -1 && rowData[existingPermIdx] !== '') ? (Number(rowData[existingPermIdx]) || 0) : 0;
    var permHrs = (!isNaN(permHrsInput) && permHrsInput > 0) ? permHrsInput : existingPermHrs;

    var rowValues = rowData;
    if (map.total_break_minutes !== -1) rowValues[map.total_break_minutes] = totalBreakMins;
    if (map.shift_end_time !== -1) {
      sheet.getRange(rowIndex, map.shift_end_time + 1).setNumberFormat('@');
      rowValues[map.shift_end_time] = endStr;
    }
    if (map.total_shift_hours !== -1) rowValues[map.total_shift_hours] = Number(netWorkedHours);
    if (map.permission_hours !== -1) rowValues[map.permission_hours] = permHrs;
    if (map.shrinkage_hours !== -1) rowValues[map.shrinkage_hours] = permHrs + breakHours;
    if (payload.proof_url && map.proof_url !== -1) rowValues[map.proof_url] = payload.proof_url;
    if (map.shift_status !== -1) rowValues[map.shift_status] = 'CLOSED';
    if (map.attendance_status !== -1) {
      var curAtt = String(rowValues[map.attendance_status] || '').trim().toUpperCase();
      if (!curAtt || curAtt === 'NOT_CLOCKED_IN') {
        rowValues[map.attendance_status] = 'Present';
      }
    }

    sheet.getRange(rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
    SpreadsheetApp.flush();

    // Release script lock immediately so other users can clock in/out without waiting!
    lock.releaseLock();

    var empIdVal = empIdx !== -1 ? rowValues[empIdx] : (payload.emp_id || '');
    if (!payload.defer_external_sync) {
      try {
        syncExternalDailySummaryRecords(rowDate, empIdVal);
      } catch (syncErr) {
        Logger.log('Non-fatal external sync error during clockOut: ' + syncErr.toString());
      }
    }

    return {
      success: true,
      log_id: logIdIdx !== -1 ? String(rowValues[logIdIdx] || '') : reqLogId,
      total_shift_hours: netWorkedHours,
      shift_start_time: String(startStr || ''),
      shift_end_time: String(endStr),
      shift_status: 'CLOSED'
    };
  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * LEAVE & PERMISSION APPLICATION ENGINE
 */
function applyLeaveOrPermission(payload) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {
    return { success: false, message: 'Server busy.' };
  }

  try {
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!sheet) return { success: false, message: 'Attendance sheet not found.' };

    var email = (payload && payload.email) || '';
    // Look up target associate by emp_id first (critical when manager records on behalf of an associate)
    var user = null;
    if (payload && payload.emp_id) {
      user = getUserByEmpId(payload.emp_id);
    }
    if (!user) {
      email = email || Session.getActiveUser().getEmail();
      user = getUserByEmail(email);
    }
    if (!user && payload && payload.emp_id) {
      user = getUserByEmpId(payload.emp_id);
    }
    if (!user) {
      return { success: false, message: 'Access Denied: Associate account not found in User_Master. Contact Admin.' };
    }
    if (!isUserRowActive(user)) {
      return { success: false, message: 'Access Denied: Your account is currently inactive. Contact Admin.' };
    }

    var timeZone = getScriptTimeZoneSafe(ss);
    var targetDate = normalizeDateStr(payload.date, timeZone) || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var data = sheet.getDataRange().getValues();
    if (data.length === 0 || attendanceHeadersNeedSync(data[0])) {
      ensureAttendanceHeaders(sheet);
      data = sheet.getDataRange().getValues();
    }
    var headers = data[0];
    var map = getAttendanceHeaderMap(headers);

    var empIdx = map.emp_id;
    var dateIdx = map.date !== -1 ? map.date : 1;

    var rawLeaveCode = String(payload.leave_type || payload.category || 'PL').trim().toUpperCase();
    var leaveCode = rawLeaveCode;
    if (leaveCode === 'WEEK OFF' || leaveCode === 'WEEKOFF') leaveCode = 'WO';
    if (leaveCode === 'HOLIDAY') leaveCode = 'HOLIDAY';
    var isShiftOnlyUpdate = (leaveCode === 'SHIFT_UPDATE' || leaveCode === 'SHIFT_CHANGE' || leaveCode === 'SHIFT');
    var isPresentOverride = (leaveCode === 'PRESENT');
    var isScheduleOff = !isPresentOverride && !isShiftOnlyUpdate && (leaveCode === 'WO' || leaveCode === 'HOLIDAY');
    var isFullDayLeave = !isScheduleOff && !isPresentOverride && !isShiftOnlyUpdate && (leaveCode === 'PL' || leaveCode === 'UL' || leaveCode === 'ABSENT');
    var isShortPerm = !isScheduleOff && !isPresentOverride && !isShiftOnlyUpdate && (leaveCode === 'PERM' || leaveCode === 'PERMISSION' || leaveCode === 'OD');
    var permHrs = isShortPerm ? (Number(payload.permission_hours) || 2.0) : 0.0;
    var shiftType = normalizeShiftType(payload.shift_type || payload.shift || user.default_shift || 'General');
    var stdShiftHours = getApplicableWorkingHours(user, { shift_type: shiftType });
    var leaveHours = (isScheduleOff || isPresentOverride || isShiftOnlyUpdate) ? 0 : (isFullDayLeave ? stdShiftHours : (leaveCode === 'HL' ? Number((stdShiftHours / 2.0).toFixed(2)) : permHrs));
    var shrinkageHrs = leaveHours;
    var proofUrl = payload.proof_url || '';
    var clientName = payload.active_client || user.default_client || 'iMerit';
    var projName = payload.active_project || user.default_project || 'Pravah';
    var remarks = payload.remarks || (isShiftOnlyUpdate ? ('Manager updated shift: ' + shiftType) : (isPresentOverride ? ('Manager manual shift override: Present (' + shiftType + ')') : (isScheduleOff ? (leaveCode === 'WO' ? 'Week Off' : 'Holiday') : '')));

    var userEmpLower = String(user.emp_id || '').trim().toLowerCase();
    var cleanUserEmpLower = userEmpLower.replace(/[^a-z0-9]/g, '');

    // Check if an attendance row already exists for target date
    for (var i = 1; i < data.length; i++) {
      var rowDate = normalizeDateStr(data[i][dateIdx], timeZone);
      var rowEmp = empIdx !== -1 ? String(data[i][empIdx]).trim().toLowerCase() : '';
      var cleanRowEmp = rowEmp.replace(/[^a-z0-9]/g, '');

      if ((rowEmp === userEmpLower || (cleanUserEmpLower && cleanRowEmp === cleanUserEmpLower)) && rowDate === targetDate) {
        var rowIndex = i + 1;
        var existingStatusIdx = map.shift_status;
        var existingStatus = existingStatusIdx !== -1 ? String(data[i][existingStatusIdx]).trim().toUpperCase() : '';
        var existingAttStatus = (map.attendance_status !== -1) ? String(data[i][map.attendance_status]).trim() : '';
        var existingEndVal = (map.shift_end_time !== -1) ? String(data[i][map.shift_end_time] || '').trim() : '';
        var hasValidEndTime = existingEndVal !== '' && existingEndVal !== '--:--';

        var newShiftStatus = isShiftOnlyUpdate ? (existingStatus || 'NOT_CLOCKED_IN') : (isPresentOverride ? (hasValidEndTime ? 'CLOSED' : (existingStatus === 'OPEN' ? 'OPEN' : 'CLOSED')) : (isScheduleOff ? leaveCode : (isFullDayLeave ? 'LEAVE_CLOSED' : (existingStatus && existingStatus !== 'NOT_CLOCKED_IN' ? existingStatus : 'NOT_CLOCKED_IN'))));
        var attStatus = isShiftOnlyUpdate ? (existingAttStatus || (existingStatus === 'OPEN' || existingStatus === 'CLOSED' ? 'Present' : 'NOT_CLOCKED_IN')) : (isPresentOverride ? 'Present' : (isScheduleOff ? leaveCode : (isFullDayLeave ? leaveCode : (leaveCode === 'HL' ? 'HL' : (existingStatus === 'OPEN' || existingStatus === 'CLOSED' ? 'Present' : leaveCode)))));

        var rowValues = data[i];
        if (map.shift_type !== -1) rowValues[map.shift_type] = shiftType;
        if (map.attendance_status !== -1) rowValues[map.attendance_status] = attStatus;
        if (map.shift_status !== -1) rowValues[map.shift_status] = newShiftStatus;
        if (map.email !== -1 && !rowValues[map.email] && user.email) rowValues[map.email] = user.email;

        if (isShiftOnlyUpdate) {
          // If the employee already had leave recorded, adjust leave hours to match the new shift benchmark
          var existingLeaveHrsIdx = map.leave_hours;
          var existingLeaveHrs = existingLeaveHrsIdx !== -1 ? Number(rowValues[existingLeaveHrsIdx]) || 0 : 0;
          if (existingLeaveHrs > 0) {
            var updatedLeaveHrs = (existingAttStatus.toUpperCase() === 'HL') ? (stdShiftHours / 2.0) : stdShiftHours;
            if (map.leave_hours !== -1) rowValues[map.leave_hours] = updatedLeaveHrs;
            if (map.shrinkage_hours !== -1) rowValues[map.shrinkage_hours] = updatedLeaveHrs;
            leaveHours = updatedLeaveHrs;
          }
          // If shift was manual override or closed without explicit punch times, update total_shift_hours to new standard
          var hrsIdx = map.total_shift_hours;
          var existingHrs = (hrsIdx !== -1) ? Number(rowValues[hrsIdx]) : 0;
          if (hrsIdx !== -1 && existingHrs > 0 && !hasValidEndTime) {
            rowValues[hrsIdx] = stdShiftHours;
          }
        } else {
          if (map.permission_hours !== -1) rowValues[map.permission_hours] = permHrs;
          if (map.shrinkage_hours !== -1) rowValues[map.shrinkage_hours] = shrinkageHrs;
          if (map.leave_hours !== -1) rowValues[map.leave_hours] = leaveHours;
          if (map.proof_url !== -1 && proofUrl) rowValues[map.proof_url] = proofUrl;

          if (isPresentOverride) {
            var startIdx = map.shift_start_time;
            var endIdx = map.shift_end_time;
            var hrsIdx = map.total_shift_hours;

            var existingStart = (startIdx !== -1) ? String(rowValues[startIdx] || '').trim() : '';
            var existingEnd = (endIdx !== -1) ? String(rowValues[endIdx] || '').trim() : '';
            var existingHrs = (hrsIdx !== -1) ? Number(rowValues[hrsIdx]) : 0;

            var defaultStart = (shiftType === '1st') ? '06:00:00' : ((shiftType === 'Afternoon') ? '14:00:00' : ((shiftType === '2nd') ? '22:00:00' : '09:00:00'));
            var defaultEnd = (shiftType === '1st') ? '14:00:00' : ((shiftType === 'Afternoon') ? '22:00:00' : ((shiftType === '2nd') ? '06:00:00' : '18:00:00'));

            if (startIdx !== -1 && (!existingStart || existingStart === '--:--')) {
              rowValues[startIdx] = defaultStart;
            }
            if (newShiftStatus === 'CLOSED') {
              if (endIdx !== -1 && !hasValidEndTime) {
                rowValues[endIdx] = defaultEnd;
              }
              if (hrsIdx !== -1) {
                rowValues[hrsIdx] = (existingHrs > 0) ? existingHrs : stdShiftHours;
              }
            }
          } else if (isFullDayLeave || isScheduleOff) {
            if (map.shift_start_time !== -1) rowValues[map.shift_start_time] = '';
            if (map.shift_end_time !== -1) rowValues[map.shift_end_time] = '';
            if (map.total_shift_hours !== -1) rowValues[map.total_shift_hours] = 0;
          }
        }
        if (map.active_client !== -1 && clientName) rowValues[map.active_client] = clientName;
        if (map.active_project !== -1 && projName) rowValues[map.active_project] = projName;
        if (map.user_remarks !== -1 && remarks) {
          var existingUserRem = String(data[i][map.user_remarks] || '').trim();
          var updatedUserRem = existingUserRem ? (existingUserRem + ' | Update: ' + remarks) : remarks;
          rowValues[map.user_remarks] = updatedUserRem;
        }

        sheet.getRange(rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
        SpreadsheetApp.flush();
        lock.releaseLock();
        try { syncExternalDailySummaryRecords(targetDate, user.emp_id); } catch (e) {}

        var returnMsg = isShiftOnlyUpdate ? ('Updated shift for ' + user.emp_name + ' to ' + shiftType + ' (' + stdShiftHours + ' hrs benchmark)') :
          (isPresentOverride ? ('Updated attendance: Present (' + shiftType + ' - ' + stdShiftHours + ' hrs shift recorded)') :
          ('Updated attendance record: ' + leaveCode + ' for ' + user.emp_name + ' (' + shiftType + ' - ' + leaveHours + ' hrs leave/permission recorded)'));

        return {
          success: true,
          shift_status: newShiftStatus,
          attendance_status: attStatus,
          permission_hours: permHrs,
          leave_hours: leaveHours,
          shift_type: shiftType,
          message: returnMsg
        };
      }
    }

    // New Row Creation
    var cleanEmpIdLeave = String(user.emp_id || '').trim().replace(/[^a-zA-Z0-9]/g, '');
    var logId = 'ATT-' + targetDate.replace(/-/g, '') + (cleanEmpIdLeave ? '-' + cleanEmpIdLeave : '') + '-' + Math.floor(100000 + Math.random() * 900000);
    var newRow = new Array(headers.length);
    for (var h = 0; h < headers.length; h++) newRow[h] = '';

    var newShiftStatus = isShiftOnlyUpdate ? 'NOT_CLOCKED_IN' : (isPresentOverride ? 'CLOSED' : (isScheduleOff ? leaveCode : (isFullDayLeave ? 'LEAVE_CLOSED' : 'NOT_CLOCKED_IN')));
    var attStatus = isShiftOnlyUpdate ? 'NOT_CLOCKED_IN' : (isPresentOverride ? 'Present' : (isScheduleOff ? leaveCode : (isFullDayLeave ? leaveCode : (leaveCode === 'HL' ? 'HL' : 'Present'))));
    var defaultStart = (shiftType === '1st') ? '06:00:00' : ((shiftType === 'Afternoon') ? '14:00:00' : ((shiftType === '2nd') ? '22:00:00' : '09:00:00'));
    var defaultEnd = (shiftType === '1st') ? '14:00:00' : ((shiftType === 'Afternoon') ? '22:00:00' : ((shiftType === '2nd') ? '06:00:00' : '18:00:00'));

    if (map.log_id !== -1) newRow[map.log_id] = logId;
    if (map.date !== -1) newRow[map.date] = targetDate;
    if (map.emp_id !== -1) newRow[map.emp_id] = user.emp_id;
    if (map.emp_name !== -1) newRow[map.emp_name] = user.emp_name;
    if (map.email !== -1) newRow[map.email] = user.email || '';
    if (map.attendance_status !== -1) newRow[map.attendance_status] = attStatus;
    if (map.permission_hours !== -1) newRow[map.permission_hours] = permHrs;
    if (map.leave_hours !== -1) newRow[map.leave_hours] = leaveHours;
    if (map.shift_type !== -1) newRow[map.shift_type] = shiftType;
    if (map.shift_start_time !== -1) newRow[map.shift_start_time] = isPresentOverride ? defaultStart : '';
    if (map.shift_end_time !== -1) newRow[map.shift_end_time] = isPresentOverride ? defaultEnd : '';
    if (map.total_shift_hours !== -1) newRow[map.total_shift_hours] = isPresentOverride ? stdShiftHours : 0;
    if (map.shrinkage_hours !== -1) newRow[map.shrinkage_hours] = shrinkageHrs;
    if (map.proof_url !== -1) newRow[map.proof_url] = proofUrl;
    if (map.shift_status !== -1) newRow[map.shift_status] = newShiftStatus;
    if (map.total_break_minutes !== -1) newRow[map.total_break_minutes] = 60;
    if (map.created_at !== -1) newRow[map.created_at] = new Date();
    if (map.active_client !== -1) newRow[map.active_client] = clientName;
    if (map.active_project !== -1) newRow[map.active_project] = projName;
    if (map.user_remarks !== -1) newRow[map.user_remarks] = remarks;

    writeRowAtLastContent(sheet, data, newRow);
    SpreadsheetApp.flush();
    lock.releaseLock();
    try { syncExternalDailySummaryRecords(targetDate, user.emp_id); } catch (e) {}

    var returnMsgNew = isShiftOnlyUpdate ? ('Assigned shift ' + shiftType + ' (' + stdShiftHours + ' hrs) to ' + user.emp_name) :
      (isPresentOverride ? ('Recorded Present shift (' + shiftType + ' - ' + stdShiftHours + ' hrs) for ' + user.emp_name) :
      ('Submitted ' + leaveCode + ' for ' + user.emp_name + ' (' + shiftType + ' - ' + leaveHours + ' hrs leave/permission recorded)'));

    return {
      success: true,
      log_id: logId,
      shift_status: newShiftStatus,
      attendance_status: attStatus,
      permission_hours: permHrs,
      leave_hours: leaveHours,
      shift_type: shiftType,
      message: returnMsgNew
    };
  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * SET EMPLOYEE SCHEDULE STATUS (Single-Click Week Off / Holiday for Managers)
 * Sets WO, HOLIDAY, or CLEAR for a specific employee and date.
 */
function setEmployeeScheduleStatus(payload) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {
    return { success: false, message: 'Server busy. Please try again.' };
  }

  try {
    var empId = payload ? String(payload.emp_id || '').trim() : '';
    var dateStr = payload ? String(payload.date || '').trim() : '';
    var status = payload ? String(payload.status || '').trim().toUpperCase() : '';

    if (!empId) return { success: false, message: 'Missing employee ID.' };
    if (!dateStr) return { success: false, message: 'Missing target date.' };

    var user = getUserByEmpId(empId) || getUserByEmail(empId);
    if (!user) return { success: false, message: 'Employee not found: ' + empId };

    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!attSheet) return { success: false, message: 'Attendance sheet not found.' };

    var timeZone = getScriptTimeZoneSafe(ss);
    var normalizedTargetDate = normalizeDateStr(dateStr, timeZone) || dateStr;

    var data = attSheet.getDataRange().getValues();
    if (data.length === 0 || attendanceHeadersNeedSync(data[0])) {
      ensureAttendanceHeaders(attSheet);
      data = attSheet.getDataRange().getValues();
    }
    var headers = data[0];
    var map = getAttendanceHeaderMap(headers);
    var empIdx = map.emp_id;
    var dateIdx = map.date !== -1 ? map.date : 1;
    var attStatusIdx = map.attendance_status;
    var shiftStatusIdx = map.shift_status;
    var shiftHrsIdx = map.total_shift_hours;
    var leaveHrsIdx = map.leave_hours;
    var remarksIdx = map.user_remarks;
    var shiftTypeIdx = map.shift_type;

    var foundRow = -1;
    var empLower = String(user.emp_id || empId).trim().toLowerCase();
    var cleanTargetEmp = empLower.replace(/[^a-z0-9]/g, '');

    for (var r = 1; r < data.length; r++) {
      var rEmp = empIdx !== -1 ? String(data[r][empIdx]).trim().toLowerCase() : '';
      var cleanREmp = rEmp.replace(/[^a-z0-9]/g, '');
      var rDate = normalizeDateStr(data[r][dateIdx], timeZone);
      if ((rEmp === empLower || (cleanTargetEmp && cleanREmp === cleanTargetEmp)) && rDate === normalizedTargetDate) {
        foundRow = r + 1;
        break;
      }
    }

    var defaultShift = normalizeShiftType(user.default_shift || 'General');

    if (status === 'CLEAR') {
      if (foundRow !== -1) {
        var clearRow = data[foundRow - 1].slice();
        if (attStatusIdx !== -1) clearRow[attStatusIdx] = 'NOT_CLOCKED_IN';
        if (shiftStatusIdx !== -1) clearRow[shiftStatusIdx] = 'NOT_CLOCKED_IN';
        if (shiftHrsIdx !== -1) clearRow[shiftHrsIdx] = 0;
        if (leaveHrsIdx !== -1) clearRow[leaveHrsIdx] = 0;
        if (remarksIdx !== -1) clearRow[remarksIdx] = '';
        attSheet.getRange(foundRow, 1, 1, clearRow.length).setValues([clearRow]);
      }
      SpreadsheetApp.flush();
      lock.releaseLock();
      try { syncExternalDailySummaryRecords(normalizedTargetDate, user.emp_id); } catch (e) {}
      return { success: true, emp_id: user.emp_id, date: normalizedTargetDate, status: 'NOT_CLOCKED_IN', message: 'Cleared status for ' + user.emp_name };
    }

    var statusLabel = (status === 'WO' || status === 'WEEK_OFF' || status === 'WEEKOFF') ? 'WO' : 'HOLIDAY';
    var remarks = (statusLabel === 'WO') ? 'Week Off set by Manager' : 'Holiday set by Manager';

    if (foundRow !== -1) {
      var updSchRow = data[foundRow - 1].slice();
      if (attStatusIdx !== -1) updSchRow[attStatusIdx] = statusLabel;
      if (shiftStatusIdx !== -1) updSchRow[shiftStatusIdx] = statusLabel;
      if (shiftHrsIdx !== -1) updSchRow[shiftHrsIdx] = 0;
      if (leaveHrsIdx !== -1) updSchRow[leaveHrsIdx] = 0;
      if (remarksIdx !== -1) updSchRow[remarksIdx] = remarks;
      attSheet.getRange(foundRow, 1, 1, updSchRow.length).setValues([updSchRow]);
    } else {
      var logId = 'ATT-' + normalizedTargetDate.replace(/-/g, '') + '-' + String(user.emp_id || empId).replace(/[^a-zA-Z0-9]/g, '') + '-' + Math.floor(100000 + Math.random() * 900000);
      var newRow = new Array(headers.length);
      for (var h = 0; h < headers.length; h++) newRow[h] = '';
      if (map.log_id !== -1) newRow[map.log_id] = logId;
      if (map.date !== -1) newRow[map.date] = normalizedTargetDate;
      if (empIdx !== -1) newRow[empIdx] = user.emp_id;
      if (map.emp_name !== -1) newRow[map.emp_name] = user.emp_name;
      if (map.email !== -1) newRow[map.email] = user.email || '';
      if (attStatusIdx !== -1) newRow[attStatusIdx] = statusLabel;
      if (shiftStatusIdx !== -1) newRow[shiftStatusIdx] = statusLabel;
      if (shiftTypeIdx !== -1) newRow[shiftTypeIdx] = defaultShift;
      if (shiftHrsIdx !== -1) newRow[shiftHrsIdx] = 0;
      if (leaveHrsIdx !== -1) newRow[leaveHrsIdx] = 0;
      if (map.total_break_minutes !== -1) newRow[map.total_break_minutes] = 60;
      if (map.active_client !== -1) newRow[map.active_client] = user.default_client || 'iMerit';
      if (map.active_project !== -1) newRow[map.active_project] = user.default_project || 'Pravah';
      if (remarksIdx !== -1) newRow[remarksIdx] = remarks;
      if (map.created_at !== -1) newRow[map.created_at] = new Date();

      writeRowAtLastContent(attSheet, data, newRow);
    }

    SpreadsheetApp.flush();
    lock.releaseLock();
    try { syncExternalDailySummaryRecords(normalizedTargetDate, user.emp_id); } catch (e) {}
    return {
      success: true,
      emp_id: user.emp_id,
      date: normalizedTargetDate,
      status: statusLabel,
      message: 'Set ' + statusLabel + ' for ' + user.emp_name + ' on ' + normalizedTargetDate
    };
  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * MANAGER DIRECT MARK LEAVE ENGINE (Supports Today & Past Dates, WO and Holiday)
 */
function markLeaveOnBehalfByManager(payload) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {
    return { success: false, message: 'Server busy.' };
  }

  try {
    if (!payload || !payload.emp_id) {
      return { success: false, message: 'Employee ID is required.' };
    }

    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!sheet) return { success: false, message: 'Attendance sheet not found.' };

    var user = getUserByEmpId(payload.emp_id) || getUserByEmail(payload.email || payload.emp_id);
    if (!user) return { success: false, message: 'Employee not found in User_Master.' };

    var timeZone = getScriptTimeZoneSafe(ss);
    var targetDate = normalizeDateStr(payload.date, timeZone) || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var rawLeaveCode = String(payload.leave_type || 'UL').trim().toUpperCase();
    var leaveCode = rawLeaveCode;
    if (leaveCode === 'WEEK OFF' || leaveCode === 'WEEKOFF') leaveCode = 'WO';
    if (leaveCode === 'HOLIDAY') leaveCode = 'HOLIDAY';

    var isScheduleOff = (leaveCode === 'WO' || leaveCode === 'HOLIDAY');
    var isFullDayLeave = !isScheduleOff && (leaveCode === 'PL' || leaveCode === 'UL' || leaveCode === 'ABSENT');
    var isShortPermAdmin = !isScheduleOff && (leaveCode === 'PERM' || leaveCode === 'PERMISSION' || leaveCode === 'OD');
    var permHrs = isShortPermAdmin ? (Number(payload.permission_hours) || 2.0) : 0.0;
    var shiftType = normalizeShiftType(payload.shift_type || payload.shift || user.default_shift || 'General');
    var stdShiftHours = getApplicableWorkingHours(user, { shift_type: shiftType });
    var leaveHours = isScheduleOff ? 0 : (isFullDayLeave ? stdShiftHours : (leaveCode === 'HL' ? Number((stdShiftHours / 2.0).toFixed(2)) : permHrs));
    var shrinkageHrs = leaveHours;
    var remarks = payload.remarks ? ('Manager Note: ' + payload.remarks) : (isScheduleOff ? (leaveCode === 'WO' ? 'Week Off set by Manager' : 'Holiday set by Manager') : 'Marked by Manager');

    var data = sheet.getDataRange().getValues();
    if (data.length === 0 || attendanceHeadersNeedSync(data[0])) {
      ensureAttendanceHeaders(sheet);
      data = sheet.getDataRange().getValues();
    }
    var headers = data[0];
    var map = getAttendanceHeaderMap(headers);
    var empIdx = map.emp_id;
    var dateIdx = map.date !== -1 ? map.date : 1;

    var targetEmpLower = String(user.emp_id || '').trim().toLowerCase();
    var cleanTargetEmp = targetEmpLower.replace(/[^a-z0-9]/g, '');

    for (var i = 1; i < data.length; i++) {
      var rowDate = normalizeDateStr(data[i][dateIdx], timeZone);
      var rowEmp = empIdx !== -1 ? String(data[i][empIdx]).trim().toLowerCase() : '';
      var cleanRowEmp = rowEmp.replace(/[^a-z0-9]/g, '');

      if ((rowEmp === targetEmpLower || (cleanTargetEmp && cleanRowEmp === cleanTargetEmp)) && rowDate === targetDate) {
        var rowIndex = i + 1;
        var newShiftStatus = isScheduleOff ? leaveCode : (isFullDayLeave ? 'LEAVE_CLOSED' : 'NOT_CLOCKED_IN');

        var rowValues = data[i];
        if (map.attendance_status !== -1) rowValues[map.attendance_status] = leaveCode;
        if (map.permission_hours !== -1) rowValues[map.permission_hours] = permHrs;
        if (map.shrinkage_hours !== -1) rowValues[map.shrinkage_hours] = shrinkageHrs;
        if (map.leave_hours !== -1) rowValues[map.leave_hours] = leaveHours;
        if (map.shift_type !== -1) rowValues[map.shift_type] = shiftType;
        if (map.shift_status !== -1) rowValues[map.shift_status] = newShiftStatus;
        if (isFullDayLeave || isScheduleOff) {
          if (map.shift_start_time !== -1) rowValues[map.shift_start_time] = '';
          if (map.shift_end_time !== -1) rowValues[map.shift_end_time] = '';
          if (map.total_shift_hours !== -1) rowValues[map.total_shift_hours] = 0;
        }
        if (map.user_remarks !== -1) {
          var existingRem = String(data[i][map.user_remarks] || '').trim();
          var combinedRem = existingRem ? (existingRem + ' | ' + remarks) : remarks;
          rowValues[map.user_remarks] = combinedRem;
        }

        sheet.getRange(rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
        SpreadsheetApp.flush();
        lock.releaseLock();
        try { syncExternalDailySummaryRecords(targetDate, user.emp_id); } catch (e) {}
        return {
          success: true,
          shift_status: newShiftStatus,
          attendance_status: leaveCode,
          leave_hours: leaveHours,
          shift_type: shiftType,
          message: 'Successfully updated status for ' + user.emp_name + ' on ' + targetDate + ' as ' + leaveCode
        };
      }
    }

    // New Row Creation for target date
    var cleanEmpIdAdmin = String(user.emp_id || '').trim().replace(/[^a-zA-Z0-9]/g, '');
    var logId = 'ATT-' + targetDate.replace(/-/g, '') + (cleanEmpIdAdmin ? '-' + cleanEmpIdAdmin : '') + '-' + Math.floor(100000 + Math.random() * 900000);
    var newRow = new Array(headers.length);
    for (var h = 0; h < headers.length; h++) newRow[h] = '';

    var newShiftStatus = isScheduleOff ? leaveCode : (isFullDayLeave ? 'LEAVE_CLOSED' : 'NOT_CLOCKED_IN');

    if (map.log_id !== -1) newRow[map.log_id] = logId;
    if (map.date !== -1) newRow[map.date] = targetDate;
    if (map.emp_id !== -1) newRow[map.emp_id] = user.emp_id;
    if (map.emp_name !== -1) newRow[map.emp_name] = user.emp_name;
    if (map.email !== -1) newRow[map.email] = user.email || '';
    if (map.attendance_status !== -1) newRow[map.attendance_status] = leaveCode;
    if (map.permission_hours !== -1) newRow[map.permission_hours] = permHrs;
    if (map.leave_hours !== -1) newRow[map.leave_hours] = leaveHours;
    if (map.shift_type !== -1) newRow[map.shift_type] = shiftType;
    if (map.shift_start_time !== -1) newRow[map.shift_start_time] = '';
    if (map.shift_end_time !== -1) newRow[map.shift_end_time] = '';
    if (map.total_shift_hours !== -1) newRow[map.total_shift_hours] = 0;
    if (map.shrinkage_hours !== -1) newRow[map.shrinkage_hours] = shrinkageHrs;
    if (map.shift_status !== -1) newRow[map.shift_status] = newShiftStatus;
    if (map.total_break_minutes !== -1) newRow[map.total_break_minutes] = 60;
    if (map.created_at !== -1) newRow[map.created_at] = new Date();
    if (map.active_client !== -1) newRow[map.active_client] = user.default_client || 'iMerit';
    if (map.active_project !== -1) newRow[map.active_project] = user.default_project || 'Pravah';
    if (map.user_remarks !== -1) newRow[map.user_remarks] = remarks;

    writeRowAtLastContent(sheet, data, newRow);
    SpreadsheetApp.flush();
    lock.releaseLock();
    try { syncExternalDailySummaryRecords(targetDate, user.emp_id); } catch (e) {}

    return {
      success: true,
      log_id: logId,
      shift_status: newShiftStatus,
      attendance_status: leaveCode,
      leave_hours: leaveHours,
      shift_type: shiftType,
      message: 'Successfully marked ' + leaveCode + ' for ' + user.emp_name + ' on ' + targetDate
    };

  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * DAILY AUTO-ATTENDANCE TRIGGER
 * If staff has not clocked in by 11:00 AM, auto-marks as UL (Unplanned Leave)
 */
function autoMarkUnappliedAbsences() {
  try {
    var ss = getSpreadsheet();
    if (!ss) return;
    var uSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
    var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!uSheet || !attSheet) return;

    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

    ensureAttendanceHeaders(attSheet);
    var aData = attSheet.getDataRange().getValues();
    var aHeaders = aData[0];
    var aMap = getAttendanceHeaderMap(aHeaders);
    var aDateIdx = aMap.date !== -1 ? aMap.date : 1;
    var aEmpIdx = aMap.emp_id;
    var statusIdx = aMap.shift_status;
    var attIdx = aMap.attendance_status;

    var loggedMap = {};
    for (var i = 1; i < aData.length; i++) {
      var rowDate = normalizeDateStr(aData[i][aDateIdx], timeZone);
      if (rowDate === todayStr) {
        var empIdVal = aEmpIdx !== -1 ? String(aData[i][aEmpIdx]).trim().toLowerCase() : '';
        var rStat = statusIdx !== -1 ? String(aData[i][statusIdx] || '').trim().toUpperCase() : '';
        var rAtt = attIdx !== -1 ? String(aData[i][attIdx] || '').trim().toUpperCase() : '';
        if (empIdVal) {
          // Only mark unapplied absence if no actual attendance/leave/schedule row exists (or upgrade NOT_CLOCKED_IN baseline)
          var hasRealStatus = (rStat && rStat !== 'NOT_CLOCKED_IN') || (rAtt && rAtt !== 'NOT_CLOCKED_IN');
          if (hasRealStatus) {
            loggedMap[empIdVal] = true;
            loggedMap[empIdVal.replace(/[^a-z0-9]/g, '')] = true;
          }
        }
      }
    }

    var uData = uSheet.getDataRange().getValues();
    if (uData.length <= 1) return;
    var uHeaders = uData[0];
    var seenUsers = {};
    var rowsToAppend = [];

    for (var u = 1; u < uData.length; u++) {
      var uObj = buildSanitizedRowObject(uHeaders, uData[u], timeZone);
      var empId = String(uObj.emp_id || '').trim();
      if (!empId || !isUserRowActive(uObj)) continue;
      var cleanId = empId.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (seenUsers[cleanId]) continue;
      seenUsers[cleanId] = true;

      var uRole = String(uObj.app_role || uObj.role || '').trim().toLowerCase();
      if (uRole === 'management admin' || uRole === 'management_admin' || uRole === 'management' || uRole === 'super admin' || uRole === 'superadmin') {
        continue; // Skip Management Admins
      }

      if (!loggedMap[empId.toLowerCase()] && !loggedMap[cleanId]) {
        var shiftName = normalizeShiftType(uObj.default_shift || 'General');
        var applicableHrs = getApplicableWorkingHours(uObj, { shift_type: shiftName });
        var cleanEmpIdAuto = empId.replace(/[^a-zA-Z0-9]/g, '');
        var logId = 'ATT-' + todayStr.replace(/-/g, '') + (cleanEmpIdAuto ? '-' + cleanEmpIdAuto : '') + '-' + Math.floor(100000 + Math.random() * 900000);
        var newRow = new Array(aHeaders.length);
        for (var h = 0; h < aHeaders.length; h++) newRow[h] = '';

        if (aMap.log_id !== -1) newRow[aMap.log_id] = logId;
        if (aMap.date !== -1) newRow[aMap.date] = todayStr;
        if (aMap.emp_id !== -1) newRow[aMap.emp_id] = empId;
        if (aMap.emp_name !== -1) newRow[aMap.emp_name] = uObj.emp_name || '';
        if (aMap.email !== -1) newRow[aMap.email] = uObj.email || '';
        if (aMap.attendance_status !== -1) newRow[aMap.attendance_status] = 'UL';
        if (aMap.permission_hours !== -1) newRow[aMap.permission_hours] = 0.0;
        if (aMap.leave_hours !== -1) newRow[aMap.leave_hours] = applicableHrs;
        if (aMap.shift_type !== -1) newRow[aMap.shift_type] = shiftName;
        if (aMap.shift_start_time !== -1) newRow[aMap.shift_start_time] = '';
        if (aMap.shift_end_time !== -1) newRow[aMap.shift_end_time] = '';
        if (aMap.total_shift_hours !== -1) newRow[aMap.total_shift_hours] = 0;
        if (aMap.shrinkage_hours !== -1) newRow[aMap.shrinkage_hours] = applicableHrs;
        if (aMap.shift_status !== -1) newRow[aMap.shift_status] = 'LEAVE_CLOSED';
        if (aMap.total_break_minutes !== -1) newRow[aMap.total_break_minutes] = 60;
        if (aMap.created_at !== -1) newRow[aMap.created_at] = new Date();
        if (aMap.active_client !== -1) newRow[aMap.active_client] = uObj.default_client || 'iMerit';
        if (aMap.active_project !== -1) newRow[aMap.active_project] = uObj.default_project || 'Pravah';
        if (aMap.user_remarks !== -1) newRow[aMap.user_remarks] = 'Automated System Marking: Unapplied Leave';

        rowsToAppend.push(newRow);
        loggedMap[cleanId] = true;
      }
    }

    if (rowsToAppend.length > 0) {
      var insertAt = attSheet.getLastRow() + 1;
      attSheet.getRange(insertAt, 1, rowsToAppend.length, aHeaders.length).setValues(rowsToAppend);
      SpreadsheetApp.flush();
    }
    try { syncDailySummaryRecordsBatchForDate(todayStr); } catch (e) {}
  } catch (err) {
    Logger.log('autoMarkUnappliedAbsences Error: ' + err.toString());
  }
}

/**
 * TASK LOGGING ENGINE (Cleaned: No AHT calculations, captures Client, Project, Activity, Hours Worked)
 */
function logTaskEntry(payload) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {
    return { success: false, message: 'Server busy.' };
  }

  try {
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS) || ss.insertSheet(SHEET_NAMES.PROJECT_LOGS);
    var dVals = sheet.getDataRange().getValues();
    if (dVals.length === 0 || projectLogsHeadersNeedSync(dVals[0])) {
      ensureProjectLogsHeaders(sheet);
      dVals = sheet.getDataRange().getValues();
    }

    var email = payload.email || Session.getActiveUser().getEmail();
    var user = (payload.emp_id ? getUserByEmpId(payload.emp_id) : null) || getUserByEmail(email);
    if (!user) {
      return { success: false, message: 'Access Denied: Your account has been removed from User_Master. Contact Admin.' };
    }
    if (!isUserRowActive(user)) {
      return { success: false, message: 'Access Denied: Your account is currently inactive. Contact Admin.' };
    }

    var timeZone = getScriptTimeZoneSafe(ss);
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var cleanEmpIdTask = String(user.emp_id || '').trim().replace(/[^a-zA-Z0-9]/g, '');
    var taskLogId = 'TASK-' + todayStr.replace(/-/g, '') + (cleanEmpIdTask ? '-' + cleanEmpIdTask : '') + '-' + Math.floor(100000 + Math.random() * 900000);

    var actType = normalizeActivityType(payload.activity_type);
    var clientName = String(payload.active_client || '').trim();
    var projectName = String(payload.active_project || '').trim();

    var actualLoggedHrs = 0;
    if (payload.actual_worked_hours !== undefined && payload.actual_worked_hours !== null && payload.actual_worked_hours !== '') {
      actualLoggedHrs = Number(payload.actual_worked_hours) || 0;
    } else if (payload.hours_worked !== undefined && payload.hours_worked !== null && payload.hours_worked !== '') {
      actualLoggedHrs = Number(payload.hours_worked) || 0;
    }

    var now = new Date();
    if (actualLoggedHrs <= 0 && payload.work_start_time && payload.work_end_time) {
      var legacyStart = parseTimeStringToDate(payload.work_start_time, todayStr, timeZone);
      var legacyEnd = parseTimeStringToDate(payload.work_end_time, todayStr, timeZone);
      if (legacyStart && legacyEnd && legacyEnd > legacyStart) {
        actualLoggedHrs = Math.max(0.01, (legacyEnd.getTime() - legacyStart.getTime()) / (1000 * 60 * 60));
      }
    }
    if (actualLoggedHrs <= 0) {
      return { success: false, message: 'Please enter valid worked hours (> 0).' };
    }
    actualLoggedHrs = Number(actualLoggedHrs.toFixed(2));

    var hList = dVals[0];
    var tMap = getProjectLogsHeaderMap(hList);

    var targetDate = payload.date ? (normalizeDateStr(payload.date, timeZone) || todayStr) : todayStr;
    var cleanTargetEmp = String(user.emp_id || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');

    var isEditRow = false;
    var existingRow = null;
    if (payload.task_log_id && tMap.task_log_id !== -1) {
      for (var r = 1; r < dVals.length; r++) {
        if (String(dVals[r][tMap.task_log_id]).trim() === String(payload.task_log_id).trim()) {
          taskLogId = payload.task_log_id;
          isEditRow = r + 1;
          existingRow = dVals[r];
          break;
        }
      }
    }

    // If creating a new task on targetDate and user has an empty baseline/leave placeholder row, upgrade it in-place
    // Guard: never overwrite an existing row that already holds a TASK- ID or real work log details
    if (!isEditRow && tMap.emp_id !== -1) {
      for (var pr = 1; pr < dVals.length; pr++) {
        var rEmpClean = String(dVals[pr][tMap.emp_id] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
        if (!cleanTargetEmp || rEmpClean !== cleanTargetEmp) continue;
        var rDtRaw = (tMap.date !== -1 && dVals[pr][tMap.date]) ? dVals[pr][tMap.date] :
                     (tMap.created_at !== -1 && dVals[pr][tMap.created_at] ? dVals[pr][tMap.created_at] :
                     (tMap.work_start_time !== -1 ? dVals[pr][tMap.work_start_time] : ''));
        var rDt = normalizeDateStr(rDtRaw, timeZone);
        if (rDt === targetDate) {
          var candObj = buildSanitizedRowObject(hList, dVals[pr], timeZone);
          var candTaskId = tMap.task_log_id !== -1 ? String(dVals[pr][tMap.task_log_id] || '').trim() : '';
          var hasRealTaskId = candTaskId.toUpperCase().indexOf('TASK-') === 0;
          if (!hasRealTaskId && !isRealWorkLogEntry(candObj)) {
            isEditRow = pr + 1;
            existingRow = dVals[pr];
            if (candTaskId) {
              taskLogId = candTaskId;
            }
            break;
          }
        }
      }
    }

    var targetWidth = Math.max(hList.length, PROJECT_LOGS_COLUMNS.length);
    var row = existingRow ? existingRow.slice(0, targetWidth) : new Array(targetWidth);
    while (row.length < targetWidth) row.push('');
    if (!existingRow) {
      for (var ci = 0; ci < targetWidth; ci++) row[ci] = '';
    }

    var resolvedEmail = user.email || email || '';
    var resolvedLogId = (payload.log_id && payload.log_id !== 'ATT-OPT') ? payload.log_id : '';

    if (tMap.task_log_id !== -1) row[tMap.task_log_id] = taskLogId;
    if (tMap.log_id !== -1) row[tMap.log_id] = resolvedLogId || (existingRow ? existingRow[tMap.log_id] : '');
    if (tMap.date !== -1) row[tMap.date] = targetDate;
    if (tMap.emp_id !== -1) row[tMap.emp_id] = user.emp_id;
    if (tMap.emp_name !== -1) row[tMap.emp_name] = user.emp_name || '';
    if (tMap.email !== -1) row[tMap.email] = resolvedEmail;
    if (tMap.active_client !== -1) row[tMap.active_client] = clientName;
    if (tMap.active_project !== -1) row[tMap.active_project] = projectName;
    if (tMap.activity_type !== -1) row[tMap.activity_type] = actType;
    if (tMap.actual_worked_hours !== -1) row[tMap.actual_worked_hours] = actualLoggedHrs;
    if (tMap.attendance_status !== -1 && (!existingRow || !String(row[tMap.attendance_status] || '').trim() || String(row[tMap.attendance_status]).trim().toUpperCase() === 'NOT_CLOCKED_IN')) {
      row[tMap.attendance_status] = 'Present';
    }
    if (tMap.user_remarks !== -1) row[tMap.user_remarks] = payload.user_remarks || '';
    if (tMap.created_at !== -1 && (!existingRow || !row[tMap.created_at])) row[tMap.created_at] = now;

    if (isEditRow) {
      sheet.getRange(isEditRow, 1, 1, row.length).setValues([row]);
    } else {
      writeRowAtLastContent(sheet, dVals, row);
    }
    SpreadsheetApp.flush();
    lock.releaseLock();

    // Sync leave/attendance metadata once, then external summary without redundant Project_Task_Logs re-sync
    try {
      syncSingleEmpProjectTaskLogFromAttendance(targetDate, user.emp_id, user);
    } catch (ptErr) {}
    try {
      syncExternalDailySummaryRecords(targetDate, user.emp_id, true);
    } catch (syncErr) {
      Logger.log('Non-fatal external sync error in logTaskEntry: ' + syncErr.toString());
    }

    var freshTasks = [];
    try {
      freshTasks = getUserTodayTasks(user.emp_id, resolvedLogId, targetDate);
    } catch (taskFetchErr) {
      Logger.log('Non-fatal getUserTodayTasks refresh error in logTaskEntry: ' + taskFetchErr.toString());
    }

    return { success: true, task_log_id: taskLogId, tasks: freshTasks };
  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * USER/ADMIN: Delete Logged Task Entry
 */
function deleteTaskLog(taskLogId, empId) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {
    return { success: false, message: 'Server busy. Please try again.' };
  }

  try {
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS);
    if (!sheet) return { success: false, message: 'Task logs sheet not found.' };

    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: false, message: 'Task log entry not found.' };
    var headers = data[0];
    var tMap = getProjectLogsHeaderMap(headers);
    var taskLogIdx = tMap.task_log_id;
    var empIdx = tMap.emp_id;
    var timeZone = getScriptTimeZoneSafe(ss);
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

    if (taskLogIdx === -1) return { success: false, message: 'Task log header missing.' };

    for (var i = 1; i < data.length; i++) {
      var rowTaskId = String(data[i][taskLogIdx]).trim();
      var rowEmpId = empIdx !== -1 ? String(data[i][empIdx]).trim() : empId;

      if (rowTaskId === String(taskLogId).trim()) {
        var deletedDateRaw = (tMap.date !== -1 && data[i][tMap.date]) ? data[i][tMap.date] :
                             (tMap.created_at !== -1 && data[i][tMap.created_at] ? data[i][tMap.created_at] :
                             (tMap.work_start_time !== -1 ? data[i][tMap.work_start_time] : ''));
        var deletedDate = normalizeDateStr(deletedDateRaw, timeZone) || todayStr;
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        lock.releaseLock();
        if (rowEmpId) {
          try { syncSingleEmpProjectTaskLogFromAttendance(deletedDate, rowEmpId); } catch (ptDelErr) {}
          try { syncExternalDailySummaryRecords(deletedDate, rowEmpId); } catch (syncErr) {}
        }
        return { success: true, message: 'Task log deleted successfully.' };
      }
    }
    return { success: false, message: 'Task log entry not found.' };
  } catch (err) {
    return { success: false, message: err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * MODULE E: Fetch Past Missing Monday-Friday Timesheet Dates
 */
var APP_LAUNCH_DATE = '2026-08-01';

function getMissingTimesheetDates(empId) {
  var missingDates = [];
  if (!empId) return missingDates;

  var user = getUserByEmpId(empId) || getUserByEmail(empId);
  if (user) {
    var uRole = String(user.app_role || user.role || '').trim().toLowerCase();
    if (uRole === 'management admin' || uRole === 'management_admin' || uRole === 'management' || uRole === 'super admin' || uRole === 'superadmin') {
      return missingDates; // Management Admins are exempt from missing timesheets
    }
  }

  try {
    var ss = getSpreadsheet();
    if (!ss) return missingDates;
    var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!attSheet) return missingDates;

    var aData = attSheet.getDataRange().getValues();
    if (aData.length <= 1) return missingDates;
    var timeZone = getScriptTimeZoneSafe(ss);
    var headers = aData[0];
    var map = getAttendanceHeaderMap(headers);
    var empIdx = map.emp_id;
    var emailIdx = map.email;
    var dateIdx = map.date !== -1 ? map.date : 1;

    var targetEmpLower = String((user && user.emp_id) || empId).trim().toLowerCase();
    var cleanTargetEmp = targetEmpLower.replace(/[^a-z0-9]/g, '');
    var targetEmailLower = String((user && user.email) || empId).trim().toLowerCase();
    var loggedDates = {};

    for (var i = 1; i < aData.length; i++) {
      var rowEmp = empIdx !== -1 ? String(aData[i][empIdx]).trim().toLowerCase() : '';
      var cleanRowEmp = rowEmp.replace(/[^a-z0-9]/g, '');
      var rowEmail = emailIdx !== -1 ? String(aData[i][emailIdx]).trim().toLowerCase() : '';
      if (rowEmp === targetEmpLower || (cleanTargetEmp && cleanRowEmp === cleanTargetEmp) || (targetEmailLower && (rowEmail === targetEmailLower || rowEmp === targetEmailLower))) {
        var rDate = normalizeDateStr(aData[i][dateIdx], timeZone);
        if (rDate) loggedDates[rDate] = true;
      }
    }

    // Scan past 14 weekdays on or after APP_LAUNCH_DATE (excluding today and weekends)
    var now = new Date();
    for (var d = 1; d <= 14; d++) {
      var checkDate = new Date(now.getTime() - (d * 24 * 60 * 60 * 1000));
      var isoWeekday = Utilities.formatDate(checkDate, timeZone, 'u'); // '1'=Mon .. '6'=Sat, '7'=Sun
      if (isoWeekday !== '6' && isoWeekday !== '7') { // Monday-Friday only
        var dateStr = Utilities.formatDate(checkDate, timeZone, 'yyyy-MM-dd');
        if (dateStr >= APP_LAUNCH_DATE && !loggedDates[dateStr]) {
          missingDates.push(dateStr);
        }
      }
    }
  } catch (e) {
    Logger.log('Missing timesheet check error: ' + e.toString());
  }

  return missingDates;
}

/**
 * MODULE B: Nightly Auto-Close Routine for Unclosed Overnight Shifts
 */
function autoCloseOvernightShifts() {
  try {
    var ss = getSpreadsheet();
    if (!ss) return;
    var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!attSheet) return;

    var dataRange = attSheet.getDataRange();
    var data = dataRange.getValues();
    if (data.length <= 1) return;
    var headers = data[0];
    var map = getAttendanceHeaderMap(headers);
    var timeZone = getScriptTimeZoneSafe(ss);
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

    var statusIdx = map.shift_status;
    var endIdx = map.shift_end_time;
    var hoursIdx = map.total_shift_hours;
    var dateIdx = map.date !== -1 ? map.date : 1;
    var shiftTypeIdx = map.shift_type;
    if (statusIdx === -1) return;

    var modified = false;
    for (var i = 1; i < data.length; i++) {
      var rDate = normalizeDateStr(data[i][dateIdx], timeZone);
      var status = String(data[i][statusIdx]).toUpperCase();
      if ((status === 'OPEN' || status === 'ON_BREAK') && rDate && rDate !== todayStr) {
        var rowShift = shiftTypeIdx !== -1 ? normalizeShiftType(data[i][shiftTypeIdx]) : 'General';
        var stdHrs = getShiftStandardHours(rowShift);
        data[i][statusIdx] = 'AUTO_CLOSED';
        if (endIdx !== -1) data[i][endIdx] = '20:00:00';
        if (hoursIdx !== -1) data[i][hoursIdx] = stdHrs;
        modified = true;
      }
    }

    if (modified) {
      dataRange.setValues(data);
      SpreadsheetApp.flush();
    }
  } catch (e) {
    Logger.log('Auto-close overnight shifts error: ' + e.toString());
  }
}

/**
 * Dynamic Self-Healing Auto-Close: Automatically closes any open or on-break shifts
 * from previous days for a specific employee.
 */
function autoClosePreviousOpenShiftsForUser(empId) {
  if (!empId) return;
  try {
    var ss = getSpreadsheet();
    if (!ss) return;
    var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (!attSheet) return;

    var dataRange = attSheet.getDataRange();
    var data = dataRange.getValues();
    if (data.length <= 1) return;
    var headers = data[0];
    var map = getAttendanceHeaderMap(headers);
    var timeZone = getScriptTimeZoneSafe(ss);
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

    var empIdx = map.emp_id;
    var statusIdx = map.shift_status;
    var endIdx = map.shift_end_time;
    var hoursIdx = map.total_shift_hours;
    var dateIdx = map.date !== -1 ? map.date : 1;
    var shiftTypeIdx = map.shift_type;

    if (empIdx === -1 || statusIdx === -1) return;

    var targetEmpLower = String(empId).trim().toLowerCase();
    var cleanTargetEmp = targetEmpLower.replace(/[^a-z0-9]/g, '');
    var modified = false;
    for (var i = 1; i < data.length; i++) {
      var rowEmp = String(data[i][empIdx]).trim().toLowerCase();
      var cleanRowEmp = rowEmp.replace(/[^a-z0-9]/g, '');
      if (rowEmp === targetEmpLower || (cleanTargetEmp && cleanRowEmp === cleanTargetEmp)) {
        var rDate = normalizeDateStr(data[i][dateIdx], timeZone);
        var status = String(data[i][statusIdx]).toUpperCase();
        if ((status === 'OPEN' || status === 'ON_BREAK') && rDate && rDate !== todayStr) {
          var rowShift = shiftTypeIdx !== -1 ? normalizeShiftType(data[i][shiftTypeIdx]) : 'General';
          data[i][statusIdx] = 'AUTO_CLOSED';
          if (endIdx !== -1) data[i][endIdx] = '20:00:00';
          if (hoursIdx !== -1) data[i][hoursIdx] = getShiftStandardHours(rowShift);
          modified = true;
        }
      }
    }

    if (modified) {
      dataRange.setValues(data);
      SpreadsheetApp.flush();
    }
  } catch (e) {
    Logger.log('Dynamic auto-close previous shifts error for ' + empId + ': ' + e.toString());
  }
}

/**
 * CONSOLIDATED ADMIN DASHBOARD ENGINE (Day, Week, Month Periods + Work Log Breakdowns + Fixed 1h Daily Break)
 */
function getAdminDashboardData(filters) {
  try {
    var activeEmail = Session.getActiveUser().getEmail();
    if (activeEmail) {
      var callingUser = getUserByEmail(activeEmail);
      if (callingUser) {
        var uRole = String(callingUser.app_role || callingUser.role || '').trim().toLowerCase();
        if (uRole !== 'admin' && uRole !== 'executive' && uRole !== 'manager' && uRole !== 'management admin' && uRole !== 'management_admin' && uRole !== 'management' && uRole !== 'super admin' && uRole.indexOf('admin') === -1 && uRole.indexOf('exec') === -1 && uRole.indexOf('manager') === -1) {
          return { success: false, message: 'Access Denied: Admin role required to view dashboard metrics.' };
        }
      }
    }

    var ss = getSpreadsheet();
    var timeZone = getScriptTimeZoneSafe(ss);
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var targetDate = (filters && filters.date) ? normalizeDateStr(filters.date, timeZone) : todayStr;
    if (!targetDate) targetDate = todayStr;

    var period = (filters && filters.period) ? String(filters.period).toLowerCase() : 'day';
    if (['day', 'week', 'month'].indexOf(period) === -1) period = 'day';

    var dateRange = getDateRangeForPeriod(targetDate, period, timeZone);
    var startDate = dateRange.startDate;
    var endDate = dateRange.endDate;

    var isRosterOnly = Boolean(filters && filters._rosterOnly);
    var selectedClient = (filters && (filters.client || filters.active_client)) ? String(filters.client || filters.active_client).trim() : 'ALL';
    var selectedProject = (filters && (filters.project || filters.active_project)) ? String(filters.project || filters.active_project).trim() : 'ALL';
    var selectedTeam = (filters && filters.team) ? String(filters.team).trim() : 'ALL';
    var selectedShift = (filters && filters.shift) ? String(filters.shift).trim() : 'ALL';
    var selectedSearch = (filters && filters.search) ? String(filters.search).trim().toLowerCase() : '';

    var users = getActiveUsersDirectoryCached(ss, timeZone);

    // Extended query range for summary trends if period is month (allows historical Aug, Sep, Oct, Nov progression)
    var queryStartDate = startDate;
    var queryEndDate = endDate;
    if (!isRosterOnly && period === 'month') {
      var tParts = targetDate.split('-');
      var tY = parseInt(tParts[0], 10);
      var tM = parseInt(tParts[1], 10) - 1;
      var startQuarterDate = new Date(tY, Math.max(0, tM - 3), 1);
      var qStartStr = Utilities.formatDate(startQuarterDate, timeZone, 'yyyy-MM-dd');
      if (qStartStr < queryStartDate) {
        queryStartDate = qStartStr;
      }
    }

    // Load Attendance Logs in [queryStartDate, queryEndDate]
    var aSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    var attendanceByEmp = {}; // empKey -> array of attendance rows in selected [startDate, endDate]
    var allAttendanceRows = []; // all rows in [queryStartDate, queryEndDate] for summary calculations
    if (aSheet) {
      var aData = aSheet.getDataRange().getValues();
      if (aData.length > 0 && attendanceHeadersNeedSync(aData[0])) {
        ensureAttendanceHeaders(aSheet);
        aData = aSheet.getDataRange().getValues();
      }
      if (aData.length > 1) {
        var aHeaders = aData[0];
        var aHeaderMap = getAttendanceHeaderMap(aHeaders);
        var aKeyMeta = buildHeaderKeyMeta(aHeaders);
        var aMapEntries = [];
        Object.keys(aHeaderMap).forEach(function(canonicalKey) {
          if (aHeaderMap[canonicalKey] !== -1) {
            aMapEntries.push([
              canonicalKey,
              aHeaderMap[canonicalKey],
              (canonicalKey === 'shift_start_time' || canonicalKey === 'shift_end_time' || canonicalKey === 'break_start_time')
            ]);
          }
        });
        var aDateIdx = aHeaderMap.date !== -1 ? aHeaderMap.date : 1;
        var aEmpIdx = aHeaderMap.emp_id;
        var aEmailIdx = aHeaderMap.email;

        for (var k = 1; k < aData.length; k++) {
          var rDate = normalizeDateStr(aDateIdx !== -1 ? aData[k][aDateIdx] : aData[k][1], timeZone);
          if (rDate && rDate >= queryStartDate && rDate <= queryEndDate) {
            var aObj = buildSanitizedRowObjectWithMeta(aKeyMeta, aData[k], timeZone);
            // Guarantee canonical property keys regardless of sheet header casing/spacing
            for (var ami = 0; ami < aMapEntries.length; ami++) {
              var entry = aMapEntries[ami];
              if (aObj[entry[0]] === undefined) {
                aObj[entry[0]] = serializeSheetCell(aData[k][entry[1]], timeZone, entry[2]);
              }
            }
            aObj.normalizedDate = rDate;
            aObj.shift_type = normalizeShiftType(aObj.shift_type || 'General');
            aObj.leave_hours = Number(aObj.leave_hours) || 0;
            if (!isRosterOnly) allAttendanceRows.push(aObj);

            if (rDate >= startDate && rDate <= endDate) {
              var rawEmpVal = aEmpIdx !== -1 ? aData[k][aEmpIdx] : (aObj.emp_id || '');
              var empKey = String(rawEmpVal).trim().toLowerCase();
              var cleanEmpKey = empKey.replace(/[^a-z0-9]/g, '');
              var rawEmailVal = aEmailIdx !== -1 ? aData[k][aEmailIdx] : (aObj.email || '');
              var emailKey = String(rawEmailVal).trim().toLowerCase();

              var attKeys = [empKey, cleanEmpKey, emailKey];
              for (var aki = 0; aki < attKeys.length; aki++) {
                var ak = attKeys[aki];
                if (ak) {
                  if (!attendanceByEmp[ak]) attendanceByEmp[ak] = [];
                  if (attendanceByEmp[ak].indexOf(aObj) === -1) {
                    attendanceByEmp[ak].push(aObj);
                  }
                }
              }
            }
          }
        }
      }
    }

    // Load Project Task Logs in [queryStartDate, queryEndDate]
    var tSheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS);
    var tasksByEmp = {};
    var rawTaskLogs = [];
    var allQueryTasks = [];
    if (tSheet) {
      var tData = tSheet.getDataRange().getValues();
      if (tData.length > 0 && projectLogsHeadersNeedSync(tData[0])) {
        ensureProjectLogsHeaders(tSheet);
        tData = tSheet.getDataRange().getValues();
      }
      if (tData.length > 1) {
        var tHeaders = tData[0];
        var tHeaderMap = getProjectLogsHeaderMap(tHeaders);
        var tKeyMeta = buildHeaderKeyMeta(tHeaders);
        var tDateColIdx = tHeaderMap.date;
        var workStartIdx = tHeaderMap.work_start_time;
        var createdIdx = tHeaderMap.created_at;
        var tEmpIdx = tHeaderMap.emp_id;

        for (var t = 1; t < tData.length; t++) {
          var rawDateColVal = tDateColIdx !== -1 ? tData[t][tDateColIdx] : '';
          var rawDateVal = (createdIdx !== -1 && tData[t][createdIdx]) ? tData[t][createdIdx] : (workStartIdx !== -1 ? tData[t][workStartIdx] : null);
          var tDate = normalizeDateStr(rawDateColVal, timeZone) || normalizeDateStr(rawDateVal, timeZone);

          if (tDate && tDate >= queryStartDate && tDate <= queryEndDate) {
            var tObj = {};
            for (var col = 0; col < tHeaders.length; col++) {
              var tkm = tKeyMeta[col];
              if (!tkm) continue;
              var val = tData[t][col];
              if (val instanceof Date) {
                tObj[tkm.raw] = !isNaN(val.getTime())
                  ? Utilities.formatDate(val, timeZone, (tkm.lower === 'date') ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss')
                  : '';
              } else {
                tObj[tkm.raw] = val !== null && val !== undefined ? val : '';
              }
              if (tkm.snake && tObj[tkm.snake] === undefined) tObj[tkm.snake] = tObj[tkm.raw];
            }

            if (!isRealWorkLogEntry(tObj)) continue;

            // Normalize activity type to one of the 6 allowed activities
            tObj.activity_type = normalizeActivityType(tObj.activity_type);
            tObj.actual_worked_hours = Number(tObj.actual_worked_hours) || Number(tObj.hours_worked) || 0;
            tObj.normalizedDate = tDate;

            if (!isRosterOnly) allQueryTasks.push(tObj);

            if (tDate >= startDate && tDate <= endDate) {
              if (!isRosterOnly) rawTaskLogs.push(tObj);
              var empKey = tEmpIdx !== -1 ? String(tData[t][tEmpIdx]).trim().toLowerCase() : String(tObj.emp_id || '').trim().toLowerCase();
              var cleanTEmpKey = empKey.replace(/[^a-z0-9]/g, '');
              var tEmailKey = String(tObj.email || '').trim().toLowerCase();
              var tKeys = [empKey, cleanTEmpKey, tEmailKey];
              for (var tki = 0; tki < tKeys.length; tki++) {
                var tk = tKeys[tki];
                if (tk) {
                  if (!tasksByEmp[tk]) tasksByEmp[tk] = [];
                  if (tasksByEmp[tk].indexOf(tObj) === -1) tasksByEmp[tk].push(tObj);
                }
              }
            }
          }
        }
      }
    }

    var clientMaster = isRosterOnly ? [] : getClientMasterData();

    // Aggregations
    var employeeStatusList = [];
    var leaveQueue = [];
    var clockedInCount = 0;
    var clockedInOpenCount = 0;
    var completedShiftCount = 0;
    var notClockedInCount = 0;
    var distinctLeaveStaffCount = 0;
    var timesheetSubmittedCount = 0;
    var timesheetNotSubmittedCount = 0;
    var timesheetIncompleteCount = 0;
    var timesheetExemptCount = 0;

    var totalShiftWorkingHours = 0; // Net Shift Worked Hours (fixed 1h break deducted per day worked)
    var totalLoggedWorkHours = 0;   // Actual Logged Task Hours across all activities
    var totalPeriodLeaveHours = 0;  // Leave Hours kept separate from worked & prod hours

    var activityHoursMap = {};
    ALLOWED_ACTIVITIES.forEach(function(act) { activityHoursMap[act] = 0; });

    var clientHoursMap = {};
    var projectHoursMap = {};

    var prodHeadcountDays = 0;
    var supportHeadcountDays = 0;
    var totalAvailablePeriodProdHours = 0;

    for (var uIdx = 0; uIdx < users.length; uIdx++) {
      var u = users[uIdx];
      var uRole = String(u.app_role || u.role || '').trim().toLowerCase();
      var isMgmtAdmin = (uRole === 'management admin' || uRole === 'management_admin' || uRole === 'management' || uRole === 'super admin' || uRole === 'superadmin' || uRole === 'executive' || uRole === 'mgmt admin');
      if (isMgmtAdmin) continue; // Management Admins are pure management; exclude from shift directory capacity

      var userEmpId = String(u.emp_id || '').trim();
      var userEmpKey = userEmpId.toLowerCase();
      var userEmpName = String(u.emp_name || '');
      var userTeam = String(u.team || 'N/A');

      // Filter by Team
      if (selectedTeam !== 'ALL' && userTeam.toUpperCase() !== selectedTeam.toUpperCase()) continue;

      // Filter by Search string (emp_id, emp_name, team)
      if (selectedSearch) {
        var matchSearch = (userEmpId.toLowerCase().indexOf(selectedSearch) !== -1 ||
          userEmpName.toLowerCase().indexOf(selectedSearch) !== -1 ||
          userTeam.toLowerCase().indexOf(selectedSearch) !== -1);
        if (!matchSearch) continue;
      }

      var cleanUserEmpKey = userEmpKey.replace(/[^a-z0-9]/g, '');
      var userEmailKey = String(u.email || '').trim().toLowerCase();
      var allEmpTasks = (cleanUserEmpKey && tasksByEmp[cleanUserEmpKey] && tasksByEmp[cleanUserEmpKey].length > 0) ? tasksByEmp[cleanUserEmpKey] :
        ((tasksByEmp[userEmpKey] && tasksByEmp[userEmpKey].length > 0) ? tasksByEmp[userEmpKey] :
        ((userEmailKey && tasksByEmp[userEmailKey] && tasksByEmp[userEmailKey].length > 0) ? tasksByEmp[userEmailKey] : []));

      var cleanFilterClient = selectedClient.toUpperCase().replace(/[\s\-_]/g, '');
      var cleanFilterProject = selectedProject.toUpperCase().replace(/[\s\-_]/g, '');

      // Filter tasks by Client and Project (normalized match consistent with Executive Summary)
      var empFilteredTasks = [];
      for (var st = 0; st < allEmpTasks.length; st++) {
        var tsk = allEmpTasks[st];
        var tskClClean = String(tsk.active_client || '').toUpperCase().replace(/[\s\-_]/g, '');
        var tskPrClean = String(tsk.active_project || '').toUpperCase().replace(/[\s\-_]/g, '');
        if (selectedClient !== 'ALL' && tskClClean !== cleanFilterClient) continue;
        if (selectedProject !== 'ALL' && tskPrClean !== cleanFilterProject) continue;
        empFilteredTasks.push(tsk);
      }

      // If client/project filter is active and employee has no matching tasks and their default is not matching, check
      if (selectedClient !== 'ALL' || selectedProject !== 'ALL') {
        var userDefClient = String(u.default_client || u.client || '').toUpperCase().replace(/[\s\-_]/g, '');
        var userDefProj = String(u.default_project || u.project || '').toUpperCase().replace(/[\s\-_]/g, '');
        var matchesDefault = (selectedClient === 'ALL' || userDefClient === cleanFilterClient) &&
                             (selectedProject === 'ALL' || userDefProj === cleanFilterProject);
        if (empFilteredTasks.length === 0 && !matchesDefault) continue;
      }

      var empAttendanceRows = (cleanUserEmpKey && attendanceByEmp[cleanUserEmpKey] && attendanceByEmp[cleanUserEmpKey].length > 0) ? attendanceByEmp[cleanUserEmpKey] :
        ((attendanceByEmp[userEmpKey] && attendanceByEmp[userEmpKey].length > 0) ? attendanceByEmp[userEmpKey] :
        ((userEmailKey && attendanceByEmp[userEmailKey] && attendanceByEmp[userEmailKey].length > 0) ? attendanceByEmp[userEmailKey] : []));

      // Determine Employee Primary Shift
      var empShiftType = 'General';
      for (var sIdx = empAttendanceRows.length - 1; sIdx >= 0; sIdx--) {
        if (empAttendanceRows[sIdx].shift_type) {
          empShiftType = normalizeShiftType(empAttendanceRows[sIdx].shift_type);
          break;
        }
      }
      if (!empShiftType) empShiftType = normalizeShiftType(u.default_shift || 'General');

      // Filter by Shift if applicable
      if (selectedShift !== 'ALL' && empShiftType.toUpperCase() !== selectedShift.toUpperCase()) {
        continue;
      }

      // Determine Prod vs Support Headcount
      var userDesig = String(u.job_designation || u.designation || '').toUpperCase();
      var userRoleUpper = String(u.app_role || u.role || '').toUpperCase();
      var userTeamUpper = userTeam.toUpperCase();
      var isSupportStaff = (userDesig && ['TL', 'LEAD', 'MANAGER', 'QA', 'SUPPORT', 'TRAINER', 'SME', 'OPS'].indexOf(userDesig) !== -1) ||
                           (userRoleUpper && ['ADMIN', 'MANAGER', 'LEAD', 'MANAGEMENT'].indexOf(userRoleUpper) !== -1) ||
                           (userTeamUpper === 'MANAGEMENT' || userTeamUpper === 'SUPPORT');
      var isProdStaff = !isSupportStaff;

      // Calculate Net Shift Working Hours and Leave Hours (idempotent per unique date)
      var empNetShiftHours = 0;
      var empLeaveHours = 0;
      var workedDaysSet = {};
      var leaveDaysCount = 0;
      var latestShiftStatus = 'NOT_CLOCKED_IN';
      var latestAttStatus = 'NOT_CLOCKED_IN';
      var latestShiftStart = '--:--';
      var latestShiftEnd = '--:--';
      var highestStatusScore = 0;
      var dailyRecords = {};
      var dailyScoreByDate = {};
      var dailyLeaveMeta = {};

      for (var aIdx = 0; aIdx < empAttendanceRows.length; aIdx++) {
        var attRow = empAttendanceRows[aIdx];
        var rowStatus = String(attRow.shift_status || '').trim().toUpperCase();
        var rowAttStatus = String(attRow.attendance_status || '').trim().toUpperCase();
        var rowNormCode = normalizeLeaveAttendanceCode(rowAttStatus, rowStatus);
        var isSchedOffRow = isScheduleOffCode(rowNormCode, rowStatus);
        var isFullLeaveCodeRow = isLeaveCodeFullDay(rowNormCode, rowStatus) || (rowNormCode === 'ABSENT' && rowStatus === 'LEAVE_CLOSED');
        var hasRowStart = hasValidPunchTime(attRow.shift_start_time);
        var hasRowEnd = hasValidPunchTime(attRow.shift_end_time);

        // Auto-infer shift_status from manager sheet edits if not explicitly set
        if (!rowStatus) {
          if (isSchedOffRow) {
            rowStatus = rowNormCode;
          } else if (isFullLeaveCodeRow || rowAttStatus === 'ABSENT') {
            rowStatus = 'LEAVE_CLOSED';
          } else if (hasRowEnd) {
            rowStatus = 'CLOSED';
          } else if (hasRowStart || rowAttStatus === 'PRESENT') {
            rowStatus = 'OPEN';
          } else {
            rowStatus = 'NOT_CLOCKED_IN';
          }
        } else if (rowStatus === 'PRESENT') {
          rowStatus = hasRowEnd ? 'CLOSED' : 'OPEN';
        }

        var rowDate = attRow.normalizedDate;
        var rowShiftType = normalizeShiftType(attRow.shift_type || empShiftType);
        var rowApplicableHrs = getApplicableWorkingHours(u, {
          shift_type: rowShiftType,
          working_hours: attRow.working_hours,
          applicable_working_hours: attRow.applicable_working_hours,
          shift_duration: attRow.shift_duration
        });

        var isLeaveFullPre = !isSchedOffRow && (isFullLeaveCodeRow || (rowNormCode === 'ABSENT' && rowStatus === 'LEAVE_CLOSED'));
        var isPartialPre = !isSchedOffRow && !isLeaveFullPre && isLeaveCodePartialDay(rowNormCode);
        var isWorked = !isSchedOffRow && !isLeaveFullPre && (rowStatus === 'OPEN' || rowStatus === 'CLOSED' || rowStatus === 'AUTO_CLOSED' || rowAttStatus === 'PRESENT' || hasRowStart);

        var rowHours = 0;
        if (isWorked) {
          rowHours = Number(attRow.total_shift_hours) || 0;
          if (rowStatus === 'OPEN' && rowDate === todayStr && hasRowStart) {
            try {
              var st = parseTimeStringToDate(attRow.shift_start_time, todayStr, timeZone);
              var nowD = new Date();
              if (st && nowD > st) {
                var grossHrs = (nowD.getTime() - st.getTime()) / (1000 * 60 * 60);
                var brkDeduction = (isPartialPre && grossHrs <= 5.5) ? 0.0 : 1.0;
                rowHours = Math.max(0, grossHrs - brkDeduction);
              }
            } catch(e) {}
          } else if (rowHours <= 0 && hasRowStart && hasRowEnd) {
            try {
              var st = parseTimeStringToDate(attRow.shift_start_time, rowDate, timeZone);
              var et = parseTimeStringToDate(attRow.shift_end_time, rowDate, timeZone);
              if (st && et) {
                if (et < st) et.setDate(et.getDate() + 1);
                if (et > st) {
                  var grossHrs = (et.getTime() - st.getTime()) / (1000 * 60 * 60);
                  var brkDeduction2 = (isPartialPre && grossHrs <= 5.5) ? 0.0 : 1.0;
                  rowHours = Math.max(0, grossHrs - brkDeduction2);
                }
              }
            } catch(e) {}
          }
        }

        var leaveInfo = resolveAttendanceLeaveHours(u, attRow, rowHours);
        var isScheduleOff = leaveInfo.isScheduleOff;
        var isLeave = leaveInfo.isLeave;
        var rowLeaveHrs = leaveInfo.leaveHours;

        // Priority status weighting: OPEN (50) > CLOSED/AUTO_CLOSED (40) > LEAVE (30) > WO/HOLIDAY (20) > NOT_CLOCKED_IN (10)
        var rowBaseScore = 10;
        if (rowStatus === 'OPEN' || (rowAttStatus === 'PRESENT' && !hasRowEnd)) rowBaseScore = 50;
        else if (rowStatus === 'CLOSED' || rowStatus === 'AUTO_CLOSED') rowBaseScore = 40;
        else if (isLeave) rowBaseScore = 30;
        else if (isScheduleOff) rowBaseScore = 20;

        var rowStartStr = hasRowStart
          ? (attRow.shift_start_time instanceof Date ? Utilities.formatDate(attRow.shift_start_time, timeZone, 'HH:mm:ss') : String(attRow.shift_start_time))
          : '--:--';
        var rowEndStr = hasRowEnd
          ? (attRow.shift_end_time instanceof Date ? Utilities.formatDate(attRow.shift_end_time, timeZone, 'HH:mm:ss') : String(attRow.shift_end_time))
          : '--:--';

        if (rowDate && (!dailyScoreByDate[rowDate] || rowBaseScore > dailyScoreByDate[rowDate] || (rowBaseScore === dailyScoreByDate[rowDate] && rowStartStr !== '--:--' && dailyRecords[rowDate].shift_start_time === '--:--'))) {
          dailyScoreByDate[rowDate] = rowBaseScore;
          var recShiftSt = isScheduleOff ? ((rowNormCode === 'WO') ? 'WO' : 'HOLIDAY') : rowStatus;
          var recAttSt = isScheduleOff ? recShiftSt : (attRow.attendance_status || rowStatus);
          var dailyActInit = {};
          ALLOWED_ACTIVITIES.forEach(function(aAct) { dailyActInit[aAct] = 0; });
          var recWorkedHours = Number((isWorked ? rowHours : 0).toFixed(2));
          var recLeaveHours = Number((isLeave ? rowLeaveHrs : 0).toFixed(2));
          var recWorkedDay = (!isScheduleOff && !leaveInfo.isFullDayLeave && (recShiftSt === 'OPEN' || recShiftSt === 'CLOSED' || recShiftSt === 'AUTO_CLOSED' || rowNormCode === 'PRESENT' || hasRowStart)) ? 1 : 0;

          dailyRecords[rowDate] = {
            date: rowDate,
            shift_type: rowShiftType,
            shift_status: recShiftSt,
            attendance_status: recAttSt,
            shift_start_time: rowStartStr,
            shift_end_time: rowEndStr,
            applicable_working_hours: rowApplicableHrs,
            net_shift_hours: recWorkedHours,
            leave_hours: recLeaveHours,
            days_worked: recWorkedDay,
            days_leave: isLeave ? 1 : 0,
            missing_hours: isScheduleOff ? 0 : Math.max(0, Number((rowApplicableHrs - recWorkedHours - recLeaveHours).toFixed(2))),
            total_task_hours: 0,
            tasks_count: 0,
            tasks: [],
            activity_breakdown: dailyActInit,
            _leaveInfo: leaveInfo
          };
          if (isLeave) {
            dailyLeaveMeta[rowDate] = {
              emp_id: userEmpId,
              emp_name: userEmpName,
              team: userTeam,
              leave_type: String(recAttSt || leaveInfo.leaveCode || 'LEAVE'),
              perm_hours: Number(attRow.permission_hours) || 0,
              leave_hours: recLeaveHours,
              date: rowDate,
              proof_url: String(attRow.proof_url || '')
            };
          } else {
            delete dailyLeaveMeta[rowDate];
          }
        }

        var rowScore = rowBaseScore;
        if (period === 'day') {
          rowScore = (rowDate === startDate) ? (rowBaseScore + 100) : 0;
        } else {
          if (rowDate === todayStr) rowScore += 5;
        }

        if (rowScore > highestStatusScore || (rowScore === highestStatusScore && hasRowStart && latestShiftStart === '--:--')) {
          highestStatusScore = rowScore;
          latestShiftStatus = isScheduleOff ? ((rowNormCode === 'WO') ? 'WO' : 'HOLIDAY') : rowStatus;
          latestAttStatus = isScheduleOff ? latestShiftStatus : (attRow.attendance_status || rowStatus);
          if (rowStartStr !== '--:--') latestShiftStart = rowStartStr;
          if (rowEndStr !== '--:--') latestShiftEnd = rowEndStr;
        }
      }

      // Accumulate unique per-date shift & leave totals (guarantees zero double-counting across rows)
      Object.keys(dailyRecords).forEach(function(drDate) {
        var drRec = dailyRecords[drDate];
        empNetShiftHours += Number(drRec.net_shift_hours || 0);
        empLeaveHours += Number(drRec.leave_hours || 0);
        if (drRec.days_worked > 0) workedDaysSet[drDate] = true;
        if (drRec.days_leave > 0) leaveDaysCount++;
      });
      totalPeriodLeaveHours += empLeaveHours;
      Object.keys(dailyLeaveMeta).forEach(function(lqDate) {
        leaveQueue.push(dailyLeaveMeta[lqDate]);
      });

      if (leaveDaysCount > 0) {
        distinctLeaveStaffCount++;
      }

      // Aggregate Work Logs for this Employee
      var empActualTaskHrs = 0;
      var empActBreakdown = {};
      ALLOWED_ACTIVITIES.forEach(function(act) { empActBreakdown[act] = 0; });
      var empClientHours = {};
      var empProjHours = {};

      for (var tskIdx = 0; tskIdx < empFilteredTasks.length; tskIdx++) {
        var tsk = empFilteredTasks[tskIdx];
        var hrs = Number(tsk.actual_worked_hours) || 0;
        var act = tsk.activity_type || 'Production';
        var cl = String(tsk.active_client || 'General').trim();
        var pr = String(tsk.active_project || 'Standard').trim();
        var tDateStr = String(tsk.normalizedDate || '');

        empActualTaskHrs += hrs;
        empActBreakdown[act] = (empActBreakdown[act] || 0) + hrs;
        empClientHours[cl] = (empClientHours[cl] || 0) + hrs;
        empProjHours[pr] = (empProjHours[pr] || 0) + hrs;

        if (tDateStr) {
          if (!dailyRecords[tDateStr]) {
            var emptyAct = {};
            ALLOWED_ACTIVITIES.forEach(function(aAct) { emptyAct[aAct] = 0; });
            dailyRecords[tDateStr] = {
              date: tDateStr,
              shift_type: empShiftType,
              shift_status: 'NOT_CLOCKED_IN',
              attendance_status: 'NOT_CLOCKED_IN',
              shift_start_time: '--:--',
              shift_end_time: '--:--',
              net_shift_hours: 0,
              leave_hours: 0,
              days_worked: 0,
              days_leave: 0,
              total_task_hours: 0,
              tasks_count: 0,
              tasks: [],
              activity_breakdown: emptyAct
            };
          }
          dailyRecords[tDateStr].total_task_hours = Number((dailyRecords[tDateStr].total_task_hours + hrs).toFixed(2));
          dailyRecords[tDateStr].tasks_count += 1;
          dailyRecords[tDateStr].tasks.push(tsk);
          dailyRecords[tDateStr].activity_breakdown[act] = (dailyRecords[tDateStr].activity_breakdown[act] || 0) + hrs;
        }

        // Global breakdowns
        activityHoursMap[act] = (activityHoursMap[act] || 0) + hrs;
        clientHoursMap[cl] = (clientHoursMap[cl] || 0) + hrs;
        var projKey = cl + '|||' + pr;
        projectHoursMap[projKey] = (projectHoursMap[projKey] || 0) + hrs;
      }

      totalShiftWorkingHours += empNetShiftHours;
      totalLoggedWorkHours += empActualTaskHrs;

      // Available Production Hours & Headcount calculation:
      // Support Headcount: calculated from records where activity_type === 'Support' or role is Support.
      // Support headcount is NOT counted toward Production Hours.
      // Production Hours calculated using only employees assigned to Production, Idle, Down Time, Client Meeting, or Internal Meeting.
      // Exclude Support and Training from Production Hours.
      // Resources marked WO or Holiday are excluded from Production Head Count for affected dates.
      var workedDaysCount = Object.keys(workedDaysSet).length;
      if (workedDaysCount === 0 && empFilteredTasks.length > 0) workedDaysCount = 1;

      var hasSupportTask = (empActBreakdown['Support'] > 0);
      var hasProdTask = (empActBreakdown['Production'] > 0 || empActBreakdown['Idle'] > 0 || empActBreakdown['Down Time'] > 0 || empActBreakdown['Client Meeting'] > 0 || empActBreakdown['Internal Meeting'] > 0);
      var onlyTraining = !hasSupportTask && !hasProdTask && (empActBreakdown['Training (Material Go-Through)'] > 0);
      var isScheduleOffEmp = (latestShiftStatus === 'WO' || latestShiftStatus === 'HOLIDAY');

      if (!isScheduleOffEmp && workedDaysCount > 0) {
        if (hasSupportTask) {
          supportHeadcountDays += workedDaysCount;
        }
        if (hasProdTask) {
          prodHeadcountDays += workedDaysCount;
          var stdHours = getShiftStandardHours(empShiftType);
          totalAvailablePeriodProdHours += (stdHours * workedDaysCount);
        }
        // If neither specific task logged, fall back to designation/role:
        if (!hasSupportTask && !hasProdTask && !onlyTraining) {
          if (isSupportStaff) {
            supportHeadcountDays += workedDaysCount;
          } else {
            prodHeadcountDays += workedDaysCount;
            var stdHours = getShiftStandardHours(empShiftType);
            totalAvailablePeriodProdHours += (stdHours * workedDaysCount);
          }
        }
      }

      // Find top client and project for this employee
      var topClient = u.default_client || u.client || 'N/A';
      var topClientHrs = -1;
      for (var c in empClientHours) {
        if (empClientHours[c] > topClientHrs) {
          topClientHrs = empClientHours[c];
          topClient = c;
        }
      }

      var topProj = u.default_project || u.project || 'N/A';
      var topProjHrs = -1;
      for (var p in empProjHours) {
        if (empProjHours[p] > topProjHrs) {
          topProjHrs = empProjHours[p];
          topProj = p;
        }
      }

      // Enrich per-date monitoring statuses (clock-in monitoring + timesheet monitoring)
      var empApplicableHrsDefault = getApplicableWorkingHours(u, { shift_type: empShiftType });
      Object.keys(dailyRecords).forEach(function(dKey) {
        var dRec = dailyRecords[dKey];
        var dLeaveMeta = dRec._leaveInfo || resolveAttendanceLeaveHours(u, dRec, dRec.net_shift_hours);
        delete dRec._leaveInfo;
        var dAppHrs = dRec.applicable_working_hours || dLeaveMeta.applicableHours || empApplicableHrsDefault;
        dRec.applicable_working_hours = dAppHrs;
        var dClockMon = classifyClockMonitoringStatus(
          dRec.shift_status, dRec.attendance_status, dRec.shift_start_time, dRec.shift_end_time,
          dLeaveMeta, dRec.days_worked, dRec.tasks_count
        );
        dRec.clock_monitoring_status = dClockMon;
        var dTsInfo = classifyTimesheetStatus(
          dRec.tasks, dAppHrs, dRec.leave_hours,
          dLeaveMeta.isFullDayLeave, dLeaveMeta.isScheduleOff,
          (dClockMon === 'CLOCKED_IN_OPEN' || dClockMon === 'COMPLETED')
        );
        dRec.timesheet_status = dTsInfo.status;
        dRec.timesheet_reason = dTsInfo.reason;
        dRec.required_timesheet_hours = dTsInfo.requiredHours;
        dRec.missing_hours = dLeaveMeta.isScheduleOff ? 0 : Math.max(0, Number((dAppHrs - (dRec.net_shift_hours || 0) - (dRec.leave_hours || 0)).toFixed(2)));
      });

      // Employee-level Clock-In & Timesheet Monitoring classification
      var overallLeaveInfo = resolveAttendanceLeaveHours(u, {
        shift_type: empShiftType,
        shift_status: latestShiftStatus,
        attendance_status: latestAttStatus,
        leave_hours: empLeaveHours,
        total_shift_hours: empNetShiftHours
      }, empNetShiftHours);
      var clockMonStatus = classifyClockMonitoringStatus(
        latestShiftStatus, latestAttStatus, latestShiftStart, latestShiftEnd,
        overallLeaveInfo, Object.keys(workedDaysSet).length, empFilteredTasks.length
      );
      if (period !== 'day' && clockMonStatus === 'NOT_CLOCKED_IN' && Object.keys(workedDaysSet).length > 0) {
        clockMonStatus = (latestShiftStatus === 'OPEN') ? 'CLOCKED_IN_OPEN' : 'COMPLETED';
      }

      if (clockMonStatus === 'CLOCKED_IN_OPEN' || clockMonStatus === 'COMPLETED') {
        clockedInCount++;
        if (clockMonStatus === 'CLOCKED_IN_OPEN') clockedInOpenCount++;
        else completedShiftCount++;
      } else if (clockMonStatus === 'NOT_CLOCKED_IN') {
        notClockedInCount++;
      }

      // Calculate required working hours in period (for day = applicableHours; for week/month = active days sum or applicableHours)
      var periodExpectedAppHrs = empApplicableHrsDefault;
      if (period !== 'day') {
        var activeDateCount = 0;
        var sumAppPeriod = 0;
        Object.keys(dailyRecords).forEach(function(dk) {
          var r = dailyRecords[dk];
          if (r.clock_monitoring_status !== 'WO_HOLIDAY') {
            activeDateCount++;
            sumAppPeriod += Number(r.applicable_working_hours || empApplicableHrsDefault);
          }
        });
        if (activeDateCount > 0) periodExpectedAppHrs = Number(sumAppPeriod.toFixed(2));
      } else if (dailyRecords[targetDate] && dailyRecords[targetDate].applicable_working_hours) {
        periodExpectedAppHrs = dailyRecords[targetDate].applicable_working_hours;
      }

      var tsTasksForEval = empFilteredTasks;
      if (selectedClient !== 'ALL' || selectedProject !== 'ALL') {
        tsTasksForEval = (period === 'day')
          ? allEmpTasks.filter(function(tk) { return String(tk.normalizedDate || '') === targetDate; })
          : allEmpTasks;
      }

      var tsEval = (period === 'day' && dailyRecords[targetDate] && selectedClient === 'ALL' && selectedProject === 'ALL')
        ? {
            status: dailyRecords[targetDate].timesheet_status,
            reason: dailyRecords[targetDate].timesheet_reason,
            requiredHours: dailyRecords[targetDate].required_timesheet_hours
          }
        : classifyTimesheetStatus(
            tsTasksForEval,
            periodExpectedAppHrs,
            empLeaveHours,
            overallLeaveInfo.isFullDayLeave && (clockMonStatus === 'ON_LEAVE'),
            clockMonStatus === 'WO_HOLIDAY',
            (clockMonStatus === 'CLOCKED_IN_OPEN' || clockMonStatus === 'COMPLETED')
          );

      if (tsEval.status === 'SUBMITTED') timesheetSubmittedCount++;
      else if (tsEval.status === 'INCOMPLETE') timesheetIncompleteCount++;
      else if (tsEval.status === 'EXEMPT_LEAVE_OFF') timesheetExemptCount++;
      else timesheetNotSubmittedCount++;

      var empMissingHours = (clockMonStatus === 'WO_HOLIDAY')
        ? 0
        : Math.max(0, Number((periodExpectedAppHrs - empNetShiftHours - empLeaveHours).toFixed(2)));

      employeeStatusList.push({
        emp_id: userEmpId,
        emp_name: userEmpName,
        email: String(u.email || ''),
        team: userTeam,
        work_mode: String(u.work_mode || 'Office'),
        app_role: String(u.app_role || 'User'),
        job_designation: userDesig || (isSupportStaff ? 'Support' : 'Associate'),
        role_type: isSupportStaff ? 'Support' : 'Production',
        shift_type: empShiftType,
        shift_status: latestShiftStatus,
        attendance_status: latestAttStatus || latestShiftStatus,
        clock_monitoring_status: clockMonStatus,
        timesheet_status: tsEval.status,
        timesheet_reason: tsEval.reason,
        applicable_working_hours: periodExpectedAppHrs,
        required_timesheet_hours: tsEval.requiredHours,
        missing_hours: empMissingHours,
        shift_start_time: latestShiftStart,
        shift_end_time: latestShiftEnd,
        days_worked: Object.keys(workedDaysSet).length,
        days_leave: leaveDaysCount,
        leave_hours: Number(empLeaveHours.toFixed(2)),
        net_shift_hours: Number(empNetShiftHours.toFixed(2)),
        total_shift_hours: Number(empNetShiftHours.toFixed(2)), // Alias for compatibility
        total_task_hours: Number(empActualTaskHrs.toFixed(2)),
        actual_worked_hours: Number(empActualTaskHrs.toFixed(2)), // Alias for compatibility
        activity_breakdown: empActBreakdown,
        primary_client: topClient,
        primary_project: topProj,
        tasks_count: empFilteredTasks.length,
        tasks: empFilteredTasks,
        target_date: targetDate,
        daily_records: dailyRecords
      });
    }

    // Format Breakdown Lists
    var timeByActivity = ALLOWED_ACTIVITIES.map(function(act) {
      var hrs = Number((activityHoursMap[act] || 0).toFixed(2));
      var pct = totalLoggedWorkHours > 0 ? Number(((hrs / totalLoggedWorkHours) * 100).toFixed(1)) : 0;
      return { activity: act, hours: hrs, percentage: pct };
    });

    var timeByClient = Object.keys(clientHoursMap).map(function(cl) {
      var hrs = Number((clientHoursMap[cl] || 0).toFixed(2));
      var pct = totalLoggedWorkHours > 0 ? Number(((hrs / totalLoggedWorkHours) * 100).toFixed(1)) : 0;
      return { client: cl, hours: hrs, percentage: pct };
    }).sort(function(a, b) { return b.hours - a.hours; });

    var timeByProject = Object.keys(projectHoursMap).map(function(cpKey) {
      var parts = cpKey.split('|||');
      var cl = parts[0];
      var pr = parts[1] || '';
      var hrs = Number((projectHoursMap[cpKey] || 0).toFixed(2));
      var pct = totalLoggedWorkHours > 0 ? Number(((hrs / totalLoggedWorkHours) * 100).toFixed(1)) : 0;
      return { client: cl, project: pr, hours: hrs, percentage: pct };
    }).sort(function(a, b) { return b.hours - a.hours; });

    var productionHours = Number((activityHoursMap['Production'] || 0).toFixed(2));
    var meetingHours = Number(((activityHoursMap['Client Meeting'] || 0) + (activityHoursMap['Internal Meeting'] || 0)).toFixed(2));
    var trainingHours = Number((activityHoursMap['Training (Material Go-Through)'] || 0).toFixed(2));
    var downtimeIdleHours = Number(((activityHoursMap['Idle'] || 0) + (activityHoursMap['Down Time'] || 0)).toFixed(2));

    if (isRosterOnly) {
      return {
        success: true,
        targetDate: targetDate,
        period: period,
        dateRange: dateRange,
        employeeStatusList: employeeStatusList
      };
    }

    // BUILD EXECUTIVE PRODUCTIVITY & HEADCOUNT SUMMARY TABLE (Matching Spreadsheet Reference)
    var summaryTable = buildProductivitySummaryTable(
      allQueryTasks,
      allAttendanceRows,
      users,
      period,
      targetDate,
      startDate,
      endDate,
      selectedClient,
      selectedProject,
      selectedTeam,
      selectedShift,
      timeZone
    );

    var totalAvailProdHrs = summaryTable.total ? summaryTable.total.totalAvailableProdHrs : Number(totalAvailablePeriodProdHours.toFixed(2));
    var prodUtilizationPct = totalAvailProdHrs > 0 ? Number(((productionHours / totalAvailProdHrs) * 100).toFixed(2)) : 0;

    return {
      success: true,
      targetDate: targetDate,
      period: period,
      dateRange: dateRange,
      selectedShift: selectedShift,
      summary: {
        totalEmployees: employeeStatusList.length,
        clockedInCount: clockedInCount,
        leaveCount: distinctLeaveStaffCount,
        totalLeaveHours: Number(totalPeriodLeaveHours.toFixed(2)),
        totalShiftHours: Number(totalShiftWorkingHours.toFixed(2)),
        totalLoggedHours: Number(totalLoggedWorkHours.toFixed(2)),
        totalTaskHours: Number(totalLoggedWorkHours.toFixed(2)),
        productionHours: productionHours,
        supportHours: Number((activityHoursMap['Support'] || 0).toFixed(2)),
        totalAvailableProductionHours: totalAvailProdHrs,
        productionUtilizationPct: prodUtilizationPct,
        meetingHours: meetingHours,
        trainingHours: trainingHours,
        downtimeIdleHours: downtimeIdleHours,
        avgProdHeadCount: summaryTable.total ? summaryTable.total.prodHeadCount : 0,
        avgSupportHeadCount: summaryTable.total ? summaryTable.total.supportHeadCount : 0,
        sumProdHeadCount: summaryTable.total ? summaryTable.total.prodHeadCount : 0,
        sumSupportHeadCount: summaryTable.total ? summaryTable.total.supportHeadCount : 0,
        sumPresentHeadCount: summaryTable.total ? summaryTable.total.presentHeadCount : 0,
        sumLeaveHeadCount: summaryTable.total ? summaryTable.total.leaveHeadCount : 0,
        // Clock-In & Timesheet Monitoring metrics
        clockedInOpenCount: clockedInOpenCount,
        completedShiftCount: completedShiftCount,
        timesheetSubmittedCount: timesheetSubmittedCount,
        timesheetNotSubmittedCount: timesheetNotSubmittedCount,
        timesheetIncompleteCount: timesheetIncompleteCount,
        timesheetExemptCount: timesheetExemptCount,
        // Backward compatibility properties
        notClockedInCount: notClockedInCount,
        onBreakCount: 0
      },
      summaryTable: summaryTable,
      timeByActivity: timeByActivity,
      timeByClient: timeByClient,
      timeByProject: timeByProject,
      employeeStatusList: employeeStatusList,
      leaveQueue: leaveQueue,
      clientMaster: clientMaster,
      rawTaskLogs: rawTaskLogs,
      spreadsheetUrl: ss ? ss.getUrl() : ''
    };
  } catch (err) {
    return { success: false, message: 'Admin Data Error: ' + err.toString() };
  }
}

/**
 * LIGHTWEIGHT RESOURCE ROSTER FETCHER FOR DATE FILTER
 * Returns resource details for a specific date without refreshing/changing top KPIs or summary charts.
 */
function getResourceRosterForDate(filters) {
  filters = filters || {};
  var res = getAdminDashboardData({
    period: 'day',
    date: filters.date,
    client: filters.client || 'ALL',
    project: filters.project || 'ALL',
    team: filters.team || 'ALL',
    shift: filters.shift || 'ALL',
    search: '',
    _rosterOnly: true
  });
  if (!res || !res.success) {
    return { success: false, message: (res && res.message) ? res.message : 'Failed to load date records.' };
  }
  return {
    success: true,
    targetDate: res.targetDate,
    employeeStatusList: res.employeeStatusList || []
  };
}

/**
 * BUILDS EXECUTIVE PRODUCTIVITY & HEADCOUNT SUMMARY TABLE
 * Directly modeled from the spreadsheet reference.
 * Formulas:
 * - General Shift: Avg Prod HC * 8 hrs * Working Days
 * - 1st, Afternoon, 2nd: Avg Prod HC * 7 hrs * Working Days
 * - Prod Utilization % = (Active Prod Hrs / Total Available Prod Hrs) * 100
 * - Non Productive % = ((Training + Idle + Down Time + Meeting) / Total Available Prod Hrs) * 100
 */
function buildProductivitySummaryTable(
  allTasks,
  allAttendance,
  users,
  period,
  targetDate,
  startDate,
  endDate,
  selectedClient,
  selectedProject,
  selectedTeam,
  selectedShift,
  timeZone
) {
  timeZone = timeZone || getScriptTimeZoneSafe();
  var rows = [];

  // 1. Build lookup for users
  var userMap = {};
  var userList = [];
  for (var u = 0; u < users.length; u++) {
    var usr = users[u];
    var empKey = String(usr.emp_id || '').trim().toLowerCase();
    var cleanEmpKey = empKey.replace(/[^a-z0-9]/g, '');
    var emailKey = String(usr.email || '').trim().toLowerCase();
    var desig = String(usr.job_designation || usr.designation || '').toUpperCase();
    var role = String(usr.app_role || usr.role || '').toUpperCase();
    var tm = String(usr.team || '').toUpperCase();

    var isSupport = (desig && ['TL', 'LEAD', 'MANAGER', 'QA', 'SUPPORT', 'TRAINER', 'SME', 'OPS'].indexOf(desig) !== -1) ||
                    (role && ['ADMIN', 'MANAGER', 'LEAD', 'MANAGEMENT'].indexOf(role) !== -1) ||
                    (tm === 'MANAGEMENT' || tm === 'SUPPORT');
    var isProd = !isSupport;

    var shift = normalizeShiftType(usr.default_shift || 'General');

    // Filter by team
    if (selectedTeam !== 'ALL' && tm !== selectedTeam.toUpperCase()) continue;
    // Filter by shift
    if (selectedShift !== 'ALL' && shift.toUpperCase() !== selectedShift.toUpperCase()) continue;

    var rawDefProj = String(usr.default_project || '').trim();
    if (rawDefProj.toUpperCase() === 'N/A' || rawDefProj.toUpperCase() === 'NA') rawDefProj = '';
    var rawDefClient = String(usr.default_client || '').trim();
    if (rawDefClient.toUpperCase() === 'N/A' || rawDefClient.toUpperCase() === 'NA') rawDefClient = '';

    var uInfo = {
      emp_id: usr.emp_id,
      emp_name: usr.emp_name,
      email: usr.email || '',
      team: usr.team || 'Annotation',
      isSupport: isSupport,
      isProd: isProd,
      defaultClient: rawDefClient || 'iMerit',
      defaultProject: rawDefProj,
      shiftType: shift
    };
    userMap[empKey] = uInfo;
    if (cleanEmpKey && cleanEmpKey !== empKey) userMap[cleanEmpKey] = uInfo;
    if (emailKey) userMap[emailKey] = uInfo;
    userList.push(uInfo);
  }

  // Canonical Project Resolver to unify naming variations (e.g. 'AM-Ball' vs 'AMBALL')
  function cleanMatchStr(str) {
    return String(str || '').toUpperCase().replace(/[\s\-_]/g, '');
  }

  var canonicalProjects = {};

  function resolveCanonicalProject(rawClient, rawProject) {
    var c = String(rawClient || '').trim() || 'iMerit';
    var p = String(rawProject || '').trim();
    if (!p || p.toUpperCase() === 'N/A' || p.toUpperCase() === 'NA') return null;

    var cleanKey = cleanMatchStr(c) + '|||' + cleanMatchStr(p);
    if (!canonicalProjects[cleanKey]) {
      canonicalProjects[cleanKey] = {
        client: c,
        project: p,
        display: c + ' - ' + p,
        cleanKey: cleanKey
      };
    } else {
      var existing = canonicalProjects[cleanKey];
      // If incoming string has formatting characters (hyphens or spaces) and existing is flat/all-caps, upgrade display
      if (/[\s\-_]/.test(p) && !/[\s\-_]/.test(existing.project)) {
        existing.project = p;
        existing.display = existing.client + ' - ' + p;
      }
    }
    return canonicalProjects[cleanKey];
  }

  // 2. Identify slices and attendance mapping
  var sliceMap = {};
  var empAttendanceDaily = {}; // dateStr -> empKey -> attRow

  for (var a = 0; a < allAttendance.length; a++) {
    var att = allAttendance[a];
    var aDate = att.normalizedDate;
    if (!aDate) continue;
    var aEmp = String(att.emp_id || '').trim().toLowerCase();
    var cleanAEmp = aEmp.replace(/[^a-z0-9]/g, '');
    var aEmail = String(att.email || '').trim().toLowerCase();

    if (!empAttendanceDaily[aDate]) empAttendanceDaily[aDate] = {};
    if (aEmp) empAttendanceDaily[aDate][aEmp] = att;
    if (cleanAEmp && cleanAEmp !== aEmp) empAttendanceDaily[aDate][cleanAEmp] = att;
    if (aEmail) empAttendanceDaily[aDate][aEmail] = att;
  }

  function getSliceInfo(dateStr) {
    var dParts = dateStr.split('-');
    var yr = parseInt(dParts[0], 10);
    var mo = parseInt(dParts[1], 10) - 1;
    var dy = parseInt(dParts[2], 10);
    var dObj = new Date(yr, mo, dy);

    if (period === 'month') {
      var moShort = Utilities.formatDate(dObj, timeZone, 'MMM');
      var moKey = dParts[0] + '-' + dParts[1];
      var label = moShort;
      var todayNormalized = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
      if (moKey === todayNormalized.substring(0, 7) && dy > 1) {
        var daySuffix = (dy === 1 || dy === 21 || dy === 31) ? 'st' : ((dy === 2 || dy === 22) ? 'nd' : ((dy === 3 || dy === 23) ? 'rd' : 'th'));
        label = moShort + ' till ' + dy + daySuffix;
      }
      return { key: moKey, label: label, sortOrder: moKey };
    } else if (period === 'week') {
      var wRange = getDateRangeForPeriod(dateStr, 'week', timeZone);
      return { key: wRange.startDate, label: wRange.label, sortOrder: wRange.startDate };
    } else {
      return { key: dateStr, label: Utilities.formatDate(dObj, timeZone, 'dd MMM yyyy'), sortOrder: dateStr };
    }
  }

  function getDatesForSlice(slKey, slLabel, periodType, dtStart, dtEnd) {
    var dates = [];
    if (periodType === 'day') {
      dates.push(slKey);
      return dates;
    }
    if (periodType === 'week') {
      var p = slKey.split('-');
      var baseDate = new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10));
      for (var i = 0; i < 7; i++) {
        var cur = new Date(baseDate.getTime() + (i * 24 * 60 * 60 * 1000));
        dates.push(Utilities.formatDate(cur, timeZone, 'yyyy-MM-dd'));
      }
      return dates;
    }
    if (periodType === 'month') {
      var parts = slKey.split('-');
      var yr = parseInt(parts[0], 10);
      var mo = parseInt(parts[1], 10); // 1-12
      var tillMatch = slLabel && slLabel.match(/till\s+(\d+)/i);
      var maxDays = tillMatch ? parseInt(tillMatch[1], 10) : new Date(yr, mo, 0).getDate();
      for (var d = 1; d <= maxDays; d++) {
        var dStr = (d < 10 ? '0' : '') + d;
        var moStr = (mo < 10 ? '0' : '') + mo;
        dates.push(yr + '-' + moStr + '-' + dStr);
      }
      return dates;
    }
    if (dtStart && dtEnd) {
      var p1 = dtStart.split('-');
      var p2 = dtEnd.split('-');
      var d1 = new Date(parseInt(p1[0], 10), parseInt(p1[1], 10) - 1, parseInt(p1[2], 10));
      var d2 = new Date(parseInt(p2[0], 10), parseInt(p2[1], 10) - 1, parseInt(p2[2], 10));
      var curD = new Date(d1.getTime());
      while (curD <= d2) {
        dates.push(Utilities.formatDate(curD, timeZone, 'yyyy-MM-dd'));
        curD.setTime(curD.getTime() + 24 * 60 * 60 * 1000);
      }
      if (dates.length > 0) return dates;
    }
    dates.push(slKey);
    return dates;
  }

  // Track total logged hours per (date, emp) across ALL projects so multi-project days split headcount proportionally
  var empAllProjectDayHrs = {};

  // Populate tasks into slices
  for (var t = 0; t < allTasks.length; t++) {
    var tsk = allTasks[t];
    var tDate = tsk.normalizedDate;
    if (!tDate) continue;

    var tEmp = String(tsk.emp_id || '').trim().toLowerCase();
    var cleanTEmp = tEmp.replace(/[^a-z0-9]/g, '') || tEmp;
    var usr = userMap[tEmp] || userMap[cleanTEmp];
    if (!usr) continue;

    var tHrsAll = Number(tsk.actual_worked_hours) || 0;
    if (tHrsAll > 0) {
      if (!empAllProjectDayHrs[tDate]) empAllProjectDayHrs[tDate] = {};
      empAllProjectDayHrs[tDate][cleanTEmp] = (empAllProjectDayHrs[tDate][cleanTEmp] || 0) + tHrsAll;
    }

    var rawClient = String(tsk.active_client || usr.defaultClient || 'iMerit').trim();
    var rawProj = String(tsk.active_project || usr.defaultProject || '').trim();
    var canonPrj = resolveCanonicalProject(rawClient, rawProj);
    if (!canonPrj) continue;

    if (selectedClient !== 'ALL' && cleanMatchStr(canonPrj.client) !== cleanMatchStr(selectedClient)) continue;
    if (selectedProject !== 'ALL' && cleanMatchStr(canonPrj.project) !== cleanMatchStr(selectedProject)) continue;

    var projDisplay = canonPrj.display;

    var sInfo = getSliceInfo(tDate);
    if (!sliceMap[sInfo.key]) {
      sliceMap[sInfo.key] = { label: sInfo.label, sortOrder: sInfo.sortOrder, projects: {} };
    }
    if (!sliceMap[sInfo.key].projects[projDisplay]) {
      sliceMap[sInfo.key].projects[projDisplay] = {
        client: canonPrj.client,
        project: canonPrj.project,
        tasks: [],
        tasksByDateAndEmp: {}
      };
    }

    var pObj = sliceMap[sInfo.key].projects[projDisplay];
    pObj.tasks.push(tsk);
    if (!pObj.tasksByDateAndEmp[tDate]) pObj.tasksByDateAndEmp[tDate] = {};
    if (!pObj.tasksByDateAndEmp[tDate][tEmp]) pObj.tasksByDateAndEmp[tDate][tEmp] = [];
    pObj.tasksByDateAndEmp[tDate][tEmp].push(tsk);
  }

  // Baseline fallback if sliceMap is empty or projects need registration
  var activeDateStr = targetDate || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  var activeSlice = getSliceInfo(activeDateStr);
  if (!sliceMap[activeSlice.key]) {
    sliceMap[activeSlice.key] = { label: activeSlice.label, sortOrder: activeSlice.sortOrder, projects: {} };
  }

  // Register all projects belonging to users in userList across slices so leave/headcount isn't dropped
  for (var uIdx = 0; uIdx < userList.length; uIdx++) {
    var uInf = userList[uIdx];
    var uClient = uInf.defaultClient || 'iMerit';
    var uProj = uInf.defaultProject;
    var canonPrj = resolveCanonicalProject(uClient, uProj);
    if (!canonPrj) continue;

    if (selectedClient !== 'ALL' && cleanMatchStr(canonPrj.client) !== cleanMatchStr(selectedClient)) continue;
    if (selectedProject !== 'ALL' && cleanMatchStr(canonPrj.project) !== cleanMatchStr(selectedProject)) continue;

    var pDisplay = canonPrj.display;
    for (var sKey in sliceMap) {
      if (!sliceMap[sKey].projects[pDisplay]) {
        sliceMap[sKey].projects[pDisplay] = {
          client: canonPrj.client,
          project: canonPrj.project,
          tasks: [],
          tasksByDateAndEmp: {}
        };
      }
    }
  }

  // Ensure active slice has at least one project
  for (var sKey in sliceMap) {
    if (Object.keys(sliceMap[sKey].projects).length === 0) {
      var defClient = selectedClient !== 'ALL' ? selectedClient : 'iMerit';
      var defProj = selectedProject !== 'ALL' ? selectedProject : 'AM-Ball';
      var canonDef = resolveCanonicalProject(defClient, defProj) || { client: defClient, project: defProj, display: defClient + ' - ' + defProj };
      sliceMap[sKey].projects[canonDef.display] = {
        client: canonDef.client,
        project: canonDef.project,
        tasks: [],
        tasksByDateAndEmp: {}
      };
    }
  }

  // 3. Compute metric rows across all slices and projects
  var sortedSliceKeys = Object.keys(sliceMap).sort(function(a, b) {
    return sliceMap[a].sortOrder.localeCompare(sliceMap[b].sortOrder);
  });

  var totalProdHCSum = 0;
  var totalPresentHCSum = 0;
  var totalLeaveHCSum = 0;
  var totalSupportHCSum = 0;
  var totalDaysSum = 0;
  var totalAvailHoursSum = 0;
  var totalActiveProdHoursSum = 0;
  var totalTrainingHoursSum = 0;
  var totalIdleHoursSum = 0;
  var totalDownTimeHoursSum = 0;
  var totalMeetingHoursSum = 0;
  var totalLeaveHoursSum = 0;
  var totalDeficitSurplusSum = 0;

  for (var k = 0; k < sortedSliceKeys.length; k++) {
    var slKey = sortedSliceKeys[k];
    var slObj = sliceMap[slKey];
    var datesInSlice = getDatesForSlice(slKey, slObj.label, period, startDate, endDate);
    var totalDaysCount = datesInSlice.length || 1;

    for (var pName in slObj.projects) {
      var prj = slObj.projects[pName];
      var sumDailyProdHC = 0;
      var sumDailyPresentHC = 0;
      var sumDailyLeaveHC = 0;
      var sumDailySupportHC = 0;
      var sumDailyAvailProdHrs = 0;
      var prjLeaveHrs = 0;

      // Iterate through EVERY calendar day in the selected range
      // Days with 0 employee logins contribute 0 headcount
      for (var d = 0; d < datesInSlice.length; d++) {
        var dtStr = datesInSlice[d];
        var dailyProdHC = 0;
        var dailyPresentHC = 0;
        var dailyLeaveHC = 0;
        var dailySupportHC = 0;
        var dailyAvailProdHrs = 0;

        for (var e = 0; e < userList.length; e++) {
          var usr = userList[e];
          var empIdLower = String(usr.emp_id || '').trim().toLowerCase();
          var cleanEmpId = empIdLower.replace(/[^a-z0-9]/g, '');
          var userEmail = String(usr.email || '').trim().toLowerCase();

          var uTasks = (prj.tasksByDateAndEmp[dtStr] && (prj.tasksByDateAndEmp[dtStr][empIdLower] || prj.tasksByDateAndEmp[dtStr][cleanEmpId])) ? (prj.tasksByDateAndEmp[dtStr][empIdLower] || prj.tasksByDateAndEmp[dtStr][cleanEmpId]) : [];

          var isDefaultPrj = (cleanMatchStr(usr.defaultProject) === cleanMatchStr(prj.project)) &&
                             (selectedClient === 'ALL' || cleanMatchStr(usr.defaultClient) === cleanMatchStr(prj.client));

          // An associate belongs to this project if they worked tasks on it, or if it is their primary default project
          var belongsToProject = (uTasks.length > 0) || isDefaultPrj;

          if (!belongsToProject) continue;

          var att = (empAttendanceDaily[dtStr] && (
            empAttendanceDaily[dtStr][empIdLower] ||
            empAttendanceDaily[dtStr][cleanEmpId] ||
            (userEmail && empAttendanceDaily[dtStr][userEmail])
          )) || null;

          var attStatus = att ? String(att.attendance_status || '').toUpperCase() : '';
          var shStatus = att ? String(att.shift_status || '').toUpperCase() : '';
          var empShift = (att && att.shift_type) ? normalizeShiftType(att.shift_type) : usr.shiftType;
          var stdH = getShiftStandardHours(empShift);

          // Determine project ownership for leave attribution:
          // Leave hours belong to this project if it is their primary default project, or if they worked exclusively on it and have no default
          var shouldChargeLeave = isDefaultPrj || (uTasks.length > 0 && !usr.defaultProject);

          // 1. Week Off or Holiday: strictly EXCLUDE from Head Count and Production Hours ONLY IF NO WORK LOGS RECORDED
          var isWOorHoliday = (attStatus === 'WO' || shStatus === 'WO' || attStatus === 'HOLIDAY' || shStatus === 'HOLIDAY');
          if (isWOorHoliday && uTasks.length === 0) {
            continue;
          }

          // 2. Identify and Calculate Leave:
          // Recognizes PL, UL, ABSENT, LEAVE_CLOSED, LEAVE, HL, PERMISSION, PERM, or any explicit leave_hours recorded
          var isFullLeave = (['PL', 'UL', 'ABSENT', 'LEAVE_CLOSED', 'LEAVE'].indexOf(attStatus) !== -1 || shStatus === 'LEAVE_CLOSED' || shStatus === 'LEAVE');
          var isHalfLeave = (attStatus === 'HL');
          var isPerm = (attStatus === 'PERMISSION' || attStatus === 'PERM' || attStatus === 'OD');
          var hasRecordedLeave = isFullLeave || isHalfLeave || isPerm || (att && Number(att.leave_hours) > 0);

          if (hasRecordedLeave && shouldChargeLeave) {
            var empLeaveHrs = 0;
            if (att && Number(att.leave_hours) > 0) {
              empLeaveHrs = Number(att.leave_hours);
            } else if (isFullLeave) {
              empLeaveHrs = stdH;
            } else if (isHalfLeave) {
              empLeaveHrs = stdH / 2.0;
            } else if (isPerm) {
              empLeaveHrs = (att && Number(att.permission_hours) > 0 ? Number(att.permission_hours) : 2.0);
            }

            prjLeaveHrs += empLeaveHrs;

            if (isFullLeave) {
              dailyLeaveHC += 1;
              dailyProdHC += 1;
            } else if (isHalfLeave) {
              dailyLeaveHC += 0.5;
              dailyProdHC += 0.5;
            }
          }

          // If on full day leave and no active work tasks recorded, skip active presence
          if (isFullLeave && uTasks.length === 0) {
            continue;
          }

          // 3. Activity qualification:
          // Support Head Count: calculated from records where activity_type === 'Support'
          // Support headcount does NOT count toward Production Hours
          // Production Hours calculated using ONLY employees assigned to Production, Idle, Down Time, Client Meeting, or Internal Meeting
          // Exclude Support and Training from Production Hours
          var empTotalDayLogged = (empAllProjectDayHrs[dtStr] && (empAllProjectDayHrs[dtStr][cleanEmpId] || empAllProjectDayHrs[dtStr][empIdLower])) || 0;

          if (uTasks.length > 0) {
            var projDayHrs = 0;
            for (var utIdx = 0; utIdx < uTasks.length; utIdx++) {
              projDayHrs += Number(uTasks[utIdx].actual_worked_hours) || 0;
            }
            var projShare = (empTotalDayLogged > 0 && projDayHrs > 0)
              ? Math.min(1.0, projDayHrs / empTotalDayLogged)
              : 1.0;

            var hasSupport = uTasks.some(function(t) { return t.activity_type === 'Support'; });
            var hasProdQual = uTasks.some(function(t) {
              return ['Production', 'Idle', 'Down Time', 'Client Meeting', 'Internal Meeting'].indexOf(t.activity_type) !== -1;
            });

            if (hasSupport && !hasProdQual) {
              dailySupportHC += projShare;
            }
            if (hasProdQual) {
              var presPortion = isHalfLeave ? 0.5 : (isFullLeave ? 0.0 : 1.0);
              var scaledPortion = presPortion * projShare;
              if (scaledPortion > 0) {
                dailyPresentHC += scaledPortion;
                if (!isHalfLeave && !isFullLeave) {
                  dailyProdHC += scaledPortion;
                }
              } else if (isFullLeave) {
                dailyPresentHC += projShare;
              }
              dailyAvailProdHrs += (stdH * projShare);
            }
          } else if (empTotalDayLogged <= 0) {
            var isClocked = att && (shStatus === 'OPEN' || shStatus === 'CLOSED' || attStatus === 'PRESENT');
            if (isClocked && !isFullLeave) {
              if (usr.isSupport) {
                dailySupportHC++;
              } else {
                var presPortion = isHalfLeave ? 0.5 : 1.0;
                dailyPresentHC += presPortion;
                if (!isHalfLeave) {
                  dailyProdHC += presPortion;
                }
                dailyAvailProdHrs += stdH;
              }
            }
          }
        }

        sumDailyProdHC += dailyProdHC;
        sumDailyPresentHC += dailyPresentHC;
        sumDailyLeaveHC += dailyLeaveHC;
        sumDailySupportHC += dailySupportHC;
        sumDailyAvailProdHrs += dailyAvailProdHrs;
      }

      // Sum of Headcount across all days in the period (instead of average)
      var prodHC = (sumDailyProdHC % 1 === 0) ? sumDailyProdHC : Number(sumDailyProdHC.toFixed(2));
      var presentHC = (sumDailyPresentHC % 1 === 0) ? sumDailyPresentHC : Number(sumDailyPresentHC.toFixed(2));
      var leaveHC = (sumDailyLeaveHC % 1 === 0) ? sumDailyLeaveHC : Number(sumDailyLeaveHC.toFixed(2));
      var supportHC = (sumDailySupportHC % 1 === 0) ? sumDailySupportHC : Number(sumDailySupportHC.toFixed(2));
      var availProdHours = Number(sumDailyAvailProdHrs.toFixed(2));

      // Benchmark fallback if employees are scheduled
      if (availProdHours === 0 && prodHC > 0) {
        var defaultStdHrs = getShiftStandardHours(selectedShift !== 'ALL' ? selectedShift : 'General');
        availProdHours = Number((prodHC * defaultStdHrs).toFixed(2));
      }

      var activeProdHrs = 0;
      var trainingHrs = 0;
      var idleHrs = 0;
      var downTimeHrs = 0;
      var meetingHrs = 0;

      for (var tk = 0; tk < prj.tasks.length; tk++) {
        var tTask = prj.tasks[tk];
        var actType = tTask.activity_type || 'Production';
        var actHrs = Number(tTask.actual_worked_hours) || 0;

        if (actType === 'Production') {
          activeProdHrs += actHrs;
        } else if (actType === 'Training (Material Go-Through)') {
          trainingHrs += actHrs;
        } else if (actType === 'Idle') {
          idleHrs += actHrs;
        } else if (actType === 'Down Time') {
          downTimeHrs += actHrs;
        } else if (actType === 'Client Meeting' || actType === 'Internal Meeting') {
          meetingHrs += actHrs;
        }
      }

      activeProdHrs = Number(activeProdHrs.toFixed(2));
      trainingHrs = Number(trainingHrs.toFixed(2));
      idleHrs = Number(idleHrs.toFixed(2));
      downTimeHrs = Number(downTimeHrs.toFixed(2));
      meetingHrs = Number(meetingHrs.toFixed(2));
      var leaveHrs = Number(prjLeaveHrs.toFixed(2));

      // Distinct Task Contributor Safeguard:
      // If qualifying productive work logs exist on this project/date slice, Head Count and Available Prod Hours must NEVER be 0
      if (prodHC === 0 && (activeProdHrs > 0 || idleHrs > 0 || meetingHrs > 0 || downTimeHrs > 0)) {
        var distinctEmps = {};
        for (var tk2 = 0; tk2 < prj.tasks.length; tk2++) {
          var tTk2 = prj.tasks[tk2];
          var aTyp2 = tTk2.activity_type || 'Production';
          if (['Production', 'Idle', 'Down Time', 'Client Meeting', 'Internal Meeting'].indexOf(aTyp2) !== -1) {
            distinctEmps[String(tTk2.emp_id || '').trim().toLowerCase()] = true;
          }
        }
        var countDistinct = Object.keys(distinctEmps).length;
        if (countDistinct > 0) {
          prodHC = countDistinct;
          presentHC = countDistinct;
          var defaultShiftH = getShiftStandardHours(selectedShift !== 'ALL' ? selectedShift : 'General');
          availProdHours = Number((prodHC * defaultShiftH).toFixed(2));
        }
      }

      // Support Headcount Safeguard: If support tasks exist on this project/date slice, Support HC must NEVER be 0
      if (supportHC === 0) {
        var distinctSupportEmps = {};
        for (var tkS = 0; tkS < prj.tasks.length; tkS++) {
          var tTkS = prj.tasks[tkS];
          if (tTkS.activity_type === 'Support') {
            distinctSupportEmps[String(tTkS.emp_id || '').trim().toLowerCase()] = true;
          }
        }
        var countDistinctSupport = Object.keys(distinctSupportEmps).length;
        if (countDistinctSupport > 0) {
          supportHC = countDistinctSupport;
        }
      }

      var totalAccountedHrs = activeProdHrs + trainingHrs + idleHrs + downTimeHrs + meetingHrs + leaveHrs;
      var deficitSurplusHrs = Number((totalAccountedHrs - availProdHours).toFixed(2));

      var prodUtilPct = availProdHours > 0 ? Number(((activeProdHrs / availProdHours) * 100).toFixed(2)) : 0;
      var nonProdPct = availProdHours > 0 ? Number((((trainingHrs + idleHrs + downTimeHrs + meetingHrs) / availProdHours) * 100).toFixed(2)) : 0;

      // Skip empty/phantom rows if not explicitly filtered and no activity/headcount/leave recorded
      if (selectedProject === 'ALL' && selectedClient === 'ALL' && prj.tasks.length === 0 && prodHC === 0 && supportHC === 0 && availProdHours === 0 && activeProdHrs === 0 && leaveHrs === 0) {
        continue;
      }

      rows.push({
        period: slObj.label,
        projectName: pName,
        days: totalDaysCount,
        prodHeadCount: prodHC,
        presentHeadCount: presentHC,
        leaveHeadCount: leaveHC,
        supportHeadCount: supportHC,
        totalAvailableProdHrs: availProdHours,
        activeProductionHrs: activeProdHrs,
        trainingHrs: trainingHrs,
        idleHrs: idleHrs,
        downTimeHrs: downTimeHrs,
        meetingHrs: meetingHrs,
        leaveHrs: leaveHrs,
        deficitSurplusHrs: deficitSurplusHrs,
        productionUtilizationPct: prodUtilPct,
        nonProductiveHoursPct: nonProdPct
      });

      totalProdHCSum += prodHC;
      totalPresentHCSum += presentHC;
      totalLeaveHCSum += leaveHC;
      totalSupportHCSum += supportHC;
      totalDaysSum += totalDaysCount;
      totalAvailHoursSum += availProdHours;
      totalActiveProdHoursSum += activeProdHrs;
      totalTrainingHoursSum += trainingHrs;
      totalIdleHoursSum += idleHrs;
      totalDownTimeHoursSum += downTimeHrs;
      totalMeetingHoursSum += meetingHrs;
      totalLeaveHoursSum += leaveHrs;
      totalDeficitSurplusSum += deficitSurplusHrs;
    }
  }

  if (rows.length === 0) {
    var defClient = selectedClient !== 'ALL' ? selectedClient : 'iMerit';
    var defProj = selectedProject !== 'ALL' ? selectedProject : 'AM-Ball';
    var canonDef = resolveCanonicalProject(defClient, defProj) || { client: defClient, project: defProj, display: defClient + ' - ' + defProj };
    rows.push({
      period: activeSlice.label,
      projectName: canonDef.display,
      days: 0,
      prodHeadCount: 0,
      presentHeadCount: 0,
      leaveHeadCount: 0,
      supportHeadCount: 0,
      totalAvailableProdHrs: 0,
      activeProductionHrs: 0,
      trainingHrs: 0,
      idleHrs: 0,
      downTimeHrs: 0,
      meetingHrs: 0,
      leaveHrs: 0,
      deficitSurplusHrs: 0,
      productionUtilizationPct: 0,
      nonProductiveHoursPct: 0
    });
  }

  var overallProdHC = (totalProdHCSum % 1 === 0) ? totalProdHCSum : Number(totalProdHCSum.toFixed(2));
  var overallPresentHC = (totalPresentHCSum % 1 === 0) ? totalPresentHCSum : Number(totalPresentHCSum.toFixed(2));
  var overallLeaveHC = (totalLeaveHCSum % 1 === 0) ? totalLeaveHCSum : Number(totalLeaveHCSum.toFixed(2));
  var overallSupportHC = (totalSupportHCSum % 1 === 0) ? totalSupportHCSum : Number(totalSupportHCSum.toFixed(2));
  var overallAvailProdHrs = Number(totalAvailHoursSum.toFixed(2));
  var overallActiveProdHrs = Number(totalActiveProdHoursSum.toFixed(2));
  var overallTrainingHrs = Number(totalTrainingHoursSum.toFixed(2));
  var overallIdleHrs = Number(totalIdleHoursSum.toFixed(2));
  var overallDownTimeHrs = Number(totalDownTimeHoursSum.toFixed(2));
  var overallMeetingHrs = Number(totalMeetingHoursSum.toFixed(2));
  var overallLeaveHrs = Number(totalLeaveHoursSum.toFixed(2));

  var overallProdUtilPct = overallAvailProdHrs > 0 ? Number(((overallActiveProdHrs / overallAvailProdHrs) * 100).toFixed(2)) : 0;
  // Total row Non Productive % matches spreadsheet reference formula: (Total Avail - Active Prod) / Total Avail
  var overallNonProdPct = overallAvailProdHrs > 0 ? Number((((overallAvailProdHrs - overallActiveProdHrs) / overallAvailProdHrs) * 100).toFixed(2)) : 0;
  var overallDeficitSurplusHrs = Number(((overallActiveProdHrs + overallTrainingHrs + overallIdleHrs + overallDownTimeHrs + overallMeetingHrs + overallLeaveHrs) - overallAvailProdHrs).toFixed(2));

  var totalRow = {
    period: 'Total',
    projectName: '',
    days: totalDaysSum,
    prodHeadCount: overallProdHC,
    presentHeadCount: overallPresentHC,
    leaveHeadCount: overallLeaveHC,
    supportHeadCount: overallSupportHC,
    totalAvailableProdHrs: overallAvailProdHrs,
    activeProductionHrs: overallActiveProdHrs,
    trainingHrs: overallTrainingHrs,
    idleHrs: overallIdleHrs,
    downTimeHrs: overallDownTimeHrs,
    meetingHrs: overallMeetingHrs,
    leaveHrs: overallLeaveHrs,
    deficitSurplusHrs: overallDeficitSurplusHrs,
    productionUtilizationPct: overallProdUtilPct,
    nonProductiveHoursPct: overallNonProdPct
  };

  return {
    columns: [
      'Month', 'Project Name', 'Days', 'Prod Head Count', 'Present HC', 'Leave HC',
      'Support Head Count', 'Total Available Production Hrs', 'Active production Hours',
      'Training (Client + Internal)', 'Idle', 'Down Time', 'Meeting (Client + Internal)',
      'Leave', 'Defficit/Surpluse Hrs', 'Production Utilization %', 'Non Productive Hours %'
    ],
    rows: rows,
    total: totalRow
  };
}

/**
 * ADMIN: Add/Update Client Project Benchmark
 */
function updateClientProjectMaster(payload) {
  try {
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var sheet = ss.getSheetByName(SHEET_NAMES.CLIENT_MASTER);
    if (!sheet) return { success: false, message: 'Client Master sheet not found.' };

    var data = sheet.getDataRange().getValues();
    if (data.length === 0) return { success: false, message: 'Client Master headers missing.' };
    var headers = data[0];
    var hMap = {};
    for (var hh = 0; hh < headers.length; hh++) {
      hMap[String(headers[hh] || '').trim().toLowerCase().replace(/[\s_-]/g, '')] = hh;
    }

    var clientIdx = hMap['clientname'] !== undefined ? hMap['clientname'] : -1;
    var projIdx = hMap['projectname'] !== undefined ? hMap['projectname'] : -1;
    var actIdx = hMap['activitytype'] !== undefined ? hMap['activitytype'] : -1;
    var ahtIdx = hMap['ahtminutes'] !== undefined ? hMap['ahtminutes'] : -1;
    var billableIdx = hMap['isbillable'] !== undefined ? hMap['isbillable'] : -1;
    var activeIdx = hMap['isactive'] !== undefined ? hMap['isactive'] : -1;
    var notesIdx = hMap['notes'] !== undefined ? hMap['notes'] : -1;

    var clientVal = String(payload.client_name || '').trim();
    var projVal = String(payload.project_name || '').trim();
    var actVal = String(payload.activity_type || 'Production Work').trim();
    var ahtVal = Number(payload.aht_minutes) || 15;
    var billableVal = payload.is_billable ? true : false;
    var activeVal = payload.is_active !== undefined ? (payload.is_active ? true : false) : true;
    var notesVal = String(payload.notes || '').trim();

    for (var i = 1; i < data.length; i++) {
      var rClient = clientIdx !== -1 ? String(data[i][clientIdx] || '').trim().toLowerCase() : '';
      var rProj = projIdx !== -1 ? String(data[i][projIdx] || '').trim().toLowerCase() : '';
      var rAct = actIdx !== -1 ? String(data[i][actIdx] || '').trim().toLowerCase() : '';

      var matchClientProj = rClient === clientVal.toLowerCase() && rProj === projVal.toLowerCase();
      var matchAct = actIdx === -1 || !rAct || rAct === actVal.toLowerCase();

      if (matchClientProj && matchAct) {
        var updRow = data[i].slice();
        if (actIdx !== -1) updRow[actIdx] = actVal;
        if (ahtIdx !== -1) updRow[ahtIdx] = ahtVal;
        if (billableIdx !== -1) updRow[billableIdx] = billableVal;
        if (activeIdx !== -1) updRow[activeIdx] = activeVal;
        if (notesIdx !== -1) updRow[notesIdx] = notesVal;
        sheet.getRange(i + 1, 1, 1, updRow.length).setValues([updRow]);
        invalidateClientMasterCache();
        return { success: true, message: 'Updated existing client project benchmark successfully.' };
      }
    }

    var newRow = new Array(headers.length);
    for (var c = 0; c < headers.length; c++) newRow[c] = '';
    if (clientIdx !== -1) newRow[clientIdx] = clientVal;
    if (projIdx !== -1) newRow[projIdx] = projVal;
    if (actIdx !== -1) newRow[actIdx] = actVal;
    if (ahtIdx !== -1) newRow[ahtIdx] = ahtVal;
    if (billableIdx !== -1) newRow[billableIdx] = billableVal;
    if (activeIdx !== -1) newRow[activeIdx] = activeVal;
    if (notesIdx !== -1) newRow[notesIdx] = notesVal;
    writeRowAtLastContent(sheet, data, newRow);
    invalidateClientMasterCache();
    return { success: true, message: 'Added new client project benchmark successfully.' };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Allows Admin/Manager to reassign an employee's Client & Project in User_Master,
 * update the target date's Attendance_Shift_Logs row, and optionally update
 * Project_Task_Logs on that date, then resync the Executive Summary row.
 */
function updateEmployeeClientProject(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    payload = payload || {};
    var empId = String(payload.emp_id || '').trim();
    var clientName = String(payload.client_name || '').trim();
    var projectName = String(payload.project_name || '').trim();
    var updateTaskLogs = payload.update_task_logs === true || String(payload.update_task_logs || '').toLowerCase() === 'true';

    if (!empId) {
      return { success: false, message: 'Please select an associate.' };
    }
    if (!clientName || !projectName) {
      return { success: false, message: 'Both Client and Project are required.' };
    }

    var ss = getSpreadsheet();
    var timeZone = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var targetDate = payload.date ? normalizeDateStr(payload.date, timeZone) : todayStr;
    if (!targetDate) targetDate = todayStr;

    // Resolve canonical client/project casing against Client_Project_Master when present
    var masterList = getClientMasterData() || [];
    for (var m = 0; m < masterList.length; m++) {
      var mc = String(masterList[m].client_name || '').trim();
      var mp = String(masterList[m].project_name || '').trim();
      if (mc.toLowerCase() === clientName.toLowerCase() && mp.toLowerCase() === projectName.toLowerCase()) {
        clientName = mc;
        projectName = mp;
        break;
      }
    }

    // 1. Update User_Master (default_client & default_project)
    var userSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
    if (!userSheet) {
      return { success: false, message: 'User_Master sheet not found.' };
    }
    var userValues = userSheet.getDataRange().getValues();
    if (userValues.length < 2) {
      return { success: false, message: 'User_Master contains no associate rows.' };
    }

    var uHeaders = userValues[0].slice();
    var normUHeaders = uHeaders.map(function(h) {
      return String(h || '').trim().toLowerCase().replace(/[\s\-]+/g, '_');
    });

    function findUserCol(exactKey, aliases) {
      var idx = normUHeaders.indexOf(exactKey);
      if (idx !== -1) return idx;
      for (var a = 0; a < aliases.length; a++) {
        idx = normUHeaders.indexOf(aliases[a]);
        if (idx !== -1) return idx;
      }
      return -1;
    }

    var uEmpIdCol = findUserCol('emp_id', ['employee_id', 'empid', 'id']);
    var uNameCol = findUserCol('emp_name', ['employee_name', 'name', 'associate_name']);
    var uClientCol = findUserCol('default_client', ['client', 'client_name', 'primary_client']);
    var uProjectCol = findUserCol('default_project', ['project', 'project_name', 'primary_project']);

    if (uEmpIdCol === -1) {
      return { success: false, message: 'emp_id column missing in User_Master.' };
    }

    // Add missing default_client / default_project header columns if absent
    if (uClientCol === -1) {
      uClientCol = uHeaders.length;
      uHeaders.push('default_client');
      normUHeaders.push('default_client');
      userSheet.getRange(1, uClientCol + 1).setValue('default_client');
    }
    if (uProjectCol === -1) {
      uProjectCol = uHeaders.length;
      uHeaders.push('default_project');
      normUHeaders.push('default_project');
      userSheet.getRange(1, uProjectCol + 1).setValue('default_project');
    }

    var empIdLower = empId.toLowerCase();
    var targetUserRowNum = -1;
    var resolvedEmpId = empId;
    var resolvedEmpName = empId;
    for (var ur = 1; ur < userValues.length; ur++) {
      var rowEmpId = String(userValues[ur][uEmpIdCol] || '').trim();
      if (rowEmpId.toLowerCase() === empIdLower) {
        targetUserRowNum = ur + 1;
        resolvedEmpId = rowEmpId;
        if (uNameCol !== -1 && userValues[ur][uNameCol]) {
          resolvedEmpName = String(userValues[ur][uNameCol]).trim();
        }
        break;
      }
    }

    if (targetUserRowNum === -1) {
      return { success: false, message: 'Associate ID "' + empId + '" not found in User_Master.' };
    }

    var updUserRow = userValues[targetUserRowNum - 1].slice();
    while (updUserRow.length <= Math.max(uClientCol, uProjectCol)) updUserRow.push('');
    updUserRow[uClientCol] = clientName;
    updUserRow[uProjectCol] = projectName;
    userSheet.getRange(targetUserRowNum, 1, 1, updUserRow.length).setValues([updUserRow]);
    invalidateUserProfileCache(resolvedEmpId, '');

    // 2. Update target date's Attendance_Shift_Logs row(s) if present
    var attUpdated = 0;
    var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (attSheet && attSheet.getLastRow() > 1) {
      var attData = attSheet.getDataRange().getValues();
      if (attData.length > 0 && attendanceHeadersNeedSync(attData[0])) {
        ensureAttendanceHeaders(attSheet);
        attData = attSheet.getDataRange().getValues();
      }
      var attHeaders = attData[0];
      var attMap = getAttendanceHeaderMap(attHeaders);
      if (attMap.emp_id !== -1 && attMap.date !== -1 && attMap.active_client !== -1 && attMap.active_project !== -1) {
        for (var ar = 1; ar < attData.length; ar++) {
          var aEmp = String(attData[ar][attMap.emp_id] || '').trim().toLowerCase();
          if (aEmp !== resolvedEmpId.toLowerCase()) continue;
          var aDate = normalizeDateStr(attData[ar][attMap.date], timeZone);
          if (aDate === targetDate) {
            var attUpdRow = attData[ar].slice();
            attUpdRow[attMap.active_client] = clientName;
            attUpdRow[attMap.active_project] = projectName;
            attSheet.getRange(ar + 1, 1, 1, attUpdRow.length).setValues([attUpdRow]);
            attUpdated++;
          }
        }
      }
    }

    // 3. Optionally update Project_Task_Logs on targetDate
    var taskLogsUpdated = 0;
    if (updateTaskLogs) {
      var logSheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS);
      if (logSheet && logSheet.getLastRow() > 1) {
        var logData = logSheet.getDataRange().getValues();
        if (logData.length > 0 && projectLogsHeadersNeedSync(logData[0])) {
          ensureProjectLogsHeaders(logSheet);
          logData = logSheet.getDataRange().getValues();
        }
        var logHeaders = logData[0];
        var logMap = getProjectLogsHeaderMap(logHeaders);
        var logDateIdx = logMap.date !== -1 ? logMap.date : (logMap.created_at !== -1 ? logMap.created_at : logMap.work_start_time);
        if (logMap.emp_id !== -1 && logDateIdx !== -1 && logMap.active_client !== -1 && logMap.active_project !== -1) {
          for (var lr = 1; lr < logData.length; lr++) {
            var lEmp = String(logData[lr][logMap.emp_id] || '').trim().toLowerCase();
            if (lEmp !== resolvedEmpId.toLowerCase()) continue;
            var lDate = normalizeDateStr(logData[lr][logDateIdx], timeZone);
            if (!lDate && logMap.created_at !== -1) {
              lDate = normalizeDateStr(logData[lr][logMap.created_at], timeZone);
            }
            if (lDate === targetDate) {
              var logUpdRow = logData[lr].slice();
              logUpdRow[logMap.active_client] = clientName;
              logUpdRow[logMap.active_project] = projectName;
              logSheet.getRange(lr + 1, 1, 1, logUpdRow.length).setValues([logUpdRow]);
              taskLogsUpdated++;
            }
          }
        }
      }
    }

    SpreadsheetApp.flush();
    lock.releaseLock();
    lock = null;

    if (typeof syncExternalDailySummaryRecords === 'function') {
      try {
        syncExternalDailySummaryRecords(targetDate, resolvedEmpId);
      } catch (syncErr) {}
    }

    var msg = 'Updated ' + resolvedEmpName + ' (' + resolvedEmpId + ') to ' + clientName + ' / ' + projectName + '.';
    if (attUpdated > 0) msg += ' Attendance row updated for ' + targetDate + '.';
    if (taskLogsUpdated > 0) msg += ' Updated ' + taskLogsUpdated + ' task log(s) for ' + targetDate + '.';

    return {
      success: true,
      message: msg,
      emp_id: resolvedEmpId,
      client_name: clientName,
      project_name: projectName,
      date: targetDate,
      att_updated: attUpdated,
      task_logs_updated: taskLogsUpdated
    };
  } catch (err) {
    return { success: false, message: 'Failed to update assignment: ' + err.toString() };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

/**
 * ADMIN CONTROL TAB BACKEND ENGINE
 * Full User_Master Directory CRUD: Add/Edit/Deactivate/Remove Employees, Team, Managers, Default Client & Project
 */
function getUserMasterColumnMap(headers) {
  var norm = [];
  for (var i = 0; i < headers.length; i++) {
    norm.push(String(headers[i] || '').trim().toLowerCase().replace(/[\s_-]/g, ''));
  }
  function findCol(exact, aliases) {
    for (var k = 0; k < norm.length; k++) {
      if (norm[k] === exact) return k;
    }
    for (var a = 0; a < aliases.length; a++) {
      for (var j = 0; j < norm.length; j++) {
        if (norm[j] === aliases[a]) return j;
      }
    }
    return -1;
  }
  return {
    emp_id: findCol('empid', ['employeeid', 'empcode', 'employeecode', 'empno', 'employeeno', 'staffid', 'userid', 'eid', 'id']),
    email: findCol('email', ['useremail', 'mail', 'workemail', 'officialemail', 'emailid', 'mailid', 'emailaddress']),
    password: findCol('password', ['userpassword', 'pass', 'pwd', 'passcode', 'userpwd', 'loginpassword', 'pin']),
    emp_name: findCol('empname', ['employeename', 'fullname', 'name', 'associate', 'associatename']),
    default_client: findCol('defaultclient', ['client', 'clientname', 'primaryclient']),
    default_project: findCol('defaultproject', ['project', 'projectname', 'primaryproject']),
    app_role: findCol('approle', ['role', 'userrole', 'accessrole']),
    is_active: findCol('isactive', ['active', 'status', 'accountstatus']),
    team: findCol('team', ['department', 'dept', 'process', 'vertical']),
    work_mode: findCol('workmode', ['mode', 'location']),
    job_designation: findCol('jobdesignation', ['designation', 'title']),
    reporting_manager: findCol('reportingmanager', ['rm', 'manager', 'supervisor', 'teamlead']),
    project_manager: findCol('projectmanager', ['pm', 'projmanager', 'projectlead']),
    default_shift: findCol('defaultshift', ['shift', 'shifttype']),
    working_hours: findCol('workinghours', ['applicableworkinghours', 'shifthours', 'shiftduration', 'expectedhours'])
  };
}

function ensureUserMasterColumns(userSheet) {
  var canonical = [
    'emp_id', 'email', 'password', 'emp_name', 'default_client', 'default_project',
    'app_role', 'is_active', 'team', 'work_mode', 'job_designation',
    'reporting_manager', 'project_manager', 'default_shift'
  ];
  if (userSheet.getLastRow() === 0) {
    userSheet.getRange(1, 1, 1, canonical.length).setValues([canonical]);
    SpreadsheetApp.flush();
    return canonical;
  }
  var headers = userSheet.getRange(1, 1, 1, Math.max(1, userSheet.getLastColumn())).getValues()[0];
  var colMap = getUserMasterColumnMap(headers);
  var added = false;
  canonical.forEach(function(colKey) {
    if (colMap[colKey] === -1) {
      headers.push(colKey);
      userSheet.getRange(1, headers.length).setValue(colKey);
      colMap[colKey] = headers.length - 1;
      added = true;
    }
  });
  if (added) SpreadsheetApp.flush();
  return headers;
}

function isCallerAdminAuthorized(payload) {
  function roleIsAdmin(userObj) {
    if (!userObj || !isUserRowActive(userObj)) return false;
    var r = String(userObj.app_role || userObj.role || '').trim().toLowerCase();
    return (
      r === 'admin' || r === 'executive' || r === 'manager' ||
      r === 'management admin' || r === 'management_admin' || r === 'management' ||
      r === 'super admin' || r === 'superadmin' || r === 'mgmt admin' ||
      r.indexOf('admin') !== -1 || r.indexOf('exec') !== -1 || r.indexOf('manager') !== -1
    );
  }
  var activeEmail = '';
  try { activeEmail = Session.getActiveUser().getEmail() || ''; } catch (e) { activeEmail = ''; }
  if (activeEmail) {
    var ssoUser = getUserByEmail(activeEmail);
    if (ssoUser) {
      if (roleIsAdmin(ssoUser)) return { ok: true, caller: ssoUser };
      return { ok: false, message: 'Access Denied: Admin privileges required.' };
    }
  }
  if (payload && (payload.caller_emp_id || payload.caller_email)) {
    var caller = (payload.caller_emp_id ? getUserByEmpId(payload.caller_emp_id) : null) ||
                 (payload.caller_email ? getUserByEmail(payload.caller_email) : null);
    if (caller && roleIsAdmin(caller)) return { ok: true, caller: caller };
    return { ok: false, message: 'Access Denied: Active Admin account required.' };
  }
  return { ok: false, message: 'Access Denied: Admin session could not be verified.' };
}

function getAdminControlData(payload) {
  try {
    var auth = isCallerAdminAuthorized(payload);
    if (!auth.ok) return { success: false, message: auth.message };

    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';

    var uSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
    var users = [];
    var teamSet = {};
    var pmSet = {};
    var rmSet = {};
    var desigSet = {};

    if (uSheet && uSheet.getLastRow() > 1) {
      var uData = uSheet.getDataRange().getValues();
      var uHeaders = uData[0];
      var colMap = getUserMasterColumnMap(uHeaders);

      for (var i = 1; i < uData.length; i++) {
        var row = uData[i];
        var rawObj = buildSanitizedRowObject(uHeaders, row, timeZone);

        var eid = colMap.emp_id !== -1 ? String(row[colMap.emp_id] || '').trim() : String(rawObj.emp_id || '').trim();
        var ename = colMap.emp_name !== -1 ? String(row[colMap.emp_name] || '').trim() : String(rawObj.emp_name || '').trim();
        var eemail = colMap.email !== -1 ? String(row[colMap.email] || '').trim() : String(rawObj.email || '').trim();
        if (!eid && !ename && !eemail) continue;

        var rawPass = colMap.password !== -1 ? String(row[colMap.password] || '').trim() : '';
        var teamVal = (colMap.team !== -1 && row[colMap.team] !== '' && row[colMap.team] !== null) ? String(row[colMap.team]).trim() : String(rawObj.team || 'Annotation').trim();
        var pmVal = (colMap.project_manager !== -1 && row[colMap.project_manager] !== null) ? String(row[colMap.project_manager] || '').trim() : String(rawObj.project_manager || '').trim();
        var rmVal = (colMap.reporting_manager !== -1 && row[colMap.reporting_manager] !== null) ? String(row[colMap.reporting_manager] || '').trim() : String(rawObj.reporting_manager || '').trim();
        var desigVal = (colMap.job_designation !== -1 && row[colMap.job_designation] !== null) ? String(row[colMap.job_designation] || '').trim() : String(rawObj.job_designation || 'Associate').trim();
        var modeVal = (colMap.work_mode !== -1 && row[colMap.work_mode] !== null) ? String(row[colMap.work_mode] || '').trim() : String(rawObj.work_mode || 'Office').trim();
        var defClient = (colMap.default_client !== -1 && row[colMap.default_client] !== null) ? String(row[colMap.default_client] || '').trim() : String(rawObj.default_client || '').trim();
        var defProj = (colMap.default_project !== -1 && row[colMap.default_project] !== null) ? String(row[colMap.default_project] || '').trim() : String(rawObj.default_project || '').trim();
        var roleVal = (colMap.app_role !== -1 && row[colMap.app_role] !== null) ? String(row[colMap.app_role] || '').trim() : String(rawObj.app_role || 'User').trim();
        var shiftVal = (colMap.default_shift !== -1 && row[colMap.default_shift] !== null && row[colMap.default_shift] !== '') ? normalizeShiftType(row[colMap.default_shift]) : normalizeShiftType(rawObj.default_shift || 'General');
        var activeBool = isUserRowActive(rawObj);

        if (teamVal) teamSet[teamVal] = true;
        if (pmVal) pmSet[pmVal] = true;
        if (rmVal) rmSet[rmVal] = true;
        if (desigVal) desigSet[desigVal] = true;

        users.push({
          row_number: i + 1,
          emp_id: eid,
          emp_name: ename,
          email: eemail,
          app_role: roleVal || 'User',
          is_active: activeBool,
          team: teamVal || 'Annotation',
          work_mode: modeVal || 'Office',
          job_designation: desigVal || 'Associate',
          reporting_manager: rmVal,
          project_manager: pmVal,
          default_client: defClient,
          default_project: defProj,
          default_shift: shiftVal || 'General',
          has_password: Boolean(rawPass)
        });
      }
    }

    var clientMaster = getClientMasterData() || [];
    return {
      success: true,
      users: users,
      clientMaster: clientMaster,
      options: {
        teams: Object.keys(teamSet).sort(),
        projectManagers: Object.keys(pmSet).sort(),
        reportingManagers: Object.keys(rmSet).sort(),
        designations: Object.keys(desigSet).sort()
      }
    };
  } catch (err) {
    return { success: false, message: 'Failed to load Admin Control directory: ' + err.toString() };
  }
}

function saveAdminControlEmployee(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    payload = payload || {};
    var auth = isCallerAdminAuthorized(payload);
    if (!auth.ok) return { success: false, message: auth.message };

    var mode = String(payload.mode || 'create').trim().toLowerCase();
    var origEmpId = String(payload.original_emp_id || '').trim();
    var empId = String(payload.emp_id || '').trim();
    var empName = String(payload.emp_name || '').trim();
    var email = String(payload.email || '').trim();
    var password = (payload.password !== undefined && payload.password !== null) ? String(payload.password).trim() : '';
    var team = String(payload.team || 'Annotation').trim() || 'Annotation';
    var projectManager = String(payload.project_manager || '').trim();
    var reportingManager = String(payload.reporting_manager || '').trim();
    var defaultClient = String(payload.default_client || '').trim();
    var defaultProject = String(payload.default_project || '').trim();
    var appRole = String(payload.app_role || 'User').trim() || 'User';
    var workMode = String(payload.work_mode || 'Office').trim() || 'Office';
    var jobDesignation = String(payload.job_designation || 'Associate').trim() || 'Associate';
    var defaultShift = normalizeShiftType(payload.default_shift || 'General');
    var isActiveBool = (payload.is_active === false || String(payload.is_active || 'true').trim().toUpperCase() === 'FALSE') ? false : true;
    var syncTodayAtt = payload.sync_today_attendance === true || String(payload.sync_today_attendance || '').toLowerCase() === 'true';

    if (!empId) return { success: false, message: 'Employee ID is required.' };
    if (!empName) return { success: false, message: 'Employee Name is required.' };
    if (mode === 'create' && !email) return { success: false, message: 'Work Email is required for new employees.' };

    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';

    // Resolve canonical client/project casing from Client_Project_Master when matching
    if (defaultClient && defaultProject) {
      var masterList = getClientMasterData() || [];
      for (var m = 0; m < masterList.length; m++) {
        var mc = String(masterList[m].client_name || '').trim();
        var mp = String(masterList[m].project_name || '').trim();
        if (mc.toLowerCase() === defaultClient.toLowerCase() && mp.toLowerCase() === defaultProject.toLowerCase()) {
          defaultClient = mc;
          defaultProject = mp;
          break;
        }
      }
    }

    var userSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER) || ss.insertSheet(SHEET_NAMES.USER_MASTER);
    var headers = ensureUserMasterColumns(userSheet);
    var colMap = getUserMasterColumnMap(headers);
    var values = userSheet.getDataRange().getValues();

    var empIdLower = empId.toLowerCase();
    var cleanNewEmp = empIdLower.replace(/[^a-z0-9]/g, '');
    var emailLower = email.toLowerCase();
    var searchOrig = (origEmpId || empId).trim().toLowerCase();
    var cleanOrig = searchOrig.replace(/[^a-z0-9]/g, '');

    var targetRowNum = -1;
    var existingEmail = '';

    for (var r = 1; r < values.length; r++) {
      var rowEmp = colMap.emp_id !== -1 ? String(values[r][colMap.emp_id] || '').trim().toLowerCase() : '';
      var cleanRowEmp = rowEmp.replace(/[^a-z0-9]/g, '');
      var rowEmail = colMap.email !== -1 ? String(values[r][colMap.email] || '').trim().toLowerCase() : '';

      if (mode === 'update' && targetRowNum === -1 && (rowEmp === searchOrig || (cleanOrig && cleanRowEmp === cleanOrig))) {
        targetRowNum = r + 1;
        existingEmail = rowEmail;
        continue;
      }

      if (rowEmp && (rowEmp === empIdLower || (cleanNewEmp && cleanRowEmp === cleanNewEmp))) {
        return { success: false, message: 'Employee ID "' + empId + '" already exists in User_Master.' };
      }
      if (emailLower && rowEmail && rowEmail === emailLower) {
        return { success: false, message: 'Email "' + email + '" is already assigned to another employee (' + (values[r][colMap.emp_id] || 'existing row') + ').' };
      }
    }

    if (mode === 'create') {
      var newRow = new Array(headers.length);
      for (var c = 0; c < headers.length; c++) newRow[c] = '';
      if (colMap.emp_id !== -1) newRow[colMap.emp_id] = empId;
      if (colMap.email !== -1) newRow[colMap.email] = email;
      if (colMap.password !== -1) newRow[colMap.password] = password || 'Hurix@123';
      if (colMap.emp_name !== -1) newRow[colMap.emp_name] = empName;
      if (colMap.default_client !== -1) newRow[colMap.default_client] = defaultClient || 'iMerit';
      if (colMap.default_project !== -1) newRow[colMap.default_project] = defaultProject || 'Pravah';
      if (colMap.app_role !== -1) newRow[colMap.app_role] = appRole;
      if (colMap.is_active !== -1) newRow[colMap.is_active] = isActiveBool;
      if (colMap.team !== -1) newRow[colMap.team] = team;
      if (colMap.work_mode !== -1) newRow[colMap.work_mode] = workMode;
      if (colMap.job_designation !== -1) newRow[colMap.job_designation] = jobDesignation;
      if (colMap.reporting_manager !== -1) newRow[colMap.reporting_manager] = reportingManager;
      if (colMap.project_manager !== -1) newRow[colMap.project_manager] = projectManager;
      if (colMap.default_shift !== -1) newRow[colMap.default_shift] = defaultShift;

      writeRowAtLastContent(userSheet, values, newRow);
      SpreadsheetApp.flush();
      invalidateUserProfileCache(empId, email);
      lock.releaseLock();
      lock = null;

      return {
        success: true,
        mode: 'create',
        message: 'Added new employee ' + empName + ' (' + empId + ') successfully.',
        emp_id: empId
      };
    }

    if (targetRowNum === -1) {
      return { success: false, message: 'Associate "' + (origEmpId || empId) + '" not found in User_Master.' };
    }

    var rowArr = values[targetRowNum - 1].slice();
    while (rowArr.length < headers.length) rowArr.push('');

    if (colMap.emp_id !== -1) rowArr[colMap.emp_id] = empId;
    if (colMap.email !== -1 && email) rowArr[colMap.email] = email;
    if (colMap.password !== -1 && password) rowArr[colMap.password] = password;
    if (colMap.emp_name !== -1) rowArr[colMap.emp_name] = empName;
    if (colMap.default_client !== -1) rowArr[colMap.default_client] = defaultClient;
    if (colMap.default_project !== -1) rowArr[colMap.default_project] = defaultProject;
    if (colMap.app_role !== -1) rowArr[colMap.app_role] = appRole;
    if (colMap.is_active !== -1) rowArr[colMap.is_active] = isActiveBool;
    if (colMap.team !== -1) rowArr[colMap.team] = team;
    if (colMap.work_mode !== -1) rowArr[colMap.work_mode] = workMode;
    if (colMap.job_designation !== -1) rowArr[colMap.job_designation] = jobDesignation;
    if (colMap.reporting_manager !== -1) rowArr[colMap.reporting_manager] = reportingManager;
    if (colMap.project_manager !== -1) rowArr[colMap.project_manager] = projectManager;
    if (colMap.default_shift !== -1) rowArr[colMap.default_shift] = defaultShift;

    userSheet.getRange(targetRowNum, 1, 1, rowArr.length).setValues([rowArr]);

    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var attSynced = 0;
    if (syncTodayAtt && (defaultClient || defaultProject || defaultShift)) {
      var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
      if (attSheet && attSheet.getLastRow() > 1) {
        var attData = attSheet.getDataRange().getValues();
        if (attData.length > 0 && attendanceHeadersNeedSync(attData[0])) {
          ensureAttendanceHeaders(attSheet);
          attData = attSheet.getDataRange().getValues();
        }
        var attHeaders = attData[0];
        var attMap = getAttendanceHeaderMap(attHeaders);
        if (attMap.emp_id !== -1 && attMap.date !== -1) {
          for (var ar = attData.length - 1; ar >= 1; ar--) {
            var aEmp = String(attData[ar][attMap.emp_id] || '').trim().toLowerCase();
            var cleanAEmp = aEmp.replace(/[^a-z0-9]/g, '');
            if (!(aEmp === empIdLower || (cleanNewEmp && cleanAEmp === cleanNewEmp) || (origEmpId && aEmp === origEmpId.toLowerCase()))) continue;
            var aDate = normalizeDateStr(attData[ar][attMap.date], timeZone);
            if (aDate === todayStr) {
              var syncRow = attData[ar].slice();
              if (attMap.emp_id !== -1) syncRow[attMap.emp_id] = empId;
              if (attMap.emp_name !== -1) syncRow[attMap.emp_name] = empName;
              if (attMap.active_client !== -1 && defaultClient) syncRow[attMap.active_client] = defaultClient;
              if (attMap.active_project !== -1 && defaultProject) syncRow[attMap.active_project] = defaultProject;
              if (attMap.shift_type !== -1 && defaultShift) syncRow[attMap.shift_type] = defaultShift;
              attSheet.getRange(ar + 1, 1, 1, syncRow.length).setValues([syncRow]);
              attSynced++;
            }
          }
        }
      }
    }

    SpreadsheetApp.flush();
    invalidateUserProfileCache(origEmpId || empId, existingEmail);
    invalidateUserProfileCache(empId, email);
    lock.releaseLock();
    lock = null;

    if (attSynced > 0 && typeof syncExternalDailySummaryRecords === 'function') {
      try { syncExternalDailySummaryRecords(todayStr, empId); } catch (syncErr) {}
    }

    return {
      success: true,
      mode: 'update',
      message: 'Updated ' + empName + ' (' + empId + ') profile & defaults successfully.' + (attSynced > 0 ? ' Synced today\'s attendance row.' : ''),
      emp_id: empId,
      att_synced: attSynced
    };
  } catch (err) {
    return { success: false, message: 'Failed to save employee: ' + err.toString() };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function removeAdminControlEmployee(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    payload = payload || {};
    var auth = isCallerAdminAuthorized(payload);
    if (!auth.ok) return { success: false, message: auth.message };

    var empId = String(payload.emp_id || '').trim();
    var action = String(payload.action || 'deactivate').trim().toLowerCase();
    if (!empId) return { success: false, message: 'Employee ID is required.' };

    if (auth.caller && String(auth.caller.emp_id || '').trim().toLowerCase() === empId.toLowerCase() && action !== 'reactivate') {
      return { success: false, message: 'You cannot deactivate or delete your own active Admin account.' };
    }

    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var userSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
    if (!userSheet || userSheet.getLastRow() <= 1) {
      return { success: false, message: 'User_Master has no employee rows.' };
    }

    var headers = ensureUserMasterColumns(userSheet);
    var colMap = getUserMasterColumnMap(headers);
    var values = userSheet.getDataRange().getValues();
    var targetLower = empId.toLowerCase();
    var cleanTarget = targetLower.replace(/[^a-z0-9]/g, '');

    var targetRowNum = -1;
    var resolvedName = empId;
    var resolvedEmail = '';

    for (var i = 1; i < values.length; i++) {
      var rEmp = colMap.emp_id !== -1 ? String(values[i][colMap.emp_id] || '').trim().toLowerCase() : '';
      var cleanREmp = rEmp.replace(/[^a-z0-9]/g, '');
      if (rEmp === targetLower || (cleanTarget && cleanREmp === cleanTarget)) {
        targetRowNum = i + 1;
        if (colMap.emp_name !== -1 && values[i][colMap.emp_name]) resolvedName = String(values[i][colMap.emp_name]).trim();
        if (colMap.email !== -1 && values[i][colMap.email]) resolvedEmail = String(values[i][colMap.email]).trim();
        break;
      }
    }

    if (targetRowNum === -1) {
      return { success: false, message: 'Associate "' + empId + '" not found in User_Master.' };
    }

    var msg = '';
    if (action === 'delete') {
      userSheet.deleteRow(targetRowNum);
      msg = 'Permanently removed ' + resolvedName + ' (' + empId + ') from User_Master.';
    } else if (action === 'reactivate') {
      userSheet.getRange(targetRowNum, colMap.is_active + 1).setValue(true);
      msg = 'Reactivated ' + resolvedName + ' (' + empId + '). Portal login access restored.';
    } else {
      userSheet.getRange(targetRowNum, colMap.is_active + 1).setValue(false);
      msg = 'Removed / Deactivated ' + resolvedName + ' (' + empId + '). Historical logs are preserved.';
    }

    SpreadsheetApp.flush();
    invalidateUserProfileCache(empId, resolvedEmail);
    lock.releaseLock();
    lock = null;

    return { success: true, message: msg, emp_id: empId, action: action };
  } catch (err) {
    return { success: false, message: 'Failed to update employee status: ' + err.toString() };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

/**
 * HELPER: Initialize Database Tab Structure & Ensure Break_Logs Exists
 */
function ensureSheetStructureAndSeedData() {
  var ss = getSpreadsheet();
  if (!ss) return;

  // 1. User_Master
  var uSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER) || ss.insertSheet(SHEET_NAMES.USER_MASTER);
  if (uSheet.getLastRow() === 0) {
    uSheet.appendRow([
      'emp_id', 'email', 'password', 'emp_name', 'default_client', 'default_project',
      'app_role', 'is_active', 'team', 'work_mode', 'job_designation', 'reporting_manager', 'project_manager'
    ]);
    uSheet.appendRow(['CC1778', 'arun.prakash@hurix.ai', 'Hurix@123', 'Arunprakash B', 'iMerit', 'Pravah', 'Admin', true, 'Annotation', 'Office', 'Associates', 'Dinesh Kumar Rajagopal', 'Dinesh Kumar Rajagopal']);
    uSheet.appendRow(['CC1770', 'logesh.govindarajan@hurix.ai', 'Hurix@123', 'Logesh G', 'iMerit', 'Pravah', 'User', true, 'Annotation', 'Office', 'Associates', 'Arunprakash B', 'Dinesh Kumar Rajagopal']);
    uSheet.appendRow(['CC1696', 'abdul.basith@hurix.ai', 'Hurix@123', 'Abdul Basith', 'iMerit', 'Pravah', 'User', true, 'Annotation', 'Office', 'Associates', 'Arunprakash B', 'Dinesh Kumar Rajagopal']);
    uSheet.appendRow(['C1232', 'suryakumar.munusamy@hurix.com', 'Hurix@123', 'Surya Kumar', 'Floor', 'Floor', 'Admin', true, 'Management', 'Office', 'TL', 'Dinesh Kumar Rajagopal', 'Dinesh Kumar Rajagopal']);
    uSheet.appendRow(['CC1823', 'saran.karthik@hurix.ai', 'Hurix@123', 'Saran Karthik F', 'iMerit', 'Pravah', 'User', true, 'Annotation', 'Office', 'Associates', 'Arunprakash B', 'Dinesh Kumar Rajagopal']);
  }

  // 2. Attendance_Shift_Logs
  var aSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE) || ss.insertSheet(SHEET_NAMES.ATTENDANCE);
  ensureAttendanceHeaders(aSheet);

  // 3. Project_Task_Logs
  var tSheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS) || ss.insertSheet(SHEET_NAMES.PROJECT_LOGS);
  ensureProjectLogsHeaders(tSheet);

  // 4. Client_Project_Master
  var cSheet = ss.getSheetByName(SHEET_NAMES.CLIENT_MASTER) || ss.insertSheet(SHEET_NAMES.CLIENT_MASTER);
  if (cSheet.getLastRow() === 0) {
    cSheet.appendRow(['client_name', 'project_name', 'activity_type', 'aht_minutes', 'is_billable', 'is_active', 'notes']);
  }

  // 5. Break_Logs
  var bSheet = ss.getSheetByName(SHEET_NAMES.BREAK_LOGS) || ss.insertSheet(SHEET_NAMES.BREAK_LOGS);
  if (bSheet.getLastRow() === 0) {
    bSheet.appendRow([
      'break_id', 'log_id', 'emp_id', 'emp_name', 'date',
      'break_start_time', 'break_end_time', 'duration_minutes', 'break_status', 'created_at'
    ]);
  }
}

/**
 * CROSS-SPREADSHEET LIVE REAL-TIME SYNC ENGINE
 * Syncs every employee's daily metrics to external sheet or master spreadsheet
 * Tab Name: Daily_Summary_Records
 */
function findSummaryColIndices(headers) {
  var res = { dateIdx: -1, empIdx: -1 };
  if (!headers) return res;
  for (var i = 0; i < headers.length; i++) {
    var clean = String(headers[i] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (clean === 'date' && res.dateIdx === -1) res.dateIdx = i;
    else if ((clean === 'empid' || clean === 'employeeid') && res.empIdx === -1) res.empIdx = i;
  }
  return res;
}

function syncExternalDailySummaryRecords(dateStr, empId, skipProjectLogSync) {
  if (!dateStr || !empId) return;

  try {
    var masterSs = getSpreadsheet();
    if (!masterSs) return;
    var timeZone = getScriptTimeZoneSafe(masterSs);
    var normalizedDate = normalizeDateStr(dateStr, timeZone);
    if (!normalizedDate) return;

    // 1. Fetch User Profile from User_Master (try emp_id first since empId is usually an ID)
    var user = getUserByEmpId(empId) || getUserByEmail(empId) || { emp_id: empId, emp_name: 'Employee', team: 'Annotation', work_mode: 'Office' };
    var targetEmpLower = String(user.emp_id || empId).trim().toLowerCase();
    var cleanTargetEmp = targetEmpLower.replace(/[^a-z0-9]/g, '');

    // 2. Fetch Shift Log for dateStr + empId from Attendance_Shift_Logs (priority: OPEN > CLOSED > LEAVE > WO > NOT_CLOCKED_IN)
    var attSheet = masterSs.getSheetByName(SHEET_NAMES.ATTENDANCE);
    var shiftLog = null;
    if (attSheet && attSheet.getLastRow() > 1) {
      var aData = attSheet.getDataRange().getValues();
      var aHeaders = aData[0];
      var aMap = getAttendanceHeaderMap(aHeaders);
      var eIdx = aMap.emp_id;
      var dIdx = aMap.date !== -1 ? aMap.date : 1;
      var bestPriority = -1;

      for (var i = aData.length - 1; i >= 1; i--) {
        var rEmp = eIdx !== -1 ? String(aData[i][eIdx]).trim().toLowerCase() : '';
        var cleanREmp = rEmp.replace(/[^a-z0-9]/g, '');
        if (!(rEmp === targetEmpLower || (cleanTargetEmp && cleanREmp === cleanTargetEmp))) continue;
        var rDate = normalizeDateStr(aData[i][dIdx], timeZone);
        if (rDate === normalizedDate) {
          var candObj = buildSanitizedRowObject(aHeaders, aData[i], timeZone);
          var cStat = String(candObj.shift_status || '').trim().toUpperCase();
          var cAtt = String(candObj.attendance_status || '').trim().toUpperCase();
          var prio = 10;
          if (cStat === 'OPEN' || cAtt === 'PRESENT') prio = 50;
          else if (cStat === 'CLOSED' || cStat === 'AUTO_CLOSED') prio = 40;
          else if (cStat === 'LEAVE_CLOSED' || ['PL', 'UL', 'HL', 'ABSENT'].indexOf(cAtt) !== -1) prio = 30;
          else if (cStat === 'WO' || cStat === 'HOLIDAY' || cAtt === 'WO' || cAtt === 'HOLIDAY') prio = 20;

          if (prio > bestPriority) {
            bestPriority = prio;
            shiftLog = candObj;
            if (prio === 50) break;
          }
        }
      }
    }

    // 3. Fetch Task Logs for dateStr + empId from Project_Task_Logs (ignoring empty/leave baseline rows)
    var tSheet = masterSs.getSheetByName(SHEET_NAMES.PROJECT_LOGS);
    var loggedTaskHrs = 0;
    if (tSheet && tSheet.getLastRow() > 1) {
      var tData = tSheet.getDataRange().getValues();
      if (tData.length > 0 && projectLogsHeadersNeedSync(tData[0])) {
        ensureProjectLogsHeaders(tSheet);
        tData = tSheet.getDataRange().getValues();
      }
      var tHeaders = tData[0];
      var tMap = getProjectLogsHeaderMap(tHeaders);
      var tDateCol = tMap.date;
      var teIdx = tMap.emp_id;
      var wsIdx = tMap.work_start_time;
      var createdIdx = tMap.created_at;
      var actHrsIdx = tMap.actual_worked_hours;

      for (var t = 1; t < tData.length; t++) {
        var rEmp = teIdx !== -1 ? String(tData[t][teIdx]).trim().toLowerCase() : '';
        var cleanREmpT = rEmp.replace(/[^a-z0-9]/g, '');
        if (!(rEmp === targetEmpLower || (cleanTargetEmp && cleanREmpT === cleanTargetEmp))) continue;
        var rawDateCol = tDateCol !== -1 ? tData[t][tDateCol] : '';
        var rawStart = (createdIdx !== -1 && tData[t][createdIdx]) ? tData[t][createdIdx] : (wsIdx !== -1 ? tData[t][wsIdx] : null);
        var tDate = normalizeDateStr(rawDateCol, timeZone) || normalizeDateStr(rawStart, timeZone);

        if (tDate === normalizedDate) {
          var tRowObj = buildSanitizedRowObject(tHeaders, tData[t], timeZone);
          if (isRealWorkLogEntry(tRowObj)) {
            loggedTaskHrs += actHrsIdx !== -1 ? (Number(tData[t][actHrsIdx]) || 0) : 0;
          }
        }
      }
    }

    // Keep Project_Task_Logs synchronized with attendance/leave status for (normalizedDate, emp_id)
    if (!skipProjectLogSync) {
      try {
        syncSingleEmpProjectTaskLogFromAttendance(normalizedDate, user.emp_id, user, shiftLog);
      } catch (syncPtErr) {
        Logger.log('Non-fatal Project_Task_Logs sync error: ' + syncPtErr.toString());
      }
    }

    // Prepare Metrics (using idempotent leave & applicable working hours helpers)
    var shiftStatus = shiftLog ? String(shiftLog.shift_status || 'NOT_CLOCKED_IN').toUpperCase() : 'NOT_CLOCKED_IN';
    var attStatus = shiftLog ? String(shiftLog.attendance_status || 'NOT_CLOCKED_IN').toUpperCase() : 'NOT_CLOCKED_IN';
    var rawNetWorked = shiftLog ? Number(shiftLog.total_shift_hours) || 0 : 0;
    var leaveMetaSync = resolveAttendanceLeaveHours(user, shiftLog, rawNetWorked);
    var isFullLeaveSync = leaveMetaSync.isFullDayLeave;

    var startTimeStr = (!isFullLeaveSync && shiftLog && hasValidPunchTime(shiftLog.shift_start_time)) ? String(shiftLog.shift_start_time) : '--:--';
    var endTimeStr = (!isFullLeaveSync && shiftLog && hasValidPunchTime(shiftLog.shift_end_time)) ? String(shiftLog.shift_end_time) : '--:--';
    var breakMins = (shiftLog && shiftLog.total_break_minutes !== '' && shiftLog.total_break_minutes !== undefined) ? Number(shiftLog.total_break_minutes) : 60;
    var netWorkedHrs = isFullLeaveSync ? 0 : rawNetWorked;
    var missingLeakageHrs = (leaveMetaSync.isScheduleOff || isFullLeaveSync) ? 0 : Math.max(0, Number((leaveMetaSync.applicableHours - netWorkedHrs - leaveMetaSync.leaveHours).toFixed(2)));
    var proofUrl = shiftLog ? (shiftLog.proof_url || '') : '';
    var teamName = user.team || (shiftLog ? shiftLog.team : '') || 'Annotation';
    var modeName = user.work_mode || (shiftLog ? shiftLog.work_mode : '') || 'Office';

    // 4. Open External Summary Spreadsheet or fallback to Master Spreadsheet
    var extSs = null;
    try {
      if (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID) {
        extSs = SpreadsheetApp.openById(EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID);
      }
    } catch (e) {
      Logger.log('Could not open external spreadsheet, falling back to master: ' + e.toString());
    }
    if (!extSs) {
      extSs = masterSs;
    }

    var tabName = (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.TAB_NAME) || 'Daily_Summary_Records';
    var extSheet = extSs.getSheetByName(tabName);
    if (!extSheet) {
      extSheet = extSs.insertSheet(tabName);
    }

    if (extSheet.getLastRow() === 0) {
      extSheet.getRange(1, 1, 1, 15).setValues([[
        'date', 'emp_id', 'emp_name', 'team', 'work_mode',
        'shift_status', 'attendance_status', 'shift_start_time', 'shift_end_time',
        'break_minutes', 'net_worked_hours', 'earned_hours', 'leakage_hours',
        'proof_url', 'last_synced_at'
      ]]);
    }

    var extData = extSheet.getDataRange().getValues();
    var extHeaders = extData[0];

    var sCols = findSummaryColIndices(extHeaders);
    var exDateIdx = sCols.dateIdx;
    var exEmpIdx = sCols.empIdx;
    var targetRowIndex = -1;

    // NORMALIZED DATE & EMP ID LOOKUP FOR 100% IN-PLACE UPDATES
    if (exDateIdx !== -1 && exEmpIdx !== -1) {
      for (var r = 1; r < extData.length; r++) {
        var cellEmpIdStr = String(extData[r][exEmpIdx]).trim().toLowerCase();
        var cleanCellEmpStr = cellEmpIdStr.replace(/[^a-z0-9]/g, '');
        if (!(cellEmpIdStr === targetEmpLower || (cleanTargetEmp && cleanCellEmpStr === cleanTargetEmp))) continue;
        var cellDateStr = normalizeDateStr(extData[r][exDateIdx], timeZone);
        if (cellDateStr === normalizedDate) {
          targetRowIndex = r + 1; // Update existing row in-place!
          break;
        }
      }
    }

    var rowPayload = [
      normalizedDate, user.emp_id, user.emp_name, teamName, modeName,
      shiftStatus, attStatus, startTimeStr, endTimeStr,
      breakMins, netWorkedHrs, Number(loggedTaskHrs.toFixed(2)), missingLeakageHrs,
      proofUrl, Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm:ss')
    ];

    if (targetRowIndex !== -1) {
      extSheet.getRange(targetRowIndex, 1, 1, rowPayload.length).setValues([rowPayload]);
    } else {
      writeRowAtLastContent(extSheet, extData, rowPayload);
    }
  } catch (err) {
    Logger.log('External Sync Error: ' + err.toString());
  }
}

/**
 * Synchronizes a single employee's daily row in Project_Task_Logs when Attendance_Shift_Logs changes.
 * - If Leave/WO/Holiday: marks attendance_status & calculated leave_hours in Project_Task_Logs.
 * - If Real Work entries exist: preserves entered details and updates only attendance_status & leave_hours (row 1).
 * - If No entries exist: ensures one clean row with detail columns kept empty.
 */
function syncSingleEmpProjectTaskLogFromAttendance(dateStr, empId, preloadedUser, preloadedShiftLog) {
  if (!dateStr || !empId) return;
  var lock = LockService.getScriptLock();
  var lockHeld = false;
  try {
    try { lock.waitLock(5000); lockHeld = true; } catch (le) { return; }

    var ss = getSpreadsheet();
    if (!ss) return;
    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
    var normalizedDate = normalizeDateStr(dateStr, timeZone);
    if (!normalizedDate) return;

    var user = preloadedUser || getUserByEmpId(empId) || getUserByEmail(empId);
    if (!user || !isUserRowActive(user)) return;
    var uRole = String(user.app_role || user.role || '').trim().toLowerCase();
    if (uRole === 'management admin' || uRole === 'management_admin' || uRole === 'management' || uRole === 'super admin' || uRole === 'superadmin' || uRole === 'executive' || uRole === 'mgmt admin') {
      return;
    }

    var targetEmpLower = String(user.emp_id || empId).trim().toLowerCase();
    var cleanTargetEmp = targetEmpLower.replace(/[^a-z0-9]/g, '');
    var targetEmailLower = String(user.email || '').trim().toLowerCase();

    var shiftLog = preloadedShiftLog;
    if (shiftLog === undefined) {
      var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE);
      shiftLog = null;
      if (attSheet && attSheet.getLastRow() > 1) {
        var aData = attSheet.getDataRange().getValues();
        var aHeaders = aData[0];
        var aMap = getAttendanceHeaderMap(aHeaders);
        var eIdx = aMap.emp_id;
        var dIdx = aMap.date !== -1 ? aMap.date : 1;
        var bestPrio = -1;
        for (var ai = aData.length - 1; ai >= 1; ai--) {
          var rEmp = eIdx !== -1 ? String(aData[ai][eIdx] || '').trim().toLowerCase() : '';
          var cleanREmp = rEmp.replace(/[^a-z0-9]/g, '');
          if (!(rEmp === targetEmpLower || (cleanTargetEmp && cleanREmp === cleanTargetEmp))) continue;
          var rDt = normalizeDateStr(aData[ai][dIdx], timeZone);
          if (rDt !== normalizedDate) continue;
          var cand = buildSanitizedRowObject(aHeaders, aData[ai], timeZone);
          var cSt = String(cand.shift_status || '').trim().toUpperCase();
          var cAtt = String(cand.attendance_status || '').trim().toUpperCase();
          var prio = 10;
          if (cSt === 'OPEN' || cAtt === 'PRESENT') prio = 50;
          else if (cSt === 'CLOSED' || cSt === 'AUTO_CLOSED') prio = 40;
          else if (isLeaveCodeFullDay(normalizeLeaveAttendanceCode(cAtt, cSt), cSt) || isLeaveCodePartialDay(normalizeLeaveAttendanceCode(cAtt, cSt))) prio = 30;
          else if (isScheduleOffCode(normalizeLeaveAttendanceCode(cAtt, cSt), cSt)) prio = 20;
          if (prio > bestPrio) { bestPrio = prio; shiftLog = cand; if (prio === 50) break; }
        }
      }
    }

    var rawNetWorked = shiftLog ? Number(shiftLog.total_shift_hours || shiftLog.net_shift_hours) || 0 : 0;
    var leaveMeta = resolveAttendanceLeaveHours(user, shiftLog, rawNetWorked);
    var attLabel = leaveMeta.isScheduleOff
      ? leaveMeta.leaveCode
      : (shiftLog ? String(shiftLog.attendance_status || shiftLog.shift_status || 'NOT_CLOCKED_IN') : 'NOT_CLOCKED_IN');
    var leaveHoursCell = (leaveMeta.isLeave && leaveMeta.leaveHours > 0) ? leaveMeta.leaveHours : '';
    var attLogId = (shiftLog && shiftLog.log_id) ? String(shiftLog.log_id) : '';

    var tSheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS) || ss.insertSheet(SHEET_NAMES.PROJECT_LOGS);
    var tData = tSheet.getDataRange().getValues();
    if (tData.length === 0 || projectLogsHeadersNeedSync(tData[0])) {
      ensureProjectLogsHeaders(tSheet);
      tData = tSheet.getDataRange().getValues();
    }
    var tHeaders = tData[0];
    var tMap = getProjectLogsHeaderMap(tHeaders);
    var teIdx = tMap.emp_id;
    var tEmailIdx = tMap.email;
    var tDateIdx = tMap.date;
    var wsIdx = tMap.work_start_time;
    var crIdx = tMap.created_at;

    var realRowIndices = [];
    var placeholderRowIndices = [];

    for (var ti = 1; ti < tData.length; ti++) {
      var rEmpT = teIdx !== -1 ? String(tData[ti][teIdx] || '').trim().toLowerCase() : '';
      var cleanREmpT = rEmpT.replace(/[^a-z0-9]/g, '');
      var rMailT = tEmailIdx !== -1 ? String(tData[ti][tEmailIdx] || '').trim().toLowerCase() : '';
      var empMatches = (rEmpT === targetEmpLower) || (cleanTargetEmp && cleanREmpT === cleanTargetEmp) || (targetEmailLower && rMailT === targetEmailLower);
      if (!empMatches) continue;

      var rawDt = (tDateIdx !== -1 && tData[ti][tDateIdx]) ? tData[ti][tDateIdx] : (crIdx !== -1 && tData[ti][crIdx] ? tData[ti][crIdx] : (wsIdx !== -1 ? tData[ti][wsIdx] : ''));
      var rDtT = normalizeDateStr(rawDt, timeZone);
      if (rDtT !== normalizedDate) continue;

      var tObj = buildSanitizedRowObject(tHeaders, tData[ti], timeZone);
      if (isRealWorkLogEntry(tObj)) {
        realRowIndices.push(ti);
      } else {
        placeholderRowIndices.push(ti);
      }
    }

    if (realRowIndices.length === 0 && placeholderRowIndices.length === 0) {
      var newRow = new Array(tHeaders.length);
      for (var ci = 0; ci < tHeaders.length; ci++) newRow[ci] = '';
      if (tMap.log_id !== -1) newRow[tMap.log_id] = attLogId;
      if (tMap.date !== -1) newRow[tMap.date] = normalizedDate;
      if (tMap.emp_id !== -1) newRow[tMap.emp_id] = user.emp_id;
      if (tMap.emp_name !== -1) newRow[tMap.emp_name] = user.emp_name || '';
      if (tMap.email !== -1) newRow[tMap.email] = user.email || '';
      if (tMap.attendance_status !== -1) newRow[tMap.attendance_status] = attLabel;
      if (tMap.leave_hours !== -1) newRow[tMap.leave_hours] = leaveHoursCell;
      if (tMap.user_remarks !== -1 && leaveMeta.isLeave) newRow[tMap.user_remarks] = 'Leave (' + attLabel + ')';
      writeRowAtLastContent(tSheet, tData, newRow);
      SpreadsheetApp.flush();
      return;
    }

    var updatedAny = false;
    if (realRowIndices.length > 0) {
      // Sync attendance_status & leave_hours (first real row only) in ONE batch row write when needed
      for (var ri = 0; ri < realRowIndices.length; ri++) {
        var idx = realRowIndices[ri];
        var targetLeave = (ri === 0) ? leaveHoursCell : '';
        var rRow = tData[idx].slice();
        var rowChanged = false;
        if (tMap.attendance_status !== -1 && rRow[tMap.attendance_status] !== attLabel) {
          rRow[tMap.attendance_status] = attLabel;
          rowChanged = true;
        }
        if (tMap.leave_hours !== -1 && String(rRow[tMap.leave_hours]) !== String(targetLeave)) {
          rRow[tMap.leave_hours] = targetLeave;
          rowChanged = true;
        }
        if (tMap.log_id !== -1 && attLogId && !rRow[tMap.log_id]) {
          rRow[tMap.log_id] = attLogId;
          rowChanged = true;
        }
        if (tMap.date !== -1 && !rRow[tMap.date]) {
          rRow[tMap.date] = normalizedDate;
          rowChanged = true;
        }
        if (tMap.emp_name !== -1 && !rRow[tMap.emp_name] && user.emp_name) {
          rRow[tMap.emp_name] = user.emp_name;
          rowChanged = true;
        }
        if (rowChanged) {
          tSheet.getRange(idx + 1, 1, 1, rRow.length).setValues([rRow]);
          updatedAny = true;
        }
      }
      // Remove any redundant empty placeholder rows now that real work rows exist
      for (var pDel = placeholderRowIndices.length - 1; pDel >= 0; pDel--) {
        tSheet.deleteRow(placeholderRowIndices[pDel] + 1);
        updatedAny = true;
      }
    } else {
      // Only placeholder row(s) exist -> keep index 0 updated cleanly, delete extras
      var pIdx = placeholderRowIndices[0];
      var pRow = tData[pIdx].slice();
      if (tMap.log_id !== -1) pRow[tMap.log_id] = attLogId;
      if (tMap.date !== -1) pRow[tMap.date] = normalizedDate;
      if (tMap.emp_name !== -1) pRow[tMap.emp_name] = user.emp_name || '';
      if (tMap.email !== -1) pRow[tMap.email] = user.email || '';
      if (tMap.attendance_status !== -1) pRow[tMap.attendance_status] = attLabel;
      if (tMap.leave_hours !== -1) pRow[tMap.leave_hours] = leaveHoursCell;
      if (tMap.user_remarks !== -1) pRow[tMap.user_remarks] = leaveMeta.isLeave ? ('Leave (' + attLabel + ')') : '';
      tSheet.getRange(pIdx + 1, 1, 1, pRow.length).setValues([pRow]);
      updatedAny = true;
      for (var pEx = placeholderRowIndices.length - 1; pEx >= 1; pEx--) {
        tSheet.deleteRow(placeholderRowIndices[pEx] + 1);
      }
    }

    if (updatedAny) SpreadsheetApp.flush();
  } catch (err) {
    Logger.log('syncSingleEmpProjectTaskLogFromAttendance Error: ' + err.toString());
  } finally {
    if (lockHeld) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

/**
 * AUTOMATIC DEDUPLICATION & CLEANING ROUTINE
 * Removes duplicate rows in Daily_Summary_Records, keeping 1 clean row per (date + emp_id)
 */
function deduplicateDailySummaryRecords() {
  try {
    var masterSs = getSpreadsheet();
    if (!masterSs) return { success: false, message: 'Spreadsheet unavailable.' };
    var extSs = null;
    try {
      if (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID) {
        extSs = SpreadsheetApp.openById(EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID);
      }
    } catch(e) {}
    if (!extSs) extSs = masterSs;

    var tabName = (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.TAB_NAME) || 'Daily_Summary_Records';
    var extSheet = extSs.getSheetByName(tabName);
    if (!extSheet) return { success: false, message: 'Tab not found.' };

    var extData = extSheet.getDataRange().getValues();
    if (extData.length <= 1) return { success: true, message: 'Sheet is empty or has headers only.' };

    var timeZone = getScriptTimeZoneSafe(extSs || masterSs);
    var extHeaders = extData[0];
    var dCols = findSummaryColIndices(extHeaders);
    var exDateIdx = dCols.dateIdx;
    var exEmpIdx = dCols.empIdx;
    if (exDateIdx === -1 || exEmpIdx === -1) return { success: false, message: 'Required headers missing.' };

    var seenKeys = {};
    var removedCount = 0;

    for (var r = 1; r < extData.length; r++) {
      var cellDateStr = normalizeDateStr(extData[r][exDateIdx], timeZone);
      var cellEmpIdStr = String(extData[r][exEmpIdx]).trim().toLowerCase();
      var key = cellDateStr + '_' + cellEmpIdStr;

      if (!cellDateStr || !cellEmpIdStr || cellEmpIdStr === 'emp_id') {
        continue; // Skip invalid or duplicate headers
      }

      if (seenKeys[key]) {
        seenKeys[key] = extData[r];
        removedCount++;
      } else {
        seenKeys[key] = extData[r];
      }
    }

    var cleanedData = [extHeaders];
    Object.keys(seenKeys).forEach(function(k) {
      cleanedData.push(seenKeys[k]);
    });

    extSheet.clearContents();
    extSheet.getRange(1, 1, cleanedData.length, extHeaders.length).setValues(cleanedData);

    return {
      success: true,
      message: 'Cleaned up duplicate rows. Total unique records remaining: ' + (cleanedData.length - 1) + '. Removed duplicates: ' + removedCount,
      uniqueCount: cleanedData.length - 1
    };
  } catch (err) {
    return { success: false, message: 'Deduplication error: ' + err.toString() };
  }
}

/**
 * MASTER SHEET EDIT TRIGGER (Incremental fast sync instead of full historical backfill)
 */
function onMasterSheetChange(e) {
  try {
    handleAutomaticMasterSheetChange(e);
  } catch (err) {
    Logger.log('Master sheet change sync error: ' + err.toString());
  }
}

function getUserByEmpId(empId) {
  if (!empId) return null;
  var targetLower = String(empId).trim().toLowerCase();
  var cleanTarget = targetLower.replace(/[^a-z0-9]/g, '');
  var cache = getScriptCacheSafe();
  var cacheKey = 'u_emp_' + (cleanTarget || targetLower);
  if (cache && cacheKey.length <= 200) {
    try {
      var cachedUserJson = cache.get(cacheKey);
      if (cachedUserJson) {
        var parsedUser = JSON.parse(cachedUserJson);
        if (parsedUser && parsedUser.emp_id) return parsedUser;
      }
    } catch (ce) {}
  }

  var ss = getSpreadsheet();
  if (!ss) return null;
  var timeZone = getScriptTimeZoneSafe(ss);

  // Fast O(N in-memory / cached) lookup against stripped active user directory
  var dirUsers = getActiveUsersDirectoryCached(ss, timeZone);
  for (var di = 0; di < dirUsers.length; di++) {
    var dEmp = String(dirUsers[di].emp_id || '').trim().toLowerCase();
    var dClean = dEmp.replace(/[^a-z0-9]/g, '');
    if (dEmp === targetLower || (cleanTarget && dClean === cleanTarget)) {
      if (cache && cacheKey.length <= 200) {
        try { cache.put(cacheKey, JSON.stringify(dirUsers[di]), 120); } catch (ce1) {}
      }
      return dirUsers[di];
    }
  }

  var sheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
  if (!sheet) return null;

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return null;

  var headers = data[0];
  var empIdx = -1;
  for (var h = 0; h < headers.length; h++) {
    var hn = String(headers[h] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
    if (hn === 'empid') { empIdx = h; break; }
  }
  if (empIdx === -1) {
    for (var h2 = 0; h2 < headers.length; h2++) {
      var hn2 = String(headers[h2] || '').trim().toLowerCase().replace(/[\s_-]/g, '');
      if (hn2 === 'employeeid' || hn2 === 'empcode' || hn2 === 'employeecode' || hn2 === 'empno' || hn2 === 'employeeno' || hn2 === 'staffid' || hn2 === 'userid' || hn2 === 'eid' || hn2 === 'id') {
        empIdx = h2;
        break;
      }
    }
  }
  if (empIdx === -1) return null;

  var keyMeta = buildHeaderKeyMeta(headers);
  var fallbackMatch = null;
  for (var i = 1; i < data.length; i++) {
    var cellVal = String(data[i][empIdx] || '').trim().toLowerCase();
    var cleanCell = cellVal.replace(/[^a-z0-9]/g, '');
    if (cellVal === targetLower || (cleanTarget && cleanCell === cleanTarget)) {
      var candidate = stripSensitiveUserFields(buildSanitizedRowObjectWithMeta(keyMeta, data[i], timeZone));
      if (isUserRowActive(candidate)) {
        if (cache && cacheKey.length <= 200) {
          try { cache.put(cacheKey, JSON.stringify(candidate), 120); } catch (ce2) {}
        }
        return candidate;
      }
      if (!fallbackMatch) fallbackMatch = candidate;
    }
  }
  return fallbackMatch;
}

/**
 * ONE-CLICK HISTORICAL & PRESENT BACKFILL ENGINE (Batch In-Memory Read/Write for Quota Safety)
 * Populates all past date records into external sheet Daily_Summary_Records in one batch operation.
 */
function backfillAllHistoricalDailySummaryRecords() {
  try {
    var masterSs = getSpreadsheet();
    if (!masterSs) return { success: false, message: 'Spreadsheet unavailable.' };
    var timeZone = getScriptTimeZoneSafe(masterSs);
    var uSheet = masterSs.getSheetByName(SHEET_NAMES.USER_MASTER);
    if (!uSheet) return { success: false, message: 'User_Master not found.' };

    var uData = uSheet.getDataRange().getValues();
    if (uData.length <= 1) return { success: false, message: 'User_Master is empty.' };

    var uHeaders = uData[0];
    var users = [];
    for (var i = 1; i < uData.length; i++) {
      var uObj = buildSanitizedRowObject(uHeaders, uData[i], timeZone);
      var eId = String(uObj.emp_id || '').trim();
      if (eId) users.push(uObj);
    }

    var dateMap = {};
    var attByDateEmp = {};
    var aSheet = masterSs.getSheetByName(SHEET_NAMES.ATTENDANCE);
    if (aSheet && aSheet.getLastRow() > 1) {
      var aData = aSheet.getDataRange().getValues();
      var aHeaders = aData[0];
      var aMap = getAttendanceHeaderMap(aHeaders);
      var dIdx = aMap.date !== -1 ? aMap.date : 1;
      var eIdx = aMap.emp_id;
      for (var a = 1; a < aData.length; a++) {
        var rDate = normalizeDateStr(aData[a][dIdx], timeZone);
        if (rDate && rDate.length === 10 && rDate.indexOf('-') !== -1) {
          dateMap[rDate] = true;
          var rEmp = eIdx !== -1 ? String(aData[a][eIdx]).trim().toLowerCase().replace(/[^a-z0-9]/g, '') : '';
          if (rEmp) {
            attByDateEmp[rDate + '_' + rEmp] = buildSanitizedRowObject(aHeaders, aData[a], timeZone);
          }
        }
      }
    }

    var taskHrsByDateEmp = {};
    var tSheet = masterSs.getSheetByName(SHEET_NAMES.PROJECT_LOGS);
    if (tSheet && tSheet.getLastRow() > 1) {
      ensureProjectLogsHeaders(tSheet);
      var tData = tSheet.getDataRange().getValues();
      var tHeaders = tData[0];
      var tMap = getProjectLogsHeaderMap(tHeaders);
      var tDateCol = tMap.date;
      var wsIdx = tMap.created_at !== -1 ? tMap.created_at : tMap.work_start_time;
      var teIdx = tMap.emp_id;
      var actHrsIdx = tMap.actual_worked_hours;
      for (var t = 1; t < tData.length; t++) {
        var rawDateCol = tDateCol !== -1 ? tData[t][tDateCol] : '';
        var rawStart = wsIdx !== -1 ? tData[t][wsIdx] : '';
        var tDate = normalizeDateStr(rawDateCol, timeZone) || normalizeDateStr(rawStart, timeZone);
        if (tDate && tDate.length === 10 && tDate.indexOf('-') !== -1) {
          dateMap[tDate] = true;
          var rEmpT = teIdx !== -1 ? String(tData[t][teIdx]).trim().toLowerCase().replace(/[^a-z0-9]/g, '') : '';
          var tRowObj = buildSanitizedRowObject(tHeaders, tData[t], timeZone);
          if (rEmpT && isRealWorkLogEntry(tRowObj)) {
            var k = tDate + '_' + rEmpT;
            taskHrsByDateEmp[k] = (taskHrsByDateEmp[k] || 0) + (actHrsIdx !== -1 ? (Number(tData[t][actHrsIdx]) || 0) : 0);
          }
        }
      }
    }

    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    dateMap[todayStr] = true;

    var sortedDates = Object.keys(dateMap).sort();
    var summaryHeaders = [
      'date', 'emp_id', 'emp_name', 'team', 'work_mode',
      'shift_status', 'attendance_status', 'shift_start_time', 'shift_end_time',
      'break_minutes', 'net_worked_hours', 'earned_hours', 'leakage_hours',
      'proof_url', 'last_synced_at'
    ];
    var nowStamp = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm:ss');
    var outputRows = [summaryHeaders];

    sortedDates.forEach(function(dStr) {
      users.forEach(function(user) {
        var eId = String(user.emp_id || '').trim();
        var cleanEId = eId.toLowerCase().replace(/[^a-z0-9]/g, '');
        var key = dStr + '_' + cleanEId;
        var shiftLog = attByDateEmp[key] || null;
        var loggedTaskHrs = taskHrsByDateEmp[key] || 0;

        var shiftStatus = shiftLog ? String(shiftLog.shift_status || 'NOT_CLOCKED_IN').toUpperCase() : 'NOT_CLOCKED_IN';
        var attStatus = shiftLog ? String(shiftLog.attendance_status || 'NOT_CLOCKED_IN').toUpperCase() : 'NOT_CLOCKED_IN';
        var rawNetWorked = shiftLog ? Number(shiftLog.total_shift_hours) || 0 : 0;
        var leaveMeta = resolveAttendanceLeaveHours(user, shiftLog, rawNetWorked);
        var isFullLeaveSync = leaveMeta.isFullDayLeave;

        var startTimeStr = (!isFullLeaveSync && shiftLog && hasValidPunchTime(shiftLog.shift_start_time)) ? String(shiftLog.shift_start_time) : '--:--';
        var endTimeStr = (!isFullLeaveSync && shiftLog && hasValidPunchTime(shiftLog.shift_end_time)) ? String(shiftLog.shift_end_time) : '--:--';
        var netWorkedHrs = isFullLeaveSync ? 0 : rawNetWorked;
        var leakageHrs = (leaveMeta.isScheduleOff || isFullLeaveSync) ? 0 : Math.max(0, Number((leaveMeta.applicableHours - netWorkedHrs - leaveMeta.leaveHours).toFixed(2)));

        outputRows.push([
          dStr, eId, user.emp_name || '', user.team || 'Annotation', user.work_mode || 'Office',
          shiftStatus, attStatus, startTimeStr, endTimeStr,
          60, netWorkedHrs, Number(loggedTaskHrs.toFixed(2)), leakageHrs,
          shiftLog ? (shiftLog.proof_url || '') : '', nowStamp
        ]);
      });
    });

    var extSs = null;
    try {
      if (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID) {
        extSs = SpreadsheetApp.openById(EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID);
      }
    } catch (e) {}
    if (!extSs) extSs = masterSs;

    var tabName = (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.TAB_NAME) || 'Daily_Summary_Records';
    var extSheet = extSs.getSheetByName(tabName) || extSs.insertSheet(tabName);

    // Preserve existing historical records rather than wiping with clearContents()
    if (extSheet.getLastRow() === 0) {
      extSheet.getRange(1, 1, outputRows.length, summaryHeaders.length).setValues(outputRows);
    } else {
      var existingVals = extSheet.getDataRange().getValues();
      var existingHeaders = existingVals[0];
      var bfCols = findSummaryColIndices(existingHeaders);
      var exDateIdx = bfCols.dateIdx;
      var exEmpIdx = bfCols.empIdx;
      var existingRowByKey = {};
      if (exDateIdx !== -1 && exEmpIdx !== -1) {
        for (var er = 1; er < existingVals.length; er++) {
          var exD = normalizeDateStr(existingVals[er][exDateIdx], timeZone);
          var exE = String(existingVals[er][exEmpIdx] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
          if (exD && exE && existingRowByKey[exD + '_' + exE] === undefined) {
            existingRowByKey[exD + '_' + exE] = er;
          }
        }
      }
      var appendRows = [];
      for (var o = 1; o < outputRows.length; o++) {
        var rOut = outputRows[o];
        var ok = normalizeDateStr(rOut[0], timeZone) + '_' + String(rOut[1] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
        if (existingRowByKey[ok] !== undefined) {
          existingVals[existingRowByKey[ok]] = rOut;
        } else {
          appendRows.push(rOut);
        }
      }
      if (existingVals.length > 1) {
        extSheet.getRange(1, 1, existingVals.length, existingHeaders.length).setValues(existingVals);
      }
      if (appendRows.length > 0) {
        extSheet.getRange(extSheet.getLastRow() + 1, 1, appendRows.length, summaryHeaders.length).setValues(appendRows);
      }
    }
    SpreadsheetApp.flush();

    var syncedCount = outputRows.length - 1;
    return {
      success: true,
      message: 'Successfully merged ' + syncedCount + ' historical & present records across ' + sortedDates.length + ' dates into Daily_Summary_Records!',
      datesProcessed: sortedDates,
      syncedRecordsCount: syncedCount
    };
  } catch (err) {
    return { success: false, message: 'Backfill Error: ' + err.toString() };
  }
}

/**
 * BATCH NON-DESTRUCTIVE DAILY_SUMMARY_RECORDS SYNC FOR A SINGLE TARGET DATE
 * Updates matching (targetDate, emp_id) rows in-place and appends missing ones.
 * Never deletes or overwrites other historical dates.
 */
function syncDailySummaryRecordsBatchForDate(targetDateStr, preloadedRecords) {
  try {
    var masterSs = getSpreadsheet();
    if (!masterSs) return { updated: 0, inserted: 0 };
    var timeZone = masterSs.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
    var normalizedDate = normalizeDateStr(targetDateStr, timeZone);
    if (!normalizedDate) return { updated: 0, inserted: 0 };

    var records = preloadedRecords;
    if (!Array.isArray(records)) {
      var dash = getAdminDashboardData({ period: 'day', date: normalizedDate, client: 'ALL', project: 'ALL', team: 'ALL', shift: 'ALL' });
      records = (dash && dash.success && Array.isArray(dash.employeeStatusList)) ? dash.employeeStatusList : [];
    }
    if (records.length === 0) return { updated: 0, inserted: 0 };

    var extSs = null;
    try {
      if (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID) {
        extSs = SpreadsheetApp.openById(EXTERNAL_SUMMARY_CONFIG.SPREADSHEET_ID);
      }
    } catch (e) {}
    if (!extSs) extSs = masterSs;

    var tabName = (EXTERNAL_SUMMARY_CONFIG && EXTERNAL_SUMMARY_CONFIG.TAB_NAME) || 'Daily_Summary_Records';
    var extSheet = extSs.getSheetByName(tabName) || extSs.insertSheet(tabName);
    var defaultHeaders = [
      'date', 'emp_id', 'emp_name', 'team', 'work_mode',
      'shift_status', 'attendance_status', 'shift_start_time', 'shift_end_time',
      'break_minutes', 'net_worked_hours', 'earned_hours', 'leakage_hours',
      'proof_url', 'last_synced_at'
    ];
    if (extSheet.getLastRow() === 0) {
      extSheet.getRange(1, 1, 1, defaultHeaders.length).setValues([defaultHeaders]);
    }

    var extData = extSheet.getDataRange().getValues();
    var extHeaders = extData[0];
    var bCols = findSummaryColIndices(extHeaders);
    var exDateIdx = bCols.dateIdx;
    var exEmpIdx = bCols.empIdx;
    if (exDateIdx === -1 || exEmpIdx === -1) return { updated: 0, inserted: 0 };

    var rowIndexByEmpKey = {};
    for (var r = 1; r < extData.length; r++) {
      var rDate = normalizeDateStr(extData[r][exDateIdx], timeZone);
      if (rDate === normalizedDate) {
        var rEmp = String(extData[r][exEmpIdx] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
        if (rEmp && rowIndexByEmpKey[rEmp] === undefined) {
          rowIndexByEmpKey[rEmp] = r;
        }
      }
    }

    var nowStamp = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm:ss');
    var updated = 0;
    var rowsToAppend = [];

    records.forEach(function(rec) {
      var eId = String(rec.emp_id || '').trim();
      var cleanEmp = eId.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (!cleanEmp) return;

      var rowArr = [
        normalizedDate,
        eId,
        rec.emp_name || '',
        rec.team || 'Annotation',
        rec.work_mode || 'Office',
        String(rec.shift_status || 'NOT_CLOCKED_IN').toUpperCase(),
        String(rec.attendance_status || rec.shift_status || 'NOT_CLOCKED_IN'),
        hasValidPunchTime(rec.shift_start_time) ? String(rec.shift_start_time) : '--:--',
        hasValidPunchTime(rec.shift_end_time) ? String(rec.shift_end_time) : '--:--',
        60,
        Number(rec.net_shift_hours || 0),
        Number(rec.total_task_hours || 0),
        Number(rec.missing_hours || 0),
        '',
        nowStamp
      ];

      if (rowIndexByEmpKey[cleanEmp] !== undefined) {
        var rowIdx = rowIndexByEmpKey[cleanEmp];
        if (extData[rowIdx][13]) rowArr[13] = extData[rowIdx][13];
        extData[rowIdx] = rowArr;
        updated++;
      } else {
        rowsToAppend.push(rowArr);
      }
    });

    if (updated > 0) {
      extSheet.getRange(1, 1, extData.length, extHeaders.length).setValues(extData);
    }
    if (rowsToAppend.length > 0) {
      extSheet.getRange(extSheet.getLastRow() + 1, 1, rowsToAppend.length, defaultHeaders.length).setValues(rowsToAppend);
    }
    if (updated > 0 || rowsToAppend.length > 0) {
      SpreadsheetApp.flush();
    }
    return { updated: updated, inserted: rowsToAppend.length };
  } catch (err) {
    Logger.log('syncDailySummaryRecordsBatchForDate Error: ' + err.toString());
    return { updated: 0, inserted: 0, error: err.toString() };
  }
}

/**
 * IDEMPOTENT DAILY EMPLOYEE MASTER SYNC, ATTENDANCE, LEAVE HOURS & TIMESHEET MONITOR
 * - Safe to run manually or via daily scheduled trigger (never creates duplicate rows).
 * - Accounts for every active employee from pasted User_Master.
 * - Preserves all historical attendance and timesheet records.
 * - Automatically calculates missing leave_hours idempotently using employee applicable working hours.
 */
function runDailyAttendanceAndTimesheetMonitor(targetDateInput) {
  var startedMs = new Date().getTime();
  var lock = LockService.getScriptLock();
  var lockAcquired = false;
  var execErrors = [];

  try {
    try {
      lock.waitLock(20000);
      lockAcquired = true;
    } catch (le) {
      return { success: false, message: 'Server busy during daily monitor sync: ' + le.toString() };
    }

    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet context unavailable.' };
    var timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    var targetDate = targetDateInput ? normalizeDateStr(targetDateInput, timeZone) : todayStr;
    if (!targetDate) targetDate = todayStr;

    var uSheet = ss.getSheetByName(SHEET_NAMES.USER_MASTER);
    if (!uSheet || uSheet.getLastRow() <= 1) {
      return { success: false, message: 'User_Master sheet is empty or missing.' };
    }
    var uData = uSheet.getDataRange().getValues();
    var uHeaders = uData[0];
    var activeUsers = [];
    var activeIndexByKey = {};

    for (var ui = 1; ui < uData.length; ui++) {
      var uObj = buildSanitizedRowObject(uHeaders, uData[ui], timeZone);
      var rawEmp = String(uObj.emp_id || '').trim();
      if (!rawEmp || !isUserRowActive(uObj)) continue;
      var uRole = String(uObj.app_role || uObj.role || '').trim().toLowerCase();
      if (uRole === 'management admin' || uRole === 'management_admin' || uRole === 'management' || uRole === 'super admin' || uRole === 'superadmin' || uRole === 'executive' || uRole === 'mgmt admin') {
        continue;
      }
      var cleanKey = rawEmp.toLowerCase().replace(/[^a-z0-9]/g, '') || rawEmp.toLowerCase();
      if (activeIndexByKey[cleanKey] !== undefined) {
        activeUsers[activeIndexByKey[cleanKey]] = uObj;
      } else {
        activeIndexByKey[cleanKey] = activeUsers.length;
        activeUsers.push(uObj);
      }
    }

    var attSheet = ss.getSheetByName(SHEET_NAMES.ATTENDANCE) || ss.insertSheet(SHEET_NAMES.ATTENDANCE);
    var aHeaders = ensureAttendanceHeaders(attSheet);
    var aData = attSheet.getLastRow() > 0 ? attSheet.getDataRange().getValues() : [aHeaders];
    if (aData.length === 0) aData = [aHeaders];
    aHeaders = aData[0];
    var aMap = getAttendanceHeaderMap(aHeaders);
    var aDateIdx = aMap.date !== -1 ? aMap.date : 1;
    var aEmpIdx = aMap.emp_id;
    var aEmailIdx = aMap.email;

    var attRowsByCleanEmp = {};
    for (var ai = 1; ai < aData.length; ai++) {
      var rDate = normalizeDateStr(aData[ai][aDateIdx], timeZone);
      if (rDate !== targetDate) continue;
      var aEmpStr = aEmpIdx !== -1 ? String(aData[ai][aEmpIdx] || '').trim().toLowerCase() : '';
      var cleanAEmp = aEmpStr.replace(/[^a-z0-9]/g, '') || aEmpStr;
      var aEmailStr = aEmailIdx !== -1 ? String(aData[ai][aEmailIdx] || '').trim().toLowerCase() : '';
      var keys = [cleanAEmp, aEmailStr];
      for (var ki = 0; ki < keys.length; ki++) {
        if (keys[ki]) {
          if (!attRowsByCleanEmp[keys[ki]]) attRowsByCleanEmp[keys[ki]] = [];
          attRowsByCleanEmp[keys[ki]].push({ sheetRowIndex: ai, row: aData[ai] });
        }
      }
    }

    var tSheet = ss.getSheetByName(SHEET_NAMES.PROJECT_LOGS) || ss.insertSheet(SHEET_NAMES.PROJECT_LOGS);
    var tHeaders = ensureProjectLogsHeaders(tSheet);
    var tData = tSheet.getLastRow() > 0 ? tSheet.getDataRange().getValues() : [tHeaders];
    if (tData.length === 0) tData = [tHeaders];
    tHeaders = tData[0];
    var tMap = getProjectLogsHeaderMap(tHeaders);
    var tDateColIdx = tMap.date;
    var wsIdx = tMap.work_start_time !== -1 ? tMap.work_start_time : tMap.created_at;
    var createdIdx = tMap.created_at;
    var teIdx = tMap.emp_id;
    var tEmailIdx = tMap.email;

    var projEntriesByCleanEmp = {};
    for (var ti = 1; ti < tData.length; ti++) {
      var rawDateColT = tDateColIdx !== -1 ? tData[ti][tDateColIdx] : '';
      var rawDt = (createdIdx !== -1 && tData[ti][createdIdx]) ? tData[ti][createdIdx] : (wsIdx !== -1 ? tData[ti][wsIdx] : null);
      var tDate = normalizeDateStr(rawDateColT, timeZone) || normalizeDateStr(rawDt, timeZone);
      if (tDate !== targetDate) continue;

      var tObj = buildSanitizedRowObject(tHeaders, tData[ti], timeZone);
      var isReal = isRealWorkLogEntry(tObj);
      if (isReal) {
        tObj.activity_type = normalizeActivityType(tObj.activity_type);
        tObj.actual_worked_hours = Number(tObj.actual_worked_hours) || Number(tObj.hours_worked) || 0;
      }
      var entryMeta = { sheetRowIndex: ti, obj: tObj, isReal: isReal };

      var tEmp = teIdx !== -1 ? String(tData[ti][teIdx] || '').trim().toLowerCase() : String(tObj.emp_id || '').trim().toLowerCase();
      var cleanTEmp = tEmp.replace(/[^a-z0-9]/g, '') || tEmp;
      var tEm = tEmailIdx !== -1 ? String(tData[ti][tEmailIdx] || '').trim().toLowerCase() : '';
      if (cleanTEmp) {
        if (!projEntriesByCleanEmp[cleanTEmp]) projEntriesByCleanEmp[cleanTEmp] = [];
        projEntriesByCleanEmp[cleanTEmp].push(entryMeta);
      }
      if (tEm && tEm !== cleanTEmp) {
        if (!projEntriesByCleanEmp[tEm]) projEntriesByCleanEmp[tEm] = [];
        projEntriesByCleanEmp[tEm].push(entryMeta);
      }
    }

    var createdMonitoringRows = 0;
    var updatedLeaveRows = 0;
    var createdTimesheetRows = 0;
    var updatedTimesheetRows = 0;
    var modifiedAttSheet = false;
    var modifiedProjSheet = false;
    var rowsToAppend = [];
    var tRowsToAppend = [];
    var tRowsToDelete = [];
    var stats = {
      activeEmployees: activeUsers.length,
      clockedIn: 0,
      clockedInOpen: 0,
      completed: 0,
      notClockedIn: 0,
      onLeave: 0,
      woHoliday: 0,
      totalLeaveHours: 0,
      timesheetSubmitted: 0,
      timesheetIncomplete: 0,
      timesheetNotSubmitted: 0,
      timesheetExempt: 0
    };

    var dateCompact = targetDate.replace(/-/g, '');
    var monitorRecords = [];

    for (var uIdx = 0; uIdx < activeUsers.length; uIdx++) {
      var u = activeUsers[uIdx];
      var empId = String(u.emp_id || '').trim();
      var empClean = empId.toLowerCase().replace(/[^a-z0-9]/g, '') || empId.toLowerCase();
      var empEmailLower = String(u.email || '').trim().toLowerCase();
      var shiftType = normalizeShiftType(u.default_shift || 'General');

      var matches = attRowsByCleanEmp[empClean] || (empEmailLower ? attRowsByCleanEmp[empEmailLower] : null) || [];
      var tsMatches = projEntriesByCleanEmp[empClean] || (empEmailLower ? projEntriesByCleanEmp[empEmailLower] : null) || [];
      var empTasks = [];
      var realMatches = [];
      var placeholderMatches = [];
      for (var tmi = 0; tmi < tsMatches.length; tmi++) {
        if (tsMatches[tmi].isReal) {
          realMatches.push(tsMatches[tmi]);
          empTasks.push(tsMatches[tmi].obj);
        } else {
          placeholderMatches.push(tsMatches[tmi]);
        }
      }

      var chosenAttObj = null;
      var chosenRawEntry = null;
      var chosenLogId = '';
      if (matches.length === 0) {
        var newRow = new Array(aHeaders.length);
        for (var c = 0; c < aHeaders.length; c++) newRow[c] = '';
        var cleanAlnum = empId.replace(/[^a-zA-Z0-9]/g, '');
        chosenLogId = 'ATT-' + dateCompact + '-' + cleanAlnum + '-MON';
        if (aMap.log_id !== -1) newRow[aMap.log_id] = chosenLogId;
        if (aMap.date !== -1) newRow[aMap.date] = targetDate;
        if (aMap.emp_id !== -1) newRow[aMap.emp_id] = empId;
        if (aMap.emp_name !== -1) newRow[aMap.emp_name] = u.emp_name || '';
        if (aMap.email !== -1) newRow[aMap.email] = u.email || '';
        if (aMap.attendance_status !== -1) newRow[aMap.attendance_status] = 'NOT_CLOCKED_IN';
        if (aMap.permission_hours !== -1) newRow[aMap.permission_hours] = 0;
        if (aMap.leave_hours !== -1) newRow[aMap.leave_hours] = 0;
        if (aMap.total_shift_hours !== -1) newRow[aMap.total_shift_hours] = 0;
        if (aMap.shrinkage_hours !== -1) newRow[aMap.shrinkage_hours] = 0;
        if (aMap.shift_status !== -1) newRow[aMap.shift_status] = 'NOT_CLOCKED_IN';
        if (aMap.total_break_minutes !== -1) newRow[aMap.total_break_minutes] = 60;
        if (aMap.shift_type !== -1) newRow[aMap.shift_type] = shiftType;
        if (aMap.created_at !== -1) newRow[aMap.created_at] = new Date();
        if (aMap.active_client !== -1) newRow[aMap.active_client] = u.default_client || '';
        if (aMap.active_project !== -1) newRow[aMap.active_project] = u.default_project || '';
        if (aMap.user_remarks !== -1) newRow[aMap.user_remarks] = 'Daily Monitor: Awaiting Clock-In';

        rowsToAppend.push(newRow);
        createdMonitoringRows++;
        chosenAttObj = {
          log_id: chosenLogId,
          shift_type: shiftType,
          shift_status: 'NOT_CLOCKED_IN',
          attendance_status: 'NOT_CLOCKED_IN',
          shift_start_time: '',
          shift_end_time: '',
          total_shift_hours: 0,
          leave_hours: 0,
          permission_hours: 0
        };
      } else {
        var bestScore = -1;
        for (var m = 0; m < matches.length; m++) {
          var cand = buildSanitizedRowObject(aHeaders, matches[m].row, timeZone);
          var cSt = String(cand.shift_status || '').trim().toUpperCase();
          var cAtt = String(cand.attendance_status || '').trim().toUpperCase();
          var cStart = aMap.shift_start_time !== -1 ? serializeSheetCell(matches[m].row[aMap.shift_start_time], timeZone, true) : '';
          var cEnd = aMap.shift_end_time !== -1 ? serializeSheetCell(matches[m].row[aMap.shift_end_time], timeZone, true) : '';
          cand.shift_start_time = cStart;
          cand.shift_end_time = cEnd;
          var score = 10;
          if (cSt === 'OPEN' || (cAtt === 'PRESENT' && !hasValidPunchTime(cEnd))) score = 50;
          else if (cSt === 'CLOSED' || cSt === 'AUTO_CLOSED') score = 40;
          else if (isLeaveCodeFullDay(normalizeLeaveAttendanceCode(cAtt, cSt), cSt) || isLeaveCodePartialDay(normalizeLeaveAttendanceCode(cAtt, cSt))) score = 30;
          else if (isScheduleOffCode(normalizeLeaveAttendanceCode(cAtt, cSt), cSt)) score = 20;
          if (score > bestScore) {
            bestScore = score;
            chosenAttObj = cand;
            chosenRawEntry = matches[m];
          }
        }
        chosenLogId = chosenAttObj && chosenAttObj.log_id ? String(chosenAttObj.log_id) : '';
      }

      var workedHrs = Number(chosenAttObj.total_shift_hours) || 0;
      if (workedHrs <= 0 && hasValidPunchTime(chosenAttObj.shift_start_time) && hasValidPunchTime(chosenAttObj.shift_end_time)) {
        try {
          var pStart = parseTimeStringToDate(chosenAttObj.shift_start_time, targetDate, timeZone);
          var pEnd = parseTimeStringToDate(chosenAttObj.shift_end_time, targetDate, timeZone);
          if (pStart && pEnd) {
            if (pEnd < pStart) pEnd.setDate(pEnd.getDate() + 1);
            var pGross = (pEnd.getTime() - pStart.getTime()) / (1000 * 60 * 60);
            var preCode = normalizeLeaveAttendanceCode(chosenAttObj.attendance_status, chosenAttObj.shift_status);
            var isPartial = isLeaveCodePartialDay(preCode);
            workedHrs = Math.max(0, Number((pGross - ((isPartial && pGross <= 5.5) ? 0.0 : 1.0)).toFixed(2)));
          }
        } catch (te) {}
      }

      var leaveEval = resolveAttendanceLeaveHours(u, chosenAttObj, workedHrs);
      if (chosenRawEntry && leaveEval.shouldUpdateSheet && aMap.leave_hours !== -1) {
        aData[chosenRawEntry.sheetRowIndex][aMap.leave_hours] = leaveEval.leaveHours;
        if (aMap.shrinkage_hours !== -1 && (Number(aData[chosenRawEntry.sheetRowIndex][aMap.shrinkage_hours]) || 0) <= 0) {
          aData[chosenRawEntry.sheetRowIndex][aMap.shrinkage_hours] = leaveEval.leaveHours;
        }
        modifiedAttSheet = true;
        updatedLeaveRows++;
      }

      // Sync Project_Task_Logs in batch:
      // - Leave: mark attendance_status & leave_hours in Project_Task_Logs (never double-counted across rows)
      // - Entered work rows: preserve all details, update attendance_status & leave_hours cleanly
      // - No entries: maintain one row with detail columns completely empty ('')
      var attLabelTs = leaveEval.isScheduleOff
        ? leaveEval.leaveCode
        : String(chosenAttObj.attendance_status || chosenAttObj.shift_status || 'NOT_CLOCKED_IN');
      var leaveCellTs = (leaveEval.isLeave && leaveEval.leaveHours > 0) ? leaveEval.leaveHours : '';

      if (realMatches.length === 0 && placeholderMatches.length === 0) {
        var tsRow = new Array(tHeaders.length);
        for (var tc = 0; tc < tHeaders.length; tc++) tsRow[tc] = '';
        if (tMap.log_id !== -1) tsRow[tMap.log_id] = chosenLogId;
        if (tMap.date !== -1) tsRow[tMap.date] = targetDate;
        if (tMap.emp_id !== -1) tsRow[tMap.emp_id] = empId;
        if (tMap.emp_name !== -1) tsRow[tMap.emp_name] = u.emp_name || '';
        if (tMap.email !== -1) tsRow[tMap.email] = u.email || '';
        if (tMap.attendance_status !== -1) tsRow[tMap.attendance_status] = attLabelTs;
        if (tMap.leave_hours !== -1) tsRow[tMap.leave_hours] = leaveCellTs;
        if (tMap.user_remarks !== -1 && leaveEval.isLeave) tsRow[tMap.user_remarks] = 'Leave (' + attLabelTs + ')';
        tRowsToAppend.push(tsRow);
        createdTimesheetRows++;
      } else if (realMatches.length > 0) {
        for (var rm = 0; rm < realMatches.length; rm++) {
          var rIdxTs = realMatches[rm].sheetRowIndex;
          var expLeaveCell = (rm === 0) ? leaveCellTs : '';
          if (tMap.attendance_status !== -1 && tData[rIdxTs][tMap.attendance_status] !== attLabelTs) {
            tData[rIdxTs][tMap.attendance_status] = attLabelTs;
            modifiedProjSheet = true;
            updatedTimesheetRows++;
          }
          if (tMap.leave_hours !== -1 && String(tData[rIdxTs][tMap.leave_hours]) !== String(expLeaveCell)) {
            tData[rIdxTs][tMap.leave_hours] = expLeaveCell;
            modifiedProjSheet = true;
            updatedTimesheetRows++;
          }
          if (tMap.log_id !== -1 && chosenLogId && !tData[rIdxTs][tMap.log_id]) {
            tData[rIdxTs][tMap.log_id] = chosenLogId;
            modifiedProjSheet = true;
          }
          if (tMap.date !== -1 && !tData[rIdxTs][tMap.date]) {
            tData[rIdxTs][tMap.date] = targetDate;
            modifiedProjSheet = true;
          }
          if (tMap.emp_name !== -1 && !tData[rIdxTs][tMap.emp_name] && u.emp_name) {
            tData[rIdxTs][tMap.emp_name] = u.emp_name;
            modifiedProjSheet = true;
          }
        }
        for (var pm = 0; pm < placeholderMatches.length; pm++) {
          tRowsToDelete.push(placeholderMatches[pm].sheetRowIndex);
        }
      } else {
        var pRowIdxTs = placeholderMatches[0].sheetRowIndex;
        var origAttTs = tMap.attendance_status !== -1 ? tData[pRowIdxTs][tMap.attendance_status] : '';
        var origLeaveTs = tMap.leave_hours !== -1 ? tData[pRowIdxTs][tMap.leave_hours] : '';
        var origLogTs = tMap.log_id !== -1 ? tData[pRowIdxTs][tMap.log_id] : '';
        var origRemTs = tMap.user_remarks !== -1 ? tData[pRowIdxTs][tMap.user_remarks] : '';
        var expRemTs = leaveEval.isLeave ? ('Leave (' + attLabelTs + ')') : '';
        if (origAttTs !== attLabelTs || String(origLeaveTs) !== String(leaveCellTs) || String(origLogTs) !== String(chosenLogId) || String(origRemTs) !== String(expRemTs)) {
          if (tMap.log_id !== -1) tData[pRowIdxTs][tMap.log_id] = chosenLogId;
          if (tMap.date !== -1) tData[pRowIdxTs][tMap.date] = targetDate;
          if (tMap.emp_name !== -1) tData[pRowIdxTs][tMap.emp_name] = u.emp_name || '';
          if (tMap.email !== -1) tData[pRowIdxTs][tMap.email] = u.email || '';
          if (tMap.attendance_status !== -1) tData[pRowIdxTs][tMap.attendance_status] = attLabelTs;
          if (tMap.leave_hours !== -1) tData[pRowIdxTs][tMap.leave_hours] = leaveCellTs;
          if (tMap.user_remarks !== -1) tData[pRowIdxTs][tMap.user_remarks] = expRemTs;
          modifiedProjSheet = true;
          updatedTimesheetRows++;
        }
        for (var exPm = 1; exPm < placeholderMatches.length; exPm++) {
          tRowsToDelete.push(placeholderMatches[exPm].sheetRowIndex);
        }
      }

      var netWorked = (leaveEval.isFullDayLeave || leaveEval.isScheduleOff) ? 0 : workedHrs;
      var clockMon = classifyClockMonitoringStatus(
        chosenAttObj.shift_status, chosenAttObj.attendance_status,
        chosenAttObj.shift_start_time, chosenAttObj.shift_end_time,
        leaveEval, (netWorked > 0 ? 1 : 0), empTasks.length
      );
      var isClockedFlag = (clockMon === 'CLOCKED_IN_OPEN' || clockMon === 'COMPLETED');
      var tsEval = classifyTimesheetStatus(
        empTasks, leaveEval.applicableHours, leaveEval.leaveHours,
        leaveEval.isFullDayLeave, leaveEval.isScheduleOff, isClockedFlag
      );

      if (clockMon === 'CLOCKED_IN_OPEN') { stats.clockedIn++; stats.clockedInOpen++; }
      else if (clockMon === 'COMPLETED') { stats.clockedIn++; stats.completed++; }
      else if (clockMon === 'ON_LEAVE') { stats.onLeave++; }
      else if (clockMon === 'WO_HOLIDAY') { stats.woHoliday++; }
      else { stats.notClockedIn++; }

      stats.totalLeaveHours = Number((stats.totalLeaveHours + leaveEval.leaveHours).toFixed(2));
      if (tsEval.status === 'SUBMITTED') stats.timesheetSubmitted++;
      else if (tsEval.status === 'INCOMPLETE') stats.timesheetIncomplete++;
      else if (tsEval.status === 'EXEMPT_LEAVE_OFF') stats.timesheetExempt++;
      else stats.timesheetNotSubmitted++;

      var missingHrs = (leaveEval.isScheduleOff || leaveEval.isFullDayLeave)
        ? 0
        : Math.max(0, Number((leaveEval.applicableHours - netWorked - leaveEval.leaveHours).toFixed(2)));

      monitorRecords.push({
        emp_id: empId,
        emp_name: u.emp_name || '',
        team: u.team || 'Annotation',
        work_mode: u.work_mode || 'Office',
        shift_status: String(chosenAttObj.shift_status || 'NOT_CLOCKED_IN').toUpperCase(),
        attendance_status: chosenAttObj.attendance_status || chosenAttObj.shift_status || 'NOT_CLOCKED_IN',
        shift_start_time: chosenAttObj.shift_start_time || '',
        shift_end_time: chosenAttObj.shift_end_time || '',
        net_shift_hours: netWorked,
        total_task_hours: tsEval.totalTaskHours,
        leave_hours: leaveEval.leaveHours,
        missing_hours: missingHrs,
        clock_monitoring_status: clockMon,
        timesheet_status: tsEval.status
      });
    }

    if (modifiedAttSheet && aData.length > 1) {
      attSheet.getRange(1, 1, aData.length, aHeaders.length).setValues(aData);
    }
    if (rowsToAppend.length > 0) {
      attSheet.getRange(attSheet.getLastRow() + 1, 1, rowsToAppend.length, aHeaders.length).setValues(rowsToAppend);
    }
    if (modifiedProjSheet && tData.length > 1) {
      tSheet.getRange(1, 1, tData.length, tHeaders.length).setValues(tData);
    }
    if (tRowsToDelete.length > 0) {
      tRowsToDelete.sort(function(a, b) { return b - a; }).forEach(function(delIdx) {
        tSheet.deleteRow(delIdx + 1);
      });
    }
    if (tRowsToAppend.length > 0) {
      tSheet.getRange(tSheet.getLastRow() + 1, 1, tRowsToAppend.length, tHeaders.length).setValues(tRowsToAppend);
    }
    if (modifiedAttSheet || rowsToAppend.length > 0 || modifiedProjSheet || tRowsToDelete.length > 0 || tRowsToAppend.length > 0) {
      SpreadsheetApp.flush();
    }

    try {
      activeUsers.forEach(function(u) { invalidateUserProfileCache(u.emp_id, u.email); });
    } catch (ce) {}

    lock.releaseLock();
    lockAcquired = false;

    var extSyncRes = syncDailySummaryRecordsBatchForDate(targetDate, monitorRecords);
    var elapsedMs = new Date().getTime() - startedMs;

    var logMsg = '[DailyMonitor ' + targetDate + '] Active=' + stats.activeEmployees +
      ', CreatedMissingAtt=' + createdMonitoringRows +
      ', UpdatedLeaveRows=' + updatedLeaveRows +
      ', TimesheetRows(new=' + createdTimesheetRows + ', upd=' + updatedTimesheetRows + ')' +
      ', ClockedIn=' + stats.clockedIn +
      ' (Open=' + stats.clockedInOpen + ', Completed=' + stats.completed + ')' +
      ', NotClockedIn=' + stats.notClockedIn +
      ', OnLeave=' + stats.onLeave + ' (' + stats.totalLeaveHours + 'h)' +
      ', TS[Submitted=' + stats.timesheetSubmitted + ', Incomplete=' + stats.timesheetIncomplete + ', NotSubmitted=' + stats.timesheetNotSubmitted + ']' +
      ', SummaryUpsert(upd=' + (extSyncRes.updated || 0) + ', ins=' + (extSyncRes.inserted || 0) + ')' +
      ' in ' + elapsedMs + 'ms';
    Logger.log(logMsg);

    return {
      success: true,
      targetDate: targetDate,
      summary: stats,
      createdMonitoringRows: createdMonitoringRows,
      updatedLeaveRows: updatedLeaveRows,
      createdTimesheetRows: createdTimesheetRows,
      updatedTimesheetRows: updatedTimesheetRows,
      externalSummaryUpdated: extSyncRes.updated || 0,
      externalSummaryInserted: extSyncRes.inserted || 0,
      executionTimeMs: elapsedMs,
      errors: execErrors,
      message: 'Synced ' + stats.activeEmployees + ' active employees for ' + targetDate +
        ' (' + createdMonitoringRows + ' new attendance, ' + createdTimesheetRows + ' new timesheet, ' + updatedLeaveRows + ' leave hour rows).'
    };
  } catch (err) {
    Logger.log('runDailyAttendanceAndTimesheetMonitor Error: ' + err.toString());
    return { success: false, message: 'Daily Monitor Error: ' + err.toString(), errors: [err.toString()] };
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

/**
 * Admin UI callable wrapper for manual Employee Master & Daily Monitoring Sync
 */
function runManualDailyMonitorSync(payload) {
  payload = payload || {};
  var auth = isCallerAdminAuthorized(payload);
  if (!auth.ok) return { success: false, message: auth.message };
  return runDailyAttendanceAndTimesheetMonitor(payload.date || '');
}

/**
 * Convenience alias to install all daily time-driven & sheet-change triggers
 */
function setupDailyMonitoringTriggers() {
  return setupAutomaticSheetChangeTrigger();
}

/**
 * PROGRAMMATIC INSTALLABLE ONCHANGE + DAILY TIME TRIGGER SETUP
 * Run this function ONCE in Apps Script to automatically install background change & daily monitoring triggers!
 */
function setupAutomaticSheetChangeTrigger() {
  try {
    var ss = getSpreadsheet();
    if (!ss) return { success: false, message: 'Spreadsheet unavailable.' };
    var triggers = ScriptApp.getUserTriggers(ss);
    
    var changeInstalled = false;
    var nightlyInstalled = false;
    var dailyMonitorInstalled = false;

    for (var i = 0; i < triggers.length; i++) {
      var handler = triggers[i].getHandlerFunction();
      if (handler === 'handleAutomaticMasterSheetChange') changeInstalled = true;
      if (handler === 'autoCloseOvernightShifts') nightlyInstalled = true;
      if (handler === 'runDailyAttendanceAndTimesheetMonitor') dailyMonitorInstalled = true;
    }

    var messageParts = [];

    if (!changeInstalled) {
      ScriptApp.newTrigger('handleAutomaticMasterSheetChange')
        .forSpreadsheet(ss)
        .onChange()
        .create();
      messageParts.push('Automatic background live sync trigger installed.');
    } else {
      messageParts.push('Automatic background live sync trigger already exists.');
    }

    if (!nightlyInstalled) {
      ScriptApp.newTrigger('autoCloseOvernightShifts')
        .timeBased()
        .everyDays(1)
        .atHour(1) // Runs between 1:00 AM and 2:00 AM
        .create();
      messageParts.push('Nightly auto-close time-driven trigger installed.');
    } else {
      messageParts.push('Nightly auto-close time-driven trigger already exists.');
    }

    if (!dailyMonitorInstalled) {
      ScriptApp.newTrigger('runDailyAttendanceAndTimesheetMonitor')
        .timeBased()
        .everyDays(1)
        .atHour(9) // Runs daily morning master sync & monitoring
        .create();
      messageParts.push('Daily morning Employee Master & Attendance monitor trigger installed.');
    } else {
      messageParts.push('Daily morning Employee Master & Attendance monitor trigger already exists.');
    }

    return { success: true, message: messageParts.join(' | ') };
  } catch (err) {
    return { success: false, message: 'Trigger installation error: ' + err.toString() };
  }
}

/**
 * AUTOMATIC BACKGROUND MASTER SHEET CHANGE ENGINE
 * Performs lightweight single-row / active-row incremental sync & idempotent leave calculation (quota-safe).
 */
function handleAutomaticMasterSheetChange(e) {
  try {
    var ss = getSpreadsheet();
    if (!ss) return;
    var activeSheet = (e && e.range && e.range.getSheet) ? e.range.getSheet() : ss.getActiveSheet();
    if (!activeSheet) return;

    var sheetName = activeSheet.getName();
    var timeZone = getScriptTimeZoneSafe(ss);
    var todayStr = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');

    if (sheetName === SHEET_NAMES.CLIENT_MASTER) {
      invalidateClientMasterCache();
      return;
    }

    if (sheetName === SHEET_NAMES.USER_MASTER) {
      var uCell = (e && e.range) ? e.range : activeSheet.getActiveCell();
      var uEmp = '';
      var uMail = '';
      if (uCell && uCell.getRow() > 1) {
        var uHeaders = activeSheet.getRange(1, 1, 1, activeSheet.getLastColumn()).getValues()[0];
        var uMap = getUserMasterColumnMap(uHeaders);
        var uRowVals = activeSheet.getRange(uCell.getRow(), 1, 1, activeSheet.getLastColumn()).getValues()[0];
        uEmp = uMap.emp_id !== -1 ? String(uRowVals[uMap.emp_id] || '').trim() : '';
        uMail = uMap.email !== -1 ? String(uRowVals[uMap.email] || '').trim() : '';
      }
      invalidateUserProfileCache(uEmp, uMail);
      return;
    }

    if ([SHEET_NAMES.ATTENDANCE, SHEET_NAMES.PROJECT_LOGS].indexOf(sheetName) !== -1) {
      var cell = (e && e.range) ? e.range : activeSheet.getActiveCell();
      if (!cell) return;
      var activeRow = cell.getRow();
      if (activeRow > 1) {
        var rowVals = activeSheet.getRange(activeRow, 1, 1, activeSheet.getLastColumn()).getValues()[0];
        var headers = activeSheet.getRange(1, 1, 1, activeSheet.getLastColumn()).getValues()[0];
        var map = (sheetName === SHEET_NAMES.ATTENDANCE) ? getAttendanceHeaderMap(headers) : getProjectLogsHeaderMap(headers);
        var empVal = map.emp_id !== -1 ? String(rowVals[map.emp_id] || '').trim() : '';
        var rowDateVal = (map.date !== -1 && rowVals[map.date]) ? rowVals[map.date] :
                         (map.created_at !== -1 ? rowVals[map.created_at] :
                         (map.work_start_time !== -1 ? rowVals[map.work_start_time] : ''));
        var syncDate = normalizeDateStr(rowDateVal, timeZone) || todayStr;

        if (sheetName === SHEET_NAMES.ATTENDANCE && empVal && map.leave_hours !== -1) {
          var rowObj = buildSanitizedRowObject(headers, rowVals, timeZone);
          var userObj = getUserByEmpId(empVal) || { emp_id: empVal, default_shift: rowObj.shift_type || 'General' };
          var leaveCheck = resolveAttendanceLeaveHours(userObj, rowObj, null);
          if (leaveCheck.shouldUpdateSheet && leaveCheck.leaveHours > 0) {
            activeSheet.getRange(activeRow, map.leave_hours + 1).setValue(leaveCheck.leaveHours);
            if (map.shrinkage_hours !== -1 && (Number(rowVals[map.shrinkage_hours]) || 0) <= 0) {
              activeSheet.getRange(activeRow, map.shrinkage_hours + 1).setValue(leaveCheck.leaveHours);
            }
          }
        }

        if (empVal) {
          syncExternalDailySummaryRecords(syncDate, empVal);
        }
      }
    }
  } catch (err) {
    Logger.log('Automatic background change sync error: ' + err.toString());
  }
}

/**
 * Calculates month-relative week string (e.g., 'Week 1', 'Week 2') matching formula:
 * =WEEKNUM(date) - WEEKNUM(EOMONTH(date, -1) + 1) + 1
 */
function getWeekOfMonthStr(dateStr) {
  if (!dateStr) return 'Week 1';
  var parts = String(dateStr).split('-');
  if (parts.length < 3) return 'Week 1';
  var y = parseInt(parts[0], 10);
  var m = parseInt(parts[1], 10) - 1;
  var d = parseInt(parts[2], 10);

  var targetDate = new Date(y, m, d);
  if (isNaN(targetDate.getTime())) return 'Week 1';

  var firstOfYear = new Date(y, 0, 1);
  var getWeekNum = function(dt) {
    var dayOfYear = Math.floor((dt.getTime() - firstOfYear.getTime()) / (1000 * 60 * 60 * 24)) + 1;
    return Math.ceil((dayOfYear + firstOfYear.getDay()) / 7);
  };

  var firstOfMonth = new Date(y, m, 1);
  var w = (getWeekNum(targetDate) - getWeekNum(firstOfMonth)) + 1;
  if (w < 1) w = 1;
  return 'Week ' + w;
}

