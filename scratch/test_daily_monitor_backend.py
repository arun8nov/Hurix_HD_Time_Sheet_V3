import json
import os
import re
import subprocess
import sys

with open('Code.gs', 'r', encoding='utf-8') as f:
    code_gs = f.read()

harness_html = """<!DOCTYPE html>
<html><head><meta charset="utf-8"></head><body>
<script>
// Minimal faithful Google Apps Script mock environment
var __sheets = {};
var __triggers = [];
var __logs = [];
var __cache = {};

function makeSheet(name, rows) {
  var data = rows ? rows.map(function(r) { return r.slice(); }) : [];
  return {
    _name: name,
    _data: data,
    getName: function() { return name; },
    getLastRow: function() { return this._data.length; },
    getLastColumn: function() { return this._data.length > 0 ? this._data[0].length : 0; },
    getMaxColumns: function() { return Math.max(25, this.getLastColumn()); },
    insertColumnsAfter: function() {},
    deleteRow: function(row) {
      if (row >= 1 && row <= this._data.length) this._data.splice(row - 1, 1);
    },
    deleteColumns: function(col, count) {
      for (var r = 0; r < this._data.length; r++) {
        if (col - 1 < this._data[r].length) {
          this._data[r].splice(col - 1, count);
        }
      }
    },
    clearContents: function() { this._data = []; },
    appendRow: function(arr) { this._data.push(arr.slice()); },
    getDataRange: function() {
      var self = this;
      return {
        getValues: function() { return self._data.map(function(r) { return r.slice(); }); },
        getDisplayValues: function() { return self._data.map(function(r) { return r.map(function(v) { return v === null || v === undefined ? '' : String(v); }); }); },
        setValues: function(vals) { self._data = vals.map(function(r) { return r.slice(); }); }
      };
    },
    getRange: function(row, col, numRows, numCols) {
      var self = this;
      var rCount = numRows || 1;
      var cCount = numCols || 1;
      return {
        setNumberFormat: function() {},
        clearContent: function() {
          for (var r = 0; r < rCount; r++) {
            var targetIdx = row - 1 + r;
            if (targetIdx < self._data.length) {
              for (var c = 0; c < cCount; c++) {
                self._data[targetIdx][col - 1 + c] = '';
              }
            }
          }
        },
        getValues: function() {
          var out = [];
          for (var r = 0; r < rCount; r++) {
            var srcRow = self._data[row - 1 + r] || [];
            var rowOut = [];
            for (var c = 0; c < cCount; c++) {
              rowOut.push(srcRow[col - 1 + c] !== undefined ? srcRow[col - 1 + c] : '');
            }
            out.push(rowOut);
          }
          return out;
        },
        getDisplayValues: function() {
          return this.getValues().map(function(r) { return r.map(function(v) { return v === null || v === undefined ? '' : String(v); }); });
        },
        setValue: function(val) {
          while (self._data.length < row) self._data.push([]);
          while (self._data[row - 1].length < col) self._data[row - 1].push('');
          self._data[row - 1][col - 1] = val;
        },
        setValues: function(vals) {
          for (var r = 0; r < vals.length; r++) {
            var targetIdx = row - 1 + r;
            while (self._data.length <= targetIdx) self._data.push([]);
            for (var c = 0; c < vals[r].length; c++) {
              self._data[targetIdx][col - 1 + c] = vals[r][c];
            }
          }
        }
      };
    }
  };
}

var __ssObj = {
  getSpreadsheetTimeZone: function() { return 'Asia/Kolkata'; },
  getUrl: function() { return 'https://docs.google.com/spreadsheets/d/mock'; },
  getSheetByName: function(n) { return __sheets[n] || null; },
  insertSheet: function(n) { __sheets[n] = makeSheet(n, []); return __sheets[n]; },
  getActiveSheet: function() { return __sheets['Attendance_Shift_Logs'] || null; }
};

var SpreadsheetApp = {
  getActiveSpreadsheet: function() { return __ssObj; },
  openById: function() { return __ssObj; },
  flush: function() {}
};
var Session = {
  getScriptTimeZone: function() { return 'Asia/Kolkata'; },
  getActiveUser: function() { return { getEmail: function() { return 'arun.prakash@hurix.ai'; } }; }
};
var CacheService = {
  getScriptCache: function() {
    return {
      get: function(k) { return __cache[k] || null; },
      put: function(k, v) { __cache[k] = v; },
      remove: function(k) { delete __cache[k]; }
    };
  }
};
var LockService = {
  getScriptLock: function() { return { waitLock: function() {}, releaseLock: function() {} }; }
};
var Logger = {
  log: function(m) { __logs.push(String(m)); }
};
var Utilities = {
  formatDate: function(dt, tz, fmt) {
    if (!(dt instanceof Date) || isNaN(dt.getTime())) return '';
    var pad = function(n, w) { var s = String(n); while (s.length < (w||2)) s = '0' + s; return s; };
    if (fmt === 'yyyy-MM-dd') return dt.getFullYear() + '-' + pad(dt.getMonth()+1) + '-' + pad(dt.getDate());
    if (fmt === 'yyyy-MM-dd HH:mm:ss') return dt.getFullYear() + '-' + pad(dt.getMonth()+1) + '-' + pad(dt.getDate()) + ' ' + pad(dt.getHours()) + ':' + pad(dt.getMinutes()) + ':' + pad(dt.getSeconds());
    if (fmt === 'HH:mm:ss') return pad(dt.getHours()) + ':' + pad(dt.getMinutes()) + ':' + pad(dt.getSeconds());
    if (fmt === 'HH:mm:ss.SSS') return pad(dt.getHours()) + ':' + pad(dt.getMinutes()) + ':' + pad(dt.getSeconds()) + '.' + pad(dt.getMilliseconds(), 3);
    if (fmt === 'MMM') return ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][dt.getMonth()];
    if (fmt === 'u') return String(dt.getDay() === 0 ? 7 : dt.getDay());
    return dt.toISOString();
  }
};
var ScriptApp = {
  getUserTriggers: function() { return __triggers; },
  newTrigger: function(fnName) {
    var obj = { getHandlerFunction: function() { return fnName; } };
    var builder = {
      forSpreadsheet: function() { return builder; },
      onChange: function() { return builder; },
      timeBased: function() { return builder; },
      everyDays: function() { return builder; },
      atHour: function() { return builder; },
      create: function() { __triggers.push(obj); return obj; }
    };
    return builder;
  }
};
</script>
<script>
""" + code_gs + """
</script>
<script>
(function() {
  var tests = [];
  function check(name, cond, detail) {
    tests.push({ name: name, pass: Boolean(cond), detail: String(detail || '') });
  }

  try {
    // Seed User_Master with active, inactive, mgmt admin, pasted duplicate emp_id, custom working_hours
    __sheets['User_Master'] = makeSheet('User_Master', [
      ['emp_id', 'email', 'password', 'emp_name', 'default_client', 'default_project', 'app_role', 'is_active', 'team', 'work_mode', 'job_designation', 'reporting_manager', 'project_manager', 'default_shift', 'working_hours'],
      ['CC1778', 'arun@hurix.ai', 'p', 'Arun B', 'iMerit', 'Pravah', 'Admin', true, 'Annotation', 'Office', 'Associates', 'Dinesh', 'Dinesh', 'General', ''],
      ['CC1770', 'logesh@hurix.ai', 'p', 'Logesh G', 'Hurix', 'HDS', 'User', true, 'Quality', 'Office', 'Associates', 'Arun', 'Dinesh', '1st', ''],
      // Pasted updated row for CC1770 should replace old without duplicating active count!
      ['CC1770', 'logesh@hurix.ai', 'p', 'Logesh G', 'Hurix', 'HDS', 'User', true, 'Quality', 'Office', 'Associates', 'Arun', 'Dinesh', '1st', ''],
      ['CC1696', 'priya@hurix.ai', 'p', 'Priya N', 'iMerit', 'Pravah', 'User', true, 'Annotation', 'Office', 'Associates', 'Arun', 'Dinesh', 'General', ''],
      ['CC1823', 'karthik@hurix.ai', 'p', 'Karthik M', 'Hurix', 'HDS', 'User', true, 'Operations', 'Office', 'Associates', 'Arun', 'Dinesh', '1st', ''],
      ['CC1899', 'custom@hurix.ai', 'p', 'Custom Hrs', 'Hurix', 'HDS', 'User', true, 'Operations', 'Office', 'Associates', 'Arun', 'Dinesh', 'General', 6.5],
      ['CC1900', 'half@hurix.ai', 'p', 'Half Leave', 'iMerit', 'Pravah', 'User', true, 'Annotation', 'Office', 'Associates', 'Arun', 'Dinesh', 'General', ''],
      ['CC9999', 'inactive@hurix.ai', 'p', 'Inactive User', 'iMerit', 'Pravah', 'User', false, 'Annotation', 'Office', 'Associates', 'Arun', 'Dinesh', 'General', ''],
      ['MGMT01', 'mgmt@hurix.ai', 'p', 'Mgmt Exec', 'Floor', 'Floor', 'Management Admin', true, 'Management', 'Office', 'Manager', '', '', 'General', '']
    ]);
    // 6 active non-mgmt employees: CC1778, CC1770, CC1696, CC1823, CC1899, CC1900

    __sheets['Attendance_Shift_Logs'] = makeSheet('Attendance_Shift_Logs', [
      ['log_id', 'date', 'emp_id', 'emp_name', 'attendance_status', 'permission_hours', 'shift_start_time', 'shift_end_time', 'total_shift_hours', 'shrinkage_hours', 'proof_url', 'shift_status', 'created_at', 'total_break_minutes', 'active_client', 'active_project', 'shift_type', 'leave_hours', 'user_remarks'],
      // Historical date 2026-12-06 (must NOT be deleted or overwritten)
      ['ATT-20261206-CC1778-1', '2026-12-06', 'CC1778', 'Arun B', 'Present', 0, '09:00:00.000', '18:00:00.000', 8, 1, '', 'CLOSED', '2026-12-06 09:00:00', 60, 'iMerit', 'Pravah', 'General', 0, ''],
      // Today (2026-12-07) scenarios:
      // CC1778: Clocked In - Not Clocked Out (OPEN)
      ['ATT-20261207-CC1778-1', '2026-12-07', 'CC1778', 'Arun B', 'Present', 0, '09:00:00.000', '', 0, 0, '', 'OPEN', '2026-12-07 09:00:00', 60, 'iMerit', 'Pravah', 'General', 0, ''],
      // CC1770: Completed (CLOSED on 1st shift 7h)
      ['ATT-20261207-CC1770-1', '2026-12-07', 'CC1770', 'Logesh G', 'Present', 0, '06:00:00.000', '14:00:00.000', 7, 1, '', 'CLOSED', '2026-12-07 06:00:00', 60, 'Hurix', 'HDS', '1st', 0, ''],
      // CC1696: Missing from Attendance on 2026-12-07!
      // CC1823: Leave on 1st shift (7h) with BLANK leave_hours -> script must calculate 7.0 (not 8.0!)
      ['ATT-20261207-CC1823-1', '2026-12-07', 'CC1823', 'Karthik M', 'PL', 0, '', '', 0, 0, '', 'LEAVE_CLOSED', '2026-12-07 08:00:00', 60, 'Hurix', 'HDS', '1st', '', ''],
      // CC1899: Manual leave row on employee with sheet working_hours=6.5 and BLANK leave_hours -> must calculate 6.5!
      ['ATT-20261207-CC1899-1', '2026-12-07', 'CC1899', 'Custom Hrs', 'SL', 0, '', '', 0, 0, '', '', '2026-12-07 08:00:00', 60, 'Hurix', 'HDS', 'General', '', 'Manual sick leave'],
      // CC1900: Partial-day leave HL + worked 4h (09:00-13:00) on 8h shift, BLANK leave_hours -> must calculate 4.0h leave, 4.0h worked, 0 missing!
      ['ATT-20261207-CC1900-1', '2026-12-07', 'CC1900', 'Half Leave', 'HL', 0, '09:00:00.000', '13:00:00.000', 4, 0, '', 'CLOSED', '2026-12-07 09:00:00', 0, 'iMerit', 'Pravah', 'General', '', '']
    ]);

    __sheets['Project_Task_Logs'] = makeSheet('Project_Task_Logs', [
      ['task_log_id', 'log_id', 'emp_id', 'email', 'active_client', 'active_project', 'task_status', 'completion_pct', 'work_start_time', 'work_end_time', 'task_count', 'aht_benchmark_mins', 'actual_worked_hours', 'productive_hours', 'speed_efficiency_pct', 'performance_leakage_hours', 'user_remarks', 'created_at', 'activity_category', 'idle_hours', 'bench_hours', 'blocked_hours', 'activity_type'],
      // Historical task on 2026-12-06
      ['T-001', 'ATT-20261206-CC1778-1', 'CC1778', 'arun@hurix.ai', 'iMerit', 'Pravah', 'COMPLETED', 100, '2026-12-06 09:00:00', '2026-12-06 18:00:00', 10, 0, 8, 8, 100, 0, '', '2026-12-06 18:00:00', '', 0, 0, 0, 'Production'],
      // Today (2026-12-07):
      // CC1778: Partial/Incomplete 3h out of 8h
      ['T-101', 'ATT-20261207-CC1778-1', 'CC1778', 'arun@hurix.ai', 'iMerit', 'Pravah', 'COMPLETED', 100, '2026-12-07 09:00:00', '2026-12-07 12:00:00', 5, 0, 3, 3, 100, 0, '', '2026-12-07 12:00:00', '', 0, 0, 0, 'Production'],
      // CC1770: Full 7h submitted for 1st shift
      ['T-102', 'ATT-20261207-CC1770-1', 'CC1770', 'logesh@hurix.ai', 'Hurix', 'HDS', 'COMPLETED', 100, '2026-12-07 06:00:00', '2026-12-07 13:00:00', 8, 0, 7, 7, 100, 0, '', '2026-12-07 13:00:00', '', 0, 0, 0, 'Production'],
      // CC1900 (HL 4h): Submitted 4h -> matches remaining 8 - 4 = 4h -> SUBMITTED!
      ['T-103', 'ATT-20261207-CC1900-1', 'CC1900', 'half@hurix.ai', 'iMerit', 'Pravah', 'COMPLETED', 100, '2026-12-07 09:00:00', '2026-12-07 13:00:00', 4, 0, 4, 4, 100, 0, '', '2026-12-07 13:00:00', '', 0, 0, 0, 'Production']
      // CC1696 has NO attendance & NO tasks -> must be NOT_CLOCKED_IN & NOT_SUBMITTED!
    ]);

    __sheets['Client_Project_Master'] = makeSheet('Client_Project_Master', [
      ['client_name', 'project_name', 'activity_type', 'aht_minutes', 'is_billable', 'is_active', 'notes'],
      ['iMerit', 'Pravah', 'Production', 0, true, true, '']
    ]);

    // Pre-existing historical row in Daily_Summary_Records for 2026-12-05 (not in live logs -> must never be deleted!)
    __sheets['Daily_Summary_Records'] = makeSheet('Daily_Summary_Records', [
      ['date', 'emp_id', 'emp_name', 'team', 'work_mode', 'shift_status', 'attendance_status', 'shift_start_time', 'shift_end_time', 'break_minutes', 'net_worked_hours', 'earned_hours', 'leakage_hours', 'proof_url', 'last_synced_at'],
      ['2026-12-05', 'CC1778', 'Arun B', 'Annotation', 'Office', 'CLOSED', 'Present', '09:00:00', '18:00:00', 60, 8, 8, 0, '', '2026-12-05 18:05:00']
    ]);

    // 1. Run Daily Monitor First Time for 2026-12-07
    var run1 = runDailyAttendanceAndTimesheetMonitor('2026-12-07');
    check('Monitor Run 1 succeeds', run1 && run1.success, run1 && run1.message);
    check('Active employees deduplicated to 6 (excl duplicate, inactive, mgmt)', run1.summary.activeEmployees === 6, run1.summary.activeEmployees);
    check('Created 1 missing attendance monitoring row (CC1696)', run1.createdMonitoringRows === 1, run1.createdMonitoringRows);
    check('Calculated 3 missing leave_hours rows (CC1823=7, CC1899=6.5, CC1900=4)', run1.updatedLeaveRows === 3, run1.updatedLeaveRows);
    check('Execution logger populated', __logs.length > 0 && __logs[0].indexOf('[DailyMonitor 2026-12-07]') !== -1, __logs[0]);

    // Check calculated sheet leave_hours values directly
    var attAfter1 = __sheets['Attendance_Shift_Logs']._data;
    function getAttRow(empId, dateStr) {
      for (var i = 1; i < attAfter1.length; i++) {
        if (attAfter1[i][2] === empId && attAfter1[i][1] === dateStr) return attAfter1[i];
      }
      return null;
    }
    var r1823 = getAttRow('CC1823', '2026-12-07');
    var r1899 = getAttRow('CC1899', '2026-12-07');
    var r1900 = getAttRow('CC1900', '2026-12-07');
    var r1696 = getAttRow('CC1696', '2026-12-07');
    check('CC1823 1st-shift PL calculated 7h', r1823 && Number(r1823[17]) === 7, r1823 && r1823[17]);
    check('CC1899 sheet working_hours=6.5 SL calculated 6.5h', r1899 && Number(r1899[17]) === 6.5, r1899 && r1899[17]);
    check('CC1900 HL + 4h worked calculated 4h leave', r1900 && Number(r1900[17]) === 4, r1900 && r1900[17]);
    check('CC1696 created baseline NOT_CLOCKED_IN row', r1696 && r1696[11] === 'NOT_CLOCKED_IN', r1696 && r1696[11]);

    // 2. Run Daily Monitor Second Time -> must be 100% Idempotent (no duplicates, no double-calculated leave!)
    var attCountBefore2 = __sheets['Attendance_Shift_Logs']._data.length;
    var sumCountBefore2 = __sheets['Daily_Summary_Records']._data.length;
    var run2 = runDailyAttendanceAndTimesheetMonitor('2026-12-07');
    check('Monitor Run 2 creates 0 new rows', run2.createdMonitoringRows === 0 && __sheets['Attendance_Shift_Logs']._data.length === attCountBefore2, run2.createdMonitoringRows);
    check('Monitor Run 2 updates 0 leave rows (no double calc)', run2.updatedLeaveRows === 0 && Number(getAttRow('CC1823', '2026-12-07')[17]) === 7 && Number(getAttRow('CC1899', '2026-12-07')[17]) === 6.5, run2.updatedLeaveRows);
    check('Daily_Summary_Records count unchanged on repeat run & preserves 2026-12-05', __sheets['Daily_Summary_Records']._data.length === sumCountBefore2 && __sheets['Daily_Summary_Records']._data[1][0] === '2026-12-05', 'len=' + __sheets['Daily_Summary_Records']._data.length);

    // 3. Dashboard metrics & per-employee Clock/Timesheet monitoring
    var dash = getAdminDashboardData({ period: 'day', date: '2026-12-07', client: 'ALL', project: 'ALL', team: 'ALL', shift: 'ALL' });
    check('Dashboard ClockedIn=3 (CC1778 Open, CC1770 Closed, CC1900 HL-Closed)', dash.summary.clockedInCount === 3, dash.summary.clockedInCount);
    check('Dashboard ClockedIn-NotOut=1 (CC1778)', dash.summary.clockedInOpenCount === 1, dash.summary.clockedInOpenCount);
    check('Dashboard Completed=2 (CC1770, CC1900)', dash.summary.completedShiftCount === 2, dash.summary.completedShiftCount);
    check('Dashboard NotClockedIn=1 (CC1696)', dash.summary.notClockedInCount === 1, dash.summary.notClockedInCount);
    check('Dashboard OnLeave=3 (CC1823=7, CC1899=6.5, CC1900=4) & TotalLeaveHrs=17.5', dash.summary.leaveCount === 3 && dash.summary.totalLeaveHours === 17.5, 'cnt=' + dash.summary.leaveCount + ' hrs=' + dash.summary.totalLeaveHours);
    check('Dashboard Timesheet Submitted=2 (CC1770 7/7, CC1900 HL 4/4)', dash.summary.timesheetSubmittedCount === 2, dash.summary.timesheetSubmittedCount);
    check('Dashboard Timesheet Incomplete=1 (CC1778 3/8)', dash.summary.timesheetIncompleteCount === 1, dash.summary.timesheetIncompleteCount);
    check('Dashboard Timesheet NotSubmitted=1 (CC1696 visible)', dash.summary.timesheetNotSubmittedCount === 1, dash.summary.timesheetNotSubmittedCount);

    var hlEmp = dash.employeeStatusList.find(function(e) { return e.emp_id === 'CC1900'; });
    check('Partial leave approved hours NOT counted as missing hrs', hlEmp && hlEmp.missing_hours === 0 && hlEmp.timesheet_status === 'SUBMITTED', hlEmp && ('missing=' + hlEmp.missing_hours + ' ts=' + hlEmp.timesheet_status));

    // 4. Historical query & Backfill non-destructive merge check
    var backfillRes = backfillAllHistoricalDailySummaryRecords();
    var hasDec05AfterBackfill = __sheets['Daily_Summary_Records']._data.some(function(r) { return r[0] === '2026-12-05' && r[1] === 'CC1778'; });
    check('Backfill preserves 2026-12-05 historical record without clearContents wipe', backfillRes.success && hasDec05AfterBackfill, hasDec05AfterBackfill);

    var histRoster = getResourceRosterForDate({ date: '2026-12-06' });
    var histArun = histRoster.employeeStatusList.find(function(e) { return e.emp_id === 'CC1778'; });
    check('Historical lookup by date (2026-12-06) returns Completed & Submitted', histRoster.success && histArun && histArun.clock_monitoring_status === 'COMPLETED' && histArun.timesheet_status === 'SUBMITTED', histArun && (histArun.clock_monitoring_status + '/' + histArun.timesheet_status));

    // 5. Verify Project_Task_Logs clean 14-column migration & sync behavior (no work_start_time / work_end_time)
    var ptData = __sheets['Project_Task_Logs']._data;
    var ptHeader = ptData[0] || [];
    check('Project_Task_Logs auto-migrated to exact 14 PROJECT_LOGS_COLUMNS', ptHeader.length === 14 && ptHeader.length === PROJECT_LOGS_COLUMNS.length && ptHeader.join('|') === PROJECT_LOGS_COLUMNS.join('|'), 'cols=' + ptHeader.join(','));

    var t001 = ptData.filter(function(r) { return r[0] === 'T-001'; })[0];
    check('Historical Project_Task_Logs row T-001 preserved with date 2026-12-06 and emp_name Arun B', !!(t001 && String(t001[2]) === '2026-12-06' && String(t001[4]) === 'Arun B' && Number(t001[9]) === 8), t001 ? t001.join('|') : 'missing');

    var findPtRow = function(dateStr, empId) {
      return __sheets['Project_Task_Logs']._data.filter(function(r, idx) {
        return idx > 0 && String(r[2]) === dateStr && String(r[3]).toUpperCase() === empId.toUpperCase();
      });
    };
    var row1823 = findPtRow('2026-12-07', 'CC1823')[0];
    var row1899 = findPtRow('2026-12-07', 'CC1899')[0];
    check('Leave rows (CC1823, CC1899) marked in Project_Task_Logs with leave_hours and empty detail cols',
      !!(row1823 && row1899 && Number(row1823[11]) === 7 && Number(row1899[11]) === 6.5 && row1823[6] === '' && row1823[7] === '' && row1823[8] === '' && row1823[9] === ''),
      '1823=' + (row1823 ? row1823[10] + ':' + row1823[11] : 'none') + ', 1899=' + (row1899 ? row1899[10] + ':' + row1899[11] : 'none'));

    var row1696 = findPtRow('2026-12-07', 'CC1696')[0];
    check('Unsubmitted employee CC1696 created in Project_Task_Logs with NOT_CLOCKED_IN and empty detail/hours/leave cols',
      !!(row1696 && String(row1696[4]) !== '' && String(row1696[10]) === 'NOT_CLOCKED_IN' && row1696[6] === '' && row1696[7] === '' && row1696[8] === '' && row1696[9] === '' && row1696[11] === ''),
      row1696 ? row1696.join('|') : 'missing');

    var tasks1696 = getUserTodayTasks('CC1696', 'priya@hurix.ai', '2026-12-07');
    var tasks1823 = getUserTodayTasks('CC1823', row1823 ? row1823[5] : '', '2026-12-07');
    check('getUserTodayTasks returns 0 items for unsubmitted/leave baseline rows',
      tasks1696.length === 0 && tasks1823.length === 0,
      '1696=' + tasks1696.length + ', 1823=' + tasks1823.length);

    var ptLenBeforeRepeat = __sheets['Project_Task_Logs']._data.length;
    var monRepeat = runDailyAttendanceAndTimesheetMonitor('2026-12-07');
    var row1900 = findPtRow('2026-12-07', 'CC1900')[0];
    check('Repeat monitor run creates 0 duplicate Project_Task_Logs rows and keeps CC1900 4h work + 4h leave',
      monRepeat.success && __sheets['Project_Task_Logs']._data.length === ptLenBeforeRepeat && !!(row1900 && Number(row1900[9]) === 4 && Number(row1900[11]) === 4),
      'len=' + __sheets['Project_Task_Logs']._data.length + '/' + ptLenBeforeRepeat + ', 1900=' + (row1900 ? row1900[9] + '/' + row1900[11] : 'none'));

    var leaveBeRes = markLeaveOnBehalfByManager({
      admin_email: 'arun@hurix.ai',
      manager_email: 'arun@hurix.ai',
      emp_id: 'CC1696',
      email: 'priya@hurix.ai',
      date: '2026-12-06',
      attendance_status: 'UL',
      leave_status: 'UL',
      leave_type: 'UL',
      reason: 'Unplanned leave sync check',
      remarks: 'Unplanned leave sync check'
    });
    var row1696Dec06 = findPtRow('2026-12-06', 'CC1696')[0];
    check('markLeaveOnBehalfByManager updates Project_Task_Logs with UL and leave_hours 8',
      leaveBeRes && leaveBeRes.success && !!(row1696Dec06 && String(row1696Dec06[10]) === 'UL' && Number(row1696Dec06[11]) === 8),
      JSON.stringify(leaveBeRes) + ' | row=' + (row1696Dec06 ? row1696Dec06.join('|') : 'missing'));

    // 6. Clock-In + logTaskEntry (without work_start_time / work_end_time) upgrades CC1696 baseline row cleanly
    var todayActual = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
    var monToday = runDailyAttendanceAndTimesheetMonitor(todayActual);
    var preLen = __sheets['Attendance_Shift_Logs']._data.length;
    var ptPreLen = __sheets['Project_Task_Logs']._data.length;
    var clk = clockInUser({ emp_id: 'CC1696', email: 'priya@hurix.ai', shift_type: 'General' });
    var logTaskRes = logTaskEntry({
      emp_id: 'CC1696',
      email: 'priya@hurix.ai',
      log_id: clk.log_id,
      date: todayActual,
      active_client: 'iMerit',
      active_project: 'Pravah',
      activity_type: 'Production',
      actual_worked_hours: 4,
      user_remarks: 'Baseline upgrade test'
    });
    var ptPostRows1696 = findPtRow(todayActual, 'CC1696');
    check('clockInUser + logTaskEntry upgrades CC1696 baseline row in-place (no duplicate row)',
      clk.success && logTaskRes.success && __sheets['Attendance_Shift_Logs']._data.length === preLen && clk.shift_status === 'OPEN' && __sheets['Project_Task_Logs']._data.length === ptPreLen && ptPostRows1696.length === 1 && Number(ptPostRows1696[0][9]) === 4,
      'attLen=' + __sheets['Attendance_Shift_Logs']._data.length + '/' + preLen + ', ptLen=' + __sheets['Project_Task_Logs']._data.length + '/' + ptPreLen + ', logTaskRes=' + JSON.stringify(logTaskRes));

    // 7. Trigger installation is idempotent
    var trig1 = setupDailyMonitoringTriggers();
    var trigCount1 = __triggers.length;
    var trig2 = setupDailyMonitoringTriggers();
    check('Triggers installed cleanly without duplicates on rerun', trig1.success && trig2.success && trigCount1 === 3 && __triggers.length === 3, 'count=' + __triggers.length);
  } catch (err) {
    tests.push({ name: 'Fatal Error', pass: false, detail: String(err && err.stack ? err.stack : err) });
  }

  var pre = document.createElement('pre');
  pre.id = 'BACKEND_TEST_RESULTS';
  pre.textContent = JSON.stringify(tests);
  document.body.appendChild(pre);
})();
</script>
</body></html>
"""

os.makedirs('scratch', exist_ok=True)
test_file = os.path.abspath('scratch/test_backend_harness.html')
with open(test_file, 'w', encoding='utf-8') as f:
    f.write(harness_html)

file_url = 'file:///' + test_file.replace('\\', '/')
edge_path = r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
res = subprocess.run([edge_path, '--headless', '--disable-gpu', '--dump-dom', file_url], capture_output=True, text=True, encoding='utf-8', timeout=30)

m = re.search(r'<pre id="BACKEND_TEST_RESULTS">(.*?)</pre>', res.stdout, re.S)
if not m:
    print('FAILED: BACKEND_TEST_RESULTS not found. stdout len:', len(res.stdout), 'stderr:', res.stderr[:300])
    sys.exit(1)

results = json.loads(m.group(1))
failed = 0
for r in results:
    tag = 'PASS' if r['pass'] else 'FAIL'
    print(f"  [{tag}] {r['name']} ({r['detail']})")
    if not r['pass']:
        failed += 1

if failed > 0:
    sys.exit(1)
print('ALL BACKEND DAILY MONITOR, LEAVE, CLOCK-IN & TIMESHEET TESTS PASSED!')
