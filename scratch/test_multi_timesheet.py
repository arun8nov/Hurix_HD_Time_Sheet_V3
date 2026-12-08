import os
import json
import re
import subprocess
import tempfile

with open('Code.gs', 'r', encoding='utf-8') as f:
    code_gs = f.read()

with open('full_compiled.html', 'r', encoding='utf-8') as f:
    compiled_html = f.read()

# Replace external Bootstrap/FontAwesome CDN script/link tags so offline Edge doesn't hang waiting on network
compiled_offline = re.sub(r'<link[^>]+https?://[^>]+>', '', compiled_html)
compiled_offline = re.sub(r'<script[^>]+https?://[^>]+></script>', '', compiled_offline)

test_js = r"""
<script>
window.__alerts = [];
window.alert = function(m) { window.__alerts.push(String(m)); };
window.confirm = function() { return true; };
window.bootstrap = window.bootstrap || {
  Modal: {
    getOrCreateInstance: function() { return { show: function(){}, hide: function(){} }; },
    getInstance: function() { return { hide: function(){} }; }
  }
};
</script>
"""

backend_runner_js = r"""
<script>
// Evaluate Code.gs inside an isolated iframe window or cleanly BEFORE DOMContentLoaded fires
(function() {
  var __sheets = {};
  function coerceSheetCell(v) {
    if (v instanceof Date) return new Date(v.getTime());
    if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) {
      var p = v.split('-');
      return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 0, 0, 0);
    }
    return v;
  }
  function makeSheet(name, rows) {
    var data = rows ? rows.map(function(r) { return r.map(coerceSheetCell); }) : [];
    return {
      _name: name,
      _data: data,
      getName: function() { return name; },
      getLastRow: function() { return this._data.length; },
      getLastColumn: function() { return this._data.length > 0 ? this._data[0].length : 0; },
      getMaxColumns: function() { return Math.max(20, this.getLastColumn()); },
      insertColumnsAfter: function() {},
      deleteRow: function(row) { if (row >= 1 && row <= this._data.length) this._data.splice(row - 1, 1); },
      deleteColumns: function(col, count) {
        for (var r = 0; r < this._data.length; r++) {
          if (col - 1 < this._data[r].length) this._data[r].splice(col - 1, count);
        }
      },
      clearContents: function() { this._data = []; },
      appendRow: function(arr) { this._data.push(arr.map(coerceSheetCell)); },
      getDataRange: function() {
        var self = this;
        return {
          getValues: function() { return self._data.map(function(r) { return r.slice(); }); },
          getDisplayValues: function() { return self._data.map(function(r) { return r.map(function(v) { return v === null || v === undefined ? '' : String(v); }); }); },
          setValues: function(vals) { self._data = vals.map(function(r) { return r.map(coerceSheetCell); }); }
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
              var ti = row - 1 + r;
              if (ti < self._data.length) {
                for (var c = 0; c < cCount; c++) self._data[ti][col - 1 + c] = '';
              }
            }
          },
          getValues: function() {
            var out = [];
            for (var r = 0; r < rCount; r++) {
              var src = self._data[row - 1 + r] || [];
              var rowOut = [];
              for (var c = 0; c < cCount; c++) rowOut.push(src[col - 1 + c] !== undefined ? src[col - 1 + c] : '');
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
            self._data[row - 1][col - 1] = coerceSheetCell(val);
          },
          setValues: function(vals) {
            for (var r = 0; r < vals.length; r++) {
              var ti = row - 1 + r;
              while (self._data.length <= ti) self._data.push([]);
              for (var c = 0; c < vals[r].length; c++) self._data[ti][col - 1 + c] = coerceSheetCell(vals[r][c]);
            }
          }
        };
      }
    };
  }

  var __ss = {
    getSpreadsheetTimeZone: function() { return 'Asia/Kolkata'; },
    getUrl: function() { return 'https://docs.google.com/mock'; },
    getSheetByName: function(n) { return __sheets[n] || null; },
    insertSheet: function(n) { __sheets[n] = makeSheet(n, []); return __sheets[n]; }
  };

  var srv = {
    SpreadsheetApp: {
      getActiveSpreadsheet: function() { return __ss; },
      openById: function() { return __ss; },
      flush: function() {}
    },
    Session: {
      getScriptTimeZone: function() { return 'Asia/Kolkata'; },
      getActiveUser: function() { return { getEmail: function() { return 'admin@hurix.ai'; } }; }
    },
    LockService: {
      getScriptLock: function() { return { waitLock: function() {}, releaseLock: function() {} }; }
    },
    Utilities: {
      formatDate: function(dt, tz, fmt) {
        var d = dt instanceof Date ? dt : new Date(dt);
        var p = function(n) { return n < 10 ? '0' + n : '' + n; };
        var pm = function(n) { return n < 10 ? '00' + n : (n < 100 ? '0' + n : '' + n); };
        if (fmt === 'yyyy-MM-dd') return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
        if (fmt === 'yyyy-MM-dd HH:mm:ss') return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes()) + ':' + p(d.getSeconds());
        if (fmt === 'HH:mm:ss.SSS') return p(d.getHours()) + ':' + p(d.getMinutes()) + ':' + p(d.getSeconds()) + '.' + pm(d.getMilliseconds());
        return d.toISOString();
      }
    },
    Logger: { log: function() {} }
  };

  __sheets['User_Master'] = makeSheet('User_Master', [
    ['emp_id', 'email', 'password', 'emp_name', 'default_client', 'default_project', 'app_role', 'is_active', 'team', 'work_mode', 'job_designation', 'default_shift'],
    ['CC1770', 'user1@hurix.ai', 'Hurix@123', 'Logesh G', 'iMerit', 'Pravah', 'User', true, 'Annotation', 'Office', 'Associates', 'General'],
    ['CC1778', 'admin@hurix.ai', 'Hurix@123', 'Arun B', 'iMerit', 'Pravah', 'Management Admin', true, 'Management', 'Office', 'Admin', 'General']
  ]);
  __sheets['Client_Project_Master'] = makeSheet('Client_Project_Master', [
    ['client_name', 'project_name', 'activity_type', 'aht_minutes', 'is_billable', 'is_active', 'notes'],
    ['iMerit', 'Pravah', 'Production', 0, true, true, ''],
    ['Hurix', 'HDS', 'Production', 0, true, true, ''],
    ['Innodata', 'LLM', 'Production', 0, true, true, '']
  ]);
  __sheets['Attendance_Shift_Logs'] = makeSheet('Attendance_Shift_Logs', [
    ['log_id', 'date', 'emp_id', 'emp_name', 'attendance_status', 'permission_hours', 'shift_start_time', 'shift_end_time', 'total_shift_hours', 'shrinkage_hours', 'proof_url', 'shift_status', 'created_at', 'total_break_minutes', 'active_client', 'active_project', 'shift_type', 'leave_hours', 'user_remarks']
  ]);
  __sheets['Project_Task_Logs'] = makeSheet('Project_Task_Logs', [
    ['task_log_id', 'log_id', 'date', 'emp_id', 'emp_name', 'email', 'active_client', 'active_project', 'activity_type', 'actual_worked_hours', 'attendance_status', 'leave_hours', 'user_remarks', 'created_at'],
    // Simulate trailing empty pre-formatted Google Sheet rows that must not hide or break 2nd+ entries
    ['', '', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['', '', '', '', '', '', '', '', '', '', '', '', '', '']
  ]);

  var fnBody = 'with (srv) {\n' + __CODE_GS_PLACEHOLDER__ + '\n; return { logTaskEntry: logTaskEntry, getUserTodayTasks: getUserTodayTasks, getActiveUserShiftState: getActiveUserShiftState, getClientMasterData: getClientMasterData, clockInUser: clockInUser, runDailyAttendanceAndTimesheetMonitor: runDailyAttendanceAndTimesheetMonitor, getAdminDashboardData: getAdminDashboardData, syncExternalDailySummaryRecords: syncExternalDailySummaryRecords, deleteTaskLog: deleteTaskLog, refreshUserProfile: refreshUserProfile, getInitialAppData: getInitialAppData, getMissingTimesheetDates: getMissingTimesheetDates }; }';
  window.__srv = (new Function('srv', fnBody))(srv);
  window.__sheetsRef = __sheets;

  function makeRunner(succ, fail) {
    var runner = {
      withSuccessHandler: function(fn) { return makeRunner(fn, fail); },
      withFailureHandler: function(fn) { return makeRunner(succ, fn); }
    };
    Object.keys(window.__srv).forEach(function(fnName) {
      runner[fnName] = function() {
        var args = Array.prototype.slice.call(arguments);
        try {
          var res = window.__srv[fnName].apply(null, args);
          if (succ) succ(JSON.parse(JSON.stringify(res)));
        } catch (e) {
          if (fail) fail(e);
        }
      };
    });
    return runner;
  }
  window.google = { script: { run: makeRunner(null, null) } };
})();

window.addEventListener('DOMContentLoaded', function() {
  var tests = [];
  function check(name, cond, detail) {
    tests.push({ name: name, pass: !!cond, detail: detail !== undefined ? String(detail) : '' });
  }
  try {
    var todayIso = getLocalTodayIso();
    window.__srv.runDailyAttendanceAndTimesheetMonitor(todayIso);
    window.__srv.clockInUser({ emp_id: 'CC1770', email: 'user1@hurix.ai', shift_type: 'General' });

    currentUser = { emp_id: 'CC1770', email: 'user1@hurix.ai', emp_name: 'Logesh G', default_client: 'iMerit', default_project: 'Pravah', default_shift: 'General', app_role: 'User' };
    activeShiftState = window.__srv.getActiveUserShiftState('CC1770');
    clientMasterData = window.__srv.getClientMasterData();
    populateClientDropdowns();
    reloadUserTasks(true);

    // 1st submission via DOM
    document.getElementById('taskProjectSelect').value = 'Pravah';
    onTaskProjectChange();
    document.getElementById('taskActivitySelect').value = 'Production';
    document.getElementById('taskHoursWorkedInput').value = '3.5';
    document.getElementById('taskRemarksInput').value = 'Task 1';
    handleTaskSubmit({ preventDefault: function(){} });

    check('1st submit adds 1 row', userTasksCache.length === 1 && document.querySelectorAll('#userTasksTableBody tr').length === 1, 'len=' + userTasksCache.length);

    // 2nd submission via DOM (different project)
    document.getElementById('taskProjectSelect').value = 'HDS';
    onTaskProjectChange();
    document.getElementById('taskActivitySelect').value = 'Support';
    document.getElementById('taskHoursWorkedInput').value = '2.5';
    document.getElementById('taskRemarksInput').value = 'Task 2';
    handleTaskSubmit({ preventDefault: function(){} });

    check('2nd submit adds 2nd row', userTasksCache.length === 2 && document.querySelectorAll('#userTasksTableBody tr').length === 2 && document.getElementById('userTotalHoursLogged').textContent === '6.00', 'alerts=' + JSON.stringify(window.__alerts) + ' tasks=' + JSON.stringify(userTasksCache.map(function(x){return [x.task_log_id, x.active_project, x.actual_worked_hours];})));

    // 3rd submission via DOM (same project as 1st)
    document.getElementById('taskProjectSelect').value = 'Pravah';
    onTaskProjectChange();
    document.getElementById('taskActivitySelect').value = 'Internal Meeting';
    document.getElementById('taskHoursWorkedInput').value = '2.0';
    document.getElementById('taskRemarksInput').value = 'Task 3';
    handleTaskSubmit({ preventDefault: function(){} });

    check('3rd submit adds 3rd row cleanly ignoring trailing blank rows', userTasksCache.length === 3 && document.getElementById('userTotalHoursLogged').textContent === '8.00' && document.getElementById('userTotalTasksLogged').textContent === '3', 'len=' + userTasksCache.length);

    // Check Admin dashboard total, proportional HC split & single-project filter behavior
    var admAll = window.__srv.getAdminDashboardData({ date: todayIso, period: 'day' });
    var totRow = admAll.summaryTable.total;
    var hdsRow = admAll.summaryTable.rows.find(function(r) { return r.projectName.indexOf('HDS') !== -1; });
    check('Summary Table splits HC proportionally across Pravah (Prod/Meet 5.5h) & HDS (Support 2.5h) without double-counting',
      admAll.success && Math.abs((totRow.prodHeadCount + totRow.supportHeadCount) - 1.0) < 0.02 && totRow.totalAvailableProdHrs === 5.5 && totRow.activeProductionHrs === 3.5 && hdsRow && hdsRow.supportHeadCount === 0.31,
      'totProdHC=' + totRow.prodHeadCount + ', totSuppHC=' + totRow.supportHeadCount + ', totAvail=' + totRow.totalAvailableProdHrs + ', hdsSupp=' + (hdsRow ? hdsRow.supportHeadCount : 'none'));

    var admFilteredHds = window.__srv.getAdminDashboardData({ date: todayIso, period: 'day', project: 'HDS' });
    var empHds = admFilteredHds.employeeStatusList[0];
    check('Filtering to HDS still shows SUBMITTED (full 8h logged across projects)',
      admFilteredHds.success && empHds && empHds.timesheet_status === 'SUBMITTED',
      empHds ? (empHds.timesheet_status + ': ' + empHds.timesheet_reason) : 'missing');
  } catch (err) {
    tests.push({ name: 'Fatal Error', pass: false, detail: String(err && err.stack ? err.stack : err) });
  }

  var pre = document.createElement('pre');
  pre.id = 'MULTI_TASK_RESULTS';
  pre.textContent = JSON.stringify(tests);
  document.body.appendChild(pre);
});
</script>
"""

escaped_gs = json.dumps(code_gs)
injected_head = test_js
injected_body = backend_runner_js.replace('__CODE_GS_PLACEHOLDER__', escaped_gs)
html_out = compiled_offline.replace('<head>', '<head>' + injected_head).replace('</body>', injected_body + '\n</body>')
with open('scratch/test_multi_task_run.html', 'w', encoding='utf-8') as f:
    f.write(html_out)

url = 'file:///' + os.path.abspath('scratch/test_multi_task_run.html').replace('\\', '/')
edge = r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
with tempfile.TemporaryDirectory(dir='scratch') as prof:
    res = subprocess.run([edge, '--headless=new', '--disable-gpu', f'--user-data-dir={prof}', '--dump-dom', url], capture_output=True, text=True, encoding='utf-8', timeout=30)

m = re.search(r'<pre id="MULTI_TASK_RESULTS">(.*?)</pre>', res.stdout, re.S)
if not m:
    print('FAILED TO FIND RESULTS')
    print(res.stdout[-1500:])
    raise SystemExit(1)

results = json.loads(m.group(1))
failed = 0
for r in results:
    status = 'PASS' if r['pass'] else 'FAIL'
    if not r['pass']:
        failed += 1
    print(f'  [{status}] {r["name"]} ({r["detail"]})')
if failed:
    raise SystemExit(1)
print('ALL MULTI-TIMESHEET UI + BACKEND TESTS PASSED!')
