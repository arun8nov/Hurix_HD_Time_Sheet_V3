import os
import subprocess
import sys

with open('full_compiled.html', 'r', encoding='utf-8') as f:
    html = f.read()

test_script = r"""
<script>
window.__captured_errors = [];
window.onerror = function(msg, url, line, col, err) {
  window.__captured_errors.push(String(msg) + ' @' + line + ':' + col);
};

window.addEventListener('DOMContentLoaded', function() {
  var results = [];
  function check(name, cond, detail) {
    results.push({ name: name, pass: Boolean(cond), detail: detail || '' });
  }

  try {
    // Prepare deterministic 5-resource dataset with 2 dates of daily_records
    var emp1Day1 = { date: '2026-12-01', shift_type: 'General', shift_status: 'CLOSED', attendance_status: 'Present', shift_start_time: '09:00:00.000', shift_end_time: '18:00:00.000', net_shift_hours: 8, leave_hours: 0, days_worked: 1, days_leave: 0, total_task_hours: 7, tasks_count: 1, tasks: [{ client: 'Hurix', project: 'HDS', activity: 'Production', duration: 7 }], activity_breakdown: { 'Production': 7 } };
    var emp1Day2 = { date: '2026-12-02', shift_type: 'General', shift_status: 'OPEN', attendance_status: 'Present', shift_start_time: '09:00:00.000', shift_end_time: '', net_shift_hours: 8, leave_hours: 0, days_worked: 1, days_leave: 0, total_task_hours: 8, tasks_count: 1, tasks: [{ client: 'Hurix', project: 'HDS', activity: 'Production', duration: 8 }], activity_breakdown: { 'Production': 8 } };

    var emp2Day1 = { date: '2026-12-01', shift_type: '1st', shift_status: 'NOT_CLOCKED_IN', attendance_status: 'Absent', shift_start_time: '', shift_end_time: '', net_shift_hours: 0, leave_hours: 0, days_worked: 0, days_leave: 0, total_task_hours: 0, tasks_count: 0, tasks: [], activity_breakdown: {} };
    var emp2Day2 = { date: '2026-12-02', shift_type: '1st', shift_status: 'CLOSED', attendance_status: 'Present', shift_start_time: '06:00:00.000', shift_end_time: '15:00:00.000', net_shift_hours: 8, leave_hours: 0, days_worked: 1, days_leave: 0, total_task_hours: 6, tasks_count: 2, tasks: [], activity_breakdown: { 'Support': 4, 'Idle': 2 } };

    var emp3Day2 = { date: '2026-12-02', shift_type: 'General', shift_status: 'NOT_CLOCKED_IN', attendance_status: 'PL', shift_start_time: '', shift_end_time: '', net_shift_hours: 0, leave_hours: 8, days_worked: 0, days_leave: 1, total_task_hours: 0, tasks_count: 0, tasks: [], activity_breakdown: {} };
    var emp4Day2 = { date: '2026-12-02', shift_type: 'General', shift_status: 'NOT_CLOCKED_IN', attendance_status: 'Absent', shift_start_time: '', shift_end_time: '', net_shift_hours: 0, leave_hours: 0, days_worked: 0, days_leave: 0, total_task_hours: 0, tasks_count: 0, tasks: [], activity_breakdown: {} };
    var emp5Day2 = { date: '2026-12-02', shift_type: 'General', shift_status: 'WO', attendance_status: 'WO', shift_start_time: '', shift_end_time: '', net_shift_hours: 0, leave_hours: 0, days_worked: 0, days_leave: 0, total_task_hours: 0, tasks_count: 0, tasks: [], activity_breakdown: {} };

    var mockPayload = {
      success: true,
      period: 'day',
      targetDate: '2026-12-02',
      dateRange: { start: '2026-12-01', end: '2026-12-02' },
      filters: { clients: ['Hurix'], projects: ['HDS'], teams: ['Annotation', 'Quality', 'Operations'], shifts: ['General', '1st'] },
      summary: {
        totalEmployees: 5, clockedInCount: 2, clockedInOpenCount: 1, completedShiftCount: 1, notClockedInCount: 1,
        timesheetSubmittedCount: 1, timesheetNotSubmittedCount: 1, timesheetIncompleteCount: 1,
        leaveCount: 1, totalLeaveHours: 8,
        totalShiftHours: 16, availableProductiveHours: 14, totalAvailableProductionHours: 14,
        productionHours: 10, productionUtilizationPct: 71.4, totalNonProdHours: 2,
        meetingHours: 0, trainingHours: 0, idleHours: 2, downTimeHours: 0,
        totalLoggedHours: 12, ulCount: 0, plCount: 1, hlCount: 0, permCount: 0, totalPermissionHours: 0
      },
      activityBreakdown: {},
      clientBreakdown: [],
      projectBreakdown: [],
      summaryTable: { rows: [], total: {} },
      employeeStatusList: [
        Object.assign({ emp_id: 'EMP1', emp_name: 'Arun Prakash', email: 'arun@hurix.com', app_role: 'Admin', team: 'Annotation', primary_client: 'Hurix', primary_project: 'HDS', target_date: '2026-12-02', daily_records: { '2026-12-01': emp1Day1, '2026-12-02': emp1Day2 } }, emp1Day2),
        Object.assign({ emp_id: 'EMP2', emp_name: 'Logesh G', email: 'logesh@hurix.com', app_role: 'User', team: 'Quality', primary_client: 'Hurix', primary_project: 'HDS', target_date: '2026-12-02', daily_records: { '2026-12-01': emp2Day1, '2026-12-02': emp2Day2 } }, emp2Day2),
        Object.assign({ emp_id: 'EMP3', emp_name: 'Priya Nair', email: 'priya@hurix.com', app_role: 'Team Lead', team: 'Annotation', primary_client: 'Hurix', primary_project: 'HDS', target_date: '2026-12-02', daily_records: { '2026-12-02': emp3Day2 } }, emp3Day2),
        Object.assign({ emp_id: 'EMP4', emp_name: 'Karthik M', email: 'karthik@hurix.com', app_role: 'User', team: 'Operations', primary_client: 'Hurix', primary_project: 'HDS', target_date: '2026-12-02', daily_records: { '2026-12-02': emp4Day2 } }, emp4Day2),
        Object.assign({ emp_id: 'EMP5', emp_name: 'Divya S', email: 'divya@hurix.com', app_role: 'User', team: 'Quality', primary_client: 'Hurix', primary_project: 'HDS', target_date: '2026-12-02', daily_records: { '2026-12-02': emp5Day2 } }, emp5Day2)
      ],
      leaveQueue: []
    };

    window.adminDataCache = mockPayload;
    renderAdminDashboard(mockPayload);

    var staffBodyHtmlAfterRender = (document.getElementById('adminStaffTableBody') || {}).innerHTML || '';
    function visibleNames() {
      return currentDisplayedRosterList.map(function(e) { return e.emp_id; }).join(',');
    }
    var countBadge = document.getElementById('rosterResourceCountBadge');
    var kpiBadge = document.getElementById('rosterKpiActiveBadge');
    var kpiSnapshotBefore = Array.prototype.map.call(document.querySelectorAll('[data-kpi-card]'), function(el) { return el.textContent.replace(/\s+/g, ' ').trim(); }).join(' || ');

    check('Initial count badge', countBadge && countBadge.textContent === 'Showing 5 of 5 Resources', (countBadge && countBadge.textContent) + ' :: body=' + staffBodyHtmlAfterRender.slice(0, 200));
    check('Role & Team dropdown populated', document.getElementById('rosterFilterTeam').options.length === 4 && document.getElementById('rosterFilterRole').options.length === 4, 'teams=' + document.getElementById('rosterFilterTeam').options.length + ' roles=' + document.getElementById('rosterFilterRole').options.length);
    var notClockedVal = (document.getElementById('adminNotClockedInVal') || {}).textContent || '';
    var kpiOrder = Array.prototype.map.call(document.querySelectorAll('[data-kpi-card]'), function(el) { return el.getAttribute('data-kpi-card'); }).join(',');
    check('Not Clocked In KPI rendered next to Active/In', notClockedVal.trim() === '1' && kpiOrder.indexOf('ACTIVE_IN,NOT_CLOCKED_IN,ON_LEAVE') !== -1, 'val=' + notClockedVal.trim() + ' order=' + kpiOrder);
    check('Breakdown section removed', !document.getElementById('activityBreakdownContainer') && !document.getElementById('clientBreakdownTableBody') && !document.getElementById('projectBreakdownTableBody'), 'removed=' + (!document.getElementById('activityBreakdownContainer')));
    check('Clock-In & Timesheet Monitoring Strip counts rendered',
      document.getElementById('monClockedInCount').textContent === '2' &&
      document.getElementById('monClockedInOpenCount').textContent === '1' &&
      document.getElementById('monCompletedCount').textContent === '1' &&
      document.getElementById('monNotClockedInCount').textContent === '1' &&
      document.getElementById('monTsSubmittedCount').textContent === '1' &&
      document.getElementById('monTsIncompleteCount').textContent === '1' &&
      document.getElementById('monTsNotSubmittedCount').textContent === '1',
      'in=' + document.getElementById('monClockedInCount').textContent +
      ' open=' + document.getElementById('monClockedInOpenCount').textContent +
      ' comp=' + document.getElementById('monCompletedCount').textContent +
      ' notIn=' + document.getElementById('monNotClockedInCount').textContent +
      ' tsSub=' + document.getElementById('monTsSubmittedCount').textContent +
      ' tsInc=' + document.getElementById('monTsIncompleteCount').textContent +
      ' tsNot=' + document.getElementById('monTsNotSubmittedCount').textContent);

    // 1. Clock-In filter
    document.getElementById('rosterFilterClockIn').value = 'CLOCKED_IN';
    applyRosterDynamicFilters();
    check('Filter Clocked-In', visibleNames() === 'EMP1,EMP2' && countBadge.textContent === 'Showing 2 of 5 Resources', visibleNames());

    // 2. Simultaneous Clock-In + Not Clocked-Out
    document.getElementById('rosterFilterClockOut').value = 'NOT_CLOCKED_OUT';
    applyRosterDynamicFilters();
    check('Clocked-In + Not Clocked-Out', visibleNames() === 'EMP1', visibleNames());

    // 3. Clocked-Out only
    clearRosterDynamicFilters();
    document.getElementById('rosterFilterClockOut').value = 'CLOCKED_OUT';
    applyRosterDynamicFilters();
    check('Filter Clocked-Out', visibleNames() === 'EMP2', visibleNames());

    // 4. Not Clocked-In
    clearRosterDynamicFilters();
    document.getElementById('rosterFilterClockIn').value = 'NOT_CLOCKED_IN';
    applyRosterDynamicFilters();
    check('Filter Not Clocked-In', visibleNames() === 'EMP3,EMP4,EMP5', visibleNames());

    // 5. Team + Role + Attendance simultaneously
    clearRosterDynamicFilters();
    document.getElementById('rosterFilterTeam').value = 'Quality';
    document.getElementById('rosterFilterRole').value = 'User';
    document.getElementById('rosterFilterAttendance').value = 'WO';
    applyRosterDynamicFilters();
    check('Team + Role + WO', visibleNames() === 'EMP5', visibleNames());

    // 6. Attendance filters: PL, LEAVE, ABSENT, PRESENT
    clearRosterDynamicFilters();
    document.getElementById('rosterFilterAttendance').value = 'PL';
    applyRosterDynamicFilters();
    check('Attendance PL', visibleNames() === 'EMP3', visibleNames());

    document.getElementById('rosterFilterAttendance').value = 'LEAVE';
    applyRosterDynamicFilters();
    check('Attendance LEAVE', visibleNames() === 'EMP3', visibleNames());

    document.getElementById('rosterFilterAttendance').value = 'ABSENT';
    applyRosterDynamicFilters();
    check('Attendance ABSENT', visibleNames() === 'EMP4', visibleNames());

    document.getElementById('rosterFilterAttendance').value = 'PRESENT';
    applyRosterDynamicFilters();
    check('Attendance PRESENT', visibleNames() === 'EMP1,EMP2', visibleNames());

    // 7. Search by Name, Emp ID, Email
    clearRosterDynamicFilters();
    document.getElementById('rosterSearchInput').value = 'logesh@hurix.com';
    onRosterSearchInput();
    check('Search by Email', visibleNames() === 'EMP2', visibleNames());

    document.getElementById('rosterSearchInput').value = 'EMP4';
    onRosterSearchInput();
    check('Search by ID', visibleNames() === 'EMP4', visibleNames());

    document.getElementById('rosterSearchInput').value = 'priya';
    onRosterSearchInput();
    check('Search by Name', visibleNames() === 'EMP3', visibleNames());

    // 8. Date Filter projection from daily_records (2026-12-01: EMP1 was CLOSED/Clocked-Out, EMP2 was Absent)
    clearRosterDynamicFilters();
    document.getElementById('rosterFilterDate').value = '2026-12-01';
    onRosterDateFilterChange();
    document.getElementById('rosterFilterClockOut').value = 'CLOCKED_OUT';
    applyRosterDynamicFilters();
    check('Date filter 2026-12-01 + Clocked-Out', visibleNames() === 'EMP1', visibleNames());

    document.getElementById('rosterFilterClockOut').value = 'ALL';
    document.getElementById('rosterFilterAttendance').value = 'ABSENT';
    applyRosterDynamicFilters();
    check('Date filter 2026-12-01 + Absent', visibleNames() === 'EMP2', visibleNames());

    // 9. KPI Drill-Down + Further Filter inside Drill-Down
    clearRosterDynamicFilters();
    toggleKpiDrilldown('ACTIVE_IN');
    check('KPI ACTIVE_IN active', !kpiBadge.classList.contains('d-none') && visibleNames() === 'EMP1,EMP2', visibleNames());

    document.getElementById('rosterFilterTeam').value = 'Annotation';
    applyRosterDynamicFilters();
    check('KPI ACTIVE_IN + Team Annotation', visibleNames() === 'EMP1', visibleNames());

    clearRosterDynamicFilters();
    toggleKpiDrilldown('NOT_CLOCKED_IN');
    check('KPI NOT_CLOCKED_IN', visibleNames() === 'EMP4', visibleNames());

    toggleKpiDrilldown('CLOCKED_IN_OPEN');
    check('Monitoring Pill CLOCKED_IN_OPEN (In - Not Out)', visibleNames() === 'EMP1', visibleNames());

    toggleKpiDrilldown('COMPLETED');
    check('Monitoring Pill COMPLETED', visibleNames() === 'EMP2', visibleNames());

    toggleKpiDrilldown('TS_SUBMITTED');
    check('Monitoring Pill TS_SUBMITTED', visibleNames() === 'EMP1', visibleNames());

    toggleKpiDrilldown('TS_INCOMPLETE');
    check('Monitoring Pill TS_INCOMPLETE', visibleNames() === 'EMP2', visibleNames());

    toggleKpiDrilldown('TS_NOT_SUBMITTED');
    check('Monitoring Pill TS_NOT_SUBMITTED (unsubmitted visible)', visibleNames() === 'EMP4', visibleNames());

    clearRosterDynamicFilters();
    document.getElementById('rosterFilterTimesheet').value = 'INCOMPLETE';
    applyRosterDynamicFilters();
    check('Timesheet Filter Dropdown INCOMPLETE', visibleNames() === 'EMP2', visibleNames());

    clearRosterDynamicFilters();
    document.getElementById('rosterFilterTeam').value = 'Quality';
    applyRosterDynamicFilters();
    check('Monitoring Strip updates Team-wise (Quality: Completed=1, TS_Incomplete=1)',
      document.getElementById('monCompletedCount').textContent === '1' &&
      document.getElementById('monTsIncompleteCount').textContent === '1' &&
      document.getElementById('monClockedInOpenCount').textContent === '0',
      'comp=' + document.getElementById('monCompletedCount').textContent + ' tsInc=' + document.getElementById('monTsIncompleteCount').textContent);

    clearRosterDynamicFilters();
    toggleKpiDrilldown('NON_PROD');
    check('KPI NON_PROD', visibleNames() === 'EMP2', visibleNames());

    toggleKpiDrilldown('ON_LEAVE');
    document.getElementById('rosterFilterAttendance').value = 'PL';
    applyRosterDynamicFilters();
    check('KPI ON_LEAVE + Attendance PL', visibleNames() === 'EMP3', visibleNames());

    clearRosterDynamicFilters();
    check('Clear Filters resets all + KPI', kpiBadge.classList.contains('d-none') && visibleNames() === 'EMP1,EMP2,EMP3,EMP4,EMP5' && countBadge.textContent === 'Showing 5 of 5 Resources', visibleNames() + ' | ' + countBadge.textContent);

    var kpiSnapshotAfter = Array.prototype.map.call(document.querySelectorAll('[data-kpi-card]'), function(el) { return el.textContent.replace(/\s+/g, ' ').trim(); }).join(' || ');
    check('KPI cards unaffected', kpiSnapshotBefore === kpiSnapshotAfter && kpiSnapshotBefore.indexOf('5') !== -1, 'len=' + kpiSnapshotBefore.length);
  } catch (e) {
    results.push({ name: 'Uncaught test error', pass: false, detail: String(e && e.stack ? e.stack : e) });
  }

  var pre = document.createElement('pre');
  pre.id = 'ROSTER_TEST_RESULTS';
  pre.textContent = JSON.stringify({ errors: window.__captured_errors, results: results });
  document.body.appendChild(pre);
});
</script>
"""

html_with_test = html.replace('</body>', test_script + '\n</body>')
os.makedirs('scratch', exist_ok=True)
test_file = os.path.abspath('scratch/test_roster_dom_run.html')
with open(test_file, 'w', encoding='utf-8') as f:
    f.write(html_with_test)

file_url = 'file:///' + test_file.replace('\\', '/')
edge_path = r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
res = subprocess.run([edge_path, '--headless', '--disable-gpu', '--dump-dom', file_url], capture_output=True, text=True, encoding='utf-8', timeout=45)
out = res.stdout

import re, json
m = re.search(r'<pre id="ROSTER_TEST_RESULTS">(.*?)</pre>', out, re.S)
if not m:
    print('FAILED: ROSTER_TEST_RESULTS element not found in DOM output. stdout len:', len(out))
    sys.exit(1)

payload = json.loads(m.group(1))
print('Captured window.onerror:', payload['errors'])
failed = 0
for r in payload['results']:
    status = 'PASS' if r['pass'] else 'FAIL'
    print(f"  [{status}] {r['name']} ({r['detail']})")
    if not r['pass']:
        failed += 1

if payload['errors'] or failed > 0:
    sys.exit(1)
print('ALL DYNAMIC ROSTER & KPI DRILL-DOWN DOM TESTS PASSED!')
