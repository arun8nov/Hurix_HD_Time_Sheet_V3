import os
import re
import subprocess

def compile_app():
    with open('Index.html', 'r', encoding='utf-8') as f:
        content = f.read()

    def replace_include(match):
        filename = match.group(1).strip()
        if not filename.endswith('.html'):
            filename += '.html'
        if os.path.exists(filename):
            with open(filename, 'r', encoding='utf-8') as inc_f:
                return inc_f.read()
        return f'<!-- Include {filename} not found -->'

    compiled = re.sub(r'<\?!=?\s*include\(["\']([^"\']+)["\']\);?\s*\?>', replace_include, content)

    # In mock/offline mode, provide a mock google.script.run so UI scripts run smoothly
    mock_script = """
<script>
window.google = window.google || {};
window.google.script = window.google.script || {};
window.google.script.run = {
  withSuccessHandler: function(fn) {
    this._success = fn;
    return this;
  },
  withFailureHandler: function(fn) {
    this._failure = fn;
    return this;
  },
  getInitialAppData: function() {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success({
        authenticated: true,
        user: { emp_id: 'CC1778', emp_name: 'Arunprakash B', email: 'arun@example.com', app_role: 'Admin', team: 'Annotation', default_shift: 'General' },
        activeShift: { shift_type: 'General', shift_status: 'OPEN', shift_start_time: '09:00:00', attendance_status: 'Present', total_break_minutes: 60, total_shift_hours: 0 },
        clientMaster: [
          { client_name: 'iMerit', project_name: 'AMBALL' },
          { client_name: 'Hurix', project_name: 'Content QA' }
        ]
      });
    }, 10);
  },
  getActiveUserShiftState: function(empId) {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success({
        shift_type: 'General',
        shift_status: 'OPEN',
        shift_start_time: '09:00:00',
        attendance_status: 'Present',
        total_break_minutes: 60,
        total_shift_hours: 0
      });
    }, 10);
  },
  clockInUser: function(payload) {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success({
        success: true,
        shift_type: payload.shift_type || 'General',
        shift_status: 'OPEN',
        shift_start_time: '09:00:00',
        attendance_status: 'Present',
        total_break_minutes: 60,
        total_shift_hours: 0
      });
    }, 10);
  },
  saveUserTodayShift: function(payload) {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success({
        success: true,
        shift_type: payload.shift_type || 'General',
        shift_status: 'OPEN',
        shift_start_time: '09:00:00',
        attendance_status: 'Present',
        total_break_minutes: 60,
        total_shift_hours: 0
      });
    }, 10);
  },
  getClientMasterData: function() {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success([
        { client_name: 'iMerit', project_name: 'AMBALL' },
        { client_name: 'Hurix', project_name: 'Content QA' }
      ]);
    }, 10);
  },
  refreshUserProfile: function(id) {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success({ success: true, user: { emp_id: 'CC1778', is_active: true } });
    }, 10);
  },
  getUserAssignedProjects: function() {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success([]);
    }, 10);
  },
  getUserTodayTasks: function() {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success([]);
    }, 10);
  },
  getMissingTimesheetDates: function(empId) {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success([]);
    }, 10);
  },
  checkMissingTimesheetNotifications: function() {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success({ hasMissing: false });
    }, 10);
  },
  getAdminDashboardData: function(filters) {
    var self = this;
    setTimeout(function() {
      if (self._success) self._success({
        success: true,
        summary: {
          totalEmployees: 25,
          clockedInCount: 18,
          leaveCount: 2,
          totalLeaveHours: 16,
          totalShiftHours: 144,
          totalLoggedHours: 130,
          productionHours: 95,
          supportHours: 12,
          totalAvailableProductionHours: 144,
          productionUtilizationPct: 65.97,
          meetingHours: 10,
          trainingHours: 8,
          downtimeIdleHours: 5
        },
        employeeStatusList: [
          { emp_id: 'HD1002', emp_name: 'John Doe', team: 'Annotation', shift_type: 'General', shift_status: 'OPEN', attendance_status: 'Present', net_shift_hours: 8, leave_hours: 0, total_task_hours: 7.5, tasks: [] }
        ],
        summaryTable: { rows: [], total: {} }
      });
    }, 10);
  }
};
</script>
"""
    compiled = compiled.replace('</head>', mock_script + '\n</head>')

    with open('full_compiled.html', 'w', encoding='utf-8') as out_f:
        out_f.write(compiled)
    print("Compiled full_compiled.html successfully.")

compile_app()

