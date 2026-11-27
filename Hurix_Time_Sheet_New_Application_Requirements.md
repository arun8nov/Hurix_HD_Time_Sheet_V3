# Hurix Digital Attendance & Productivity Application
## Management Requirements Brief

**Prepared:** 10 November 2026  
**Purpose:** Define the business and operational requirements for a new application build based on the existing Hurix Digital Attendance & Productivity Hub project.  
**Source review:** Existing Apps Script application files and README. This is a requirements brief, not a technical design or an implementation audit.

## 1. Executive summary

Hurix needs a secure, dependable application for employee attendance, shift tracking, leave and permission capture, work activity logging, and manager reporting. The current project already describes and partially implements these capabilities using Google Apps Script, Google Sheets, and Google Drive. A new build should preserve the established operating rules while making access control, data integrity, reporting definitions, and operational ownership explicit.

The application is intended for an 80+ person workforce and supports associates, managers, and administrators. Management should be able to review daily, weekly, and monthly staffing and productivity, with drill-down to associate records and CSV exports.

## 2. Business outcomes

- Record reliable attendance and shift start/end times for each associate.
- Capture work hours against an approved client, project, and activity.
- Track leave separately from time worked and production output.
- Give managers timely visibility into staffing, attendance, activity mix, and production utilization.
- Provide a consistent executive summary and exportable records for operational review.
- Reduce manual spreadsheet reconciliation and missing-timesheet follow-up.

## 3. Users and access

| User type | Required capabilities |
|---|---|
| Associate | Sign in; select a shift; clock in/out; view own shift and work logs; submit work activity entries; apply for leave/permission; provide optional supporting evidence; see missing-timesheet prompts. |
| Manager | View team/associate attendance and productivity; filter dashboard; enter or correct attendance/leave on behalf of an associate; set or clear schedule statuses such as Week Off and Holiday; export reports. |
| Administrator | Manage user and client/project reference data; configure access and application settings; maintain integrations and operational controls. |

Access must be role-based. Associates must only access their own records. Manager access should follow an approved reporting scope (team, manager, or organization-wide) and administrative actions should be attributable to the person who performed them.

## 4. Functional requirements

### 4.1 Identity and user setup

- Authenticate users against an approved identity source and associate each account with employee ID, name, email, team, work mode, designation, reporting manager, project manager, default client/project, role, and active status.
- Support Admin, Management, and User (associate) roles, with configurable authorization rather than relying on UI visibility alone.
- Reject disabled users and record relevant login/access events for audit and troubleshooting.
- Provide an administrator-managed process for onboarding, updates, role changes, and deactivation.

### 4.2 Attendance and shifts

- Allow an associate to select or confirm their assigned shift for each work date.
- Support the existing shift standards: General (8 hours), 1st (7 hours), Afternoon (7 hours), and 2nd (7 hours).
- Record clock-in and clock-out timestamps and an attendance/shift status; prevent duplicate or inconsistent open shifts.
- Apply the existing fixed one-hour break rule automatically to a worked day. Net shift time is gross elapsed shift time less one hour, floored at zero. Breaks are not manually entered by the associate.
- Support overnight shifts and safe closure/reconciliation of shifts left open across dates.
- Surface missing timesheets and allow an associate to resolve an eligible date through time entry or leave/permission submission.
- Allow authorized managers to record attendance on behalf of an associate and correct a schedule status, with an audit trail.
- Support schedule statuses Week Off (WO) and Holiday (HOLIDAY). These dates must be excluded from production headcount and available production hours.

### 4.3 Work activity logs

- Capture date/shift, associate, client, project, activity, hours, and remarks.
- Filter available projects by selected client.
- Support activities: Production, Support, Client Meeting, Internal Meeting, Training (Material Go-Through), Idle, and Down Time.
- Permit authorized correction or deletion of a work log and retain who/when/what changed.
- Do not use AHT, task-count, or unit benchmarks as required user inputs in the new workflow. Existing source data contains legacy fields; migration and reporting treatment needs confirmation.

### 4.4 Leave and permission

- Allow requests for Planned Leave (PL), Unplanned Leave (UL), Half Day Leave (HL), Permission, and On Duty (OD), with dates that may include eligible past missing-timesheet dates, today, and advance planned leave.
- Capture duration, reason/remarks, client/project where required by the operating process, and optional proof attachment or Drive link.
- Track leave hours independently from shift/worked hours and production hours.
- Apply current duration rules as configurable policy: full day equals the selected shift standard (8 or 7 hours); half day equals half that standard; permission uses exact approved hours.
- Support manager-entered leave/permission and schedule changes.
- Define the approval workflow, request statuses, approver, notification method, and correction/cancellation rules before implementation. The reviewed UI supports submission, but the source material does not establish a complete approval lifecycle.

### 4.5 Manager dashboard and reports

- Provide Day, Week, and Month views with a target date/range selector.
- Filter by client, project, team, shift, and associate name/ID/email. Provide sorting/filtering on roster columns where practical.
- Show a consolidated associate roster with attendance state, shift, leave, work/activity totals, and relevant client/project context.
- Provide compact management KPIs, including registered staff, active/clocked-in staff, leave count and hours, net shift hours, available production hours, active production hours, production utilization, and non-production time.
- Provide an executive productivity/headcount summary grouped by period and project, with:
  - Production and Support headcount
  - Total available production hours
  - Active production hours
  - Training, Idle, Down Time, Client/Internal Meeting, and Leave hours
  - Production utilization and non-productive hours percentages
- Provide CSV export for the consolidated associate roster and executive summary. Export must honor the visible filters and clearly identify the selected date range and generation time.
- Calculate average headcount across every calendar day in the selected range, including days with zero logins.
- Exclude Support and Training from production capacity; Support headcount is reported separately. Exclude WO/HOLIDAY resources from production headcount and available production hours.
- Define and approve whether activity hours may exceed net shift hours, how overlapping records are handled, and how leave combines with worked hours before finalizing KPI formulas.

### 4.6 Reference data management

- Maintain active users, client/project mappings, activity availability, teams, shift standards, and policy values through an authorized administrative workflow.
- Keep historical records interpretable when a user, project, or team becomes inactive or is renamed.
- Validate required mappings and prevent inactive client/project choices for new entries.

### 4.7 Evidence and documents

- Support optional proof uploads for leave/permission and save a durable reference to the associated request.
- Restrict access to evidence to authorized users and define retention/deletion policy.
- Confirm approved storage location, file size/type limits, sharing model, and data classification before go-live.

## 5. Business rules and KPI definitions to approve

The project documents the following baseline rules:

- Shift standards: General = 8 hours; 1st/Afternoon/2nd = 7 hours.
- Net shift hours: maximum of zero and gross shift duration minus a fixed one-hour break.
- Full-day leave equals shift standard; half-day leave equals half shift standard; permission equals exact approved duration.
- Production utilization = active production hours ÷ total available production hours × 100.
- Non-productive percentage = (training + idle + down time + client/internal meeting) ÷ total available production hours × 100.
- Support and Training are excluded from production capacity; support headcount is separately reported.
- Average headcount denominator includes all calendar days in the selected range, including zero-login days.
- WO and HOLIDAY are excluded from production headcount and available production hours.

Management and Operations should confirm these rules, including whether training belongs in non-productive reporting and how partial shifts, public holidays, weekends, corrections, and missing entries affect period totals.

## 6. Data and integrations

The current implementation is organized around Google Sheets tabs named User_Master, Attendance_Shift_Logs, Project_Task_Logs, Client_Project_Master, and Break_Logs. It also references an external Daily_Summary_Records sheet and a shared Google Drive folder for evidence uploads.

For the new build, confirm:

- Whether Google Workspace remains the required platform or whether a managed database/application platform is preferred.
- Which spreadsheet(s) are authoritative, who owns them, and whether historical data must be migrated.
- Whether the external daily summary is still required and what downstream process consumes it.
- Which Google Workspace account owns deployments, data, triggers, and Drive storage.
- Migration scope, historical retention period, duplicate resolution, and reconciliation sign-off.

## 7. Non-functional requirements

- **Security:** Enforce identity and role checks on every server-side operation; protect credentials and sensitive employee information; use least-privilege access for data and file storage.
- **Privacy:** Define purpose, visibility, retention, correction, and deletion policies for attendance, leave reasons, and evidence files.
- **Reliability:** Prevent duplicate submissions and partial writes; provide understandable error handling and a recovery path for failed integrations.
- **Performance:** Dashboard filters and routine actions should remain responsive for at least the current 80+ employee population and agreed growth.
- **Auditability:** Record actor, timestamp, action, target record, and before/after values for manager/admin changes and data corrections.
- **Availability and support:** Set service hours, support owner, incident escalation, backup/restore, and recovery objectives.
- **Usability:** Work on supported desktop and mobile browsers; provide clear validation, status feedback, and accessible controls.
- **Reporting integrity:** Show date range, timezone, definitions, and data freshness; make exports reproducible from the selected filters.
- **Maintainability:** Keep business rules configurable where possible and document ownership, deployment, and change procedures.

## 8. Key decisions required from management

1. Confirm whether the new application should remain on Apps Script/Google Sheets or move to another platform.
2. Approve identity provider and access boundary (Hurix-only accounts, Google accounts, or another approved method).
3. Approve manager visibility rules and the approval chain for leave/permission.
4. Confirm exact attendance statuses, late/early rules, weekend/holiday calendar, and timesheet correction window.
5. Approve KPI formulas and treatment of support, training, leave, zero-login days, partial shifts, and over/under-logged hours.
6. Confirm data owner, migration range, authoritative master data, and external reporting dependencies.
7. Approve evidence storage, sharing, file limits, privacy classification, and retention.
8. Confirm expected user growth, availability/support needs, and reporting/export formats.

## 9. Suggested delivery stages

1. **Discovery and policy sign-off:** Confirm decisions above, users, data sources, workflows, and report definitions.
2. **Foundation:** Identity, roles, user/reference data, audit history, and migration plan.
3. **Core associate workflows:** Attendance, shift handling, work logs, leave/permission, and evidence.
4. **Manager operations:** Roster, manager corrections, schedule statuses, filters, and dashboard.
5. **Reporting and reconciliation:** KPI summary, exports, external integrations, and historical validation.
6. **Pilot and rollout:** Pilot with representative teams/shifts, resolve defects, train users/managers, then staged rollout.

## 10. Acceptance criteria

The application is ready for operational acceptance when:

- Active users can access only the features and data permitted by their role.
- Associates can complete a full attendance/work-log workflow and submit leave/permission with the approved rules.
- Managers can review the selected period, filter the roster, apply authorized schedule/attendance corrections, and see the audit history.
- Dashboard totals and CSV exports reconcile to approved test cases for day, week, and month periods, including zero-login days, multiple shifts, support/training exclusions, leave, WO, and HOLIDAY.
- Project choices follow active client/project mappings, and inactive mappings do not appear for new records.
- Evidence files are stored and accessible only under the approved policy.
- Migration, backup/restore, operational ownership, and user support procedures are signed off.

## 11. Source-based observations and limitations

This brief is based on the repository’s README, Apps Script backend, HTML views, and manifest. The source describes a Google Apps Script web app with spreadsheet-backed records, Drive uploads, role-aware views, attendance, work logs, leave, manager dashboard, and CSV exports. It also contains external spreadsheet and Drive folder references.

The reviewed folder does not define approved service levels, a complete leave approval process, retention/privacy policy, formal KPI sign-off, migration scope, or production support ownership. These are listed as management decisions rather than assumed requirements. The current deployment manifest says the web app executes as the deploying user and is accessible to anyone; the new build must replace this with an explicitly approved, secure access configuration. Credentials and access controls should be reviewed as part of the migration and must not be carried forward as plaintext or sample secrets.
 
