import base64
import os

logo_b64 = ''
if os.path.exists('Logo.png'):
    with open('Logo.png', 'rb') as f:
        logo_b64 = base64.b64encode(f.read()).decode('ascii')

logo_html = (
    f'<img src="data:image/png;base64,{logo_b64}" alt="Hurix Digital" style="height:30px;width:auto;">'
    if logo_b64 else '<strong style="color:#004b75;font-size:13pt;">HURIX DIGITAL</strong>'
)

html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Hurix Digital — Employee Attendance &amp; Timesheet Management Tool</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 9mm 11mm;
  }}
  * {{
    box-sizing: border-box;
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
  }}
  html, body {{
    margin: 0;
    padding: 0;
    font-family: "Segoe UI", Arial, Helvetica, sans-serif;
    color: #1e293b;
    font-size: 8.3pt;
    line-height: 1.32;
    background: #ffffff;
  }}
  .page {{
    width: 100%;
    height: 278mm;
    max-height: 278mm;
    overflow: hidden;
    position: relative;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    page-break-after: always;
    break-after: page;
  }}
  .page:last-child {{
    page-break-after: auto;
    break-after: auto;
  }}
  .page-content {{
    flex: 1 1 auto;
  }}
  .page-footer {{
    border-top: 1px solid #cbd5e1;
    padding-top: 3.5px;
    margin-top: 4px;
    display: flex;
    justify-content: space-between;
    font-size: 7.2pt;
    color: #64748b;
  }}

  /* Header Banner */
  .hero-header {{
    background: linear-gradient(135deg, #0082c8 0%, #004b75 100%);
    color: #ffffff;
    border-radius: 7px;
    padding: 9px 13px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 7px;
  }}
  .hero-logo-box {{
    background: #ffffff;
    padding: 4px 9px;
    border-radius: 6px;
    display: inline-flex;
    align-items: center;
  }}
  .hero-title {{
    flex: 1;
    padding-left: 12px;
  }}
  .hero-title h1 {{
    margin: 0;
    font-size: 13pt;
    font-weight: 700;
    letter-spacing: -0.2px;
    color: #ffffff;
  }}
  .hero-title p {{
    margin: 2px 0 0 0;
    font-size: 7.9pt;
    color: #dbeafe;
  }}
  .hero-badge {{
    background: rgba(255,255,255,0.16);
    border: 1px solid rgba(255,255,255,0.35);
    border-radius: 5px;
    padding: 4px 8px;
    font-size: 7.2pt;
    text-align: right;
    line-height: 1.25;
  }}

  /* Mini page header for Pages 2-4 */
  .sub-header {{
    border-bottom: 2px solid #0082c8;
    padding-bottom: 3px;
    margin-bottom: 7px;
    display: flex;
    justify-content: space-between;
    align-items: baseline;
  }}
  .sub-header .sh-title {{
    font-size: 9.2pt;
    font-weight: 700;
    color: #004b75;
    text-transform: uppercase;
    letter-spacing: 0.3px;
  }}
  .sub-header .sh-sub {{
    font-size: 7.5pt;
    color: #64748b;
  }}

  /* Section headings */
  h2 {{
    font-size: 9.4pt;
    font-weight: 700;
    color: #004b75;
    margin: 6px 0 3.5px 0;
    padding-left: 6px;
    border-left: 3.5px solid #0082c8;
    text-transform: uppercase;
    letter-spacing: 0.2px;
  }}
  p {{
    margin: 0 0 4px 0;
  }}
  ul {{
    margin: 2px 0 5px 0;
    padding-left: 15px;
  }}
  li {{
    margin-bottom: 2px;
  }}

  /* Callout Boxes */
  .callout-primary {{
    background: #eff6ff;
    border: 1px solid #bfdbfe;
    border-left: 4px solid #0082c8;
    border-radius: 5px;
    padding: 6px 9px;
    margin-bottom: 6px;
    font-size: 8.2pt;
  }}
  .callout-warn {{
    background: #fffbeb;
    border: 1px solid #fde68a;
    border-left: 4px solid #d97706;
    border-radius: 5px;
    padding: 5px 8px;
    margin: 4px 0;
    font-size: 7.6pt;
    color: #78350f;
  }}
  .callout-sec {{
    background: #fef2f2;
    border: 1px solid #fecaca;
    border-left: 4px solid #dc2626;
    border-radius: 5px;
    padding: 5px 8px;
    margin: 4px 0;
    font-size: 7.6pt;
    color: #7f1d1d;
  }}

  /* Grid helpers */
  .grid-2 {{
    display: flex;
    gap: 8px;
    align-items: stretch;
  }}
  .col-half {{
    flex: 1 1 50%;
    min-width: 0;
  }}
  .grid-3 {{
    display: flex;
    gap: 7px;
  }}
  .col-third {{
    flex: 1 1 33.33%;
    min-width: 0;
  }}
  .card {{
    border: 1px solid #e2e8f0;
    border-radius: 5px;
    padding: 5px 7px;
    background: #f8fafc;
  }}
  .card-title {{
    font-size: 7.9pt;
    font-weight: 700;
    color: #004b75;
    margin-bottom: 2.5px;
  }}

  /* Tables */
  table {{
    width: 100%;
    border-collapse: collapse;
    margin: 3px 0 6px 0;
    font-size: 7.45pt;
    line-height: 1.24;
  }}
  th {{
    background: #004b75;
    color: #ffffff;
    font-weight: 600;
    text-align: left;
    padding: 3.5px 5px;
    border: 1px solid #004b75;
  }}
  td {{
    padding: 3px 5px;
    border: 1px solid #cbd5e1;
    vertical-align: top;
  }}
  tr:nth-child(even) td {{
    background: #f8fafc;
  }}
  .tag {{
    display: inline-block;
    padding: 0.5px 4px;
    border-radius: 3px;
    font-size: 6.8pt;
    font-weight: 700;
    white-space: nowrap;
  }}
  .tag-green {{ background: #dcfce7; color: #166534; border: 1px solid #bbf7d0; }}
  .tag-amber {{ background: #fef3c7; color: #92400e; border: 1px solid #fde68a; }}
  .tag-blue  {{ background: #dbeafe; color: #1e40af; border: 1px solid #bfdbfe; }}
  .tag-red   {{ background: #fee2e2; color: #991b1b; border: 1px solid #fecaca; }}
  .code {{
    font-family: Consolas, "Courier New", monospace;
    font-size: 7.1pt;
    background: #f1f5f9;
    padding: 0.5px 2.5px;
    border-radius: 2px;
    color: #0f172a;
  }}
  .svg-box {{
    border: 1px solid #dbeafe;
    background: #ffffff;
    border-radius: 5px;
    padding: 4px;
    margin: 3px 0 5px 0;
    text-align: center;
  }}
</style>
</head>
<body>

<!-- ==================== PAGE 1 ==================== -->
<div class="page">
  <div class="page-content">
    <div class="hero-header">
      <div class="hero-logo-box">{logo_html}</div>
      <div class="hero-title">
        <h1>Employee Attendance &amp; Timesheet Management Tool</h1>
        <p>Technical Documentation &amp; Live Web Application Proposal for Senior Management</p>
      </div>
      <div class="hero-badge">
        <strong>Platform:</strong> Google Apps Script (V8)<br>
        <strong>Database:</strong> Google Sheets &amp; Drive<br>
        <strong>Status:</strong> Developed &amp; Operational
      </div>
    </div>

    <div class="callout-primary">
      <strong>Executive Proposal:</strong> We have already developed an internal <strong>Employee Attendance &amp; Timesheet Management Tool</strong> using Google Apps Script, Google Sheets, and Google Drive. Rather than building a new platform or procuring external SQL infrastructure, the recommendation is to <strong>publish and govern this existing solution as a live web application</strong>&mdash;enabling centralized attendance tracking, clean timesheet enforcement, and real-time workforce visibility across Hurix Digital.
    </div>

    <div class="grid-2" style="margin-bottom: 4px;">
      <div class="col-half card">
        <div class="card-title">1. Project Background &amp; Business Problem Solved</div>
        <p style="font-size:7.6pt;">Managing daily shift attendance, leave tracking, and billable/non-billable hours across multiple teams (<span class="code">Annotation</span>, <span class="code">Quality</span>, <span class="code">Engineering</span>, <span class="code">Operations</span>) and multi-shift schedules (<strong>General 8h</strong>; <strong>1st / Afternoon / 2nd 7h</strong>) in manual spreadsheets created formula breakage, inconsistent break deductions, delayed tracking of absent/not-clocked-in staff, and direct Sheet access risks.</p>
      </div>
      <div class="col-half card">
        <div class="card-title">2. Core Business Objectives</div>
        <ul style="font-size:7.6pt; margin-bottom:0;">
          <li>Account for <strong>100% of active employees</strong> daily across attendance, leaves, Week Offs, and timesheet logs.</li>
          <li>Standardize production utilization metrics excluding <span class="code">Support</span>, <span class="code">Training</span>, and scheduled off days.</li>
          <li>Eliminate direct employee edits to raw master Google Sheets via a guided web interface.</li>
          <li>Deliver real-time visibility and automated Excel/CSV reporting at zero external licensing cost.</li>
        </ul>
      </div>
    </div>

    <h2>3. Existing Application Overview &amp; Implemented Modules</h2>
    <p>The tool runs as a unified Single-Page Web Application backed by <span class="code">Code.gs</span>, <span class="code">DriveHandler.gs</span>, and Google Sheets:</p>

    <table>
      <thead>
        <tr>
          <th style="width:18%;">Module / View</th>
          <th style="width:26%;">Business Purpose</th>
          <th style="width:45%;">Implemented Capabilities (Verified in Existing Code)</th>
          <th style="width:11%;">Status</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><strong>Authentication &amp; Profile Gateway</strong><br><span class="code">Index.html / Code.gs</span></td>
          <td>Seamless employee sign-in &amp; active roster validation.</td>
          <td>Supports Google SSO auto-detection (<span class="code">getInitialAppData</span>) plus Email/Emp ID + Password login (<span class="code">authenticateUserWithPassword</span>), inactive/removed user blocking, and live profile refresh (<span class="code">refreshUserProfile</span>).</td>
          <td><span class="tag tag-green">Existing</span></td>
        </tr>
        <tr>
          <td><strong>Employee Portal</strong><br><span class="code">UserView.html</span></td>
          <td>Self-service shift punch, work logging &amp; leave filing.</td>
          <td>Mandatory shift selection (<span class="code">General</span> 8h; <span class="code">1st/Aft/2nd</span> 7h), live shift duration timer (<span class="code">HH:MM:SS</span>), ms-captured Clock-In/Out, 14-col <strong>multi-entry / multi-project</strong> Work Log form + Min-to-Hr converter, Timeline Visualizer, Leave/Drive proof upload, and parallel-loaded 14-day alert banner.</td>
          <td><span class="tag tag-green">Existing</span></td>
        </tr>
        <tr>
          <td><strong>Operations &amp; Work Logs Hub</strong><br><span class="code">AdminView.html (Tab 1)</span></td>
          <td>Centralized workforce visibility &amp; leadership reporting.</td>
          <td>Day/Week/Month views, <strong>9 KPI cards</strong>, <strong>17-col Executive Summary</strong> with <strong>proportional multi-project HC splitting</strong>, clickable Clock-In/Timesheet pills, <strong>8-control roster filters</strong>, work-log modal, date-aware <span class="code">Edit</span>/<span class="code">WO</span>/<span class="code">HOLIDAY</span>, Project reassignment, and CSVs.</td>
          <td><span class="tag tag-green">Existing</span></td>
        </tr>
        <tr>
          <td><strong>Admin Control Directory</strong><br><span class="code">AdminView.html (Tab 2)</span></td>
          <td>Centralized employee master &amp; team administration.</td>
          <td>Full UI CRUD against <span class="code">User_Master</span> (<span class="code">saveAdminControlEmployee</span>, <span class="code">removeAdminControlEmployee</span>): add/edit/deactivate/reactivate/delete associates, assign Team, Project Manager, Reporting Manager, Role, Work Mode, Default Shift, and Default Client/Project (with optional attendance sync).</td>
          <td><span class="tag tag-green">Existing</span></td>
        </tr>
        <tr>
          <td><strong>Daily Monitor, Cache &amp; Sync Engine</strong><br><span class="code">Code.gs Engine</span></td>
          <td>Zero-miss daily reconciliation &amp; fast sheet performance.</td>
          <td><span class="code">runDailyAttendanceAndTimesheetMonitor</span> reconciles <span class="code">User_Master</span> daily, fills baselines, calculates leave hours idempotently, auto-closes overnight shifts, uses cached directories, batch row writes &amp; safe timezone/Date guards, and syncs <span class="code">Daily_Summary_Records</span>.</td>
          <td><span class="tag tag-green">Existing</span></td>
        </tr>
      </tbody>
    </table>

    <div class="callout-warn">
      <strong>Exact Current Functionality Boundary (Do Not Overstate):</strong>
      <strong>(1) Break Tracking:</strong> Manual Pause/Resume break logging has been deprecated and replaced by an automatic <strong>Fixed 1-Hour Daily Break Deduction</strong> (<span class="code">toggleShiftPause</span> is stubbed; <span class="code">&lt;=5.5h</span> partial-leave shifts exempt the 1h deduction).
      <strong>(2) QC Hours:</strong> Current work logs track 7 activities (<span class="code">Production</span>, <span class="code">Support</span>, <span class="code">Client Meeting</span>, <span class="code">Internal Meeting</span>, <span class="code">Training (Material Go-Through)</span>, <span class="code">Idle</span>, <span class="code">Down Time</span>). Separate <strong>QC Hours</strong> and multi-step <strong>Manager Leave Approvals</strong> are proposed enhancements (Section 11), not yet split in the active code.
    </div>
  </div>
  <div class="page-footer">
    <span>Hurix Digital &mdash; Attendance &amp; Timesheet Management Tool (Technical Brief &amp; Live Deployment Proposal)</span>
    <span>Page 1 of 4</span>
  </div>
</div>

<!-- ==================== PAGE 2 ==================== -->
<div class="page">
  <div class="page-content">
    <div class="sub-header">
      <span class="sh-title">System Architecture, Data Model &amp; Employee Workflow</span>
      <span class="sh-sub">Google Apps Script V8 &bull; Google Sheets &bull; Google Drive</span>
    </div>

    <h2>4. Application Architecture &amp; Data Flow</h2>
    <p>The tool uses a serverless 3-tier Google Workspace architecture executing under <span class="code">executeAs: "USER_DEPLOYING"</span> (<span class="code">appsscript.json</span>), isolating spreadsheets from end-user direct edits while maintaining real-time synchronization.</p>

    <div class="svg-box">
      <svg viewBox="0 0 760 132" width="100%" height="122" xmlns="http://www.w3.org/2000/svg" font-family="Segoe UI, Arial, sans-serif">
        <defs>
          <marker id="arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
            <path d="M 0 1 L 10 5 L 0 9 z" fill="#0082c8"/>
          </marker>
        </defs>
        <!-- Layer 1: Browser UI -->
        <rect x="6" y="14" width="165" height="104" rx="6" fill="#eff6ff" stroke="#0082c8" stroke-width="1.5"/>
        <text x="88" y="30" text-anchor="middle" font-size="9.5" font-weight="700" fill="#004b75">1. Presentation Layer</text>
        <text x="88" y="45" text-anchor="middle" font-size="8" fill="#1e293b">HTML5 + Bootstrap 5 SPA</text>
        <rect x="16" y="54" width="145" height="17" rx="3" fill="#fff" stroke="#bfdbfe"/>
        <text x="88" y="65" text-anchor="middle" font-size="7.6" fill="#0f172a">Index.html (Auth, API, Filters)</text>
        <rect x="16" y="74" width="145" height="17" rx="3" fill="#fff" stroke="#bfdbfe"/>
        <text x="88" y="85" text-anchor="middle" font-size="7.6" fill="#0f172a">UserView.html (Employee Portal)</text>
        <rect x="16" y="94" width="145" height="17" rx="3" fill="#fff" stroke="#bfdbfe"/>
        <text x="88" y="105" text-anchor="middle" font-size="7.6" fill="#0f172a">AdminView.html (KPIs &amp; Admin Control)</text>

        <!-- Arrow 1 -> 2 -->
        <line x1="172" y1="66" x2="212" y2="66" stroke="#0082c8" stroke-width="1.6" marker-end="url(#arr)"/>
        <text x="192" y="57" text-anchor="middle" font-size="6.8" fill="#475569">google.script</text>
        <text x="192" y="79" text-anchor="middle" font-size="6.8" fill="#475569">.run RPC</text>

        <!-- Layer 2: Backend -->
        <rect x="215" y="14" width="212" height="104" rx="6" fill="#f0fdf4" stroke="#16a34a" stroke-width="1.5"/>
        <text x="321" y="30" text-anchor="middle" font-size="9.5" font-weight="700" fill="#166534">2. Apps Script Backend (V8)</text>
        <rect x="225" y="38" width="192" height="22" rx="3" fill="#fff" stroke="#bbf7d0"/>
        <text x="321" y="48" text-anchor="middle" font-size="7.5" font-weight="600" fill="#0f172a">Code.gs Core Services (Auth, Shift, Logs)</text>
        <text x="321" y="57" text-anchor="middle" font-size="6.8" fill="#475569">LockService + CacheService (Dir, ID &amp; Client)</text>
        <rect x="225" y="64" width="192" height="22" rx="3" fill="#fff" stroke="#bbf7d0"/>
        <text x="321" y="74" text-anchor="middle" font-size="7.5" font-weight="600" fill="#0f172a">Analytics, Leave &amp; Monitor Engines</text>
        <text x="321" y="83" text-anchor="middle" font-size="6.8" fill="#475569">17-Col Prop. HC + Batch Writes + Schema Gate</text>
        <rect x="225" y="90" width="192" height="22" rx="3" fill="#fff" stroke="#bbf7d0"/>
        <text x="321" y="100" text-anchor="middle" font-size="7.5" font-weight="600" fill="#0f172a">DriveHandler.gs + 3 Automated Triggers</text>
        <text x="321" y="109" text-anchor="middle" font-size="6.8" fill="#475569">onChange Sync | 1 AM Auto-Close | 9 AM Monitor</text>

        <!-- Arrow 2 -> 3 -->
        <line x1="428" y1="42" x2="465" y2="34" stroke="#0082c8" stroke-width="1.5" marker-end="url(#arr)"/>
        <line x1="428" y1="68" x2="465" y2="68" stroke="#0082c8" stroke-width="1.5" marker-end="url(#arr)"/>
        <line x1="428" y1="96" x2="465" y2="104" stroke="#0082c8" stroke-width="1.5" marker-end="url(#arr)"/>

        <!-- Layer 3: Google Workspace Storage -->
        <rect x="468" y="8" width="286" height="50" rx="5" fill="#fffbeb" stroke="#d97706" stroke-width="1.3"/>
        <text x="611" y="21" text-anchor="middle" font-size="8.6" font-weight="700" fill="#92400e">3A. Master Google Sheet (Operational DB)</text>
        <text x="611" y="34" text-anchor="middle" font-size="7.3" fill="#1e293b">User_Master | Attendance_Shift_Logs | Client_Project_Master</text>
        <text x="611" y="47" text-anchor="middle" font-size="7.3" fill="#1e293b">Project_Task_Logs (14-Col Clean Schema) | Break_Logs (Legacy Tab)</text>

        <rect x="468" y="63" width="286" height="27" rx="5" fill="#f8fafc" stroke="#64748b" stroke-width="1.2"/>
        <text x="611" y="75" text-anchor="middle" font-size="8.2" font-weight="700" fill="#334155">3B. External Summary Sheet (Daily_Summary_Records)</text>
        <text x="611" y="85" text-anchor="middle" font-size="7.1" fill="#475569">Idempotent Date + Emp_ID Upserts (Non-Destructive Historical Store)</text>

        <rect x="468" y="95" width="286" height="29" rx="5" fill="#f5f3ff" stroke="#7c3aed" stroke-width="1.2"/>
        <text x="611" y="107" text-anchor="middle" font-size="8.2" font-weight="700" fill="#5b21b6">3C. Google Drive Shared Proof Folder</text>
        <text x="611" y="118" text-anchor="middle" font-size="7.1" fill="#475569">Stores Leave / Permission / Clock-Out Supporting Attachments</text>
      </svg>
    </div>

    <h2>5. Complete Daily Employee Workflow (Supported End-to-End Flow)</h2>
    <div class="svg-box" style="margin-bottom:4px;">
      <svg viewBox="0 0 760 54" width="100%" height="52" xmlns="http://www.w3.org/2000/svg" font-family="Segoe UI, Arial, sans-serif">
        <defs><marker id="a2" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="5" markerHeight="5" orient="auto"><path d="M0 1 L10 5 L0 9 z" fill="#004b75"/></marker></defs>
        <g font-size="7.1" text-anchor="middle">
          <rect x="2" y="6" width="94" height="40" rx="5" fill="#eff6ff" stroke="#0082c8"/><text x="49" y="21" font-weight="700" fill="#004b75">1. Access &amp; Auth</text><text x="49" y="32" fill="#334155">Web URL / SSO or</text><text x="49" y="41" fill="#334155">Emp ID + Password</text>
          <line x1="97" y1="26" x2="108" y2="26" stroke="#004b75" marker-end="url(#a2)"/>
          <rect x="110" y="6" width="96" height="40" rx="5" fill="#eff6ff" stroke="#0082c8"/><text x="158" y="21" font-weight="700" fill="#004b75">2. Shift Selection</text><text x="158" y="32" fill="#334155">General (8h) or</text><text x="158" y="41" fill="#334155">1st / Aft / 2nd (7h)</text>
          <line x1="207" y1="26" x2="218" y2="26" stroke="#004b75" marker-end="url(#a2)"/>
          <rect x="220" y="6" width="96" height="40" rx="5" fill="#dcfce7" stroke="#16a34a"/><text x="268" y="21" font-weight="700" fill="#166534">3. Clock In</text><text x="268" y="32" fill="#334155">ms Timestamp +</text><text x="268" y="41" fill="#334155">OPEN / Present Row</text>
          <line x1="317" y1="26" x2="328" y2="26" stroke="#004b75" marker-end="url(#a2)"/>
          <rect x="330" y="6" width="106" height="40" rx="5" fill="#eff6ff" stroke="#0082c8"/><text x="383" y="21" font-weight="700" fill="#004b75">4. Work Logging</text><text x="383" y="32" fill="#334155">Multi-Project Entries</text><text x="383" y="41" fill="#334155">7 Activities &amp; Hours</text>
          <line x1="437" y1="26" x2="448" y2="26" stroke="#004b75" marker-end="url(#a2)"/>
          <rect x="450" y="6" width="98" height="40" rx="5" fill="#fef3c7" stroke="#d97706"/><text x="499" y="21" font-weight="700" fill="#92400e">5. Leave / Proof</text><text x="499" y="32" fill="#334155">PL / UL / HL / Perm</text><text x="499" y="41" fill="#334155">+ Drive Proof File</text>
          <line x1="549" y1="26" x2="560" y2="26" stroke="#004b75" marker-end="url(#a2)"/>
          <rect x="562" y="6" width="94" height="40" rx="5" fill="#fee2e2" stroke="#dc2626"/><text x="609" y="21" font-weight="700" fill="#991b1b">6. Clock Out</text><text x="609" y="32" fill="#334155">Auto -1h Break &amp;</text><text x="609" y="41" fill="#334155">Net Shift Hrs Calc</text>
          <line x1="657" y1="26" x2="668" y2="26" stroke="#004b75" marker-end="url(#a2)"/>
          <rect x="670" y="6" width="88" height="40" rx="5" fill="#f0fdf4" stroke="#16a34a"/><text x="714" y="21" font-weight="700" fill="#166534">7. Sync &amp; Report</text><text x="714" y="32" fill="#334155">Master Sheets +</text><text x="714" y="41" fill="#334155">Manager Dashboard</text>
        </g>
      </svg>
    </div>

    <ul>
      <li><strong>Clock-In &amp; Shift Recording:</strong> Searches tail rows bottom-up (<span class="code">getAttendanceTailData</span>) and upgrades any pre-created <span class="code">NOT_CLOCKED_IN</span> daily baseline row in place with <span class="code">HH:mm:ss.SSS</span> start time, eliminating duplicate same-day rows.</li>
      <li><strong>Multi-Project Timesheet &amp; Idle Entry:</strong> Selecting a Project auto-populates its Client from <span class="code">Client_Project_Master</span>. Staff can submit <strong>multiple entries/day</strong> across projects/activities (with Min-to-Hr converter); entry #1 upgrades any empty/leave baseline row in place while entry #2+ writes cleanly after the last content row (<span class="code">writeRowAtLastContent</span>), ignoring trailing blanks.</li>
      <li><strong>Automatic Hours &amp; Break Calculation:</strong> On Clock Out, <span class="code">Net Shift Hrs = max(0, Gross Hrs &minus; 1.0h)</span> (0h break deducted on partial-leave shifts <span class="code">&lt;=5.5h</span>), and <span class="code">Shrinkage = Permission Hrs + Break Hrs</span>. Overnight unclosed shifts are auto-closed daily at 1&ndash;2 AM.</li>
      <li><strong>Missing Timesheet Scanner:</strong> <span class="code">getMissingTimesheetDates</span> checks the prior 14 weekdays from <span class="code">2026-08-01</span> and alerts staff to back-fill missed dates via the Leave/Permission modal.</li>
    </ul>

    <h2>6. Google Sheets Backend Schema &amp; Automation Logic</h2>
    <table>
      <thead>
        <tr>
          <th style="width:21%;">Google Sheet Tab / Asset</th>
          <th style="width:52%;">Active Columns / Schema Structure</th>
          <th style="width:27%;">Sync &amp; Integrity Mechanism</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><span class="code">User_Master</span></td>
          <td><span class="code">emp_id</span>, <span class="code">email</span>, <span class="code">password</span>, <span class="code">emp_name</span>, <span class="code">default_client</span>, <span class="code">default_project</span>, <span class="code">app_role</span>, <span class="code">is_active</span>, <span class="code">team</span>, <span class="code">work_mode</span>, <span class="code">job_designation</span>, <span class="code">reporting_manager</span>, <span class="code">project_manager</span> (+ optional <span class="code">default_shift</span> / <span class="code">working_hours</span>).</td>
          <td>Deduplicates rows by <span class="code">emp_id</span>; cached via <span class="code">u_dir_active_v1</span> (120s TTL) &amp; cleared automatically on writes/<span class="code">onChange</span>.</td>
        </tr>
        <tr>
          <td><span class="code">Attendance_Shift_Logs</span></td>
          <td>19 fields: <span class="code">log_id</span>, <span class="code">date</span>, <span class="code">emp_id</span>, <span class="code">emp_name</span>, <span class="code">attendance_status</span>, <span class="code">permission_hours</span>, <span class="code">shift_start_time</span>, <span class="code">shift_end_time</span>, <span class="code">total_shift_hours</span>, <span class="code">shrinkage_hours</span>, <span class="code">proof_url</span>, <span class="code">shift_status</span>, <span class="code">created_at</span>, <span class="code">total_break_minutes</span>, <span class="code">active_client</span>, <span class="code">active_project</span>, <span class="code">shift_type</span>, <span class="code">leave_hours</span>, <span class="code">user_remarks</span>.</td>
          <td>Batch row <span class="code">setValues</span> writes, in-memory schema gating, safe TZ/Date guards &amp; idempotent leave calculation.</td>
        </tr>
        <tr>
          <td><span class="code">Project_Task_Logs</span><br><span class="tag tag-blue">14-Col Clean Schema</span></td>
          <td><span class="code">task_log_id</span>, <span class="code">log_id</span>, <span class="code">date</span>, <span class="code">emp_id</span>, <span class="code">emp_name</span>, <span class="code">email</span>, <span class="code">active_client</span>, <span class="code">active_project</span>, <span class="code">activity_type</span>, <span class="code">actual_worked_hours</span>, <span class="code">attendance_status</span>, <span class="code">leave_hours</span>, <span class="code">user_remarks</span>, <span class="code">created_at</span>.</td>
          <td>Supports multiple entries/day per resource; syncs <span class="code">leave_hours</span> on row 1 only; splits summary HC proportionally.</td>
        </tr>
        <tr>
          <td><span class="code">Client_Project_Master</span> &amp; <span class="code">Daily_Summary_Records</span></td>
          <td>Catalog: <span class="code">client_name</span>, <span class="code">project_name</span>, <span class="code">activity_type</span>, <span class="code">is_billable</span>, <span class="code">is_active</span>. External Summary stores normalized daily metrics per (<span class="code">date</span>, <span class="code">emp_id</span>).</td>
          <td><span class="code">cm_master_v1</span> cache cleared on update/insert; batch summary upserts use normalized headers without full wipes.</td>
        </tr>
      </tbody>
    </table>
  </div>
  <div class="page-footer">
    <span>Hurix Digital &mdash; Attendance &amp; Timesheet Management Tool (Technical Brief &amp; Live Deployment Proposal)</span>
    <span>Page 2 of 4</span>
  </div>
</div>

<!-- ==================== PAGE 3 ==================== -->
<div class="page">
  <div class="page-content">
    <div class="sub-header">
      <span class="sh-title">Management Dashboard, Business KPIs &amp; Operational Value</span>
      <span class="sh-sub">Day / Week / Month Analytics &bull; Scenario Filtering &bull; CSV Reporting</span>
    </div>

    <h2>7. Management Dashboard &amp; Supported Business KPIs</h2>
    <p>Management monitors workforce attendance, utilization, and timesheet compliance via the <strong>Operations &amp; Work Logs</strong> hub (<span class="code">getAdminDashboardData</span>). Clicking any KPI card or monitoring pill filters the associate roster dynamically without altering aggregate metrics.</p>

    <table>
      <thead>
        <tr>
          <th style="width:21%;">KPI / Metric View</th>
          <th style="width:45%;">Calculation Logic &amp; Data Scope (Verified)</th>
          <th style="width:34%;">Operational Decision Value</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><strong>1. Total Staff / Active In / Not Clocked In</strong></td>
          <td>Total deduplicated active <span class="code">User_Master</span> staff; Active/In counts <span class="code">OPEN</span> / <span class="code">CLOSED</span> / <span class="code">AUTO_CLOSED</span> / <span class="code">Present</span>; Not Clocked In identifies active scheduled staff without punch or full-day leave/off.</td>
          <td>Instant morning attendance audit to identify missing resources by team, shift, or manager.</td>
        </tr>
        <tr>
          <td><strong>2. Staff On Leave &amp; Leave Hours</strong></td>
          <td>Distinct staff on leave + total <span class="code">leave_hours</span> across <span class="code">PL</span>, <span class="code">UL</span>, <span class="code">SL</span>, <span class="code">CL</span>, <span class="code">EL</span>, <span class="code">HL</span>, and <span class="code">PERMISSION</span>. Partial approved leave hours are excluded from missing-hours penalties.</td>
          <td>Separates approved shrinkage from absenteeism; monitors planned vs. unplanned leave trends.</td>
        </tr>
        <tr>
          <td><strong>3. Clock-In Monitoring Scenarios</strong></td>
          <td>4 live clickable pills: <strong>Clocked In</strong>, <strong>Not Clocked In</strong>, <strong>In &ndash; Not Out</strong> (<span class="code">CLOCKED_IN_OPEN</span>), and <strong>Completed</strong> (<span class="code">CLOSED</span> / <span class="code">AUTO_CLOSED</span>).</td>
          <td>Flags staff who started shifts but forgot to clock out, preventing overstated shift lengths.</td>
        </tr>
        <tr>
          <td><strong>4. Timesheet Monitoring Scenarios</strong></td>
          <td>3 live clickable pills evaluating real entries against <span class="code">Required Hrs = max(0, Applicable &minus; Leave)</span>: <strong>Submitted</strong> (&ge; target &minus; 0.25h), <strong>Incomplete</strong> (&lt; target or missing fields), <strong>Not Submitted</strong> (0 work entries; blank baseline rows included cleanly).</td>
          <td>Ensures 100% daily timesheet accountability before payroll/billing cutoffs.</td>
        </tr>
        <tr>
          <td><strong>5. Net Shift Hrs &amp; Avail Prod Hrs</strong></td>
          <td>Net Shift deducts 1h daily break (<span class="code">&gt;5.5h</span>). Available Prod Hrs = <span class="code">Avg Prod HC &times; Applicable Shift Hrs (8h / 7h) &times; Calendar Days</span> (excludes <span class="code">Support</span>, <span class="code">Training</span>, <span class="code">WO</span>, <span class="code">HOLIDAY</span>; 0-login days remain in calendar divisor).</td>
          <td>Establishes an auditable production capacity baseline per client, project, and period.</td>
        </tr>
        <tr>
          <td><strong>6. Active Prod Hrs &amp; Prod Util %</strong></td>
          <td>Active Prod Hrs sums <span class="code">activity_type === 'Production'</span>. <span class="code">Prod Util % = (Active Prod Hrs / Avail Prod Hrs) &times; 100</span>.</td>
          <td>Core operational KPI comparing productive client delivery against paid capacity.</td>
        </tr>
        <tr>
          <td><strong>7. Non-Prod Time (<span class="code">Idle</span>, <span class="code">Down Time</span>, <span class="code">Train</span>, <span class="code">Meet</span>)</strong></td>
          <td>Sums <span class="code">Client Meeting</span>, <span class="code">Internal Meeting</span>, <span class="code">Training</span>, <span class="code">Idle</span>, and <span class="code">Down Time</span> individually in the 17-column Summary and CSV, and combined on the Non-Prod KPI card.</td>
          <td>Pinpoints idle bench time and technical downtime so leads can reallocate staff to active client projects.</td>
        </tr>
      </tbody>
    </table>

    <div class="grid-2" style="margin-bottom:4px;">
      <div class="col-half card">
        <div class="card-title">17-Column Executive Summary &amp; Dynamic Filters</div>
        <ul style="font-size:7.45pt; margin-bottom:0;">
          <li><strong>Executive Summary Table:</strong> Groups Month &times; Project across 17 columns (<span class="code">Days</span>, <span class="code">Prod/Present/Leave/Support HC</span>, <span class="code">Avail/Active Prod Hrs</span>, <span class="code">Training</span>, <span class="code">Idle</span>, <span class="code">Down Time</span>, <span class="code">Meeting</span>, <span class="code">Leave</span>, <span class="code">Deficit/Surplus</span>, <span class="code">Util/Non-Prod %</span>) with <strong>proportional multi-project HC splitting</strong> so cross-project work never double-counts headcount.</li>
          <li><strong>8-Control Roster Filtering:</strong> Combine Search, Clock-In, Clock-Out, Team, Role, Attendance, Timesheet Status, and lightweight Date lookup (<span class="code">_rosterOnly</span> skips summary math); date-aware <span class="code">Edit</span>/<span class="code">WO</span>/<span class="code">HOL</span> target the viewed date.</li>
          <li><strong>Dual Exports:</strong> 1-click <strong>Summary CSV</strong> (17 cols) and <strong>Consolidated Roster CSV</strong> (25 cols, with activity splits &amp; missing hrs).</li>
        </ul>
      </div>
      <div class="col-half card">
        <div class="card-title">Coverage Status on Requested Metrics</div>
        <table style="margin:2px 0 0 0; font-size:7.2pt;">
          <tr><td>Headcount, Present/Absent, Leave &amp; Leave Hrs</td><td><span class="tag tag-green">Supported</span></td></tr>
          <tr><td>Clock-In / Clock-Out &amp; Timesheet States</td><td><span class="tag tag-green">Supported</span></td></tr>
          <tr><td>Total Working, Production, Idle, Down Time Hrs</td><td><span class="tag tag-green">Supported</span></td></tr>
          <tr><td>Team-Wise &amp; Employee-Wise Utilization</td><td><span class="tag tag-green">Supported</span></td></tr>
          <tr><td><strong>Separate QC Hours Category</strong> *(currently inside Prod/Support)*</td><td><span class="tag tag-amber">Proposed</span></td></tr>
        </table>
      </div>
    </div>

    <h2>8. Business Benefits for Senior Management</h2>
    <table>
      <thead>
        <tr>
          <th style="width:27%;">Operational Benefit</th>
          <th style="width:73%;">Tangible Impact Delivered by Existing Solution</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><strong>Centralized Tracking &amp; Accuracy</strong></td>
          <td>Replaces fragmented trackers with one Web App backed by structured Sheets, mandatory shift benchmarks, fixed 1h break logic, and clean 14-column timesheet capture.</td>
        </tr>
        <tr>
          <td><strong>Zero Unaccounted Employees</strong></td>
          <td>Daily Master Sync reconciles active headcount automatically and keeps unsubmitted / leave / Week Off associates visible in monitoring views.</td>
        </tr>
        <tr>
          <td><strong>Faster Reporting &amp; Zero Double-Counting</strong></td>
          <td>Eliminates manual Excel summary preparation via automated Day/Week/Month calculations, idempotent leave hours, and instant 17-column / 25-column CSV downloads.</td>
        </tr>
        <tr>
          <td><strong>Proactive Resource Allocation</strong></td>
          <td>Highlights <span class="code">Idle</span> / <span class="code">Down Time</span> bottlenecks and lets admins update employee Teams, Project Managers, and Default Client/Project assignments directly in Admin Control.</td>
        </tr>
      </tbody>
    </table>
  </div>
  <div class="page-footer">
    <span>Hurix Digital &mdash; Attendance &amp; Timesheet Management Tool (Technical Brief &amp; Live Deployment Proposal)</span>
    <span>Page 3 of 4</span>
  </div>
</div>

<!-- ==================== PAGE 4 ==================== -->
<div class="page">
  <div class="page-content">
    <div class="sub-header">
      <span class="sh-title">Live Web Deployment, Security Governance, Limitations &amp; Roadmap</span>
      <span class="sh-sub">Google Apps Script Web App &bull; Risk Mitigation &bull; Zero-Rebuild Evolution</span>
    </div>

    <h2>9. Live Website Deployment Recommendation (No New DB Required)</h2>
    <p>Publishing directly through <strong>Google Apps Script Web App Deployment</strong> makes the existing tool live for all employees over HTTPS with zero database migration. Wrap the <span class="code">/exec</span> URL inside a corporate <strong>Google Site</strong> or intranet bookmark (already supported by <span class="code">XFrameOptionsMode.ALLOWALL</span>).</p>

    <div class="grid-2" style="margin-bottom:4px;">
      <div class="col-half">
        <table style="margin:0;">
          <thead><tr><th style="width:30%;">Deployment Parameter</th><th>Recommended Setting &amp; Impact</th></tr></thead>
          <tbody>
            <tr><td><strong>Execute As</strong></td><td><span class="code">Me (USER_DEPLOYING)</span> under a shared IT/Admin Workspace service account so staff never need Sheet edit access.</td></tr>
            <tr><td><strong>Who Has Access</strong></td><td><strong>Option A (Preferred):</strong> <span class="code">Anyone within Domain</span> (enforces company Google login + reliable SSO).<br><strong>Option B:</strong> <span class="code">Anyone</span> (if non-Workspace contractors log in via Password; <em>requires session token hardening first</em>).</td></tr>
            <tr><td><strong>Workspace Admin Setup</strong></td><td>Enable Apps Script service for user OUs; approve Drive/Sheets/UserInfo OAuth scopes; authorize 3 installable triggers under the service account; place Sheets &amp; Proof Folder in a shared IT Drive.</td></tr>
            <tr><td><strong>Quotas &amp; Concurrency</strong></td><td>V8 limit is 6 min/execution &amp; ~30 concurrent runs/user. Directory/Client <span class="code">CacheService</span>, <span class="code">_rosterOnly</span> queries, batch writes, parallel dashboard loads &amp; <span class="code">LockService</span> already optimize 80+ staff concurrency.</td></tr>
          </tbody>
        </table>
      </div>
      <div class="col-half">
        <table style="margin:0;">
          <thead><tr><th style="width:32%;">Security Area</th><th>Existing Control vs. Required Pre-Rollout Fix</th></tr></thead>
          <tbody>
            <tr><td><strong>Sheet Isolation</strong></td><td><span class="tag tag-green">Existing</span> Users never touch raw Google Sheets; all writes go through validated server endpoints.</td></tr>
            <tr><td><strong>XSS &amp; Field Stripping</strong></td><td><span class="tag tag-green">Existing</span> <span class="code">stripSensitiveUserFields</span> removes passwords; <span class="code">escapeHtml</span>/<span class="code">Attr</span> guard <span class="code">70</span> UI outputs (incl. <span class="code">proof_url</span> &amp; banners).</td></tr>
            <tr><td><strong>Session / Admin Auth</strong></td><td><span class="tag tag-red">Gap</span> Currently trusts client <span class="code">caller_emp_id</span> if <span class="code">getActiveUser()</span> is empty. <strong>Fix:</strong> Server-signed session tokens in <span class="code">CacheService</span>.</td></tr>
            <tr><td><strong>Password Storage</strong></td><td><span class="tag tag-red">Gap</span> Plaintext passwords in <span class="code">User_Master</span>. <strong>Fix:</strong> Salted SHA-256 hashes (<span class="code">password_hash</span>).</td></tr>
            <tr><td><strong>Drive &amp; Audit Trail</strong></td><td><span class="tag tag-red">Gap</span> <span class="code">DriveHandler.gs</span> sets <span class="code">ANYONE_WITH_LINK</span> &amp; no audit sheet. <strong>Fix:</strong> Restrict to <span class="code">DOMAIN_WITH_LINK</span> + add <span class="code">Audit_Log</span> tab.</td></tr>
          </tbody>
        </table>
      </div>
    </div>

    <h2>10. Current Technical Limitations (Honest Assessment)</h2>
    <ul style="font-size:7.65pt;">
      <li><strong>Full-Sheet Scans at Multi-Year Scale (<span class="code">getDataRange()</span> 55x; <span class="code">flush()</span> 32x):</strong> While <span class="code">User_Master</span> &amp; <span class="code">Client_Master</span> now use <span class="code">CacheService</span> and <span class="code">getResourceRosterForDate</span> skips summary math, attendance/task sheets still load full ranges; quarterly archiving (<span class="code">&gt;90d</span>) is needed above 10k+ rows.</li>
      <li><strong>Lock Serialization &amp; Blocking Alerts:</strong> A single global <span class="code">LockService</span> queues simultaneous peak punches. Dead UI code and ~52 orphaned DOM IDs were cleaned (<span class="code">Index.html</span> now has 0 missing IDs), though 48 <span class="code">alert()</span> popups remain.</li>
      <li><strong>Workflow &amp; Reporting Gaps:</strong> Employee leave submissions mark <span class="code">LEAVE_CLOSED</span> directly without manager approval; <span class="code">QC</span> hours are not separated; no automated Email/Chat alerts for missed clock-ins/outs; associates cannot yet pick past dates inside <span class="code">Log Work Activity</span>; no <span class="code">Holidays_Master</span> calendar.</li>
    </ul>

    <h2>11. Non-Disruptive Enhancement &amp; Deployment Roadmap</h2>
    <div class="svg-box" style="margin:2px 0 4px 0; padding:3px;">
      <svg viewBox="0 0 760 36" width="100%" height="34" xmlns="http://www.w3.org/2000/svg" font-family="Segoe UI, Arial, sans-serif">
        <g font-size="7.4" text-anchor="middle" font-weight="700">
          <polygon points="4,4 180,4 192,18 180,32 4,32" fill="#004b75"/><text x="93" y="16" fill="#fff">Phase 1 (Wk 1-2): Security &amp;</text><text x="93" y="26" fill="#dbeafe" font-weight="400">Token Auth + Live Web Launch</text>
          <polygon points="186,4 370,4 382,18 370,32 186,32 198,18" fill="#0082c8"/><text x="282" y="16" fill="#fff">Phase 2 (Wk 3): UX &amp; Archive</text><text x="282" y="26" fill="#dbeafe" font-weight="400">Toasts, Back-Date Logs, 90d Archive</text>
          <polygon points="376,4 560,4 572,18 560,32 376,32 388,18" fill="#0d9488"/><text x="472" y="16" fill="#fff">Phase 3 (Wk 4-5): Automation</text><text x="472" y="26" fill="#ccfbf1" font-weight="400">Alerts, Approvals &amp; Audit Log</text>
          <polygon points="566,4 756,4 756,32 566,32 578,18" fill="#4f46e5"/><text x="662" y="16" fill="#fff">Phase 4 (Wk 6+): Analytics</text><text x="662" y="26" fill="#e0e7ff" font-weight="400">QC Split, TL Scope, Modular Split</text>
        </g>
      </svg>
    </div>

    <table>
      <thead>
        <tr>
          <th style="width:14%;">Phase</th>
          <th style="width:52%;">Key Deliverables (Layered Without Rebuilding Existing Tool)</th>
          <th style="width:34%;">Management Outcome</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><strong>Phase 1</strong><br>Security &amp; Live Launch</td>
          <td>Move Sheets/Drive to IT service account; enforce server session tokens &amp; SHA-256 password hashes; set Drive proofs to <span class="code">DOMAIN_WITH_LINK</span>; deploy New Version via <span class="code">Anyone within Domain</span> (or token-secured portal URL); pilot 1 team.</td>
          <td>Enterprise-safe live website accessible via company portal URL with zero local setup.</td>
        </tr>
        <tr>
          <td><strong>Phase 2</strong><br>UX &amp; 90d Archive</td>
          <td><em>(Caching, batch writes, parallel load &amp; dead-code cleanup already completed.)</em> Next: replace 48 <span class="code">alert()</span> popups with non-blocking toasts; add mobile card views, User Work Log date picker, &amp; quarterly <span class="code">Archive_YYYY_Q#</span> archival.</td>
          <td>Sub-2-second response even after years of logs and higher mobile associate compliance.</td>
        </tr>
        <tr>
          <td><strong>Phase 3</strong><br>Alerts &amp; Governance</td>
          <td>Add scheduled Email / Google Chat missing clock-in, missing clock-out &amp; daily EOD summary alerts; add Manager Leave Approval queue (<span class="code">Pending/Approved/Rejected</span>), <span class="code">Holidays_Master</span>, and <span class="code">Audit_Log</span>.</td>
          <td>Zero manual follow-ups, controlled leave governance, and complete change traceability.</td>
        </tr>
        <tr>
          <td><strong>Phase 4</strong><br>QC Split &amp; Scale</td>
          <td>Add dedicated <strong>QC</strong> activity category &amp; utilization charts; Team/PM-scoped Lead dashboards; split monolithic <span class="code">Code.gs</span> (7,021L) &amp; <span class="code">Index.html</span> (5,604L) into logical service files.</td>
          <td>Production vs. QC insights, role-scoped lead views, and easier long-term maintenance.</td>
        </tr>
      </tbody>
    </table>

    <div class="callout-primary" style="margin-bottom:0; padding:5px 9px;">
      <strong>12. Management Conclusion &amp; Approval Request:</strong> The Hurix Digital Attendance &amp; Timesheet Management Tool is already developed, tested, and aligned to our shift and utilization rules. Approving <strong>Phase 1 deployment under a Workspace service account with security hardening</strong> lets management go live quickly with centralized attendance governance, accurate timesheets, and real-time operational visibility at minimal cost.
    </div>
  </div>
  <div class="page-footer">
    <span>Hurix Digital &mdash; Attendance &amp; Timesheet Management Tool (Technical Brief &amp; Live Deployment Proposal)</span>
    <span>Page 4 of 4</span>
  </div>
</div>

</body>
</html>
"""

os.makedirs('scratch', exist_ok=True)
with open('scratch/executive_4page_proposal.html', 'w', encoding='utf-8') as f:
    f.write(html)
print('Wrote scratch/executive_4page_proposal.html successfully.')
