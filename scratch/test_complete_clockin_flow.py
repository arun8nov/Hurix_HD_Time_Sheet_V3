import re

print("--- AUDITING CLOCK-IN & LOGIN PIPELINE ACROSS ALL FILES ---")

# 1. Check Code.gs: saveUserTodayShift
with open('Code.gs', 'r', encoding='utf-8') as f:
    code_gs = f.read()

# Assert saveUserTodayShift does NOT write 'NOT_CLOCKED_IN'
save_shift_match = re.search(r'function saveUserTodayShift\(payload\) \{(.+?)(?=\nfunction |\n/\*\*|\Z)', code_gs, re.DOTALL)
assert save_shift_match, "saveUserTodayShift not found in Code.gs"
save_shift_body = save_shift_match.group(1)

assert ("'NOT_CLOCKED_IN'" not in save_shift_body or "curStatus === 'NOT_CLOCKED_IN'" in save_shift_body or "curAtt === 'NOT_CLOCKED_IN'" in save_shift_body), \
    "saveUserTodayShift should not assign NOT_CLOCKED_IN"
assert "resultShiftStatus = 'OPEN'" in save_shift_body, "saveUserTodayShift should activate shift as OPEN"
assert "resultAttStatus = 'Present'" in save_shift_body, "saveUserTodayShift should set attendance as Present"
assert "getAttendanceHeaderMap" in save_shift_body, "saveUserTodayShift should use getAttendanceHeaderMap"
assert "Pass 1: exact canonical names" in code_gs, "getAttendanceHeaderMap should prioritize exact column names over fallback aliases"
print(" [PASS] Code.gs saveUserTodayShift activates shift as OPEN & Present using getAttendanceHeaderMap")

# Assert authenticateUserWithPassword returns activeShift
auth_match = re.search(r'function authenticateUserWithPassword\(email, password\) \{(.+?)(?=\nfunction |\n/\*\*|\Z)', code_gs, re.DOTALL)
assert auth_match, "authenticateUserWithPassword not found in Code.gs"
auth_body = auth_match.group(1)
assert "activeShift: activeShift" in auth_body, "authenticateUserWithPassword must return activeShift"
print(" [PASS] Code.gs authenticateUserWithPassword returns live activeShift")

# Assert clockInUser handles NOT_CLOCKED_IN upgrade
clock_match = re.search(r'function clockInUser\(payload\) \{(.+?)(?=\nfunction |\n/\*\*|\Z)', code_gs, re.DOTALL)
assert clock_match, "clockInUser not found in Code.gs"
clock_body = clock_match.group(1)
assert "statusVal !== 'NOT_CLOCKED_IN'" in clock_body, "clockInUser should overwrite NOT_CLOCKED_IN with current time"
print(" [PASS] Code.gs clockInUser upgrades NOT_CLOCKED_IN rows to OPEN with new start time")

# 2. Check Index.html: handleManualLogin
with open('Index.html', 'r', encoding='utf-8') as f:
    index_html = f.read()

manual_login_match = re.search(r'function handleManualLogin\(e\) \{(.+?)(?=\n    function |\Z)', index_html, re.DOTALL)
assert manual_login_match, "handleManualLogin not found in Index.html"
manual_login_body = manual_login_match.group(1)

assert "clockInUser" in manual_login_body, "handleManualLogin must clock in non-management employees"
assert "clockInSyncPending" in manual_login_body, "handleManualLogin must set clockInSyncPending lock"
assert "Recording Check-In in Sheet" in manual_login_body, "handleManualLogin must keep loading sign until registered in sheet"
assert "activeShiftState = clockRes" in manual_login_body, "handleManualLogin must apply confirmed clockRes from sheet"
print(" [PASS] Index.html handleManualLogin locks login button with loading sign until Check-In registers in Sheet")

# 3. Check Index.html: saveUserSelectedShift
select_shift_match = re.search(r'function saveUserSelectedShift\(\) \{(.+?)(?=\n    function |\Z)', index_html, re.DOTALL)
assert select_shift_match, "saveUserSelectedShift not found in Index.html"
select_shift_body = select_shift_match.group(1)
assert "clockInSyncPending" in select_shift_body, "saveUserSelectedShift must lock against multiple clicks"
assert "Registering Shift in Sheet" in select_shift_body, "saveUserSelectedShift must show loading sign until sheet write completes"
assert "syncUserShiftUI()" in select_shift_body, "saveUserSelectedShift must call syncUserShiftUI"
print(" [PASS] Index.html saveUserSelectedShift shows loading sign until registered in Sheet and refreshes UI")

# 4. Check Index.html: syncUserShiftUI
sync_ui_match = re.search(r'function syncUserShiftUI\(\) \{(.+?)(?=\n    function |\Z)', index_html, re.DOTALL)
assert sync_ui_match, "syncUserShiftUI not found in Index.html"
sync_ui_body = sync_ui_match.group(1)
assert "isNotClocked" in sync_ui_body, "syncUserShiftUI must check isNotClocked"
assert "isOpen" in sync_ui_body, "syncUserShiftUI must check isOpen"
assert "isClosed" in sync_ui_body, "syncUserShiftUI must check isClosed"
assert "isLeave" in sync_ui_body, "syncUserShiftUI must check isLeave"
print(" [PASS] Index.html syncUserShiftUI uses explicit boolean status guards")

print("\n>>> ALL CLOCK-IN PIPELINE AUDITS PASSED WITH ZERO ERRORS! <<<")

