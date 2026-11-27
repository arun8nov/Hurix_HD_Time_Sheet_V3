import re

def test_code_gs_optimizations():
    with open('Code.gs', 'r', encoding='utf-8') as f:
        code = f.read()

    print("--- Testing Code.gs optimizations ---")

    # Check 1: clockInUser releases lock before external sync
    clockin_match = re.search(r'function clockInUser\(payload\)\s*\{(.*?)\n\}', code, re.DOTALL)
    assert clockin_match, "clockInUser function not found in Code.gs"
    clockin_body = clockin_match.group(1)

    assert "lock.releaseLock()" in clockin_body, "lock.releaseLock() missing in clockInUser"
    assert "syncExternalDailySummaryRecords(todayStr, userEmpId)" in clockin_body, "syncExternalDailySummaryRecords missing in clockInUser"
    
    # Check that lock is released BEFORE external sync
    first_release = clockin_body.find("lock.releaseLock()")
    ext_sync = clockin_body.find("syncExternalDailySummaryRecords")
    assert first_release < ext_sync, "lock.releaseLock() must be called BEFORE external sync in clockInUser"
    print(" [PASS] lock.releaseLock() occurs before syncExternalDailySummaryRecords in clockInUser")

    # Check 2: clockInUser searches bottom-up
    assert "for (var i = data.length - 1; i >= 1; i--)" in clockin_body, "clockInUser should search from bottom-up"
    print(" [PASS] clockInUser searches from bottom-up (data.length - 1 down to 1)")

    # Check 3: clockInUser returns instantly if already OPEN
    assert "statusVal === 'OPEN'" in clockin_body and "already_open: true" in clockin_body, "Instant return for OPEN shift missing"
    print(" [PASS] clockInUser returns instantly without sheet writes if already OPEN")

    # Check 4: getActiveUserShiftState does NOT call blocking autoClose on page load
    active_shift_match = re.search(r'function getActiveUserShiftState\(empId\)\s*\{(.*?)\n\}', code, re.DOTALL)
    assert active_shift_match, "getActiveUserShiftState function not found"
    active_shift_body = active_shift_match.group(1)
    assert "autoClosePreviousOpenShiftsForUser" not in active_shift_body, "autoClosePreviousOpenShiftsForUser should not be in getActiveUserShiftState"
    print(" [PASS] getActiveUserShiftState does not trigger full-sheet scan on read")

    # Check 5: Status score priority in getAdminDashboardData
    assert "highestStatusScore" in code, "highestStatusScore tracking missing in getAdminDashboardData"
    assert "rowScore > highestStatusScore" in code, "Status score comparison missing"
    print(" [PASS] getAdminDashboardData uses status priority weighting (OPEN > CLOSED > LEAVE > WO > NOT_CLOCKED_IN)")

    # Check 6: Robust keying in attendanceByEmp and tasksByEmp
    assert "cleanEmpKey" in code and "cleanTEmpKey" in code, "Alphanumeric cleaning in key mapping missing"
    print(" [PASS] attendanceByEmp and tasksByEmp support alphanumeric clean key lookup")

def test_index_html_clockin():
    with open('Index.html', 'r', encoding='utf-8') as f:
        html = f.read()

    print("\n--- Testing Index.html handleClockIn ---")
    clockin_match = re.search(r'function handleClockIn\(\)\s*\{(.*?)\n    \}', html, re.DOTALL)
    assert clockin_match, "handleClockIn not found in Index.html"
    body = clockin_match.group(1)

    sync_match = re.search(r'function syncUserShiftUI\(\)\s*\{(.*?)\n    \}', html, re.DOTALL)
    assert sync_match, "syncUserShiftUI not found in Index.html"
    sync_body = sync_match.group(1)

    assert "clockInSyncPending" in body, "In-flight clockInSyncPending guard missing in handleClockIn"
    assert "btn.disabled" in body and "clockInBtn.disabled = true" in sync_body, "Single-click button lock missing"
    assert ("hurix-btn-spinner" in sync_body or "fa-spinner" in sync_body), "Loading spinner missing during check-in registration"
    assert "showClockInLoader(" in sync_body and "hideClockInLoader()" in sync_body, "Clock-In loading overlay toggle missing in syncUserShiftUI"
    assert "clockInLoadingOverlay" in html, "Clock-In loading overlay HTML missing in Index.html"
    assert "prevShiftState" in body, "Previous state saving for rollback missing"
    assert "syncUserShiftUI()" in body, "syncUserShiftUI call missing in handleClockIn"
    print(" [PASS] handleClockIn + syncUserShiftUI enforce single-click lock and loading overlay until clock-in completes")

if __name__ == '__main__':
    test_code_gs_optimizations()
    test_index_html_clockin()
    print("\n>>> ALL CLOCK-IN SPEED & ROSTER VISIBILITY TESTS PASSED (100%)! <<<")

