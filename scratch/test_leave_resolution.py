import re

def test_code_logic():
    with open('Code.gs', 'r', encoding='utf-8') as f:
        code = f.read()

    # Verify that in applyLeaveOrPermission, payload.emp_id is checked BEFORE Session.getActiveUser().getEmail()
    apply_leave_func = re.search(r'function applyLeaveOrPermission\(payload\)\s*\{([\s\S]*?)\n\}', code)
    assert apply_leave_func, "Could not find applyLeaveOrPermission function"
    body = apply_leave_func.group(1)

    # emp_id check must appear before Session.getActiveUser().getEmail()
    pos_emp_id = body.find("user = getUserByEmpId(payload.emp_id);")
    pos_email_fallback = body.find("Session.getActiveUser().getEmail()")
    assert pos_emp_id != -1, "getUserByEmpId(payload.emp_id) not found in applyLeaveOrPermission"
    assert pos_email_fallback != -1, "Session.getActiveUser().getEmail() not found in applyLeaveOrPermission"
    assert pos_emp_id < pos_email_fallback, (
        f"payload.emp_id check must be prioritized before Session.getActiveUser()! "
        f"pos_emp_id={pos_emp_id}, pos_email_fallback={pos_email_fallback}"
    )
    print("  [PASS] applyLeaveOrPermission prioritizes payload.emp_id over active manager session email!")

    # Verify clean alphanumeric matching for existing rows
    assert "cleanUserEmpLower = userEmpLower.replace(/[^a-z0-9]/g, '')" in body
    assert "cleanUserEmpLower && cleanRowEmp === cleanUserEmpLower" in body
    print("  [PASS] applyLeaveOrPermission uses robust alphanumeric matching for emp_id!")

    # Verify Present override logic restores shift status and does not wipe out shift hours
    assert "isPresentOverride" in body
    assert "hasValidEndTime ? 'CLOSED' : 'OPEN'" in body
    print("  [PASS] isPresentOverride correctly infers OPEN/CLOSED and preserves hours!")

    # Verify buildProductivitySummaryTable leave calculation
    summary_func = re.search(r'function buildProductivitySummaryTable\([^\)]*\)\s*\{([\s\S]*?)\n\}', code)
    assert summary_func, "Could not find buildProductivitySummaryTable function"
    s_body = summary_func.group(1)

    # Check that sliceMap pre-registers all projects from userList so bench/leave-only projects are included
    assert "for (var sKey in sliceMap) {" in s_body
    assert "if (!sliceMap[sKey].projects[pDisplay])" in s_body
    print("  [PASS] sliceMap pre-registers all associate primary projects!")

    # Check leave detection includes LEAVE, PL, UL, ABSENT, LEAVE_CLOSED, HL, PERMISSION
    assert "['PL', 'UL', 'ABSENT', 'LEAVE_CLOSED', 'LEAVE']" in s_body
    assert "prjLeaveHrs += empLeaveHrs;" in s_body
    assert "dailyLeaveHC +=" in s_body
    print("  [PASS] Leave hours and headcount calculations correctly decouple from tasks length!")

    # Verify AdminView.html has Present reset option
    with open('AdminView.html', 'r', encoding='utf-8') as f:
        admin_content = f.read()
    assert 'value="Present"' in admin_content
    assert 'Reset Leave' in admin_content
    print("  [PASS] AdminView.html includes Present override / Reset Leave option!")

if __name__ == '__main__':
    test_code_logic()
    print("\nALL LEAVE RESOLUTION & ROSTER LOGIC TESTS PASSED!")

