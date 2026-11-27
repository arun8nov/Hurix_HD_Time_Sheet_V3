import re

def test_shift_modification():
    with open('AdminView.html', 'r', encoding='utf-8') as f:
        admin_html = f.read()

    # 1. AdminView.html has adminManualShiftSelect
    assert 'id="adminManualShiftSelect"' in admin_html, "Missing adminManualShiftSelect in AdminView.html"
    assert 'value="General"' in admin_html
    assert 'value="1st"' in admin_html
    assert 'value="Afternoon"' in admin_html
    assert 'value="2nd"' in admin_html
    assert 'value="Shift_Update"' in admin_html
    print("  [PASS] AdminView.html contains adminManualShiftSelect and Shift_Update option!")

    with open('Index.html', 'r', encoding='utf-8') as f:
        index_html = f.read()

    # 2. Index.html supports opening modal with preselectedEmpId and preferredCategory
    assert 'openManagerManualAttendanceModal(preselectedEmpId, preferredCategory)' in index_html or 'openManagerManualAttendanceModal(preselectedEmpId' in index_html
    assert 'onAdminManualEmpChange()' in index_html
    assert 'onAdminManualShiftChange()' in index_html
    assert 'adminManualShiftSelect' in index_html
    assert 'shift_type: shiftVal' in index_html
    print("  [PASS] Index.html handles shift selection, auto-sync, and sends shift_type in payload!")

    # 3. Staff roster has clickable shift badge and Edit button (escaped or raw emp_id)
    assert ('openManagerManualAttendanceModal(\'${safeEmpIdAttr}\', \'Shift_Update\')' in index_html or
            'openManagerManualAttendanceModal(\'${emp.emp_id}\', \'Shift_Update\')' in index_html)
    assert ('openManagerManualAttendanceModal(\'${safeEmpIdAttr}\')' in index_html or
            'openManagerManualAttendanceModal(\'${emp.emp_id}\')' in index_html)
    print("  [PASS] Associate roster includes clickable shift badge and Edit action button!")

    with open('Code.gs', 'r', encoding='utf-8') as f:
        code_gs = f.read()

    # 4. Code.gs handles isShiftOnlyUpdate and shiftType benchmark
    assert 'isShiftOnlyUpdate' in code_gs
    assert 'getShiftStandardHours(shiftType)' in code_gs
    assert ("rowValues[map.shift_type] = shiftType" in code_gs or
            "rowValues[headers.indexOf('shift_type')] = shiftType" in code_gs or
            "rowValues[shiftTypeIdx] = shiftType" in code_gs)
    print("  [PASS] Code.gs processes shift modification, updates shift_type and benchmarks!")

    with open('UserView.html', 'r', encoding='utf-8') as f:
        user_html = f.read()

    # 5. UserView.html leave modal has leaveShiftSelect
    assert 'id="leaveShiftSelect"' in user_html
    print("  [PASS] UserView.html contains leaveShiftSelect for associate leave application!")

if __name__ == '__main__':
    test_shift_modification()
    print("\nALL SHIFT MODIFICATION TESTS PASSED SUCCESSFULLY!")

