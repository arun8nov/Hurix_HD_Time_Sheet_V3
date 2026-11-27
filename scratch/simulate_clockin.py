def simulate():
    headers = [
        'log_id', 'date', 'emp_id', 'emp_name', 'attendance_status', 'permission_hours',
        'shift_start_time', 'shift_end_time', 'total_shift_hours', 'shrinkage_hours',
        'proof_url', 'shift_status', 'created_at', 'total_break_minutes',
        'active_client', 'active_project', 'shift_type', 'leave_hours'
    ]

    # Row created by saveUserTodayShift
    row = [
        'ATT-20261113-CC1630-123456', '2026-11-13', 'CC1630', 'Naresh Kumar Balaji', 'NOT_CLOCKED_IN',
        '', '', '', '', '', '', 'NOT_CLOCKED_IN', '2026-11-13 09:00:00', 60,
        '', '', 'General', 0
    ]

    data = [headers, row]
    user = {'emp_id': 'CC1630', 'emp_name': 'Naresh Kumar Balaji', 'default_shift': 'General', 'is_active': True}
    todayStr = '2026-11-13'
    payload = {'emp_id': 'CC1630', 'shift_type': 'General'}

    empIdx = headers.index('emp_id')
    dateIdx = headers.index('date')
    statusIdx = headers.index('shift_status')
    attIdx = headers.index('attendance_status')
    startIdx = headers.index('shift_start_time')
    endIdx = headers.index('shift_end_time')
    shiftTypeIdx = headers.index('shift_type')
    logIdIdx = headers.index('log_id')

    userEmpIdLower = str(user['emp_id']).strip().lower()
    cleanUserEmp = ''.join(c for c in userEmpIdLower if c.isalnum())

    targetRowIndex = -1
    existingRowValues = None

    for i in range(len(data) - 1, 0, -1):
        rowDate = data[i][dateIdx]
        rowEmp = str(data[i][empIdx]).strip().lower() if empIdx != -1 else ''
        cleanRowEmp = ''.join(c for c in rowEmp if c.isalnum())
        isEmpMatch = (rowEmp == userEmpIdLower or (cleanUserEmp and cleanRowEmp == cleanUserEmp))

        if isEmpMatch and rowDate == todayStr:
            targetRowIndex = i + 1
            existingRowValues = data[i]
            break

    print(f"targetRowIndex: {targetRowIndex}")
    print(f"existingRowValues statusIdx: {existingRowValues[statusIdx]}")

simulate()

