import re
import sys

def test_admin_view():
    with open('AdminView.html', 'r', encoding='utf-8') as f:
        content = f.read()

    # Check thead th count in table-ref-summary
    thead_match = re.search(r'<table class="table-ref-summary[^"]*">.*?<thead>(.*?)</thead>', content, re.DOTALL)
    assert thead_match, "Could not find table-ref-summary thead in AdminView.html"
    
    ths = re.findall(r'<th[^>]*>(.*?)</th>', thead_match.group(1))
    print(f"AdminView.html <th> count: {len(ths)}")
    expected_headers = [
        "Month",
        "Project Name",
        "Days",
        "Prod Head Count",
        "Present HC",
        "Leave HC",
        "Support Head Count",
        "Total Available Production Hrs",
        "Active production Hours",
        "Training (Client + Internal)",
        "Idle",
        "Down Time",
        "Meeting (Client + Internal)",
        "Leave",
        "Defficit/Surpluse Hrs",
        "Production Utilization %",
        "Non Productive Hours %"
    ]
    assert len(ths) == 17, f"Expected 17 headers, got {len(ths)}: {ths}"
    for i, (exp, act) in enumerate(zip(expected_headers, ths)):
        clean_act = act.strip()
        assert exp == clean_act, f"Header {i+1} mismatch: expected '{exp}', got '{clean_act}'"
    print("  [PASS] All 17 headers in AdminView.html match expected columns!")

    # Check colspan="17"
    assert 'colspan="17"' in content, "AdminView.html should have colspan=\"17\" for loading state"
    print("  [PASS] colspan=\"17\" confirmed in AdminView.html")

def test_code_gs():
    with open('Code.gs', 'r', encoding='utf-8') as f:
        code = f.read()

    # Check columns in buildProductivitySummaryTable
    cols_match = re.search(r'columns:\s*\[([^\]]+)\]', code)
    assert cols_match, "Could not find columns definition in Code.gs"
    cols = [c.strip().strip("'\"") for c in cols_match.group(1).split(',')]
    cols = [c for c in cols if c]
    print(f"Code.gs columns count: {len(cols)}")
    assert len(cols) == 17, f"Expected 17 columns in Code.gs, got {len(cols)}: {cols}"
    print("  [PASS] Code.gs returns 17 columns!")

    # Check sum of HC instead of average
    assert "sumDailyProdHC" in code
    assert "sumDailyPresentHC" in code
    assert "sumDailyLeaveHC" in code
    assert "sumDailySupportHC" in code
    assert "deficitSurplusHrs" in code
    print("  [PASS] Code.gs accumulates sum of daily HC and deficitSurplusHrs!")

def test_index_html():
    with open('Index.html', 'r', encoding='utf-8') as f:
        content = f.read()

    # Check CSV export headers
    csv_headers_match = re.search(r'function exportSummaryTableCsv\(\)\s*\{.*?var headers = \[([^\]]+)\]', content, re.DOTALL)
    assert csv_headers_match, "Could not find headers in exportSummaryTableCsv()"
    csv_cols = [c.strip().strip("'\"") for c in csv_headers_match.group(1).split(',')]
    csv_cols = [c for c in csv_cols if c]
    print(f"Index.html CSV headers count: {len(csv_cols)}")
    assert len(csv_cols) == 17, f"Expected 17 CSV columns, got {len(csv_cols)}"
    print("  [PASS] exportSummaryTableCsv has all 17 headers!")

    # Check colspan="17" in Index.html loading and empty states
    assert 'colspan="17"' in content, "Index.html should have colspan=\"17\""
    print("  [PASS] Index.html uses colspan=\"17\" for table loading and empty states!")

    # Check mockRes summaryTable
    mock_cols_match = re.search(r'summaryTable:\s*\{\s*columns:\s*\[([^\]]+)\]', content, re.DOTALL)
    assert mock_cols_match, "Could not find mockRes summaryTable columns"
    mock_cols = [c.strip().strip("'\"") for c in mock_cols_match.group(1).split(',')]
    mock_cols = [c for c in mock_cols if c]
    assert len(mock_cols) == 17, f"Expected 17 mock columns, got {len(mock_cols)}"
    print("  [PASS] mockRes summaryTable configured with 17 columns!")

if __name__ == '__main__':
    test_admin_view()
    test_code_gs()
    test_index_html()
    print("\nALL 17-COLUMN SUMMARY AUDIT CHECKS PASSED PERFECTLY!")

