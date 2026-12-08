import os
import subprocess
import tempfile

edge_path = r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
if not os.path.exists(edge_path):
    alt = r'C:\Program Files\Microsoft\Edge\Application\msedge.exe'
    if os.path.exists(alt):
        edge_path = alt

html_path = os.path.abspath('scratch/executive_4page_proposal.html').replace('\\', '/')
pdf_path = os.path.abspath('Hurix_Attendance_Timesheet_Executive_Proposal.pdf')

with tempfile.TemporaryDirectory(dir='scratch') as profile_dir:
    cmd = [
        edge_path,
        '--headless=new',
        '--disable-gpu',
        f'--user-data-dir={profile_dir}',
        '--no-first-run',
        '--no-default-browser-check',
        '--no-pdf-header-footer',
        f'--print-to-pdf={pdf_path}',
        f'file:///{html_path}'
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
    print('RETURNCODE:', res.returncode)
    if res.stdout:
        print('STDOUT:', res.stdout[:500])
    if res.stderr:
        print('STDERR:', res.stderr[:500])

print('PDF EXISTS:', os.path.exists(pdf_path))
if os.path.exists(pdf_path):
    from pypdf import PdfReader
    r = PdfReader(pdf_path)
    print('PDF BYTES:', os.path.getsize(pdf_path))
    print('PDF PAGES:', len(r.pages))
