import re
from collections import Counter

files = {fn: open(fn, encoding='utf-8').read() for fn in ['Index.html', 'UserView.html', 'AdminView.html', 'Code.gs', 'DriveHandler.gs']}
all_html = files['Index.html'] + '\n' + files['UserView.html'] + '\n' + files['AdminView.html']

# 1. Check all IDs
defined_ids = set(re.findall(r'id=["\']([^"\']+)["\']', all_html))
used_ids = set(re.findall(r'getElementById\(["\']([^"\']+)["\']\)', files['Index.html']))
missing_ids = sorted(used_ids - defined_ids)
print('=== MISSING DOM IDs referenced via getElementById ===')
for mid in missing_ids:
    lines = [i+1 for i, l in enumerate(files['Index.html'].splitlines()) if f'"{mid}"' in l or f"'{mid}'" in l]
    print(f'  {mid} (Index.html lines: {lines})')

# 2. Check all google.script.run endpoints
server_code = files['Code.gs'] + '\n' + files['DriveHandler.gs']
server_funcs = set(re.findall(r'^function\s+([a-zA-Z0-9_]+)\s*\(', server_code, re.M))
print('\n=== google.script.run CALLS vs SERVER FUNCTIONS ===')
idx_lines = files['Index.html'].splitlines()
for i, line in enumerate(idx_lines, 1):
    for m in re.finditer(r'\.([a-zA-Z0-9_]+)\s*\(', line):
        fn = m.group(1)
        # Check if previous lines in window have google.script.run and this looks like an endpoint
        window = '\n'.join(idx_lines[max(0, i-25):i])
        if 'google.script.run' in window and fn in server_funcs:
            print(f'  Index.html:{i} -> {fn} [FOUND]')
        elif 'google.script.run' in window and fn not in ('withSuccessHandler', 'withFailureHandler', 'withUserObject'):
            # heuristic check if chained directly
            if line.strip().startswith('.' + fn + '(') or 'google.script.run.' + fn in line:
                print(f'  Index.html:{i} -> {fn} [{"OK" if fn in server_funcs else "MISSING!"}]')

# 3. Check inline event handlers in HTML
defined_js_funcs = set(re.findall(r'function\s+([a-zA-Z0-9_]+)\s*\(', files['Index.html']))
handlers = re.findall(r'on(?:click|change|submit|input|keydown|keyup|blur|focus)=["\']([^"\']+)["\']', all_html)
print('\n=== MISSING INLINE JS HANDLERS ===')
for h in set(handlers):
    for fn_call in re.findall(r'([a-zA-Z_][a-zA-Z0-9_]*)\s*\(', h):
        if fn_call not in ('if', 'event', 'confirm', 'alert') and fn_call not in defined_js_funcs:
            print(f'  Handler call {fn_call} in: {h}')

# 4. Check duplicate function definitions
print('\n=== DUPLICATE FUNCTIONS ===')
js_func_names = re.findall(r'^\s*function\s+([a-zA-Z0-9_]+)\s*\(', files['Index.html'], re.M)
for k, v in Counter(js_func_names).items():
    if v > 1:
        print(f'  Duplicate JS func: {k} ({v} times)')
gs_func_names = re.findall(r'^function\s+([a-zA-Z0-9_]+)\s*\(', server_code, re.M)
for k, v in Counter(gs_func_names).items():
    if v > 1:
        print(f'  Duplicate GS func: {k} ({v} times)')

# 5. Check raw headers.indexOf in Code.gs
print('\n=== RAW headers.indexOf IN Code.gs ===')
for i, line in enumerate(files['Code.gs'].splitlines(), 1):
    if '.indexOf(' in line and ('header' in line.lower() or 'list' in line.lower()):
        print(f'  Code.gs:{i}: {line.strip()}')

# 6. Check toISOString in Index.html
print('\n=== toISOString TIMEZONE USAGE IN Index.html ===')
for i, line in enumerate(idx_lines, 1):
    if 'toISOString' in line:
        print(f'  Index.html:{i}: {line.strip()}')
