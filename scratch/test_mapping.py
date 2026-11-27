# Test client mapping logic
client_master = [
    { 'client_name': 'iMerit', 'project_name': 'AMBALL' },
    { 'client_name': 'iMerit', 'project_name': 'Pravah' },
    { 'client_name': 'Innodata', 'project_name': 'LLM' },
    { 'client_name': 'Innodata', 'project_name': 'Bench / Waiting for Allocation' },
    { 'client_name': 'Hurix Internal', 'project_name': 'Internal Training / Upskilling' },
    { 'client_name': 'Floor', 'project_name': 'Floor' }
]

def map_client(selected_project):
    match = next((c for c in client_master if c['project_name'].strip().lower() == selected_project.strip().lower()), None)
    return match['client_name'] if match else ''

assert map_client('AMBALL') == 'iMerit'
assert map_client('LLM') == 'Innodata'
assert map_client('Pravah') == 'iMerit'
assert map_client('Floor') == 'Floor'
print("All client mapping tests passed successfully!")

