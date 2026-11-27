import re

def clean_match_str(s):
    return re.sub(r'[\s\-_]', '', str(s or '').upper())

def simulate():
    canonical_projects = {}

    def resolve_canonical_project(raw_c, raw_p):
        c = (raw_c or '').strip() or 'iMerit'
        p = (raw_p or '').strip()
        if not p or p.upper() in ('N/A', 'NA'):
            return None
        clean_key = clean_match_str(c) + '|||' + clean_match_str(p)
        if clean_key not in canonical_projects:
            canonical_projects[clean_key] = {
                'client': c,
                'project': p,
                'display': f"{c} - {p}",
                'clean_key': clean_key
            }
        else:
            existing = canonical_projects[clean_key]
            # If new project string has hyphen/space and existing does not, upgrade display
            if re.search(r'[\s\-_]', p) and not re.search(r'[\s\-_]', existing['project']):
                existing['project'] = p
                existing['display'] = f"{existing['client']} - {p}"
        return canonical_projects[clean_key]

    # Test cases:
    # 1. Arunprakash B has default_project = 'AM-Ball'
    c1 = resolve_canonical_project('iMerit', 'AM-Ball')
    # 2. Dinesh has default_project = 'N/A' -> None
    c2 = resolve_canonical_project('iMerit', 'N/A')
    # 3. Task logged with 'AMBALL'
    c3 = resolve_canonical_project('iMerit', 'AMBALL')
    # 4. Bench user has 'Bench'
    c4 = resolve_canonical_project('iMerit', 'Bench')

    assert c2 is None, "N/A project should resolve to None"
    assert c1['display'] == 'iMerit - AM-Ball'
    assert c3['display'] == 'iMerit - AM-Ball'
    assert c4['display'] == 'iMerit - Bench'
    assert len(canonical_projects) == 2, f"Expected 2 projects, got {len(canonical_projects)}: {canonical_projects}"
    print("[PASS] Canonical project resolution successfully merged 'AMBALL' and 'AM-Ball'!")

if __name__ == '__main__':
    simulate()

