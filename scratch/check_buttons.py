with open('Index.html', 'r', encoding='utf-8') as f:
    for idx, line in enumerate(f, 1):
        if idx > 450: break
        l = line.lower()
        if 'shift' in l or 'timer' in l or 'clock' in l or 'badge' in l or 'button' in l:
            print(f"{idx}: {line.strip()[:100]}")
