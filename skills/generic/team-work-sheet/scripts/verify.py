"""Check the finished workbook. Run with every stored secret loaded so their values can be searched for.
Needs openpyxl. Prints names and counts only, never values. Exit code 1 means do not share the file."""
import concurrent.futures as cf, glob, os, re, subprocess, sys
import openpyxl

path, work = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(path)
text, links, formulas = [], [], []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                text.append(str(c.value))
            if isinstance(c.value, str) and c.value.startswith('=') and c.data_type == 'f':
                formulas.append((ws.title, c.coordinate, c.value))
            if c.hyperlink and c.hyperlink.target:
                links.append((ws.title, c.coordinate, c.hyperlink.target))
                text.append(c.hyperlink.target)
blob = '\n'.join(text)
failed = False

secret = {k: v for k, v in os.environ.items() if re.search(r'PASSWORD|API_KEY|API_SECRET|TOKEN', k) and len(v) >= 6 and not k.startswith(('CLAUDE', 'ANTHROPIC'))}
found = [k for k, v in secret.items() if v in blob]
print('stored secrets searched', len(secret), '| found', found)
failed |= bool(found)

patterns = {'long digit runs': r'(?<![\w/.=-])\d{11,}(?![\w-])', 'certificate or key blocks': r'BEGIN (CERTIFICATE|.*PRIVATE KEY)',
            'token-like or signed URLs': r'X-Amz-|oauth/authorize|magic-link|gh[pousr]_\w{20}|github_pat_|ATATT', 'password text': r'(?i)password\s*[:=]\s*\S+'}
for name, pattern in patterns.items():
    n = len(re.findall(pattern, blob))
    print(name, n)
    failed |= bool(n)

bad_ranges = []
for sheet, cell, f in formulas:
    for target, end in re.findall(r"'([^']+)'!\$?[A-Z]+\$?2:\$?[A-Z]+\$?(\d+)", f):
        ref = wb[target].auto_filter.ref
        if ref and int(end) != int(re.search(r'(\d+)$', ref).group()):
            bad_ranges.append((sheet, cell, target))
print('formulas', len(formulas), '| ranges that miss rows', bad_ranges[:5])
failed |= bool(bad_ranges)

sources = ''.join(open(f, encoding='utf-8').read() for f in glob.glob(os.path.join(work, '*.json')) + glob.glob(os.path.join(work, 'wa', '*.txt'))
                  if os.path.basename(f) != 'curated.json')
google = r'(?:docs\.google\.com/\w+/d|drive\.google\.com/(?:drive/folders|file/d)|kommodo\.ai/recordings)/([\w-]+)'
cut = sorted({u for *_, u in links if (m := re.search(google, u)) and not re.search(re.escape(m[1]) + r'(?![\w-])', sources)})
print('hyperlinks', len(links), '| unique', len({u for *_, u in links}), '| document ids not in sources', len(cut))
for u in cut:
    print('  ', u)


def status(u):
    r = subprocess.run(['curl', '-s', '-o', '/dev/null', '-w', '%{http_code}', '--max-time', '30', u], capture_output=True, text=True)
    return u, r.stdout


external = sorted({u for *_, u in links if not re.search(r'github\.com|atlassian\.net|/app/timesheet/', u)})
with cf.ThreadPoolExecutor(8) as pool:
    broken = [(c, u) for u, c in pool.map(status, external) if c in ('000', '400', '404', '410')]
print('document links opened', len(external), '| broken', len(broken))
for c, u in broken:
    print('  ', c, u)
failed |= bool(broken)
sys.exit(1 if failed else 0)
