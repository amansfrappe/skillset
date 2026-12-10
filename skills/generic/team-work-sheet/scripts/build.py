"""Build the workbook from collected data and curated.json. Needs openpyxl. Run with python -I."""
import argparse, calendar, collections, datetime as dt, glob, json, os, re

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.hyperlink import Hyperlink

p = argparse.ArgumentParser()
p.add_argument('--config', required=True)
p.add_argument('--work', required=True)
p.add_argument('--curated', required=True)
p.add_argument('--from', dest='start', required=True)
p.add_argument('--to', dest='end', required=True)
p.add_argument('--out', required=True)
A = p.parse_args()
CFG = json.load(open(A.config, encoding='utf-8'))
CUR = json.load(open(A.curated, encoding='utf-8'))
START, END = A.start, A.end
D0, D1 = dt.date.fromisoformat(START), dt.date.fromisoformat(END)


def load(name, default):
    path = os.path.join(A.work, name)
    return json.load(open(path, encoding='utf-8')) if os.path.exists(path) else default


GH = load('github.json', {'prs': {}, 'commits': {}})
JIRA = {i['key']: i for i in load('jira.json', [])}
TS = [x for x in load('timesheets.json', []) if START <= x['date'] <= END]
DRIVE = load('drive.json', [])
WISPR = load('wispr.json', [])
CHAT = load('chatlinks.json', [])

BUCKETS = ['Live in production', 'Completed', 'Built, awaiting release', 'In progress / attempted', 'Not started']
DONE = BUCKETS[:2]
PRODUCTS = CFG['products']
PEOPLE = CFG.get('people', {})
STATUS = {'done': ['Done'], 'built': ['Testing UAT', 'Code Review', 'Production Ready'], 'active': ['In Progress', 'Understanding'], **CFG.get('status', {})}
KEY = re.compile(r'\b(' + '|'.join(CFG['jira']['key_prefixes']) + r')[-_ ]?(\d{1,5})\b', re.I)
REVERTED = set(CUR.get('reverted_prs', []))


def keys_in(text):
    return [f'{a.upper()}-{int(b)}' for a, b in KEY.findall(text or '')]


def uniq(seq):
    return list(dict.fromkeys(seq))


def day(s):
    return dt.date.fromisoformat(s[:10]) if s else None


def inside(s):
    return bool(s) and START <= s[:10] <= END


def person(x):
    return PEOPLE.get(x, x or '')


def product_of_ticket(i):
    if i['key'] in CFG.get('ticket_product', {}):
        return CFG['ticket_product'][i['key']]
    for product, pattern in CFG.get('summary_keywords', {}).items():
        if re.search(pattern, i['summary'], re.I):
            return product
    return CFG.get('project_product', {}).get(i['key'].split('-')[0], CFG['default_product'])


def product_of_pr(pr):
    repo = pr['repo'].split('/')[-1]
    return CFG.get('branch_product', {}).get(pr['base']) or CFG.get('repo_product', {}).get(repo, CFG['default_product'])


PRS = {f"{p['repo'].split('/')[-1]}#{p['number']}": p for p in GH['prs'].values()}

tracker_keys = collections.defaultdict(list)
tracker_date = {}
for path in glob.glob(os.path.join(A.work, 'drivefiles', '*.xlsx')):
    book = openpyxl.load_workbook(path, data_only=True)
    sheet = CFG.get('tracker_sheet', 'All PRs (task list)')
    if sheet not in book.sheetnames:
        continue
    rows = list(book[sheet].iter_rows(values_only=True))
    head = [str(h) for h in rows[0]]
    for r in rows[1:]:
        rec = dict(zip(head, r))
        num = re.search(r'\d+', str(rec.get('PR #') or ''))
        if not num:
            continue
        repo = str(rec.get('App') or '')
        match = next((k for k in PRS if k.endswith('#' + num.group()) and k.split('#')[0].lower() == repo.lower()), None)
        match = match or next((f'{r_}#{num.group()}' for r_ in CFG.get('tracker_default_repos', []) if f'{r_}#{num.group()}' in PRS), None)
        if match:
            tracker_keys[match] += keys_in(str(rec.get('Jira / Branch')))
            when = str(rec.get('Deployment Date') or rec.get('Prod Deployment') or '')[:10]
            if re.match(r'\d{4}-\d\d-\d\d', when):
                tracker_date[match] = when


def drive_file(name):
    for r in DRIVE:
        if r['name'].startswith(name) and not r['folder']:
            return r
    raise SystemExit('release notes not found in the Drive listing: ' + name)


releases = []
for r in sorted(CUR.get('releases', []), key=lambda r: r['date']):
    if not inside(r['date']):
        continue
    doc = drive_file(r['notes_name']) if r.get('notes_name') else None
    prs = list(r.get('prs', []))
    prs += [k for k, when in tracker_date.items() if when == r['date'] and k in PRS and product_of_pr(PRS[k]) in r['product'] and k not in REVERTED]
    unknown = [t for t in r.get('tickets', []) if t not in JIRA]
    if unknown:
        raise SystemExit(f"release {r['date']} names tickets missing from jira.json, rerun the jira step: {unknown}")
    releases.append(dict(r, prs=uniq(prs), tickets=uniq(r.get('tickets', [])), url=doc and doc['url'], name=doc and doc['name']))

pr_release = {}
for r in releases:
    for k in r['prs']:
        pr_release.setdefault(k, r)
by_date = {r['date']: r for r in releases}


def release_date_of(k):
    if k in REVERTED:
        return None
    if k in pr_release:
        return pr_release[k]['date']
    when = tracker_date.get(k)
    return when if when and inside(when) else None


mentioned = collections.defaultdict(list)
for i in JIRA.values():
    blob = (i.get('description') or '') + ' '.join(c[2] for c in i['comments'])
    for repo, num in re.findall(r'github\.com/[\w-]+/([\w.-]+)/pull/(\d+)', blob):
        mentioned[f'{repo}#{num}'].append(i['key'])

pr_tickets = {}
for k, pr in PRS.items():
    strong = keys_in(pr['title']) + keys_in(pr['head'])
    found = strong + tracker_keys.get(k, []) + ([] if strong else mentioned.get(k, []))
    pr_tickets[k] = uniq(t for t in (found or keys_in(pr['body'])[:3]) if t in JIRA)

prs_by_ticket = collections.defaultdict(list)
for k, tickets in pr_tickets.items():
    pr = PRS[k]
    if max(pr['created'], pr['merged'] or '', pr['closed'] or '')[:10] < START or pr['created'][:10] > END:
        continue
    for t in tickets:
        prs_by_ticket[t].append(k)

ts_by_ticket = collections.defaultdict(list)
for x in TS:
    for t in uniq(keys_in(x['desc'])):
        ts_by_ticket[t].append(x)

ticket_releases = collections.defaultdict(list)
for r in releases:
    for t in r['tickets']:
        ticket_releases[t].append(r)


def done_date(i):
    moves = [h[0][:10] for h in i['history'] if h[2] == 'status' and h[4] in STATUS['done']]
    return max(moves) if moves else (i['resolved'] or '')[:10]


def activity_dates(i):
    k = i['key']
    dates = [i['created'], i['resolved']] + [h[0] for h in i['history']] + [c[0] for c in i['comments']]
    dates += [x['date'] for x in ts_by_ticket.get(k, [])] + [r['date'] for r in ticket_releases.get(k, [])]
    dates += [PRS[p_][f] for p_ in prs_by_ticket.get(k, []) for f in ('created', 'merged')]
    return {d[:10] for d in dates if inside(d)}


tasks = []
for key, i in JIRA.items():
    acts = activity_dates(i)
    if not acts:
        continue
    st = i['status']
    rels = ticket_releases.get(key, [])
    prs = sorted(prs_by_ticket.get(key, []), key=lambda k: PRS[k]['merged'] or PRS[k]['created'])
    worked = bool(prs or ts_by_ticket.get(key))
    closed = done_date(i) if st in STATUS['done'] else ''
    if closed and closed < START and not rels and not worked:
        continue
    override = CUR.get('overrides', {}).get(key, {})
    notes = []
    if override.get('unreleased'):
        rels = []
    if rels:
        bucket = BUCKETS[0]
        if st not in STATUS['done']:
            notes.append(f'Released, but Jira still shows "{st}".')
        last_release = max(r['date'] for r in rels)
        later = [k for k in prs if PRS[k]['merged'] and PRS[k]['merged'][:10] > last_release and not release_date_of(k) and k not in REVERTED]
        if later:
            notes.append('Later PRs not yet in a recorded release: ' + ', '.join(later) + '.')
    elif st in STATUS['done']:
        bucket = BUCKETS[1]
    elif st in STATUS['built']:
        bucket = BUCKETS[2]
    elif st in STATUS['active'] or worked:
        bucket = BUCKETS[3]
    else:
        bucket = BUCKETS[4]
    bucket = override.get('outcome', bucket)
    if bucket not in BUCKETS:
        raise SystemExit(f'{key}: outcome must be one of {BUCKETS}')
    if override.get('note'):
        notes.append(override['note'])
    links = [('Ticket', key, i['url'])]
    links += [('PR', k + (' (reverted)' if k in REVERTED else ''), PRS[k]['url']) for k in prs]
    links += [('Release notes', r['name'], r['url']) for r in rels if r['url']]
    blob = (i.get('description') or '') + ' '.join(c[2] for c in i['comments'] if inside(c[0]))
    found = re.findall(r'https://(?:docs\.google\.com/(?:document|spreadsheets)/d/[\w-]+|drive\.google\.com/(?:drive/folders|file/d)/[\w-]+|kommodo\.ai/recordings/[\w-]+)', blob)
    links += [('Doc/recording', u.split('/')[2], u) for u in uniq(found)]
    links += [('Timesheet', f"{x['sheet']} {x['date']}", x['url']) for x in ts_by_ticket.get(key, [])[:3]]
    done_in_range = sorted(r['date'] for r in rels) if bucket == BUCKETS[0] else []
    first = done_in_range[0] if done_in_range else (closed if bucket == BUCKETS[1] and closed else None)
    delivered = done_in_range[-1] if done_in_range else first
    tasks.append(dict(product=product_of_ticket(i), ticket=key, ticket_url=i['url'], title=i['summary'], bucket=bucket, status=st,
                      owner=person(i['assignee']), raised=i['created'][:10], last=max(acts), delivered=delivered, first=first,
                      releases=rels if bucket == BUCKETS[0] else [], prs=prs, links=links, acts=acts, span=None, notes=' '.join(notes)))

for o in CUR.get('other_tasks', []):
    finished = o['end'] if o['outcome'] in DONE else None
    tasks.append(dict(product=o['product'], ticket='', ticket_url=None, title=o['title'], bucket=o['outcome'], status='No ticket',
                      owner=o.get('owner', ''), raised=o['start'], last=o['end'], delivered=finished, first=finished, releases=[], prs=[],
                      links=[tuple(x) for x in o.get('links', [])], acts={d for d in (o['start'], o['end']) if inside(d)},
                      span=(o['start'], o['end']), notes=o.get('notes', '')))

unknown = sorted({t['product'] for t in tasks} - set(PRODUCTS))
if unknown:
    raise SystemExit(f'products missing from config "products": {unknown}')
tasks.sort(key=lambda t: (PRODUCTS.index(t['product']), BUCKETS.index(t['bucket']), t['last'], t['title']))
for n, t in enumerate(tasks, 1):
    t['id'], t['row'] = f'T{n:03d}', n + 1

HEAD = PatternFill('solid', fgColor='1F3A5F')
HFONT = Font(name='Arial', bold=True, color='FFFFFF')
FONT = Font(name='Arial', size=10)
BOLD = Font(name='Arial', size=10, bold=True)
LINK = Font(name='Arial', size=10, color='0563C1', underline='single')
wb = openpyxl.Workbook()
last_row = {}


def header(ws, row, names):
    for c, h in enumerate(names, 1):
        cell = ws.cell(row, c, h)
        cell.fill, cell.font, cell.alignment = HEAD, HFONT, Alignment(vertical='center', wrap_text=True)


def table(ws, names, rows, widths, wrap=()):
    header(ws, 1, names)
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            url = None
            if isinstance(v, tuple):
                v, url = v
            if isinstance(v, str):
                v = openpyxl.cell.cell.ILLEGAL_CHARACTERS_RE.sub('', v)[:32000]
            cell = ws.cell(r, c, v if v != '' else None)
            cell.font, cell.alignment = FONT, Alignment(vertical='top', wrap_text=names[c - 1] in wrap)
            if isinstance(v, str) and v.startswith('='):
                cell.data_type = 's'
            if isinstance(v, dt.date):
                cell.number_format = 'dd-mmm-yy'
            if url and v not in (None, ''):
                cell.hyperlink = Hyperlink(ref=cell.coordinate, location=url[1:]) if url.startswith('#') else url
                cell.font = LINK
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[L(c)].width = w
    ws.freeze_panes = 'A2'
    last_row[ws.title] = max(len(rows), 1) + 1
    ws.auto_filter.ref = f'A1:{L(len(names))}{last_row[ws.title]}'


def month_label(d):
    return d.strftime('%b' if D0.year == D1.year else '%b %Y')


months = []
cursor = D0.replace(day=1)
while cursor <= D1:
    full_end = cursor.replace(day=calendar.monthrange(cursor.year, cursor.month)[1])
    s, e = max(cursor, D0), min(full_end, D1)
    name = cursor.strftime('%B' if D0.year == D1.year else '%b %Y')
    if (s, e) != (cursor, full_end):
        name += f' {s.day}-{e.day}'
    months.append((name, s.isoformat(), e.isoformat()))
    cursor = full_end + dt.timedelta(days=1)

summary = wb.active
summary.title = 'Summary'
month_summary = wb.create_sheet('Month Summary')
month_sheets = [wb.create_sheet(name) for name, _, _ in months]
ws = wb.create_sheet('Tasks')

link_rows, first_link = [], {}
for t in tasks:
    for kind, label, url in t['links']:
        first_link.setdefault(t['id'], len(link_rows) + 2)
        link_rows.append([t['id'], t['ticket'] or t['title'][:60], kind, (label, url), url])


def notes_cell(rels):
    r = next((r for r in sorted(rels, key=lambda r: r['date'], reverse=True) if r['url']), None)
    return (r['name'].split(':')[0].strip(), r['url']) if r else ''


rows = []
for t in tasks:
    main = next((k for k in reversed(t['prs']) if k not in REVERTED), None)
    other = next(((label, url) for kind, label, url in t['links'] if kind not in ('Ticket', 'PR', 'Release notes', 'Timesheet')), '')
    n = len(t['links'])
    rows.append([t['id'], t['product'], (t['ticket'], t['ticket_url']) if t['ticket'] else '', t['title'], t['bucket'], t['status'], t['owner'],
                 day(t['raised']), day(t['last']), day(t['delivered']), notes_cell(t['releases']),
                 (main, PRS[main]['url']) if main else '', other, (f'{n} links', f"#'All Links'!A{first_link[t['id']]}") if n else '', t['notes']])
table(ws, ['#', 'Product', 'Ticket', 'Task', 'Outcome', 'Jira status', 'Owner', 'Raised', 'Last activity', 'Delivered on', 'Release notes', 'Latest PR', 'Doc / recording', 'All links', 'Notes'],
      rows, [6, 14, 9, 62, 23, 17, 19, 10, 10, 10, 26, 22, 14, 10, 55], wrap=('Task', 'Owner', 'Notes', 'Release notes'))

ws = wb.create_sheet('Releases')
rows = []
for r in releases:
    head = next((k for k in r['prs'] if k in PRS and PRS[k]['base'] in CFG.get('release_branches', [])), None)
    rows.append([day(r['date']), r['product'], r.get('site', ''), r.get('status', ''), r.get('recorded_as', ''),
                 (r['name'], r['url']) if r['url'] else 'No notes document', ', '.join(r['tickets']), ', '.join(r['prs']),
                 (head, PRS[head]['url']) if head else '', month_label(day(r['date']))])
table(ws, ['Date', 'Product', 'Site', 'Status', 'How it is recorded', 'Deployment notes', 'Tickets', 'Pull requests', 'Key PR', 'Month'], rows,
      [10, 18, 26, 28, 34, 52, 45, 55, 20, 9], wrap=('Status', 'How it is recorded', 'Deployment notes', 'Tickets', 'Pull requests'))
for n, folder in enumerate((r for r in DRIVE if r.get('root')), len(rows) + 4):
    cell = ws.cell(n, 6, folder['name'])
    cell.hyperlink, cell.font = folder['url'], LINK

ws = wb.create_sheet('Pull Requests')
rows = []
for k, pr in sorted(PRS.items(), key=lambda kv: kv[1]['created']):
    state = 'Merged' if pr['merged'] else ('Open' if pr['state'] == 'open' else 'Closed, not merged')
    if pr['created'][:10] > END or (max(pr['created'], pr['merged'] or '', pr['closed'] or '')[:10] < START and state != 'Open'):
        continue
    if k in REVERTED:
        state = 'Merged, then reverted'
    tickets = pr_tickets[k]
    when = release_date_of(k)
    rel = by_date.get(when)
    rows.append([day(pr['created']), day(pr['merged']), product_of_pr(pr), k.split('#')[0], (f"#{pr['number']}", pr['url']), pr['title'], state, pr['base'],
                 person(pr['user']), person(pr['merged_by']), (tickets[0], JIRA[tickets[0]]['url']) if tickets else '', ', '.join(tickets[1:]),
                 (day(when), rel['url']) if rel and rel['url'] else day(when), pr['additions'], pr['deletions'], pr['files'],
                 month_label(day(pr['merged'])) if inside(pr['merged']) else ''])
table(ws, ['Opened', 'Merged', 'Product', 'Repo', 'PR', 'Title', 'State', 'Into branch', 'Author', 'Merged by', 'Ticket', 'Other tickets', 'In production release', 'Lines added', 'Lines removed', 'Files', 'Month merged'],
      rows, [10, 10, 13, 20, 7, 70, 20, 18, 18, 18, 9, 18, 14, 9, 9, 7, 9], wrap=('Title', 'Other tickets'))

ws = wb.create_sheet('Jira Tickets')
rows = []
for t in sorted((t for t in tasks if t['ticket']), key=lambda t: (t['ticket'].split('-')[0], int(t['ticket'].split('-')[1]))):
    i = JIRA[t['ticket']]
    rows.append([(i['key'], i['url']), t['product'], i['type'], i['summary'], i['status'], person(i['assignee']), person(i['reporter']), day(i['created']),
                 day(done_date(i)) if i['status'] in STATUS['done'] else None, day(i['updated']), i['parent'] or '', sum(1 for c in i['comments'] if inside(c[0]))])
table(ws, ['Ticket', 'Product', 'Type', 'Summary', 'Status', 'Assignee', 'Reporter', 'Created', 'Done on', 'Updated', 'Parent', 'Comments in range'], rows,
      [9, 14, 10, 80, 18, 20, 20, 10, 10, 10, 9, 11], wrap=('Summary',))

ws = wb.create_sheet('Meetings')
rows = []
offset = dt.timedelta(minutes=CFG.get('timezone_offset_minutes', 0))
for m in WISPR:
    info = CUR.get('meetings', {}).get(m['id'][:8])
    if not info:
        continue
    when = dt.datetime.fromisoformat(m['createdAt'][:19]) + offset
    names = m.get('participantNames') or []
    if isinstance(names, str):
        names = json.loads(names) if names.startswith('[') else [names]
    names = [n if isinstance(n, str) else n.get('name', '') for n in names]
    tickets = [(t, JIRA[t]['url']) if t in JIRA else t for t in info.get('tickets', [])[:3]]
    rows.append([when.date(), when.strftime('%H:%M'), info['product'], info['title'], info['outcome'], ', '.join(filter(None, names))]
                + tickets + [''] * (3 - len(tickets)) + [month_label(when.date())])
table(ws, ['Date', 'Local time', 'Product', 'Meeting', 'What was discussed or decided', 'Participants', 'Ticket 1', 'Ticket 2', 'Ticket 3', 'Month'], rows,
      [10, 8, 14, 34, 90, 40, 9, 9, 9, 9], wrap=('Meeting', 'What was discussed or decided', 'Participants'))

emails = CUR.get('emails', [])
email_tab = CUR.get('email_tab', 'Emails')
if emails:
    ws = wb.create_sheet(email_tab)
    rows = [[day(e['date']), e['from'], e['to'], e['said'], e.get('open', ''),
             (e['ticket'], JIRA[e['ticket']]['url']) if e.get('ticket') in JIRA else '', month_label(day(e['date']))] for e in emails if inside(e['date'])]
    table(ws, ['Date', 'From', 'To', 'What the mail said', 'Left open / to note', 'Ticket', 'Month'], rows, [10, 28, 18, 105, 40, 9, 9],
          wrap=('From', 'To', 'What the mail said', 'Left open / to note'))

ws = wb.create_sheet('Docs & Recordings')
rows = []
for d_ in CUR.get('docs', []):
    ident = re.search(r'/(?:d|folders|recordings)/([\w-]+)', d_['url'])
    hit = next((c for c in CHAT if (ident and ident[1] in c['url']) or c['url'].split('?')[0] == d_['url'].split('?')[0]), None)
    if not hit:
        raise SystemExit('curated doc link is not in the chats, copy it exactly: ' + d_['url'])
    url = re.match(r'https://[^?#]+', hit['url']).group().rstrip('/.,')
    when = day(d_.get('date') or hit['date'])
    rows.append([when, d_['product'], d_['kind'], (d_['what'], url), d_.get('found_in', hit['chat']), url, month_label(when)])
for r in DRIVE:
    if not r['folder'] and inside(r['date']):
        kind = 'Deployment notes' if re.search(CFG.get('notes_name_pattern', 'Notes'), r['name'], re.I) else 'Deployment file'
        rows.append([day(r['date']), r['label'], kind, (r['name'], r['url']), 'Deployment folder', r['url'], month_label(day(r['date']))])
rows.sort(key=lambda r: r[0])
table(ws, ['Date', 'Product', 'Kind', 'What it is', 'Found in', 'URL', 'Month'], rows, [10, 14, 18, 60, 22, 80, 9], wrap=('What it is',))

ws = wb.create_sheet('Daily Log')
tcfg = CFG.get('timesheets', {})
skip = re.compile(tcfg['skip_pattern'], re.I) if tcfg.get('skip_pattern') else None
rows, skipped = [], 0
for x in sorted(TS, key=lambda x: x['date']):
    if x['activity'] in tcfg.get('skip_activities', []) or (skip and skip.search(x['desc'])):
        skipped += 1
        continue
    urls = [u.rstrip('.,)') for u in re.findall(r'https://[^\s<>"]+', x['desc'])]
    urls = [u for u in uniq(urls) if re.search(r'github\.com|atlassian\.net|docs\.google|drive\.google|kommodo\.ai', u)]
    tickets = [t for t in uniq(keys_in(x['desc'])) if t in JIRA]
    text = re.split(r'\s+(?:Jira:|Ref:)', re.sub(r'\s+', ' ', x['desc']))[0]
    text = re.sub(r'\b\d{9,}\b', lambda m: 'XXXX' + m.group()[-4:], text)
    ref = next((u for u in urls if not (tickets and u.endswith('/' + tickets[0]))), '')
    rows.append([day(x['date']), x['project'], x['activity'], x['hours'], text, (tickets[0], JIRA[tickets[0]]['url']) if tickets else '',
                 ('Open', ref) if ref else '', (x['sheet'], x['url']), x['who'], month_label(day(x['date']))])
table(ws, ['Date', 'Project', 'Activity', 'Hours', 'What was done', 'Ticket', 'Reference', 'Timesheet', 'Who', 'Month'], rows,
      [10, 17, 20, 7, 110, 9, 10, 18, 18, 9], wrap=('What was done', 'Activity'))

ws = wb.create_sheet('Commits')
team = set(PEOPLE) | set(PEOPLE.values())
rows, outsiders = [], 0
for c in sorted(GH['commits'].values(), key=lambda c: c['date']):
    repo = c['repo'].split('/')[-1]
    if not inside(c['date']):
        continue
    if repo in CFG.get('upstream_repos', []) and c['author'] not in team:
        outsiders += 1
        continue
    rows.append([day(c['date']), repo, (c['sha'][:7], c['url']), c['msg'].split('\n')[0], person(c['author']),
                 'Merge' if c['parents'] > 1 else '', c['branch'], month_label(day(c['date']))])
table(ws, ['Date', 'Repo', 'Commit', 'Message', 'Author', 'Merge', 'Seen on branch', 'Month'], rows, [10, 30, 10, 90, 22, 8, 28, 9], wrap=('Message',))

ws = wb.create_sheet('All Links')
table(ws, ['Task #', 'Task', 'Link type', 'Open', 'URL'], link_rows, [8, 50, 15, 55, 90])

CATS = ['Delivered', 'Released again', 'Active, delivered later', 'Follow-up after delivery', 'Active, still open', 'Not started']
for (name, s, e), ws in zip(months, month_sheets):
    found = []
    for t in tasks:
        acts = {a for a in t['acts'] if s <= a <= e}
        if t['span'] and t['span'][0] <= e and t['span'][1] >= s:
            acts.add(max(s, min(e, t['span'][1])))
        first = t['first']
        released = sorted((r for r in t['releases'] if s <= r['date'] <= e), key=lambda r: r['date'])
        if first and s <= first <= e:
            cat, when = 'Delivered', first
        elif released:
            cat, when = 'Released again', released[0]['date']
        elif not acts:
            continue
        else:
            when = max(acts)
            if first and first > e:
                cat = 'Active, delivered later'
            elif first or t['bucket'] in DONE:
                cat = 'Follow-up after delivery'
            else:
                cat = 'Not started' if t['bucket'] == 'Not started' else 'Active, still open'
        found.append((CATS.index(cat), PRODUCTS.index(t['product']), when, t['id'], cat, t, released))
    rows = []
    for _, _, when, tid, cat, t, released in sorted(found, key=lambda x: x[:4]):
        merged = sorted((k for k in t['prs'] if PRS[k]['merged'] and s <= PRS[k]['merged'][:10] <= e), key=lambda k: PRS[k]['merged'])
        note = t['notes']
        dates = sorted({r['date'] for r in t['releases']})
        if len(dates) > 1:
            note = f"Released on {', '.join(day(d).strftime('%d %b') for d in dates)}. {note}".strip()
        rows.append([cat, t['product'], (t['ticket'], t['ticket_url']) if t['ticket'] else '', t['title'], day(when), t['bucket'], t['owner'],
                     day(t['first']), len(merged), (merged[-1], PRS[merged[-1]]['url']) if merged else '', notes_cell(released),
                     (tid, f"#Tasks!A{t['row']}"), note])
    table(ws, ['In this month', 'Product', 'Ticket', 'Task', 'Date', 'Outcome at end of range', 'Owner', 'First delivered', 'PRs merged this month', 'Latest PR this month', 'Release notes', 'Full row', 'Notes'],
          rows, [23, 14, 9, 62, 10, 23, 19, 11, 10, 24, 26, 8, 55], wrap=('Task', 'Owner', 'Release notes', 'Notes'))


def rng(sheet, col):
    return f"'{sheet}'!${col}$2:${col}${last_row[sheet]}"


def between(sheet, col, s, e):
    a, b = day(s), day(e)
    return f'{rng(sheet, col)},">="&DATE({a.year},{a.month},{a.day}),{rng(sheet, col)},"<="&DATE({b.year},{b.month},{b.day})'


def paragraph(ws, row, text, width):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=width)
    cell = ws.cell(row, 1, text)
    cell.font, cell.alignment = FONT, Alignment(wrap_text=True, vertical='top')
    ws.row_dimensions[row].height = 28


ms = month_summary
ms['A1'] = 'Month by month'
ms['A1'].font = Font(name='Arial', bold=True, size=14)
cols = [L(c) for c in range(2, 2 + len(months))]
total_col = L(2 + len(months))
row = 3


def section(title, total=True):
    global row
    header(ms, row, [title] + [m[0] for m in months] + (['Total'] if total else []))
    row += 1


def line(label, values, total=True, font=FONT):
    global row
    ms.cell(row, 1, label).font = font
    for c, v in enumerate(values, 2):
        ms.cell(row, c, v).font = font
    if total:
        ms.cell(row, 2 + len(months), f'=SUM({cols[0]}{row}:{cols[-1]}{row})').font = BOLD
    row += 1


section('Tasks first delivered')
top = row
for product in PRODUCTS:
    line(product, [f'=COUNTIFS({rng(m, "A")},"Delivered",{rng(m, "B")},"{product}")' for m, _, _ in months])
line('Total delivered', [f'=SUM({c}{top}:{c}{row - 1})' for c in cols], font=BOLD)
row += 1
section('Other task movement', total=False)
for cat in CATS[1:]:
    line(cat, [f'=COUNTIF({rng(m, "A")},"{cat}")' for m, _, _ in months], total=False)
row += 1
section('Activity')
activity = [('Production releases', 'Releases', 'A'), ('Pull requests merged', 'Pull Requests', 'B'), ('Commits', 'Commits', 'A'),
            ('Meetings with transcripts', 'Meetings', 'A'), ('Documents and recordings', 'Docs & Recordings', 'A')]
if emails:
    activity.insert(4, ('Emails summarised', email_tab, 'A'))
for label, sheet, col in activity:
    line(label, [f'=COUNTIFS({between(sheet, col, s, e)})' for _, s, e in months])
line('Hours in timesheets', [f"=SUMIFS({rng('Daily Log', 'D')},{between('Daily Log', 'A', s, e)})" for _, s, e in months])
row += 1
for text in ['Each delivered task is counted once, in the month it first reached production or was completed. A later release shows as "Released again".',
             'A task can be active in several months, so "Other task movement" is not added across months.',
             'Outcome and owner are as of the end of the range, not the end of each month.'] + CUR.get('month_notes', []):
    paragraph(ms, row, text, 2 + len(months))
    row += 1
ms.column_dimensions['A'].width = 46
for c in cols + [total_col]:
    ms.column_dimensions[c].width = 16

s = summary
s['A1'] = CFG.get('title', 'Team work: done, attempted and delivered')
s['A1'].font = Font(name='Arial', bold=True, size=14)
s['A2'] = f"{D0.day} {D0:%B %Y} to {D1.day} {D1:%B %Y}. {CFG.get('scope', '')}".strip()
s['A2'].font = FONT
header(s, 4, ['Product'] + BUCKETS + ['All tasks'])
last_product = 4 + len(PRODUCTS)
for r, product in enumerate(PRODUCTS, 5):
    values = [product] + [f"=COUNTIFS({rng('Tasks', 'B')},$A{r},{rng('Tasks', 'E')},{L(c)}$4)" for c in range(2, 7)] + [f'=SUM(B{r}:F{r})']
    for c, v in enumerate(values, 1):
        s.cell(r, c, v).font = FONT
r = last_product + 1
for c, v in enumerate(['Total'] + [f'=SUM({L(c)}5:{L(c)}{last_product})' for c in range(2, 8)], 1):
    s.cell(r, c, v).font = BOLD
r += 2
s.cell(r, 1, 'How to read this, and what is missing').font = BOLD
submitted = sum(1 for x in TS if x['status'] != 'Draft')
standard = [
    'Outcome comes from deployment notes, trackers, release PRs and Jira status. Live sites were not re-tested for this sheet.',
    '"Live in production" means a recorded release includes the ticket.',
    'One row is one ticket or one piece of work without a ticket, so rows differ widely in size. Do not compare people by row count or hours.',
]
if TS:
    standard.append(f"Hours cover {', '.join(sorted({x['who'] for x in TS}))} only; {len(TS) - submitted} of {len(TS)} log rows are draft. Treat them as estimates.")
for n, text in enumerate(standard + CUR.get('notes', []), r + 1):
    paragraph(s, n, text, 7)
s.column_dimensions['A'].width = 44
for c in 'BCDEFG':
    s.column_dimensions[c].width = 20

for ws in wb.worksheets:
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 'landscape', 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
os.makedirs(os.path.dirname(os.path.abspath(A.out)), exist_ok=True)
wb.save(A.out)

print('tasks', len(tasks), dict(collections.Counter(t['bucket'] for t in tasks)))
print('by product', dict(collections.Counter(t['product'] for t in tasks)))
print('releases', len(releases), '| log rows', last_row['Daily Log'] - 1, 'left out', skipped, '| outside commits left out', outsiders)
print('released but not Done:', [t['ticket'] for t in tasks if 'Jira still shows' in t['notes']])
for r_ in releases:
    print(r_['date'], r_['product'], '| tickets', len(r_['tickets']), '| prs', len(r_['prs']))
for (name, _, _), ws in zip(months, month_sheets):
    print(name, dict(collections.Counter(ws.cell(n, 1).value for n in range(2, last_row[name] + 1) if ws.cell(n, 1).value)))
