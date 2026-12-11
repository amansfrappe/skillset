"""Read-only collectors for team-work-sheet. Standard library only. Run with python3 -I."""
import argparse, base64, datetime as dt, glob, html, io, json, os, re, sqlite3, subprocess, time, urllib.error, urllib.parse, urllib.request, zipfile

SECRET = re.compile(r'(gh[pousr]_\w{20,}|github_pat_\w{20,}|ATATT[\w\-=]{20,}|sk-[\w\-]{20,}|\b[0-9a-f]{15}\b|(?i:password|passwd|pwd|secret|token|api[ _-]?key)\s*[:=\-]\s*\S+|\b\w+[@#]\d{4,6}\b)')

p = argparse.ArgumentParser()
p.add_argument('step', choices=['check', 'github', 'jira', 'timesheets', 'drive', 'wispr', 'whatsapp', 'notes'])
p.add_argument('--config', required=True)
p.add_argument('--work', required=True)
p.add_argument('--from', dest='start', required=True)
p.add_argument('--to', dest='end', required=True)
p.add_argument('--zips', nargs='*', default=None)
A = p.parse_args()
CFG = json.load(open(A.config, encoding='utf-8'))
os.makedirs(A.work, exist_ok=True)
START, END = A.start, A.end
AFTER = (dt.date.fromisoformat(END) + dt.timedelta(days=1)).isoformat()


def out(name):
    return os.path.join(A.work, name)


def save(name, data):
    json.dump(data, open(out(name), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)


def req(url, headers=None, data=None):
    for i in range(5):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=headers or {}, data=data), timeout=60) as r:
                return json.load(r), r.headers
        except urllib.error.HTTPError as e:
            if e.code in (403, 429) and i < 4:
                time.sleep(20 * (i + 1))
                continue
            if e.code >= 500 and i < 2:
                time.sleep(3)
                continue
            raise
        except urllib.error.URLError:
            if i < 2:
                time.sleep(3)
                continue
            raise


def github_headers():
    for name in CFG['github'].get('token_env', ['GITHUB_TOKEN']):
        if os.environ.get(name):
            return {'Authorization': 'Bearer ' + os.environ[name], 'Accept': 'application/vnd.github+json', 'User-Agent': 'team-work-sheet'}
    raise SystemExit('no GitHub token in: ' + ', '.join(CFG['github'].get('token_env', [])))


def jira_auth():
    pre = CFG['jira'].get('env_prefix', 'JIRA')
    base = os.environ[pre + '_URL'].rstrip('/')
    raw = f"{os.environ[pre + '_EMAIL']}:{os.environ[pre + '_API_TOKEN']}".encode()
    return base, {'Authorization': 'Basic ' + base64.b64encode(raw).decode(), 'Accept': 'application/json', 'Content-Type': 'application/json'}


def site_auth(prefix):
    url = os.environ[prefix + '_URL'].rstrip('/')
    return url, {'Authorization': f"token {os.environ[prefix + '_API_KEY']}:{os.environ[prefix + '_API_SECRET']}", 'User-Agent': 'team-work-sheet'}


def folder_entries(folder_id):
    page = subprocess.run(['curl', '-sS', '-L', '--max-time', '60', f'https://drive.google.com/embeddedfolderview?id={folder_id}'], capture_output=True, text=True).stdout
    for block in re.split(r'(?=<div class="flip-entry" )', page)[1:]:
        href = re.search(r'<a href="([^"]+)"', block)
        title = re.search(r'flip-entry-title">(.*?)</div>', block)
        if href and title:
            yield html.unescape(title.group(1)).strip(), html.unescape(href.group(1))


def check():
    def attempt(label, fn):
        try:
            print(f'OK      {label}: {fn()}')
        except KeyError as e:
            print(f'MISSING {label}: no value for {e}')
        except SystemExit as e:
            print(f'MISSING {label}: {e}')
        except urllib.error.HTTPError as e:
            print(f'FAIL    {label}: HTTP {e.code}')
        except Exception as e:
            print(f'FAIL    {label}: {type(e).__name__}')

    def gh(name):
        d, h = req('https://api.github.com/user', {'Authorization': 'Bearer ' + os.environ[name], 'User-Agent': 'team-work-sheet'})
        return f"{d['login']}, expires {h.get('github-authentication-token-expiration') or 'not stated'}"

    def jira():
        base, h = jira_auth()
        req(base + '/rest/api/3/myself', h)
        return 'signed in'

    def site(prefix):
        url, h = site_auth(prefix)
        d, _ = req(url + '/api/method/frappe.auth.get_logged_user', h)
        return 'signed in' if d.get('message') else 'no user returned'

    for name in CFG['github'].get('token_env', []):
        attempt(name, lambda: gh(name))
    attempt('Jira', jira)
    for prefix in CFG.get('sites', []):
        attempt(prefix, lambda: site(prefix))
    for label, folder in CFG.get('drive_folders', {}).items():
        n = len(list(folder_entries(folder)))
        print(f"{'OK     ' if n else 'FAIL   '} Drive folder {label}: {n} entries{'' if n else ' (not link-readable)'}")
    db = os.path.expanduser(CFG.get('wispr_db', ''))
    print(f"{'OK     ' if db and os.path.exists(db) else 'MISSING'} Wispr Flow database")


def github():
    H = github_headers()
    api = 'https://api.github.com'

    def pages(url, limit=50):
        rows = []
        for n in range(1, limit + 1):
            d, _ = req(url + ('&' if '?' in url else '?') + f'per_page=100&page={n}', H)
            items = d['items'] if isinstance(d, dict) else d
            rows += items
            if len(items) < 100:
                break
        return rows

    res = {'prs': {}, 'issues': {}, 'commits': {}, 'repos': []}
    for org in CFG['github']['orgs']:
        repos = pages(f'{api}/orgs/{org}/repos?type=all')
        res['repos'] += [{'name': r['full_name'], 'pushed': r['pushed_at'], 'private': r['private'], 'url': r['html_url']} for r in repos]
        for q in (f'org:{org} updated:>={START}', f'org:{org} is:open'):
            for it in pages(f'{api}/search/issues?q={urllib.parse.quote(q)}&sort=created'):
                repo = it['repository_url'].split('/repos/')[1]
                res['prs' if 'pull_request' in it else 'issues'][f"{repo}#{it['number']}"] = {
                    'repo': repo, 'number': it['number'], 'title': it['title'], 'state': it['state'], 'user': it['user']['login'],
                    'created': it['created_at'], 'closed': it['closed_at'], 'url': it['html_url'], 'body': (it['body'] or '')[:4000]}
    for pr in res['prs'].values():
        d, _ = req(f"{api}/repos/{pr['repo']}/pulls/{pr['number']}", H)
        pr.update(base=d['base']['ref'], head=d['head']['ref'], merged=d['merged_at'], merged_by=(d.get('merged_by') or {}).get('login'),
                  additions=d['additions'], deletions=d['deletions'], files=d['changed_files'])
    for r in res['repos']:
        if (r['pushed'] or '') < START:
            continue
        try:
            branches = pages(f"{api}/repos/{r['name']}/branches")
        except urllib.error.HTTPError as e:
            print('skipped', r['name'], e.code)
            continue
        for b in branches:
            q = f"sha={urllib.parse.quote(b['name'], safe='')}&since={START}T00:00:00Z&until={AFTER}T00:00:00Z"
            for c in pages(f"{api}/repos/{r['name']}/commits?{q}", 20):
                res['commits'].setdefault(c['sha'], {
                    'repo': r['name'], 'sha': c['sha'], 'url': c['html_url'], 'msg': c['commit']['message'][:600],
                    'author': (c.get('author') or {}).get('login') or c['commit']['author']['name'],
                    'date': c['commit']['author']['date'], 'parents': len(c['parents']), 'branch': b['name']})
    save('github.json', res)
    print('prs', len(res['prs']), 'issues', len(res['issues']), 'commits', len(res['commits']))


def adf(n):
    if not n or isinstance(n, str):
        return n or ''
    if n.get('type') == 'text':
        return n.get('text', '')
    if n.get('type') == 'mention':
        return n.get('attrs', {}).get('text', '')
    if n.get('type') in ('inlineCard', 'blockCard'):
        return n.get('attrs', {}).get('url', '')
    s = ''.join(adf(c) for c in n.get('content') or [])
    return s + ('\n' if n.get('type') in ('paragraph', 'heading', 'listItem', 'tableRow') else '')


def jira():
    base, H = jira_auth()
    prefixes = CFG['jira']['key_prefixes']
    key = re.compile(r'\b(' + '|'.join(prefixes) + r')[-_ ]?(\d{1,5})\b', re.I)
    fields = ['summary', 'status', 'assignee', 'reporter', 'created', 'updated', 'resolutiondate', 'issuetype', 'parent', 'description', 'comment', 'project']

    def search(jql):
        rows, token = [], None
        while True:
            body = {'jql': jql, 'maxResults': 100, 'fields': fields, 'expand': 'changelog'}
            if token:
                body['nextPageToken'] = token
            d, _ = req(base + '/rest/api/3/search/jql', H, json.dumps(body).encode())
            rows += d['issues']
            token = d.get('nextPageToken')
            if not token:
                return rows

    projects = ','.join(prefixes)
    issues = {i['key']: i for i in search(f'project in ({projects}) AND (updated >= "{START}" OR statusCategory != Done) ORDER BY key')}
    cited = set()
    for name in ('github.json', 'curated.json', 'timesheets.json'):
        if os.path.exists(out(name)):
            cited |= {f'{a.upper()}-{int(b)}' for a, b in key.findall(open(out(name), encoding='utf-8').read())}
    missing = sorted(cited - set(issues))
    for n in range(0, len(missing), 50):
        chunk = missing[n:n + 50]
        try:
            issues.update({i['key']: i for i in search(f"key in ({','.join(chunk)})")})
        except urllib.error.HTTPError:
            for k in chunk:
                try:
                    issues.update({i['key']: i for i in search(f'key = {k}')})
                except urllib.error.HTTPError:
                    pass
    rows = []
    for i in issues.values():
        f = i['fields']
        who = lambda x: (x or {}).get('displayName', '')
        history = [(h['created'][:16], who(h.get('author')), it['field'], it.get('fromString'), it.get('toString'))
                   for h in (i.get('changelog') or {}).get('histories', []) for it in h['items'] if it['field'] in ('status', 'assignee')]
        rows.append(dict(key=i['key'], url=f"{base}/browse/{i['key']}", type=f['issuetype']['name'], summary=f['summary'],
                         status=f['status']['name'], assignee=who(f.get('assignee')), reporter=who(f.get('reporter')),
                         created=f['created'][:10], updated=f['updated'][:10], resolved=(f.get('resolutiondate') or '')[:10],
                         parent=(f.get('parent') or {}).get('key'), description=adf(f.get('description')),
                         comments=[(c['created'][:10], who(c.get('author')), adf(c['body'])) for c in (f.get('comment') or {}).get('comments', [])],
                         history=sorted(history, key=lambda h: h[0])))
    save('jira.json', rows)
    print('issues', len(rows), '| fetched because something cites them', len(missing))


def timesheets():
    url, H = site_auth(CFG['timesheets']['env_prefix'])
    get = lambda path, **q: req(url + path + ('?' + urllib.parse.urlencode(q) if q else ''), H)[0]['data']
    names = get('/api/resource/Timesheet', filters=json.dumps([['end_date', '>=', START], ['start_date', '<=', END]]), limit_page_length=0, fields=json.dumps(['name']))
    rows = []
    for t in names:
        d = get('/api/resource/Timesheet/' + urllib.parse.quote(t['name']))
        for log in d.get('time_logs', []):
            day = (log.get('from_time') or '')[:10]
            if START <= day <= END:
                rows.append({'sheet': d['name'], 'who': d.get('employee_name') or d.get('owner'), 'status': d.get('status'), 'date': day,
                             'hours': log.get('hours'), 'activity': log.get('activity_type'),
                             'project': log.get('project_name') or log.get('project') or d.get('parent_project'),
                             'desc': re.sub('<[^>]+>', ' ', log.get('description') or '').strip(), 'url': f"{url}/app/timesheet/{d['name']}"})
    save('timesheets.json', rows)
    print('sheets', len(names), 'logs', len(rows), 'people', sorted({r['who'] for r in rows}))


def date_in(name):
    m = re.search(r'(\d{4})-(\d\d)-(\d\d)', name)
    if m:
        return '-'.join(m.groups())
    m = re.search(r'(\d\d)-(\d\d)-(\d{4})', name)
    return f'{m[3]}-{m[2]}-{m[1]}' if m else None


def drive():
    rows, seen = [], set()

    def walk(label, folder, path):
        if folder in seen:
            return
        seen.add(folder)
        for name, url in folder_entries(folder):
            sub = re.search(r'/folders/([\w-]+)', url)
            rows.append({'label': label, 'path': path, 'name': name, 'url': url.split('?')[0], 'date': date_in(name), 'folder': bool(sub)})
            if sub:
                walk(label, sub.group(1), f'{path}/{name}')

    for label, folder in CFG.get('drive_folders', {}).items():
        walk(label, folder, '')
        rows.append({'label': label, 'path': '', 'name': f'{label} deployment folder', 'url': f'https://drive.google.com/drive/folders/{folder}', 'date': None, 'folder': True, 'root': True})
    save('drive.json', rows)
    dest = out('drivefiles')
    os.makedirs(dest, exist_ok=True)
    wanted = re.compile(CFG.get('notes_name_pattern', 'Notes'), re.I)
    trackers = {}
    for r in rows:
        if r['folder']:
            continue
        if re.search(CFG.get('tracker_name_pattern', 'Map'), r['name'], re.I):
            key = (r['label'], re.sub(r'[\d-]{8,}.*', '', r['name']))
            if r['date'] and r['date'] <= AFTER and r['date'] > trackers.get(key, {}).get('date', ''):
                trackers[key] = r
        elif wanted.search(r['name']) and (r['date'] is None or START <= r['date'] <= END):
            fetch(r, dest, '.docx')
    for r in trackers.values():
        fetch(r, dest, '.xlsx')


def fetch(r, dest, ext):
    m = re.search(r'/d/([\w-]+)', r['url'])
    if not m:
        return
    url = f'https://drive.google.com/uc?export=download&id={m[1]}' if ext == '.xlsx' else f'https://docs.google.com/document/d/{m[1]}/export?format=docx'
    path = os.path.join(dest, re.sub(r'[^0-9A-Za-z]+', '_', f"{r['label']} {r['name'].removesuffix(ext)}") + ext)
    subprocess.run(['curl', '-sS', '-L', '--max-time', '90', '-o', path, url])
    print('ok     ' if zipfile.is_zipfile(path) else 'NO ACCESS', os.path.basename(path))


def notes():
    key = re.compile(r'\b(' + '|'.join(CFG['jira']['key_prefixes']) + r')-\d+')
    mark = re.compile(r'not in this|held|excluded|reverted|open questions|currently live', re.I)
    for path in sorted(glob.glob(out('drivefiles/*.docx'))):
        if not zipfile.is_zipfile(path):
            continue
        xml = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
        print('\n=====', os.path.basename(path))
        for block in re.findall(r'<w:tr[ >].*?</w:tr>|<w:p[ >](?:(?!<w:tr[ >]).)*?</w:p>', xml, re.S):
            text = ' '.join(html.unescape(t) for t in re.findall(r'<w:t(?: [^>]*)?>([^<]*)</w:t>', block)).strip()
            if text and (key.search(text) or mark.search(text)):
                print('  ', text[:300])


def wispr():
    db = os.path.expanduser(CFG['wispr_db'])
    con = sqlite3.connect(f'file:{urllib.parse.quote(db)}?mode=ro', uri=True)
    con.row_factory = sqlite3.Row
    q = 'select id,title,createdAt,participantNames,summary from Meetings where isDeleted=0 and createdAt>=? and createdAt<? order by createdAt'
    rows = [dict(r) for r in con.execute(q, (START, AFTER))]
    save('wispr.json', rows)
    with open(out('wispr.md'), 'w', encoding='utf-8') as f:
        for r in rows:
            f.write(f"=== {r['createdAt'][:10]} | {r['id'][:8]} | {r['title']}\n{SECRET.sub('<redacted>', r['summary'] or '')}\n\n")
    print('meetings', len(rows))


def whatsapp():
    cfg = CFG.get('whatsapp', {})
    zips = A.zips or sorted(glob.glob(os.path.expanduser(cfg.get('glob', ''))))
    stamp = re.compile(r'^\[?(\d{1,2})/(\d{1,2})/(\d{2,4}),? (\d{1,2}):(\d\d)(?::\d\d)?\s*([apAP]\.?[mM]\.?)?\]?\s*(?:- )?(.*)$')
    work = re.compile(cfg.get('work_keywords') or r'\b(pr|github|branch|merge|jira|ticket|deploy|uat|prod|erp|bug|error|fix|testing|demo|client|release)\b', re.I)
    links, seen = [], set()
    for z in zips:
        name = re.sub(r'^WhatsApp Chat (with|-) ', '', os.path.basename(z)).removesuffix('.zip')
        slug = re.sub(r'[^A-Za-z0-9]+', '_', name).strip('_')
        with zipfile.ZipFile(z) as f:
            texts = [n for n in f.namelist() if n.endswith('.txt')]
            body = ''.join(io.TextIOWrapper(f.open(n), encoding='utf-8').read() for n in texts)
        msgs, cur = [], None
        for line in body.splitlines():
            line = line.replace(' ', ' ').replace('‎', '')
            m = stamp.match(line)
            if not m:
                if cur:
                    cur[2] += ' / ' + line
                continue
            year = int(m[3]) + (2000 if len(m[3]) == 2 else 0)
            day = dt.date(year, int(m[2]), int(m[1])).isoformat()
            cur = None
            who, sep, text = m[7].partition(': ')
            if sep and START <= day <= END:
                cur = [day, who, text]
                msgs.append(cur)
        if name in cfg.get('personal_chats', []):
            msgs = [m for m in msgs if work.search(m[2])]
        lines, last = [], None
        for day, who, text in msgs:
            text = SECRET.sub('<redacted>', text.replace('<This message was edited>', '').strip())
            if text in ('<Media omitted>', 'null', 'This message was deleted', 'You deleted this message'):
                continue
            if day != last:
                lines.append('## ' + day)
                last = day
            lines.append(f'{who.split()[0]}: {text[:700]}')
            for u in re.findall(r'https://(?:docs\.google\.com|drive\.google\.com|kommodo\.ai|[\w-]+\.atlassian\.net/wiki|[\w-]+\.vercel\.app)[^\s)\]]*', text.replace('https: / ', 'https://')):
                u = u.rstrip('.,')
                if u.split('?')[0] not in seen:
                    seen.add(u.split('?')[0])
                    links.append({'date': day, 'chat': name, 'url': u, 'context': re.sub(r'https?://\S+', '', text)[:120]})
        os.makedirs(out('wa'), exist_ok=True)
        open(out(f'wa/{slug}.txt'), 'w', encoding='utf-8').write('\n'.join(lines))
        print(name, 'messages', len(msgs), '(work lines only)' if name in cfg.get('personal_chats', []) else '')
    save('chatlinks.json', links)
    print('links', len(links))


globals()[A.step]()
