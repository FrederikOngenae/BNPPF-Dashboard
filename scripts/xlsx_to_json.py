#!/usr/bin/env python3
"""
Download MyGuide-progress.xlsx from a SharePoint share link and regenerate
progress.json for the dashboard.

Reads the Modules sheet with the same rules the dashboard's "Import from Excel"
button uses, so the automated output is identical to doing it by hand.

  A row with a Module name in column A starts a new module. Rows after it that
  carry only a Briefing content entry are its subsections. Columns are matched
  by header name, so extra columns and a different order are both fine.

Environment:
  XLSX_URL        SharePoint "Anyone with the link" URL   (required)
  OUT             output path       (default MyGuide-webflow/progress.json)
  ALLOW_PARTIAL   set to 1 to publish even when modules are missing
"""
import os, sys, io, re, json, datetime
import urllib.request, urllib.error, http.cookiejar

OUT = os.environ.get('OUT', 'MyGuide-webflow/progress.json')
URL = os.environ.get('XLSX_URL', '').strip()
ALLOW_PARTIAL = os.environ.get('ALLOW_PARTIAL', '') == '1'
DP_STATES = ['not started', 'draft', 'submitted', 'approved']


def _summary(t):
    p = os.environ.get('GITHUB_STEP_SUMMARY')
    if not p:
        return
    try:
        open(p, 'a', encoding='utf-8').write(t)
    except OSError:
        pass


def die(msg, code=1):
    print('ERROR: ' + msg, file=sys.stderr)
    print('::error::' + ' '.join(msg.split()))
    _summary('\n### Sync failed\n\n' + msg + '\n')
    sys.exit(code)


def note(msg):
    print(msg)
    _summary(msg + '\n\n')


# ------------------------------------------------------------------ download
def _variants(url):
    base = url.split('#')[0]
    seen, out = set(), []

    def add(u):
        if u and u not in seen:
            seen.add(u); out.append(u)

    add(base + ('&' if '?' in base else '?') + 'download=1')
    add(base.split('?')[0] + '?download=1')
    m = re.match(r'^(https?://[^/]+)/:[a-z]:/([a-z])/([^/]+)/([^/?]+)', base, re.I)
    if m:
        host, kind, site, token = m.group(1), m.group(2).lower(), m.group(3), m.group(4)
        for root in (['sites', 'teams'] if kind == 's' else ['personal']):
            add('%s/%s/%s/_layouts/15/guestaccess.aspx?share=%s&download=1' % (host, root, site, token))
            add('%s/%s/%s/_layouts/15/download.aspx?share=%s' % (host, root, site, token))
    return out


UA = ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
      '(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36')


def download(url):
    """A SharePoint anonymous link redirects through an endpoint that issues a
    guest cookie before it hands over the bytes. urllib follows the redirects
    but drops the cookie unless given a jar, so a perfectly good link comes
    back as an HTML sign-in page. Hence the jar, shared across attempts."""
    jar = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    attempts = []
    for cand in _variants(url):
        req = urllib.request.Request(cand, headers={
            'User-Agent': UA,
            'Accept': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,'
                      'application/octet-stream,*/*',
            'Accept-Language': 'en-US,en;q=0.9'})
        try:
            with opener.open(req, timeout=120) as r:
                data, final, ctype = r.read(), r.geturl(), r.headers.get('Content-Type', '')
        except urllib.error.HTTPError as e:
            attempts.append('%s -> HTTP %s' % (cand, e.code)); continue
        except Exception as e:
            attempts.append('%s -> %s' % (cand, e)); continue
        if data[:2] == b'PK':
            note('Downloaded the workbook (%d bytes) via: %s' % (len(data), cand))
            return data
        txt = data[:4000].decode('utf-8', 'replace').lower()
        attempts.append('%s -> %s, %d bytes, content-type %s%s'
                        % (cand, 'HTML sign-in page'
                           if ('sign in' in txt or 'login.microsoftonline' in txt) else 'not a file',
                           len(data), ctype or 'unknown',
                           '' if final == cand else ' [ended at %s]' % final))
    cookies = ', '.join(sorted({c.name for c in jar})) or 'none'
    die('Could not download the workbook as a file. Every URL form was tried and none '
        'returned an .xlsx.\n\nAttempts:\n  ' + '\n  '.join(attempts) +
        '\n\nCookies the server issued: ' + cookies + '\n\n'
        'If the link opens the file in a private browser window but every attempt above is a '
        'sign-in page, the link is fine and something is refusing this client — check '
        'SharePoint admin centre > Policies > Access control. If it also asks you to sign in '
        'privately, re-share with Share > audience > "Anyone with the link" > Can view, and '
        'put the NEW link in the XLSX_URL secret.')


# ------------------------------------------------------------------ coercion
def norm(v):
    return re.sub(r'[^a-z0-9]', '', str('' if v is None else v).lower())


def find_col(headers, *wanted):
    m = {norm(h): h for h in headers if h is not None}
    for w in wanted:
        n = norm(w)
        if n in m:
            return m[n]
        for k in m:
            if k.startswith(n):
                return m[k]
    return None


def to_pct(v):
    if v is None or v == '' or isinstance(v, bool):
        return 0
    try:
        n = float(v) if not isinstance(v, str) else float(v.replace('%', '').replace(',', '.').strip())
    except ValueError:
        return 0
    if 0 < n <= 1:
        n *= 100
    return int(max(0, min(100, round(n))))


def to_int(v):
    if v is None or v == '':
        return 0
    try:
        return max(0, int(round(float(re.sub(r'[^0-9.\-]', '', str(v)) or 0))))
    except ValueError:
        return 0


def to_dp(v):
    if v is None or v == '':
        return 0
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v); return n if 0 <= n < len(DP_STATES) else 0
    n = norm(v)
    if 'approv' in n or 'goedgekeurd' in n or n == '3': return 3
    if 'submit' in n or 'ingediend' in n or n == '2': return 2
    if 'draft' in n or 'ontwerp' in n or n == '1': return 1
    return 0


def to_bool(v):
    if v is True: return True
    if isinstance(v, (int, float)) and not isinstance(v, bool): return int(v) == 1
    return norm(v) in ('yes', 'y', 'true', 'x', '1', 'ja', 'oui')


def cell_str(v):
    if v is None: return ''
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, datetime.date): return v.isoformat()
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()


def sheet_rows(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows: return [], []
    headers = [('' if c is None else str(c).strip()) for c in rows[0]]
    out = []
    for r in rows[1:]:
        d, any_val = {}, False
        for h, val in zip(headers, r):
            if not h: continue
            d[h] = '' if val is None else val
            if val not in (None, ''): any_val = True
        out.append((d, any_val))
    return headers, out


def main():
    if not URL:
        die('XLSX_URL is not set. Add the SharePoint share link as a repository secret '
            'named XLSX_URL (Settings > Secrets and variables > Actions).')
    try:
        from openpyxl import load_workbook
    except ImportError:
        die('openpyxl is not installed.')

    if not os.path.exists(OUT):
        die('%s not found. It carries the structure and settings the dashboard needs; '
            'commit it once before enabling this workflow.' % OUT)
    base = json.load(open(OUT, encoding='utf-8'))

    wb = load_workbook(io.BytesIO(download(URL)), data_only=True, read_only=True)

    ws = None
    for s in wb.sheetnames:
        if norm(s) == 'modules':
            ws = wb[s]; break
    if ws is None:
        for s in wb.sheetnames:
            h, _ = sheet_rows(wb[s])
            if h and find_col(h, 'module') and find_col(h, 'briefingcontent'):
                ws = wb[s]; break
    if ws is None:
        die('No Modules sheet found. Sheets in the workbook: %s' % ', '.join(wb.sheetnames))

    headers, rows = sheet_rows(ws)
    LANGS = base.get('languages') or ['NL', 'FR', 'EN']
    # Every language block repeats the same field names, so they are matched by
    # their "<LANG> <field>" prefix rather than by a plain header lookup.
    LANGCOL = {}
    for L in LANGS:
        LANGCOL[L] = {}
        for key, want in (('pct', 'klaar'), ('fb1', 'fb1'), ('fb2', 'fb2'), ('fin', 'final'),
                          ('deliv', 'delivery'), ('rev', 'review'), ('comp', 'compliance')):
            for h in headers:
                n = norm(h)
                if n.startswith(norm(L)) and want in n:
                    LANGCOL[L][key] = h
                    break
    C = {'mod': find_col(headers, 'module'),
         'bruto': find_col(headers, 'aantalslidesbruto', 'slidesbruto', 'bruto'),
         'netto': find_col(headers, 'aantalslidesnetto', 'slidesnetto', 'netto'),
         'design': find_col(headers, 'designproposal', 'design'),
         'base': find_col(headers, 'basetaal', 'baselanguage', 'base'),
         'brief': find_col(headers, 'briefing'),
         'bcont': find_col(headers, 'briefingcontent')}
    if not C['mod']:
        die('No Module column found. Headers seen: %s' % ', '.join(h for h in headers if h))

    def read_base(row):
        b = str(row.get(C['base']) or '').strip().upper() if C['base'] else ''
        return b if b in LANGS else ''

    def common(row):
        o = {'netto': to_int(row.get(C['netto'])) if C['netto'] else 0,
             'briefing': cell_str(row.get(C['brief'])) if C['brief'] else '',
             'langs': {}}
        for L in LANGS:
            m = LANGCOL.get(L, {})
            o['langs'][L] = {
                'pct': to_pct(row.get(m['pct'])) if m.get('pct') else 0,
                'fb1': to_pct(row.get(m['fb1'])) if m.get('fb1') else 0,
                'fb2': to_pct(row.get(m['fb2'])) if m.get('fb2') else 0,
                'final': to_bool(row.get(m['fin'])) if m.get('fin') else False,
                'delivery': cell_str(row.get(m['deliv'])) if m.get('deliv') else '',
                'review': cell_str(row.get(m['rev'])) if m.get('rev') else '',
                'compliance': to_bool(row.get(m['comp'])) if m.get('comp') else False}
        return o

    mods, cur, n_sub, orphans = [], None, 0, 0
    for row, any_val in rows:
        if not any_val:
            continue
        name = str(row.get(C['mod']) or '').strip()
        label = str(row.get(C['bcont']) or '').strip() if C['bcont'] else ''
        if name:
            cur = common(row)
            cur['name'] = name
            cur['bruto'] = to_int(row.get(C['bruto'])) if C['bruto'] else 0
            cur['design'] = to_dp(row.get(C['design'])) if C['design'] else 0
            cur['base'] = read_base(row) or LANGS[0]
            cur['subs'] = []
            mods.append(cur)
            if label:
                s = common(row); s['label'] = label; s['base'] = read_base(row)
                cur['subs'].append(s); n_sub += 1
            continue
        if cur is None:
            if label: orphans += 1
            continue
        if not label:
            continue
        s = common(row); s['label'] = label; s['base'] = read_base(row)
        cur['subs'].append(s); n_sub += 1

    missing = [L for L in LANGS if not LANGCOL.get(L)]
    if missing:
        die('No columns found for language(s): %s. Each language needs its own block of '
            'columns named like "%s %% klaar", "%s FB 1". Headers seen: %s'
            % (', '.join(missing), LANGS[0], LANGS[0], ', '.join(h for h in headers if h)))
    note('Matched %d modules and %d subsections across %d languages.'
         % (len(mods), n_sub, len(LANGS)))
    if orphans:
        print('  %d row(s) before the first module were ignored.' % orphans)

    if not mods:
        die('No row had a Module name in column A, so nothing could be read.')

    prev = {m.get('name'): m for m in base.get('modules', [])}
    if len(mods) < len(prev) and not ALLOW_PARTIAL:
        die('Only %d modules were read but %d are already published. Refusing to publish, '
            'because the missing ones would disappear from the dashboard. Fix the workbook, '
            'or set ALLOW_PARTIAL=1 if modules really were removed.' % (len(mods), len(prev)))

    base['modules'] = mods
    base['locked'] = True
    base['updated'] = datetime.date.today().isoformat()

    new = json.dumps(base, indent=2, ensure_ascii=False) + '\n'
    old = open(OUT, encoding='utf-8').read() if os.path.exists(OUT) else ''

    def strip_date(s):
        return re.sub(r'"updated":\s*"[^"]*"', '"updated":""', s)

    if strip_date(new) == strip_date(old):
        note('No change in the figures — leaving progress.json alone.')
        return
    open(OUT, 'w', encoding='utf-8').write(new)
    note('Wrote %s' % OUT)


if __name__ == '__main__':
    main()
