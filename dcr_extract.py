#!/usr/bin/env python3
"""
DCR Extractor
=============
Reads a folder of "Distributor Collection Report" PDFs (many different cinema-software layouts)
and writes ONE Excel file:

    Cinema Name | Movie Name | Week Period | Net Amount | Deduction Amount | Total Amount

One row per report.  Total = Net - Deduction.  Every number is cross-checked
(Net - Deduction = Total, sum of the 7 daily nets = weekly Net, Grand-Total row contains Net,
report date = last day of the period).  Anything uncertain is listed on the "Audit" sheet.

Usage
-----
    python dcr_extract.py "<folder with PDFs>"                  # period is read from the folder name
    python dcr_extract.py "<folder>" -o out.xlsx --period "06-Nov-26 to 12-Nov-26"

Optional side files (same folder as this script):
    manual_entries.csv   rows for scanned / handwritten PDFs that have no text layer
    cinema_aliases.csv   raw_name,canonical_name  -> force a preferred spelling of a cinema name
"""
import argparse, collections, csv, calendar, datetime as dt, os, re, sys
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.comments import Comment

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get('DCR_DATA_DIR') or os.path.join(HERE, 'data')   # manual_entries.csv + cinema_aliases.csv live here
NUM = r'(\d[\d,]*(?:\.\d+)?)'
DEC = r'(\d[\d,]*\.\d+)'
DAYS = r'(?:Fri|Sat|Sun|Mon|Tue|Wed|Thu)'
TITLE_RE = re.compile(r'DISTRIBUTOR COLLECTION REPORT|Distributor Collection|Daily Collection Report|Distributor Report', re.I)
MOVIE_START = re.compile(r'^(RAMAY|RAMYA|AK\b|SCENE|JAILER|UDTA|THE\b|DRISHYAM|BHAI|AADI|418|RAJINI|NAMIT|N M)', re.I)
DISTRIBUTORS = r'(D?HARMA PRODUCTIONS?|DARMA PRODUCTIONS?|DHARMA MOVIES|AUGUST ENTERTAINM?ENT|SONY[\w ]*|AA FILMS?|MARUDHAR[\w ]*|V\.?\s?N EXHIBITORS|UFO|PANORAMA[\w ]*|VK FILMS)'
CINEMA_WORD = re.compile(r'\b(Cinema|Cinemas|Cine|Cineplex|Cineport|Multiplex|Miniplex|Chitra|Chitramandir|Theatre|Talkies|Mandir|Plaza|Gold|BMX|Mahal|Screen)\b', re.I)
ADDRESS_WORDS = re.compile(r'\b(Road|Rd|Mall|Floor|Plot|Stand|Near|Marg|Chowk|Complex|Highway|Phone|Pincode|Survey|Opp)\b', re.I)

def fnum(s):
    return float(s.replace(',', '')) if s else None

def flat(s):
    s = re.sub(r'(\d)\s+,(\d)', r'\1,\2', s)         # "1 ,765.00" -> "1,765.00"
    return re.sub(r'\s+', ' ', s)

def titlecase(s):
    return ' '.join(w.capitalize() for w in s.split())

# ------------------------------------------------------------------ period
def parse_period(folder, override):
    if override:
        m = re.match(r'\s*(\d\d)-(\w{3})-(\d\d)\s+to\s+(\d\d)-(\w{3})-(\d\d)\s*$', override, re.I)
        if not m: raise ValueError('Period must look like "06-Nov-26 to 12-Nov-26"')
        d1 = dt.datetime.strptime('-'.join(m.group(1, 2, 3)), '%d-%b-%y').date()
        d2 = dt.datetime.strptime('-'.join(m.group(4, 5, 6)), '%d-%b-%y').date()
        return override, d1, d2
    m = re.search(r'(\d\d)\.(\d\d)\.(\d\d)\s*TO\s*(\d\d)\.(\d\d)\.(\d\d)', os.path.basename(os.path.normpath(folder)), re.I)
    if not m:
        raise ValueError('Cannot read the period from the folder name. Type it as "06-Nov-26 to 12-Nov-26"')
    d1 = dt.date(2000 + int(m[3]), int(m[2]), int(m[1])); d2 = dt.date(2000 + int(m[6]), int(m[5]), int(m[4]))
    f = lambda d: '%02d-%s-%02d' % (d.day, calendar.month_abbr[d.month], d.year % 100)
    return '%s to %s' % (f(d1), f(d2)), d1, d2

MONTHS = {m.lower(): i for i, m in enumerate(calendar.month_abbr) if m}
TIME_AFTER = re.compile(r'\s*,?\s*\d{1,2}:\d{2}')
def find_dates(text, plain_only=False):
    """All dates in the text. plain_only=True ignores dates that are followed by a clock time (time stamps)."""
    out = set()
    def add(y, mo, d):
        y = y + 2000 if y < 100 else y
        try: out.add(dt.date(y, mo, d))
        except (ValueError, TypeError): pass
    def ok(m): return not (plain_only and TIME_AFTER.match(text, m.end()))
    for m in re.finditer(r'\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})\b', text):
        if ok(m): add(int(m[3]), int(m[2]), int(m[1]))
    for m in re.finditer(r'\b(\d{1,2})[- ]([A-Za-z]{3})[a-z]*[-, ]+(\d{2,4})\b', text):
        if ok(m): add(int(m[3]), MONTHS.get(m[2].lower()), int(m[1]))
    for m in re.finditer(r'\b([A-Za-z]{3})[a-z]* (\d{1,2}), (\d{4})\b', text):
        if ok(m): add(int(m[3]), MONTHS.get(m[1].lower()), int(m[2]))
    return out

WK = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']
def weekday_table_days(text, d1, d2):
    """Counts of 'Fri : 06'-style (weekday + day-of-month) pairs that fall inside the period / on a real date outside it."""
    inside = {(WK[d.weekday()], d.day) for d in (d1 + dt.timedelta(i) for i in range((d2 - d1).days + 1))}
    months = {(d1.year, d1.month), (d2.year, d2.month)}
    pairs = {(m[1], int(m[2])) for m in re.finditer(r'\b(Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\.?\s*[:\-]?\s*(\d{1,2})\b', text)}
    n_out = 0
    for wd, day in pairs - inside:
        for y, mo in months:
            try:
                if WK[dt.date(y, mo, day).weekday()] == wd: n_out += 1; break
            except ValueError: pass
    return len(pairs & inside), n_out

def printed_numbers(F):
    """Every number printed anywhere in the report (rounded to 2 decimals), used to prove a figure was really read from it."""
    out = set()
    for m in re.finditer(r'\d[\d,]*(?:\.\d+)?', F):
        try: out.add(round(float(m[0].replace(',', '')), 2))
        except ValueError: pass
    return out

def date_variants(d):
    mon, full = calendar.month_abbr[d.month], calendar.month_name[d.month]
    return [d.strftime('%d-') + mon + d.strftime('-%y'), d.strftime('%d/%m/%Y'), d.strftime('%d/%m/%y'), d.strftime('%d-%m-%Y'),
            d.strftime('%d-%m-%y'), d.strftime('%d.%m.%Y'), '%02d %s,%d' % (d.day, mon, d.year), '%02d %s %d' % (d.day, mon, d.year),
            '%s %d, %d' % (full, d.day, d.year), '%d %s %d' % (d.day, mon, d.year), '%02d-%s-%d' % (d.day, mon, d.year)]

# ------------------------------------------------------------------ reading
def read_pdf(path):
    pages, heads = [], []
    with pdfplumber.open(path) as pdf:
        for pg in pdf.pages:
            pages.append(pg.extract_text() or '')
        if pdf.pages:
            heads = centered_lines(pdf.pages[0])
    return pages, heads

def centered_lines(page, lo=0.30, hi=0.70):
    """page-1 header lines that sit in the middle of the page (cinema / movie / distributor)."""
    W = page.width
    rows = []
    for w in sorted(page.extract_words(), key=lambda w: (round(w['top'] / 3), w['x0'])):
        if rows and abs(rows[-1][0] - w['top']) < 3: rows[-1][1].append(w)
        else: rows.append([w['top'], [w]])
    out = []
    for _, ws in rows:
        ws = sorted(ws, key=lambda w: w['x0'])
        if re.match(r'(CLASS|Class|OPEN|CL\b|Show Time)', ' '.join(w['text'] for w in ws)): break
        chunks, cur = [], [ws[0]]
        for a, b in zip(ws, ws[1:]):
            if b['x0'] - a['x1'] > 25: chunks.append(cur); cur = [b]
            else: cur.append(b)
        chunks.append(cur)
        for c in chunks:
            if lo < (c[0]['x0'] + c[-1]['x1']) / 2 / W < hi:
                out.append(' '.join(w['text'] for w in c))
    return out

# ------------------------------------------------------------------ names
def clean_cinema(s):
    if not s: return s
    s = s.replace('­', '-')
    s = re.sub(r'^\s*\d+\s*-\s*', '', s)
    s = re.sub(r'\s*-\s*', ' - ', s)
    s = re.sub(r'(\s-\s)+', ' - ', s)
    return re.sub(r'\s+', ' ', s).strip(' ,-.')

def filename_tokens(fn):
    toks = re.split(r'[\s_]+', os.path.splitext(fn)[0].upper())
    out = []
    for t in toks:
        if MOVIE_START.match(t): break
        out.append(t)
    return out

def name_from_filename(fn):
    return titlecase(' '.join(filename_tokens(fn)))

def city_from_filename(fn, header_name):
    have = set(re.findall(r'[A-Z0-9]+', header_name.upper()))
    rest = [t for t in filename_tokens(fn) if t not in have]
    return titlecase(' '.join(rest))

def with_city(name, fn):
    c = city_from_filename(fn, name)
    return '%s - %s' % (name, c) if c else name

# ------------------------------------------------------------------ amounts
def day_table_check(F, net):
    """Independent check: the daily nets printed in the report must add up to the weekly Net.
    Returns True / False / None (no daily table found)."""
    rows = []
    for m in re.finditer(r'\b' + DAYS + r'\s*:\s*\d+\s+\d+\s+[\d,]+((?:\s+[\d,]+\.\d+){1,8})', F):
        rows.append([fnum(x) for x in re.findall(r'[\d,]+\.\d+', m[1])])
    if len(rows) >= 2:
        groups = {}
        for r in rows: groups.setdefault(len(r), []).append(r)
        for g in groups.values():
            if len(g) < 2: continue
            for c in range(len(g[0])):
                if abs(sum(r[c] for r in g[:7]) - net) < 0.05: return True
        return False
    vals = [fnum(x) for x in re.findall(r'\b' + DAYS + r'\s+\d+\s+\d+\s+' + DEC, F)]   # Roongta / K Movie / Om style
    if len(vals) >= 7: return abs(sum(vals[:7]) - net) < 0.05
    return None

def grand_total_contains(F, net):
    found = False
    for m in re.finditer(r'Grand Total[^:\d]*:?([^A-Za-z]{10,170})', F):
        nums = [fnum(x) for x in re.findall(r'\d[\d,]*\.?\d*', m[1]) if re.search(r'\d', x)]
        if len(nums) >= 3:
            found = True
            if any(abs(n - net) < 0.05 for n in nums if n is not None): return True
    return False if found else None

def amounts(F, fam):
    r = dict(net=None, ded=None, total=None, how='', notes=[], flags=[])
    # A. footer "Total Nett : X  Total Deduction(s) : Y  Total : Z"  (Crystal, Bigtree, V2, hand-form)
    m = re.search(r'Total\s+Nett\s*:?\s*(?:Rs\.?)?\s*' + NUM + r'\s+Total\s+Deductions?\s*:?\s*(?:Rs\.?)?\s*' + NUM +
                  r'\s+Total\s*:?\s*(?:Rs\.?)?\s*' + NUM, F)
    if m:
        net, ded, tot = fnum(m[1]), fnum(m[2]), fnum(m[3])
        r.update(net=net, ded=ded, total=tot, how='footer: Total Nett / Deduction / Total')
        if abs(net - ded - tot) > 0.05:                       # footer "Nett" printed the day figure, "Total" is right
            r['net'] = round(tot + ded, 2)
            r['notes'].append('footer Total Nett (%s) inconsistent; Net recomputed as Total + Deduction' % m[1])
        return r
    # B. "Weekly Nett" block (Roongta, Movie Magic, K Movie Star, Om Cineplex, Eylex)
    m = re.search(r'Weekly\s+Nett.*?' + NUM + r'\s+H\.?\s*Cess\s*:\s*' + NUM + r'\s+Rep\.?\s*Bhatta\s*:\s*' + NUM +
                  r'\s+Octroi\s*:\s*' + NUM + r'\s+Others\s*:\s*' + NUM + r'(?:\s+' + DEC + r')?', F)
    if m:
        ded = fnum(m[1]); tot = fnum(m[6]) if m[6] else None
        if tot is None:
            gt = re.search(r'Grand Total\s*:\s*([\d,.\s]+)', F)
            vals = [fnum(x) for x in re.findall(DEC, gt[1])] if gt else []
            if vals and all(v == 0 for v in vals): tot = 0.0; r['notes'].append('report shows no collection')
        if tot is not None:
            r.update(net=round(tot + ded, 2), ded=ded, total=tot, how='Weekly Nett block (Net = Weekly Nett + deductions)')
            return r
    # C. City Plus
    m = re.search(r'Grand Total\s*:\s*\d+\s+' + NUM + r'\s+' + NUM + r'\s+' + NUM + r'\s+' + NUM + r'\s+' + NUM + r'\s+' + NUM, F)
    if m and fam == 'cityplus':
        net = fnum(m[6]); d = re.search(r'Deductions?\s+' + NUM, F); ded = fnum(d[1]) if d else 0.0
        r.update(net=net, ded=ded, total=round(net - ded, 2), how='City Plus: Grand Total net / Deductions')
        return r
    # D. Justickets (Amisha)
    m = re.search(r'Grand Total \(current week\)\s+' + r'\s+'.join([NUM] * 5), F)
    if m:
        net = fnum(m[5]); r.update(net=net, ded=0.0, total=net, how='Justickets: Grand Total (current week)'); return r
    # E. Gunjan hand-form
    if fam == 'gunjan_form':
        m = re.search(r'CAP TOTAL\s+(?:\d+\s+)?' + NUM + r'\s+' + NUM + r'\s+' + NUM, F)
        if m:
            net, ded, printed = fnum(m[1]), fnum(m[2]), fnum(m[3])
            r.update(net=net, ded=ded, total=round(net - ded, 2), how='Gunjan form: weekly total line')
            if abs(net - ded - printed) > 0.05:
                r['notes'].append('the report itself prints Total %.2f but Net - Deduction = %.2f (source arithmetic error)' % (printed, net - ded))
                r['flags'].append('the report contradicts itself: it prints Total %.2f but Net %.2f - Deduction %.2f = %.2f. Confirm with the cinema which is right' % (printed, net, ded, net - ded))
            return r
    # F. Nandan front page (no deductions on this page)
    m = re.search(r'Grand Total\s*:\s*\d+\s+' + r'\s+'.join([NUM] * 5), F)
    if m and fam == 'nandan':
        r.update(net=fnum(m[5]), how='Grand Total (deductions are on the weekly page)'); return r
    return r

def wide_angle(full):
    segs = re.split(r'(?=Movie Name\s*:)', full)
    nets, dates = [], []
    for sg in segs:
        F = flat(sg)
        d = re.search(r'Movie Name\s*:.*?Date\s*:\s*(\d\d-\d\d-\d{2,4})', F)
        g = re.search(r'Grand Total\s+((?:[\d,]+(?:\.\d+)?|-)(?:\s+(?:[\d,]+(?:\.\d+)?|-)){4})', F)
        if d and d[1] not in dates:
            dates.append(d[1]); nets.append(0.0 if (not g or g[1].split()[-1] == '-') else fnum(g[1].split()[-1]))
    return round(sum(nets), 2), dates

# ------------------------------------------------------------------ header
def detect_family(F, first):
    if 'Wide Angle' in F[:250] and ('ESSEM' in F[:100] or 'BALAJI' in F[:100]): return 'wide'
    if 'Copyright Bigtree' in F: return 'bigtree'
    if 'Justickets' in F: return 'justickets'
    if re.search(r'Distributor Collection Report (V2|Day Wise|Week Wise)', first[:200]): return 'v2'
    if F.startswith('DAYS SHOW ADMITS'): return 'nandan_weekly'
    if 'Nandan Cinema' in F[:300]: return 'nandan'
    if 'Distributor Collection' in F[:120] and 'Show Date' in F[:500]: return 'nexus'
    if F.startswith('City Plus'): return 'cityplus'
    if 'GUNJAN CINEPLEX FULL AC' in F[:60]: return 'gunjan_form'
    if re.search(r'Film(?: Name)?\s*:.*?Day\s*:', F[:900]) and 'Daily Collection Report' in F[:900]: return 'daily'
    if 'DISTRIBUTOR COLLECTION REPORT' in F[:400].upper(): return 'crystal'
    return 'unknown'

def header(fam, fn, pages, heads, F):
    h = dict(cinema=None, movie=None, week=None, src='header')
    first = pages[0]
    lines = [l.strip() for l in first.splitlines() if l.strip()]
    wk = re.search(r'Week\s*:?\s*(\d+)', F)
    if wk: h['week'] = int(wk[1])
    cl = [x for x in heads if not TITLE_RE.search(x) and not re.match(r'(Screen|Opposition|\(\d\))', x) and '___' not in x
          and not re.match(r'^(Date|Days|Day|Week|Run|Phone|GSTIN|Pincode)\b', x)]

    if fam == 'bigtree':
        mv = re.search(r'^[^,\n]{2,25},\s*(.+?)\s*\((?:New\s+)?(?:SCREEN|SCR)[^)\n]*\)?\s*@', first, re.I | re.M)
        if not mv:                                    # no show header: movie is the line just before "Date:"
            for i, l in enumerate(lines):
                if re.search(r'\bDate\s*:', l):
                    cand = re.sub(r'\bDate\s*:.*$', '', l).strip() or (lines[i - 1] if i else '')
                    cand = re.sub(r'^.*?\bPhone\s*:\s*', '', cand)
                    cand = re.sub(r'^.*\b\d{5,6}\s+', '', cand).strip()
                    mv = re.match(r'(.+)', cand) if cand else None
                    break
        h['movie'] = mv[1].strip() if mv else None
        cut = next((i for i, l in enumerate(lines) if re.match(r'Class\s+Rate', l)), 6)
        cands = []
        for l in lines[1:cut]:
            if h['movie'] and h['movie'].lower() in l.lower(): continue
            x = re.sub(r'\bWeek\s*:\s*\d+|\bDay\s*:\s*\S+|\bDate\s*:.*|\bOther\b|\bPhone\s*:.*|GSTIN\s*:?\s*\S+|\b[CS]GST\w*|\bU\d{5}[A-Z]{2}\d{4}[A-Z]{3}\d{6}\b|' + DISTRIBUTORS, ' ', l, flags=re.I)
            x = re.sub(r'\s+', ' ', x).strip(' ,.-')
            toks = x.lower().split()
            if len(x) < 4 or ADDRESS_WORDS.search(x) or len(toks) != len(set(toks)): continue
            if not CINEMA_WORD.search(x) and '-' not in x: continue
            cands.append(x)
        h['cinema'] = cands[0] if cands else None
        return h
    if fam == 'justickets':
        h['cinema'] = re.sub(r'\s*Date\s*:.*$', '', lines[0] if not lines[0].lower().startswith('distributor') else lines[1])
        mv = re.search(r'Show,\s*(.+?),\s*\(Screen', F); h['movie'] = mv[1].strip() if mv else None
        return h
    if fam == 'nexus':
        h['cinema'] = lines[0]
        mv = re.search(r'Movie\s*:\s*(.+?)\s+Week', F); h['movie'] = mv[1].strip() if mv else None
        return h
    if fam == 'wide':
        mv = re.search(r'Movie Name\s*:\s*(.+?)\s+Date', F); h['movie'] = mv[1].strip() if mv else None
        city = re.split(r'[ ,]+', lines[1].strip())[-1] if len(lines) > 1 else ''
        h['cinema'] = 'Wide Angle Multiplex - ' + city
        return h
    if fam == 'cityplus':
        mv = re.search(r'Movie\s*:\s*(.+?)\s+Distributor', F); h['movie'] = mv[1].strip() if mv else None
        h['cinema'] = with_city('City Plus', fn)
        return h
    if fam == 'v2':
        if lines and not re.match(r'Distributor', lines[0], re.I):
            h['cinema'] = lines[0]
            mv = re.search(r'Movie Name\s*:\s*(.+?)\s+Week', F); h['movie'] = mv[1].strip() if mv else None
            return h
        for l in lines[1:9]:
            x = re.sub(r'\s*(Date|Days)\s*:.*$', '', l).strip()
            if not x or re.match(r'(Week|GST|\d{2}[A-Z]{5}|Release|Movie|Class|Ramayana|Show|Total|Screen|WeekDay|Ticketnew)', x, re.I) or re.search(DISTRIBUTORS, x, re.I) or 'Flims' in x: continue
            h['cinema'] = x; break
        mv = re.search(r'Movie Name\s*:\s*(.+?)\s+Week', F) or re.search(r'(?:^|\n)\s*([^\n]*?)\s+WeekDay', first)
        h['movie'] = mv[1].strip() if mv else None
        return h
    if fam in ('nandan', 'nandan_weekly'):
        cn = [l for l in lines if re.search(r'Nandan Cinema\s*\W+\s*Mandvi', l)]
        h['cinema'] = re.sub(r'\s+(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday|Day\s*:).*$', '', re.sub(r'\s{2,}.*', '', cn[0])) if cn else None
        h['movie'] = 'RAMAYAN 1' if fam == 'nandan' else None; h['week'] = 1
        return h
    if fam == 'gunjan_form':
        h['cinema'] = 'Gunjan Cineplex - ' + titlecase(lines[1].split()[0]) if len(lines) > 1 else 'Gunjan Cineplex'
        h['movie'] = 'RAMAYANA' if 'रामायण' in first else None
        w = re.search(r'RUN\s+\d+\s+WEEK\s+(\d+)(?:\s+(\d+))?', F)
        h['week'] = int(w[2] or w[1]) if w else None
        return h
    if fam == 'daily':
        fm = re.search(r'Film(?: Name)?\s*:\s*(.+?)\s+Day\s*:', F); h['movie'] = fm[1].strip() if fm else None
        name = lines[0]
        if name.upper() == 'ROONGTA' and len(lines) > 1:
            name = re.split(r'\s+(?:Near|STH|\d)|,', lines[1])[0].strip()
            if ADDRESS_WORDS.search(name) or re.match(r'\d', name) or re.search(r'\bmall\b', name, re.I): name = 'Roongta'
        h['cinema'] = with_city(name, fn)
        return h
    if fam == 'crystal' and cl:
        h['cinema'] = cl[0]; h['movie'] = cl[1] if len(cl) > 1 else None
    return h

def tidy_movie(m):
    if not m: return m
    m = re.sub(r'\s*\(\d{1,2}-[A-Za-z]{3}-\d{2,4}\)\s*$', '', m.strip())          # trailing (05-Nov-26)
    m = re.sub(r'\s*\([^()]*?(?=\s*\()', '', m)                                    # cut-off fragment such as "(2D HI" before "(2D)"
    if m.count('(') > m.count(')'): m += ')' * (m.count('(') - m.count(')'))
    seen, out = set(), []
    for tok in re.split(r'(\([^()]*\))', m):                                          # drop repeated "(Hindi) ... (Hindi)"
        if tok.startswith('(') and tok.lower() in seen: continue
        if tok.startswith('('): seen.add(tok.lower())
        out.append(tok)
    return re.sub(r'\s+', ' ', ''.join(out)).strip()

def screen_tag(first):
    m = re.search(r'Screen\s*:\s*(Screen\s*\d+|\d+)\s*(?:\n|$|Date|\s{2,})', first)
    m2 = re.search(r'Screen\s*:\s*(Screen\s*\d+)\s+(?!Screen)', first)
    mm = m or m2
    if mm and not re.search(r'Screen\s*:\s*Screen\s*\d+\s+Screen\s*\d+', first):
        v = mm[1]; v = re.sub(r'^(\d+)$', r'Screen \1', v); return re.sub(r'Screen\s*(\d+)', r'Screen \1', v)
    return None

# ------------------------------------------------------------------ one PDF
def process(path, ctx):
    fn = os.path.basename(path)
    R = dict(file=fn, cinema=None, movie=None, week=None, net=None, ded=None, total=None, fam='', how='', src='header',
             flags=[], notes=[], date_ok=None, screen=None, status='', verified=[])
    try:
        pages, heads = read_pdf(path)
    except Exception as e:
        R['flags'].append('UNREADABLE: %s' % e); R['status'] = 'REVIEW'; return [R]
    full = '\n\f\n'.join(pages)
    if len(full.strip()) < 50:
        if fn in ctx['manual']:
            rows = []
            for m in ctx['manual'][fn]:
                ded = (m['deduction'] or '').strip()
                r = dict(R, cinema=m['cinema'], movie=tidy_movie(m['movie']), week=int(m['week']), net=float(m['net']),
                         ded=float(ded) if ded != '' else None, fam='manual (scanned)', how='manual_entries.csv',
                         src='manual', notes=[m['note']] if m['note'] else [], flags=[], date_ok=True,
                         verified=['figures typed in from the scan and checked against the image'])
                r['total'] = round(r['net'] - r['ded'], 2) if r['ded'] is not None else None
                if r['ded'] is None: r['flags'].append('deduction not available, so Total is left blank'); r['status'] = 'REVIEW'
                else: r['status'] = 'MANUAL'
                rows.append(r)
            return rows
        R.update(fam='scanned', status='REVIEW')
        if fn in ctx.get('manual_other', {}):
            R['flags'].append('SCANNED: manual_entries.csv has figures for this file only for another period (%s). Add the figures for %s' % (', '.join(sorted(ctx['manual_other'][fn])), ctx['period']))
        else:
            R['flags'].append('SCANNED / no text layer: add the figures to manual_entries.csv (with the period %s)' % ctx.get('period', ''))
        return [R]
    F = flat(full); first = pages[0]
    fam = detect_family(F, first); R['fam'] = fam
    h = header(fam, fn, pages, heads, F)
    R.update(cinema=h['cinema'], movie=h['movie'], week=h['week'])
    if fam == 'wide':
        net, dates = wide_angle(full)
        R.update(net=net, ded=0.0, total=net, how='sum of %d daily Grand Totals' % len(dates))
        if len(dates) != 7: R['flags'].append('found %d of 7 daily reports' % len(dates))
        else: R['verified'].append('7 daily reports found')
        bad = [d for d in dates if not any(ctx['start'] <= x <= ctx['end'] for x in find_dates(d))]
        if bad: R['flags'].append('daily report(s) dated outside the period: %s' % ', '.join(bad))
        elif dates: R['verified'].append('every daily report is dated inside the period')
        R['notes'].append('layout has no deduction block (Deduction = 0)')
    else:
        a = amounts(F, fam)
        R.update(net=a['net'], ded=a['ded'], total=a['total'], how=a['how']); R['notes'] += a['notes']; R['flags'] += a['flags']
    if R['net'] is None:
        R['flags'].append('NET NOT FOUND')
    else:
        if fam != 'wide':
            s = day_table_check(F, R['net'])
            if s is False: R['flags'].append('daily nets in the report do not add up to Net')
            if s is None: R['notes'].append('no daily table to cross-check')
            if s is True: R['verified'].append('7 daily nets add up to Net')
            g = grand_total_contains(F, R['net'])
            if g is False: R['flags'].append('Grand Total row does not contain Net')
            if g is True: R['verified'].append('Grand Total row holds Net')
            if s is not True and any(n.startswith('footer Total Nett') for n in R['notes']):
                R['flags'].append('the footer Net is inconsistent and no daily table confirms the recomputed Net')
            S = printed_numbers(F)
            if round(R['net'], 2) in S: R['verified'].append('Net is printed in the report')
            else: R['flags'].append('Net %.2f is not printed anywhere in the report' % R['net'])
            if R['ded'] not in (None, 0, 0.0):
                if round(R['ded'], 2) in S: R['verified'].append('Deduction is printed in the report')
                else: R['flags'].append('Deduction %.2f is not printed anywhere in the report' % R['ded'])
        if R['ded'] is not None and R['total'] is not None and abs(R['net'] - R['ded'] - R['total']) > 0.05:
            R['flags'].append('Net - Deduction != Total')
        elif R['ded'] is not None and R['how'].startswith('footer'):
            R['verified'].append('Net - Deduction = printed Total')
        if R['ded'] is not None and R['total'] is None: R['total'] = round(R['net'] - R['ded'], 2)
    body = '\n'.join(l for l in pages[0].splitlines() if not re.search(r'print|stamp|generat', l, re.I))      # print / generated-on dates say nothing about the week
    inper = sorted(d for d in find_dates(body, plain_only=True) if ctx['start'] <= d <= ctx['end'])
    n_in, n_out = weekday_table_days(F, ctx['start'], ctx['end'])
    R['date_ok'] = bool(inper) or n_in >= 5
    if fam != 'wide':
        if n_out >= 5 and n_in < 5:
            R['date_ok'] = False
            R['flags'].append('this report belongs to a different week: its weekday table (e.g. Fri 06 ... Thu 12) is outside %s' % ctx['period'])
        elif inper or n_in >= 5:
            R['verified'].append('report date / weekday table is inside the period')
            if inper and inper[-1] != ctx['end'] and n_in < 5:
                R['notes'].append('report is dated %s (not the last day of the period) - film probably stopped running' % inper[-1].strftime('%d-%b-%y'))
        else:
            R['date_ok'] = False
            R['flags'].append('no report date inside the period %s (time stamps such as print or last-sale time do not count)' % ctx['period'])
    if R['cinema']:
        R['cinema'] = clean_cinema(R['cinema'])
        if len(R['cinema']) < 4: R['cinema'] = None
    if not R['cinema']:
        R['cinema'] = name_from_filename(fn); R['src'] = 'file name'
    if not R['movie']: R['flags'].append('movie name missing')
    if R['week'] is None: R['flags'].append('week missing')
    R['movie'] = tidy_movie(R['movie'])
    R['screen'] = screen_tag(first)
    return [R]

# ------------------------------------------------------------------ post processing
def merge_nandan(rows):
    weekly = [r for r in rows if r['fam'] == 'nandan_weekly']
    for w in weekly:
        w['dead'] = True
        for r in rows:
            if r['fam'] == 'nandan' and r['net'] is not None and w['net'] is not None and abs(r['net'] - w['net']) < 0.05 and r['ded'] is None:
                r['ded'] = w['ded']; r['total'] = w['total']; r['how'] += ' + deductions from weekly page (%s)' % w['file']
    for r in rows:
        if r['fam'] == 'nandan' and r['ded'] is None:
            r['flags'].append('deduction not found (weekly page missing)')
    return [r for r in rows if not r.get('dead')]

def dedupe(rows):
    seen, out = {}, []
    for r in rows:
        k = (r['cinema'], r['movie'], r['week'], r['net'], r['ded'])
        if k in seen:
            seen[k]['notes'].append('identical duplicate file merged: %s' % r['file']); continue
        seen[k] = r; out.append(r)
    return out

def disambiguate(rows):
    groups = {}
    for r in rows: groups.setdefault((r['cinema'].lower(), (r['movie'] or '').lower(), r['week']), []).append(r)
    for g in groups.values():
        if len(g) < 2: continue
        tags = []
        for i, r in enumerate(g, 1):
            tag = r['screen'] or (re.search(r'\b([23]D)\b', r['file'], re.I) or [None, None])[1] or (re.search(r'\b(\d)\.pdf$|\b(\d)\b(?=\.pdf)', r['file']) or [None, None])[1]
            tags.append(tag if tag and not tag.isdigit() else ('Report %s' % tag if tag else 'Report %d' % i))
        if len(set(tags)) < len(tags):                                  # two files would carry the same label: number them instead
            order = sorted(range(len(g)), key=lambda k: (bool(re.search(r'\d\s*$', os.path.splitext(g[k]['file'])[0])), g[k]['file'].lower()))
            tags = [None] * len(g)
            for n, k in enumerate(order, 1): tags[k] = 'Report %d' % n
        for r, tag in zip(g, tags):
            r['movie'] = '%s (%s)' % (r['movie'], tag)
            r['notes'].append('same cinema + movie + week as another file; tagged "%s"' % tag)
    return rows

def integrity(rows):
    """Last line of defence: things that must never be true in the final sheet."""
    keys = collections.Counter((r['cinema'].lower(), (r['movie'] or '').lower(), r['week']) for r in rows)
    for r in rows:
        if keys[(r['cinema'].lower(), (r['movie'] or '').lower(), r['week'])] > 1:
            r['flags'].append('another row has the same Cinema + Movie + Week')
        if r['movie'] and r['movie'].count('(') != r['movie'].count(')'):
            r['flags'].append('movie name has unbalanced brackets')
        for k in ('net', 'ded', 'total'):
            if r[k] is not None and r[k] < 0: r['flags'].append('%s is negative' % k)
        if r['net'] is not None and r['ded'] is not None and r['total'] is not None and abs(r['net'] - r['ded'] - r['total']) > 0.05 and 'Net - Deduction != Total' not in r['flags']:
            r['flags'].append('Net - Deduction != Total')
    return rows

def load_csv(path):
    if not os.path.exists(path): return []
    with open(path, newline='', encoding='utf-8-sig') as f: return list(csv.DictReader(f))

# ------------------------------------------------------------------ excel
def write_excel(rows, period, out, skipped):
    wb = Workbook(); ws = wb.active; ws.title = 'Collection Report'
    hdr = ['Cinema Name', 'Movie Name', 'Week Period', 'Net Amount', 'Deduction Amount', 'Total Amount']
    ws.append(hdr)
    fill = PatternFill('solid', fgColor='1F4E78'); white = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    thin = Side(style='thin', color='BFBFBF'); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    yellow = PatternFill('solid', fgColor='FFF2CC')
    for c in ws[1]: c.fill = fill; c.font = white; c.alignment = Alignment(horizontal='center', vertical='center'); c.border = box
    for r in rows:
        wk = 'Week %s (%s)' % (r['week'] if r['week'] is not None else '?', period)
        ws.append([r['cinema'], r['movie'], wk, r['net'], r['ded'], r['total']])
        i = ws.max_row
        for j, c in enumerate(ws[i]):
            c.font = Font(name='Calibri', size=11); c.border = box
            if j >= 3: c.number_format = '#,##0.00'; c.alignment = Alignment(horizontal='right')
        if r['status'] == 'REVIEW':
            for c in ws[i]: c.fill = yellow
            ws.cell(i, 1).comment = Comment('; '.join(r['flags']), 'DCR Extractor')
    for col, w in zip('ABCDEF', [40, 42, 34, 16, 18, 16]): ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
    # Audit
    wa = wb.create_sheet('Audit')
    wa.append(['#', 'Source file', 'Status', 'Layout', 'Name source', 'How Net/Deduction were read', 'Checks passed', 'Flags (must check)', 'Notes'])
    for c in wa[1]: c.fill = fill; c.font = white
    for n, r in enumerate(rows, 1):
        wa.append([n, r['file'], r['status'], r['fam'], r['src'], r['how'], '; '.join(r.get('verified', [])), '; '.join(r['flags']), '; '.join(r['notes'])])
        if r['status'] == 'REVIEW':
            for c in wa[wa.max_row]: c.fill = yellow
    for col, w in zip('ABCDEFGHI', [5, 52, 10, 14, 12, 52, 60, 60, 70]): wa.column_dimensions[col].width = w
    wa.freeze_panes = 'A2'; wa.auto_filter.ref = wa.dimensions
    wb.save(out)

# ------------------------------------------------------------------ main
def extract_folder(folder, period=None, manual_path=None, aliases_path=None, progress=None):
    """Run the whole pipeline on a folder. Returns (rows, period, skipped_files).
    progress(done, total, filename) is called after every PDF."""
    period, d1, d2 = parse_period(folder, period)
    manual, manual_other = {}, {}
    def pdates(x):
        try: return tuple(parse_period(None, x)[1:]) if x and x.strip() else None
        except Exception: return None
    for m in load_csv(manual_path or os.path.join(DATA_DIR, 'manual_entries.csv')):
        mp = (m.get('period') or '').strip()
        if pdates(mp) == (d1, d2): manual.setdefault(m['file'], []).append(m)          # only figures typed in for THIS period are used
        else: manual_other.setdefault(m['file'], set()).add(mp or '(no period given)')
    aliases = {m['raw_name'].strip().lower(): m['canonical_name'].strip() for m in load_csv(aliases_path or os.path.join(DATA_DIR, 'cinema_aliases.csv'))}
    ctx = dict(start=d1, end=d2, manual=manual, manual_other=manual_other, period=period)
    allf = sorted(os.listdir(folder), key=str.lower)
    pdfs = [f for f in allf if f.lower().endswith('.pdf')]
    skipped = [f for f in allf if not f.lower().endswith('.pdf') and f.lower() != 'thumbs.db' and os.path.isfile(os.path.join(folder, f)) and not f.lower().endswith(('.xlsx', '.csv', '.py', '.md', '.json'))]
    rows = []
    for i, f in enumerate(pdfs, 1):
        rows += process(os.path.join(folder, f), ctx)
        if progress: progress(i, len(pdfs), f)
    rows = merge_nandan(rows)
    for r in rows:
        if not r['cinema']: r['cinema'] = name_from_filename(r['file']); r['src'] = 'file name'
        if r['cinema'].lower() in aliases: r['cinema'] = aliases[r['cinema'].lower()]; r['src'] = 'alias'
    rows = dedupe(rows)
    rows = disambiguate(rows)
    rows = integrity(rows)
    for r in rows:
        if not r['status']: r['status'] = 'REVIEW' if r['flags'] else 'OK'
        if r['src'] == 'file name': r['notes'].append('cinema name built from the file name - check spelling / add to cinema_aliases.csv')
    return rows, period, skipped

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('folder'); ap.add_argument('-o', '--out'); ap.add_argument('--period')
    ap.add_argument('--manual', default=os.path.join(DATA_DIR, 'manual_entries.csv'))
    ap.add_argument('--aliases', default=os.path.join(DATA_DIR, 'cinema_aliases.csv'))
    a = ap.parse_args()
    try:
        rows, period, skipped = extract_folder(a.folder, a.period, a.manual, a.aliases,
                                               progress=lambda i, n, f: print('[%3d/%d] %s' % (i, n, f), file=sys.stderr))
    except ValueError as e:
        sys.exit(str(e))
    out = a.out or os.path.join(a.folder, 'Distributor_Collection_Summary.xlsx')
    write_excel(rows, period, out, skipped)
    n_rev = sum(1 for r in rows if r['status'] == 'REVIEW')
    print('\nDone: %d rows -> %s  (%d need review, %d manual)' % (len(rows), out, n_rev, sum(1 for r in rows if r['status'] == 'MANUAL')))

if __name__ == '__main__':
    main()
