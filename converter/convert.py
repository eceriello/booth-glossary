#!/usr/bin/env python3
"""
Glossary converter: turns every glossary file in a folder (xlsx, xls, ods, docx, doc, pdf, csv, txt)
into one search database (glossary.json) for the offline search app.

Usage:  python3 convert.py <glossary folder> <output folder>
Never modifies the source files. Folders starting with "_" (e.g. _BACKUP...) and ~$ lock files are skipped.
"""
import sys, os, re, json, subprocess, tempfile, shutil, hashlib, datetime, csv, unicodedata
from collections import Counter, defaultdict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from langs import header_token, guess, norm, LANG_NAMES

# ---- per-file hints for files without a header row (matched on file name, case-insensitive) ----
OVERRIDES = {
  'jci_complet': {'cols': ['en', 'fr']},
  'lexique_eng_fre': {'cols': ['en', 'fr']},
  'sidérurgie_eng_fre': {'cols': ['en', 'fr']},
  'sidérurgie_fre_eng': {'cols': ['fr', 'en']},
  'produits longs': {'cols': ['fr', 'en']},
  'eurojust sp e it': {'cols': ['es', 'it', 'note']},
  'eurojust francese': {'cols': ['fr', 'it']},
  'eurocontrol': {'cols': ['en', 'fr', 'de', 'it']},
  'fiscalità': {'cols': ['en', 'it']},
  'pfizer': {'cols': ['en', 'it']},
  'gyneco': {'cols': ['en', 'note', 'fr']},
  'amazon': {'cols': ['en', 'it']},
  'coopernic': {'cols': ['en', 'fr', 'it']},
  'santé et sécurité': {'cols': ['en', 'fr', 'note', 'note']},
  'unilever terminology': {'cols': ['en', 'de', 'fr']},
  'unilever.terminology': {'cols': ['en', 'de', 'fr']},
  'arcelor': {'cols': ['en', 'fr', 'fr', 'it', 'it']},
  'ecris': {'header_map': {'f': 'en'}},
  'eurojust fr.patricia': {'cols': ['fr', 'la', 'note'], 'blocks': [[0], [1, 2]], 'skip_rows': 1},
  'ncgas': {'cols': ['en', 'note']},
  'glossario moduli': {'cols': ['it', 'note']},
  'glossario.russo-ita': {'parser': 'alternating', 'langs': ['ru', 'en']},
  'cave e miniere': {'parser': 'definitions'},
  'cambiamento climatico': {'parser': 'panlatin', 'name': 'Cambiamento climatico (Lessico panlatino)'},
}
SKIP_SHEETS = {'info', 'notes', 'translator notes'}
LEX3 = {'cat': 'ca', 'esp': 'es', 'fra': 'fr', 'glg': 'gl', 'ita': 'it', 'por': 'pt', 'ron': 'ro', 'eng': 'en'}
warnings = []

def clean(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    s = str(v).replace('\xa0', ' ').replace('​', '').replace('\r', '\n')
    s = re.sub(r'[-]', '', s)               # private-use glyphs
    s = re.sub(r'[ \t]+', ' ', s)
    s = re.sub(r'\s*\n\s*', '\n', s).strip()
    return s

def override_for(fname):
    low = fname.lower()
    for k, v in OVERRIDES.items():
        if k in unicodedata.normalize('NFC', low): return v
    return {}

# ------------------------------------------------------------------ extraction
def soffice_convert(path, fmt, tmp):
    subprocess.run(['soffice', '--headless', '--convert-to', fmt, '--outdir', tmp, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
    out = os.path.join(tmp, os.path.splitext(os.path.basename(path))[0] + '.' + fmt)
    return out if os.path.exists(out) else None

def read_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        yield ws.title, [[clean(c) for c in r] for r in ws.iter_rows(values_only=True)]

def read_xls(path):
    import xlrd
    wb = xlrd.open_workbook(path)
    for ws in wb.sheets():
        yield ws.name, [[clean(c) for c in ws.row_values(i)] for i in range(ws.nrows)]

def read_docx(path):
    import docx
    d = docx.Document(path)
    tables = []
    for ti, t in enumerate(d.tables):
        rows = []
        for r in t.rows:
            seen, cells = set(), []
            for c in r.cells:                  # merged cells repeat the same object: keep one
                if id(c._tc) in seen: cells.append(''); continue
                seen.add(id(c._tc)); cells.append(clean(c.text))
            rows.append(cells)
        tables.append(('table %d' % (ti + 1), rows))
    paras = [clean(p.text) for p in d.paragraphs]
    return tables, paras

def pdf_pages(path, layout=True, x=None, w=None):
    args = ['pdftotext'] + (['-layout'] if layout else [])
    if x is not None: args += ['-x', str(x), '-y', '0', '-W', str(w), '-H', '2000']
    out = subprocess.run(args + [path, '-'], capture_output=True, text=True).stdout
    return out.split('\f')

def split_columns(lines):
    """Split fixed-width text lines (pdftotext -layout) into columns: column starts are the positions
    where many text segments begin. Returns rows; None marks a blank line."""
    segs = []
    for l in lines:
        l = l.rstrip()
        segs.append([(m.start(), m.group()) for m in re.finditer(r'\S+(?: \S+)*', l)] if l.strip() else None)
    body = [x for x in segs if x]
    if not body: return []
    cnt = Counter(st for x in body for st, _ in x)
    need = max(3, 0.12 * len(body))
    peaks = []
    for pos in sorted(cnt):
        near = sum(cnt.get(p, 0) for p in range(pos - 2, pos + 3))
        if near >= need and (not peaks or pos - peaks[-1] > 3): peaks.append(pos)
    if not peaks or peaks[0] > min(st for x in body for st, _ in x) + 3:
        peaks = [0] + peaks
    rows = []
    for x in segs:
        if x is None: rows.append(None); continue
        row = [''] * len(peaks)
        for st, txt in x:
            k = max([i for i, p in enumerate(peaks) if p <= st + 2] or [0])
            row[k] = (row[k] + ' ' + txt).strip()
        rows.append([clean(c) for c in row])
    return rows

# ------------------------------------------------------------------ table -> entries
def find_header(rows, header_map):
    for i, r in enumerate(rows[:8]):
        toks = []
        for c in r:
            t = header_map.get(c.strip().lower()) if c else None
            toks.append(t or header_token(c))
        langs = [t for t in toks if t and len(t) == 2]
        filled = [c for c in r if c]
        if len(langs) >= 2 and sum(1 for t in toks if t) >= 0.6 * len(filled):
            return i, toks
    return None, None

def guess_roles(rows, ncols, fixed=None):
    roles = []
    for j in range(ncols):
        if fixed and j < len(fixed): roles.append(fixed[j]); continue
        col = [r[j] for r in rows if j < len(r) and r[j]]
        if len(col) < max(2, 0.05 * len(rows)): roles.append('skip'); continue
        avg = sum(len(c) for c in col) / len(col)
        if avg > 80: roles.append('note'); continue
        g, conf = guess(col)
        roles.append(g or 'skip')
    return roles

def is_lang(r): return r and len(r) == 2

def make_blocks(roles):
    """Split side-by-side tables (EN FR | EN FR) into column blocks."""
    blocks, cur, seen = [], [], set()
    for j, r in enumerate(roles):
        if is_lang(r) and r in seen:
            # start new block at the first non-lang column before this one if it belongs to it
            blocks.append(cur); cur, seen = [], set()
            if blocks[-1] and not is_lang(roles[blocks[-1][-1]]) and roles[blocks[-1][-1]] in ('cat',):
                cur.append(blocks[-1].pop())
        cur.append(j)
        if is_lang(r): seen.add(r)
    if cur: blocks.append(cur)
    return [b for b in blocks if any(is_lang(roles[j]) for j in b)]

def is_heading(v):
    return (v.isupper() and 8 <= len(v) < 45 and '\n' not in v and not re.search(r'\d', v)
            and len(v.split()) <= 5 and any(len(w) >= 6 for w in v.split()))

def table_entries(rows, ov, kind):
    rows = [r for r in rows if r is not None]
    rows = rows[ov.get('skip_rows', 0):]
    rows = [[c for c in r] for r in rows]
    if not any(any(c for c in r) for r in rows): return []
    ncols = max(len(r) for r in rows)
    rows = [r + [''] * (ncols - len(r)) for r in rows]
    hi, toks = find_header(rows, ov.get('header_map', {}))
    if hi is not None:
        data = rows[hi + 1:]
        roles = [t if t else None for t in toks] + [None] * (ncols - len(toks))
        g = guess_roles(data, ncols)
        roles = [r if r else ('skip' if g[j] == 'skip' else ('note' if g[j] == 'note' else 'skip')) for j, r in enumerate(roles)]
    else:
        data = rows
        roles = guess_roles(data, ncols, ov.get('cols'))
    blocks = ov.get('blocks') or ([list(range(ncols))] if ov.get('cols') and hi is None else make_blocks(roles))
    out = []
    for b in blocks:
        cat, prev = '', None
        for r in data:
            cells = [(roles[j], r[j]) for j in b if j < len(r) and r[j] and roles[j] != 'skip']
            if not cells: prev = None if kind == 'pdf' else prev; continue
            # section heading: single short UPPERCASE cell
            if len(cells) == 1 and re.fullmatch(r'[A-Z]', cells[0][1]): continue      # alphabet dividers
            if len(cells) == 1 and is_heading(cells[0][1]):
                cat = cells[0][1].title(); continue
            first = r[b[0]]
            if (kind == 'pdf' and prev is not None and first and len(cells) == 1 and first[:1].islower()
                    and is_lang(roles[b[0]]) and prev['t'].get(roles[b[0]])):
                prev['t'][roles[b[0]]] += ' ' + first; continue
            if kind == 'pdf' and prev is not None and not first:      # continuation line
                for role, val in cells:
                    key = role if is_lang(role) else role
                    if is_lang(role) and prev['t'].get(role): prev['t'][role] += ' ' + val
                    elif role == 'note': prev['n'] = (prev.get('n', '') + ' ' + val).strip()
                continue
            e = {'t': {}, 'n': '', 'c': cat}
            notes = []
            for role, val in cells:
                if is_lang(role):
                    if role in e['t']:
                        if norm(val) != norm(e['t'][role]): notes.append(val)
                    else: e['t'][role] = val
                elif role in ('note', 'gender'): notes.append(val)
                elif role == 'abbr': e['a'] = val
                elif role == 'cat': e['c'] = val
            e['n'] = ' · '.join(notes)
            out.append(e); prev = e
    return out

# ------------------------------------------------------------------ special parsers
def has_cyr(s): return bool(re.search(r'[Ѐ-ӿ]', s))

def parse_alternating(paras, langs):
    out, cat, pend = [], '', None
    for p in paras:
        if not p: pend = None; continue
        if has_cyr(p):
            pend = p
        else:
            if pend: out.append({'t': {langs[0]: pend, langs[1]: p}, 'n': '', 'c': cat}); pend = None
            else: cat = p
    return out

def parse_definitions(paras):
    out = []
    for p in paras:
        m = re.match(r'^[“"«]\s*([^”"»]+?)\s*[”"»]\s*(.*)$', p, re.S)
        if not m: continue
        term, rest = m.group(1), m.group(2)
        lang = 'fr' if p.startswith('«') else 'en'
        other = 'en' if lang == 'fr' else 'fr'
        x = re.search(r'\(\s*[“"«]\s*([^”"»]+?)\s*[”"»]\s*\)\s*[.;]?\s*$', rest)
        e = {'t': {lang: term}, 'n': rest.strip(), 'c': ''}
        if x: e['t'][other] = x.group(1)
        out.append(e)
    return out

POS = re.compile(r'\s*\((?:n|s|adj|adx|agg|v|loc|f|m)\.[^)]*\)|\s*\[(?:[A-Z]{2,3})\]|\s*\((?:angl|abrev|sigla)[^)]*\)')
def parse_panlatin(path):
    """Two-column multilingual lexicon: headword (Catalan) then 'esp/fra/... term' lines. Only the first
    (Catalan) section is read: the later sections repeat the same concepts with other headwords."""
    out = []
    import subprocess
    info = subprocess.run(['pdfinfo', path], capture_output=True, text=True).stdout
    w = float(re.search(r"Page size:\s*([\d.]+)", info).group(1)); half = int(w // 2)
    L = pdf_pages(path, True, 0, half); R = pdf_pages(path, True, half, half)
    started, cur, done = False, None, False
    def flush():
        if cur and sum(1 for k in cur['t'] if k != 'ca') >= 2:
            out.append(cur)
    for pi in range(min(len(L), len(R))):
        if done: break
        for line in (L[pi] + '\n' + R[pi]).split('\n'):
            s = line.strip()
            if not s or re.fullmatch(r'\d+|[A-Z]', s): continue
            m = re.match(r'^(cat|esp|fra|glg|ita|por|ron|eng)\s+(.*)$', s)
            if m and cur is not None:
                code = LEX3[m.group(1)]; term = POS.sub('', m.group(2)).strip()
                if term:
                    if code in cur['t']:
                        if term not in cur['t'][code].split(' ; '): cur['t'][code] += ' ; ' + term
                    else: cur['t'][code] = term
                    last = code
                continue
            indent = len(line) - len(line.lstrip())
            if '⇒' in s: flush(); cur = None; continue
            if cur is not None and (s.startswith('(') or s.startswith('[') or indent >= 6):
                continue  # wrapped grammatical info
            if re.search(r'\((?:n|adj|v|loc)\.', s) and indent <= 2:
                if not started: started = True
                flush()
                cur = {'t': {'ca': POS.sub('', s).strip()}, 'n': '', 'c': ''}
                continue
            if started and re.match(r'^(Prefacio|Índice|Presentación)', s): done = True; break
    flush()
    for e in out:   # homograph numbers: 'monsó2' -> 'monsó'
        hw = e['t'].get('ca', '')
        mm = re.search(r'[a-zà-ÿ](\d)$', hw.split(' ; ')[0])
        if mm:
            d = mm.group(1)
            e['t'] = {k: ' ; '.join(re.sub(r'(?<=[a-zà-ÿ])' + d + r'$', '', x) for x in v.split(' ; ')) for k, v in e['t'].items()}
    return out

# ------------------------------------------------------------------ per file
def process(path, root, tmp):
    rel = os.path.relpath(path, root); fname = os.path.basename(path)
    stem, ext = os.path.splitext(fname); ext = ext.lower()
    ov = override_for(fname)
    folder = os.path.dirname(rel)
    gname = ov.get('name', stem.strip())
    groups = []   # (glossary name, entries)
    parser = ov.get('parser')
    if parser == 'panlatin':
        groups.append((gname, parse_panlatin(path)))
    elif ext in ('.xlsx', '.xlsm', '.xls', '.ods'):
        src = path
        if ext == '.ods': src = soffice_convert(path, 'xlsx', tmp)
        reader = read_xls if ext == '.xls' else read_xlsx
        sheets = [(n, r) for n, r in reader(src) if n.strip().lower() not in SKIP_SHEETS]
        useful = [(n, table_entries(r, ov, 'sheet')) for n, r in sheets]
        useful = [(n, e) for n, e in useful if e]
        for n, e in useful:
            nm = gname if len(useful) == 1 or re.fullmatch(r'(sheet|feuil|foglio)\s*\d+', n.strip().lower()) else '%s · %s' % (gname, n.strip())
            groups.append((nm, e))
    elif ext in ('.docx', '.doc', '.odt', '.rtf'):
        src = path if ext == '.docx' else soffice_convert(path, 'docx', tmp)
        tables, paras = read_docx(src)
        if parser == 'alternating': ents = parse_alternating(paras, ov['langs'])
        elif parser == 'definitions': ents = parse_definitions(paras)
        else:
            ents = []
            for n, rows in tables: ents += table_entries(rows, ov, 'docx')
            if not tables or len(ents) < 5:
                tabbed = [re.split(r'\t+| {3,}', p) for p in paras if p]
                if sum(1 for r in tabbed if len(r) >= 2) > 10: ents += table_entries(tabbed, ov, 'docx')
        groups.append((gname, ents))
    elif ext == '.pdf':
        ents = []
        for page in pdf_pages(path):
            rows = split_columns(page.split('\n'))
            if rows: ents += table_entries(rows, ov, 'pdf')
        groups.append((gname, ents))
    elif ext in ('.csv', '.tsv', '.txt'):
        with open(path, encoding='utf-8-sig', errors='replace') as f:
            sample = f.read(4096); f.seek(0)
            dialect = csv.Sniffer().sniff(sample, delimiters=',;\t') if sample else csv.excel
            rows = [[clean(c) for c in r] for r in csv.reader(f, dialect)]
        groups.append((gname, table_entries(rows, ov, 'sheet')))
    else:
        warnings.append('skipped (unsupported format): ' + rel); return []
    return [(nm, folder, rel, ents) for nm, ents in groups]

def finalize(entry):
    t = {}
    for k, v in entry['t'].items():
        v = re.sub(r'\s*\n\s*', ' / ', v).strip(' /;,')
        if v: t[k] = v
    n = re.sub(r'\s*\n\s*', ' ', entry.get('n', '')).strip()
    # very long "term" cells are really notes (people lists, paragraphs)
    for k in list(t):
        if len(t[k]) > 160:
            n = (t.pop(k) + (' · ' + n if n else '')); 
    for k in list(t):     # "‘firm services’ mean services ..." -> term + definition
        m = re.match(r'^[‘“"«]\s*([^’”"»]{2,80}?)\s*[’”"»]\s*(means?|signifie|désigne|indica|significa|:)?\s*(.{20,})$', t[k], re.S)
        if m and len(t[k]) > 50:
            t[k] = m.group(1); n = (m.group(2) or '') + ' ' + m.group(3) + (' · ' + n if n else ''); n = n.strip()
    e = {'t': t}
    if n: e['n'] = n[:1200]
    if entry.get('c'): e['c'] = entry['c'][:60]
    if entry.get('a'): e['a'] = entry['a']
    return e if (t or n) else None

def main(root, outdir):
    os.makedirs(outdir, exist_ok=True)
    tmp = tempfile.mkdtemp()
    files = []
    for d, dirs, fs in os.walk(root):
        dirs[:] = sorted(x for x in dirs if not x.startswith(('_', '.')))
        for f in sorted(fs):
            if f.startswith(('~$', '.')): continue
            files.append(os.path.join(d, f))
    glossaries, merged, report = [], {}, []
    for p in files:
        try:
            groups = process(p, root, tmp)
        except Exception as ex:
            warnings.append('ERROR %s: %s' % (os.path.relpath(p, root), ex)); continue
        if not groups: continue
        for nm, folder, rel, ents in groups:
            gid = len(glossaries)
            langs = Counter(); n = 0
            for raw in ents:
                e = finalize(raw)
                if not e: continue
                key = tuple(sorted((k, norm(v)) for k, v in e['t'].items())) or ('note', norm(e.get('n', ''))[:200])
                if key in merged:
                    m = merged[key]
                    if gid not in m['g']: m['g'].append(gid)
                    if e.get('n') and e['n'] not in m.get('n', ''): m['n'] = (m.get('n', '') + ' · ' + e['n']).strip(' ·')[:1500]
                else:
                    e['g'] = [gid]; merged[key] = e
                n += 1; langs.update(e['t'].keys())
            glossaries.append({'id': gid, 'name': nm, 'folder': folder, 'file': rel, 'count': n,
                               'langs': [l for l, c in langs.most_common() if c >= max(1, 0.03 * n)]})
            report.append((rel, nm, n, dict(langs.most_common())))
    entries = list(merged.values())
    alll = Counter(); [alll.update(e['t'].keys()) for e in entries]
    db = {'version': 1, 'built': datetime.datetime.now().isoformat(timespec='seconds'),
          'langs': {l: LANG_NAMES.get(l, l) for l, _ in alll.most_common()}, 'langCounts': dict(alll.most_common()),
          'glossaries': glossaries, 'entries': entries}
    with open(os.path.join(outdir, 'glossary.json'), 'w', encoding='utf-8') as f:
        json.dump(db, f, ensure_ascii=False, separators=(',', ':'))
    with open(os.path.join(outdir, 'import-report.txt'), 'w', encoding='utf-8') as f:
        f.write('Built %s from %s\n%d files, %d glossaries, %d unique entries\n\n' % (db['built'], root, len(files), len(glossaries), len(entries)))
        for rel, nm, n, l in report: f.write('%5d  %-60s %s\n' % (n, nm[:60], ' '.join('%s:%d' % kv for kv in l.items())))
        if warnings: f.write('\nWarnings:\n' + '\n'.join(warnings) + '\n')
    shutil.rmtree(tmp, ignore_errors=True)
    print('%d files, %d glossaries, %d unique entries' % (len(files), len(glossaries), len(entries)))
    for w_ in warnings: print('  !', w_)

if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
