# 「계산과정」 시트의 결과값·표준산소 머리글: 칸보다 글씨가 커서 줄이 밀리고 잘리던 것 → 칸에 다 들어가는 크기로 (글은 그대로, 크기만)
import io, re, zipfile, warnings
NEED = re.compile('결과값|표준산소')
FIX = {('먼지', 'K2'): 8, ('먼지', 'N2'): 8}   # 최종 결과값 (표준산소 적용 X / 적용 O)


def _tw(t, sz): return sum((.92 if ord(c) > 0x2e80 else .55) * sz * 4 / 3 for c in t)


def _lines(text, sz, px):   # 띄어쓰기에서만 줄을 바꿔 몇 줄인지. 낱말 하나가 칸보다 넓으면 None
    n = 0
    for ln in re.split(r'\r?\n', text):
        cur = ''; n += 1
        for w in ln.split():
            if _tw(w, sz) > px: return None
            t = (cur + ' ' + w).strip()
            if _tw(t, sz) > px: n += 1; cur = w
            else: cur = t
    return n


def _size(s, c, text):
    m = next((m for m in s.merged_cells.ranges if c.coordinate in m), None)
    cols = range(m.min_col, m.max_col + 1) if m else [c.column]; rows = range(m.min_row, m.max_row + 1) if m else [c.row]
    wd = lambda i: next((d.width for d in s.column_dimensions.values() if d.min and d.min <= i <= d.max and d.width), 8.43)
    px = (sum(wd(i) * 8 + 5 for i in cols) - 6) * .92; ht = sum(s.row_dimensions[r].height or 16.5 for r in rows)
    ok = lambda z: (lambda n: n is not None and n * z * 1.5 <= ht)(_lines(text, z, px))
    z = c.font.sz
    while z > 7 and not ok(z): z -= 1
    return z


def fix(name, data, log=None):
    import openpyxl; warnings.filterwarnings('ignore')
    wb = openpyxl.load_workbook(io.BytesIO(data)); todo = []
    for s in wb:
        if not s.title.startswith('계산과정'): continue
        for row in s.iter_rows(max_row=30):
            for c in row:
                v = c.value
                if not isinstance(v, str) or v[:1] == '=' or len(v) > 60 or not NEED.search(v) or re.match('[①-⑳]', v): continue
                z = next((q for (k, a), q in FIX.items() if k in name and a == c.coordinate), None) or _size(s, c, v)
                if z < c.font.sz: todo.append((s.title, c.coordinate, z, c.font))
    if not todo: return data
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}
    W = parts['xl/workbook.xml'].decode('utf8'); RL = parts['xl/_rels/workbook.xml.rels'].decode('utf8'); ss = parts['xl/sharedStrings.xml'].decode('utf8')
    items = re.findall(r'<si\b[^>]*?/>|<si\b.*?</si>', ss, re.S); add = []
    for title, ref, z, font in todo:
        rid = next(re.search(r'r:id="([^"]+)"', t).group(1) for t in re.findall(r'<sheet\b[^>]*>', W) if f'name="{title}"' in t)
        tg = next(re.search(r'Target="([^"]+)"', t).group(1) for t in re.findall(r'<Relationship\b[^>]*>', RL) if f'Id="{rid}"' in t); p = tg.lstrip('/') if tg.startswith('/') else 'xl/' + tg
        x = parts[p].decode('utf8'); m = re.search(rf'<c r="{ref}"([^>]*)>(.*?)</c>', x, re.S); t = re.search(r'\bt="(\w+)"', m.group(1)).group(1); assert t in ('s', 'inlineStr'), f'{name} {title}!{ref} {t}'
        si = items[int(re.search(r'<v>(\d+)</v>', m.group(2)).group(1))] if t == 's' else re.sub(r'(</?)is>', r'\1si>', m.group(2)); pr = ('<b/>' if font.b else '') + f'<sz val="{z:g}"/><rFont val="{font.name}"/><family val="3"/><charset val="129"/>'
        body = re.sub(r'<phoneticPr\b[^>]*/>', '', re.sub(r'^<si\b[^>]*>|</si>$', '', si))
        if '<r>' not in body: body = f'<r>{body}</r>'
        body = re.sub(r'<r>(?!\s*<rPr>)', f'<r><rPr>{pr}</rPr>', body); body = re.sub(r'<sz val="[^"]+"/>', f'<sz val="{z:g}"/>', body)
        idx = len(items) + len(add); add.append(f'<si>{body}</si>')
        parts[p] = x.replace(m.group(), f'<c r="{ref}"{m.group(1).replace("inlineStr", "s")}><v>{idx}</v></c>').encode('utf8')
        if log is not None: log.append(f'{name} {title}!{ref} {font.sz:g} → {z:g}')
    ss = re.sub(r'uniqueCount="(\d+)"', lambda m: f'uniqueCount="{len(items) + len(add)}"', ss, count=1).replace('</sst>', ''.join(add) + '</sst>')
    parts['xl/sharedStrings.xml'] = ss.encode('utf8'); out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    return out.getvalue()
