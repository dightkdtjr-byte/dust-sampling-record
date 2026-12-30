# 시험기록부 겉 테두리: 인쇄되는 시트(시험기록부·물질별·계산과정)마다 인쇄 범위 둘레를 검정 굵은 선으로 끊김 없이. 쪽이 나뉘는 줄은 위 쪽의 밑선·아래 쪽의 윗선까지
#   중금속 「계산과정」은 제목과 표 사이(3행)와 오른쪽 여섯 줄이 끊겨 있었고, 첫 장(금속화합물)은 보통 보기라 A열 왼쪽 선이 행 번호에 반쯤 가려짐 → 모든 양식을 같은 보기(페이지 나누기 미리 보기 85%)로
#   오른쪽 테두리 위에 펼쳐져 선을 가리던 메모는 표 밖으로 옮김 (글은 그대로)
#   쪽이 나뉘는 줄을 넘는 세로 합친 칸(총탄화수소 계산과정 D2:D121)은 쪽마다 따로 합침: 합친 칸 안쪽에는 선이 그려지지 않아 쪽 끝 선이 그 열에서 끊김
#   요약표(중금속·VOCs 첫 장): 프로그램이 고른 물질만 위로 모으고 나머지 줄을 숨김 → 끝 줄이 받을 때마다 달라지므로 줄마다 「가운데 줄」·「끝 줄」 모양을 만들어 칸 지도(INFO.tabs)에 둠 (summary)
#   점검: frame_audit.py (양식 그대로 · 프로그램에서 받은 엑셀)
import re
from xmlbook import Book, col, num

LINE = '<{0} style="medium"><color indexed="64"/></{0}>'
THIN = '<{0} style="thin"><color indexed="64"/></{0}>'
SIDES = ('left', 'right', 'top', 'bottom')


class Styles:
    def __init__(self, b):
        self.b = b; self.x = b.text('xl/styles.xml'); grab = lambda t: re.search(rf'<{t}\b[^>]*>(.*?)</{t}>', self.x, re.S).group(1)
        self.borders = re.findall(r'<border\b[^>]*/>|<border\b.*?</border>', grab('borders'), re.S); self.xfs = re.findall(r'<xf\b[^>]*/>|<xf\b.*?</xf>', grab('cellXfs'), re.S); self.memo = {}

    def inner(self, s, sides): return self.edge(s, sides, '<{0}/>') if sides else s   # sides 쪽 선을 없앰

    def edge(self, s, sides, line=LINE):   # 칸 모양 s 에서 sides 쪽만 굵은 선
        key = (s, tuple(sorted(sides)), line)
        if key in self.memo: return self.memo[key]
        xf = self.xfs[s]; bid = int((re.search(r'borderId="(\d+)"', xf) or [0, 0])[1]); bd = self.borders[bid]; have = {}
        for t in ('left', 'right', 'top', 'bottom', 'diagonal'): m = re.search(rf'<{t}\b[^>]*/>|<{t}\b.*?</{t}>', bd, re.S); have[t] = m.group(0) if m else f'<{t}/>'
        if line == LINE and all(re.search(r'style="medium"', have[t]) and re.search(r'indexed="64"|auto="1"', have[t]) for t in sides): self.memo[key] = s; return s
        for t in sides: have[t] = line.format(t)
        head = re.match(r'<border\b([^>]*?)/?>', bd).group(1); new = f'<border{head}>' + ''.join(have.values()) + '</border>'
        if new not in self.borders: self.borders.append(new)
        i = self.borders.index(new); xf = re.sub(r'borderId="\d+"', f'borderId="{i}"', xf, count=1) if 'borderId=' in xf else xf.replace('<xf', f'<xf borderId="{i}"', 1)
        xf = re.sub(r'applyBorder="\w+"', 'applyBorder="1"', xf) if 'applyBorder=' in xf else xf.replace('<xf', '<xf applyBorder="1"', 1)
        if xf not in self.xfs: self.xfs.append(xf)
        self.memo[key] = self.xfs.index(xf); return self.memo[key]

    def heavy(self, s, side):   # 칸 모양 s 의 side 쪽이 굵은 선인지
        bd = self.borders[int((re.search(r'borderId="(\d+)"', self.xfs[s]) or [0, 0])[1])]; return bool(re.search(rf'<{side} style="(?:medium|thick)"', bd))

    def save(self):
        for t, L in (('borders', self.borders), ('cellXfs', self.xfs)): self.x = re.sub(rf'<{t}\b[^>]*>.*?</{t}>', lambda m: f'<{t} count="{len(L)}">' + ''.join(L) + f'</{t}>', self.x, count=1, flags=re.S)
        self.b.parts['xl/styles.xml'] = self.x.encode('utf8')


def frame(x, area, st):
    c1, r1, c2, r2 = area; brk = [int(i) for i in re.findall(r'<brk\b[^>]*\bid="(\d+)"', (re.search(r'<rowBreaks.*?</rowBreaks>', x, re.S) or [''])[0])]; want = {}
    def add(r, c, s): want.setdefault(r, {}).setdefault(c, set()).add(s)
    off = {int(re.search(r'\br="(\d+)"', t)[1]) for t in re.findall(r'<row\b[^>]*>', x) if re.search(r'hidden="(?:1|true)"', t)}   # 숨긴 줄이 끝이면 그다음 보이는 줄에도 선
    up = lambda r: next((q for q in range(r, r1 - 1, -1) if q not in off), r); dn = lambda r: next((q for q in range(r, r2 + 1) if q not in off), r)
    for r in range(r1, r2 + 1): add(r, c1, 'left'); add(r, c2, 'right')
    for c in range(c1, c2 + 1):
        for r in {r1, dn(r1)}: add(r, c, 'top')
        for r in {r2, up(r2)}: add(r, c, 'bottom')
        for k in brk:
            if r1 <= k < r2:
                for r in {k, up(k)}: add(r, c, 'bottom')
                for r in {k + 1, dn(k + 1)}: add(r, c, 'top')
    cs = {}
    for t in re.findall(r'<col\b[^>]*>', (re.search(r'<cols>.*?</cols>', x, re.S) or [''])[0]):
        g = lambda k: re.search(rf'\b{k}="(\d+)"', t)
        for c in range(int(g('min')[1]), min(int(g('max')[1]), c2 + 1) + 1): cs[c] = int(g('style')[1]) if g('style') else 0
    m = re.search(r'<sheetData>(.*?)</sheetData>', x, re.S); rows = {}; 
    for t in re.finditer(r'<row\b([^>]*?)(?:/>|>(.*?)</row>)', m.group(1), re.S): rows[int(re.search(r'\br="(\d+)"', t.group(1))[1])] = [t.group(1), t.group(2) or '']
    for r, need in want.items():
        at, body = rows.setdefault(r, [f' r="{r}"', '']); rs = re.search(r'\bs="(\d+)"', at) if 'customFormat="1"' in at else None; cells = {}
        for t in re.finditer(r'<c r="([A-Z]+)\d+"[^>]*?(?:/>|>.*?</c>)', body, re.S): cells[num(t.group(1))] = t.group(0)
        for c, sides in need.items():
            t = cells.get(c) or f'<c r="{col(c)}{r}" s="{int(rs[1]) if rs else cs.get(c, 0)}"/>'; q = re.match(r'<c\b[^>]*>', t).group(0); s = re.search(r'\bs="(\d+)"', q); n = st.edge(int(s[1]) if s else 0, sides)
            cells[c] = (re.sub(r'\bs="\d+"', f's="{n}"', q, count=1) if s else re.sub(r'^<c r="(\w+)"', rf'<c r="\1" s="{n}"', q)) + t[len(q):]
        rows[r][1] = ''.join(cells[c] for c in sorted(cells)); rows[r][0] = re.sub(r'\s+spans="[^"]*"', '', at)
    return x[:m.start(1)] + ''.join(f'<row{a}>{b}</row>' if b else f'<row{a}/>' for a, b in (rows[r] for r in sorted(rows))) + x[m.end(1):]


def split(x, area):   # 쪽 나눔을 넘는 세로 합친 칸 → 쪽마다 따로 합치고, 아래 쪽 칸은 첫 칸 값을 따라감 → (시트, 나눈 칸 수)
    c1, r1, c2, r2 = area; brk = sorted(int(i) for i in re.findall(r'<brk\b[^>]*\bid="(\d+)"', (re.search(r'<rowBreaks.*?</rowBreaks>', x, re.S) or [''])[0])); n = 0
    for tag, a, p, c, q in re.findall(r'(<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>)', x):
        p, q = int(p), int(q); cuts = [k for k in brk if r1 <= k < r2 and p <= k < q]
        if not cuts or num(a) > c2 or num(c) < c1: continue
        assert a == c, tag; parts = list(zip([p] + [k + 1 for k in cuts], cuts + [q])); x = x.replace(tag, ''.join(f'<mergeCell ref="{a}{i}:{a}{j}"/>' for i, j in parts if j > i), 1)
        top = re.search(rf'<c r="{a}{p}"([^>]*?)(?:/>|>(.*?)</c>)', x, re.S); assert top, tag; s0 = re.search(r'\bs="(\d+)"', top.group(1)); has = bool(top.group(2))
        for i, _ in parts[1:]:
            m = re.search(rf'<c r="{a}{i}"([^>]*?)(?:/>|>(.*?)</c>)', x, re.S); assert m and not m.group(2), (tag, i)   # 합친 칸 안쪽이라 빈칸
            x = x[:m.start()] + f'<c r="{a}{i}"' + (f' s="{s0[1]}"' if s0 else '') + (f'><f>IF(${a}${p}="","",${a}${p})</f></c>' if has else '/>') + x[m.end():]
        n += 1
    if n: k = len(re.findall(r'<mergeCell ', x)); x = re.sub(r'<mergeCells\b[^>]*>', f'<mergeCells count="{k}">', x, count=1)
    return x, n


def summary(data, tabs):   # 요약표 줄 모양: 물질마다 가운데 줄(style)·끝 줄(end), 물질을 하나도 고르지 않았을 때의 머리글 줄(head) → (양식, 칸 지도)
    b = Book(data); st = Styles(b); sh = tabs['summary']; i = [n for n, _ in b.order].index(sh); c1, r1, c2, r2 = b.area(i); x = b.get(sh); lo, hi = tabs['first'], tabs['last']; assert r1 < lo <= hi <= r2, (lo, hi, r2)
    ss = [''.join(re.findall(r'<t\b[^>]*>([^<]*)</t>', t)) for t in re.findall(r'<si>.*?</si>|<si/>', b.text('xl/sharedStrings.xml'), re.S)] if 'xl/sharedStrings.xml' in b.parts else []
    def row(r):   # {열: (칸 글, 모양 번호)}
        m = re.search(rf'<row\b(?=[^>]*\br="{r}")([^>]*?)(?:/>|>(.*?)</row>)', x, re.S); out = {}
        for t in re.finditer(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', (m and m.group(2)) or '', re.S):
            s = re.search(r'\bs="(\d+)"', t.group(2)); v = re.search(r'<v>([^<]*)</v>', t.group(3) or ''); it = re.findall(r'<t\b[^>]*>([^<]*)</t>', t.group(3) or '')
            out[num(t.group(1))] = (ss[int(v[1])] if 't="s"' in t.group(2) and v else ''.join(it), int(s[1]) if s else 0)
        return m, out
    def put(r, c, s):
        nonlocal x; m = re.search(rf'<c r="{col(c)}{r}"([^>]*?)(/?)>', x); assert m, (r, c); a = re.sub(r'\s+s="\d+"', '', m.group(1)); x = x[:m.start()] + f'<c r="{col(c)}{r}" s="{s}"{a}{m.group(2)}>' + x[m.end():]
    def two(r):   # 그 줄의 칸마다 (가운데 줄 모양, 끝 줄 모양): 밑선만 다름
        m, cs = row(r); assert m and all(c in cs for c in range(c1, c2 + 1)), (sh, r); mid, end = {}, {}
        for c in range(c1, c2 + 1): s = cs[c][1]; q = st.edge(s, ['bottom'], THIN) if st.heavy(s, 'bottom') else s; mid[col(c)] = q; end[col(c)] = st.edge(q, ['bottom'])
        return mid, end
    hid = lambda r: bool(row(r)[0] and re.search(r'hidden="(?:1|true)"', row(r)[0].group(1)))
    at = {}
    for r in range(lo, hi + 1):
        nm = row(r)[1].get(1, ('', 0))[0].strip().lower()
        if nm: at[nm] = r
    shown = [r for r in range(lo, hi + 1) if not hid(r)]; done = {}
    for t in tabs['sheets']:
        r = at.get(t.get('label', t['sheet']).lower(), at.get(t['sheet'].lower())); assert r, (sh, t['sheet']); mid, end = two(r); done[r] = (mid, end)
        t['style'] = {k: str(v) for k, v in mid.items()}; t['end'] = {k: str(v) for k, v in end.items()}
    for r, (mid, end) in done.items():   # 양식 그대로 받을 때의 모양: 보이는 끝 줄만 굵은 밑선
        for k, v in (end if shown and r == shown[-1] else mid).items(): put(r, num(k), v)
    assert not hid(lo - 1), (sh, lo - 1); mid, end = two(lo - 1); tabs['head'] = {'row': lo - 1, 'style': {k: str(v) for k, v in mid.items()}, 'end': {k: str(v) for k, v in end.items()}}
    for k, v in (mid if shown else end).items(): put(lo - 1, num(k), v)
    b.put(sh, x); st.save(); return b.save(), tabs


def view(x):   # 페이지 나누기 미리 보기 85%, 맨 위부터
    def one(m):
        t = re.sub(r'\s(?:view|zoomScale\w*|topLeftCell)="[^"]*"', '', m.group(0)); return t.replace('<sheetView', '<sheetView view="pageBreakPreview" zoomScale="85" zoomScaleNormal="100" zoomScaleSheetLayoutView="85"', 1)
    return re.sub(r'<sheetView\b[^>]*>', one, x, count=1)


def notes(b, sh, c2):   # 펼쳐 둔 메모가 표 위에 걸치면 표 오른쪽 밖으로 (너비·높이·글 그대로)
    rp = re.sub(r'([^/]+)$', r'_rels/\1.rels', b.sheets[sh]); m = re.search(r'Target="[^"]*?(drawings/vml[^"]+)"', b.text(rp)) if rp in b.parts else None
    if not m: return 0
    x = b.get(sh); w = {}; n = 0
    for t in re.findall(r'<col\b[^>]*>', (re.search(r'<cols>.*?</cols>', x, re.S) or [''])[0]):
        g = lambda k: re.search(rf'\b{k}="([\d.]+)"', t)
        for c in range(int(g('min')[1]), min(int(g('max')[1]), 60) + 1): w[c] = 0 if re.search(r'hidden="(?:1|true)"', t) else round(float(g('width')[1]) * 8 + 5) if g('width') else 72
    px = lambda i: w.get(i + 1, 72); p = 'xl/' + m.group(1)
    def shape(q):
        nonlocal n; t = q.group(0); a = re.search(r'<x:Anchor>([^<]*)</x:Anchor>', t)
        if not a or not ('<x:Visible' in t or 'visibility:visible' in t): return t
        v = [int(i) for i in a.group(1).split(',')]
        if v[0] >= c2: return t
        wide = sum(px(i) for i in range(v[0], v[4])) - v[1] + v[5]; c, left = c2, 15 + wide
        while left > px(c) and c < c2 + 40: left -= px(c); c += 1
        v[0], v[1], v[4], v[5] = c2, 15, c, left; n += 1; return t.replace(a.group(0), f'<x:Anchor>{", ".join(map(str, v))}</x:Anchor>')
    b.parts[p] = re.sub(r'<v:shape\b.*?</v:shape>', shape, b.text(p), flags=re.S).encode('utf8'); return n


def fix(name, data, log=None):
    b = Book(data); st = Styles(b); done = moved = cut = 0
    for i, (sh, hidden) in enumerate(b.order):
        a = b.area(i)
        if hidden or not a or re.search('raw', sh, re.I): continue
        x, k = split(b.get(sh), a); cut += k; b.put(sh, view(frame(x, a, st))); moved += notes(b, sh, a[2]); done += 1
    st.save()
    if log is not None: log.append(f'{name}: 겉 테두리 {done}장' + (f', 메모 {moved}개 표 밖으로' if moved else '') + (f', 쪽을 넘는 합친 칸 {cut}개 나눔' if cut else ''))
    return b.save()
