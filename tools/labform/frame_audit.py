# 겉 테두리 점검: 인쇄되는 시트마다 인쇄 범위 둘레와 쪽이 나뉘는 줄이 검정 굵은 선(medium)으로 끊김 없는지, 쪽이 나뉘지 않는 표 안쪽을 굵은 선이 가로지르지 않는지
#   python3 -I tools/labform/frame_audit.py <시험기록부.html | 엑셀 폴더 | 엑셀 파일> ...  [--raw] [--inner] [-q]
#   ① 둘레: 보이는 첫·끝 줄/열의 바깥 변 (숨긴 줄·열은 건너뜀, 합친 칸은 가장자리 칸의 선) ② 쪽 나눔(rowBreaks·colBreaks): 위 쪽의 밑선과 아래 쪽의 윗선 둘 다
#   ③ 떠도는 선: 쪽 나눔이 아닌 안쪽 줄 사이를 왼쪽 끝부터(또는 오른쪽 끝까지) 반 넘게 가로지르는 굵은 선, 둘레 칸에서 시작하는 짧은 굵은 선 토막
#   raw 시트는 기기 출력지 자리라 테두리를 두르지 않음 → --raw 를 줄 때만 봄. --inner: 양식이 원래 가진 안쪽 굵은 선(구역 나눔)도 모두 적음
#   찾은 것이 있으면 끝값 1. 프로그램이 만든 엑셀(받기)도 같은 규칙으로 봄: verify_js/_frame_dl.cjs 로 받아 둔 폴더를 주면 됨
import sys, os, re, io, json, base64, zipfile

# 양식이 원래 가진 안쪽 굵은 선 (계산과정의 제목 밑줄·구역 상자): 쪽 나눔이 아니어도 떠도는 선으로 치지 않음. {(파일 이름에 든 글, 시트): 그 줄 아래}
DESIGN = {('비소화합물', '계산과정(As)'): {1, 4, 8, 12, 13}, ('수은화합물', '계산과정'): {1, 14}, ('중금속', '계산과정'): {2, 5, 10, 15, 24, 26}, ('페놀화합물', '계산과정'): {1}}
PAPER = {9: (595.28, 841.89), 8: (841.89, 1190.55), 1: (612, 792)}   # 용지 번호 → (너비, 높이) pt

num = lambda s: sum((ord(c) - 64) * 26 ** i for i, c in enumerate(reversed(s)))
unesc = lambda s: s.replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'").replace('&amp;', '&')


def col(k):
    s = ''
    while k: k, r = divmod(k - 1, 26); s = chr(65 + r) + s
    return s


def black(t):   # 선 색: 검정 (자동·64번·검정 rgb·글자색 테마 1)
    m = re.search(r'<color\b([^>]*)/?>', t)
    if not m: return True
    a = m.group(1); g = lambda k: (re.search(rf'\b{k}="([^"]*)"', a) or [None, None])[1]
    return g('auto') in ('1', 'true') or g('indexed') in ('64', '8') or (g('rgb') or '').upper() in ('FF000000', '00000000') or (g('theme') == '1' and not g('tint'))


class Sheet:
    def __init__(self, x, borders, xfs):
        self.s = {}; self.hid_r = set(); self.hid_c = set(); self.rs = {}; self.cs = {}
        for t in re.findall(r'<col\b[^>]*>', (re.search(r'<cols>.*?</cols>', x, re.S) or [''])[0]):
            g = lambda k: re.search(rf'\b{k}="([^"]*)"', t); a, b = int(g('min')[1]), min(int(g('max')[1]), 400)
            for c in range(a, b + 1):
                if g('hidden') and g('hidden')[1] in ('1', 'true'): self.hid_c.add(c)
                if g('style'): self.cs[c] = int(g('style')[1])
        for m in re.finditer(r'<row\b([^>]*?)(?:/>|>(.*?)</row>)', x, re.S):
            a = m.group(1); r = int(re.search(r'\br="(\d+)"', a)[1])
            if re.search(r'\bhidden="(?:1|true)"', a): self.hid_r.add(r)
            if 'customFormat="1"' in a and re.search(r'\bs="(\d+)"', a): self.rs[r] = int(re.search(r'\bs="(\d+)"', a)[1])
            for c in re.finditer(r'<c\b([^>]*?)(?:/>|>)', m.group(2) or ''):
                q = re.search(r'\br="([A-Z]+)\d+"', c.group(1)); s = re.search(r'\bs="(\d+)"', c.group(1))
                if q: self.s[r, num(q[1])] = int(s[1]) if s else 0
        self.cov = {}
        for a, b, c, d in re.findall(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', x):
            g = (num(a), int(b), num(c), int(d))
            if (g[2] - g[0] + 1) * (g[3] - g[1] + 1) > 20000: continue
            for r in range(g[1], g[3] + 1):
                for k in range(g[0], g[2] + 1): self.cov[r, k] = g
        ids = lambda tag: [int(i) for i in re.findall(r'<brk\b[^>]*\bid="(\d+)"', (re.search(rf'<{tag}\b.*?</{tag}>', x, re.S) or [''])[0])]
        self.rb, self.cb = ids('rowBreaks'), ids('colBreaks'); self.view = (re.search(r'<sheetView\b[^>]*>', x) or [''])[0]
        g = lambda tag, k, d: float((re.search(rf'<{tag}\b[^>]*?\b{k}="([^"]*)"', x) or [0, d])[1])
        self.ht = {int(a): float(b) for a, b in re.findall(r'<row\b(?=[^>]*\br="(\d+)")(?=[^>]*\bht="([\d.]+)")', x)}; self.dh = g('sheetFormatPr', 'defaultRowHeight', 15)
        land = bool(re.search(r'<pageSetup\b[^>]*orientation="landscape"', x)); w, h = PAPER.get(int(g('pageSetup', 'paperSize', 9)), PAPER[9]); self.fit = bool(re.search(r'<pageSetUpPr\b[^>]*fitToPage="(?:1|true)"', x))
        self.page = ((w if land else h) - 72 * (g('pageMargins', 'top', .75) + g('pageMargins', 'bottom', .75))) / (g('pageSetup', 'scale', 100) / 100)   # 한 쪽에 들어가는 줄 높이 합 (pt)
        self.side = {}
        for i, xf in enumerate(xfs):
            bd = borders[int((re.search(r'borderId="(\d+)"', xf) or [0, 0])[1])] if borders else ''; o = {}
            for t in ('left', 'right', 'top', 'bottom'):
                m = re.search(rf'<{t}\b[^>]*/>|<{t}\b.*?</{t}>', bd, re.S); st = m and re.search(r'style="(\w+)"', m.group(0))
                o[t] = (st[1], black(m.group(0))) if st and st[1] != 'none' else None
            self.side[i] = o

    def line(self, r, c, t):   # 칸 (r, c) 의 t 쪽 선 (모양, 검정?) · 합친 칸 안쪽 변은 없음
        g = self.cov.get((r, c))
        if g and ((t == 'left' and c > g[0]) or (t == 'right' and c < g[2]) or (t == 'top' and r > g[1]) or (t == 'bottom' and r < g[3])): return None
        s = self.s.get((r, c), self.rs.get(r, self.cs.get(c, 0))); return self.side.get(s, {}).get(t)

    def thick(self, r, c, t): q = self.line(r, c, t); return bool(q and q[0] == 'medium' and q[1])
    def heavy(self, r, c, t): q = self.line(r, c, t); return bool(q and q[0] in ('medium', 'thick'))


def runs(L):   # 이어진 수 묶음
    out = []
    for k in sorted(L):
        if out and k == out[-1][1] + 1: out[-1][1] = k
        else: out.append([k, k])
    return out


def span(L, f=str): return ','.join(f(a) if a == b else f'{f(a)}~{f(b)}' for a, b in runs(L))


def audit_sheet(S, area, inner=False, design=()):
    c1, r1, c2, r2 = area; out = []; rows = [r for r in range(r1, r2 + 1) if r not in S.hid_r]; cols = [c for c in range(c1, c2 + 1) if c not in S.hid_c]
    if not rows or not cols: return ['보이는 줄·열이 없음']
    ri = {r: i for i, r in enumerate(rows)}; ci = {c: i for i, c in enumerate(cols)}
    # ① 둘레 (바깥 이웃 칸의 마주 보는 변도 같은 선)
    T, Bm, Lf, Rt = rows[0], rows[-1], cols[0], cols[-1]
    bad = [r for r in rows if not (S.thick(r, Lf, 'left') or (Lf > 1 and Lf - 1 not in S.hid_c and S.thick(r, Lf - 1, 'right')))]
    if bad: out.append(f'왼쪽 변 {col(Lf)}열 {span(bad)}행 굵은 선 없음')
    bad = [r for r in rows if not (S.thick(r, Rt, 'right') or (Rt + 1 not in S.hid_c and S.thick(r, Rt + 1, 'left')))]
    if bad: out.append(f'오른쪽 변 {col(Rt)}열 {span(bad)}행 굵은 선 없음')
    bad = [c for c in cols if not (S.thick(T, c, 'top') or (T > 1 and T - 1 not in S.hid_r and S.thick(T - 1, c, 'bottom')))]
    if bad: out.append(f'윗변 {T}행 {span(bad, col)}열 굵은 선 없음')
    bad = [c for c in cols if not (S.thick(Bm, c, 'bottom') or (Bm + 1 not in S.hid_r and S.thick(Bm + 1, c, 'top')))]
    if bad: out.append(f'밑변 {Bm}행 {span(bad, col)}열 굵은 선 없음' + (f' (인쇄 범위 끝 {r2}행은 숨김)' if Bm != r2 else ''))
    # ② 쪽 나눔: 위 쪽 끝 줄의 밑선, 아래 쪽 첫 줄의 윗선
    cut = set()
    for k in S.rb:
        up = [r for r in rows if r <= k]; dn = [r for r in rows if r > k]
        if not up or not dn: continue
        a, b = up[-1], dn[0]; cut.add(ri[a])
        bad = [c for c in cols if not S.thick(a, c, 'bottom')]
        if bad: out.append(f'쪽 나눔 {k}행 아래: 위 쪽 끝 {a}행 밑선 {span(bad, col)}열 굵은 선 없음')
        bad = [c for c in cols if not S.thick(b, c, 'top')]
        if bad: out.append(f'쪽 나눔 {k}행 아래: 다음 쪽 첫 {b}행 윗선 {span(bad, col)}열 굵은 선 없음')
    vcut = set()
    for k in S.cb:
        lf = [c for c in cols if c <= k]; rt = [c for c in cols if c > k]
        if not lf or not rt: continue
        a, b = lf[-1], rt[0]; vcut.add(ci[a])
        bad = [r for r in rows if not S.thick(r, a, 'right')]
        if bad: out.append(f'쪽 나눔 {col(k)}열 오른쪽: {col(a)}열 오른쪽 선 {span(bad)}행 굵은 선 없음')
        bad = [r for r in rows if not S.thick(r, b, 'left')]
        if bad: out.append(f'쪽 나눔 {col(k)}열 오른쪽: {col(b)}열 왼쪽 선 {span(bad)}행 굵은 선 없음')
    # 쪽 나눔 없이 한 쪽 높이를 넘으면 엑셀이 스스로 쪽을 나눔 → 그 자리에는 굵은 선이 없음
    if not S.fit:
        e = [rows[0] - 1] + sorted(k for k in S.rb if rows[0] <= k < rows[-1]) + [rows[-1]]
        for a, b in zip(e, e[1:]):
            h = sum(S.ht.get(r, S.dh) for r in rows if a < r <= b)
            if h > S.page + .5: out.append(f'{a + 1}~{b}행 높이 {h:.0f}pt 가 한 쪽({S.page:.0f}pt)을 넘음: 쪽 나눔 없이 쪽이 갈림')
    # ③ 안쪽 줄 사이의 굵은 선
    n = len(cols)
    for i in range(len(rows) - 1):
        if i in cut or (rows[i] in design and not inner): continue
        a, b = rows[i], rows[i + 1]; on = [j for j, c in enumerate(cols) if S.heavy(a, c, 'bottom') or S.heavy(b, c, 'top')]
        for p, q in runs(on):
            ln = q - p + 1; edge = p == 0 or q == n - 1; whole = ln * 2 > n and edge; stub = edge and not whole
            # 둘레 칸에서 시작하는 선은 테두리를 잘못 그은 자리(끝 줄이 바뀜), 반 넘게 가로지르면 쪽 끝 선이 남은 것
            if inner or whole or (stub and (p == 0) != (q == n - 1) and ln <= 3 and not any(S.cov.get((a, cols[j])) and S.cov[a, cols[j]][3] > a for j in range(p, q + 1))):
                out.append(f'{"떠도는 굵은 선" if whole or stub else "안쪽 굵은 선"}: {a}행 아래 {col(cols[p])}~{col(cols[q])}열 (쪽 나눔 아님)')
    if inner:
        for j in range(n - 1):
            if j in vcut: continue
            a, b = cols[j], cols[j + 1]; on = [r for r in rows if S.heavy(r, a, 'right') or S.heavy(r, b, 'left')]
            for p, q in runs(on): out.append(f'안쪽 굵은 선: {col(a)}열 오른쪽 {p}~{q}행')
    return out


def audit_book(data, raw=False, inner=False, name=''):   # → [(시트, 글)]
    z = zipfile.ZipFile(io.BytesIO(data)); rd = lambda p: z.read(p).decode('utf8'); wb = rd('xl/workbook.xml'); rel = re.findall(r'<Relationship\b[^>]*>', rd('xl/_rels/workbook.xml.rels'))
    st = rd('xl/styles.xml'); grab = lambda t: (re.search(rf'<{t}\b[^>]*>(.*?)</{t}>', st, re.S) or ['', ''])[1]
    borders = re.findall(r'<border\b[^>]*/>|<border\b.*?</border>', grab('borders'), re.S); xfs = re.findall(r'<xf\b[^>]*/>|<xf\b.*?</xf>', grab('cellXfs'), re.S); out = []; seen = 0
    for i, t in enumerate(re.findall(r'<sheet\b[^>]*>', wb)):
        nm = unesc(re.search(r'\bname="([^"]*)"', t)[1]); rid = re.search(r'r:id="([^"]+)"', t)[1]
        if ('state="' in t and 'state="visible"' not in t) or (re.search('raw', nm, re.I) and not raw): continue
        m = re.search(rf'<definedName\b(?=[^>]*_xlnm\.Print_Area)(?=[^>]*localSheetId="{i}")[^>]*>([^<]*)<', wb)
        if not m: continue
        tg = re.search(r'Target="([^"]+)"', next(x for x in rel if f'Id="{rid}"' in x))[1]; S = Sheet(rd(tg.lstrip('/') if tg.startswith('/') else 'xl/' + tg), borders, xfs); seen += 1
        for a in re.split(r",(?=(?:[^']*'[^']*')*[^']*$)", unesc(m.group(1)).strip()):
            g = re.search(r'!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$', a)
            if not g: out.append((nm, f'인쇄 범위를 못 읽음: {a}')); continue
            for msg in audit_sheet(S, (num(g[1]), int(g[2]), num(g[3]), int(g[4])), inner, set().union(*[v for (k, sh), v in DESIGN.items() if sh == nm and k in name] or [set()])): out.append((nm, msg))
    return out, seen


def books(p):   # 경로 → [(이름, bytes)]
    if os.path.isdir(p):
        for d, _, fs in sorted(os.walk(p)):
            for f in sorted(fs):
                if re.search(r'\.xls[xm]$', f) and not f.startswith('~'): yield os.path.relpath(os.path.join(d, f), p), open(os.path.join(d, f), 'rb').read()
    elif p.endswith('.html'):
        for ln in open(p, encoding='utf8'):
            if ln.startswith('const FILES = {'):
                o = json.loads(re.match(r'const FILES = (\{.*\});', ln)[1])
                for k, v in o.items(): yield k, base64.b64decode(v)
                return
        raise SystemExit(p + ': FILES 줄이 없음')
    else: yield os.path.basename(p), open(p, 'rb').read()


def main(argv):
    opt = {a for a in argv if a.startswith('-')}; paths = [a for a in argv if not a.startswith('-')]; bad = n = sheets = 0
    if not paths: raise SystemExit(__doc__ or 'frame_audit.py <html|폴더|엑셀> ...')
    for p in paths:
        for name, data in books(p):
            found, k = audit_book(data, '--raw' in opt, '--inner' in opt, name); n += 1; sheets += k
            real = [x for x in found if '--inner' not in opt or not x[1].startswith('안쪽 굵은 선')]; bad += len(real)
            for sh, msg in found: print(f'{"  " if msg.startswith("안쪽 굵은 선") else "✕ "}{name} 「{sh}」 {msg}')
            if not found and '-q' not in opt: print(f'OK {name}: {k}장')
    print(f'겉 테두리 점검: 엑셀 {n}개 · 시트 {sheets}장 · 찾은 것 {bad}건'); return 1 if bad else 0


if __name__ == '__main__': sys.exit(main(sys.argv[1:]))
