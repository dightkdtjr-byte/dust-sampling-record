# 첫 쪽은 시료 표와 「(여 백)」으로 끝나고 표준물질(검량선 작성 및 관련 데이터)은 다음 쪽에서 시작하게
#   ① 여백이 있는 양식(CS2·이황화메틸·알데하이드 2종): 시료 표를 첫 쪽으로 올리고 여백 아래에서 쪽을 나눔
#   ② 문서 번호가 있던 숨긴 줄이 그 자리에 있는 양식(페놀·암모니아 2장): 그 줄을 여백으로
#   ③ 사이안화수소·황화수소: 그 자리에 빈 줄이 없어 표준물질 표를 한 줄 내리고 24행을 여백으로 (사이안화수소는 표 아래 숨긴 줄 34, 황화수소는 그래프 칸 첫 줄 33을 씀)
#   ④ 암모니아(전체)·수은: 첫 쪽의 남는 줄 높이를 줄여 시료 표까지 첫 쪽에. 암모니아(전체)는 숨긴 줄을 여백으로, 수은은 빈 줄이 없어 쪽만 나눔
import re
from xmlbook import Book, col, num
from blank_row import ROW, CELL
from form_frame import Styles

FULL = 1148   # 배율 66%·위아래 0.45인치에서 한 쪽에 들어가는 줄 높이 합 (중금속·염화수소 첫 쪽과 같음)
UP = {'CS2': (38, 40, {}), '이황화메틸': (38, 40, {}), '아세트알데하이드': (24, 27, {13: 46, 14: 112}), '폼알데하이드': (24, 27, {13: 46, 14: 112})}
OPEN = {'페놀화합물': [('시험기록부', 24)], '암모니아': [('시험기록부 (H2O2)', 27), ('시험기록부(BA)', 27)]}
TIGHT = {('암모니아', '시험기록부 (전체)'): ({11: 70, 14: 94, 15: 42, 20: 76, **{r: 22.5 for r in range(21, 33)}}, 33),   # {줄: 높이}, 쪽을 나눌 줄
         ('수은화합물', '시험기록부'): ({**{r: 27 for r in range(3, 10)}, 10: 78, 12: 28, 13: 24, 14: 60, 15: 32, 16: 76, 17: 30, 18: 78, 19: 36, 20: 28, 21: 28, 22: 39, 23: 28, **{r: 24 for r in range(26, 32)}}, 31)}
DOWN = {'사이안화수소': (24, 33), '황화수소': (24, 32)}   # 한 줄 내리는 칸 (A~L열). 프로그램의 LAY 와 같아야 함
SHEET = '시험기록부'
REF = re.compile(r"(?<![!A-Za-z0-9_'$:])(\$?)([A-Z]{1,2})(\$?)(\d+)(?![\d(A-Za-z])")


def height(x, r, h=None):   # 줄 높이 (h 를 주면 바꿈)
    m = ROW(r).search(x); a = m.group(1); hid = 'hidden="1"' in a
    if h is None: return 0 if hid else float((re.search(r'\bht="([\d.]+)"', a) or [0, 13.5])[1])
    a = re.sub(r'\s+(?:ht|customHeight|hidden)="[^"]*"', '', a); return x[:m.start(1)] + a + f' ht="{h:g}" customHeight="1"' + x[m.end(1):]


def brk(x, ids, c2): return re.sub(r'<rowBreaks.*?</rowBreaks>', f'<rowBreaks count="{len(ids)}" manualBreakCount="{len(ids)}">' + ''.join(f'<brk id="{i}" max="{c2 - 1}" man="1"/>' for i in ids) + '</rowBreaks>', x, count=1, flags=re.S)
def breaks(x): return [int(i) for i in re.findall(r'<brk\b[^>]*\bid="(\d+)"', x)]


def blank_style(b):   # 다른 양식의 여백 칸과 같은 모양: 맑은 고딕 22, 가운데, 가는 선
    s = b.text('xl/styles.xml'); ids = []
    for tag, one in (('fonts', '<font><sz val="22"/><name val="맑은 고딕"/><family val="3"/><charset val="129"/></font>'),
                     ('borders', '<border>' + ''.join(f'<{t} style="thin"><color indexed="64"/></{t}>' for t in ('left', 'right', 'top', 'bottom')) + '<diagonal/></border>'),
                     ('cellXfs', None)):
        m = re.search(rf'<{tag}\b[^>]*>(.*?)</{tag}>', s, re.S); n = len(re.findall({'fonts': r'<font\b', 'borders': r'<border\b', 'cellXfs': r'<xf\b'}[tag], m.group(1)))
        one = one or f'<xf numFmtId="0" fontId="{ids[0]}" fillId="0" borderId="{ids[1]}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
        head = re.sub(r'\bcount="\d+"', f'count="{n + 1}"', s[m.start():m.start(1)]); s = s[:m.start()] + head + m.group(1) + one + s[m.end(1):]; ids.append(n)
    b.parts['xl/styles.xml'] = s.encode('utf8'); return ids[2]


def put_blank(x, r, c2, z, h):   # r 행을 여백 한 칸으로
    x = height(x, r, h); m = ROW(r).search(x); rest = [t.group(0) for t in CELL.finditer(m.group(2) or '') if num(t.group(1)) > c2]
    mine = [f'<c r="{col(k)}{r}" s="{z}"' + (' t="inlineStr"><is><t xml:space="preserve">(여      백)</t></is></c>' if k == 1 else '/>') for k in range(1, c2 + 1)]
    x = x[:m.start()] + f'<row{m.group(1)}>' + ''.join(mine + rest) + '</row>' + x[m.end():]
    x = re.sub(rf'<mergeCell ref="[A-Z]+{r}:([A-Z]+){r}"/>', lambda t: t[0] if num(t[1]) > c2 else '', x); return x.replace('</mergeCells>', f'<mergeCell ref="A{r}:{col(c2)}{r}"/></mergeCells>', 1)


def down(b, x, lo, hi, c2):   # A~끝 열의 lo~hi 행을 한 줄 아래로 (표 밖 도움 칸은 그대로)
    mv = lambda t: REF.sub(lambda m: f'{m[1]}{m[2]}{m[3]}{int(m[4]) + 1}' if num(m[2]) <= c2 and lo <= int(m[4]) <= hi else m[0], t)
    for r in range(hi, lo - 1, -1):
        a, d = ROW(r).search(x), ROW(r + 1).search(x); assert a and d, r; A = [t.group(0) for t in CELL.finditer(a.group(2) or '')]; D = [t.group(0) for t in CELL.finditer(d.group(2) or '')]
        out = lambda L: [t for t in L if num(re.match(r'<c r="([A-Z]+)', t)[1]) > c2]; mine = [re.sub(r'^<c r="([A-Z]+)\d+"', rf'<c r="\g<1>{r + 1}"', t) for t in A if num(re.match(r'<c r="([A-Z]+)', t)[1]) <= c2]
        assert not any(re.search(r'<f[ >/]', t) for t in mine), r; at = re.sub(r'\br="\d+"', f'r="{r + 1}"', a.group(1), count=1)
        x = x[:d.start()] + f'<row{at}>' + ''.join(mine + out(D)) + '</row>' + x[d.end():]; a = ROW(r).search(x); x = x[:a.start()] + f'<row{a.group(1)}>' + ''.join(out(A)) + '</row>' + x[a.end():]
    def one(m):   # 병합: 옮긴 줄은 +1, 옮긴 끝 바로 아래에서 시작해 여러 줄이던 칸(그래프 자리)은 한 줄 줄임
        a, r1, c, r2 = num(m[1]), int(m[2]), num(m[3]), int(m[4])
        if a > c2: return m[0]
        if lo <= r1 <= hi: assert r2 <= hi; r1 += 1; r2 += 1
        elif r1 == hi + 1: assert r2 > r1; r1 += 1
        return f'<mergeCell ref="{m[1]}{r1}:{m[3]}{r2}"/>'
    x = re.sub(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', one, x)
    def cf(m):   # 조건부 서식: 범위가 옮긴 칸이면 범위와 식을 같이
        sq = re.search(r'sqref="([^"]*)"', m[0])[1]; new = ' '.join(':'.join(mv(p) for p in s.split(':')) for s in sq.split(' '))
        return m[0] if new == sq else re.sub(r'(<formula>)(.*?)(</formula>)', lambda f: f[1] + mv(f[2]) + f[3], m[0], flags=re.S).replace(f'sqref="{sq}"', f'sqref="{new}"', 1)
    x = re.sub(r'<conditionalFormatting\b.*?</conditionalFormatting>', cf, x, flags=re.S); n = 0
    for p in b.parts:
        if not re.fullmatch(r'xl/charts/chart\d+\.xml', p): continue
        t = b.text(p); q = re.sub(r"(<c:f>'?시험기록부'?!)([^<]*)(</c:f>)", lambda m: m[1] + ':'.join(REF.sub(lambda g: f'{g[1]}{g[2]}{g[3]}{int(g[4]) + 1}' if lo <= int(g[4]) <= hi else g[0], s) for s in m[2].split(':')) + m[3], t); n += q != t; b.parts[p] = q.encode('utf8')
    assert n, '검량선 그래프'; return x


THIN = '<{0} style="thin"><color indexed="64"/></{0}>'
def soften(x, r, c2, st):   # 예전에 쪽이 나뉘던 r 행 아래의 굵은 선을 가는 선으로 (쪽 가운데로 들어온 줄)
    for q, side in ((r, 'bottom'), (r + 1, 'top')):
        m = ROW(q).search(x)
        def one(t):
            s = int((re.search(r'\bs="(\d+)"', t[0]) or [0, 0])[1]); bd = st.borders[int((re.search(r'borderId="(\d+)"', st.xfs[s]) or [0, 0])[1])]
            if num(t[1]) > c2 or not re.search(rf'<{side} style="(?:medium|thick)"', bd): return t[0]
            return re.sub(r'\bs="\d+"', f's="{st.edge(s, [side], THIN)}"', t[0], count=1)
        x = x[:m.start(2)] + CELL.sub(one, m.group(2) or '') + x[m.end(2):]
    return x


def anchors(b, sh, fn):   # 그림·그래프 자리 (0부터 세는 줄, EMU)
    rp = re.sub(r'([^/]+)$', r'_rels/\1.rels', b.sheets[sh]); p = 'xl/' + re.search(r'Target="(?:\.\./|/xl/)(drawings/drawing\d+\.xml)"', b.text(rp))[1]; t = b.text(p)
    t = re.sub(r'<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>', lambda m: fn(m[0]), t, flags=re.S); b.parts[p] = t.encode('utf8')


def fix(name, data, log=None):
    key = re.sub(r'^시험기록부_|\.xls\w$', '', name); done = []
    if key not in UP and key not in OPEN and key not in DOWN and key not in [k for k, _ in TIGHT]: return data
    b = Book(data); was = {sh: breaks(b.get(sh)) for sh, _ in b.order}; opened = {}; area = {sh: b.area(i) for i, (sh, _) in enumerate(b.order)}; total = lambda x, a, z: sum(height(x, r) for r in range(a, z + 1) if ROW(r).search(x))
    if key in UP:
        sh = b.order[0][0]; x = b.get(sh); r1, r2, less = UP[key]; assert f'<mergeCell ref="A{r1}:{col(area[sh][2])}{r2}"/>' in x, key
        for r, h in less.items(): x = height(x, r, h)
        left = FULL - total(x, 1, r1 - 1); assert left >= 36, (key, left); h = int(min(left, 90) / (r2 - r1 + 1) * 4) / 4
        for r in range(r1, r2 + 1): x = height(x, r, h)
        b.put(sh, brk(x, [r2], area[sh][2])); done.append(sh)
    if key in OPEN or key in DOWN: z = blank_style(b)
    for sh, r in OPEN.get(key, []):
        x = b.get(sh); assert r in breaks(x) and not height(x, r), (sh, r); left = FULL - total(x, 1, r - 1); assert left >= 36, (sh, left)
        b.put(sh, put_blank(x, r, area[sh][2], z, int(min(left, 90)))); done.append(sh); opened.setdefault(sh, []).append(r)
    for (k, sh), (rows, r) in TIGHT.items():
        if k != key: continue
        x = b.get(sh); c2 = area[sh][2]
        for q, h in rows.items(): assert height(x, q) >= h, (sh, q); x = height(x, q, h)
        if not height(x, r): left = FULL - total(x, 1, r - 1); assert left >= 34, (sh, left); x = put_blank(x, r, c2, z, int(min(left, 90))); opened.setdefault(sh, []).append(r)
        else:   # 수은: 첫 식 그림을 줄인 줄에 맞춰 올림
            rp = re.sub(r'([^/]+)$', r'_rels/\1.rels', b.sheets[sh]); p = 'xl/' + re.search(r'Target="(?:\.\./|/xl/)(drawings/drawing\d+\.xml)"', b.text(rp))[1]
            t, n = re.subn(r'(<xdr:oneCellAnchor><xdr:from>(?:(?!</xdr:from>).)*<xdr:row>11</xdr:row><xdr:rowOff>)\d+', lambda m: m[1] + str(8 * 12700), b.text(p), flags=re.S); assert n == 1, n; b.parts[p] = t.encode('utf8')
            m = ROW(32).search(x); assert not [t for t in CELL.finditer(m.group(2)) if 2 < num(t.group(1)) <= c2 and '<v>' in t.group(0)]   # 13번 제목이 좁은 칸에서 세 줄로 접히던 것
            x = re.sub(r'<mergeCell ref="[B-L]32:[B-L]32"/>', '', x).replace('</mergeCells>', f'<mergeCell ref="B32:{col(c2)}32"/></mergeCells>', 1); x = height(x, 32, 36)
            s0 = int(re.search(r'<c r="B32" s="(\d+)"', x)[1]); s = b.text('xl/styles.xml'); m = re.search(r'<cellXfs\b[^>]*>(.*?)</cellXfs>', s, re.S); L = re.findall(r'<xf\b[^>]*/>|<xf\b.*?</xf>', m.group(1), re.S)
            L.append(re.sub(r'<alignment\b[^>]*/>', '<alignment horizontal="left" vertical="center"/>', L[s0])); b.parts['xl/styles.xml'] = (s[:m.start()] + f'<cellXfs count="{len(L)}">' + ''.join(L) + '</cellXfs>' + s[m.end():]).encode('utf8')
            x = re.sub(r'<c r="B32"[^>]*?>.*?</c>', f'<c r="B32" s="{len(L) - 1}" t="inlineStr"><is><t>검량선 작성 및 관련 데이터</t></is></c>', x, count=1, flags=re.S)
            for k in range(3, c2 + 1): x = re.sub(rf'(<c r="{col(k)}32" s=")\d+"', rf'\g<1>{len(L) - 1}"', x, count=1)
        b.put(sh, brk(x, [r], c2)); done.append(sh)
    if key in DOWN:
        lo, hi = DOWN[key]; x = b.get(SHEET); c2 = area[SHEET][2]; x = down(b, x, lo, hi, c2); x = put_blank(x, lo, c2, z, 90); x = brk(x, [lo], c2)
        if key == '황화수소':   # 그래프도 한 줄 아래에서 시작, 줄어든 만큼 그래프 칸 첫 줄을 높임
            x = height(x, hi + 2, height(x, hi + 2) + 30); anchors(b, SHEET, lambda a: re.sub(r'(<xdr:from>.*?<xdr:row>)32(</xdr:row>)', r'\g<1>33\2', a, flags=re.S))
        else:   # 사이안화수소: 표준물질 앞부분이 넘어온 만큼 그래프 줄(39)을 낮춤
            over = total(x, lo + 1, area[SHEET][3]) - FULL; h = height(x, 39); cut = max(0, over + 1); x = height(x, 39, h - cut)
            anchors(b, SHEET, lambda a: re.sub(r'(<xdr:to>.*?<xdr:row>38</xdr:row><xdr:rowOff>)(\d+)', lambda m: m[1] + str(int(m[2]) - int(cut * 12700)), a, flags=re.S))
        b.put(SHEET, x); done.append(SHEET)
    st = Styles(b)
    for sh in done:
        x = b.get(sh); lo, hi = DOWN.get(key, (0, -1))
        for r in was[sh]:
            r += lo <= r <= hi
            if r not in breaks(x): x = soften(x, r, area[sh][2], st)
        for r in opened.get(sh, []):   # 숨긴 줄을 여백으로 연 자리: 그 윗줄은 이제 쪽 끝이 아님 (숨긴 줄 대신 받아 둔 굵은 밑선이 여백 위에 남던 것)
            assert height(x, r) and height(x, r - 1) and r - 1 not in breaks(x), (sh, r); x = soften(x, r - 1, area[sh][2], st)
        b.put(sh, x)
    st.save()
    ss = 'xl/sharedStrings.xml'
    if ss in b.parts: b.parts[ss] = re.sub(r'(<t[^>]*>)\(여백\)(</t>)', '<t xml:space="preserve">(여      백)</t>', b.text(ss)).encode('utf8')   # 여백 글자를 다른 양식과 같게
    for sh in done:   # 쪽마다 넘치지 않는지
        x = b.get(sh); e = [0] + breaks(x) + [area[sh][3]]; n = len(re.findall(r'<mergeCell ', x)); b.put(sh, re.sub(r'<mergeCells\b[^>]*>', f'<mergeCells count="{n}">', x, count=1))
        for a, c in zip(e, e[1:]): assert total(x, a + 1, c) <= FULL + .5, (name, sh, a, c, total(x, a + 1, c))
    if log is not None: log.append(f'{name}: 첫 쪽을 여백으로 끝내고 표준물질은 다음 쪽 ({", ".join(done)})')
    return b.save()


def entry(E):   # 프로그램 칸 지도: 한 줄 내린 칸
    n = 0
    for f, e in E.items():
        key = re.sub(r'^시험기록부_|\.xls\w$', '', f)
        if key not in DOWN: continue
        lo, hi = DOWN[key]
        for x in e.get('fields', []) + (e.get('record') or []):
            sh, a = x['c'].rsplit('!', 1); q = REF.sub(lambda m: f'{m[1]}{m[2]}{m[3]}{int(m[4]) + 1}' if sh == SHEET and num(m[2]) <= 12 and lo <= int(m[4]) <= hi else m[0], a.replace(':', ' : ')).replace(' : ', ':')
            if q != a: x['c'] = f'{sh}!{q}'; n += 1
    return n
