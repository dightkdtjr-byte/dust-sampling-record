# 문서 번호가 있던 빈 줄 없애기 (문서 번호는 바닥글로 옮겨 줄만 남아 있던 것)
#   ① 「(여 백)」 바로 위의 빈 줄은 여백과 한 칸으로 합침  ② 여백이 없는 시트는 그 줄을 숨김 (줄 번호가 바뀌면 식·칸 지도가 어긋나므로 지우지 않음)
#   ③ 계산과정 시트의 맨 위 빈 줄, 중금속 계산과정의 제목과 표 사이 빈 줄도 숨김  ④ 암모니아 결재란: 이름이 비면 0 이 찍히던 것
import re
from xmlbook import Book, col, num, formula
from form_frame import Styles

HIDE = {'사이안화수소': [('시험기록부', 34)], '수은': [('시험기록부', 24)], '암모니아': [('시험기록부 (전체)', 33)], '비소': [('시험기록부(As)', 67)], '중금속': [('계산과정', 3)]}
NAMES = [('황화수소', '계산과정', ['A4', 'A5', 'A7', 'A8']), ('황화수소', '시험기록부', ['A21']), ('사이안화수소', '시험기록부', ['A21', 'A22', 'A23']),
         ('SOx', '계산과정', [f'C{r}' for r in range(8, 14)]), ('SOx', None, [f'C{r}' for r in range(23, 32)])]
ROW = lambda r: re.compile(rf'<row\b(?=[^>]*\br="{r}")([^>]*?)(?:/>|>(.*?)</row>)', re.S)
CELL = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)


def cells(x, r):
    m = ROW(r).search(x); return {num(t.group(1)): t.group(0) for t in CELL.finditer(m.group(2) or '')} if m else {}


def merges(x): return [(num(a), int(b), num(c), int(d), t) for t, a, b, c, d in re.findall(r'(<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>)', x)]
def empty(x, r, c1, c2): return not any(c1 <= c <= c2 and re.search(r'<v>|<f\b|<is>', t) for c, t in cells(x, r).items()) and not any(b < r <= d and a <= c2 for a, b, c, d, _ in merges(x))
def hidden(x, r): m = ROW(r).search(x); return bool(m and re.search(r'hidden="(?:1|true)"', m.group(1)))


def hide(x, r):
    m = ROW(r).search(x); assert m, r; return x if hidden(x, r) else x[:m.start(1)] + re.sub(r'\s+hidden="[^"]*"', '', m.group(1)) + ' hidden="1"' + x[m.end(1):]


def join(x, area, st, strings):   # 여백 칸을 위의 빈 줄까지 넓힘 → (시트, 합친 줄 수)
    c1, r1, c2, r2 = area; brk = {int(i) for i in re.findall(r'<brk\b[^>]*\bid="(\d+)"', x)}
    for a, b, c, d, tag in merges(x):
        t = cells(x, b).get(a, ''); v = re.search(r't="s"[^>]*>.*?<v>(\d+)</v>', t); s = strings[int(v[1])] if v else ''.join(re.findall(r'<t[^>]*>([^<]*)</t>', t))
        if re.sub(r'\s', '', s) != '(여백)' or a != c1: continue
        top = b
        while top - 1 > r1 and top - 1 not in brk and empty(x, top - 1, c1, c2): top -= 1
        if top == b: return x, 0
        for q in merges(x):
            if top <= q[1] and q[3] < b and q[0] <= c2: x = x.replace(q[4], '', 1)
        x = x.replace(tag, f'<mergeCell ref="{col(a)}{top}:{col(c)}{d}"/>', 1); n = len(merges(x)); x = re.sub(r'<mergeCells\b[^>]*>', f'<mergeCells count="{n}">', x, count=1)
        old = {k: int((re.search(r'\bs="(\d+)"', y) or [0, 0])[1]) for k, y in cells(x, b).items()}; body = re.search(r'>(.*)</c>$', t, re.S).group(1); typ = (re.search(r'\bt="\w+"', t) or [''])[0]
        for r in range(top, d + 1):   # 칸 모양은 여백 칸 것으로, 안쪽 선은 없앰
            have = cells(x, r)
            for k in range(a, c + 1):
                z = st.inner(old.get(k, old[a]), [q for q, on in (('top', r > top), ('bottom', r < d), ('left', k > a), ('right', k < c)) if on]); y = f'<c r="{col(k)}{r}" s="{z}"'
                have[k] = y + (f' {typ}>{body}</c>' if (r, k) == (top, a) else '/>')
            m = ROW(r).search(x); x = x[:m.start()] + f'<row{m.group(1)}>' + ''.join(have[k] for k in sorted(have)) + '</row>' + x[m.end():]
        return x, b - top
    return x, 0


def fix(name, data, log=None):
    n0 = 0; b = Book(data); st = Styles(b); si = re.findall(r'<si\b[^>]*/>|<si\b.*?</si>', b.text('xl/sharedStrings.xml'), re.S) if 'xl/sharedStrings.xml' in b.parts else []; strings = [''.join(re.findall(r'<t[^>]*>([^<]*)</t>', s)) for s in si]; j = h = 0
    for i, (sh, off) in enumerate(b.order):
        a = b.area(i)
        if off or not a or re.search('raw', sh, re.I): continue
        x = b.get(sh)
        if sh.startswith('계산과정'):
            r = a[1]
            while r < a[3] and empty(x, r, 1, 200) and ROW(r).search(x) and not hidden(x, r): x = hide(x, r); h += 1; r += 1
        else:
            if re.search('폼알데하이드|아세트알데하이드', name) and '<mergeCell ref="A21:A24"/>' in x: x = x.replace('<mergeCell ref="A21:A24"/>', '<mergeCell ref="A21:A23"/>', 1)   # 시료 세 줄 아래, 「흡수액」 칸만 걸친 빈 줄도 여백으로
            x, n = join(x, a, st, strings); j += n > 0
        for s, r in next((v for k, v in HIDE.items() if k in name), []):
            if s == sh and not hidden(x, r): assert empty(x, r, a[0], a[2]), (name, sh, r); x = hide(x, r); h += 1
        b.put(sh, x)
    z = 0
    if '암모니아' in name:
        for sh, _ in b.order:
            if not sh.startswith('시험기록부'): continue
            x = b.get(sh)
            for r in (2, 3):
                for c, t in cells(x, r).items():
                    f = re.search(r'<f[^>]*>([^<]*)</f>', t); a = f'{col(c)}{r}'
                    if f and re.fullmatch(r"'?시험기록부[^!]*'?![A-Z]+\d+(:[A-Z]+\d+)?", f[1].replace('&apos;', "'")): x = formula(x, a, lambda g: re.sub(r':[A-Z]+\d+$', '', g) + '&""'); z += 1
            b.put(sh, x)
    # 시료 이름이 비면 0 이 찍히던 칸 (이름만 옮겨 적는 식)
    for key, sh, at in NAMES:
        if not name.startswith('시험기록부_' + key): continue
        sh = sh or b.order[0][0]; x = b.get(sh)
        for a in at: x = formula(x, a, lambda g: g if '&' in g else g + '&""'); n0 += 1
        b.put(sh, x)
    st.save()
    if log is not None and j + h + z + n0: log.append(f'{name}: 여백과 합친 시트 {j}장, 숨긴 빈 줄 {h}개' + (f', 결재란 0 없앰 {z}칸' if z else '') + (f', 시료명 0 없앰 {n0}칸' if n0 else ''))
    return b.save()
