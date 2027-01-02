# 값을 넣지 않은 칸은 0 이 아니라 빈칸으로 (rebuild_from_built.py 에서 curve_fix 다음)
# 최종값만 넣은 기록부의 표준상태 채취량·채취 전후 값·표준의 감응값 칸이 「0.00」으로 찍히던 것. 보여 주는 칸만 바꾸고 계산하는 칸은 그대로
import re
from page_split import Book

esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
C = '계산과정!'
SELF = '@'   # 가리키는 칸이 비었으면 빈칸
IC = {'I21': C + 'H3:K3'}
few = lambda *a: ','.join(C + x for x in a)   # 늘 적혀 있는 상수 칸은 빼고
ALD = {f'H{21 + i}': few(f'G{3 + i}', f'H{3 + i}', f'J{3 + i}') for i in range(3)}
AM = "'시험기록부 (H2O2)'!"
VOL = {   # 시트 → {칸: 이 입력이 모두 비었으면 빈칸}
    '먼지': {'시험기록부': {c: SELF for c in ('F18', 'G18', 'H18', 'I18')}},
    '브로민화합물': {'시험기록부': IC}, '염화수소': {'시험기록부': IC}, '플루오린화합물': {'시험기록부': IC},
    '비소화합물': {'시험기록부(As)': {'I23': "'계산과정(As)'!E17:E20"}},
    '사이안화수소': {'시험기록부': {'H21': few('I3', 'J3', 'L3', 'M3')}},
    '수은화합물': {'시험기록부': dict({f'F{r}': SELF for r in range(26, 32)}, I26=C + 'I3:L3')},
    '아세트알데하이드': {'시험기록부': ALD}, '폼알데하이드': {'시험기록부': ALD},
    '암모니아': {'시험기록부 (H2O2)': {'I24': few('J10', 'L10', 'M10')}, '시험기록부(BA)': {'I24': few('I4', 'J4', 'L4', 'M4')}, '시험기록부 (전체)': dict({'I24': few('I4', 'J4', 'L4', 'M4'), 'I30': few('J10', 'L10', 'M10')}, **{f'I{r}': SELF for r in range(38, 44)})},
    '페놀화합물': {'시험기록부': {'I21': few('F3', 'G3', 'I3', 'J3'), 'E21': C + 'E3:E5'}},
    '황화수소': {'시험기록부': {'J21': few('G3', 'H3', 'J3', 'K3')}},
    '중금속': {s: {'H22': SELF, 'I22': C + 'C18:C21'} for s in ('구리화합물', '납화합물', '아연화합물', '크로뮴화합물', '니켈화합물', '카드뮴화합물', '베릴륨화합물')},
}
key = lambda f: re.sub(r'^시험기록부_|\.xls\w$', '', f)
simple = re.compile(r"(?:(?:'[^']+'|[^!'(),]+)!)?\$?[A-Z]+\$?\d+")


def cell(x, c, fn):   # 한 칸의 식을 바꾸고 옛 값은 뺌
    m = re.search(rf'(<c r="{c}"(?: [^>]*)?>)<f>([^<]*)</f>(?:<v>[^<]*</v>)?</c>', x); assert m, c
    g = m.group(2); n = fn(g); return x if n == g else x[:m.start()] + re.sub(r' t="\w+"', '', m.group(1)) + f'<f>{n}</f></c>' + x[m.end():]


def wrap(rng):
    def f(g):
        if g.startswith(f'IF(COUNT({rng})=0,"",') or '="","",' in g: return g   # 이미 고침
        if rng == SELF: assert simple.fullmatch(g), g; return f'IF({g}="","",{g})'
        return f'IF(COUNT({rng})=0,"",{g})'
    return f


INDEX = re.compile(r'INDEX\((rawdata!\$A\$1:\$AZ\$3000,[^()]*)\)')


def fix(name, data, log=None):
    k = key(name); n = 0
    if k not in VOL: return data
    b = Book(data)
    for sh, cs in VOL[k].items():
        x = y = b.get(sh)
        for c, r in cs.items(): x = cell(x, c, wrap(r)); n += 1
        if k in ('브로민화합물', '염화수소', '플루오린화합물'):   # 표준의 Area: 로우데이터가 비어 있으면 빈칸
            for c in re.findall(r'<c r="(H\d+)"[^>]*><f>IF\(COUNT\([^<]*?INDEX\(rawdata', x):
                def raw(g):
                    if '=""' in g: return g
                    a = 'IFERROR(VALUE(TRIM(INDEX('; i = g.index(a); q = INDEX.search(g).group(0); return f'{g[:i]}IF(TRIM({q})="","",{g[i:]})'
                x = cell(x, c, raw); n += 1
        if k == '중금속':   # 표준의 농도·Intensity
            for c in [f'{q}{r}' for q in 'GI' for r in range(33, 39)]:
                def std(g):
                    m = re.fullmatch(r'(IF\(NOT\(ISNUMBER\(\$Y\$32\)\),"",IF\(\d&lt;=\$Y\$32,)(INDEX\(검정곡선!\$[CD]\$1:\$[CD]\$3000,\$Y\$31\+\d\))(,""\)\))', g)
                    return f'{m[1]}IF({m[2]}="","",{m[2]}){m[3]}' if m else g
                x0 = x; x = cell(x, c, std); n += x is not x0
        if x != y: b.put(sh, x)
    if log is not None: log.append(f'{name}: 빈칸이면 빈칸으로 {n}칸')
    return b.save()
