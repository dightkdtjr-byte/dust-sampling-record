# 허가배출기준 칸은 한 칸: 기준 글 「0.15(12)」에 표준산소가 이미 들어 있는데 그 옆 칸에 (12) 를 한 번 더 적던 양식을 한 칸으로 합침
#   규칙: 한 칸으로 되면 한 칸(합친 칸에 「0.15(12)」 그대로). 두 칸이 꼭 필요한 곳만 왼쪽 = 기준, 오른쪽 = 표준산소농도 (그런 양식은 지금 없음)
#   두 칸이던 곳 (19종 모두 살핌. 나머지는 원래 한 칸)
#     중금속 물질 시트 7장  J17(기준 글) + K17(괄호 안 숫자 식)  → J17:K17 합침.  표준산소 숫자는 인쇄 안 되는 AE32 로 (AD32 = 설명)
#     중금속 첫 장 요약표    G12:G18(기준 글) + H12:H18(물질 시트 k17) → 줄마다 G:H 합침, H 의 식은 지움 (머리글 G11:H11 은 원래 합쳐져 있음)
#     비소 「시험기록부(As)」 J18(기준 글) + K18(괄호 안 숫자 식) → J18:K18 합침.  표준산소 숫자는 Y27 로 (X27 = 설명)
#   K17·K18 을 읽던 식(결과 판정·보정값·계산과정의 표준산소 줄)은 모두 새 칸을 읽게 바꿈 → 계산 결과는 그대로.
#   비소의 「표준산소 칸에 "-"·"X" = 보정 안 함」은 식에 그대로 남아 있음(새 칸 Y27 에 손으로 적으면 같은 동작). 보통은 기준을 괄호 없이 적으면 보정 안 함
#   테두리: 합친 칸은 왼쪽 칸의 왼쪽 선·오른쪽 칸의 오른쪽 선을 그대로 써서 모양이 같음 (칸 모양 번호는 건드리지 않음 → 프로그램의 요약표 줄 서식 옮기기와 맞음)
# 두 번 돌려도 같음. 예상한 식이 아니면 멈춤(assert)
import re
from xmlbook import Book, esc, unesc, num, col

METALS = ['구리화합물', '납화합물', '아연화합물', '크로뮴화합물', '니켈화합물', '카드뮴화합물', '베릴륨화합물']
O2 = {'중금속': ('J17', 'K17', 'AD32', 'AE32'), '비소화합물': ('J18', 'K18', 'X27', 'Y27')}   # 양식: (기준 칸, 없앤 표준산소 칸, 설명 칸, 새 표준산소 칸)
LABEL = '표준산소농도 (허가배출기준 괄호 안 숫자. 없으면 빈칸 = 산소 보정 안 함. 인쇄 안 됨)'
SUMMARY = ('시험기록부-금속화합물', range(12, 19))


def helper(name):
    """양식 이름 → (시트 이름들, 새 표준산소 칸). 시험·점검 코드가 K17/K18 대신 쓰는 자리"""
    if '중금속' in name: return METALS, O2['중금속'][3]
    if '비소' in name: return ['시험기록부(As)'], O2['비소화합물'][3]
    return [], None


def o2_ref(ws, old):
    """openpyxl 시트에서 표준산소 숫자를 적는(읽는) 칸: 한 칸으로 합친 양식이면 새 칸(AE32·Y27), 아니면 예전 칸 old(K17·K18) 그대로"""
    new = {'K17': O2['중금속'][3], 'K18': O2['비소화합물'][3]}[old]
    return new if any(str(m) == f'J{old[1:]}:{old}' for m in ws.merged_cells.ranges) else old


def _cell(x, a): return re.search(rf'<c r="{a}"([^>]*?)(/>|>(.*?)</c>)', x, re.S)


def _formula(m): f = m and re.search(r'<f[^>]*>([^<]*)</f>', m.group(3) or ''); return unesc(f.group(1)) if f else None


def _put(x, a, body, attrs=None):   # 칸 a 를 넣거나 바꿈 (줄 안에서 열 순서대로). body: '' = 빈 칸(모양만), 그 밖엔 '><f>..</f></c>' / ' t="inlineStr"><is>..</is></c>'
    c, r = re.match(r'([A-Z]+)(\d+)', a).groups(); m = _cell(x, a)
    if m:
        at = re.sub(r'\s+t="\w+"', '', m.group(1)) if attrs is None else attrs
        return x[:m.start()] + (f'<c r="{a}"{at}/>' if body == '' else f'<c r="{a}"{at}{body}') + x[m.end():]
    row = re.search(rf'<row r="{r}"([^>]*?)(/>|>(.*?)</row>)', x, re.S); new = f'<c r="{a}"{attrs or ""}{body}'
    if not row:   # 줄이 없으면 줄 순서대로 새로
        nxt = next((q for q in re.finditer(r'<row r="(\d+)"', x) if int(q.group(1)) > int(r)), None); i = nxt.start() if nxt else x.index('</sheetData>')
        return x[:i] + f'<row r="{r}">{new}</row>' + x[i:]
    if row.group(2) == '/>': return x[:row.start()] + f'<row r="{r}"{row.group(1)}>{new}</row>' + x[row.end():]
    inner = row.group(3); at = len(inner)
    for q in re.finditer(r'<c r="([A-Z]+)\d+"', inner):
        if num(q.group(1)) > num(c): at = q.start(); break
    s = row.start(3); return x[:s + at] + new + x[s + at:]


def _merge(x, ref):
    mc = re.search(r'<mergeCells\b[^>]*>(.*?)</mergeCells>', x, re.S); assert mc, ref; refs = re.findall(r'ref="([^"]+)"', mc.group(1))
    if ref in refs: return x
    a, b = ref.split(':'); r = int(re.sub(r'\D', '', a)); c1, c2 = num(re.sub(r'\d', '', a)), num(re.sub(r'\d', '', b))
    for q in refs:
        g = re.match(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', q); assert not (int(g.group(2)) <= r <= int(g.group(4)) and num(g.group(1)) <= c2 and num(g.group(3)) >= c1), (ref, q)
    refs.append(ref); return x[:mc.start()] + f'<mergeCells count="{len(refs)}">' + ''.join(f'<mergeCell ref="{q}"/>' for q in refs) + '</mergeCells>' + x[mc.end():]


def _reref(x, old, new, sheet=None):
    """식(<f>, 조건부 서식·유효성 <formula..>) 안에서 old 칸 참조를 new 로. sheet 가 있으면 그 시트를 가리키는 참조만, 없으면 시트 이름이 안 붙은 참조만. 바꾼 개수도"""
    c, r = re.match(r'([A-Z]+)(\d+)', old).groups(); n = 0
    pat = re.compile((rf"(?<='{re.escape(sheet)}'!)" if sheet else r"(?<![A-Za-z0-9_$!.'])") + rf'\$?{c}\$?{r}(?![0-9A-Za-z_(])')
    def one(m):
        nonlocal n; f = unesc(m.group(2)); out = []
        for i, part in enumerate(f.split('"')):   # 따옴표 안 글자는 그대로
            if i % 2 == 0: part, k = pat.subn(new, part); n += k
            out.append(part)
        return m.group(1) + esc('"'.join(out)) + m.group(3)
    return re.sub(r'(<f\b[^>]*>|<formula\d?>)([^<]*)(</f>|</formula\d?>)', one, x), n


def _dollar(a): c, r = re.match(r'([A-Z]+)(\d+)', a).groups(); return f'${c}${r}'


def _one(b, sh, P, K, LAB, H, log, did):
    """시트 sh: 기준 칸 P 와 옆 칸 K 를 합치고, K 의 식(P 괄호 안 숫자)은 H 로 옮김. 이 시트 안에서 K 를 읽던 식은 H 로"""
    x = b.get(sh); k = _cell(x, K); assert k, (sh, K); f = _formula(k); h = _formula(_cell(x, H))
    if f is None:   # 이미 고침: 합쳐져 있고 새 칸에 식이 있어야 함
        assert h and f'{P}:{K}' in x and 'FIND("("' in h, (sh, 'K 가 비었는데 새 칸이 없음'); return False
    assert h is None and not _cell(x, LAB), (sh, H, '새 칸 자리가 비어 있지 않음')
    assert f.startswith('IFERROR(VALUE(MID(') and f'{P}&""' in f and 'FIND("("' in f and K not in f, (sh, K, f[:80])   # 기준 글의 괄호 안 숫자를 꺼내는 식이어야 옮김
    x = _put(x, K, ''); x, n = _reref(x, K, _dollar(H)); assert n >= 2, (sh, n)
    x = _put(x, LAB, f' t="inlineStr"><is><t xml:space="preserve">{esc(LABEL)}</t></is></c>', ''); x = _put(x, H, f'><f>{esc(f)}</f></c>', '')
    x = _merge(x, f'{P}:{K}'); assert not re.search(rf'<f\b[^>]*>[^<]*(?<![A-Za-z0-9_$!\'])\$?{K[0]}\$?{K[1:]}(?!\d)', x), (sh, K, '남은 참조')
    b.put(sh, x); did.append(f'{sh}!{P}:{K}'); return True


def fix(name, data, log=None):
    key = next((k for k in O2 if k in name), None)
    if not key: return data
    b = Book(data); P, K, LAB, H = O2[key]; did = []; sheets, _ = helper(name); names = [nm for nm, _ in b.order]; assert all(s in names for s in sheets), (name, names)
    for sh in sheets:
        if not _one(b, sh, P, K, LAB, H, log, did): continue
        for other in names:   # 다른 시트가 이 시트의 K 를 읽던 식 (계산과정의 표준산소 줄)
            if other == sh: continue
            x, n = _reref(b.get(other), K, _dollar(H), sh)
            if n: b.put(other, x)
    if '중금속' in name:   # 요약표: 기준 글만 (G), 옆 칸(H)의 표준산소 식은 지우고 합침
        sh, rows = SUMMARY; x = b.get(sh)
        for r in rows:
            g, h = _formula(_cell(x, f'G{r}')), _formula(_cell(x, f'H{r}'))
            if h is None: assert f'G{r}:H{r}' in x, (sh, r); continue
            assert g and 'INDIRECT' in g and g.rstrip(')"').endswith('!J17') or 'J17"' in g, (r, g); assert 'k17' in h.lower() and 'INDIRECT' in h, (r, h)
            x = _put(x, f'H{r}', ''); x = _merge(x, f'G{r}:H{r}'); did.append(f'{sh}!G{r}:H{r}')
        assert 'k17' not in ''.join(re.findall(r'<f\b[^>]*>([^<]*)</f>', x)).lower(); b.put(sh, x)
    for nm in names:   # 남은 참조가 없어야 함 (다른 시트에서 시트 이름을 붙여 읽는 것까지)
        for f in re.findall(r'<f\b[^>]*>([^<]*)</f>', b.get(nm)):
            for sh in sheets: assert f"'{sh}'!{K}" not in unesc(f) and f"'{sh}'!${K[0]}${K[1:]}" not in unesc(f), (nm, sh, f[:80])
    if not did: return data
    if log is not None: log.append(f'{name}: 허가배출기준 한 칸으로 ({len(did)}곳) — 표준산소 숫자는 {H} (인쇄 안 됨)')
    return b.save()
