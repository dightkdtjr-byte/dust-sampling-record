# 사용: python3 fullcmp.py <dir> [-v]   → 엑셀(LibreOffice 재계산본)의 계산 칸과 화면 계산값을 항목별로 대조
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN
import html, openpyxl, json, warnings, glob, sys, re, zipfile
warnings.filterwarnings('ignore')
d = sys.argv[1]; verbose = '-v' in sys.argv
TOL = 1e-6
tot = bad = skipped = 0; groups = {}
def cmp(tag, grp, name, x, a, rnd=None):
    global tot, bad
    tot += 1; g = groups.setdefault(grp, [0, 0]); g[0] += 1
    try:
        xf = float(x); af = float(a)
        if rnd is not None:
            q = Decimal(1).scaleb(-rnd); af = float(Decimal(f'{af:.12g}').quantize(q, ROUND_HALF_UP)); xf = float(Decimal(f'{xf:.12g}').quantize(q, ROUND_HALF_UP))
        ok = abs(xf - af) <= abs(af) * TOL + 1e-9
    except Exception:
        ok = (x in (None, '', '-')) and (a in (None, '', '-'))
    if not ok: bad += 1; g[1] += 1
    if not ok or verbose: print(('  ' if ok else '✗ ') + f'{tag} [{grp}] {name}: 엑셀 {x} / 프로그램 {a}')
def fin(x, calc=2, show=1):
    # 공정시험기준 최종값: 계산 자리까지 구해 그 아래는 버리고(TRUNC) 표기 자리로 4사5입 = 엑셀 ROUND(TRUNC(x,calc),show)
    if x is None: return None
    d = Decimal(repr(float(f'{float(x):.15g}')))
    return float(d.quantize(Decimal(1).scaleb(-calc), rounding=ROUND_DOWN).quantize(Decimal(1).scaleb(-show), rounding=ROUND_HALF_UP))
def final_cell(tag, grp, name, cell, raw, shown=None):
    # 최종값 칸: 수식이 ROUND(TRUNC(…))이고, 값이 원래 값을 맺은 값과 같고, 화면에 적는 글자와도 같아야 한다
    sh, ref = cell
    f = wf[sh][ref].value
    cmp(tag, grp, f'{name} 수식이 ROUND(TRUNC', 1 if isinstance(f, str) and 'ROUND(TRUNC(' in f else 0, 1)
    cmp(tag, grp, f'{name} 최종값', wv[sh][ref].value, fin(raw))
    if shown is not None: cmp(tag, grp, f'{name} 화면 표시와 같은지', wv[sh][ref].value, shown)
class Blank(float):
    # 빈 칸: 셈에서는 0, ""와 비교하면 같다 (엑셀과 같게)
    def __eq__(self, o): return o == '' or float(self) == o
    def __ne__(self, o): return not self.__eq__(o)
    __hash__ = float.__hash__
def split_args(t):
    out, depth, cur, q = [], 0, '', False
    for ch in t:
        if ch == '"': q = not q
        if not q and ch == '(': depth += 1
        if not q and ch == ')': depth -= 1
        if not q and ch == ',' and depth == 0: out.append(cur); cur = ''
        else: cur += ch
    return out + [cur]
def calc_name(expr, cell, name):
    # 이름에 적힌 식을 다시 계산된 칸 값으로 셈한다. 쓰이는 것: 사칙·^, IF, IFERROR, PI, 비교, 다른 이름
    def ev(t):
        t = t.strip()
        m = re.match(r'(IF|IFERROR)\(', t)
        if m and t.endswith(')'):
            depth = 0
            for i, ch in enumerate(t):
                if ch == '(': depth += 1
                if ch == ')':
                    depth -= 1
                    if depth == 0: break
            if i == len(t) - 1:
                a = split_args(t[m.end():-1])
                if m.group(1) == 'IF': return ev(a[1]) if ev(a[0]) else ev(a[2])
                try: return ev(a[0])
                except Exception: return ev(a[1])
        env = {}
        def cellsub(mm):
            k = f'_c{len(env)}'; v = cell(mm.group(1) or mm.group(2), mm.group(3) + mm.group(4)); env[k] = Blank(0) if v is None else v; return k
        t = re.sub(r"(?:'([^']+)'|([^\s'!()+\-*/^,=<>]+))!\$?([A-Z]+)\$?(\d+)", cellsub, t)
        if re.search(r'\b(IF|IFERROR)\(', t): raise ValueError('식 가운데에 든 IF는 다루지 않는다: ' + expr)
        t = t.replace('PI()', '3.141592653589793').replace('^', '**').replace('<>', '!=')
        t = re.sub(r'(?<![<>!=])=(?!=)', '==', t)
        def namesub(mm):
            w = mm.group(0)
            if w in env or w in ('e',): return w
            k = f'_c{len(env)}'; v = name(w); env[k] = Blank(0) if v is None else v; return k
        t = re.sub(r'(?<![\w."])[A-Za-z_][A-Za-z_0-9]*(?![\w(."])', namesub, t)
        return eval(t, {'__builtins__': {}}, env)
    return ev(expr)
def names(path):
    x = zipfile.ZipFile(path).read('xl/workbook.xml').decode()
    return {m.group(1): m.group(2) for m in re.finditer(r'<definedName name="([^"]+)"(?: [^>]*)?>([^<]*)', x) if 'localSheetId' not in m.group(0)}
for f in sorted(glob.glob(d + '/lo/*.xlsx')):
    tag = f.split('/')[-1][:-5]
    wv = openpyxl.load_workbook(f, data_only=True); wf = openpyxl.load_workbook(f'{d}/{tag}.xlsm', keep_vba=True)
    D = json.load(open(f'{d}/{tag}.derived.json')); F = D['full']; old = F.get('methodRev') == '1e'; nm = names(f'{d}/{tag}.xlsm')
    flow = tag.startswith('flow')
    S = D['full'].get('shown', {})
    def nv(name):
        body = html.unescape(nm[name])
        if re.fullmatch(r"'?[^'!]+'?!\$?[A-Z]+\$?\d+", body):
            ref = body.replace('$', ''); sh, c = ref.split('!'); return wv[sh.strip("'")][c].value
        return calc_name(body, lambda sh, c: wv[sh][c].value, nv)   # 이름이 식인 경우(계산식의 맺지 않은 원래 값)
    def find(sheet, pat):
        for row in wf[sheet].iter_rows():
            for c in row:
                if isinstance(c.value, str) and re.search(pat, c.value): return c
        return None
    # 보이는 칸의 오류값
    for s in wv:
        rs = wf[s.title]
        if rs.sheet_state != 'visible': continue
        for row in s.iter_rows():
            for c in row:
                if isinstance(c.value, str) and re.fullmatch(r'#(DIV/0!|VALUE!|REF!|NAME\?|N/A|NUM!|NULL!)|Err:\d+', c.value) and not rs.row_dimensions[c.row].hidden:
                    cmp(tag, '오류칸', f'{s.title}!{c.coordinate}', c.value, None)
    # 측정점이 6개 이상이면 노즐산정의 지점 표(17~21행)에 줄이 끼워져 20행 아래가 그만큼 밀린다 → 양식 기준 주소로 읽게 맞춘다
    npt = len(json.load(open(f'{d}/{tag}.input.json'))['data']['points']); nshift = max(0, min(20, npt) - 5)
    class Shifted:
        def __init__(self, ws): self.ws = ws
        def __getitem__(self, ref):
            col, row = re.match(r'([A-Z]+)(\d+)$', ref).groups(); row = int(row)
            return self.ws[f'{col}{row + nshift if row > 20 else row}']
    nz = Shifted(wv['노즐산정']); g = D['gas']; P = F['pre']
    # ── 가스 조성·분자량·밀도
    for name, cell, a in [('O2 평균', 'D26', g['o2']), ('CO2 평균', 'D27', g['co2']), ('CO vol%', 'D28', g['co'] / 10000), ('N2', 'D29', g['n2']), ('건조가스 분자량', 'H8', g['Md']),
                          ('습가스 분자량', 'I8', g['Ms']), ('밀도 r0', 'H26', g['r0']), ('사전 수분량', 'C15', g['Xw'])]:
        cmp(tag, '가스·수분', name, nz[cell].value, a)
    # ── 예비조사(측정점) 평균과 유속
    npt = len(json.load(open(f'{d}/{tag}.input.json'))['data']['points'])
    if npt <= 20:
        for name, cell, a in [('평균 온도', 'G15', P['avgTs']), ('평균 전압', 'H15', P['avgTp']), ('평균 정압', 'I15', P['avgSp']), ('평균 동압', 'J15', P['avgDp'])]:
            cmp(tag, '예비조사', name, nz[cell].value, a)
    cmp(tag, '예비조사', '밀도 r', nz['K15'].value, P['density']); cmp(tag, '예비조사', '밀도 r(위 칸)', nz['K8'].value, P['density'])
    cmp(tag, '예비조사', '유속', nz['G39'].value, P['velocity'])
    # ── 노즐 표
    if not flow:
        plan = nz['A39'].value; r = 39; byNum = {n['num']: n for n in F['nozzles']}
        while nz[f'B{r}'].value not in (None, ''):
            n = byNum.get(float(nz[f'B{r}'].value))
            if n:
                cmp(tag, '노즐표', f'{r}행 직경', nz[f'C{r}'].value, n['d']); cmp(tag, '노즐표', f'{r}행 K', nz[f'D{r}'].value, n['k']); cmp(tag, '노즐표', f'{r}행 ΔH', nz[f'F{r}'].value, n['dH'])
                cmp(tag, '노즐표', f'{r}행 채취량 L', nz[f'H{r}'].value, n['qm'] * plan); cmp(tag, '노즐표', f'{r}행 채취량 SL', nz[f'I{r}'].value, n['qsl'] * plan)
                cmp(tag, '노즐표', f'{r}행 채취량 Sm3', nz[f'J{r}'].value, n['qsl'] * plan / 1000)
            else: cmp(tag, '노즐표', f'{r}행 노즐번호 {nz[f"B{r}"].value}', 'x', None)
            r += 1
    if not flow:
        for r in range(51, 59):
            n = byNum.get(float(nz[f'N{r}'].value)) if isinstance(nz[f'N{r}'].value, (int, float)) else None
            if n: cmp(tag, '노즐 순위표', f'{r}행 예상시간(분)', nz[f'Q{r}'].value, n['time'])
        used = byNum.get(float(nz['K39'].value)) if isinstance(nz['K39'].value, (int, float)) else None
        if used: cmp(tag, '노즐 순위표', '사용 노즐 유량(SL/min)', nz['O46'].value, used['qsl'])
        if not old: cmp(tag, '노즐 순위표', '식 3 계산 노즐 직경(mm)', nz['H34'].value, F['nozzleEq3'])
    # ── 측정위치
    ps = [s for s in wv.sheetnames if '시료측정위치' in s][0]; pv = wv[ps]; dref = nm['D'].replace('$', '').split('!')[1]; dr = int(re.sub(r'\D', '', dref))
    pts = D['points']
    cmp(tag, '측정위치', '내경(깊이)', pv[f'C{dr}'].value, D['diameter']); cmp(tag, '측정위치', '단면적', pv[f'E{dr}'].value, D['area'])
    if pts:
        horiz = json.load(open(f'{d}/{tag}.input.json'))['data']['stackOrientation'] == 'horizontal'
        cmp(tag, '측정위치', '측정점 수', pv[f'F{dr}'].value, (pts['reduced'] or pts['total']) if pts['rect'] else (1 if pts['isCenterOnly'] else pts['perRadius'] * (4 if horiz else 1)))
        for i, w in enumerate(pts['wall']):
            cmp(tag, '측정위치', f'{i+1}번 벽에서 거리', pv[f'C{dr+3+i}'].value, w, 2)
        for i, w in enumerate(pts['near']):
            cmp(tag, '측정위치', f'{i+1}번 삽입 길이', pv[f'D{dr+3+i}'].value, w, 2)
        # 원형은 반대편 측정공에서의 삽입 길이, 사각은 측정공이 모서리에서 떨어진 거리
        for i, w in enumerate(pts['far']):
            cmp(tag, '측정위치', f"{i+1}번 {'측정공 위치' if pts['rect'] else '반대편'}", (lambda v: float(v.split(':')[1]) if isinstance(v, str) and ':' in v else v)(pv[f'E{dr+3+i}'].value), w, 2)
    # ── 수분량
    mv = wv['수분량']; M = F['moisture']
    if M['method'] == 'auto': cmp(tag, '수분량', '자동측정 평균', mv['B15'].value, M['pre'])
    else:
        cmp(tag, '수분량', '사전 흡습 수분(g)', mv['E24'].value, M['preWater']); cmp(tag, '수분량', '사전 수분량(무게법)', mv['H28'].value, M['pre'])
    if not flow:
        tc = find('수분량', r'^=SUM\(E33:'); tr = tc.row
        cmp(tag, '수분량', '사후 흡습 수분(g)', mv[f'E{tr}'].value, M['water']); cmp(tag, '수분량', '사후 수분량(원래 값, 계산식 O75)', wv['계산식']['O75'].value, M['post'])
        cmp(tag, '수분량', '가스채취량(보정, L)', mv[f'C{tr+6}'].value, M['postDeltaVmL'] * 0.991)
    # ── 기록지
    R = F['result']
    if not flow:
        rv = wv['기록지']; ac = find('기록지', r'^=MAX\(B17:B'); ar = ac.row; A = F['meterAvg']; Pa = rv['J7' if old else 'J8'].value
        for name, col, a in [('채취시간', 'B', A['minutes']), ('진공게이지압 평균', 'C', A['vacuum']), ('배출가스 온도 평균', 'D', A['ts']), ('동압 평균', 'E', A['dp']), ('오리피스압 평균', 'F', A['orifice']),
                             ('가스미터 채취량(m3)', 'G', A['volumeM3']), ('가스미터 온도 평균', 'H', A['tm']), ('임핀저 출구온도 평균', 'K', A['impingerTemp'])]:
            cmp(tag, '기록지 평균', name, rv[f'{col}{ar if old or col in "BG" else ar + 1}'].value, a)  # 합계 줄(시간·채취량) / 평균 줄
        cmp(tag, '기록지 평균', '본 측정 정압(절대)', Pa + rv['J12' if old else 'M10'].value, A['spAbs']); cmp(tag, '기록지 평균', '표준 채취량(Sm3)', rv[f'G{ar+4}'].value, A['vmStdM3'])
        final_cell(tag, '최종값', '등속흡입계수(기록지 C13)', ('기록지', 'C13'), R['isokineticRaw'], S['isokinetic'])
        final_cell(tag, '최종값', '수분량(기록지 J9)', ('기록지', 'J9'), R['xwReport'], S['moisturePost'])
        final_cell(tag, '최종값', '산소(기록지)', ('기록지', 'C11' if old else 'C12'), R['o2'])
        rows = D['rows']
        for i in range(1, ar - 17):
            x = 17 + i
            if i >= len(rows): break
            cmp(tag, '기록지 줄별', f'{x}행 오리피스압', rv[f'F{x}'].value, F['rowOrifice'][i])
            cmp(tag, '기록지 줄별', f'{x}행 유속', rv[f'M{x}'].value, rows[i]['velocity']); cmp(tag, '기록지 줄별', f'{x}행 수분량(mL)', rv[f'O{x}'].value, rows[i]['moisture'])
            if rows[i]['isokinetic'] is None: cmp(tag, '기록지 줄별', f'{x}행 등속흡입계수(빈칸)', rv[f'L{x}'].value, None)
            else: final_cell(tag, '기록지 줄별', f'{x}행 등속흡입계수', ('기록지', f'L{x}'), rows[i]['isokinetic'], S['rows'][i])
    # ── 계산식
    cmp(tag, '결과', '수분량 Xw', nv('Xw'), R['xwReport']); cmp(tag, '결과', '배출가스 밀도', nv('rr'), R['density']); cmp(tag, '결과', '유속', nv('Ve'), R['velocity'])
    # 이름(Qa·Q·I·Ca·DC·Xw)은 맺지 않은 원래 값을 가리켜야 한다 (다음 계산에 쓰는 값)
    cmp(tag, '결과', '건조 유량 Qa(원래 값)', nv('Qa'), R['qa'])
    of = R['o2Factor']; qv = (R['qa'] / of) if (R['qa'] is not None and of) else None
    cmp(tag, '결과', '표준산소 환산 유량 Q(원래 값)', nv('Q'), qv)
    final_cell(tag, '최종값', '건조 유량 Qa(계산식 T75)', ('계산식', 'T75'), R['qa'], S['flowDry'])
    final_cell(tag, '최종값', '표준산소 환산 유량 Q(계산식)', ('계산식', 'M84' if flow else 'M85'), qv)
    rp = wv['결과보고서']
    final_cell(tag, '최종값', '결과보고서 산소', ('결과보고서', 'C10'), R['o2'])
    final_cell(tag, '최종값', '결과보고서 수분량', ('결과보고서', 'C11'), R['xwReport'], S['moisturePre'] if flow else S['moisturePost'])
    final_cell(tag, '최종값', '결과보고서 유량', ('결과보고서', 'G13'), qv)
    if not flow:
        cmp(tag, '결과', '등속흡입계수(원래 값)', nv('I'), R['isokineticRaw'])
        final_cell(tag, '최종값', '등속흡입계수(계산식 T58)', ('계산식', 'T58'), R['isokineticRaw'], S['isokinetic'])
        final_cell(tag, '최종값', '수분량(계산식 P10)', ('계산식', 'P10'), R['xwReport'], S['moisturePost'])
        final_cell(tag, '최종값', '결과보고서 등속흡입계수', ('결과보고서', 'G11'), R['isokineticRaw'], S['isokinetic'])
        # 수분량 시트의 결과 칸(계산식 O75가 옮겨 적는 칸): 최종값, O75는 숨긴 열의 원래 값
        # 수분량 결과 칸은 그 자리에서 맺고, 계산식 O75는 같은 식을 맺지 않고 계산한다 (숨긴 칸 없음)
        o75 = wf['계산식']['O75'].value; mc = find('수분량', r'^=IFERROR\(ROUND\(TRUNC\('); mrow = mc.row if mc is not None and mc.column_letter == 'H' else None
        cmp(tag, '최종값', '계산식 O75가 수분량을 칸들로 직접 계산하는지', 1 if mrow and isinstance(o75, str) and '수분량!$C$' in o75 and 'ROUND' not in o75 else 0, 1)
        if mrow:
            final_cell(tag, '최종값', f'수분량 시트 H{mrow}', ('수분량', f'H{mrow}'), R['xwReport'], S['moisturePost'])
            cmp(tag, '결과', '수분량(원래 값)', wv['계산식']['O75'].value, R['xwReport'])
            cmp(tag, '최종값', '수분량 J열·기록지 Z열에 식이 없음', sum(1 for c in list(wf['수분량']['J']) + list(wf['기록지']['Z']) if isinstance(c.value, str) and c.value.startswith('=')), 0)
        if tag.startswith('dust') or tag.startswith('metal'):
            cmp(tag, '결과', '먼지농도 Ca(원래 값)', nv('Ca'), R['ca']); cmp(tag, '결과', '표준산소 환산 농도(원래 값)', nv('DC'), R['dc'])
            final_cell(tag, '최종값', '먼지농도(계산식 P97)', ('계산식', 'P97'), R['ca'], S['ca'])
            final_cell(tag, '최종값', '표준산소 환산 농도(계산식 M107)', ('계산식', 'M107'), R['dc'], S['dc'] if S['dc'] != '-' else None)
        if tag.startswith('dust'):
            final_cell(tag, '최종값', '결과보고서 먼지농도', ('결과보고서', 'C12'), R['ca'], S['ca'])
            final_cell(tag, '최종값', '결과보고서 표준산소 환산 농도', ('결과보고서', 'G12'), R['dc'])
    cmp(tag, '최종값', '계산식 X열에 식이 없음(보이는 칸만으로 계산)', sum(1 for c in wf['계산식']['X'] if c.value is not None), 0)
print('\n묶음별:'); [print(f'  {k}: {v[0]}항목 중 불일치 {v[1]}') for k, v in groups.items()]
print(f'전체 {tot}항목, 불일치 {bad}')
