# 통합시료채취기록부: 넣은 값에서 따로 계산한 값과, 추출한 엑셀을 다시 계산한 값을 줄마다 대조한다.
#  - 채취유량 K = (가스미터 종료값 − 시작값) × Yd  (입자 샘플러·가스 샘플러만 Yd, 음압상자·그 밖은 그대로). 숫자가 아니라 수식이어야 한다
#    최종값: 입자 샘플러 줄은 둘째 자리까지 구해 버리고(TRUNC) 첫째 자리로 4사5입(가스미터 0.1 L까지 읽음),
#    그 밖의 줄은 셋째 자리까지 구해 버리고 둘째 자리로(0.01 L까지 읽음). 표준 채취량은 맺지 않은 원래 양으로 계산해 같은 방식으로 맺는다
#  - 게이지압 N = 압력(mmH2O) ÷ 13.6,  표준 채취량 V = K × 273/(273+온도) × (채취한 날의 대기압 + 게이지압)/760  (온도를 안 적은 줄은 빈칸)
#  - 분석기한 T = 채취일에서 시험검사기간(평일 수)만큼 뒤. 기간이 글자(현장측정)면 그 글자, 비면 빈칸
#  - 일차별 시트: 그날 채취한 줄만 보이고, 시험검사기간·분석기한이 입력 시트와 같으며, 가장 이른/늦은 기한이 맞아야 한다
#  - 모든 시트에 오류 칸(#VALUE! 등)이 없어야 한다
import sys, json, warnings, datetime
warnings.filterwarnings('ignore')
import openpyxl
d = sys.argv[1]
src = json.load(open(f'{d}/samplinglog.input.json')); log, kinds = src['log'], src['kinds']
wv = openpyxl.load_workbook(f'{d}/lo-log/samplinglog.xlsx', data_only=True); ws = wv['시료채취 작성']
wf = openpyxl.load_workbook(f'{d}/samplinglog.xlsx'); wsf = wf['시료채취 작성']
n = bad = 0
blank = lambda x: x is None or x == ''
def cmp(name, x, a, tol=1e-6):
    global n, bad
    n += 1
    ok = isinstance(x, (int, float)) and abs(x - a) <= tol * max(1, abs(a))
    if not ok: bad += 1; print(f'  불일치 {name}: 엑셀 {x!r} / 계산 {a!r}')
def same(name, x, a):
    global n, bad
    n += 1
    if blank(x) and blank(a): return
    if x != a: bad += 1; print(f'  불일치 {name}: 엑셀 {x!r} / 계산 {a!r}')
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP
def fin(x, calc=3, show=2):
    # 공정시험기준 최종값 맺음: 계산 자리수까지 구하고 그 아래는 버린 뒤 표시 자리수로 4사5입 (엑셀 ROUND(TRUNC(x,calc),show))
    d = Decimal(repr(float(f'{x:.15g}')))
    return float(d.quantize(Decimal(1).scaleb(-calc), rounding=ROUND_DOWN).quantize(Decimal(1).scaleb(-show), rounding=ROUND_HALF_UP))
def workday(start, days):
    cur = start
    while days > 0:
        cur += datetime.timedelta(days=1)
        if cur.weekday() < 5: days -= 1
    return cur
for i, day in enumerate(log['days']): cmp(f'{i+1}일차 대기압', ws[f'I{6+i}'].value, float(day['pressure']))
due = {}  # 줄 → (채취일, 시험검사기간, 분석기한)
for row, kind in kinds.items():
    r = int(row); rd = log['rows'][row]
    date = datetime.datetime.strptime(log['days'][rd['dayIndex']]['date'], '%Y-%m-%d')
    period = ws[f'S{r}'].value
    want = workday(date, int(period)) if isinstance(period, (int, float)) else period
    if r not in (14, 15, 16): same(f'{r}행 분석기한', ws[f'T{r}'].value, want)
    due[r] = (date, period, want)
    if kind == 'thc': continue
    yd = float(log['particleSamplerYd']) if kind == 'particle' else float(log['gasSamplerYd']) if kind.startswith('gas') else 1
    k = (float(rd['meterEnd']) - float(rd['meterStart'])) * yd
    dg = (2, 1) if kind == 'particle' else (3, 2)
    cmp(f'{r}행 채취유량', ws[f'K{r}'].value, fin(k, *dg), 1e-12)
    same(f'{r}행 채취유량이 수식인지', str(wsf[f'K{r}'].value).startswith('='), True)
    # 가스 샘플러를 쓰지 않는 줄(먼지·금속·수은·VOCs 등)의 온도·압력 칸은 양식에서 회색 → 적지 않으므로 표준 채취량도 빈칸
    if not kind.startswith('gas'):
        for col, label in (('L', '온도'), ('M', '압력'), ('N', '게이지압'), ('V', '표준 채취량')):
            same(f'{r}행 {label}(회색 칸 → 빈칸)', ws[f'{col}{r}'].value, '')
        continue
    if r >= 14:
        gauge = float(rd['pressureH2O']) / 13.6 if rd['pressureH2O'] else 0
        pa = float(log['days'][rd['dayIndex']]['pressure'])  # 그 줄을 채취한 날의 대기압
        nval = ws[f'N{r}'].value
        if rd['pressureH2O']: cmp(f'{r}행 게이지압', nval, gauge)
        if rd['temp'] == '': same(f'{r}행 표준 채취량(온도 없음 → 빈칸)', ws[f'V{r}'].value, '')
        else: cmp(f'{r}행 표준 채취량', ws[f'V{r}'].value, fin(k * 273 / (273 + float(rd['temp'])) * (pa + gauge) / 760, *dg), 1e-12)
# 비소(입자상 32행·가스상 33행)는 한 물질: 의뢰 칸은 병합해 O 하나, 의뢰 개수에 1로 잡히고, 채취유량이 같다
if '32' in kinds and '33' in kinds:
    same('비소 가스상 의뢰 칸(병합이라 빈칸)', ws['C33'].value, '')
    cmp('비소 입자상·가스상 채취유량이 같은지', ws['K33'].value, ws['K32'].value, 1e-9)
    same('비소 가스상 sampler No.', blank(ws['E33'].value), blank(ws['E32'].value))
# 의뢰 개수: 줄 수가 아니라 화면이 세는 종 수와 같아야 한다 (알데히드는 고른 종 수만큼, 3회차·암모니아 2줄은 한 번만, 비소 입자·가스상은 1)
same('의뢰 개수(C63) = 화면의 의뢰 종 수', ws['C63'].value, src['stats']['requestedCount'])
same('의뢰 개수가 수식인지', str(wsf['C63'].value).startswith('='), True)
# 일차별 시트
for sheet in wv.worksheets[1:]:
    day = sheet['J7'].value; dues = []
    for r in range(12, 58):
        m = r + 1
        if m in due and due[m][0] == day:
            same(f'{sheet.title} {r}행 시험검사기간', sheet[f'M{r}'].value, due[m][1])
            same(f'{sheet.title} {r}행 분석기한', sheet[f'N{r}'].value, due[m][2])
            if isinstance(due[m][2], datetime.datetime): dues.append(due[m][2])
            same(f'{sheet.title} {r}행 시료번호', blank(sheet[f'B{r}'].value), False)
        else:
            same(f'{sheet.title} {r}행(그날 채취 아님) 분석기한', sheet[f'N{r}'].value, '')
    if dues:
        same(f'{sheet.title} 가장 이른 기한', sheet['N58'].value, min(dues)); same(f'{sheet.title} 가장 늦은 기한', sheet['N59'].value, max(dues))
errs = [f'{s.title}!{c.coordinate}={c.value}' for s in wv.worksheets for rw in s.iter_rows() for c in rw if isinstance(c.value, str) and c.value[:1] == '#' and c.value[1:4] in ('VAL', 'DIV', 'REF', 'NAM', 'N/A', 'NUM', 'NUL')]
n += 1
if errs: bad += 1; print('  오류 칸:', errs[:10])
# 프로그램이 파일에 미리 적어 둔 계산값(엑셀이 다시 계산하기 전에 보이는 값)이 다시 계산한 값과 같아야 한다.
# 계산하지 못해 비워 둔 칸이 없어야 하고, 엑셀에 없는 에러값(#ERROR! 등)이 적혀 있으면 엑셀이 파일을 "복구"한다
import re, zipfile
wc = openpyxl.load_workbook(f'{d}/samplinglog.xlsx', data_only=True)
norm = lambda x: None if blank(x) else x
pre = miss = 0
for sf, sc, sl in zip(wf.worksheets, wc.worksheets, wv.worksheets):
    for rw in sf.iter_rows():
        for c in rw:
            if not (isinstance(c.value, str) and c.value.startswith('=')): continue
            a, b = norm(sc[c.coordinate].value), norm(sl[c.coordinate].value)
            pre += 1; n += 1
            if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool): ok = abs(a - b) <= 1e-9 * max(1, abs(b))
            else: ok = a == b
            if not ok:
                bad += 1; miss += 1
                if miss <= 12: print(f'  미리 적은 값 불일치 {sf.title}!{c.coordinate}: 프로그램 {a!r} / 다시 계산 {b!r}')
z = zipfile.ZipFile(f'{d}/samplinglog.xlsx')
okerr = {'#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'}
for name in sorted(x for x in z.namelist() if re.match(r'xl/worksheets/sheet\d+\.xml$', x)):
    x = z.read(name).decode('utf8')
    for m in re.finditer(r'<c\b([^>]*?)(?:/>|>(.*?)</c>)', x, re.S):
        at, body = m.group(1), m.group(2) or ''
        ref = re.search(r'\br="([A-Z]+\d+)"', at).group(1)
        v = re.search(r'<v>(.*?)</v>', body, re.S)
        n += 1
        if re.search(r'\bt="e"', at) and (not v or v.group(1) not in okerr): bad += 1; print(f'  엑셀에 없는 에러값 {name}!{ref}: {v.group(1) if v else None!r}')
        elif '<f' in body and not v: bad += 1; print(f'  계산값이 비어 있는 수식 칸 {name}!{ref}')
print(f'  (미리 적은 계산값 {pre}칸 대조)')
print(f'통합시료채취기록부: {n}항목 중 불일치 {bad}')
sys.exit(1 if bad else 0)
