# 검증 방식 22: 측정값 유효숫자 표시 시험 (v2.3.2 규칙)
#  규칙 (form_fixes.value_sig_figs):
#   - 유효숫자 N개('기준' N열)로 맺은 소수 자릿수 M = MAX(0, N-1-INT(LOG10(|N개로 맺은 값|))), 결과 경로 칸은 MAX(M, 계산 자릿수 E)
#   - 일반 서식 칸: 값의 소수가 M자리보다 길 때만 M자리로 (짧으면 그대로, 0을 덧붙이지 않음)
#   - 고정 소수 칸(k자리): k자리보다 줄이지 않음. 값에 k자리보다 긴 소수가 있으면 MIN(M, 값의 소수 자리)까지
#   - 정수·0은 그대로
#  (가) 조건부 서식 규칙을 파이썬으로 그대로 따라 한 결과 ↔ 위 규칙을 Decimal로 계산한 결과 (무작위 값·N·k·E)
#  (나) 모든 기록부의 서식이 붙은 칸에 긴 값·짧은 값을 넣고 LibreOffice PDF에 찍힌 글자가 규칙대로인지
#  (다) 칸마다 물질의 N: SOx·NOx·CO, 암모니아, 중금속 계산과정 열이 자기 물질 '기준' 줄을 가리키는지
#   python3 -I tools/labform/value_sig_test.py <기록부 폴더> <작업 폴더>
import sys, os, re, math, random, subprocess, warnings, shutil, glob
from decimal import Decimal, ROUND_HALF_UP
warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
import openpyxl
from openpyxl.utils import range_boundaries, get_column_letter as CL
from tplkit import Book
import form_fixes as FF

golden, work = sys.argv[1], sys.argv[2]
random.seed(22)


def xround(x, n):          # 엑셀 ROUND (0에서 먼 쪽으로)
    q = Decimal(1).scaleb(-n)
    d = Decimal(repr(x))
    return float(d.quantize(q, rounding=ROUND_HALF_UP)) if n >= 0 else float((d / q).quantize(Decimal(1), rounding=ROUND_HALF_UP) * q)


def sig_dec(x, S):        # 조건부 서식 수식 그대로
    lg = lambda v: math.floor(math.log10(abs(v)) + 1e-9)
    return max(0, S - 1 - lg(xround(x, S - 1 - lg(x))))


def cf_pick(v, S, k, E):  # 조건부 서식 규칙 줄을 그대로 따라 함: 맞는 소수 자릿수(없으면 None = 칸 자체 서식)
    if not (isinstance(v, (int, float)) and v != 0 and v != int(v) and S and S >= 1):
        return None
    M = sig_dec(v, S) if E is None else max(sig_dec(v, S), E)
    for d in (range(16) if k is None else range(k + 1, 16)):
        if k is None:
            ok = M == d and xround(v, d) != v
        else:
            ok = xround(v, d - 1) != v and (M == d or (M > d and xround(v, d) == v))
        if ok:
            return d
    return None


def ndec(v):              # 값의 소수 자리 (적힌 그대로)
    e = Decimal(repr(v)).normalize().as_tuple().exponent
    return max(0, -e)


def spec(v, S, k, E):     # 규칙을 말 그대로: 보일 소수 자릿수 (None = 일반 서식 그대로)
    if v == 0 or v == int(v) or not S:
        return None if k is None else k
    d = Decimal(repr(v)); r = d.quantize(Decimal(1).scaleb(d.adjusted() - S + 1), rounding=ROUND_HALF_UP)
    M = max(0, S - 1 - r.adjusted())
    if E is not None:
        M = max(M, E)
    if k is None:
        return M if ndec(v) > M else None
    return max(k, min(M, ndec(v)))


bad = n = 0
vals = [0.444444, 9.1427, 0.9, 0.56, 1.002, 1418635.99, 0.00995, 9.95, 0.000123456, 152.2727, 0.00012, 2.5]
vals += [round(random.uniform(1, 9.999), random.randint(1, 9)) * 10 ** random.randint(-7, 4) for _ in range(6000)]
for v in vals:
    for S in (1, 2, 3, 4, 5):
        for k in (None, 0, 1, 2, 3, 4):
            for E in (None, 1, 2, 3, 4):
                n += 1
                got = cf_pick(v, S, k, E); got = got if got is not None else (None if k is None else k)
                exp = spec(v, S, k, E)
                if got != exp:
                    bad += 1
                    if bad < 6:
                        print('   ✖ 규칙', v, S, k, E, got, exp)
print(f'(가) 조건부 서식 규칙 ↔ 말로 쓴 규칙: {n}건 중 같음 {n - bad}, 다름 {bad}')
bad_a = bad


def text(v, d):            # 소수 d자리 표시 (4사5입)
    return str(Decimal(repr(v)).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP))


def general(v):            # LibreOffice 일반 서식 (짧은 값)
    s = repr(v)
    return s[:-2] if s.endswith('.0') else s


def cf_cells(x):
    """시트 XML의 측정값 조건부 서식: {칸: (N 줄, E 줄 또는 None, k 또는 None)}"""
    out = {}
    for m in re.finditer(r'<conditionalFormatting sqref="([^"]+)">(.*?)</conditionalFormatting>', x, re.S):
        body = m.group(2)
        nm = re.search(r"N\('기준'!\$N\$(\d+)\)", body)
        if not nm:
            continue
        em = re.search(r"N\('기준'!\$E\$(\d+)\)", body)
        ds = [int(d) for d in re.findall(r'ROUND\([A-Z]+\d+,(\d+)\)&lt;&gt;[A-Z]+\d+,OR', body)]
        k = min(ds) if ds else None   # 고정 k자리 칸 규칙은 ROUND(칸, d-1) (d = k+1부터)
        if not ds and 'OR(' in body:
            continue
        for sq in m.group(1).split():
            c1, r1, c2, r2 = range_boundaries(sq)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    out[f'{CL(c)}{r}'] = (int(nm.group(1)), int(em.group(1)) if em else None, k)
    return out


# (다) 물질별 N
mapbad = []
def expect_row(f, sh, ref, row):
    def chk(cond, why):
        if not cond:
            mapbad.append(f'{f} {sh}!{ref}: 기준 {row}행 — {why}')
    r = int(re.sub(r'[A-Z]', '', ref)); c = re.sub(r'\d', '', ref)
    if 'SOx' in f and sh.startswith('시험기록부') and 23 <= r <= 31:
        chk(row == 2 + (r - 23) // 3, f'{2 + (r - 23) // 3}행이어야 함')
    if 'SOx' in f and sh == '계산과정' and 5 <= r <= 13:
        chk(row == 2 + (r - 5) // 3, f'{2 + (r - 5) // 3}행이어야 함')
    if '중금속' in f and sh == '계산과정' and c in 'DEFGHI' and len(c) == 1 and 6 <= r <= 14:
        chk(row == 2 + 'CDEFGHI'.index(c), f'{2 + "CDEFGHI".index(c)}행이어야 함')


if os.path.exists(work):
    shutil.rmtree(work)
os.makedirs(work)
MANT = ['7.38164927', '4.62718341', '2.91836472', '8.15473926', '3.57291845', '6.29384716', '5.84129637', '1.73648259', '9.27154836', '3.08491627']
SHORT = ['0.9', '0.5', '0.25', '1.5', '2.5', '0.75']
expect = []; i = 0
for p in sorted(glob.glob(os.path.join(golden, '*.xls[xm]'))):
    f = os.path.basename(p)
    wb = openpyxl.load_workbook(p)
    if '기준' not in wb.sheetnames:
        continue
    G = wb['기준']; b = Book(p); touched = False
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible' or ws.title == '기준':
            continue
        cells = cf_cells(b.sx(ws.title))
        for ref, (row, erow, k) in cells.items():
            expect_row(f, ws.title, ref, row)
        # 칸을 고름: 시트마다 고정·일반·결과 경로가 섞이게 최대 12칸 (병합 칸·숨긴 행·열은 뺌)
        hid_r = {r for r, d in ws.row_dimensions.items() if d.hidden}
        hid_c = {c for c, d in ws.column_dimensions.items() if d.hidden}
        pick = {}
        for ref, t in sorted(cells.items(), key=lambda kv: (kv[1][2] is None, kv[1][1] is None, kv[0])):
            r = int(re.sub(r'[A-Z]', '', ref)); c = re.sub(r'\d', '', ref)
            if r in hid_r or c in hid_c or type(ws[ref]).__name__ == 'MergedCell':
                continue
            grp = (t[2] is None, t[1] is None)
            if sum(1 for g in pick.values() if g == grp) < 4:
                pick[ref] = grp
        for ref in pick:
            row, erow, k = cells[ref]
            S = G[f'N{row}'].value; E = G[f'E{erow}'].value if erow else None
            if not S:
                continue
            cur = ws[ref].value
            mag = 0
            if isinstance(cur, (int, float)) and cur:
                mag = math.floor(math.log10(abs(cur)))
            short = (i % 3 == 2 and k is None)
            v = float(SHORT[i % len(SHORT)]) if short else float(f'{MANT[i % len(MANT)]}e{max(-6, min(mag, 3))}')
            i += 1
            b.setv(ws.title, ref, v); touched = True
            d = spec(v, int(S), k, int(E) if E is not None else None)
            t = general(v) if d is None else text(v, d)
            expect.append((f, ws.title, ref, v, S, k, E, t))
    if touched:
        b.finish(os.path.join(work, f))
subprocess.run(['bash', os.path.join(here, 'lo.sh'), work, 'pdf'], stdout=subprocess.DEVNULL, timeout=1500)
ok = bad = 0; txt = {}
for f, sh, ref, v, S, k, E, t in expect:
    pdf = os.path.join(work, 'pdf', os.path.splitext(f)[0] + '.pdf')
    if pdf not in txt:
        txt[pdf] = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, text=True).stdout if os.path.exists(pdf) else ''
    if re.search(rf'(?<![\d.]){re.escape(t)}(?![\d])', txt[pdf]):
        ok += 1
    else:
        bad += 1
        if bad <= 25:
            print(f'   ✖ {f[6:]} {sh}!{ref}: {v} (N={S}, 칸 소수 {k}, 계산 자릿수 {E}) → {t} 안 보임')
print(f'(나) 인쇄 글자: {ok + bad}칸 중 맞음 {ok}, 틀림 {bad}')
for m in mapbad[:10]:
    print('   ✖ 물질별 N', m)
print(f'(다) 물질별 N: 틀림 {len(mapbad)}')
print(f'측정값 유효숫자 표시 시험: 규칙 {n}건·인쇄 {ok + bad}칸·물질 연결, 틀림 {bad_a + bad + len(mapbad)}')
