# 검증 방식 26: 기기 자료 위치가 어긋나도 결과가 같은지 (기기 자료를 이름·머리글로 찾는 기록부)
#   같은 기기 자료를 (가) 위에 3줄 끼워 넣기 (나) 시료가 든 기기 자료 왼쪽에 1열 끼워 넣기 (다) 현장바탕 묶음 앞에 관리 시료 줄(CCV) 끼워 넣기
#   (라) 가·나 함께 로 바꿔 붙인 사본을 LibreOffice로 다시 계산해, 기록부·계산과정의 인쇄 영역 칸이 원래와 모두 같은지 본다.
#   (마) 현장바탕 줄을 모두 지운 사본(총탄화수소는 THC(ppm) 머리글을 없앤 사본)은 결과 칸에 "기기 자료 확인"이 나와야 한다 (다른 줄·열을 조용히 읽지 않음).
#   python3 -I tools/labform/rawfind_test.py <기록부 폴더> <작업 폴더>
import sys, os, re, glob, shutil, warnings
warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
import openpyxl
from openpyxl.utils import range_boundaries
from raw_layout import is_raw_paste
import lo_pool

G, W = sys.argv[1], sys.argv[2]
shutil.rmtree(W, ignore_errors=True); os.makedirs(W)
MSG = '기기 자료 확인'
files = [p for p in sorted(glob.glob(os.path.join(G, '*.xls[xm]'))) if re.search('중금속|비소|염화수소|플루오린|브로민|총탄화수소|PAHs|CS2|이황화메틸|VOCs', os.path.basename(p))]


def has_rawfind(p):
    wb = openpyxl.load_workbook(p)
    return any(isinstance(c.value, str) and c.value.startswith('기기 자료 위치') for ws in wb.worksheets for row in ws.iter_rows() for c in row)


def raws(wb):
    return [ws for ws in wb.worksheets if is_raw_paste(ws) and '시험기록부' not in str(ws['A1'].value or '').replace(' ', '')]


FBRE = re.compile(r'(^|[-_\s])(FB|F)([-_\s]|$)')


def is_fb(v):
    return isinstance(v, str) and bool(FBRE.search(v.strip().upper())) and not re.search('SAMPLE|NAME', v.upper())


def fb_rows(ws):
    """현장바탕 이름이 있는 줄 (이름은 보통 앞쪽 3열 안)"""
    return [r for r in range(1, ws.max_row + 1) if any(is_fb(ws.cell(r, c).value) for c in range(1, 4))]


# 기록부 시트 안에 기기 표를 붙이는 칸 (GC/MS): 그 칸 안에서 옮겨 봄
ZONES = {'CS2': (['시험기록부-이황화탄소'], 11, 19, 39), '이황화메틸': (['시험기록부-이황화메틸'], 11, 17, 39), 'VOCs': (None, 11, 19, 35)}


def perturb_zone(ws, kind, c1, c2, r2):
    grid = {(r, c): ws.cell(r, c).value for r in range(1, r2 + 1) for c in range(c1, c2 + 1)}
    rows = [r for r in range(1, r2 + 1) if any(grid[(r, c)] not in (None, '') for c in range(c1, c2 + 1))]
    fbr = [r for r in rows if is_fb(grid[(r, c1)])]
    new = {}
    for (r, c), v in grid.items():
        if v in (None, ''):
            continue
        rr, cc = r, c
        if kind in ('rows', 'both'):
            rr += 3
        if kind in ('col', 'both'):
            cc += 1
        if kind == 'ccv' and fbr and r >= fbr[0]:
            rr += 1
        if kind == 'nofb':
            if r in fbr:
                continue
            rr -= sum(1 for x in fbr if x < r)
        new[(rr, cc)] = v
    if kind == 'ccv' and fbr:
        for c in range(c1, c2 + 1):
            v = grid[(fbr[0], c)]
            new[(fbr[0], c)] = 'CCV_9' if c == c1 else (123.456 if isinstance(v, (int, float)) and not isinstance(v, bool) else v)
    for r in range(1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).value = new.get((r, c))


def perturb(p, kind, dst):
    """기기 자료 시트 사본 바꾸기. 시료가 든 시트(현장바탕 줄이 있는 기기 자료)만 열·관리 시료 줄을 바꾸고, 줄 끼우기는 모든 기기 자료 시트"""
    wb = openpyxl.load_workbook(p, keep_vba=p.endswith('xlsm'))
    for key, (shs, c1, c2, r2) in ZONES.items():
        if key in os.path.basename(p):
            for t in (shs or [t for t in wb.sheetnames if t not in ('시험기록부-VOCs', '기준')]):
                perturb_zone(wb[t], kind, c1, c2, r2)
    for ws in raws(wb):
        thc = any(isinstance(c.value, str) and re.search(r'THC.*ppm', c.value, re.I) for row in ws.iter_rows(max_row=40) for c in row)
        data = bool(fb_rows(ws)) or thc
        if kind in ('rows', 'both'):
            ws.insert_rows(1, 3); ws['A1'] = '붙여넣기 시험: 제목 줄'
        if kind in ('col', 'both') and data:
            ws.insert_cols(1, 1)
        if kind == 'ccv' and data:
            # 현장바탕 묶음 첫 줄 앞에 관리 시료(CCV) 한 줄: 그 줄을 본떠 이름만 CCV_9, 숫자는 123.456 (기기가 내보내는 모양 그대로)
            firsts = [r for r in fb_rows(ws) if r - 1 not in fb_rows(ws)]
            for r in sorted(firsts, reverse=True):
                ws.insert_rows(r, 1)
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(r + 1, c).value
                    ws.cell(r, c).value = 'CCV_9' if is_fb(v) else (123.456 if isinstance(v, (int, float)) and not isinstance(v, bool) else v)
        if kind == 'nofb':
            for r in sorted(fb_rows(ws), reverse=True):
                ws.delete_rows(r, 1)
            if thc:         # 총탄화수소: 현장바탕이 없으니 THC(ppm) 머리글을 없애 봄 → "기기 자료 확인"이어야 함
                for row in ws.iter_rows(max_row=40):
                    for c in row:
                        if isinstance(c.value, str) and re.search(r'THC.*ppm', c.value, re.I) and not re.search(r'ppm\s*\(?\s*C', c.value, re.I):
                            c.value = '측정값'
    wb.save(dst)


def print_cells(wb, skip):
    """인쇄 영역 칸 값 (skip = 기기 자료 시트 이름: 다시 계산한 파일은 수식이 값이라 여기서 가릴 수 없음)"""
    out = {}
    for ws in wb.worksheets:
        if ws.title in skip or ws.title == '기준':
            continue
        pa = ws.print_area
        rng = (pa if isinstance(pa, str) else (pa[0] if pa else None))
        if not rng:
            continue
        rng = rng.split('!')[-1].replace('$', '')
        c1, r1, c2, r2 = range_boundaries(rng)
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for c in row:
                out[(ws.title, c.coordinate)] = c.value
    return out


# 끼워 넣은 관리 시료 줄이 보이는 것이 맞는 칸: PAHs 계산과정 25~36행 = 역할에 안 쓰인 주입을 기기 자료 순서대로 보여 주는 칸 (계산에는 안 씀)
EXTRA = {'PAHs': [('계산과정', 25, 36)]}


def shown_extra(p, k):
    sh, ref = k; r = int(re.search(r'\d+', ref).group(0))
    return any(key in os.path.basename(p) and sh == s2 and a <= r <= z for key, rows in EXTRA.items() for s2, a, z in rows)


targets = [p for p in files if has_rawfind(p)]
jobs = []
for p in targets:
    base = os.path.splitext(os.path.basename(p))[0]
    for kind in ('orig', 'rows', 'col', 'ccv', 'both', 'nofb'):
        d = os.path.join(W, f'{base}_{kind}'); os.makedirs(d)
        dst = os.path.join(d, os.path.basename(p))
        if kind == 'orig':
            shutil.copy(p, dst)
        else:
            perturb(p, kind, dst)
        jobs.append((p, kind, d))
lo_pool.run([d for *_, d in jobs])
ok = bad = 0
ref = {}
RAWNAMES = {}
for p, kind, d in jobs:
    q = glob.glob(os.path.join(d, 'lo', '*.xlsx'))
    if not q:
        bad += 1; print(f'✖ {os.path.basename(p)} {kind}: 다시 계산 실패'); continue
    skip = RAWNAMES.setdefault(p, {ws.title for ws in raws(openpyxl.load_workbook(p))})
    cells = print_cells(openpyxl.load_workbook(q[0], data_only=True), skip)
    if not cells:
        bad += 1; print(f'✖ {os.path.basename(p)} {kind}: 인쇄 영역 칸을 못 읽음'); continue
    if kind == 'orig':
        ref[p] = cells; continue
    base = ref.get(p, {})
    if kind == 'nofb':
        n = sum(1 for v in cells.values() if v == MSG)
        if n:
            ok += 1
        else:
            bad += 1; print(f'✖ {os.path.basename(p)} 현장바탕 줄 없음: "{MSG}"가 하나도 안 나옴')
        continue
    diff = [(k, base.get(k), v) for k, v in cells.items() if not (v == base.get(k) or (isinstance(v, (int, float)) and isinstance(base.get(k), (int, float)) and abs(v - base[k]) <= 1e-9 * max(1, abs(base[k]))))
            and not shown_extra(p, k)]
    if diff:
        bad += 1; print(f'✖ {os.path.basename(p)} {kind}: 인쇄 칸 {len(diff)}곳 다름 {diff[:4]}')
    else:
        ok += 1
print(f'기기 자료 위치 어긋남 시험: 파일 {len(targets)}개 × 5가지, 맞음 {ok}, 틀림 {bad}')
