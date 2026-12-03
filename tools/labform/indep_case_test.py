# 검증 방식 27: v2.3.3 독립 점검에서 재현된 결함의 회귀 시험 — 점검자가 쓴 입력(기기 자료 줄·열 바꾸기 포함)을 그대로 넣고
# LibreOffice로 다시 계산해 기대값과 견준다 (고친 뒤 다시 깨지지 않게)
#   python3 -I tools/labform/indep_case_test.py <기록부 폴더> <작업 폴더>
import sys, os, glob, shutil, subprocess, warnings, copy
warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
import openpyxl
from openpyxl.utils import column_index_from_string as CI

G, W = sys.argv[1], sys.argv[2]
shutil.rmtree(W, ignore_errors=True); os.makedirs(W)
CHK = '기기 자료 확인'


def src(f):
    return glob.glob(os.path.join(G, f'시험기록부_{f}.xls*'))[0]


def case(name, f, sets=(), fn=None):
    p = src(f)
    wb = openpyxl.load_workbook(p, keep_vba=p.endswith('m'))
    for sh, ref, v in sets:
        (wb[sh] if sh else wb.worksheets[0])[ref].value = v
    if fn:
        fn(wb)
    wb.save(os.path.join(W, name + os.path.splitext(p)[1]))


# ── 총탄화수소: 기기 자료 중간 빈 줄 / 기기 자료 둘
def thc_blank(wb):
    wb['Raw data'].insert_rows(61, 1)


def thc_two(wb):
    ws = wb['Raw data']
    rows = [[ws.cell(r, c).value for c in range(1, 8)] for r in range(1, 134)]
    ws.insert_rows(1, 135)
    for i, row in enumerate(rows):
        for c, v in enumerate(row, 1):
            ws.cell(i + 1, c).value = (v + 10) if (c == 3 and i >= 13 and isinstance(v, (int, float))) else v


case('thc_ex', '총탄화수소')
case('thc_blank', '총탄화수소', fn=thc_blank)
case('thc_two', '총탄화수소', fn=thc_two)

# ── IC: 농도 단위
h = [('rawdata', 'H17', 0.30), ('rawdata', 'H18', 0.32), ('rawdata', 'H19', 0.3412), ('rawdata', 'H14', 0.010), ('rawdata', 'H15', 0.011), ('rawdata', 'H16', 0.012)]
case('hcl_base', '염화수소', h)
case('hcl_ugL', '염화수소', [('rawdata', 'H4', 'ug/L')] + [(s, r, v * 1000) for s, r, v in h])
case('hcl_mgL', '염화수소', [('rawdata', 'H4', 'mg/L')] + h)
case('hcl_fbblank', '염화수소', h[:3] + [('rawdata', f'H{r}', None) for r in (14, 15, 16)])


def textnums(wb):
    ws = wb['rawdata']
    for row in ws.iter_rows(min_row=7):
        for c in row:
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and c.column > 2:
                c.value = repr(float(c.value))


case('hcl_txtall', '염화수소', fn=textnums)
case('hcl_u3000', '염화수소', h[:2] + [('rawdata', 'H19', '　0.3412')] + h[3:])

# ── GC/MS: 결과 농도 단위 (이황화탄소 ppm, 이황화메틸·VOCs ppb), 붙이는 칸 넘침
cs = [(None, f'O{r}', 0.05) for r in (16, 17, 18)] + [(None, f'O{r}', 1.0) for r in (19, 20, 21)]
case('cs2_base', 'CS2', cs)
case('cs2_ppb', 'CS2', cs + [(None, 'O15', 'Final Conc. (ppb)')])
case('cs2_ppm', 'CS2', cs + [(None, 'O15', 'Final Conc. (ppm)')])
case('cs2_long', 'CS2', cs + [(None, 'K40', '0519-NRJ-#A3-CS2-1-4')])
case('cs2_last', 'CS2', cs + [(None, 'K39', 'CCV_9')])
case('cs2_wide', 'CS2', cs + [(None, 'T4', 'ISTD Resp')])
dm = [(None, f'O{r}', 0.5) for r in (16, 17, 18)] + [(None, f'O{r}', 5) for r in (19, 20, 21)]
case('dmds_base', '이황화메틸', dm)
case('dmds_ppm', '이황화메틸', dm + [(None, 'O15', 'Amount(ppm)')])
vb = [('Benzene', 'O17', 5), ('Benzene', 'O18', 5), ('Benzene', 'O19', 100), ('Benzene', 'O22', 100), ('Benzene', 'O25', 100)]
case('voc_base', 'VOCs', vb)
case('voc_ppm', 'VOCs', vb + [('Benzene', 'O16', 'Final Conc. (ppm)')])
case('voc_last', 'VOCs', vb + [('Benzene', 'K35', 'CCV_9.D')])
case('voc_k36', 'VOCs', vb + [('Benzene', 'K36', '0330-GRS-#A16-VOCs-3_3.D')])
case('voc_wide', 'VOCs', vb + [('Benzene', 'T3', 'ISTD Resp')])


def voc_empty(wb):
    for ws in wb.worksheets:
        if ws.title in ('시험기록부-VOCs', '기준'):
            continue
        for row in ws.iter_rows(min_row=1, max_row=35, min_col=11, max_col=19):
            for c in row:
                c.value = None


case('voc_empty', 'VOCs', fn=voc_empty)

# ── PAHs: 내부표준 면적 n.a. / 분석 물질 면적 음수 / 다른 성분 표만 붙임
pa = [('Benzo(a)pyrene', f'D{r}', v) for r, v in ((28, 20), (29, 20), (30, 20), (31, 500), (32, 500), (33, 500))]
case('pah_base', 'PAHs', pa)
case('pah_isna', 'PAHs', pa + [('d12-Benzo(a)pyrene', 'D32', 'n.a.')])
case('pah_neg', 'PAHs', pa[:5] + [('Benzo(a)pyrene', 'D33', -250)])
case('pah_zero', 'PAHs', pa[:5] + [('Benzo(a)pyrene', 'D33', 0)])


def pah_table_only(wb):
    a, e = wb['d12-Benzo(a)pyrene'], wb['d12-Benzo(e)pyrene']
    for r in range(1, 60):
        for c in range(1, 10):
            a.cell(r, c).value = e.cell(r, c).value if r >= 12 else None


case('pah_tbl', 'PAHs', pa, fn=pah_table_only)


# ── 중금속: 같은 원소 열이 여럿 / 다른 굴뚝 자료
def metal_cols(wb, hdr_new, hdr_orig=None):
    ws = wb['Raw data']
    cu = next(c for c in range(1, 40) if str(ws.cell(13, c).value or '').startswith('Cu '))
    ws.insert_cols(cu, 1)
    ws.cell(13, cu).value = hdr_new
    for r in range(14, 30):
        v = ws.cell(r, cu + 1).value
        ws.cell(r, cu).value = v * 1.2 if isinstance(v, (int, float)) else v
    if hdr_orig:
        ws.cell(13, cu + 1).value = hdr_orig


mt = [('Raw data', f'I{r}', v) for r, v in ((16, 0.01), (17, 0.01), (18, 0.01), (19, 0.05), (20, 0.055), (21, 0.06))]
case('metal_base', '중금속', mt)
case('metal_uncor', '중금속', mt, fn=lambda wb: metal_cols(wb, 'Cu 324.752 uncorrected\n(mg/L)'))
case('metal_axrad', '중금속', mt, fn=lambda wb: metal_cols(wb, 'Cu 324.752 Axial\n(mg/L)', 'Cu 324.752 Radial\n(mg/L)'))


def metal_stack_b(wb):
    ws = wb['Raw data']
    for r in (19, 20, 21):
        ws[f'B{r}'].value = str(ws[f'B{r}'].value).replace('#A14', '#A15')


def metal_stack_a(wb):
    ws = wb['Raw data']
    ws.insert_rows(16, 1)
    for c in range(1, 30):
        ws.cell(16, c).value = ws.cell(17, c).value
    ws['B16'].value = str(ws['B17'].value).replace('#A14', '#A15')


case('metal_stb', '중금속', mt, fn=metal_stack_b)
case('metal_sta', '중금속', mt, fn=metal_stack_a)

# ── 알데하이드: 숫자 모양 글자·ND·현장바탕 빈칸
al = [('계산과정', f'B{r}', 0.05) for r in (8, 9, 10)]
case('ald_num', '아세트알데하이드', al + [('계산과정', f'B{r}', 2.0) for r in (11, 12, 13)])
case('ald_txt', '아세트알데하이드', al + [('계산과정', f'B{r}', '2.0') for r in (11, 12, 13)])
case('ald_nd', '아세트알데하이드', al + [('계산과정', f'B{r}', 'ND') for r in (11, 12, 13)])
case('ald_zero', '아세트알데하이드', al + [('계산과정', f'B{r}', 0) for r in (11, 12, 13)])
case('ald_fbtxt', '아세트알데하이드', [('계산과정', f'B{r}', '0.05') for r in (8, 9, 10)] + [('계산과정', f'B{r}', 2.0) for r in (11, 12, 13)])
case('ald_fbblank', '아세트알데하이드', [('계산과정', f'B{r}', None) for r in (8, 9, 10)] + [('계산과정', f'B{r}', 2.0) for r in (11, 12, 13)])
case('ph_fbblank', '페놀화합물', [('계산과정', f'B{r}', None) for r in (3, 4, 5)] + [('계산과정', f'B{r}', 0.3) for r in (6, 7, 8)])

# ── 먼지: 무게를 숫자 모양 글자로
dw = [('계산과정', 'A11', 9.1427), ('계산과정', 'A12', 9.1427), ('계산과정', 'A13', 9.1427), ('계산과정', 'B11', 9.1450), ('계산과정', 'B12', 9.1450), ('계산과정', 'B13', 9.1480)]
case('dust_num', '먼지', dw)
case('dust_txt', '먼지', dw[:5] + [('계산과정', 'B13', '9.1480')])

# ── 산소 보정: 한 흡수액을 분석 안 함(#VALUE! 아님), 실측산소 21 % 이상
case('nh3_noh2o2', '암모니아', [('계산과정', f'B{r}', None) for r in (13, 14, 15)])
case('h2s_nofb', '황화수소', [('계산과정', 'N3', 12), (None, 'J17', '1.6 (12)')] + [('계산과정', f'B{r}', None) for r in (3, 4, 5)])
sox = [(None, 'J23', '100(4)'), ('계산과정', 'D5', 50), ('계산과정', 'D6', 50), ('계산과정', 'D7', 50)]
case('sox_o22', 'SOx, CO, NOx', sox + [('계산과정', f'G{r}', 22) for r in (5, 6, 7)])
case('sox_o21', 'SOx, CO, NOx', sox + [('계산과정', f'G{r}', 21) for r in (5, 6, 7)])
case('h2s_o21', '황화수소', [('계산과정', 'N3', 21), (None, 'J17', '1.6 (12)')])
case('dust_o22', '먼지', [(None, 'I14', '8(12)'), ('계산과정', 'M3', 22)])

# ── 전각 띄어쓰기 숫자, 수은 음수 표시
case('hcn_num', '사이안화수소', [('계산과정', f'B{r}', 0.5) for r in (6, 7, 8)])
case('hcn_u3000', '사이안화수소', [('계산과정', 'B6', 0.5), ('계산과정', 'B7', 0.5), ('계산과정', 'B8', '　0.5')])
case('hg_neg', '수은화합물', [('계산과정', f'C{r}', 0.01) for r in range(3, 9)] + [('계산과정', f'C{r}', 0.2) for r in range(9, 15)])

# ── v2.3.3 재점검 (고친 것을 다시 독립 점검해 나온 것)
def thc_short_over(wb):
    """100개짜리 새 자료를 1행부터 덮어 붙임 (END.은 113행), 114~133행에는 원래 예시 자료가 남음"""
    ws = wb['Raw data']
    for i in range(100):
        r = 14 + i
        ws.cell(r, 1).value = i + 1; ws.cell(r, 2).value = f' 2027/03/31 10:{(i * 15) // 60:02d}:{(i * 15) % 60:02d}'
        ws.cell(r, 3).value = 10.0; ws.cell(r, 4).value = 30.0; ws.cell(r, 5).value = 'END.' if i == 99 else None


def thc_short_clean(wb):
    ws = wb['Raw data']
    for r in range(114, 134):
        for c in range(1, 8):
            ws.cell(r, c).value = None
    thc_short_over(wb)


def thc_side(wb):
    ws = wb['Raw data']
    for r in range(1, 134):
        for c in range(1, 6):
            v = ws.cell(r, c).value
            ws.cell(r, c + 6).value = (10.0 if c == 3 else 30.0 if c == 4 else v) if (r >= 14 and c in (3, 4) and isinstance(v, (int, float))) else v


case('thc_over', '총탄화수소', fn=thc_short_over)
case('thc_clean', '총탄화수소', fn=thc_short_clean)
case('thc_side', '총탄화수소', fn=thc_side)


def metal_fbname(names):
    def f(wb):
        ws = wb['Raw data']
        for r, n in zip((16, 17, 18), names):
            ws[f'B{r}'].value = n
    return f


case('metal_fbnp', '중금속', mt, fn=metal_fbname(['FB_1-1', 'FB_1-2', 'FB_1-3']))
case('metal_fbnr', '중금속', mt, fn=metal_fbname(['1105_DOD_#A14_M_FB_1', '1105_DOD_#A14_M_FB_2', '1105_DOD_#A14_M_FB_3']))
case('pah_isrec', 'PAHs', pa + [('d12-Benzo(e)pyrene', 'D32', 'n.a.')])
case('hcl_cjk', '염화수소', [('rawdata', 'H4', '㎍/mL')] + h)
case('hcl_brk', '염화수소', [('rawdata', 'H4', '[ug/mL] ')] + h)
case('dmds_vv', '이황화메틸', dm + [(None, 'O15', 'Amount(ppb v/v)')])
case('nh3_nofb', '암모니아', [('계산과정', f'B{r}', None) for r in (4, 5, 6, 10, 11, 12)])
case('nh3_p10', '암모니아', [('계산과정', 'P10', 15)])
case('as_o21', '비소화합물', [('시험기록부(As)', 'J18', '0.25(12)'), ('계산과정(As)', 'E22', 21)])
case('as_o22t', '비소화합물', [('시험기록부(As)', 'J18', '0.25(12)'), ('계산과정(As)', 'E22', '22')])


def as_textnums(wb):
    ws = wb['rawdata(As)']
    for row in ws.iter_rows(min_row=5, max_row=80, min_col=8, max_col=30):
        for c in row:
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                c.value = repr(float(c.value))


case('as_txt', '비소화합물', fn=as_textnums)
case('sox_o2t', 'SOx, CO, NOx', sox + [('계산과정', f'G{r}', '22') for r in (5, 6, 7)])
case('sox_o15', 'SOx, CO, NOx', sox + [('계산과정', f'G{r}', 15) for r in (5, 6, 7)])
case('sox_o15u', 'SOx, CO, NOx', sox + [('계산과정', f'G{r}', '　15') for r in (5, 6, 7)])
case('hcn_dil2', '사이안화수소', [('계산과정', f'B{r}', 0.5) for r in (6, 7, 8)] + [('계산과정', 'C8', 2)])
case('hcn_dilu', '사이안화수소', [('계산과정', f'B{r}', 0.5) for r in (6, 7, 8)] + [('계산과정', 'C8', '　2')])
case('hcn_d11', '사이안화수소', [(None, f'{c}{r}', None) for c in 'GI' for r in range(28, 34)])

# ── v2.3.4 새 황화수소 양식 독립 점검
_h2s = [('계산과정', f'B{r}', v) for r, v in zip((3, 4, 5, 6, 7, 8), (0.010, 0.012, 0.011, 0.5, 0.52, 0.51))]
case('h2s_base', '황화수소', _h2s)
case('h2s_f3', '황화수소', _h2s + [('계산과정', 'F3', None)])
case('h2s_dilb', '황화수소', _h2s + [('계산과정', f'C{r}', None) for r in range(3, 9)] + [('계산과정', 'B8', None)])
case('h2s_l21', '황화수소', _h2s + [(None, 'J17', '1.6 (12)'), ('계산과정', 'N3', 15.5)])
case('hcl_o2t', '염화수소', [('계산과정', 'E3', 0.19), ('계산과정', 'F3', 0), ('계산과정', 'N3', 10), ('계산과정', 'L3', 12), ('계산과정', 'M3', 12)])

subprocess.run(['bash', os.path.join(here, 'lo.sh'), W], capture_output=True)
_cache = {}


def nv(name, sh, ref):
    p = glob.glob(os.path.join(W, 'lo', name + '.xlsx'))
    if not p:
        return '(다시 계산 실패)'
    if name not in _cache:
        _cache[name] = openpyxl.load_workbook(p[0], data_only=True)
    wb = _cache[name]
    return (wb[sh] if sh else wb.worksheets[0])[ref].value


ok = bad = 0


def chk(what, got, exp, tol=1e-9):
    global ok, bad
    same = (got == exp) or (isinstance(got, (int, float)) and isinstance(exp, (int, float)) and abs(got - exp) <= tol * max(1, abs(exp)))
    if same:
        ok += 1
    else:
        bad += 1; print(f'   ✖ {what}: {got!r} (기대 {exp!r})')


isck = lambda v: isinstance(v, str) and v.startswith(CHK)
blank = lambda v: v in (None, '', ' ')
err = lambda v: isinstance(v, str) and v.startswith('#')

chk('총탄화수소 기기 자료 중간 빈 줄: 결과 같음 (빈 줄 건너뛰고 120개)', (nv('thc_blank', None, 'I18'), nv('thc_blank', None, 'D15')), (nv('thc_ex', None, 'I18'), nv('thc_ex', None, 'D15')))
chk('총탄화수소 기기 자료 둘 → 기기 자료 확인', nv('thc_two', None, 'D15'), CHK)
chk('염화수소 단위 ug/L → 기기 자료 확인', nv('hcl_ugL', None, 'D17'), CHK)
chk('염화수소 단위 mg/L (= ug/mL) → 같은 결과', nv('hcl_mgL', None, 'D17'), nv('hcl_base', None, 'D17'))
chk('염화수소 현장바탕 모두 빈칸 → 결과 빈칸', blank(nv('hcl_fbblank', None, 'D17')), True)
chk('염화수소 기기 값이 모두 숫자 모양 글자 → 검량선 표도 숫자', isinstance(nv('hcl_txtall', None, 'H33'), (int, float)), True)
chk('염화수소 전각 띄어쓰기 붙은 숫자 = 숫자', nv('hcl_u3000', None, 'D17'), nv('hcl_base', None, 'D17'))
chk('이황화탄소 결과 단위 (ppb) → 기기 자료 확인', nv('cs2_ppb', None, 'D27'), CHK)
chk('이황화탄소 결과 단위 (ppm) → 같은 결과', nv('cs2_ppm', None, 'D27'), nv('cs2_base', None, 'D27'))
chk('이황화탄소 붙이는 칸 아래 글자 바뀜 → 기기 자료 확인', nv('cs2_long', None, 'D27'), CHK)
chk('이황화탄소 붙이는 칸 끝 줄까지 참 → 기기 자료 확인', nv('cs2_last', None, 'D27'), CHK)
chk('이황화탄소 붙이는 칸 오른쪽 넘침 → 기기 자료 확인', nv('cs2_wide', None, 'D27'), CHK)
chk('이황화메틸 결과 단위 (ppm) → 기기 자료 확인', nv('dmds_ppm', None, 'D27'), CHK)
chk('VOCs 결과 단위 (ppm) → 기기 자료 확인', nv('voc_ppm', 'Benzene', 'I32'), CHK)
chk('VOCs 붙이는 칸 끝 줄까지 참 → 기기 자료 확인', nv('voc_last', 'Benzene', 'I32'), CHK)
chk('VOCs 붙이는 칸 아래(36행) 덮음 → 기기 자료 확인', nv('voc_k36', 'Benzene', 'I32'), CHK)
chk('VOCs 붙이는 칸 오른쪽 넘침 → 기기 자료 확인', nv('voc_wide', 'Benzene', 'I32'), CHK)
chk('VOCs 기기 자료 비면 바탕시료 농도 빈칸', blank(nv('voc_empty', 'Benzene', 'G32')), True)
chk('VOCs 기본 자료는 결과 나옴', isinstance(nv('voc_base', 'Benzene', 'I32'), (int, float)), True)
chk('PAHs 내부표준 면적 n.a. → 기기 자료 확인', nv('pah_isna', None, 'J21'), CHK)
chk('PAHs 분석 물질 면적 음수 = 0', nv('pah_neg', None, 'J21'), nv('pah_zero', None, 'J21'))
chk('PAHs 다른 성분 표만 붙임 → 기기 자료 확인', nv('pah_tbl', None, 'J21'), CHK)
chk('중금속 앞부분만 같은 원소 열(uncorrected)이 왼쪽에 → 원래 열', nv('metal_uncor', '구리화합물', 'J22'), nv('metal_base', '구리화합물', 'J22'))
chk('중금속 원래 머리글과 같은 열 없음(Axial·Radial) → 기기 자료 확인', nv('metal_axrad', '구리화합물', 'J22'), CHK)
chk('중금속 시료가 다른 굴뚝 이름 → 기기 자료 확인', nv('metal_stb', '구리화합물', 'J22'), CHK)
chk('중금속 다른 굴뚝 현장바탕이 먼저 → 기기 자료 확인', nv('metal_sta', '구리화합물', 'J22'), CHK)
chk('알데하이드 시료를 숫자 모양 글자로 = 숫자', nv('ald_txt', None, 'D17'), nv('ald_num', None, 'D17'))
chk('알데하이드 시료 모두 ND = 0', nv('ald_nd', None, 'D17'), nv('ald_zero', None, 'D17'))
chk('알데하이드 현장바탕 숫자 모양 글자 = 숫자', nv('ald_fbtxt', None, 'D17'), nv('ald_num', None, 'D17'))
chk('알데하이드 현장바탕 모두 빈칸 → 결과 빈칸', blank(nv('ald_fbblank', None, 'D17')), True)
chk('페놀 현장바탕 모두 빈칸 → 결과 빈칸', blank(nv('ph_fbblank', None, 'D17')), True)
chk('먼지 무게를 숫자 모양 글자로 = 숫자', nv('dust_txt', None, 'D14'), nv('dust_num', None, 'D14'))
chk('암모니아 H2O2 흡수액 분석 안 함 → 오류 아님', [err(nv('nh3_noh2o2', s, r)) for s, r in (('시험기록부 (H2O2)', 'K24'), ('시험기록부 (전체)', 'K30'), ('계산과정', 'R13'))], [False] * 3)
chk('황화수소 현장바탕 분석 안 함(산소 보정) → 오류 아님', [err(nv('h2s_nofb', s, r)) for s, r in ((None, 'L21'), ('계산과정', 'P3'))], [False] * 2)
chk('SOx 실측산소 22 % → 실측산소 입력', nv('sox_o22', None, 'I23'), '실측산소 입력')
chk('SOx 실측산소 21 % → 실측산소 입력', nv('sox_o21', None, 'I23'), '실측산소 입력')
chk('황화수소 실측산소 21 % → 실측산소 입력, 표시 칸 오류 아님', (nv('h2s_o21', None, 'D17'), err(nv('h2s_o21', None, 'L21'))), ('실측산소 입력', False))
chk('먼지 실측산소 22 % → 실측산소 입력', nv('dust_o22', None, 'D14'), '실측산소 입력')
chk('사이안화수소 전각 띄어쓰기 붙은 숫자 = 숫자', nv('hcn_u3000', None, 'D17'), nv('hcn_num', None, 'D17'))
chk('수은 음수 → 숫자 0 (글자 "0" 아님)', nv('hg_neg', None, 'K26'), 0)
chk('총탄화수소 짧은 새 자료를 예시 위에 덮어 붙임 → END.까지만 (예시를 지운 것과 같음)', nv('thc_over', None, 'D15'), nv('thc_clean', None, 'D15'))
chk('총탄화수소 기기 자료 둘을 옆에 붙임 → 기기 자료 확인', nv('thc_side', None, 'D15'), CHK)
chk('중금속 현장바탕 이름에 굴뚝 번호 없음(FB_1-1) → 오탐 없이 같은 결과', nv('metal_fbnp', '구리화합물', 'J22'), nv('metal_base', '구리화합물', 'J22'))
chk('중금속 현장바탕 반복 번호 하나(…_FB_1) → 오탐 없이 같은 결과', nv('metal_fbnr', '구리화합물', 'J22'), nv('metal_base', '구리화합물', 'J22'))
chk('PAHs 시료 주입 내부표준 n.a. → 회수율도 기기 자료 확인', nv('pah_isrec', None, 'D53'), CHK)
chk('염화수소 단위 ㎍/mL = ug/mL', nv('hcl_cjk', None, 'D17'), nv('hcl_base', None, 'D17'))
chk('염화수소 단위 [ug/mL]+줄바꿈 없는 띄어쓰기 = ug/mL', nv('hcl_brk', None, 'D17'), nv('hcl_base', None, 'D17'))
chk('이황화메틸 단위 Amount(ppb v/v) = ppb', nv('dmds_vv', None, 'D27'), nv('dmds_base', None, 'D27'))
chk('암모니아 현장바탕 두 흡수액 모두 빈칸 → (전체) 결과 빈칸', blank(nv('nh3_nofb', '시험기록부 (전체)', 'D17')), True)
chk('암모니아 (전체) 실측산소: 두 흡수액이 다르면 둘 다', ' / ' in str(nv('nh3_p10', '시험기록부 (전체)', 'E16')), True)
chk('비소 실측산소 21 % → 실측산소 입력', nv('as_o21', '시험기록부(As)', 'D18'), '실측산소 입력')
chk('비소 실측산소 글자 "22" → 실측산소 입력', nv('as_o22t', '시험기록부(As)', 'D18'), '실측산소 입력')
chk('비소 기기 값이 숫자 모양 글자 → 검량선 표도 숫자', isinstance(nv('as_txt', '시험기록부(As)', 'H34'), (int, float)), True)
chk('SOx 실측산소 글자 "22" → 실측산소 입력', nv('sox_o2t', None, 'I23'), '실측산소 입력')
chk('SOx 실측산소 전각 띄어쓰기 붙은 "15" = 15', nv('sox_o15u', None, 'I23'), nv('sox_o15', None, 'I23'))
chk('사이안화수소 희석배수 전각 띄어쓰기 붙은 "2" = 2', nv('hcn_dilu', None, 'D17'), nv('hcn_dil2', None, 'D17'))
chk('사이안화수소 검정곡선 표가 비면 상관식 자리 빈칸 ("y = x" 아님)', 'y = x' in str(nv('hcn_d11', None, 'D11')), False)
_p = openpyxl.load_workbook(src('PAHs'))['계산과정']['B87'].value
chk('PAHs 계산과정 B87 RE_STD 평균 = 79:80 (C87:F87과 같게)', 'B79:B80' in str(_p) and 'B78:B81' not in str(_p), True)
import zipfile, re as _re
_x = zipfile.ZipFile(src('암모니아')).read('xl/charts/chart2.xml').decode()
_l = (_re.search(r'<c:trendlineLbl>.*?</c:trendlineLbl>', _x, _re.S) or [''])[0]
chk('암모니아 BA 차트 추세선 글: 손으로 적은 글 없음, 글꼴(txPr) 있음', ('<c:tx>' not in _l, '<c:txPr>' in _l and 'sz=' in _l), (True, True))
# v2.3.4 새 황화수소 양식 독립 점검
chk('황화수소 식 7 손계산 (a·b μg, × 10 × 22.4/32.06) = 기록부 농도', nv('h2s_base', None, 'K21'), float(f"{int(((0.5 + 0.52 + 0.51) / 3 * 20 - (0.010 + 0.012 + 0.011) / 3 * 20) * 10 / nv('h2s_base', '계산과정', 'L3') * 22.4 / 32.06 * 100) / 100:.2f}"))
chk('황화수소 부피 비 칸 F3을 지워도 결과 같음 (불검출 아님)', nv('h2s_f3', None, 'D17'), nv('h2s_base', None, 'D17'))
chk('황화수소 희석배수 빈칸 → 기록부 f = 1, 분석 안 한 반복은 빈칸', [nv('h2s_dilb', None, f'E{r}') for r in (21, 22, 23)], [1, 1, None])
chk('황화수소 표준산소 적용 농도 끝자리 0 (6.0(12), 결과 칸과 같게)', (nv('h2s_l21', None, 'L21'), nv('h2s_l21', None, 'D17')), ('6.0(12)', '6.0 (초과)'))
chk('염화수소 보정값 끝자리 0 (계산 자릿수까지 1.20(12))', (nv('hcl_o2t', '계산과정', 'P3'), nv('hcl_o2t', None, 'J21')), ('1.20(12)', '1.20(12)'))
_sv = _re.search(r'<sheetView\b[^>]*>', zipfile.ZipFile(src('황화수소')).read('xl/worksheets/sheet1.xml').decode()).group(0)
chk('황화수소 기록부 화면 배율 70 %·맨 위부터', ('zoomScale="70"' in _sv, 'topLeftCell' not in _sv), (True, True))
_c = openpyxl.load_workbook(src('황화수소'))['계산과정']
chk('황화수소 계산과정 머리말 μg·황화이온 농도', ('황화이온 농도' in _c['B2'].value and 'μg/mL' in _c['B2'].value, 'μg' in _c['D2'].value and 'ug' not in _c['D2'].value), (True, True))
print(f'독립 점검 결함 회귀 시험: {ok + bad}건 중 맞음 {ok}, 틀림 {bad}')
