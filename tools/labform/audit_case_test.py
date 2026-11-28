# 검증 방식 24: v2.3.2 독립 재검증에서 재현된 결함의 회귀 시험 — 감사자가 쓴 입력을 그대로 넣고 LibreOffice로 다시 계산해
# 손으로 계산한 기대값과 견준다 (고친 뒤 다시 깨지지 않게)
#   python3 -I tools/labform/audit_case_test.py <기록부 폴더> <작업 폴더>
import sys, os, glob, shutil, subprocess, warnings, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN
warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
import openpyxl

G, W = sys.argv[1], sys.argv[2]
shutil.rmtree(W, ignore_errors=True); os.makedirs(W)


def case(name, f, sets):
    p = glob.glob(os.path.join(G, f'시험기록부_{f}.xls*'))[0]
    wb = openpyxl.load_workbook(p, keep_vba=p.endswith('m'))
    for sh, ref, v in sets:
        (wb[sh] if sh else wb.worksheets[0])[ref].value = v
    wb.save(os.path.join(W, name + os.path.splitext(p)[1]))


ph = [('계산과정', 'B3', 0.010), ('계산과정', 'B4', 0.012), ('계산과정', 'B5', 0.011), ('계산과정', 'B6', 0.30), ('계산과정', 'B7', 0.32), ('계산과정', 'B8', 0.31)]
case('ph1', '페놀화합물', ph)
case('ph2', '페놀화합물', ph + [('시험기록부', f'F{r}', 2) for r in (21, 22, 23)])
sox = [(None, 'J23', '100(4)'), (None, 'J26', '100(4)'), (None, 'J29', '100(4)'), ('계산과정', 'D5', 118.4), ('계산과정', 'D6', 188), ('계산과정', 'D7', 232.2),
       ('계산과정', 'G5', 10), ('계산과정', 'G7', 10)]
case('sox_miss', 'SOx, CO, NOx', sox + [('계산과정', 'G6', None)])
case('sox_ok', 'SOx, CO, NOx', sox + [('계산과정', 'G6', 10)])
case('as_miss', '비소화합물', [('시험기록부(As)', 'J18', '5(12)'), ('시험기록부(As)', 'K18', 12), ('계산과정(As)', 'E22', None)])
case('as_ok', '비소화합물', [('시험기록부(As)', 'J18', '5(12)'), ('시험기록부(As)', 'K18', 12), ('계산과정(As)', 'E22', 9.5)])
case('vocs_fb1', 'VOCs', [('Benzene', 'O17', 30), ('Benzene', 'K18', None), ('Benzene', 'O18', None), ('Benzene', 'M18', None), ('Benzene', 'N18', None),
                          ('Benzene', 'O19', 50), ('Benzene', 'O22', 50), ('Benzene', 'O25', 50)])
case('vocs_nd', 'VOCs', [('Benzene', 'O17', 0), ('Benzene', 'O18', 0), ('Benzene', 'O19', 'ND'), ('Benzene', 'K20', 'x2.D'), ('Benzene', 'O20', 10),
                         ('Benzene', 'K21', 'x3.D'), ('Benzene', 'O21', 20), ('Benzene', 'O22', 30), ('Benzene', 'O25', 30), ('Benzene', 'E32', 100)])
case('vocs_ex', 'VOCs', [])
case('cs2_ex', 'CS2', [])
case('cs2_one', 'CS2', [(None, 'O19', 0.5)])
h = [('rawdata', 'H17', 0.30), ('rawdata', 'H18', 0.32), ('rawdata', 'H19', 0.3412), ('rawdata', 'H14', 0.010), ('rawdata', 'H15', 0.011), ('rawdata', 'H16', 0.012)]
case('hcl_e3', '염화수소', h + [('기준', 'E2', 3), ('기준', 'F2', 2)])
case('hcl_e4', '염화수소', h + [('기준', 'E2', 4), ('기준', 'F2', 3)])
case('hcl_txt', '염화수소', [('rawdata', 'H17', ' 0.30 '), ('rawdata', 'H18', '3.2E-01'), ('rawdata', 'H19', '0.3412')] + h[3:])
case('hcl_num', '염화수소', [('rawdata', 'H17', 0.30), ('rawdata', 'H18', 0.32), ('rawdata', 'H19', 0.3412)] + h[3:])
case('metal_e6', '중금속', [('시험기록부-금속화합물', 'E6', 10)])
case('hcn_dil', '사이안화수소', [('계산과정', 'C6', 2), ('계산과정', 'C7', 2), ('계산과정', 'C8', 2)])
case('hg_disp', '수은화합물', [('계산과정', 'E3', 10), ('계산과정', 'H3', 500)])
case('nh3_dil', '암모니아', [('계산과정', 'B10', 0.0386), ('계산과정', 'C10', 2)])
subprocess.run(['bash', os.path.join(here, 'lo.sh'), W], capture_output=True)

V = {}
def val(name, sh, ref):
    k = (name, sh)
    if k not in V:
        p = glob.glob(os.path.join(W, 'lo', name + '.*'))[0]
        wb = openpyxl.load_workbook(p, data_only=True)
        V[k] = wb[sh] if sh else wb.worksheets[0]
    return V[k][ref].value


def trunc(x, n):
    return float(Decimal(repr(x)).quantize(Decimal(1).scaleb(-n), rounding=ROUND_DOWN))


def r_half(x, n):
    return Decimal(repr(x)).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP)


ok = bad = 0
def chk(what, got, exp, tol=1e-9):
    global ok, bad
    same = (got == exp) or (isinstance(got, (int, float)) and isinstance(exp, (int, float)) and abs(got - exp) <= tol * max(1, abs(exp)))
    if same:
        ok += 1
    else:
        bad += 1; print(f'   ✖ {what}: {got!r} (기대 {exp!r})')


# 페놀 희석배수
chk('페놀 f=2이면 최종 농도 2배', val('ph2', '시험기록부', 'K21'), 2 * val('ph1', '시험기록부', 'K21'))
# SOx 실측산소
chk('SOx 실측산소 빈 회차 → 평균 칸', val('sox_miss', None, 'H23'), '실측산소 입력')
chk('SOx 실측산소 빈 회차 → 결과', val('sox_miss', None, 'I23'), '실측산소 입력')
avg = sum(d * 17 / 11 for d in (118.4, 188, 232.2)) / 3
E, F = val('sox_ok', '기준', 'E2'), val('sox_ok', '기준', 'F2')
chk('SOx 정상 결과', val('sox_ok', None, 'I23'), f'{r_half(trunc(avg, E), F)}(4) (초과)')
# 비소 실측산소
chk('비소 실측산소 빈칸 → 결과', val('as_miss', None, 'D18'), '실측산소 입력')
E, F = val('as_ok', '기준', 'E2'), val('as_ok', '기준', 'F2')
x = val('as_ok', '계산과정(As)', 'E27') * 9 / 11.5
chk('비소 산소 보정 결과', val('as_ok', None, 'D18'), str(r_half(trunc(x, E), F)))
# VOCs 바탕 하나·ND
chk('VOCs 바탕 하나 → 바탕 평균 = 그 값', val('vocs_fb1', 'Benzene', 'G32'), 30)
chk('VOCs 바탕 하나 → 결과 농도', val('vocs_fb1', 'Benzene', 'I32'), 0.02)
chk('VOCs ND → 0으로 평균', val('vocs_nd', 'Benzene', 'O53'), 10)
chk('VOCs 예제 Styrene 바탕(ND, 농도 빈칸) → 0', val('vocs_ex', 'Styrene', 'G32'), 0)
chk('VOCs 요약 주입량 = 물질 시트 값', val('vocs_nd', '시험기록부-VOCs', 'F26'), 100)
# CS2 분석했지만 피크 없음
chk('CS2 예제 결과', val('cs2_ex', None, 'D27'), '불검출')
chk('CS2 한 주입만 0.5 → 결과 농도', val('cs2_one', None, 'I32'), trunc(500 / 3 / 1000, val('cs2_one', '기준', 'E2')))
# 기준 자릿수를 바꾸면 따라감 (염화수소)
for n in ('hcl_e3', 'hcl_e4'):
    cs = lambda r: val(n, '계산과정', r)
    x = ((cs('E3') - cs('F3')) * 100 / cs('N3')) * (22.4 / 35.453)
    E = val(n, '기준', 'E2')
    chk(f'{n} 결과 경로 버림 자릿수 = 기준 {E}', val(n, None, 'J21'), trunc(x, E))
    chk(f'{n} 계산과정 최종 결과값 = 기록부', val(n, '계산과정', 'O3'), trunc(x, E))
chk('염화수소 숫자 모양 글자 = 숫자', val('hcl_txt', None, 'D17'), val('hcl_num', None, 'D17'))
# 중금속 시험기한 13시 전
d6 = val('metal_e6', '시험기록부-금속화합물', 'D6')
chk('중금속 13시 전 인수 → 시험기한 하루 앞', val('metal_e6', '시험기록부-금속화합물', 'I7'), d6 + datetime.timedelta(days=1))
# 기록부 표시 칸이 계산과정 값을 따라감
chk('사이안화수소 희석배수 표시', val('hcn_dil', None, 'E21'), 2)
chk('수은 희석배수 표시', val('hg_disp', None, 'E26'), 10)
chk('수은 최종 부피 표시', val('hg_disp', None, 'H26'), 500)
chk('암모니아 (전체) 시료 NH3 부피에 희석배수', val('nh3_dil', '시험기록부 (전체)', 'D27'), val('nh3_dil', '계산과정', 'E10'))
chk('암모니아 계산과정 E = B×C×D', val('nh3_dil', '계산과정', 'E10'), 0.0386 * 2 * val('nh3_dil', '계산과정', 'D10'))
print(f'재검증 결함 회귀 시험: {ok + bad}건 중 맞음 {ok}, 틀림 {bad}')
