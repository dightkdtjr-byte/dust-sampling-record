# 희석배수가 적힌 자리마다 결과에 닿게 (중금속은 metal_dil.py)
#   ① CS2·이황화메틸: 기기 표 옆 「희석배수」 칸(W16:W21, T16:T21)이 어디에도 이어지지 않던 것 → 인쇄 표의 희석배수(G32:G37) 한 곳에만 넣고, 위 칸은 그 값을 보여 줌 (넣는 곳이 둘이면 한쪽만 고쳐 다시 어긋남)
#   ② 황화수소·사이안화수소·암모니아: 인쇄 표의 시료 질량(부피)이 희석배수를 이미 곱한 값인데 옆에 희석배수가 또 있어 안 곱한 것처럼 보임 → 곱하기 전 값 (평균·결과는 그대로: 질량 × 희석배수의 평균 = 평균 질량)
#   ③ 인쇄 표의 희석배수(계산과정을 보여 주는 칸)에 값을 덮어쓰면 결과에 안 들어감 → 엑셀이 막고 넣을 자리를 알림. 넣는 칸은 1 이상 숫자만 (1:10 은 엑셀이 시각 0.0486 으로 바꿈)
#   ④ 염화수소·브로민·플루오린: 「시료 용액의 최종 부피 V」 칸을 고쳐도 식에는 100 이 박혀 있던 것 → 칸을 씀 (비면 100)
import re
from form_fixes import dilf
from xmlbook import Book, formula, validate

rng = lambda c, a, b: [f'{c}{r}' for r in range(a, b + 1)]
IN = ('type="decimal" operator="between"', '1', '100000', '희석배수', '1 이상인 숫자를 넣습니다. 10배로 희석했으면 10')
OFF = lambda why: ('type="custom"', 'FALSE', None, '희석배수', why)
PRINT = OFF('이 칸은 아래 인쇄 표의 희석배수를 보여 줍니다. 희석배수는 아래 표(G32~G37)에 넣습니다.')
CALC = OFF('이 칸은 「계산과정」 시트의 희석배수를 보여 줍니다. 희석배수는 「계산과정」 시트에 넣습니다.')
INPUT = {'염화수소': [('계산과정', 'D3:D5')], '브로민': [('계산과정', 'D3:D5')], '플루오린': [('계산과정', 'D3:D5')], '사이안화수소': [('계산과정', 'C3:C8')], '황화수소': [('계산과정', 'C3:C8')], '수은': [('계산과정', 'E3:E14')],
         '암모니아': [('계산과정', 'C4:C15')], '페놀': [('시험기록부', 'F21:F23')], 'CS2': [('시험기록부-이황화탄소', 'G32:G37')], '이황화메틸': [('시험기록부-이황화메틸', 'G32:G37')], '중금속': [('계산과정', 'C17:I17')]}
SHOW = {'염화수소': [('시험기록부', 'E21:E23')], '브로민': [('시험기록부', 'E21:E23')], '플루오린': [('시험기록부', 'E21:E23')], '사이안화수소': [('시험기록부', 'E21:E23')], '황화수소': [('시험기록부', 'E21:E23')], '수은': [('시험기록부', 'E26:E31')],
        '암모니아': [('시험기록부 (H2O2)', 'E21:E26'), ('시험기록부(BA)', 'E21:E26'), ('시험기록부 (전체)', 'E21:E32')]}
SIDE = {'CS2': ('시험기록부-이황화탄소', 'W'), '이황화메틸': ('시험기록부-이황화메틸', 'T')}
MASS = {'황화수소': [('시험기록부', 21, 23, 'D')], '사이안화수소': [('시험기록부', 21, 23, 'E')], '암모니아': [('시험기록부 (H2O2)', 21, 26, 'E'), ('시험기록부 (전체)', 21, 32, 'E')]}
VOL = ('염화수소', '브로민', '플루오린')


def fix(name, data, log=None):
    k = next((k for k in INPUT if re.match(rf'시험기록부_{k}', name)), None)
    if not k: return data
    b = Book(data)
    if any('<dataValidations' in b.get(s) for s in b.sheets): return data   # 이미 고침
    if k in SIDE:
        sh, c = SIDE[k]; x = b.get(sh)
        for i in range(6): x = formula(x, f'{c}{16 + i}', lambda f, i=i: f'IF(G{32 + i}="",1,G{32 + i})')
        b.put(sh, x)
    for sh, r1, r2, _ in MASS.get(k, []):
        x = b.get(sh)
        for r in range(r1, r2 + 1):
            def before(f):
                m = re.fullmatch(r'계산과정!([A-Z])(\d+)', f); assert m, (k, sh, r, f); return f'IF(ISNUMBER({f}),{f}/{dilf("계산과정!C" + m.group(2))},{f})'
            x = formula(x, f'D{r}', before)
        b.put(sh, x)
    if k in VOL:
        v = lambda c: f'*IF(N({c})>0,{c},100))/'
        for sh, cells, a, d in (('계산과정', ('O3', 'P3'), '*100)/N3', v('$G$3') + 'N3'), ('시험기록부', ('J21',), '*100)/I21', v('H21') + 'I21')):
            x = b.get(sh)
            for c in cells:
                def link(f): assert a in f, (k, c, f); return f.replace(a, d)
                x = formula(x, c, link)
            b.put(sh, x)
    rules = {}
    for sh, sq in INPUT[k]: rules.setdefault(sh, []).append((sq, *IN))
    for sh, sq in SHOW.get(k, []): rules.setdefault(sh, []).append((sq, *CALC))
    if k in SIDE: rules[SIDE[k][0]].append((f'{SIDE[k][1]}16:{SIDE[k][1]}21', *PRINT))
    if k == '중금속': rules['계산과정'].append(('C16', 'type="decimal" operator="greaterThan"', '0', None, '시료 용액의 부피', '0보다 큰 숫자를 넣습니다.'))
    for sh, r in rules.items(): b.put(sh, validate(b.get(sh), r))
    if log is not None: log.append(f'{name}: 희석배수 칸 이음·검사 ({", ".join(rules)})')
    return b.save()


def entry(E):
    """프로그램 입력칸: 시료 용액의 최종 부피 V (엑셀에서 고친 값을 읽고 프로그램에서도 고칠 수 있게)"""
    n = 0
    for f, e in E.items():
        c = '계산과정!C16' if '중금속' in f else '계산과정!G3' if any(k in f for k in VOL) else None
        if c and not any(x['c'] == c for x in e['fields']): e['fields'].append({'c': c, 'g': 'ana', 'k': 'volmL', 'u': 'mL', 'lab': '시료 용액의 최종 부피 V', 'pol': 'constant'}); n += 1
    return n
