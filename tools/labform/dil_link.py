# 희석배수가 적힌 자리마다 결과에 닿게 (중금속은 metal_dil.py)
#   ① CS2·이황화메틸: 기기 표 옆 「희석배수」 칸(W16:W21, T16:T21)이 어디에도 이어지지 않던 것 → 인쇄 표의 희석배수(G32:G37) 한 곳에만 넣고, 위 칸은 그 값을 보여 줌 (넣는 곳이 둘이면 한쪽만 고쳐 다시 어긋남)
#   ② 황화수소·사이안화수소·암모니아: 인쇄 표의 시료 질량(부피)이 희석배수를 이미 곱한 값인데 옆에 희석배수가 또 있어 안 곱한 것처럼 보임 → 곱하기 전 값 (평균·결과는 그대로: 질량 × 희석배수의 평균 = 평균 질량)
#   ③ 인쇄 표의 희석배수(계산과정을 보여 주는 칸)에 값을 덮어쓰면 결과에 안 들어감 → 엑셀이 막고 넣을 자리를 알림. 넣는 칸은 1 이상 숫자만 (1:10 은 엑셀이 시각 0.0486 으로 바꿈)
#   ④ 염화수소·브로민·플루오린: 「시료 용액의 최종 부피 V」 칸을 고쳐도 식에는 100 이 박혀 있던 것 → 칸을 씀 (비면 100)
#   ⑤ 반복 시료 세 칸 가운데 첫 칸에만 넣으면 평균에서 4배((10+1+1)/3)만 되던 것 → 둘째·셋째 칸은 첫 칸을 따라감 (시료마다 다르면 그 칸에 숫자를 덮어씀)
#   ⑥ VOCs: 희석배수는 200 ÷ 주입량. 첫 주입량을 나머지가 따라가고, 희석배수 칸에 직접 쓰면 넣을 자리를 알림
#   ⑦ 현장바탕도 시료와 같은 배수: 바탕 희석배수 칸이 있으면 시료 첫 칸을 따라가고(다르면 숫자를 덮어씀), 없는 양식(염화수소·브로민·플루오린·중금속)은 (a − b) 전체에 곱함. 바탕이 0 이 아닐 때 10배를 넣으면 14배·262배가 되던 것
#   ⑧ 부피·분취량·부피 비가 식에 숫자로 박혀(×10, ×20, ×25) 칸을 고쳐도 결과가 그대로이던 것 (페놀·사이안화수소·암모니아·황화수소) → 칸을 씀. 바탕 용액의 부피는 시료를 따라감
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
GROUP = 3      # 반복 세 번: 첫 칸을 나머지가 따라감
FOLLOW = [k for k in INPUT if k != '중금속']
VOCS = ('type="decimal" operator="between"', '0.000001', '200', '주입량', '0보다 크고 200 이하인 숫자(mL)를 넣습니다. 10배로 희석했으면 20')
VOCS_SHOW = OFF('희석배수는 200 ÷ 주입량으로 계산됩니다. 10배로 희석했으면 아래 표의 주입량(M53)에 20을 넣으세요.')
VOL = ('염화수소', '브로민', '플루오린')
BLANK = {'사이안화수소': [('C3', 'C6')], '황화수소': [('C3', 'C6')], '암모니아': [('C4', 'C7'), ('C10', 'C13')], '수은': [('E9', 'E3'), ('E12', 'E6')], 'CS2': [('G32', 'G35')], '이황화메틸': [('G32', 'G35')]}   # 바탕 첫 칸 → 따라갈 시료 첫 칸


BVOL = {'사이안화수소': [('H3', 'G3')], '암모니아': [('H4', 'G4'), ('H10', 'G10')], '페놀': [('D3', 'C3')], '수은': [('H9', 'H3'), ('H12', 'H6')]}   # 바탕 용액의 부피 → 시료 용액의 부피
pos = lambda c, d: f'IF(N({c})>0,{c},{d})'
avg = lambda r, d: f'IF(N(SUM({r}))>0,AVERAGE({r}),{d})'


def subst(x, cells, pairs):   # 식 안의 글자를 바꿈 (없으면 멈춤)
    for c in cells:
        def link(f):
            for a, b in pairs: assert a in f, (c, a, f[:300]); f = f.replace(a, b)
            return f
        x = formula(x, c, link)
    return x


def volumes(k, x):   # 계산과정 시트
    if k == '사이안화수소': x = subst(x, ['O3'], [('(F6-F3)*10/N3', f'(F6*{pos("G3", 250)}/{avg("D6:D8", 25)}-F3*{pos("H3", 250)}/{avg("D3:D5", 25)})/N3')])
    if k == '암모니아':
        for s, b in ((7, 4), (13, 10)): x = subst(x, [f'Q{s}'], [(f'(F{s}-F{b})*25/N{b}', f'(F{s}*{pos(f"G{b}", 250)}/{avg(f"D{s}:D{s + 2}", 10)}-F{b}*{pos(f"H{b}", 250)}/{avg(f"D{b}:D{b + 2}", 10)})/N{b}')])
    if k == '황화수소': x = subst(x, ['O6', 'P3'], [('(E6-E3)*10/L3', f'(E6-E3)*{pos("F3", 10)}/L3')])
    if k == '페놀':
        for r in range(3, 9): x = subst(x, [f'L{r}'], [('*20/$K$3', f'*{pos("$D$3" if r < 6 else "$C$3", 200)}/10/$K$3')])
    for t, s in BVOL.get(k, []): x = follow(x, [s, t])
    return x


def follow(x, cells):   # cells 의 첫 칸을 나머지가 따라감
    for c in cells[1:]: x = formula(x, c, lambda f: f'IF({cells[0]}="","",{cells[0]})')
    return x


def vocs(name, data, log):
    b = Book(data); n = 0
    for sh, _ in b.order:
        x = b.get(sh)
        if '<dataValidations' in x or not re.search(r'<c r="N53"[^>]*><f>200/M53</f>', x): continue
        x = follow(follow(x, rng('M', 53, 61)), ['M53', 'M51', 'M52']); x = formula(x, 'N51', lambda f: '200/M51'); x = formula(x, 'N52', lambda f: '200/M52')
        x = formula(x, 'G32', lambda f: re.sub(r',O51\)$', ',O51*N51)', f)); assert 'O51*N51' in x, sh   # 바탕도 주입량만큼
        b.put(sh, validate(x, [('M51:M61', *VOCS), ('N51:N61 E32:F34', *VOCS_SHOW)])); n += 1
    if n and log is not None: log.append(f'{name}: 주입량(희석배수) 첫 칸을 나머지가 따라감 ({n}장)')
    return b.save() if n else data


def fix(name, data, log=None):
    if re.match('시험기록부_VOCs', name): return vocs(name, data, log)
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
    if k in FOLLOW:
        for sh, sq in INPUT[k]:
            c, r1, r2 = re.fullmatch(r'([A-Z]+)(\d+):[A-Z]+(\d+)', sq).groups(); x = b.get(sh)
            for r in range(int(r1), int(r2) + 1, GROUP): x = follow(x, rng(c, r, r + GROUP - 1))
            for t, s in BLANK.get(k, []): x = follow(x, [s, t])
            b.put(sh, x)
    if k in ('사이안화수소', '암모니아', '황화수소', '페놀', '수은'): b.put('계산과정', volumes(k, b.get('계산과정')))
    if k == '페놀':   # 전체 부피는 계산과정 한 곳에만 넣음
        x = b.get('시험기록부')
        for c, s in (('G21', 'C3'), ('H21', 'D3')): x = formula(x, c, lambda f, s=s: f'IF(계산과정!{s}="","",계산과정!{s})')
        b.put('시험기록부', x)
    if k in VOL:
        v = lambda c: f'*IF(N({c})>0,{c},100))/'
        for sh, cells, a, d in (('계산과정', ('O3', 'P3'), '*100)/N3', v('$G$3') + 'N3'), ('시험기록부', ('J21',), '*100)/I21', v('H21') + 'I21')):
            x = b.get(sh)
            for c in cells:
                def link(f): assert a in f, (k, c, f); return f.replace(a, d)
                x = formula(x, c, link)
            if sh == '계산과정': x = formula(x, 'F3', lambda f: f'IF(ISNUMBER({f}),({f})*({"+".join(dilf(q) for q in ("D3", "D4", "D5"))})/3,{f})')   # 바탕 농도 b 도 같은 배수
            b.put(sh, x)
    rules = {}
    for sh, sq in INPUT[k]: rules.setdefault(sh, []).append((sq, *IN))
    for sh, sq in SHOW.get(k, []): rules.setdefault(sh, []).append((sq, *CALC))
    if k == '페놀': rules['시험기록부'].append(('G21:H21', *OFF('이 칸은 「계산과정」 시트의 부피를 보여 줍니다. 부피는 「계산과정」 시트(C3, D3)에 넣습니다.')))
    if k in SIDE: rules[SIDE[k][0]].append((f'{SIDE[k][1]}16:{SIDE[k][1]}21', *PRINT))
    if k == '중금속': rules['계산과정'].append(('C16', 'type="decimal" operator="greaterThan"', '0', None, '시료 용액의 부피', '0보다 큰 숫자를 넣습니다.'))
    for sh, r in rules.items(): b.put(sh, validate(b.get(sh), r))
    if log is not None: log.append(f'{name}: 희석배수 칸 이음·검사 ({", ".join(rules)})')
    return b.save()


def entry(E):
    """프로그램 입력칸: 시료 용액의 최종 부피 V (엑셀에서 고친 값을 읽고 프로그램에서도 고칠 수 있게)"""
    n = 0
    for f, e in E.items():
        e['record'] = [d for d in e.get('record', []) if not re.match(r'희석배수|주입량', d['lab'])]   # 결과에 안 이어진 희석배수·주입량 칸: 진짜 칸과 섞여 거기에 넣으면 값이 그대로였음
        kb = next((k for k in BVOL if re.match(rf'시험기록부_{k}', f)), None)
        if '페놀' in f: e['fields'] = [d for d in e['fields'] if not re.match(r'시험기록부!(G21|H21)', d['c'])]
        if '암모니아' in f:   # 결과로 보내는 칸: 표준산소가 없으면 빈칸이 되던 보정값 칸 대신, 있든 없든 값이 있는 칸 (예전에는 표준산소 없는 배출구의 결과가 성적서로 안 갔음)
            for r in e['results']: r['calc'] = r['final'][:-2] + '22'
        if '황화수소' in f: e['fields'] = [d for d in e['fields'] if not re.match(r'계산과정!O3', d['c'])]   # 결과를 보여 주는 줄의 「-」: 넣는 칸이 아님
        if 'CS2' in f:
            for d in e['fields']:
                if '주입량' in d['lab']: d['lab'] = '시료 주입량 (기록용)'   # 계산은 희석배수로
        for d in e['fields']:
            if kb and d['k'] == 'volmL': d['bl'] = {'계산과정!' + t: '계산과정!' + s for t, s in BVOL[kb]}
        for d in e['fields']:   # 첫 칸을 따라가는 칸 (화면·엑셀 읽기가 같은 규칙): fol = 묶음 크기, lead = 다른 칸을 따라감
            if d['k'] != 'dil' or '중금속' in f: continue
            if 'VOCs' in f:
                sh, c = d['c'].rsplit('!', 1); d['inj'] = 200; d['u'] = ''; d['lab'] = re.sub(r'^주입량', '희석배수', d['lab'])   # 엑셀 칸은 주입량, 화면에는 희석배수(200 ÷ 주입량)로 보이고 넣음
                if c != 'M53': d['lead'] = sh + '!M53'
                continue
            k = next((k for k in BLANK if re.match(rf'시험기록부_{k}', f)), None); sh = d['c'].rsplit('!', 1)[0]
            if k: d['bl'] = {sh + '!' + t: sh + '!' + s for t, s in BLANK[k]}
            d['fol'] = GROUP; d['lab'] = re.sub(r'\s*fx?$', '', d['lab'])
            if any(q in f for q in SIDE): d['lab'] = ('현장바탕 ' if d['c'].endswith('G32:G34') else '시료 ') + d['lab']   # 이름이 같아 바탕 칸에 넣기 쉽던 것
        if 'VOCs' in f:   # 현장바탕 주입량: 시료를 따라감
            for d in [d for d in e['fields'] if d['k'] == 'dil' and d['c'].endswith('!M53')]:
                if not any(q['c'] == d['c'][:-2] + '51' for q in e['fields']): e['fields'].append({**d, 'c': d['c'][:-2] + '51', 'lab': '현장바탕 희석배수', 'lead': d['c']}); n += 1
        c = '계산과정!C16' if '중금속' in f else '계산과정!G3' if any(k in f for k in VOL) else None
        if c and not any(x['c'] == c for x in e['fields']): e['fields'].append({'c': c, 'g': 'ana', 'k': 'volmL', 'u': 'mL', 'lab': '시료 용액의 최종 부피 V', 'pol': 'constant'}); n += 1
        if c: e['record'] = [d for d in e['record'] if d['c'] != c]   # 같은 칸이 「결과에 안 씀」에도 나오던 것
    return n
