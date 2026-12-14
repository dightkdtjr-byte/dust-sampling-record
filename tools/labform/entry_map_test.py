# entry_map.py 의 빌드 검사(NEED 1~9)가 틀린 지도를 정말 막는지 시험한다.
#   python3 -I entry_map_test.py <golden 폴더> <master_checked.json> <maps 폴더>
# 지도(회사 양식 예시 값)는 work/maps 에 있고, 이 시험은 그 사본을 메모리에서 하나씩 망가뜨려 본다 (파일에 쓰지 않음).
import os, sys, json, copy, glob, tempfile, warnings
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import entry_map as EM
import prefill_map
import openpyxl

golden, master, maps = sys.argv[1:4]
warnings.simplefilter('ignore')
rows = json.load(open(master, encoding='utf8'))
rules = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'entry_rules.json'), encoding='utf8'))
INFO = prefill_map.build(golden, rows)
M = {os.path.splitext(os.path.basename(p))[0]: json.load(open(p, encoding='utf8')) for p in glob.glob(os.path.join(maps, '*.json'))}
ok = bad = 0


def run(f, m, R=None):
    """기록부 f 를 지도 m 으로 만들어 본다 → 오류 목록"""
    E, err, _ = EM.build_file(f, os.path.join(golden, f), m, R if R is not None else rules.get('files', {}).get(f, {}), rows, INFO.get(f), rules)
    return err


def expect(name, f, mutate, word, rmut=None):
    global ok, bad
    m = copy.deepcopy(M[os.path.splitext(f)[0]])
    mutate(m)
    R = copy.deepcopy(rules.get('files', {}).get(f, {}))
    if rmut:
        rmut(R)
    err = run(f, m, R)
    hit = [e for e in err if word in e]
    if hit:
        ok += 1; print(f'  막힘  {name}: {hit[0][:110]}')
    else:
        bad += 1; print(f'  !! 안 막힘 {name}: {err[:2]}')


# 기준: 고치지 않은 지도는 통과
files = sorted(os.path.basename(p) for p in glob.glob(os.path.join(golden, '*.xls*')))
small = min((f for f in files if M.get(os.path.splitext(f)[0], {}).get('sampling_inputs')), key=lambda f: os.path.getsize(os.path.join(golden, f)))
region = next(f for f in files if (M[os.path.splitext(f)[0]].get('raw') or {}).get('mode') == 'region')
base = run(small, copy.deepcopy(M[os.path.splitext(small)[0]]))
print(f'기준 지도 ({small}): 오류 {len(base)}'); bad += bool(base)
m0 = M[os.path.splitext(small)[0]]
res0 = m0['results'][0]
samp0 = m0['sampling_inputs'][0]['cell']

expect('입력 칸이 수식 (NEED 2)', small, lambda m: m['sampling_inputs'].append({'cell': res0['display_cell'], 'kind': 'meter_temp_C', 'unit': '℃', 'feeds': [2]}), '입력 칸이 수식')
expect('결과 칸이 수식이 아님 (NEED 3)', small, lambda m: m['results'][0].update(final_numeric_cell=samp0), '결과 칸이 수식이 아님')
expect('결과 줄 빠짐 (NEED 6)', small, lambda m: m.update(results=[]), '결과 칸이 0개')
expect('없는 시트 (NEED 1)', small, lambda m: m['sampling_inputs'].append({'cell': '없는시트!A1', 'kind': 'meter_temp_C', 'unit': '℃', 'feeds': [2]}), '칸 주소를 못 읽음')
expect('최소 입력 칸이 숨음 (NEED 8)', small, lambda m: m['minimal_input_set'].append(samp0.split('!')[0] + '!ZZ999'), '최소 입력 칸이 값 넣기에 없음')
def leak(m):
    ex = set(); EM.collect_examples(m, ex); word = sorted(ex)[0]
    m['manual_analytic_inputs'].append({'cell': samp0.split('!')[0] + '!ZZ998', 'label': word, 'kind': 'dilution', 'unit': '', 'feeds': [2]})
expect('예시 글이 이름표로 (NEED 9)', small, leak, '예시 글')
def raw_formula(m):   # 기기 자료 자리를 결과 칸(수식) 위로 옮김
    sh, ref = m['results'][0]['display_cell'].split('!')
    m['raw'].update(extent=f'{ref}:{ref}', anchor=ref, sheet=sh, extent_notes='')
expect('기기 자료 자리에 수식 (NEED 5)', region, raw_formula, '기기 자료 자리에 수식')

# NEED 1: 엑셀 끝을 넘는 주소는 빌드 오류 메시지로 (파이썬 오류로 죽지 않음)
expect('엑셀 끝 밖 주소 (NEED 1)', small, lambda m: m['sampling_inputs'][0].update(cell=samp0.split('!')[0] + '!A1048577'), '칸 주소를 못 읽음')
# NEED 10: 지도 칸이 실제 계산과 이어져 있는지
Bs = EM.Book(os.path.join(golden, small))
s_, r_, c_ = Bs.refs(samp0)[0][:3]
far = EM.addr(s_, Bs.wb[s_].max_row + 40, c_)                 # 시트 끝 아래 빈칸
fed = next(i for i, x in enumerate(m0['sampling_inputs']) if EM.feeds_any(x))
expect('채취 칸이 빈칸으로 밀림 (NEED 10)', small, lambda m: m['sampling_inputs'][fed].update(cell=far), '결과 계산에 안 쓰임')
ana = next((i for i, x in enumerate(m0['manual_analytic_inputs']) if EM.feeds_any(x)), None)
if ana is not None:
    expect('분석 칸이 빈칸으로 밀림 (NEED 10)', small, lambda m: m['manual_analytic_inputs'][ana].update(cell=far, cells=[far]), '결과 계산에 안 쓰임')
expect('calc 가 표시 칸으로 (NEED 10)', small, lambda m: m['results'][0].update(calc_numeric_cell=res0['display_cell'], calc_numeric_cell_no_o2=None), 'final 칸')
calc0 = res0.get('calc_numeric_cell_no_o2') or res0['calc_numeric_cell']
expect('final 이 최종 자릿수 칸이 아님 (NEED 10)', small, lambda m: m['results'][0].update(final_numeric_cell=calc0.split(' ')[0] if '(' in calc0 else calc0), '최종 자릿수')
# 판정 자릿수로 반올림한 옆 칸 (기준 K열): 어느 기록부에든 있으면 그 칸으로
def judge_cell():
    for f in files:
        mm = M.get(os.path.splitext(f)[0])
        if not mm or not mm.get('results'):
            continue
        B = EM.Book(os.path.join(golden, f)); hdr = {c.value: c.column for c in B.wb['기준'][1]} if '기준' in B.names else {}
        for i, x in enumerate(mm['results']):
            sh = x['final_numeric_cell'].rsplit('!', 1)[0]
            for (s, r, c, fx) in B.formulas():
                if s == sh and 'ROUND(' in fx and any(b[0] == '기준' and b[2] == hdr.get('판정 자릿수') and b[1] == int(x['row']) for b in B.refs(EM.STRIP.sub('""', fx), sheet=s, carry=False) or []) \
                        and EM.addr(s, r, c) != x['final_numeric_cell']:
                    return f, i, EM.addr(s, r, c)
    return None
jc = judge_cell()
if jc:   # 판정 자릿수 칸은 같은 식의 최종 자릿수 칸(표시값)으로 고쳐 씀 (빌드는 알림만)
    f_, i_, cell_ = jc
    m = copy.deepcopy(M[os.path.splitext(f_)[0]]); want = m['results'][i_]['final_numeric_cell']
    m['results'][i_]['final_numeric_cell'] = cell_
    EM.NOTES.clear()
    E, err, _ = EM.build_file(f_, os.path.join(golden, f_), m, rules.get('files', {}).get(f_, {}), rows, INFO.get(f_), rules)
    got = E['results'][i_]['final']
    good = not err and got != cell_ and any('판정 자릿수 칸' in x for x in EM.NOTES)
    EM.NOTES.clear()
    ok += good; bad += not good
    print(f'  {"맞음" if good else "!! 틀림"} final 이 판정 자릿수 칸이면 표시값 칸으로 고침 (NEED 10): {cell_} → {got}, 오류 {len(err)}')
# NEED 9: 이름표가 입력 칸의 양식 값(예시 값)이거나 숫자뿐
def tval_label(R):
    for x in m0['sampling_inputs']:
        b = Bs.refs(x['cell'])[0]; v = Bs.wb[b[0]].cell(b[1], b[2]).value
        if v is not None and not Bs.formula(*b[:3]):
            R.setdefault('labels', {})[EM.box_str(b)] = str(v); return
expect('이름표가 예시 값 (NEED 9)', small, lambda m: None, '이름표가 예시 값', tval_label)
expect('이름표가 숫자뿐 (NEED 9)', small, lambda m: None, '이름표가 예시 값', lambda R: R.setdefault('labels', {}).update({EM.box_str(Bs.refs(samp0)[0]): '12.5'}))

# NEED 7: TODAY 가 결과에 닿는지 — 작은 시험 파일로
d = tempfile.mkdtemp()
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'S'
ws['A1'] = '=TODAY()'; ws['A2'] = '=A1+1'; ws['B1'] = 5; ws['B2'] = '=B1*2'; ws['C1'] = '=INDIRECT("B1")'
p = os.path.join(d, 't.xlsx'); wb.save(p)
B = EM.Book(p)
vol = {(s, r, c) for (s, r, c, fx) in B.formulas() if EM.VOLATILE.search(fx)}
for name, start, want in (('TODAY 이 닿는 결과', 'S!A2', True), ('TODAY 이 안 닿는 결과', 'S!B2', False), ('INDIRECT 는 전체로 봄', 'S!C1', True)):
    hit = EM.cone_hits(B, B.refs(start), vol)
    good = bool(hit) == want
    ok += good; bad += not good
    print(f'  {"맞음" if good else "!! 틀림"} {name} (NEED 7)')
# 시트가 둘: 수식 안 시트 없는 칸은 앞 칸의 시트가 아니라 그 수식의 시트 (엑셀과 같음)
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'S'; wt = wb.create_sheet('T')
ws['A1'] = '=T!B1+C1'; ws['C1'] = '=TODAY()'; wt['B1'] = 1; wt['C1'] = 2
ws['D1'] = '=INDIRECT("\'"&E1&"\'!B2")'; ws['D2'] = '=INDIRECT("\'"&E1&"\'!B3")'; ws['E1'] = 'T'; wt['B2'] = '=NOW()'; wt['B3'] = 5
p2 = os.path.join(d, 't2.xlsx'); wb.save(p2)
B2 = EM.Book(p2)
vol2 = {(s, r, c) for (s, r, c, fx) in B2.formulas() if EM.VOLATILE.search(fx)}
for name, got, want in (('수식 안 시트 없는 칸 = 그 수식의 시트', B2.refs('=T!B1+C1', sheet='S', carry=False), [('T', 1, 2, 1, 2), ('S', 1, 3, 1, 3)]),
                        ('다른 시트 뒤 TODAY 이 닿는 결과', bool(EM.cone_hits(B2, B2.refs('S!A1'), vol2)), True),
                        ("INDIRECT(\"'\"&칸&\"'!B2\") 는 모든 시트의 B2", bool(EM.cone_hits(B2, B2.refs('S!D1'), vol2)), True),
                        ("INDIRECT(\"'\"&칸&\"'!B3\") 는 전체가 아님", bool(EM.cone_hits(B2, B2.refs('S!D2'), vol2)), False)):
    good = got == want
    ok += good; bad += not good
    print(f'  {"맞음" if good else "!! 틀림"} {name} (NEED 7)')
# SP_ROWS (스택파일럿 줄 → 기록부) 검사: 고치지 않은 규칙은 통과, 망가뜨리면 막힘
FILES19 = sorted(f for f in os.listdir(golden) if f.endswith(('.xlsx', '.xlsm')))
def sp_mut(fn):
    R = copy.deepcopy(rules); fn(R['SP_ROWS']); return EM.sp_check(R, FILES19)
for name, errs, want in (('그대로', EM.sp_check(rules, FILES19), ''),
                         ('줄 하나 빠짐', sp_mut(lambda L: L.pop(5)), '빠진 줄'),
                         ('같은 줄 둘', sp_mut(lambda L: L.append(dict(L[0]))), '줄 번호가 이상함'),
                         ('없는 기록부 이름', sp_mut(lambda L: L[0].update(file='시험기록부_없음.xlsx')), '기록부에 없는 파일'),
                         ('kind 틀림', sp_mut(lambda L: L[1].update(kind='liquid')), 'kind 없음'),
                         ('기록부 하나가 어느 줄에도 없음', sp_mut(lambda L: [x.update(file=None) for x in L if x.get('file') == '시험기록부_페놀화합물.xlsx']), '줄이 없는 기록부')):
    good = (not errs) if not want else any(want in e for e in errs)
    ok += good; bad += not good
    print(f'  {"맞음" if good else "!! 틀림"} SP_ROWS {name}{": " + errs[0][:80] if errs and not good else ""}')
print(f'entry_map 검사 시험: 맞음 {ok}, 틀림 {bad}')
sys.exit(1 if bad else 0)
