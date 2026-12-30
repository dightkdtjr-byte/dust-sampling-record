# 검증 방식 28: 기본정보 넣기 (프로그램) — prefill.js가 내려받은 a.zip(손입력)·b.zip(성적서에서 가져옴)을 엑셀로 확인
#   python3 -I prefill_test.py <golden> <master_checked.json> <결과 폴더(p28)>
# 확인: 넣은 칸 값·글자/숫자/날짜 형식, 수식 칸을 건드리지 않았는지, 따라가는 시트·시험기한(다시 계산), 오류 칸 0, 탭색·요약표, 그 밖의 칸이 그대로인지
import sys, os, re, json, glob, zipfile, shutil, subprocess, datetime, warnings
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import prefill_map
warnings.simplefilter('ignore')
golden, master, out = sys.argv[1:4]
HERE = os.path.dirname(os.path.abspath(__file__))
rows = json.load(open(master, encoding='utf8'))
MAP = prefill_map.build(golden, rows)
J = json.load(open(os.path.join(out, 'prefill.json'), encoding='utf8'))
ok = bad = 0
fails = []


def chk(name, cond, detail=''):
    global ok, bad
    if cond:
        ok += 1
    else:
        bad += 1; fails.append(f'{name} {detail}')


def D(iso):
    return datetime.datetime.strptime(iso, '%Y-%m-%d')


def unpack(z):   # 내려받은 이름(채취일_물질_사업장_#배출구_시험기록부)을 원래 양식 이름으로 되돌려 확인
    d = os.path.join(out, z[:-4]); shutil.rmtree(d, ignore_errors=True); os.makedirs(d)
    names = []; nm = J['names'][z[0]]
    with zipfile.ZipFile(os.path.join(out, z)) as zz:
        for n in zz.namelist():
            if re.search(r'\.xls[xm]$', n):
                folder, base = n.split('/', 1)
                chk(f'{z} 폴더 이름', folder == nm['folder'], folder); chk(f'{z} 파일 이름', base in nm['map'], base)
                base = nm['map'].get(base, base)
                open(os.path.join(d, base), 'wb').write(zz.read(n)); names.append(base)
    subprocess.run(['bash', os.path.join(HERE, 'lo.sh'), d], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return d, sorted(names)


sys.path.insert(0, HERE); import due_day
def workday(d, n):   # 엑셀 WORKDAY (공휴일 = due_day.DAYS)
    step = 1 if n >= 0 else -1
    while n:
        d += datetime.timedelta(days=step)
        if d.weekday() < 5 and d.isoformat()[:10] not in due_day.DAYS:
            n -= step
    return d


def sheet_xml(path, sheet):
    z = zipfile.ZipFile(path); wb = z.read('xl/workbook.xml').decode(); rels = z.read('xl/_rels/workbook.xml.rels').decode()
    esc = sheet.replace('&', '&amp;')
    rid = re.search(r'<sheet[^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(esc), wb).group(1)
    t = re.search(r'<Relationship[^>]*Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or re.search(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
    return z.read('xl/' + re.sub(r'^/?xl/', '', t.group(1))).decode()


def cells(x):
    return {m.group(1): nocache(m.group(0)) for m in re.finditer(r'<c r="([A-Z]+\d+)"(?:\s[^>]*?)?(?:/>|>(?:(?!<c[\s>]).)*?</c>)', x, re.S)}


def nocache(c):   # v2.5: 내려받기가 결과 칸 저장값(<v>)을 새로 계산해 씀 → 수식 칸은 수식·서식만 견줌 (저장값은 entry_lo 시험이 리브레오피스와 견줌)
    if '<f' not in c:
        return c
    return re.sub(r'<v(?:\s[^>]*)?>[^<]*</v>|<v/>', '', re.sub(r'\st="(?:str|n|b|e)"', '', c))


def check(tag, d, names, info, expect_files):
    S = info['sample'] or info['receipt']; R = info['receipt'] or info['sample']
    target = ' '.join(x for x in [info['site'].strip(), info['stack'].strip()] if x)
    chk(f'{tag} 파일 목록', names == sorted(expect_files), f'{names}')
    errs = subprocess.run([sys.executable, '-I', os.path.join(HERE, 'errs.py'), os.path.join(d, 'lo')], capture_output=True, text=True).stdout
    for line in errs.splitlines():
        m = re.search(r'오류 칸 (\d+)', line)
        if m:
            chk(f'{tag} 오류 칸 0 {line.split()[0]}', m.group(1) == '0', line[:200])
    for f in names:
        mp = MAP[f]; src = os.path.join(d, f)
        wb = openpyxl.load_workbook(src, keep_vba=f.endswith('m'))                # 내려받은 그대로 (수식)
        lo = openpyxl.load_workbook(os.path.join(d, 'lo', os.path.splitext(f)[0] + '.xlsx'), data_only=True)   # 다시 계산한 값
        g = openpyxl.load_workbook(os.path.join(golden, f), keep_vba=f.endswith('m'))
        touched = {}                                                                 # 시트 → 쓴 칸
        for sh, c in mp['sheets'].items():
            t = touched.setdefault(sh, set())
            ws, wl = wb[sh], lo[sh]
            if info['client'].strip() and not c['client']['formula']:
                chk(f'{tag} {f} {sh} 의뢰기관', ws[c['client']['cell']].value == info['client'].strip(), repr(ws[c['client']['cell']].value)); t.add(c['client']['cell'])
            if target and 'target' in c:
                if not c['target']['formula']:
                    chk(f'{tag} {f} {sh} 측정대상(글자)', ws[c['target']['cell']].value == target and ws[c['target']['cell']].data_type in ('s', 'inlineStr'), repr(ws[c['target']['cell']].value)); t.add(c['target']['cell'])
                chk(f'{tag} {f} {sh} 측정대상(계산값)', str(wl[c['target']['cell']].value) == target, repr(wl[c['target']['cell']].value))
            if S:
                sm, rc = c.get('sample'), c.get('receipt')
                if sm:
                    chk(f'{tag} {f} {sh} 채취일', wl[sm['cell']].value == D(S), f"{wl[sm['cell']].value}")
                    chk(f'{tag} {f} {sh} 채취일 날짜 서식', ws[sm['cell']].number_format == g[sh][sm['cell']].number_format and ws[sm['cell']].style_id == g[sh][sm['cell']].style_id)
                    if S == R or not sm['formula'] or not sm.get('follows'):
                        if sm['formula']:
                            chk(f'{tag} {f} {sh} 채취일 수식 그대로', ws[sm['cell']].value == g[sh][sm['cell']].value, repr(ws[sm['cell']].value))
                        else:
                            t.add(sm['cell'])
                    else:
                        t.add(sm['cell'])
                if rc and 'text' not in rc:
                    chk(f'{tag} {f} {sh} 인수일', wl[rc['cell']].value == D(R), f"{wl[rc['cell']].value}")
                    if rc['formula'] and (S == R or not rc.get('follows')):
                        chk(f'{tag} {f} {sh} 인수일 수식 그대로', ws[rc['cell']].value == g[sh][rc['cell']].value)
                    else:
                        t.add(rc['cell'])
                elif rc:
                    chk(f'{tag} {f} {sh} 인수일 글자 그대로', ws[rc['cell']].value == rc['text'])
            an = c.get('analysis')
            if info['analysis'] and an and 'text' not in an and not an['formula']:
                chk(f'{tag} {f} {sh} 분석일자', wl[an['cell']].value == D(info['analysis']), f"{wl[an['cell']].value}"); t.add(an['cell'])
            # v3.0: 담당 칸은 비움 · 기술책임자는 이름만 띄우지 않고 (양식의 「오 설 록 (인)」 → 「오설록」)
            if 'tester' in c and not c['tester']['formula']:
                chk(f'{tag} {f} {sh} 담당 칸 비움', wl[c['tester']['cell']].value in (None, ''), repr(wl[c['tester']['cell']].value)); t.add(c['tester']['cell'])
            if 'manager' in c:
                if info.get('manager', '').strip():
                    nm = re.sub(r'\s*\(\s*인\s*\)$', '', info['manager'].strip()).strip(); cc = re.sub(r'\s+', '', nm)
                    exp = cc if re.fullmatch(r'[가-힣]{2,5}', cc) else nm
                    chk(f'{tag} {f} {sh} 서명 manager(계산값)', str(wl[c['manager']['cell']].value) == exp, repr(wl[c['manager']['cell']].value))
                else:
                    chk(f'{tag} {f} {sh} 기술책임자 이름 띄우지 않음', ' ' not in str(wl[c['manager']['cell']].value or ''), repr(wl[c['manager']['cell']].value))
                if not c['manager']['formula']:
                    t.add(c['manager']['cell'])
            if 'hour' in c:   # 비우면 17시
                hx = int(info['hour']) if str(info['hour']).strip() != '' else 17
                chk(f'{tag} {f} {sh} 인수 시각', ws[c['hour']['cell']].value == hx and ws[c['hour']['cell']].data_type == 'n', repr(ws[c['hour']['cell']].value)); t.add(c['hour']['cell'])
            # 시험기한: WORKDAY(인수일, 13시 전이면 기간-1) — 다시 계산한 값
            for row in ws.iter_rows(min_row=6, max_row=8, max_col=12):
                for cc in row:
                    if isinstance(cc.value, str) and 'WORKDAY(' in cc.value and S and 'hour' in c and rc and 'text' not in rc:
                        m = re.match(r'=(?:IF\(D6="","",)?WORKDAY\(([A-Z]+)(\d+)-IF\(([A-Z]+\d+)<13,1,0\),([A-Z]+\d+),', cc.value)
                        if not m:
                            continue
                        hr = wl[m.group(3)].value; days = wl[m.group(4)].value
                        exp = workday(D(R) - datetime.timedelta(days=1 if hr is not None and hr < 13 else 0), days)
                        chk(f'{tag} {f} {sh} 시험기한', wl[cc.coordinate].value == exp, f'{wl[cc.coordinate].value} != {exp}')
        for r in [x for x in rows if x['file'] == f]:
            pi = mp['permit'].get(str(r['row'])); v = info['permit'].get(f"{f}|{r['row']}")
            if not pi:
                continue
            c = wb[pi['sheet']][pi['cell']]
            if v is None or pi['formula']:
                chk(f'{tag} {f} {r["item"]} 허가배출기준 그대로', c.value == g[pi['sheet']][pi['cell']].value, repr(c.value)); continue
            t = v.strip(); plain = re.fullmatch(r'\d+(\.\d+)?', t)
            if plain and pi.get('dec') is not None and len((t.split('.') + [''])[1]) > pi['dec']:
                plain = None                                                # 서식보다 소수 자리가 많으면 글자로
            exp = float(t) if plain else re.sub(r'\s*\)$', ')', re.sub(r'\s*\(\s*', '(', t))
            chk(f'{tag} {f} {r["item"]} 허가배출기준', (c.value == exp and c.data_type == 'n') if plain else (c.value == exp and c.data_type != 'n'), f'{c.value!r} != {exp!r}')
            touched.setdefault(pi['sheet'], set()).add(pi['cell'])
            # 결과 칸이 오류 없이 계산되고, 표준산소가 있으면 산소 보정 쪽으로 감 (실측산소가 비면 "실측산소 입력")
            res = lo[r['sheet']][r['result'].split(', ')[0]].value
            chk(f'{tag} {f} {r["item"]} 결과 칸 계산', res is not None and not str(res).startswith('#'), repr(res))
        # 탭색·요약표
        tb = mp['tabs']; sel = info['sel'].get(f)
        for ws in wb.worksheets:
            tc = ws.sheet_properties.tabColor; gc = g[ws.title].sheet_properties.tabColor
            sub = tb and next((x for x in tb['sheets'] if x['sheet'] == ws.title), None)
            if sub and sel is not None:
                chk(f'{tag} {f} {ws.title} 탭색', (tc.rgb == tb['color']) if sub['row'] in sel else tc is None, f'{tc and tc.rgb}')
            else:
                chk(f'{tag} {f} {ws.title} 탭색 그대로', (tc and tc.rgb) == (gc and gc.rgb))
        if tb and sel is not None:
            ws = wb[tb['summary']]; on = [x['sheet'] for x in tb['sheets'] if x['row'] in sel]
            lab = {x['sheet']: x.get('label') or x['sheet'] for x in tb['sheets']}
            every = [lab[n] for n in on] + [lab[x['sheet']] for x in tb['sheets'] if x['row'] not in sel]      # 고르지 않은 물질은 숨긴 줄에 이름만 (양식에 적힌 꼴)
            for i in range(tb['first'], tb['last'] + 1):
                exp = every[i - tb['first']] if i - tb['first'] < len(every) else None
                chk(f'{tag} {f} 요약표 A{i}', ws[f'A{i}'].value == exp, repr(ws[f'A{i}'].value))
                chk(f'{tag} {f} 요약표 {i}행 숨김', bool(ws.row_dimensions[i].hidden) == (i - tb['first'] >= len(on)))
                touched.setdefault(tb['summary'], set()).add(f'A{i}')
            x = sheet_xml(src, tb['summary'])
            chk(f'{tag} {f} sheetPr 맨 앞', all(re.search(r'<worksheet\b[^>]*>\s*<sheetPr', sheet_xml(src, s['sheet'])) for s in tb['sheets']))
            chk(f'{tag} {f} tabColor가 sheetPr 첫 요소', all(re.search(r'<sheetPr\b[^>]*>\s*<tabColor', sheet_xml(src, s['sheet'])) for s in tb['sheets'] if s['row'] in sel))
            # 요약표의 결과 칸이 고른 물질 것으로 계산됨 (INDIRECT)
            wl = lo[tb['summary']]
            for i, name in enumerate(on):
                vals = [c.value for c in wl[tb['first'] + i] if c.value is not None]
                chk(f'{tag} {f} 요약표 {name} 줄 계산', vals and vals[0] == lab[name] and not any(str(v).startswith(('#', 'Err')) for v in vals), repr(vals)[:120])
        # 써 넣은 칸도 서식(s=)은 원본 그대로 (요약표 줄은 옮긴 물질 줄의 서식)
        for sh, tt in touched.items():
            a, b = cells(sheet_xml(src, sh)), cells(sheet_xml(os.path.join(golden, f), sh))
            sid = lambda x: (re.search(r'\ss="(\d+)"', x or '') or [None, '0'])[1]
            moved = tb and sel is not None and sh == tb['summary']
            for ref in tt:
                if moved and re.fullmatch(r'A\d+', ref):
                    continue
                chk(f'{tag} {f} {sh}!{ref} 서식 그대로', sid(a.get(ref)) == sid(b.get(ref)), f'{sid(a.get(ref))} != {sid(b.get(ref))}')
        if tb and sel is not None:
            a = cells(sheet_xml(src, tb['summary'])); every_ = [x for x in tb['sheets'] if x['row'] in sel] + [x for x in tb['sheets'] if x['row'] not in sel]
            for i, x in enumerate(every_):
                # 겉 테두리: 보이는 끝 줄은 굵은 밑선 모양(end, form_frame.summary 가 만든 칸 지도에만 있음), 나머지는 가운데 줄 모양(style)
                for col, st in ((i == len([y for y in tb['sheets'] if y['row'] in sel]) - 1 and x.get('end')) or x.get('style') or {}).items():
                    got = (re.search(r'\ss="(\d+)"', a.get(f'{col}{tb["first"] + i}', '')) or [None, '0'])[1]
                    chk(f'{tag} {f} 요약표 {col}{tb["first"] + i} 서식 = {x["sheet"]} 줄', got == st, f'{got} != {st}')
            # 범위 밖 줄은 숨김·글자 그대로
            gs, ws_ = g[tb['summary']], wb[tb['summary']]
            for i in list(range(max(1, tb['first'] - 3), tb['first'])) + list(range(tb['last'] + 1, tb['last'] + 4)):
                chk(f'{tag} {f} 요약표 범위 밖 {i}행', bool(ws_.row_dimensions[i].hidden) == bool(gs.row_dimensions[i].hidden) and ws_[f'A{i}'].value == gs[f'A{i}'].value)
        # 그 밖의 칸은 원본 XML과 글자 하나 다르지 않음 (탭색·줄 숨김 속성 빼고)
        for ws in wb.worksheets:
            a, b = sheet_xml(src, ws.title), sheet_xml(os.path.join(golden, f), ws.title)
            if ws.title == '기준':
                continue
            ca, cb = cells(a), cells(b); t = touched.get(ws.title, set())
            if tb and sel is not None and ws.title == tb['summary']:   # 요약표 줄: 옮긴 물질 줄의 서식(s=)은 위 「요약표 … 서식」에서 확인했으니 서식만 빼고 비교
                nos = lambda v: re.sub(r'\ss="\d+"', '', v or '')
                rows_ = range(tb['first'], tb['last'] + 1)
                for k in list(ca):
                    if int(re.sub(r'[A-Z]+', '', k)) in rows_ and nos(ca.get(k)) == nos(cb.get(k)):
                        ca[k] = cb.get(k)
            diff = sorted(k for k in set(ca) | set(cb) if ca.get(k) != cb.get(k) and k not in t)
            chk(f'{tag} {f} {ws.title} 다른 칸 그대로', not diff, f'{diff[:8]}')
            strip = lambda x: re.sub(r'<c r="[A-Z]+\d+"(?:\s[^>]*?)?(?:/>|>(?:(?!<c[\s>]).)*?</c>)', '', re.sub(r'<tabColor[^>]*/>|\shidden="1"', '', x), flags=re.S)
            if not (tb and sel is not None and ws.title in [tb['summary']] + [x['sheet'] for x in tb['sheets']]):
                chk(f'{tag} {f} {ws.title} 칸 밖 XML 그대로', re.sub(r'<c [^>]*?/?>.*?', '', a) == re.sub(r'<c [^>]*?/?>.*?', '', b) or strip(a) == strip(b))
            else:
                chk(f'{tag} {f} {ws.title} 칸 밖 XML 그대로(탭색·숨김 빼고)', strip(a).replace('<sheetPr></sheetPr>', '') == strip(b).replace('<sheetPr></sheetPr>', ''))


# 화면 쪽
chk('브라우저 오류 0', not J['errors'], str(J['errors'])[:200])
chk('허가증 인식 들어 있음', J['hasParser'] is True)
chk('성적서 저장소를 열지 않음', 'report-store' not in (J['dbAfter'] or []), str(J['dbAfter']))
E = J['E']
chk('E PDF 허가증 읽기: 배출구 2개', [s[0] for s in E['stacks']] == ['#C07', '#C08'], str(E['stacks']))
chk('E 기준 값', E['stacks'][0][1] == ['dust=8(12)', 'cs2=7(12)', 'benzene=3'], str(E['stacks'][0][1]))
chk('E 읽은 허가증 저장·다시 열어도 남음', E['stored'] and E['reloaded'] == 2); chk('E 허가증 지우기', E['forgot'] is True)
EI = E['info']; chk('E 넣기: 사업장·배출구·기준', EI['site'] == '라마바산업(주)' and EI['stack'] == '#C07' and EI['permit'].get('시험기록부_CS2.xlsx|2') == '7(12)' and EI['sel'] == {'시험기록부_VOCs.xlsm': ['2']}, str(EI)[:300])
P0 = J['P0']; chk('기간 직접 고르기 (첫 기간)', P0['permit'].get('시험기록부_먼지.xlsx|2') == '10(12)' and '기준 ~26.8' in P0['src'], P0['src'])
A_ = J['A']; chk('A 파일 이름 형식', '261201_이황화탄소_다라마(주)_#0330_시험기록부.xlsx' in J['names']['a']['map'], str(list(J['names']['a']['map'])[:2]))
chk('B 폴더 이름 형식', J['names']['b']['folder'] == '261120_(주)가나다_#A1_시험기록부', J['names']['b']['folder'])
chk('D 채취일 없으면 인수일로 이름', J['names']['d']['folder'] == '261204_시험기록부', J['names']['d']['folder'])
chk('탭 선택 처음 값 = 양식 탭색', J['tabsDefault'] == [True, False, True, True, True, False, False])
chk('HTML 글자로만 (허가증 이름·배출구·단위)', J['xss'] == 0)
chk('허가번호 제…호 한 번만', '제2026-12호' in J['permitLabel'] and '제제' not in J['permitLabel'])
chk('틀린 허가배출기준이면 내려받지 않음', J['blockedBadLimit'] is True)
chk('분석 항목 고른 뒤 초점 유지', J['focusKept'] is not None)
chk('좁은 화면 넘침 없음', J['overflow375'] <= 0); chk('지우기', J['cleared'] is True); chk('다른 쪽 다녀와도 값 유지', J['homeKeeps'] == '다라마(주)')
B, C = J['B'], J['C']
P = lambda i, f, row: i['permit'].get(f'시험기록부_{f}|{row}')
chk('B 성적서 값: 기간 2의 기준', P(B, '먼지.xlsx', 2) == '8(12)' and P(B, '암모니아.xlsx', 2) == '16(12)' and P(B, '수은화합물.xlsx', 2) == '0.04(12)')
chk('B % 뺌', P(B, 'SOx, CO, NOx.xlsx', 2) == '20 (12)'); chk('B TMS로 읽은 물질도 넣음 (v2.8)', P(B, 'SOx, CO, NOx.xlsx', 3) == '40(12)')
chk('B 이름으로 맞춤 (납 및 그 화합물)', P(B, '중금속.xlsm', 3) == '0.4(12)'); chk('B 크롬 → 크로뮴', P(B, '중금속.xlsm', 5) == '0.1')
chk('B 단위 바꿈 mg → ng', P(B, 'PAHs.xlsx', 2) == '50000'); chk('B 단위 바꿈 ppb → ppm (표준산소 괄호 유지)', P(B, 'CS2.xlsx', 2) == '8(12)')
chk('B 먼저 넣은 의뢰기관 그대로', B['client'] == '시험용 의뢰기관 $1 & <과>')
chk('C 허가증만: TMS로 읽은 물질도 넣음 (v2.8)', P(C, 'SOx, CO, NOx.xlsx', 3) == '40(12)')
chk('B·C 담당·인수 시각 그대로', B['tester'] == C['tester'] == '' and B['hour'] == '9')
chk('B 쉼표 숫자', P(B, '총탄화수소.xlsx', 2) == '1,000'); chk('B 해당없음 그대로', P(B, '황화수소.xlsx', 2) == '해당없음')
chk('B 분석 항목', B['sel'] == {'시험기록부_중금속.xlsm': ['5', '3'], '시험기록부_VOCs.xlsm': ['2', '13']})
chk('B 날짜', (B['sample'], B['receipt'], B['analysis']) == ('2026-11-20', '2026-11-21', '2026-11-23'))
chk('B 기록부 없는 물질 알림', any('악취' in n for n in B['notes'])); chk('B 기록부 11종', len(J['permitFiles']) == 11)
chk('C 허가증만: 날짜 빈칸·마지막 기간', C['sample'] == '' and P(C, '먼지.xlsx', 2) == '8(12)' and C['client'] == '수도권대기환경청 대기총량과')
# 엑셀 쪽
da, na = unpack('a.zip'); check('A', da, na, J['A'], list(MAP))
db, nb = unpack('b.zip'); check('B', db, nb, B, J['permitFiles'])
D_ = J['D']; chk('D 인수일만', D_['receipt'] == '2026-12-04' and D_['sample'] == '')
dd, nd = unpack('d.zip'); check('D', dd, nd, D_, list(MAP))
# 따로 정한 칸 (지도와 별개로): 지도가 칸을 잃어도 걸리게
FIX = {'시험기록부_CS2.xlsx': ('시험기록부-이황화탄소', {'D4': 'client', 'D5': 'target', 'D6': 'receipt', 'E6': 'hour', 'D7': 'analysis', 'I2': 'tester', 'J2': 'manager'}),
       '시험기록부_황화수소.xlsx': ('시험기록부', {'J6': 'sample', 'F6': 'hour', 'I2': 'tester', 'K2': 'manager', 'J17': 'permit'}),
       '시험기록부_암모니아.xlsx': ('시험기록부 (H2O2)', {'D6': 'receipt', 'F6': 'hour', 'I2': 'tester', 'K2': 'manager', 'K17': 'permit'})}
for f, (sh, cs) in FIX.items():
    e = MAP[f]['sheets'][sh]
    for ref, k in cs.items():
        got = MAP[f]['permit']['2']['cell'] if k == 'permit' else (e.get(k) or {}).get('cell')
        chk(f'지도 {f} {sh} {k}', got == ref, f'{got}')
wa = openpyxl.load_workbook(os.path.join(da, '시험기록부_CS2.xlsx'))['시험기록부-이황화탄소']
chk('A 숫자 모양 의뢰기관은 글자로', wa['D4'].value == '0123' and wa['D4'].data_type == 's')
chk('A 담당 칸 비움 · 기술책임자 이름만 붙여서', wa['I2'].value in (None, '') and wa['J2'].value == '박책임', repr((wa['I2'].value, wa['J2'].value)))
wd = openpyxl.load_workbook(os.path.join(da, '시험기록부_먼지.xlsx'))['시험기록부']
chk('A 먼지 7.5 (정수 서식 칸) 글자로 그대로', wd['I14'].value == '7.5' and wd['I14'].data_type == 's', repr(wd['I14'].value))
ld = openpyxl.load_workbook(os.path.join(dd, 'lo', '시험기록부_CS2.xlsx'), data_only=True)['시험기록부-이황화탄소']
chk('D 13시: 시험기한 = 인수일 + 시험검사기간(근무일, 13시 이후라 그대로)', ld['E6'].value == 13 and ld['I7'].value == workday(D('2026-12-04'), int(ld['H7'].value)), f"{ld['I7'].value} 기간 {ld['H7'].value}")
for x in fails[:40]:
    print('틀림:', x)
print(f'기본정보 넣기 시험: {ok + bad}건 중 맞음 {ok}, 틀림 {bad}')
