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


def unpack(z):
    d = os.path.join(out, z[:-4]); shutil.rmtree(d, ignore_errors=True); os.makedirs(d)
    names = []
    with zipfile.ZipFile(os.path.join(out, z)) as zz:
        for n in zz.namelist():
            if re.search(r'\.xls[xm]$', n):
                open(os.path.join(d, os.path.basename(n)), 'wb').write(zz.read(n)); names.append(os.path.basename(n))
    subprocess.run(['bash', os.path.join(HERE, 'lo.sh'), d], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return d, sorted(names)


def workday(d, n):   # 엑셀 WORKDAY (공휴일 없음)
    step = 1 if n >= 0 else -1
    while n:
        d += datetime.timedelta(days=step)
        if d.weekday() < 5:
            n -= step
    return d


def sheet_xml(path, sheet):
    z = zipfile.ZipFile(path); wb = z.read('xl/workbook.xml').decode(); rels = z.read('xl/_rels/workbook.xml.rels').decode()
    esc = sheet.replace('&', '&amp;')
    rid = re.search(r'<sheet[^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(esc), wb).group(1)
    t = re.search(r'<Relationship[^>]*Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or re.search(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
    return z.read('xl/' + re.sub(r'^/?xl/', '', t.group(1))).decode()


def cells(x):
    return {m.group(1): m.group(0) for m in re.finditer(r'<c r="([A-Z]+\d+)"(?:\s[^>]*?)?(?:/>|>(?:(?!<c[\s>]).)*?</c>)', x, re.S)}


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
            if info['hour'] != '' and 'hour' in c:
                chk(f'{tag} {f} {sh} 인수 시각', ws[c['hour']['cell']].value == int(info['hour']) and ws[c['hour']['cell']].data_type == 'n', repr(ws[c['hour']['cell']].value)); t.add(c['hour']['cell'])
            # 시험기한: WORKDAY(인수일, 13시 전이면 기간-1) — 다시 계산한 값
            for row in ws.iter_rows(min_row=6, max_row=8, max_col=12):
                for cc in row:
                    if isinstance(cc.value, str) and cc.value.startswith('=WORKDAY(') and S and 'hour' in c and rc and 'text' not in rc:
                        m = re.match(r'=WORKDAY\(\$?([A-Z]+)\$?(\d+),IF\(\$?([A-Z]+\d+)<13,\(?\$?([A-Z]+\d+)-1\)?,\$?([A-Z]+\d+)\)', cc.value)
                        if not m:
                            continue
                        hr = wl[m.group(3)].value; days = wl[m.group(4)].value
                        exp = workday(D(R), days - 1 if hr is not None and hr < 13 else days)
                        chk(f'{tag} {f} {sh} 시험기한', wl[cc.coordinate].value == exp, f'{wl[cc.coordinate].value} != {exp}')
        for r in [x for x in rows if x['file'] == f]:
            pi = mp['permit'].get(str(r['row'])); v = info['permit'].get(f"{f}|{r['row']}")
            if not pi:
                continue
            c = wb[pi['sheet']][pi['cell']]
            if v is None or pi['formula']:
                chk(f'{tag} {f} {r["item"]} 허가배출기준 그대로', c.value == g[pi['sheet']][pi['cell']].value, repr(c.value)); continue
            t = v.strip(); plain = re.fullmatch(r'\d+(\.\d+)?', t)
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
            every = on + [x['sheet'] for x in tb['sheets'] if x['row'] not in sel]      # 고르지 않은 물질은 숨긴 줄에 이름만
            for i in range(tb['first'], tb['last'] + 1):
                exp = every[i - tb['first']] if i - tb['first'] < len(every) else None
                chk(f'{tag} {f} 요약표 A{i}', ws[f'A{i}'].value == exp, repr(ws[f'A{i}'].value))
                chk(f'{tag} {f} 요약표 {i}행 숨김', bool(ws.row_dimensions[i].hidden) == (i - tb['first'] >= len(on)))
                touched.setdefault(tb['summary'], set()).add(f'A{i}')
            x = sheet_xml(src, tb['summary'])
            chk(f'{tag} {f} sheetPr 맨 앞', all(re.search(r'<worksheet\b[^>]*>\s*<sheetPr', sheet_xml(src, s['sheet'])) for s in tb['sheets']))
            # 요약표의 결과 칸이 고른 물질 것으로 계산됨 (INDIRECT)
            wl = lo[tb['summary']]
            for i, name in enumerate(on):
                vals = [c.value for c in wl[tb['first'] + i] if c.value is not None]
                chk(f'{tag} {f} 요약표 {name} 줄 계산', vals and vals[0] == name and not any(str(v).startswith(('#', 'Err')) for v in vals), repr(vals)[:120])
        # 그 밖의 칸은 원본 XML과 글자 하나 다르지 않음 (탭색·줄 숨김 속성 빼고)
        for ws in wb.worksheets:
            a, b = sheet_xml(src, ws.title), sheet_xml(os.path.join(golden, f), ws.title)
            if ws.title == '기준':
                continue
            ca, cb = cells(a), cells(b); t = touched.get(ws.title, set())
            diff = sorted(k for k in set(ca) | set(cb) if ca.get(k) != cb.get(k) and k not in t)
            chk(f'{tag} {f} {ws.title} 다른 칸 그대로', not diff, f'{diff[:8]}')
            strip = lambda x: re.sub(r'<c r="[A-Z]+\d+"(?:\s[^>]*?)?(?:/>|>(?:(?!<c[\s>]).)*?</c>)', '', re.sub(r'<tabColor[^>]*/>|\shidden="1"', '', x), flags=re.S)
            if not (tb and sel is not None and ws.title in [tb['summary']] + [x['sheet'] for x in tb['sheets']]):
                chk(f'{tag} {f} {ws.title} 칸 밖 XML 그대로', re.sub(r'<c [^>]*?/?>.*?', '', a) == re.sub(r'<c [^>]*?/?>.*?', '', b) or strip(a) == strip(b))
            else:
                chk(f'{tag} {f} {ws.title} 칸 밖 XML 그대로(탭색·숨김 빼고)', strip(a).replace('<sheetPr></sheetPr>', '') == strip(b).replace('<sheetPr></sheetPr>', ''))


# 화면 쪽
chk('브라우저 오류 0', not J['errors'], str(J['errors'])[:200])
chk('저장소 없을 때 만들지 않음', J['dbBefore'] in ([], None) and J['noPermitUi'])
chk('성적서 저장소 그대로 (판 1, 저장 칸 5)', J['dbAfter'] == {'n': ['meta', 'permitImages', 'permits', 'reports', 'settings'], 'v': 1})
chk('탭 선택 처음 값 = 양식 탭색', J['tabsDefault'] == [True, False, True, True, True, False, False])
chk('좁은 화면 넘침 없음', J['overflow375'] <= 0); chk('지우기', J['cleared'] is True); chk('다른 쪽 다녀와도 값 유지', J['homeKeeps'] == '다라마(주)')
B, C = J['B'], J['C']
P = lambda i, f, row: i['permit'].get(f'시험기록부_{f}|{row}')
chk('B 성적서 값: 기간 2의 기준', P(B, '먼지.xlsx', 2) == '8(12)' and P(B, '암모니아.xlsx', 2) == '16(12)' and P(B, '수은화합물.xlsx', 2) == '0.04(12)')
chk('B % 뺌', P(B, 'SOx, CO, NOx.xlsx', 2) == '20 (12)'); chk('B TMS 물질 뺌', P(B, 'SOx, CO, NOx.xlsx', 3) is None)
chk('B 이름으로 맞춤 (납 및 그 화합물)', P(B, '중금속.xlsm', 3) == '0.4(12)'); chk('B 크롬 → 크로뮴', P(B, '중금속.xlsm', 5) == '0.1')
chk('B 단위 바꿈 mg → ng', P(B, 'PAHs.xlsx', 2) == '50000'); chk('B 단위 바꿈 ppb → ppm', P(B, 'CS2.xlsx', 2) == '8')
chk('B 쉼표 숫자', P(B, '총탄화수소.xlsx', 2) == '1,000'); chk('B 해당없음 그대로', P(B, '황화수소.xlsx', 2) == '해당없음')
chk('B 분석 항목', B['sel'] == {'시험기록부_중금속.xlsm': ['5', '3'], '시험기록부_VOCs.xlsm': ['2', '13']})
chk('B 날짜', (B['sample'], B['receipt'], B['analysis']) == ('2026-11-20', '2026-11-21', '2026-11-23'))
chk('B 기록부 없는 물질 알림', any('악취' in n for n in B['notes'])); chk('B 기록부 11종', len(J['permitFiles']) == 11)
chk('C 허가증만: 날짜 빈칸·마지막 기간', C['sample'] == '' and P(C, '먼지.xlsx', 2) == '8(12)' and C['client'] == '')
# 엑셀 쪽
da, na = unpack('a.zip'); check('A', da, na, J['A'], list(MAP))
db, nb = unpack('b.zip'); check('B', db, nb, B, J['permitFiles'])
for x in fails[:40]:
    print('틀림:', x)
print(f'기본정보 넣기 시험: {ok + bad}건 중 맞음 {ok}, 틀림 {bad}')
