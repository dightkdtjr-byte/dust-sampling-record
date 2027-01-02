# 원본 폴더 없이 프로그램 다시 만들기: 전에 만든 시험기록부.html 에서 양식·기준표 자료만 가져와 지금 프로그램 틀에 넣는다.
#   python3 -I tools/labform/rebuild_from_built.py <전에 만든 시험기록부.html> <결과 html>
# 화면·동작(program_template.html, share_core.js, 허가증 인식, 계산 엔진)은 지금 저장소 것, 자료(양식 파일·기준표·칸 지도)는 전 것 그대로.
# 개정 이력(revisions.py)만은 저장소 것을 쓴다. 양식이나 기준표·칸 지도 쪽 코드(그 밖의 *.py, entry_rules.json)를 고쳤다면 이 방법으로는 반영되지 않는다 → build_program.py 로 만들 것.
import sys, os, re, datetime
old_p, out = sys.argv[1:3]
HERE = os.path.dirname(os.path.abspath(__file__))
old = open(old_p, encoding='utf8').read()
html = open(os.path.join(HERE, 'program_template.html'), encoding='utf8').read()
src = open(os.path.join(HERE, 'build_program.py'), encoding='utf8').read()
VERSION = re.search(r"^VERSION = '([^']+)'", src, re.M).group(1)
old_lines = {}
for ln in old.split('\n'):
    m = re.match(r'const ([A-Z]+) = ', ln)
    if m and m.group(1) not in old_lines: old_lines[m.group(1)] = ln
n = 0
def line_sub(m):
    global n
    name = m.group(1); assert name in old_lines, name + ' 자료가 전 프로그램에 없음'
    val = old_lines[name]; assert '"__' not in val[:40], name; n += 1
    return val
html2 = re.sub(r'^const ([A-Z]+) = "__[A-Z]+__";.*$', line_sub, html, flags=re.M)
assert n == 10, f'자료 자리 {n}개 (10개여야 함)'
sys.path.insert(0, HERE)
import json, base64, hg_cond, head_fit, day_fmt, due_day, thc_dl, cal_pics, metal_dil, dil_link, blank_row, page_split, form_frame, name_fit, limit_cell, limit_blank, as_curve, std_head, is_rows, curve_fix, zero_blank
def hg_line(m):   # 수은 양식의 조작조건: 기기 출력지 그림 → 글자 (hg_cond.py)
    o = json.loads(m.group(1)); k, = [x for x in o if '수은' in x]; o[k] = base64.b64encode(hg_cond.fix(base64.b64decode(o[k]))).decode()
    log = []
    for f in o: o[f] = base64.b64encode(zero_blank.fix(f, curve_fix.fix(f, is_rows.fix(f, std_head.fix(f, as_curve.fix(f, limit_blank.fix(f, limit_cell.fix(f, name_fit.fix(f, form_frame.fix(f, page_split.fix(f, blank_row.fix(f, dil_link.fix(f, metal_dil.fix(f, cal_pics.fix(f, thc_dl.fix(f, due_day.fix(f, day_fmt.fix(head_fit.fix(f, base64.b64decode(o[f]), log)), log)), log), log), log), log), log), log), log), log), log), log), log), log), log), log)).decode()   # 계산과정 머리글 크기 (head_fit.py) … 잘리던 글자 칸 (name_fit.py) · 허가배출기준 한 칸 (limit_cell.py) · 허가배출기준을 따르는 칸 (limit_blank.py) · 비소 검정곡선 표 찾기 (as_curve.py)
    for f, v in INFO.items():   # 요약표(중금속·VOCs): 줄마다 가운데 줄·끝 줄 모양 (form_frame.summary) → 프로그램이 물질 줄을 옮길 때 끝 줄에만 굵은 밑선
        if v.get('tabs'): d, v['tabs'] = form_frame.summary(base64.b64decode(o[f]), v['tabs']); o[f] = base64.b64encode(d).decode(); log.append(f'{f}: 요약표 줄 모양 {len(v["tabs"]["sheets"])}줄')
    print('\n'.join(log)); return 'const FILES = ' + json.dumps(o) + ';'
INFO = json.loads(re.search(r'^const INFO = (\{.*?\});', html2, re.M).group(1))
html2, k = re.subn(r'^const FILES = (\{.*?\});', hg_line, html2, count=1, flags=re.M); assert k == 1
html2, k = re.subn(r'^const INFO = (\{.*?\});', lambda m: 'const INFO = ' + json.dumps(INFO, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/') + ';', html2, count=1, flags=re.M); assert k == 1
def entry_line(m):   # 상태 칸에서 알림 글만 담아 둔 칸을 뺌 (entry_map.py 와 같은 규칙: 이 칸은 기기 자료가 있으면 늘 「기기 자료 확인」)
    import io, warnings, openpyxl, entry_map; warnings.filterwarnings('ignore')
    E = json.loads(m.group(1)); F = json.loads(re.search(r'^const FILES = (\{.*?\});', html2, re.M).group(1)); gone = 0
    for f, e in E.items():
        if not e.get('status'): continue
        w = openpyxl.load_workbook(io.BytesIO(base64.b64decode(F[f])))
        keep = [c for c in e['status'] if not entry_map.NOTICE.match(str(w[c.rsplit('!', 1)[0].strip("'")][c.rsplit('!', 1)[1]].value))]
        gone += len(e['status']) - len(keep); e['status'] = keep
    print('알림 글 칸 뺌', gone, '· 중금속 희석배수 칸', metal_dil.entry(E), '· 부피 V 칸', dil_link.entry(E), '· 한 줄 내린 칸', page_split.entry(E), '· 표준 감응값 칸', curve_fix.entry(E)); return 'const ENTRY = ' + json.dumps(E, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/') + ';'
html2, k = re.subn(r'^const ENTRY = (\{.*?\});', entry_line, html2, count=1, flags=re.M); assert k == 1
def info_line(m):   # 허가배출기준 칸에 양식의 예시 기준값이 적혀 있는지 표시 (prefill_map.py 와 같은 규칙): 측정에서 기준이 없는 물질은 그 칸을 비움
    import io, warnings, openpyxl, prefill_map; warnings.filterwarnings('ignore')
    I = json.loads(m.group(1)); F = json.loads(re.search(r'^const FILES = (\{.*?\});', html2, re.M).group(1)); n = 0
    for f, e in I.items():
        if not e.get('permit'): continue
        w = openpyxl.load_workbook(io.BytesIO(base64.b64decode(F[f])))
        for x in e['permit'].values():
            if x.get('formula'): x['ex'] = False; continue
            x['ex'] = prefill_map.example_limit(w[x['sheet']][x['cell']].value); n += x['ex']
    assert n >= 30, n; print('예시 기준값 칸', n); return 'const INFO = ' + json.dumps(I, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/') + ';'
html2, k = re.subn(r'^const INFO = (\{.*?\});', info_line, html2, count=1, flags=re.M); assert k == 1
def qa_line(m):   # 총탄화수소 검출한계 3 ppm 은 양식 값에서 뺌 (thc_dl.py)
    Q = json.loads(m.group(1)); k = 0
    for f in Q:
        if '총탄화수소' in f:
            for t in Q[f]:
                for r in t['rows']: k += r['d'].pop('mdl', None) is not None
    print('총탄화수소 검출한계 뺌', k); return 'const QA = ' + json.dumps(Q, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/') + ';'
html2, k = re.subn(r'^const QA = (\{.*?\});', qa_line, html2, count=1, flags=re.M); assert k == 1
def std_line(m):   # 표준물질 표: 지금 양식에서 다시 읽음 (std_rows.py)
    import io, warnings, openpyxl, std_rows; warnings.filterwarnings('ignore')
    was = json.loads(m.group(1)); F = json.loads(re.search(r'^const FILES = (\{.*?\});', html2, re.M).group(1)); S = {}
    for f in F:
        l = std_rows.rows(openpyxl.load_workbook(io.BytesIO(base64.b64decode(F[f]))))
        if l: S[f] = l
    assert all(f in S and len(S[f]) >= len(l) for f, l in was.items()), '전에 있던 표준물질이 빠짐'
    print('표준물질 표', len(S), '종', sum(map(len, S.values())), '곳'); return 'const STD = ' + json.dumps(S, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/') + ';'
html2, k = re.subn(r'^const STD = (\{.*?\});', std_line, html2, count=1, flags=re.M); assert k == 1
html = html2
# 공정시험기준 개정 이력은 전 프로그램 것이 아니라 저장소 revisions.py 것 (시행일을 고치면 바로 반영)
sys.path.insert(0, HERE)
import json, revisions as RV
rv = 'const REVISIONS = ' + json.dumps({'editions': [{'date': e['date'], 'name': e['name'], 'changes': e['changes']} for e in RV.EDITIONS]}, ensure_ascii=False).replace('</', '<\\/') + ';'
html, k = re.subn(r'^const REVISIONS = .*$', lambda m: rv, html, flags=re.M); assert k == 1
for o, d in RV.LATER.items():   # 기준표 비고의 시행일
    html = html.replace(f'ES {o} → ES {RV.REVISED[o][0]} (공정시험기준 개정 {RV.REV_DATE} 시행', f'ES {o} → ES {RV.REVISED[o][0]} (공정시험기준 개정 {d} 시행')
jz = re.search(r'<script id="jszipSrc">(.*?)</script>', old, re.S).group(1); assert len(jz) > 50000
V = os.path.join(HERE, '..', 'suite', 'vendor'); rd = lambda p: open(p, encoding='utf8').read()
esc = lambda t: t.replace('</script', '<\\/script')
html = (html.replace('/*__JSZIP__*/', jz)
            .replace('/*__WORDMARK__*/', esc(rd(os.path.join(V, 'sp_wordmark.js'))))
            .replace('/*__SHEET_DRAW__*/', esc(rd(os.path.join(V, '..', '..', 'labform', 'sheet_draw.js'))))
            .replace('/*__RAW_PICS__*/', esc(rd(os.path.join(V, '..', '..', 'labform', 'raw_pics.js'))))
            .replace('/*__SHARE__*/', esc(rd(os.path.join(V, '..', 'share_core.js'))))
            .replace('__VERSION__', VERSION).replace('__BUILT__', datetime.date.today().isoformat()))
sys.path.insert(0, HERE)
import permit_libs
html = html.replace('/*__PERMIT_LIBS__*/', permit_libs.extract(os.path.join(HERE, '..', 'suite', 'apps', '성적서발급시스템.html')), 1)
rc = re.search(r'<script id="recalcSrc">(.*?)</script>', old, re.S).group(1); assert len(rc) > 50000   # 계산 엔진: 머리말까지 같은 글 (vendor 것과 같은지는 아래에서 확인)
assert html.count('/*__RECALC__*/') == 1
html = html.replace('/*__RECALC__*/', rc, 1)
vend = rd(os.path.join(HERE, 'vendor', 'recalc.bundle.js'))
if vend.strip()[-2000:] not in rc: print('경고: 전 프로그램의 계산 엔진이 저장소 vendor 와 다름')
assert '__"' not in ''.join(re.findall(r'^const [A-Z]+ = "__.*$', html, re.M))
open(out, 'w', encoding='utf8').write(html)
print(out, f'{os.path.getsize(out) / 1e6:.1f} MB')
