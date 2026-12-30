# 시험기록부 프로그램(HTML 한 파일)을 만든다.
#   python3 -I tools/labform/build_program.py <기록부 폴더> <master_checked.json> <jszip.min.js> <결과 html> [evidence.json]
# 프로그램 안에 기록부 원본(xlsx/xlsm)·기준표·원문 그림·JSZip이 모두 들어 있어 인터넷 없이 브라우저에서 연다.
# 기준을 고친 뒤 내려받으면 각 기록부의 숨김 '기준' 시트 칸(D·E·F·G·H·I)을 고쳐 준다 (기록부 하나 또는 전체 zip).
import sys, os, json, base64, glob, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hg_cond

VERSION = '3.0.0'
golden, master, jszip, out = sys.argv[1:5]
evidence = sys.argv[5] if len(sys.argv) > 5 else None
rows = json.load(open(master, encoding='utf8'))
keep = ['file', 'row', 'item', 'sheet', 'result', 'method', 'calc', 'final', 'mdl', 'loq', 'unit', 'note', 'linked', 'method_row', 'ref', 'sig_mdl', 'sig_loq', 'sig_val']
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from form_fixes import O2_FIX
import prefill_map
import entry_map
import revisions as RV
# 산소 보정을 하는 기록부 (결과 계산에 표준산소·실측산소 칸)
o2 = lambda f: any(k in f for k in O2_FIX)
data = [{k: r.get(k) for k in keep} | {'o2': o2(r['file'])} for r in rows]
import qc_rules
QC = qc_rules.build(golden, rows)   # 정확도·정밀도 값(기록부 기초자료)과 원문 기준
for d_ in data:
    d_['qc'] = QC.get(f"{d_['file']}|{d_['row']}")
files = {}
for p in sorted(glob.glob(os.path.join(golden, '*.xls*'))):
    files[os.path.basename(p)] = base64.b64encode(hg_cond.fix(open(p, 'rb').read()) if '수은' in os.path.basename(p) else open(p, 'rb').read()).decode()   # 수은: 조작조건 그림 → 글자
# 원문 문장 등 RULES (총칙·정도보증)
RULES = {
    'calc': '총칙 1.6·2.14.2',
    'nd': '총칙 2.14.3',
    'unit': '총칙 2.14.1',
    'sig': '정도보증 4.3.4.4',
    'ratio': '정도보증 4.3.2·4.3.3',
}
HERE = os.path.dirname(os.path.abspath(__file__))
INFO = prefill_map.build(golden, rows)
# 값 넣기 칸 지도: work/maps (회사 양식 예시 값이 있어 저장소 밖) + entry_rules.json. 지도 폴더가 없으면 {} (값 넣기 '준비 중')
MAPS = os.environ.get('LABFORM_MAPS') or os.path.join(HERE, 'work', 'maps')
ENTRY = entry_map.build(golden, MAPS, os.path.join(HERE, 'entry_rules.json'), rows, INFO)
# 스택파일럿 가져오기 규칙: 통합 기록부 줄 → 기록부 (SP_ROWS) + 현장 답을 기다리는 기본값 (open_questions). 지도 없이도 넣음
_er = json.load(open(os.path.join(HERE, 'entry_rules.json'), encoding='utf8'))
_sperr = entry_map.sp_check(_er, list(files))
assert not _sperr, 'entry_rules.json SP_ROWS: ' + '; '.join(_sperr)
SPRULES = {'rows': _er['SP_ROWS'], 'open': {k: v for k, v in _er.get('open_questions', {}).items() if not k.startswith('_')}}
# 계산 엔진 (vendor/README.md: 만드는 법). 엑셀 수식을 브라우저에서 계산 → window.LabRecalc
RECALC = ('/*! LabRecalc (tools/labform/vendor) · fast-formula-parser MIT (c) 2019 Dishu(Lester) Lyu · jstat MIT (c) 2013 jStat · '
          'bahttext MIT (c) 2017 Nathachai Thongniran · regexp-to-ast MIT (c) 2018 Shahar Soel · bessel Apache-2.0 (c) SheetJS · '
          'chevrotain Apache-2.0 · 전문 vendor/LICENSES.txt */\n' + open(os.path.join(HERE, 'vendor', 'recalc.bundle.js'), encoding='utf8').read())
assert '</script' not in RECALC.lower(), 'recalc.bundle.js 안에 </script'
def std_table(golden, names):
    """표준물질 칸: {기록부 파일: [{sheet, c:{name,maker,exp,conc,lot}, d:{…양식 값}, lot:'lot NO.'}]} (「표준물질명」 머리글 바로 아래 줄)"""
    import re, datetime, openpyxl
    out = {}
    for f in names:
        p = os.path.join(golden, f)
        if not os.path.exists(p):
            continue
        wb = openpyxl.load_workbook(p, keep_vba=f.endswith('.xlsm'))
        for ws in wb.worksheets:
            if ws.sheet_state != 'visible' or re.search('raw', ws.title, re.I):
                continue
            for row in ws.iter_rows(min_row=1, max_row=150, max_col=20):
                for c in row:
                    if not (isinstance(c.value, str) and re.sub(r'\s', '', c.value) == '표준물질명'):
                        continue
                    cells, d, lot = {}, {}, 'lot NO.'
                    for h in ws[c.row][:20]:
                        t = re.sub(r'\s', '', str(h.value or ''))
                        k = 'name' if t == '표준물질명' else 'maker' if t == '제조사' else 'exp' if t in ('파기일', '만기일', '유효기간') else 'conc' if t == '농도' else 'lot' if re.search(r'NO\.?$', t, re.I) else None
                        if not k or k in cells:
                            continue
                        v = ws.cell(c.row + 1, h.column).value
                        cells[k] = ws.cell(c.row + 1, h.column).coordinate
                        d[k] = v.strftime('%Y-%m-%d') if isinstance(v, (datetime.date, datetime.datetime)) else '' if v is None else str(v).strip()
                        if k == 'lot':
                            lot = str(h.value).strip()
                    if 'name' in cells and len(cells) >= 3:
                        out.setdefault(f, []).append({'sheet': ws.title, 'c': cells, 'd': d, 'lot': lot})
    return out


js = lambda t: t.replace('</', '<\\/')      # <script> 안 JSON에 "</script>"가 있어도 끊기지 않게
html = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'program_template.html'), encoding='utf8').read()
SCENE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'suite', 'vendor', 'stackpilot_scene.js')
html = (html.replace('/*__JSZIP__*/', open(jszip, encoding='utf8').read())
            .replace('/*__WORDMARK__*/', open(os.path.join(os.path.dirname(SCENE), 'sp_wordmark.js'), encoding='utf8').read().replace('</script', '<\\/script') if os.path.exists(os.path.join(os.path.dirname(SCENE), 'sp_wordmark.js')) else '')
            .replace('/*__SHEET_DRAW__*/', open(os.path.join(HERE, 'sheet_draw.js'), encoding='utf-8').read())
            .replace('/*__RAW_PICS__*/', open(os.path.join(HERE, 'raw_pics.js'), encoding='utf-8').read())
            .replace('/*__SHARE__*/', open(os.path.join(os.path.dirname(SCENE), '..', 'share_core.js'), encoding='utf8').read().replace('</script', '<\\/script'))
            .replace('"__DATA__"', js(json.dumps(data, ensure_ascii=False, default=str)))
            .replace('"__FILES__"', json.dumps(files))
            .replace('"__INFO__"', js(json.dumps(INFO, ensure_ascii=False)))
            .replace('"__ENTRY__"', js(json.dumps(ENTRY, ensure_ascii=False, separators=(',', ':'))))
            .replace('"__STD__"', js(json.dumps(std_table(golden, list(files)), ensure_ascii=False, separators=(',', ':'))))
            .replace('"__QA__"', js(json.dumps(qc_rules.qa_table(golden, rows), ensure_ascii=False, separators=(',', ':'))))
            .replace('"__SPRULES__"', js(json.dumps(SPRULES, ensure_ascii=False, separators=(',', ':'))))
            .replace('"__RULES__"', js(json.dumps(RULES, ensure_ascii=False)))
            .replace('"__REVISIONS__"', js(json.dumps({'editions': [{'date': e['date'], 'name': e['name'], 'changes': e['changes']} for e in RV.EDITIONS]}, ensure_ascii=False)))
            .replace('"__EV__"', js(open(evidence, encoding='utf8').read()) if evidence else '{"codes":{},"rules":{},"img":{}}')
            .replace('__VERSION__', VERSION)
            .replace('__BUILT__', datetime.date.today().isoformat()))
# 허가증 인식 (pdf.js·글자 인식·허가서 파서): 성적서 프로그램에서 복사. 다른 자리 바꾸기가 끝난 뒤 넣어야 라이브러리 안 글자가 바뀌지 않음
import permit_libs
REPORT_APP = os.environ.get('LABFORM_REPORT_APP') or os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'suite', 'apps', '성적서발급시스템.html')
if os.path.exists(REPORT_APP):
    html = html.replace('/*__PERMIT_LIBS__*/', permit_libs.extract(REPORT_APP), 1)
else:
    print('경고: 성적서 프로그램이 없어 허가증 인식 없이 만듦 (직접 입력만)', REPORT_APP)
    html = html.replace('/*__PERMIT_LIBS__*/', '', 1)
# 엔진은 맨 나중에 (다른 자리 바꾸기가 엔진 글을 건드리지 않게)
assert html.count('/*__RECALC__*/') == 1, '프로그램 틀에 /*__RECALC__*/ 자리가 하나가 아님'
html = html.replace('/*__RECALC__*/', RECALC, 1)
open(out, 'w', encoding='utf8').write(html)
print(out, f'{os.path.getsize(out) / 1e6:.1f} MB', '기준', len(data), '항목', len(files), '파일')
