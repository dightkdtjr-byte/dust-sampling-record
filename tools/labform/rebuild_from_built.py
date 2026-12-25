# 원본 폴더 없이 프로그램 다시 만들기: 전에 만든 시험기록부.html 에서 양식·기준표 자료만 가져와 지금 프로그램 틀에 넣는다.
#   python3 -I tools/labform/rebuild_from_built.py <전에 만든 시험기록부.html> <결과 html>
# 화면·동작(program_template.html, share_core.js, 허가증 인식, 계산 엔진)은 지금 저장소 것, 자료(양식 파일·기준표·칸 지도)는 전 것 그대로.
# 양식이나 기준표·칸 지도 쪽 코드(*.py, entry_rules.json)를 고쳤다면 이 방법으로는 반영되지 않는다 → build_program.py 로 만들 것.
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
html = html2
jz = re.search(r'<script id="jszipSrc">(.*?)</script>', old, re.S).group(1); assert len(jz) > 50000
V = os.path.join(HERE, '..', 'suite', 'vendor'); rd = lambda p: open(p, encoding='utf8').read()
esc = lambda t: t.replace('</script', '<\\/script')
html = (html.replace('/*__JSZIP__*/', jz)
            .replace('/*__SCENE__*/', esc(rd(os.path.join(V, 'stackpilot_scene.js'))))
            .replace('/*__WORDMARK__*/', esc(rd(os.path.join(V, 'sp_wordmark.js'))))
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
