# 중금속 양식: ① 계산과정 17행 「희석배수」가 농도 식에 이어져 있지 않던 것을 이음 ② 물질 시트의 「정량한계(mg/Sm³)」 단위를 아랫줄로
#   ES 01400.2d 식 3: C = (a − b) × V / Vs, a = 분석용 시료용액의 금속 농도. 7.2.2.2 로 분석용 시료용액을 희석해 쟀으면 a = 기기 값 × 희석배수 
#   현장바탕도 시료와 같은 방법으로 처리하므로 같은 배수를 곱함: C = (a − b) × f × V / Vs. b 를 빼놓고 곱하면 바탕이 0 이 아닐 때 10배가 10배로 안 나옴 (아연 262배). 회사 페놀 양식도 (a − b) × f
#   희석배수가 비면 1. "2배"·"x2" 같은 글자도 숫자로 (form_fixes.dilf). 다른 기록부는 원래 희석배수가 곱해져 있음
import io, re, zipfile
from form_fixes import dilf

COLS = dict(zip('CDEFGHI', ['구리화합물', '납화합물', '아연화합물', '크로뮴화합물', '니켈화합물', '카드뮴화합물', '베릴륨화합물']))
USED = 47      # 계산과정의 인쇄 안 되는 자리: 계산에 쓴 배수
VOL = 48       #   계산에 쓴 시료 용액의 부피 V (16행. 비면 100)
esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
txt = lambda s: f't="inlineStr"><is><t xml:space="preserve">{esc(s)}</t></is></c>'


def fix(name, data, log=None):
    if '중금속' not in name: return data
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}; T = lambda p: parts[p].decode('utf8')
    wb, rel = T('xl/workbook.xml'), re.findall(r'<Relationship [^>]*>', T('xl/_rels/workbook.xml.rels'))
    def path(sh):
        rid = re.search(r'<sheet [^>]*name="' + sh + r'"[^>]*r:id="([^"]+)"', wb).group(1)
        return 'xl/' + re.search(r'Target="(?:/xl/)?([^"]+)"', next(t for t in rel if f'Id="{rid}"' in t)).group(1)
    p = path('계산과정'); x = T(p)
    if f'<row r="{USED}"' in x: return data   # 이미 고침
    n = 0
    for c in COLS:
        for r in (25, 27):
            m = re.search(rf'<c r="{c}{r}"[^>]*><f>([^<]*)</f>', x); f, k = re.subn(rf'\({c}\$14-{c}\$9\)', f'({c}$14-{c}$9)*{c}${USED}', m.group(1)); assert k, (c, r)
            f, k2 = f.replace('*100/$C$24', f'*$C${VOL}/$C$24'), f.count('*100/$C$24'); assert k2, (c, r)   # 16행의 V 를 고쳐도 100 으로 계산하던 것
            assert len(f) < 8000; x = x[:m.start(1)] + f + x[m.end(1):]; n += k
    row = f'<row r="{USED}"><c r="A{USED}" ' + txt('계산에 쓴 희석배수 (17행이 비면 1)') + ''.join(f'<c r="{c}{USED}"><f>{esc(dilf(c + "$17"))}</f></c>' for c in COLS) + '</row>' + f'<row r="{VOL}"><c r="A{VOL}" ' + txt('계산에 쓴 시료 용액의 부피 V (16행이 비면 100)') + f'<c r="C{VOL}"><f>IF(N($C$16)&gt;0,$C$16,100)</f></c></row>'
    x = x.replace('</sheetData>', row + '</sheetData>', 1); x = re.sub(r'(<dimension ref="A1:[A-Z]+)46"', rf'\g<1>{VOL}"', x); parts[p] = x.encode('utf8')
    for c, sh in COLS.items():
        p = path(sh); x = T(p)
        def dil(m):      # 시료용액 농도 a: 식의 a 와 같게 희석배수까지 곱한 값 (빈칸·알림 글은 그대로)
            v = m.group(2); return f'{m.group(1)}IF(ISNUMBER({v}),{v}*계산과정!{c}${USED},{v}){m.group(3)}'
        for r in (22, 23, 24):
            x, k = re.subn(rf'(<c r="D{r}"[^>]*><f>)(계산과정!{c}{r - 11})(</f>)', dil, x); assert k == 1, (sh, r)
            x, k = re.subn(rf'(<c r="F{r}"[^>]*><f>)(계산과정!{c}{r - 16})(</f>)', dil, x); assert k == 1, (sh, r, 'F')
        x = re.sub(rf'(<c r="G22"[^>]*><f>[^<]*)IFERROR\(계산과정!{c}9,', r'\1IFERROR(AVERAGE(F22:F24),', x); assert re.search(r'<c r="G22"[^>]*><f>[^<]*AVERAGE\(F22:F24\)', x), sh
        x = re.sub(rf'(<c r="E22"[^>]*><f>[^<]*)IFERROR\(계산과정!{c}14,', r'\1IFERROR(AVERAGE(D22:D24),', x); assert re.search(r'<c r="E22"[^>]*><f>[^<]*AVERAGE\(D22:D24\)', x), sh   # 카드뮴·베릴륨은 계산과정 14행을 바로 봄 → 다른 금속과 같게
        m = re.search(r'<c r="J22"[^>]*><f>([^<]*)</f>', x); f = m.group(1).replace('(E22-G22)*100/I22', f'(E22-G22)*계산과정!$C${VOL}/I22'); assert f != m.group(1), sh; x = x[:m.start(1)] + f + x[m.end(1):]
        el = '계산과정!' + c + '$41'   # 시료 농도 머리글: 희석배수가 1이 아니면 곱한 값임을 적음 (계산과정의 기기 값과 달라 보이던 것)
        for ref, who in (('D20', '시료'), ('F20', '바탕시료')): x, k = re.subn(rf'<c r="{ref}"( s="\d+")[^>]*>.*?</c>', lambda m: f'<c r="{ref}"{m.group(1)}><f>"{who} "&amp;{el}&amp;" 농도"&amp;IF(계산과정!{c}${USED}=1,CHAR(10)&amp;"(μg/mL)"," (μg/mL)"&amp;CHAR(10)&amp;"희석배수 "&amp;계산과정!{c}${USED}&amp;" 곱한 값")</f></c>', x, count=1, flags=re.S); assert k == 1, (sh, ref)
        j15 = re.search(r'<c r="J15"( s="\d+")', x).group(1)   # 방법검출한계 칸 모양 (줄 바꿈 켜짐). 방법바탕시료 칸은 줄 바꿈이 꺼져 있어 같은 모양을 씀
        for ref, a, b in (('L15', '정량한계', '(mg/Sm³)'), ('H15', '방법바탕시료', '(mg/Sm³)')):
            st = j15 if ref == 'H15' else ''
            x, k = re.subn(rf'<c r="{ref}"( s="\d+")[^>]*>.*?</c>', lambda m: f'<c r="{ref}"{st or m.group(1)} ' + txt(a + '\n' + b), x, count=1, flags=re.S); assert k == 1, (sh, ref)
        parts[p] = x.encode('utf8')
    if log is not None: log.append(f'{name}: 희석배수·부피 V 를 농도 식에 이음 ({n}곳), 정량한계 단위를 아랫줄로 (7장)')
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    return out.getvalue()


def entry(E):
    """프로그램 입력칸: 금속마다 희석배수 칸 (다른 기록부의 희석배수 칸과 같은 꼴)"""
    k = 0
    for f, e in E.items():
        if '중금속' not in f or any(x['c'].endswith('!C17') for x in e['fields']): continue
        rows = {r['tab']: r['row'] for r in e['results']}
        for c, sh in COLS.items(): e['fields'].append({'c': f'계산과정!{c}17', 'g': 'ana', 'k': 'dil', 'u': '', 'lab': '희석배수', 'pol': 'constant', 'rows': [rows[sh]]}); k += 1
    return k
