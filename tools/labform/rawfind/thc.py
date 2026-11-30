# 총탄화수소 기록부: 기기 자료(Raw data)를 머리글(Time, THC(ppm))로 찾아 읽는 시제품
# 원본(golden) 파일은 읽기만 하고, 결과는 지정한 출력 경로에만 쓴다. (실행은 tools/labform/rawfind.py)
import re
import zipfile
from xml.sax.saxutils import escape

RAW = "'Raw data'!$A$1:$AZ$3000"
CHK = '기기 자료 확인'
OK = '찾음'

# 도우미 칸 위치 (계산과정, 인쇄 영역 A1:F122 밖, 차트(G3~약 P34) 아래)
TOP = 37
R_TITLE, R_HEAD = TOP, TOP + 1
R_C1, R_C2, R_C3 = TOP + 2, TOP + 3, TOP + 4
R_TIME, R_THC, R_FIRST, R_EOD, R_END, R_N, R_LAST, R_CNT, R_DUP, R_STAT, R_NOTE = range(TOP + 5, TOP + 16)
RCOL = 'R'                # 계산과정 R2:R121 = 읽는 줄 (1번째~120번째 측정값이 있는 기기 자료 줄, 중간 빈 줄은 건너뜀; 차트 오른쪽, 인쇄 영역 밖)
HDR = f'$I${R_TIME}'      # 머리글 줄
TCOL = f'$J${R_TIME}'     # 시각 열
VCOL = f'$J${R_THC}'      # THC(ppm) 열
FIRST = f'$I${R_FIRST}'   # 첫 측정 줄
NWIN = f'$I${R_N}'        # 읽는 개수 (<=120)
STAT = f'$I${R_STAT}'


def NRM(x):
    """머리글 비교용: 빈칸·NBSP·'-'·'_'·'('·'[' 없앰"""
    s = f'{x}&""'
    for a in ('"\u00a0"', '" "', '"-"', '"_"', '"("', '"["'):      # U+00A0은 글자 그대로 (CHAR(160)은 코드 페이지에 따라 다름)
        s = f'SUBSTITUTE({s},{a},"")'
    return s


def THC(x):
    """THC 농도 머리글: 'THC' 또는 '총탄화수소' + 'ppm', 단 ppm(C)(=ppm×K)는 아님"""
    return (f'(ISNUMBER(SEARCH("THC",{x}))+ISNUMBER(SEARCH("총탄화수소",{x})))'
            f'*ISNUMBER(SEARCH("PPM",{x}))*(1-ISNUMBER(SEARCH("PPMC",{NRM(x)})))')


def TIM(x):
    return f'ISNUMBER(SEARCH("TIME",{x}))+ISNUMBER(SEARCH("시각",{x}))+ISNUMBER(SEARCH("시간",{x}))'


def BLANK(x):
    return f'TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","\u00a0"," "),"　"," "))=""'


def helpers():
    TC = f'INDEX({RAW},0,{TCOL})'
    VC = f'INDEX({RAW},0,{VCOL})'
    h = {}
    h[f'H{R_TITLE}'] = ('s', '기기 자료 위치(자동)')
    h[f'H{R_HEAD}'] = ('s', '항목'); h[f'I{R_HEAD}'] = ('s', '줄'); h[f'J{R_HEAD}'] = ('s', '열'); h[f'K{R_HEAD}'] = ('s', '찾은 내용')
    prev = None
    for k, r in enumerate((R_C1, R_C2, R_C3), 1):
        h[f'H{r}'] = ('s', f'THC(ppm) 머리글 후보 {k}')
        cond = f'({THC(RAW)})>0' if prev is None else f'(ROW({RAW})>I{prev})*(({THC(RAW)})>0)'
        f = f'IFERROR(AGGREGATE(15,6,ROW({RAW})/({cond}),1),"")'
        # 다음 후보는 앞 후보 줄에 시각 머리글이 없을 때만 셈 (계산량 줄임)
        h[f'I{r}'] = ('f', f if prev is None else f'IF(OR(I{prev}="",J{prev}<>""),"",{f})')
        row = f'INDEX({RAW},I{r},0)'
        h[f'J{r}'] = ('f', f'IF(I{r}="","",IFERROR(AGGREGATE(15,6,COLUMN({row})/(({TIM(row)})>0),1),""))')
        h[f'K{r}'] = ('f', f'IF(J{r}="","",INDEX({RAW},I{r},J{r}))')
        prev = r
    c = [(f'J{r}', f'I{r}') for r in (R_C1, R_C2, R_C3)]
    pick = lambda w: f'IF({c[0][0]}<>"",{c[0][w]},IF({c[1][0]}<>"",{c[1][w]},IF({c[2][0]}<>"",{c[2][w]},"")))'
    h[f'H{R_TIME}'] = ('s', '시각 머리글 (Time)')
    h[f'I{R_TIME}'] = ('f', pick(1))
    h[f'J{R_TIME}'] = ('f', pick(0))
    h[f'K{R_TIME}'] = ('f', f'IF(J{R_TIME}="","",INDEX({RAW},I{R_TIME},J{R_TIME}))')
    h[f'H{R_THC}'] = ('s', 'THC 농도 머리글 (ppm, ppm(C) 아님)')
    h[f'I{R_THC}'] = ('f', f'IF(I{R_TIME}="","",I{R_TIME})')
    hrow = f'INDEX({RAW},{HDR},0)'
    h[f'J{R_THC}'] = ('f', f'IF(I{R_TIME}="","",IFERROR(AGGREGATE(15,6,COLUMN({hrow})/(({THC(hrow)})>0),1),""))')
    h[f'K{R_THC}'] = ('f', f'IF(J{R_THC}="","",INDEX({RAW},I{R_THC},J{R_THC}))')
    h[f'H{R_FIRST}'] = ('s', '첫 측정 줄 (머리글 아래 시각 있는 첫 줄)')
    # 시각 모양: 글자에 hh:mm, 또는 숫자면 시각(1 미만)·날짜+시각(1000 이상)만 (요약 줄 'THC 3.6 ppm'의 3.6 같은 숫자는 아님)
    timelike = f'(ISNUMBER(-MID({TC},SEARCH(":",{TC})-1,1))+ISNUMBER({TC})*(({TC}<1)+({TC}>=1000)))>0'
    h[f'I{R_FIRST}'] = ('f', f'IF(J{R_THC}="","",IFERROR(AGGREGATE(15,6,ROW({TC})/((ROW({TC})>{HDR})*(ROW({TC})<={HDR}+10)*({timelike})),1),""))')
    h[f'J{R_FIRST}'] = ('f', f'IF(I{R_FIRST}="","",{TCOL})')
    h[f'K{R_FIRST}'] = ('f', f'IF(I{R_FIRST}="","",INDEX({RAW},I{R_FIRST},{TCOL}))')
    # 자료 끝: 기기가 마지막 측정 줄에 쓰는 END. 표시 (그 아래에 앞 측정 자료가 남아 있어도 읽지 않음), 없으면 시트 끝까지
    EOD = f'$I${R_EOD}'
    h[f'H{R_EOD}'] = ('s', '자료 끝 줄 (END. 표시, 없으면 시트 끝)')
    h[f'I{R_EOD}'] = ('f', f'IF(I{R_FIRST}="","",IFERROR(AGGREGATE(15,6,ROW({RAW})/((ROW({RAW})>={FIRST})*(LEFT(UPPER(TRIM({RAW}&"")),3)="END")),1),ROWS({RAW})))')
    h[f'K{R_EOD}'] = ('f', f'IF(I{R_EOD}="","",IFERROR("END. 아래 "&AGGREGATE(15,6,ROW({TC})/((ROW({TC})>{EOD})*({timelike})),1)&"행부터 남은 자료는 읽지 않음",""))')
    h[f'H{R_END}'] = ('s', '측정값 수 (첫 측정부터 자료 끝까지 시각 있는 줄, 빈 줄은 셈하지 않음, 120개까지)')
    h[f'I{R_END}'] = ('f', f'IF(I{R_FIRST}="","",COUNT(${RCOL}$2:${RCOL}$121))')
    h[f'H{R_N}'] = ('s', '읽는 개수 (30분 = 120개까지)')
    h[f'I{R_N}'] = ('f', f'IF({STAT}="{OK}",MIN(120,I{R_END}),0)')
    h[f'K{R_N}'] = ('f', f'IF(AND({STAT}="{OK}",I{R_N}<120),"30분(120개) 미만 - 측정 시간 확인","")')
    h[f'H{R_LAST}'] = ('s', '마지막 읽는 줄')
    h[f'I{R_LAST}'] = ('f', f'IF(I{R_N}>0,INDEX(${RCOL}$2:${RCOL}$121,I{R_N}),"")')
    h[f'K{R_LAST}'] = ('f', f'IF(I{R_LAST}="","",IF(I{R_LAST}-{FIRST}+1>I{R_N},"중간 빈 줄 "&(I{R_LAST}-{FIRST}+1-I{R_N})&"개 건너뜀",INDEX({RAW},I{R_LAST},{TCOL})))')
    h[f'H{R_CNT}'] = ('s', '평균에 넣은 값 수')
    h[f'I{R_CNT}'] = ('f', 'COUNT(C2:C121)')
    h[f'H{R_DUP}'] = ('s', 'THC(ppm) 머리글 수 (같은 열 + 같은 머리글 줄; 2개 이상이면 기기 자료가 둘: 아래·옆에 붙임)')
    h[f'I{R_DUP}'] = ('f', f'IF(J{R_THC}="","",SUMPRODUCT(--(({THC(VC)})>0))+SUMPRODUCT(--(({THC(hrow)})>0))-1)')
    h[f'K{R_DUP}'] = ('f', f'IF(N(I{R_DUP})>1,"기기 자료가 둘 이상 - 하나만 남기기","")')
    h[f'H{R_STAT}'] = ('s', '상태')
    h[f'I{R_STAT}'] = ('f', f'IF(COUNTA({RAW})=0,"",IF(OR(I{R_FIRST}="",N(I{R_DUP})>1),"{CHK}","{OK}"))')
    h[f'{RCOL}1'] = ('s', '읽는 줄(자동)')
    for r in range(2, 122):
        h[f'{RCOL}{r}'] = ('f', f'IF({FIRST}="","",IFERROR(AGGREGATE(15,6,ROW({TC})/((ROW({TC})>={FIRST})*(ROW({TC})<={EOD})*({timelike})),$A{r}),""))')
    h[f'H{R_NOTE}'] = ('s', '기기 출력물을 그대로 붙여 넣으면 Time·THC(ppm) 머리글을 찾아 첫 측정부터 120개(30분)를 읽음(중간 빈 줄은 건너뜀, END. 표시 아래는 읽지 않음). '
                       'THC(ppm(C)) 열은 쓰지 않음(K를 따로 곱함). 못 찾거나 기기 자료가 둘 이상이면 결과 칸에 "기기 자료 확인".')
    return h


def rewrite_calc_formula(f, r, col):
    """계산과정 B/C{r}: 'Raw data'!{col}{r+12} → INDEX(RAW, 읽는 줄 R{r}, 찾은 열), 창 밖이면 빈칸"""
    ref = f"'Raw data'!{col}{r + 12}"
    assert ref in f, (r, col)
    pat = re.compile(re.escape(ref) + r'(?!\d)')
    idx = f'INDEX({RAW},${RCOL}{r},{TCOL if col == "B" else VCOL})'
    g = pat.sub(idx, f)
    assert "'Raw data'!" not in g.replace(RAW, '')
    # MAX(x,0) → MAX(0,x): 값은 같고, 리브레오피스가 찾은 열의 날짜 서식(Raw data D열 기본 서식)을 결과에 옮겨 붙이지 않게
    g = g.replace(f'MAX({idx},0)', f'MAX(0,{idx})')
    return f'IF(OR($A{r}>{NWIN},${RCOL}{r}=""),"",{g})'


def xml_f(f):
    """파일 안에서는 엑셀 2010 함수에 _xlfn. 접두어 (엑셀이 쓰는 그대로; 없으면 #NAME?)"""
    f = re.sub(r'(?<![._A-Za-z])AGGREGATE\(', '_xlfn.AGGREGATE(', f)
    return escape(f)


def cell_xml(ref, kind, val, style):
    if kind == 'f':
        return f'<c r="{ref}" s="{style}"><f>{xml_f(val)}</f></c>'
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{escape(val)}</t></is></c>'


def col_num(ref):
    letters = re.match(r'[A-Z]+', ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def put_cells(sx, cells):
    """cells: {ref: xml}; 줄 안에서 열 순서대로 넣고 같은 칸은 바꿈"""
    byrow = {}
    for ref, x in cells.items():
        byrow.setdefault(int(re.search(r'\d+', ref).group(0)), {})[ref] = x
    for r, cs in byrow.items():
        m = re.search(rf'<row r="{r}"([^>]*?)(/>|>(.*?)</row>)', sx, re.S)
        assert m, r
        attrs = re.sub(r'\sspans="[^"]*"', '', m.group(1))
        inner = m.group(3) or ''
        existing = re.findall(r'<c r="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</c>)', inner, re.S)
        parts = {mm.group(1): mm.group(0) for mm in re.finditer(r'<c r="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</c>)', inner, re.S)}
        assert len(parts) == len(existing)
        parts.update(cs)
        body = ''.join(parts[k] for k in sorted(parts, key=col_num))
        sx = sx[:m.start()] + f'<row r="{r}"{attrs}>{body}</row>' + sx[m.end():]
    return sx


def get_formula(sx, ref):
    m = re.search(rf'<c r="{ref}"[^>]*>(?:(?!</c>).)*?<f>(.*?)</f>', sx, re.S)
    from xml.sax.saxutils import unescape
    return unescape(m.group(1), {'&quot;': '"', '&apos;': "'"}), m


def set_formula(sx, ref, f):
    m = re.search(rf'<c r="{ref}"([^>]*?)>(.*?)</c>', sx, re.S)
    attrs = re.sub(r'\st="[^"]*"', '', m.group(1))
    return sx[:m.start()] + f'<c r="{ref}"{attrs}><f>{xml_f(f)}</f></c>' + sx[m.end():]


def build(src, dst, raw_sheet_xml=None):
    zin = zipfile.ZipFile(src)
    parts = {n: zin.read(n) for n in zin.namelist()}
    names = zin.namelist()
    # 스타일: 굵은 제목용 xf 하나 덧붙임 (글꼴 27 = 굵은 맑은 고딕 11)
    st = parts['xl/styles.xml'].decode('utf-8')
    m = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
    n = int(m.group(1))
    fonts = re.findall(r'<font>.*?</font>|<font/>', re.search(r'<fonts[^>]*>(.*?)</fonts>', st, re.S).group(1), re.S)
    bold = next((i for i, f in enumerate(fonts) if '<b/>' in f and 'val="11"' in f and '맑은 고딕' in f), 0)    # 굵은 맑은 고딕 11 (없으면 기본 글꼴)
    st = st[:m.start()] + f'<cellXfs count="{n + 1}">{m.group(2)}<xf numFmtId="0" fontId="{bold}" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' + st[m.end():]
    BOLD = n
    parts['xl/styles.xml'] = st.encode('utf-8')

    # 계산과정 (sheet2)
    sx = parts['xl/worksheets/sheet2.xml'].decode('utf-8')
    for r in range(2, 122):
        for col in 'BC':
            f, _ = get_formula(sx, f'{col}{r}')
            sx = set_formula(sx, f'{col}{r}', rewrite_calc_formula(f, r, col))
    f, _ = get_formula(sx, 'C122')
    assert f == 'IFERROR(AVERAGE(C2:C121),"")', f
    sx = set_formula(sx, 'C122', f'IF({STAT}="{CHK}",{STAT},{f})')
    f, _ = get_formula(sx, 'E122')
    sx = set_formula(sx, 'E122', f'IF(C122&""="{CHK}",C122&"",{f})')
    cells = {}
    for ref, (kind, val) in helpers().items():
        style = BOLD if ref in (f'H{R_TITLE}', f'{RCOL}1') or (ref[0] in 'HIJK' and ref[1:] == str(R_HEAD)) else 0
        cells[ref] = cell_xml(ref, kind, val, style)
    sx = put_cells(sx, cells)
    sx = sx.replace('<dimension ref="A1:I153"/>', '<dimension ref="A1:R153"/>')
    sx = sx.replace('<col min="6" max="6" width="14.8" customWidth="1"/></cols>',
                    '<col min="6" max="6" width="14.8" customWidth="1"/><col min="8" max="8" width="34" customWidth="1"/>'
                    '<col min="11" max="11" width="24" customWidth="1"/><col min="18" max="18" width="13" customWidth="1"/></cols>')
    parts['xl/worksheets/sheet2.xml'] = sx.encode('utf-8')

    # 시험기록부 (sheet1): 글자 "기기 자료 확인"을 결과까지 그대로 보냄
    s1 = parts['xl/worksheets/sheet1.xml'].decode('utf-8')
    f, _ = get_formula(s1, 'I18')
    s1 = set_formula(s1, 'I18', f'IF(D18&""="{CHK}",D18&"",{f})')
    f, _ = get_formula(s1, 'D15')
    old = 'IF(OR(I18&""="실측산소 입력"),"실측산소 입력",'
    assert f.count(old) == 1
    f = f.replace(old, f'IF(OR(I18&""="실측산소 입력",I18&""="{CHK}"),I18&"",')
    s1 = set_formula(s1, 'D15', f)
    parts['xl/worksheets/sheet1.xml'] = s1.encode('utf-8')

    if raw_sheet_xml is not None:
        parts['xl/worksheets/sheet3.xml'] = raw_sheet_xml.encode('utf-8')

    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for nm in names:
            z.writestr(nm, parts[nm])
