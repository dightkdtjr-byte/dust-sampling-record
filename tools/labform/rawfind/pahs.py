# PAHs 시험기록부: 물질별 기기 자료 시트 6개를 고정 줄(16~45)·고정 열(B·D) 대신
# 시료 이름(역할)·열 머리글(Injection Name, Area + Quantitation Channel)로 찾게 바꾸는 시제품
#   (실행은 tools/labform/rawfind.py)
# 기기 자료 시트 6개는 손대지 않는다. 계산과정 도움 칸은 인쇄 범위(A1:N112) 밖 P~AE 열.
import re
import sys
import os

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))   # tools/labform (tplkit)
from tplkit import Book  # noqa: E402

CALC, REC = '계산과정', '시험기록부'
CHK = '기기 자료 확인'
AGG = '_xlfn.AGGREGATE'
NBSP, U3000 = ' ', '　'
OK = '정상'


def Q(s):
    return "'" + s.replace("'", "''") + "'"


def R(s):
    return f"{Q(s)}!$A$1:$AZ$3000"


def RA(s):
    return f"{Q(s)}!$A$1:$A$3000"


def R1(s):
    return f"{Q(s)}!$A$1:$AZ$1"


ONES52 = 'ROW($A$1:$A$52)^0'


def NORM(x):
    """이름 정리: 앞뒤 빈칸(일반·U+00A0·U+3000) 없애고 대문자, 빈칸·'_'→'-', '--'→'-', 앞뒤에 '-'"""
    inner = f'SUBSTITUTE(SUBSTITUTE(UPPER(TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","{NBSP}"," "),"{U3000}"," ")))," ","-"),"_","-")'
    return f'SUBSTITUTE(SUBSTITUTE("-"&{inner}&"-","--","-"),"--","-")'


def STEM(s):
    """정리한 이름에서 마지막 토막(반복 번호)을 뗀 앞부분 (끝 '-' 포함)"""
    n = f'(LEN({s})-LEN(SUBSTITUTE({s},"-","")))'
    return f'IF({n}<3,"",LEFT({s},FIND("|",SUBSTITUTE({s},"-","|",{n}-1))))'


def find_close(s, i):
    depth = 0; q = False
    for j in range(i, len(s)):
        ch = s[j]
        if ch == '"':
            q = not q
        elif not q and ch == '(':
            depth += 1
        elif not q and ch == ')':
            depth -= 1
            if depth == 0:
                return j
    raise ValueError('no close')


# 계산과정 도움 칸 배치
GRID = ['W', 'X', 'Y', 'Z', 'AA', 'AB']          # 시트별 찾은 줄 (7~36줄)
SH_HDR, SH_NAME, SH_AREA, SH_SHOW, SH_COMP, SH_STAT, SH_CPOS = 56, 57, 58, 59, 60, 61, 62
ST_STD, ST_MBS, ST_RE, ST_FB, ST_SM = 39, 40, 41, 42, 43
SET_NAMEHDR, SET_AREA, SET_QUANT, SET_FB, SET_RE = '$Q$47', '$Q$48', '$Q$49', '$Q$50', '$Q$51'
TOKENS = '$Q$52:$AD$52'
ONES_TOK = 'ROW($A$1:$A$14)^0'


def classify(name):
    """원래 기기 자료 이름 → (분류, 순번). 원래 배치에서 역할을 자동으로 정할 때 씀"""
    n = re.sub(r'-+', '-', '-' + re.sub(r'[ _]', '-', str(name).strip().upper()) + '-')
    m = re.match(r'-STD-?(\d+)-', n)
    if m:
        return 'STD', int(m.group(1))
    if re.match(r'-MBS-?(\d+)-$', n):
        return 'MBS', int(re.match(r'-MBS-?(\d+)-$', n).group(1))
    rep = int(n.strip('-').split('-')[-1])
    if n.startswith('-RE-'):
        return 'RE', rep
    if '-FB-' in n:
        return 'FB', rep
    return 'SM', rep


LABEL = {'STD': '표준', 'MBS': '방법바탕', 'RE': '검증', 'FB': '현장바탕', 'SM': '시료', 'X': '기타 주입'}


def build(src, dst):
    b = Book(src)
    ws = b.wb[CALC]
    rec = b.wb[REC]
    f = lambda w, ref: w[ref].value[1:] if isinstance(w[ref].value, str) and w[ref].value.startswith('=') else None

    # ── 1. 원래 수식에서 기기 자료 읽는 곳 찾기: INDIRECT("'"&<머리 칸>&"'!<열><줄>")
    pat = re.compile(r'''INDIRECT\("'"&([A-Z]+)\$2&"'!([A-Z]+)(\d+)"\)''')
    reads = {}            # 계산과정 칸 → (시트 이름, 원래 열, 원래 줄)
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith('=') and 'INDIRECT' in v:
                ms = set(pat.findall(v))
                assert len(ms) == 1, (c.coordinate, v)
                hc, col, rr = ms.pop()
                reads[c.coordinate] = (ws[f'{hc}2'].value, col, int(rr))
    sheets = []
    for cc in ['C', 'E', 'G', 'I', 'K', 'M']:
        sheets.append(ws[f'{cc}2'].value)
    ref_sheet = sheets[0]
    raw = b.wb[ref_sheet]
    # 원래 열의 머리글 (열 키): 이름 열 = 'Injection Name', 값 열 = 'Area' (+ 'Quantitation Channel')
    hdr0 = next(r for r in range(1, 40) if any(str(raw.cell(r, c).value).strip().upper() == 'INJECTION NAME' for c in range(1, 20)))
    keys = {}
    for cell, (sh, col, rr) in reads.items():
        w = b.wb[sh]
        keys[col] = (w[f'{col}{hdr0}'].value, w[f'{col}{hdr0 + 1}'].value, w[f'{col}{hdr0 + 2}'].value)
    assert keys['B'][0] == 'Injection Name' and keys['D'][0] == 'Area' and 'Quantitation' in keys['D'][2], keys
    # 원래 줄의 역할 (줄 키): 기준 시트의 그 줄 이름 → 분류 + 순번. 이름 없는 줄 = 기타(남는 주입)
    slot_role = {}
    for r in range(7, 37):
        rr = reads[f'B{r}'][2]
        nm = raw[f'B{rr}'].value
        slot_role[r] = classify(nm) if nm not in (None, '') else ('X', r - 24)
    # 역할이 같은 분류끼리 붙어 있고 순번이 1부터인지 (이 파일: 표준 1~8, 방법바탕 1~2, 검증 1~2, 현장바탕 1~3, 시료 1~3, 기타 1~12)
    roles = [slot_role[r] for r in range(7, 37)]
    assert roles[:8] == [('STD', k) for k in range(1, 9)], roles
    rows_of = {}
    for r, (cl, k) in slot_role.items():
        rows_of.setdefault(cl, []).append(r)

    S = lambda ref, val: b.setv(CALC, ref, val)
    F = lambda ref, fx, **kw: b.setf(CALC, ref, fx, **kw)

    # ── 2. 도움 칸: 설명·설정
    S('P1', '기기 자료 위치(자동) - 기기 자료 줄은 시료 이름(역할)으로, 열은 머리글로 찾음 (인쇄 안 됨)')
    S('P2', '표준은 이름 앞 STD+번호, 방법바탕 MBS+번호, 검증 RE_…+번호, 현장바탕 …FB…+번호, 시료 = 현장바탕 이름에서 FB를 뺀 것+번호')
    S('P3', f'못 찾은 역할은 빈칸(평균에서 빠짐), 같은 이름이 둘 이상·머리글 없음·역할 전체 없음은 결과에 "{CHK}"')
    S('P4', '자동으로 못 고르면 Q열(직접 지정)에 기기 자료의 시료 이름을 그대로 넣음 (Q42 현장바탕, Q43 시료는 이름 하나로 앞부분 지정)')
    for c, t in zip('PQRSTUV', ['역할', '직접 지정(선택)', '찾는 이름(정리)', f'찾은 줄 ({ref_sheet})', '찾은 이름', '같은 이름 둘째 줄 (기타: 같은 이름 몇 번째)', '']):
        if t:
            S(f'{c}6', t)
    for g, sh in zip(GRID, sheets):
        S(f'{g}6', f'찾은 줄: {sh}')
    S('P38', '분류'); S('Q38', '직접 지정(선택)'); S('R38', '이름 앞부분(정리)'); S('S38', '상태'); S('T38', '기준 이름 / 비고'); S('U38', '기준 줄'); S('V38', '기준 이름(정리)')
    for r, cl in ((ST_STD, 'STD'), (ST_MBS, 'MBS'), (ST_RE, 'RE'), (ST_FB, 'FB'), (ST_SM, 'SM')):
        S(f'P{r}', {'STD': '표준(STD)', 'MBS': '방법바탕(MBS)', 'RE': '검증(Re_STD)', 'FB': '현장바탕(FB)', 'SM': '시료'}[cl])
    S('P46', '설정 (기기 내보내기 모양이 바뀌면 여기만 고침)')
    S('P47', '이름 열 머리글'); S('Q47', keys['B'][0])
    S('P48', '면적 열 머리글'); S('Q48', keys['D'][0])
    S('P49', '정량 채널 표시 (면적 열이 여럿일 때 고름)'); S('Q49', 'Quantitation')
    S('P50', '현장바탕 표시'); S('Q50', 'FB')
    S('P51', '검증 표시'); S('Q51', 'RE')
    S('P52', '시료 아닌 이름 표시')
    cols14 = ['Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD']
    for c, t in zip(cols14, ['STD', 'MBS', 'MB', 'RE', 'QC', 'CCV', 'CCB', 'ICV', 'ICB', 'CAL', 'BLANK', 'BLK', 'FB', 'SOLVENT']):
        S(f'{c}52', t)
    S('V54', '기기 자료 시트별 위치 (자동)')
    for r, t in ((55, '시트'), (SH_HDR, '머리글 줄 (Injection Name)'), (SH_NAME, '이름 열 번호'), (SH_AREA, '면적 열 번호 (Area · Quantitation)'),
                 (SH_SHOW, '찾은 면적 머리글 / 단위 / 채널'), (SH_COMP, '성분 (Component:)'), (SH_STAT, '상태'), (SH_CPOS, '성분 칸 위치 (줄×1000+열)')):
        S(f'V{r}', t)

    # ── 3. 시트별 머리글·열 찾기 (W~AB, 56~62줄)
    calc_col = dict(zip(sheets, ['C', 'E', 'G', 'I', 'K', 'M']))
    for g, sh in zip(GRID, sheets):
        Rg, RAg, R1g = R(sh), RA(sh), R1(sh)
        S(f'{g}55', sh)
        F(f'{g}{SH_HDR}', f'IFERROR({AGG}(15,6,ROW({RAg})/(MMULT(--(UPPER(TRIM({Rg}&""))=UPPER(TRIM({SET_NAMEHDR}))),{ONES52})>0),1),"{CHK}")')
        H = f'UPPER(TRIM(INDEX({Rg},{g}${SH_HDR},0)&""))'
        F(f'{g}{SH_NAME}', f'IF(ISNUMBER({g}${SH_HDR}),IFERROR({AGG}(15,6,COLUMN({R1g})/({H}=UPPER(TRIM({SET_NAMEHDR}))),1),"{CHK}"),"{CHK}")')
        isA = f'({H}=UPPER(TRIM({SET_AREA})))'
        sub = f'(INDEX({Rg},{g}${SH_HDR}+1,0)&"|"&INDEX({Rg},{g}${SH_HDR}+2,0)&"|"&INDEX({Rg},{g}${SH_HDR}+3,0))'
        isQ = f'ISNUMBER(SEARCH({SET_QUANT},{sub}))'
        F(f'{g}{SH_AREA}', f'IF(NOT(ISNUMBER({g}${SH_HDR})),"{CHK}",IF(SUMPRODUCT({isA}*{isQ})=1,{AGG}(15,6,COLUMN({R1g})/({isA}*{isQ}),1),'
                           f'IF(AND(SUMPRODUCT({isA}*{isQ})=0,SUMPRODUCT(--{isA})=1),{AGG}(15,6,COLUMN({R1g})/{isA},1),"{CHK}")))')
        F(f'{g}{SH_SHOW}', f'IF(ISNUMBER({g}${SH_AREA}),INDEX({Rg},{g}${SH_HDR},{g}${SH_AREA})&" / "&INDEX({Rg},{g}${SH_HDR}+1,{g}${SH_AREA})&" / "&INDEX({Rg},{g}${SH_HDR}+2,{g}${SH_AREA}),"")')
        F(f'{g}{SH_CPOS}', f'IFERROR({AGG}(15,6,(ROW({Rg})*1000+COLUMN({Rg}))/(LEFT(UPPER(TRIM({Rg}&"")),10)="COMPONENT:"),1),"")')
        F(f'{g}{SH_COMP}', f'IF(ISNUMBER({g}${SH_CPOS}),IFERROR(TRIM(INDEX({Rg},INT({g}${SH_CPOS}/1000),{AGG}(15,6,COLUMN({R1g})/((COLUMN({R1g})>MOD({g}${SH_CPOS},1000))*(LEN(TRIM(INDEX({Rg},INT({g}${SH_CPOS}/1000),0)&""))>0)),1))&""),""),"")')
        cc = calc_col[sh]
        # 표 안 성분 줄(면적 머리글 +3 줄, 바로 위 줄이 정량 채널 표시일 때만): 머리 줄(Component:) 없이 표만 붙여도 다른 성분이면 알림
        tc = f'TRIM(INDEX({Rg},{g}${SH_HDR}+3,{g}${SH_AREA})&"")'
        tcok = f'ISNUMBER(SEARCH({SET_QUANT},INDEX({Rg},{g}${SH_HDR}+2,{g}${SH_AREA})&""))'
        bad = lambda x: f'AND({x}<>"",{NORM(x)}<>{NORM(f"${cc}$2")},{NORM(x)}<>{NORM(f"${cc}$6")})'
        F(f'{g}{SH_STAT}', f'IF(OR(NOT(ISNUMBER({g}${SH_HDR})),NOT(ISNUMBER({g}${SH_NAME}))),"{CHK} (이름 머리글 없음)",IF(NOT(ISNUMBER({g}${SH_AREA})),"{CHK} (면적 열 없음·여럿)",'
                           f'IF({bad(f"{g}${SH_COMP}")},"{CHK} (다른 성분 자료: "&{g}${SH_COMP}&")",'
                           f'IF(AND({tcok},{bad(tc)}),"{CHK} (다른 성분 표: "&{tc}&")","{OK}"))))')

    # ── 4. 기준 시트에서 역할별 줄 찾기 (P~U, 7~36줄)
    g0 = GRID[0]
    Rr, RAr = R(ref_sheet), RA(ref_sheet)
    HDR, NAMEC, RST = f'${g0}${SH_HDR}', f'${g0}${SH_NAME}', f'${g0}${SH_STAT}'
    NN = NORM(f'INDEX({Rr},0,{NAMEC})')
    DATA = f'(ROW({RAr})>{HDR})'

    def agg(cond, k):
        return f'{AGG}(15,6,ROW({RAr})/({DATA}*({cond})),{k})'

    stem_cell = {'RE': f'$R${ST_RE}', 'FB': f'$R${ST_FB}', 'SM': f'$R${ST_SM}'}
    for r in range(7, 37):
        cl, k = slot_role[r]
        S(f'P{r}', f'{LABEL[cl]} {k}')
        if cl == 'X':
            # 기타 주입: 역할에 안 쓴 이름 있는 줄을 기기 자료 순서대로 (보여 주기만, 계산에 안 씀)
            F(f'S{r}', f'IF({RST}<>"{OK}","",IFERROR({agg(f"(LEN({NN})>1)*(COUNTIF($S$7:$S$24,ROW({RAr}))=0)", k)},""))')
            F(f'T{r}', f'IF(ISNUMBER($S{r}),INDEX({Rr},$S{r},{NAMEC})&"","")')
            # 같은 이름이 여럿이면 몇 번째인지 (다른 시트에서도 같은 번째 줄을 씀)
            F(f'U{r}', f'IF(ISNUMBER($S{r}),SUMPRODUCT({DATA}*(ROW({RAr})<=$S{r})*({NN}={NORM(f"$T{r}")})),"")')
            continue
        if cl == 'STD':
            F(f'R{r}', f'IF($Q{r}<>"",{NORM(f"$Q{r}")},"-STD{k}-")')
            auto = f'((LEFT({NN},LEN($R{r}))=$R{r})+(LEFT({NN},LEN($R{r})+1)=SUBSTITUTE($R{r},"-STD","-STD-"))>0)'
        elif cl == 'MBS':
            F(f'R{r}', f'IF($Q{r}<>"",{NORM(f"$Q{r}")},"-MBS-{k}-")')
            auto = f'(({NN}=$R{r})+({NN}=SUBSTITUTE($R{r},"-MBS-","-MBS"))>0)'
        else:
            F(f'R{r}', f'IF($Q{r}<>"",{NORM(f"$Q{r}")},IF({stem_cell[cl]}="","",{stem_cell[cl]}&"{k}-"))')
            auto = f'({NN}=$R{r})'
        exact = f'({NN}=$R{r})'
        F(f'U{r}', f'IF(OR({RST}<>"{OK}",$R{r}=""),"",IF($Q{r}<>"",IFERROR({agg(exact, 2)},""),IFERROR({agg(auto, 2)},"")))')
        F(f'S{r}', f'IF({RST}<>"{OK}","{CHK}",IF($R{r}="","",IF(ISNUMBER($U{r}),"같은 이름 2개 이상",'
                   f'IF($Q{r}<>"",IFERROR({agg(exact, 1)},"직접 지정한 이름 없음"),IFERROR({agg(auto, 1)},"")))))')
        F(f'T{r}', f'IF(ISNUMBER($S{r}),INDEX({Rr},$S{r},{NAMEC})&"","")')

    # 분류 앞부분·상태 (P~V, 39~43줄)
    def first_row(cond):
        return f'IFERROR({agg(cond, 1)},"")'
    # 검증
    F(f'U{ST_RE}', first_row(f'LEFT({NN},LEN({SET_RE})+2)="-"&UPPER(TRIM({SET_RE}))&"-"'))
    # 현장바탕 (Q42 직접 지정: 이름 하나)
    F(f'U{ST_FB}', first_row(f'ISNUMBER(FIND("-"&UPPER(TRIM({SET_FB}))&"-",{NN}))'))
    for r in (ST_RE, ST_FB):
        F(f'V{r}', f'IF($Q${r}<>"",{NORM(f"$Q${r}")},IF(ISNUMBER($U${r}),{NORM(f"INDEX({Rr},$U${r},{NAMEC})")},""))')
        F(f'R{r}', STEM(f'$V${r}'))
        F(f'T{r}', f'IF($Q${r}<>"","직접 지정: "&$Q${r},IF(ISNUMBER($U${r}),INDEX({Rr},$U${r},{NAMEC})&"","없음"))')
    # 시료: 직접 지정 > 현장바탕 앞부분에서 FB 뺀 것(그런 이름이 있으면) > 첫 시료 모양 이름
    SAMPLELIKE = (f'(LEN({NN})>1)*(MMULT(--ISNUMBER(FIND("-"&UPPER(TRIM({TOKENS}))&"-",{NN})),{ONES_TOK})=0)'
                  f'*ISNUMBER(-MID({NN},LEN({NN})-1,1))*(LEFT({NN},4)<>"-STD")*(COUNTIF($S$7:$S$21,ROW({RAr}))=0)')
    FBLESS = f'SUBSTITUTE($R${ST_FB},"-"&UPPER(TRIM({SET_FB}))&"-","-")'
    F(f'W{ST_SM}', f'IF(OR($R${ST_FB}="",{FBLESS}=$R${ST_FB}),"",IF(SUMPRODUCT({DATA}*(LEFT({NN},LEN({FBLESS}))={FBLESS})*(LEN({NN})>LEN({FBLESS})))>0,{FBLESS},""))')
    S('W38', '현장바탕에서 얻은 시료 앞부분')
    F(f'U{ST_SM}', first_row(SAMPLELIKE))
    F(f'V{ST_SM}', f'IF($Q${ST_SM}<>"",{NORM(f"$Q${ST_SM}")},IF($W${ST_SM}<>"",$W${ST_SM}&"1-",IF(ISNUMBER($U${ST_SM}),{NORM(f"INDEX({Rr},$U${ST_SM},{NAMEC})")},"")))')
    F(f'R{ST_SM}', STEM(f'$V${ST_SM}'))
    # 다른 시료 모양 이름 (앞부분이 다른): 자동일 때만 확인
    S('X38', '앞부분이 다른 같은 분류 이름 줄')
    F(f'X{ST_SM}', f'IF(OR($Q${ST_SM}<>"",$R${ST_SM}=""),"",{first_row(f"{SAMPLELIKE}*(LEFT({NN},LEN($R${ST_SM}))<>$R${ST_SM})")})')
    F(f'T{ST_SM}', f'IF($Q${ST_SM}<>"","직접 지정: "&$Q${ST_SM},IF($R${ST_SM}="","없음",IF($W${ST_SM}<>"","현장바탕 이름에서","첫 시료 모양 이름")&IF(ISNUMBER($X${ST_SM})," - 다른 시료 이름도 있음("&INDEX({Rr},$X${ST_SM},{NAMEC})&"): Q43에 직접 지정","")))')
    FBTOK = f'ISNUMBER(FIND("-"&UPPER(TRIM({SET_FB}))&"-",{NN}))'
    F(f'X{ST_FB}', f'IF(OR($Q${ST_FB}<>"",$R${ST_FB}=""),"",{first_row(f"{FBTOK}*(LEFT({NN},LEN($R${ST_FB}))<>$R${ST_FB})")})')
    # 상태
    def status(r, a, z, name, extra_cond=None, extra_msg=''):
        tail = f'IF({extra_cond},"{CHK} ({extra_msg})","{OK}")' if extra_cond else f'"{OK}"'
        F(f'S{r}', f'IF({RST}<>"{OK}","{CHK}",IF(COUNT($S${a}:$S${z})=0,"{CHK} ({name} 없음)",'
                   f'IF(SUMPRODUCT(ISTEXT($S${a}:$S${z})*($S${a}:$S${z}<>""))>0,"{CHK} (같은 이름·직접 지정 확인)",{tail})))')
    a, z = rows_of['STD'][0], rows_of['STD'][-1]
    STDLIKE = f'SUMPRODUCT({DATA}*(LEFT({NN},4)="-STD")*ISNUMBER(-MID({NN},5,1)))'
    status(ST_STD, a, z, '표준', f'{STDLIKE}>COUNT($S${a}:$S${z})', '표 칸 8줄 밖의 표준 있음')
    status(ST_MBS, rows_of['MBS'][0], rows_of['MBS'][-1], '방법바탕')
    status(ST_RE, rows_of['RE'][0], rows_of['RE'][-1], '검증')
    status(ST_FB, rows_of['FB'][0], rows_of['FB'][-1], '현장바탕', f'ISNUMBER($X${ST_FB})', '다른 현장바탕 이름: Q42에 직접 지정')
    status(ST_SM, rows_of['SM'][0], rows_of['SM'][-1], '시료', f'ISNUMBER($X${ST_SM})', '다른 시료 이름: Q43에 직접 지정')

    # ── 5. 시트별 찾은 줄 (W~AB, 7~36줄): 기준 시트에서 찾은 이름을 그 시트에서 다시 이름으로
    for g, sh in zip(GRID, sheets):
        Rg, RAg = R(sh), RA(sh)
        for r in range(7, 37):
            if g == g0:
                F(f'{g}{r}', f'IF(ISNUMBER($S{r}),$S{r},"")')
            else:
                NNg = NORM(f'INDEX({Rg},0,{g}${SH_NAME})')
                occ = f'$U{r}' if slot_role[r][0] == 'X' else '1'
                F(f'{g}{r}', f'IF(NOT(ISNUMBER($S{r})),"",IF({g}${SH_STAT}<>"{OK}","{CHK}",IFERROR({AGG}(15,6,ROW({RAg})/((ROW({RAg})>{g}${SH_HDR})*({NNg}={NORM(f"$T{r}")})),{occ}),"없음")))')

    # ── 6. 원래 고정 칸 읽기 → INDEX(시트, 찾은 줄, 찾은 열)
    changed = {}
    for cell, (sh, col, rr) in sorted(reads.items()):
        r = int(re.search(r'\d+', cell).group(0))
        g = GRID[sheets.index(sh)]
        Rg = R(sh)
        if col == 'B':
            val = f'INDEX({Rg},$S{r},{g}${SH_NAME})'
            new = f'IF(NOT(ISNUMBER($S{r})),IF($S{r}="","","{CHK}"),IF({val}="","",{val}))'
        else:
            val = f'INDEX({Rg},{g}{r},{g}${SH_AREA})'
            clean = f'TRIM(SUBSTITUTE(SUBSTITUTE({val}&"","{NBSP}"," "),"{U3000}"," "))'
            # 면적: 숫자(숫자 모양 글자 포함)는 음수면 0, 빈칸은 빈칸, 그 밖의 글자(n.a. 등)는 그대로 둠 (분석 물질은 아래에서 0, 내부표준은 기기 자료 확인)
            new = (f'IF(NOT(ISNUMBER($S{r})),IF($S{r}="","","{CHK}"),IF(OR(NOT(ISNUMBER({g}{r})),{g}${SH_STAT}<>"{OK}"),"{CHK}",'
                   f'IF({clean}="","",IF(ISNUMBER({val}),MAX(0,{val}),IFERROR(MAX(0,VALUE({clean})),{val})))))')
        changed[cell] = new
    for cell, new in changed.items():
        F(cell, new)

    # ── 7. 이름 칸(직접 입력하던 시료명) → 역할 칸 이름
    name_src = {}
    for i, r in enumerate(range(43, 51)):
        name_src[f'A{r}'] = f'B{rows_of["STD"][i]}'
    name_src['A57'], name_src['A58'] = f'B{rows_of["RE"][0]}', f'B{rows_of["RE"][1]}'
    name_src['A64'], name_src['A65'] = f'B{rows_of["MBS"][0]}', f'B{rows_of["MBS"][1]}'
    name_src['A71'], name_src['A72'] = f'B{rows_of["MBS"][0]}', f'B{rows_of["MBS"][1]}'
    for i, r in enumerate(range(73, 76)):
        name_src[f'A{r}'] = f'B{rows_of["FB"][i]}'
    for i, r in enumerate(range(76, 79)):
        name_src[f'A{r}'] = f'B{rows_of["SM"][i]}'
    name_src['A79'], name_src['A80'] = f'B{rows_of["RE"][0]}', f'B{rows_of["RE"][1]}'
    for cell, srcc in name_src.items():
        F(cell, srcc)
    slot_of_name_row = {int(c[1:]): int(s[1:]) for c, s in name_src.items()}

    # ── 8. 알림 글 전달 (못 찾음·머리글 없음 → 결과에 글)
    G = lambda ref: f(ws, ref)
    def wrap(ref, cond):
        F(ref, f'IF({cond},"{CHK}",{G(ref)})')
    row_chk = lambda s: f'COUNTIF($B${s}:$N${s},"{CHK}")>0'
    for r in range(43, 51):
        s = slot_of_name_row[r]
        for c in 'BCEF':
            wrap(f'{c}{r}', row_chk(s))
        wrap(f'N{r}', row_chk(r - 36))
    for c in 'BCEF':
        wrap(f'{c}51', f'OR($S${ST_STD}<>"{OK}",COUNTIF({c}43:{c}50,"{CHK}")>0)')
    wrap('B52', f'OR($S${ST_STD}<>"{OK}",COUNTIF(B43:B51,"{CHK}")>0)')
    for r in (57, 58):
        wrap(f'B{r}', row_chk(slot_of_name_row[r]))
    wrap('B59', f'OR($S${ST_RE}<>"{OK}",COUNTIF(B57:B58,"{CHK}")>0)')
    for r in (64, 65):
        for c in 'BC':
            F(f'{c}{r}', f'IF($A{r}="","",{G(f"{c}{r}")})')
    wrap('E64', f'OR($S${ST_STD}<>"{OK}",COUNTIF(E7:E14,"{CHK}")>0)')
    wrap('E65', f'OR($S${ST_STD}<>"{OK}",COUNTIF(K7:K14,"{CHK}")>0)')
    wrap('B66', f'OR($S${ST_MBS}<>"{OK}",COUNTIF(B64:B65,"{CHK}")>0,COUNTIF($E$64,"{CHK}")>0)')
    wrap('C66', f'OR($S${ST_MBS}<>"{OK}",COUNTIF(C64:C65,"{CHK}")>0,COUNTIF($E$65,"{CHK}")>0)')
    for r in range(71, 81):
        s = slot_of_name_row[r]
        for c in 'BCDEF':
            if G(f'{c}{r}'):
                F(f'{c}{r}', f'IF($A{r}="","",IF(OR({row_chk(s)},COUNTIF($B$51:$F$51,"{CHK}")>0),"{CHK}",{G(f"{c}{r}")}))')
    for c in 'BCEF':
        # 서로게이트 회수율(C·E·F): 이름 있는 주입인데 회수율이 안 나오면(내부표준·서로게이트 면적 n.a.·0) 평균에서 조용히 빼지 않고 기기 자료 확인
        miss = f',SUMPRODUCT(($A$73:$A$78<>"")*({c}73:{c}78=""))>0' if c in 'CEF' else ''
        wrap(f'{c}86', f'OR($S${ST_FB}<>"{OK}",$S${ST_SM}<>"{OK}",COUNTIF({c}73:{c}78,"{CHK}")>0{miss})')
        rng = re.search(r'AVERAGE\(([A-Z]+\d+:[A-Z]+\d+)\)', G(f'{c}87')).group(1)
        wrap(f'{c}87', f'OR($S${ST_RE}<>"{OK}",COUNTIF({rng},"{CHK}")>0)')
    for r in range(94, 102):
        for c in 'BCDEF':
            F(f'{c}{r}', f'IF($A{r}="","",{G(f"{c}{r}")})')
        F(f'G{r}', f'IF($A{r}="","",IF(OR(COUNTIF(B{r}:F{r},"{CHK}")>0,NOT(N(C{r})>0)),"{CHK}",{G(f"G{r}")}))')

    # 시험기록부
    H = lambda ref: f(rec, ref)
    for r in range(21, 27):
        o = H(f'I{r}')
        assert o.startswith(f'IF(ISTEXT(B{r}),'), o
        inner = o[len(f'IF(ISTEXT(B{r}),'):]
        j = find_close(inner, inner.index('IFERROR(') + 7)
        body = inner[:j + 1]
        rest = inner[j + 1:]
        # 내부표준 면적(E)이 양수가 아니면(n.a.·빈칸·0) 그 주입은 계산할 수 없음 → 기기 자료 확인 (0으로 평균에 넣지 않음)
        b.setf(REC, f'I{r}', f'IF(AND(ISTEXT(B{r}),B{r}<>""),IF(OR(COUNTIF(D{r}:H{r},"{CHK}")>0,NOT(N(E{r})>0)),"{CHK}",{body}){rest}')
    b.setf(REC, 'J21', f'IF(OR({CALC}!$S${ST_FB}<>"{OK}",{CALC}!$S${ST_SM}<>"{OK}",COUNTIF(I21:I26,"{CHK}")>0),"{CHK}",{H("J21")})')
    b.setf(REC, 'D17', f'IF(J21&""="{CHK}","{CHK}",{H("D17")})')
    b.setf(REC, 'J52', f'IF(COUNTIF(D53:F53,"{CHK}")>0,"{CHK}",{H("J52")})')
    b.setf(REC, 'J53', f'IF(COUNTIF(G53,"{CHK}")>0,"{CHK}",{H("J53")})')

    # ── 9. 차트: 못 찾은 표준은 점을 안 찍게(#N/A) 도움 칸을 보게
    S('AD42', '차트 농도(자동)'); S('AE42', '차트 Y(자동)')
    for r in range(43, 51):
        ok = f'AND(ISNUMBER(M{r}),ISNUMBER(N{r}))'
        F(f'AD{r}', f'IF({ok},M{r},NA())'); F(f'AE{r}', f'IF({ok},N{r},NA())')
    b.setv(REC, 'L30', '차트 자료(자동, 인쇄 안 됨)')
    for r in range(31, 39):
        ok = f'AND(ISNUMBER(F{r}),ISNUMBER(H{r}))'
        b.setf(REC, f'L{r}', f'IF({ok},F{r},NA())'); b.setf(REC, f'M{r}', f'IF({ok},H{r},NA())')
    for p in [p for p in b.parts if re.match(r'xl/charts/chart\d+\.xml$', p)]:
        x = b.text(p)
        x = x.replace('<c:f>계산과정!$M$43:$M$50</c:f>', '<c:f>계산과정!$AD$43:$AD$50</c:f>')
        x = x.replace('<c:f>계산과정!$N$43:$N$50</c:f>', '<c:f>계산과정!$AE$43:$AE$50</c:f>')
        x = x.replace('<c:f>시험기록부!$F$31:$F$38</c:f>', '<c:f>시험기록부!$L$31:$L$38</c:f>')
        x = x.replace('<c:f>시험기록부!$H$31:$H$38</c:f>', '<c:f>시험기록부!$M$31:$M$38</c:f>')
        b.put(p, x)

    s = b.sx(CALC)
    s = re.sub(r'<dimension ref="[^"]*"/>', '<dimension ref="A1:AE62"/>', s)
    b.setsx(CALC, s)
    b.finish(dst)
    return b, reads, keys, slot_role


if __name__ == '__main__':
    bk, reads, keys, slot_role = build(sys.argv[1], sys.argv[2])
    print('positional reads', len(reads), 'column keys', keys)
    print('slot roles', {r: slot_role[r] for r in range(7, 37)})
