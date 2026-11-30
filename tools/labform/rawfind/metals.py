# 중금속 시험기록부: 기기 자료(Raw data, 검정곡선)를 고정 위치 대신 시료 이름·열 머리글로 찾게 바꾼 시제품 만들기
# 사용: python3 build.py <원본.xlsm> <결과.xlsm>
# 원본 시트 'Raw data'·'검정곡선'(기기 자료 붙이는 시트)은 건드리지 않는다.
import re
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))   # tools/labform (tplkit)
from tplkit import Book, unescape  # noqa: E402

CALC = '계산과정'
RAW = "'Raw data'"
R = f"{RAW}!$A$1:$AZ$3000"          # 기기 자료 전체 (52열 x 3000줄)
RA = f"{RAW}!$A$1:$A$3000"          # 줄 번호용
R1 = f"{RAW}!$A$1:$AZ$1"            # 열 번호용
ONES52 = f"ROW({RAW}!$A$1:$A$52)^0"  # 52x1 의 1 (한 줄 안에 맞는 칸이 있는지 셀 때)
AGG = '_xlfn.AGGREGATE'
CHK = '기기 자료 확인'
U3000 = '\u3000'
NBSP = '\u00a0'                     # CHAR(160) 은 지역 설정 글자표에 따라 U+00A0 이 아님 → 글자 그대로 씀

# 계산과정 도움 칸 주소
HDR, NAMEC, END = '$L$16', '$L$17', '$L$18'
SET_NAMEHDR, SET_UNIT, SET_FB = '$L$19', '$L$20', '$L$21'
TOKENS = '$L$22:$Y$22'
ONES_TOK = 'ROW($A$1:$A$14)^0'
FB_STEM, FB_STAT = '$P$9', '$N$9'
SM_STEM, SM_STAT = '$P$14', '$N$14'
COLROW = 44                          # 찾은 열 번호 줄 (C44:I44)


def NORM(x):
    """이름 정리: 앞뒤 빈칸(일반·U+00A0·U+3000) 없애고 대문자, 빈칸·'_'를 '-'로, '--'를 '-'로, 앞뒤에 '-'"""
    inner = f'SUBSTITUTE(SUBSTITUTE(UPPER(TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","{NBSP}"," "),"{U3000}"," ")))," ","-"),"_","-")'
    return f'SUBSTITUTE(SUBSTITUTE("-"&{inner}&"-","--","-"),"--","-")'


NN = NORM(f'INDEX({R},0,{NAMEC})')                       # 이름 열 전체를 정리한 배열
BLK = f'(ROW({RA})>{HDR})*(ROW({RA})<={END})'             # 농도 블록 안의 줄만


def STEM(s):
    """정리한 이름에서 마지막 토막(반복 번호)을 뗀 앞부분 (끝 '-' 포함)"""
    n = f'(LEN({s})-LEN(SUBSTITUTE({s},"-","")))'
    return f'IF({n}<3,"",LEFT({s},FIND("|",SUBSTITUTE({s},"-","|",{n}-1))))'


def find_close(s, i):
    """s[i] == '(' 에 짝이 되는 ')' 위치 (따옴표 안은 건너뜀)"""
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


def build(src, dst, curve_fix=True):
    b = Book(src)
    ws = b.wb[CALC]
    f = lambda ref: ws[ref].value[1:] if isinstance(ws[ref].value, str) and ws[ref].value.startswith('=') else None

    # ── 1. 원래 수식에서 기기 자료 칸 읽는 곳을 모으고 역할을 정한다 (원래 배치에서 자동으로)
    #   줄 → 역할: 농도 블록(머리글 13줄) 안의 순서와 이름 모양으로  /  열 → 원소 기호 + 단위 블록
    raw = b.wb['Raw data']
    reads = {}
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith('='):
                for m in re.finditer(r"'Raw data'!\$?([A-Z]+)\$?(\d+)", v):
                    reads.setdefault((m.group(1), int(m.group(2))), []).append(c.coordinate)

    # 원래 칸 → 계산과정 도움 칸 (줄은 계산과정의 같은 줄 N열, 열은 같은 열 44줄)
    elem_cols = {}      # 계산과정 열 → (원소 기호, 원래 머리글(단위 뺀))
    for (col, rr), cells in sorted(reads.items()):
        h = raw[f'{col}13'].value
        if rr == 13 or col != 'B':
            hh = str(raw[f'{col}13'].value)
            sym = hh.split()[0]
            base = hh.split('\n')[0].strip()
            for cc in cells:
                elem_cols.setdefault(re.match(r'[A-Z]+', cc).group(0), (sym, base))
    assert len(elem_cols) == 7, elem_cols

    # ── 2. 도움 칸 (인쇄 범위 A1:I28 밖)
    S = lambda ref, val: b.setv(CALC, ref, val)
    F = lambda ref, fx: b.setf(CALC, ref, fx)
    S('K3', '기기 자료 위치(자동) - 계산에 쓰는 기기 자료 줄·열을 시료 이름·열 머리글로 찾음 (인쇄 안 됨)')
    for ref, t in zip(['K4', 'L4', 'M4', 'N4', 'O4', 'P4', 'Q4'],
                      ['항목', '찾은 줄(자동)', '직접 지정(선택)', '쓰는 줄 / 상태', '찾은 이름', '찾는 이름(정리)', '같은 이름 둘째 줄']):
        S(ref, t)
    S('R4', '도움')
    S('S4', '도움(정리한 이름)')

    def rep_rows(first, label, stem):
        for k in range(1, 4):
            r = first + k - 1
            S(f'K{r}', f'{label} {k}')
            F(f'P{r}', f'IF({stem}="","",{stem}&"{k}-")')
            F(f'Q{r}', f'IF($P{r}="","",IFERROR({AGG}(15,6,ROW({RA})/({BLK}*({NN}=$P{r})),2),""))')
            F(f'L{r}', f'IF($P{r}="","",IF(ISNUMBER($Q{r}),"같은 이름 2개 이상",IFERROR({AGG}(15,6,ROW({RA})/({BLK}*({NN}=$P{r})),1),"")))')
            F(f'N{r}', f'IF($M{r}<>"",$M{r},$L{r})')
            F(f'O{r}', f'IF(ISNUMBER($N{r}),INDEX({R},$N{r},{NAMEC})&"","")')

    def status(r, a, b_):
        F(f'N{r}', f'IF(OR(COUNT($N${a}:$N${b_})=0,SUMPRODUCT(($N${a}:$N${b_}<>"")*ISTEXT($N${a}:$N${b_}))>0),"{CHK}","정상")')

    # 현장바탕(FB)
    rep_rows(6, '현장바탕', FB_STEM)
    S('K9', '현장바탕 이름 기준')
    F('L9', f'IFERROR({AGG}(15,6,ROW({RA})/({BLK}*ISNUMBER(FIND("-"&UPPER(TRIM({SET_FB}))&"-",{NN}))),1),"")')
    # 자동으로 정했을 때 앞부분이 다른 현장바탕 이름(다른 굴뚝 자료)이 또 있으면 어느 것인지 모름 → 직접 지정해야
    FBTOK = f'ISNUMBER(FIND("-"&UPPER(TRIM({SET_FB}))&"-",{NN}))'
    F('T9', f'IF(OR($M$9<>"",{FB_STEM}=""),"",IFERROR({AGG}(15,6,ROW({RA})/({BLK}*{FBTOK}*(LEFT({NN},LEN({FB_STEM}))<>{FB_STEM})),1),""))')
    F('U9', f'IF(ISNUMBER($T$9),"다른 현장바탕 이름도 있음("&INDEX({R},$T$9,{NAMEC})&"): M9 에 직접 지정","")')
    F('N9', f'IF(OR(COUNT($N$6:$N$8)=0,SUMPRODUCT(($N$6:$N$8<>"")*ISTEXT($N$6:$N$8))>0,ISNUMBER($T$9)),"{CHK}","정상")')
    F('O9', f'IF($M$9<>"",$M$9,IF(ISNUMBER($L$9),INDEX({R},$L$9,{NAMEC})&"",""))')
    F('S9', f'IF($O$9="","",{NORM("$O$9")})')
    F('P9', STEM('$S$9'))
    # 시료
    rep_rows(11, '시료', SM_STEM)
    S('K14', '시료 이름 기준')
    SAMPLELIKE = f'(LEN({NN})>1)*(MMULT(--ISNUMBER(FIND("-"&UPPER(TRIM({TOKENS}))&"-",{NN})),{ONES_TOK})=0)*ISNUMBER(-MID({NN},LEN({NN})-1,1))'
    F('L14', f'IFERROR({AGG}(15,6,ROW({RA})/({BLK}*{SAMPLELIKE}),1),"")')
    # 자동(첫 시료 모양 이름)으로 정했을 때, 다른 앞부분의 시료 모양 이름이 또 있으면 어느 시료인지 모름 → 직접 지정해야
    S('T4', '다른 시료 모양 이름 줄')
    F('T14', f'IF(OR($M$14<>"",ISNUMBER($R$14),{SM_STEM}=""),"",IFERROR({AGG}(15,6,ROW({RA})/({BLK}*{SAMPLELIKE}*(LEFT({NN},LEN({SM_STEM}))<>{SM_STEM})),1),""))')
    # 현장바탕과 시료의 굴뚝 번호(이름 속 '#' 토막, 예: #A14)가 서로 다르면 다른 굴뚝 시료 → 직접 지정해야
    #   (둘 중 하나라도 '#' 토막이 없으면 비교하지 않음: FB_1-1처럼 굴뚝 번호 없는 현장바탕 이름은 그대로 씀)
    tok = lambda x: f'IFERROR(MID({x},FIND("#",{x}),FIND("-",{x}&"-",FIND("#",{x}))-FIND("#",{x})),"")'
    MISMATCH = f'AND($M$14="",{tok("$S$9")}<>"",{tok("$S$14")}<>"",{tok("$S$9")}<>{tok("$S$14")})'
    F('N14', f'IF(OR(COUNT($N$11:$N$13)=0,SUMPRODUCT(($N$11:$N$13<>"")*ISTEXT($N$11:$N$13))>0,ISNUMBER($T$14),{MISMATCH}),"{CHK}","정상")')
    F('U14', f'IF({MISMATCH},"현장바탕과 시료의 굴뚝 번호가 다름: M14 에 직접 지정","")')
    F('Q14', f'IF({FB_STEM}="","",IF(SUBSTITUTE({FB_STEM},"-"&UPPER(TRIM({SET_FB}))&"-","-")={FB_STEM},"",SUBSTITUTE({FB_STEM},"-"&UPPER(TRIM({SET_FB}))&"-","-")))')
    F('R14', f'IF($Q$14="","",IFERROR({AGG}(15,6,ROW({RA})/({BLK}*(({NN}=$Q$14&"1-")+({NN}=$Q$14&"2-")+({NN}=$Q$14&"3-"))),1),""))')
    F('S14', f'IF($M$14<>"",{NORM("$M$14")},IF(ISNUMBER($L$14),{NORM(f"INDEX({R},$L$14,{NAMEC})")},""))')
    F('P14', f'IF($M$14<>"",{STEM("$S$14")},IF(ISNUMBER($R$14),$Q$14,{STEM("$S$14")}))')
    F('O14', f'IF($M$14<>"","직접 지정: "&$M$14,IF(ISNUMBER($R$14),"현장바탕 이름에서 ("&INDEX({R},$R$14,{NAMEC})&")",IF(ISNUMBER($L$14),"첫 시료 모양 이름 ("&INDEX({R},$L$14,{NAMEC})&")"&IF(ISNUMBER($T$14)," - 다른 시료 이름도 있음("&INDEX({R},$T$14,{NAMEC})&"): M14 에 직접 지정",""),"없음")))')
    # 블록·설정
    S('K16', '농도 블록 머리글 줄'); S('K17', '이름 열 번호'); S('K18', '농도 블록 끝 줄')
    F('L16', f'IFERROR({AGG}(15,6,ROW({RA})/((MMULT(--ISNUMBER(FIND("|"&UPPER(TRIM({SET_NAMEHDR}))&"|","|"&UPPER(TRIM({R}&""))&"|")),{ONES52})>0)*(MMULT(--ISNUMBER(FIND(UPPER({SET_UNIT}),UPPER({R}&""))),{ONES52})>0)),1),"{CHK}")')
    F('L17', f'IFERROR({AGG}(15,6,COLUMN({R1})/ISNUMBER(FIND("|"&UPPER(TRIM({SET_NAMEHDR}))&"|","|"&UPPER(TRIM(INDEX({R},{HDR},0)&""))&"|")),1),"{CHK}")')
    F('L18', f'IFERROR({AGG}(15,6,ROW({RA})/((ROW({RA})>{HDR})*ISNUMBER(FIND("|"&UPPER(TRIM({SET_NAMEHDR}))&"|","|"&UPPER(TRIM(INDEX({R},0,{NAMEC})&""))&"|"))),1)-1,ROWS({RA}))')
    S('K19', '이름 열 머리글'); S('L19', 'Sample Id')
    S('K20', '농도 단위 표시'); S('L20', '(mg/L)')
    S('K21', '현장바탕 이름 표시'); S('L21', 'FB')
    S('K23', '시료가 아닌 이름 표시 (시료 이름 자동 찾기에서 뺌) ↑ 22줄 L~Y')
    S('K22', '시료 아닌 이름')
    for i, t in enumerate(['MBS', 'MB', 'QC', 'CCV', 'CCB', 'ICV', 'ICB', 'CALIB', 'STD', 'BLANK', 'BLK', 'FB', 'RINSE', 'CHECK']):
        S(f'{"LMNOPQRSTUVWXY"[i]}22', t)
    S('K24', '직접 지정: M6~M8·M11~M13 에 기기 자료 줄 번호, M9·M14 에 시료 이름 하나를 넣으면 자동 대신 그것을 씀')

    # 원소 열 (계산과정 C~I 열 아래, 41~46줄)
    S('A40', '기기 자료 위치(자동) · 원소 열 (인쇄 안 됨)')
    S('A41', '원소 기호'); S('A42', '원래 머리글 (같은 원소 열이 여럿이면 단위 앞 글자가 이것과 똑같은 열 하나)'); S('A43', '같은 원소 둘째 열')
    S('A44', '찾은 열 번호'); S('A45', '찾은 머리글'); S('A46', '상태')
    H = f'TRIM(SUBSTITUTE(SUBSTITUTE(INDEX({R},{HDR},0)&"",CHAR(10)," "),CHAR(13)," "))'
    for col, (sym, base) in sorted(elem_cols.items()):
        S(f'{col}41', sym); S(f'{col}42', base)
        cond = f'(UPPER(LEFT({H},LEN({col}$41)+1))=UPPER({col}$41)&" ")*ISNUMBER(FIND(UPPER({SET_UNIT}),UPPER({H})))'
        F(f'{col}43', f'IFERROR({AGG}(15,6,COLUMN({R1})/({cond}),2),"")')
        # 같은 원소 열이 여럿이면 단위 앞 머리글이 원래 머리글과 똑같은 열 하나만 (앞부분만 같은 'uncorrected'·'Axial' 같은 열은 아님), 없거나 둘 이상이면 기기 자료 확인
        exact = f'(UPPER(TRIM(LEFT({H},FIND("(",{H}&"(")-1)))=UPPER({col}$42))'
        F(f'{col}44', f'IF(NOT(ISNUMBER({HDR})),"{CHK}",IF(NOT(ISNUMBER({col}$43)),IFERROR({AGG}(15,6,COLUMN({R1})/({cond}),1),"{CHK}"),'
                      f'IF(SUMPRODUCT({cond}*{exact})=1,{AGG}(15,6,COLUMN({R1})/({cond}*{exact}),1),"{CHK}")))')
        F(f'{col}45', f'IF(ISNUMBER({col}$44),INDEX({R},{HDR},{col}$44)&"","")')
        F(f'{col}46', f'IF(AND(ISNUMBER({col}$44),{FB_STAT}="정상",{SM_STAT}="정상"),"정상","{CHK}")')

    # ── 3. 원래 수식 바꾸기: 고정 칸 → INDEX(기기 자료, 찾은 줄, 찾은 열)
    role_of = {16: (6, FB_STAT), 17: (7, FB_STAT), 18: (8, FB_STAT), 19: (11, SM_STAT), 20: (12, SM_STAT), 21: (13, SM_STAT)}
    changed = {}
    for (col, rr), cells in sorted(reads.items()):
        for cell in cells:
            orig = f(cell)
            ccol = re.match(r'[A-Z]+', cell).group(0)
            crow = int(re.search(r'\d+', cell).group(0))
            if rr == 13:                                   # 원소 머리글
                new = f'IF(ISNUMBER({ccol}${COLROW}),INDEX({R},{HDR},{ccol}${COLROW}),"{CHK}")'
            elif col == 'B':                               # 시료 이름
                hr, st = role_of[rr]; assert hr == crow
                new = f'IF({st}<>"정상","{CHK}",IF(ISNUMBER($N{hr}),INDEX({R},$N{hr},{NAMEC}),""))'
            else:                                          # 값
                hr, st = role_of[rr]; assert hr == crow
                ref = re.compile(rf"'Raw data'!\$?{col}\$?{rr}(?![0-9])")
                body = ref.sub(f'INDEX({R},$N{hr},{ccol}${COLROW})', orig).replace('CHAR(160)', f'"{NBSP}"')
                new = (f'IF(OR({st}<>"정상",NOT(ISNUMBER({ccol}${COLROW}))),"{CHK}",'
                       f'IF(ISNUMBER($N{hr}),{body},""))')
            changed[cell] = new
    for cell, new in changed.items():
        F(cell, new)
    # 평균·결과: 역할이나 원소 열을 못 찾았으면 글로 알림
    for col in elem_cols:
        for avg, rng in ((9, f'{col}6:{col}8'), (14, f'{col}11:{col}13')):
            F(f'{col}{avg}', f'IF(COUNTIF({rng},"{CHK}")>0,"{CHK}",{f(f"{col}{avg}")})')
        for rr in (25, 27):
            F(f'{col}{rr}', f'IF(OR({col}$9="{CHK}",{col}$14="{CHK}"),"{CHK}",{f(f"{col}{rr}")})')

    # ── 4. 원소 시트: 평균·결과·측정결과 글 전달, 검정곡선 표 (곡선 블록 안 줄만), 차트 자료
    metal = ['구리화합물', '납화합물', '아연화합물', '크로뮴화합물', '니켈화합물', '카드뮴화합물', '베릴륨화합물']
    for sh in metal:
        w = b.wb[sh]
        g = lambda ref: w[ref].value[1:]
        ccol = re.search(r'계산과정!\$?([A-Z]+)', w['D22'].value).group(1)
        b.setf(sh, 'E22', f'IF(COUNTIF(D22:D24,"{CHK}")>0,"{CHK}",{g("E22")})')
        b.setf(sh, 'G22', f'IF(COUNTIF(F22:F24,"{CHK}")>0,"{CHK}",{g("G22")})')
        b.setf(sh, 'J22', f'IF(OR(E22="{CHK}",G22="{CHK}"),"{CHK}",{g("J22")})')
        d17 = g('D17')
        key = 'IF(OR(J22&""="실측산소 입력"'
        i = d17.index(key)
        j = find_close(d17, i + 2)          # IF( 의 짝
        d17 = d17[:i] + f'IF(OR(J22&""="{CHK}",L22&""="{CHK}"),"{CHK}",' + d17[i:j + 1] + ')' + d17[j + 1:]
        b.setf(sh, 'D17', d17)
        if not curve_fix:
            continue
        # 검정곡선 위치 도움 칸 (인쇄 범위 A1:L60 밖, X~AA 열)
        CV = '검정곡선!$B$1:$B$3000'
        b.setv(sh, 'X29', '검정곡선 위치(자동, 인쇄 안 됨)')
        b.setv(sh, 'X30', '곡선 제목 줄')
        b.setf(sh, 'Y30', f'IFERROR(MATCH(IF(계산과정!${ccol}$45="",계산과정!${ccol}$41&" ",TRIM(LEFT(계산과정!${ccol}$45,FIND(CHAR(10),계산과정!${ccol}$45&CHAR(10))-1)))&"*",{CV},0),'
                             f'IFERROR(MATCH(계산과정!${ccol}$41&" *",{CV},0),"{CHK}"))')
        b.setv(sh, 'X31', '머리글 줄 (Sample Id)')
        b.setf(sh, 'Y31', f'IFERROR($Y$30-1+MATCH(계산과정!$L$19,INDEX({CV},$Y$30):검정곡선!$B$3000,0),"{CHK}")')
        b.setv(sh, 'X32', '표준 줄 수')
        b.setf(sh, 'Y32', f'IFERROR({AGG}(15,6,ROW({CV})/((ROW({CV})>$Y$31)*(LEN(TRIM({CV}&""))=0)),1)-$Y$31-1,"{CHK}")')
        # 표 칸 수는 양식 그대로 (구리 등 6줄 33~38, 아연 8줄 33~40): 없던 줄에 새 칸을 만들지 않음 (인쇄 모양 그대로)
        last = max(r for r in range(33, 41) if w[f'E{r}'].value is not None)
        b.setv(sh, 'X33', '확인')
        b.setf(sh, 'Y33', f'IF(NOT(ISNUMBER($Y$32)),"{CHK}",IF($Y$32>{last - 32},"표 칸({last - 32}줄)보다 표준이 많음","정상"))')
        b.setv(sh, 'Z32', '차트 농도'); b.setv(sh, 'AA32', '차트 세기')
        for r in range(33, last + 1):
            k = r - 32
            for c, src in (('E', 'B'), ('G', 'D'), ('I', 'C')):
                miss = f'"{CHK}"' if (r == 33 and c == 'E') else '""'
                b.setf(sh, f'{c}{r}', f'IF(NOT(ISNUMBER($Y$32)),{miss},IF({k}<=$Y$32,INDEX(검정곡선!${src}$1:${src}$3000,$Y$31+{k}),""))')
            b.setf(sh, f'Z{r}', f'IF(ISNUMBER(G{r}),G{r},NA())')
            b.setf(sh, f'AA{r}', f'IF(ISNUMBER(I{r}),I{r},NA())')
    if curve_fix:
        # 차트가 표 대신 차트 자료 칸(Z·AA, 곡선 블록 밖은 #N/A → 점 안 찍힘)을 보게
        for p in [p for p in b.parts if re.match(r'xl/charts/chart\d+\.xml$', p)]:
            x = b.text(p)
            x = re.sub(r'(<c:f>[^!<]+!)\$G\$33:\$G\$(38|40)(</c:f>)', r'\1$Z$33:$Z$40\3', x)
            x = re.sub(r'(<c:f>[^!<]+!)\$I\$33:\$I\$(38|40)(</c:f>)', r'\1$AA$33:$AA$40\3', x)
            b.put(p, x)
    # dimension 고치기
    s = b.sx(CALC)
    s = re.sub(r'<dimension ref="[^"]*"/>', '<dimension ref="A1:Y46"/>', s)   # (U9·U14 알림 글 포함)
    b.setsx(CALC, s)
    b.finish(dst)
    return b, elem_cols, changed


if __name__ == '__main__':
    bk, ec, ch = build(sys.argv[1], sys.argv[2], curve_fix=(len(sys.argv) < 4 or sys.argv[3] != 'nocurve'))
    print('elements', ec)
    print('changed cells', len(ch))
