# 비소화합물 시험기록부: 기기 자료(rawdata(As))를 시료 이름·머리글로 찾게 바꾼 시제품을 만든다 (원본 파일은 손대지 않음)
# 사용: python3 build.py <golden.xlsx> <out.xlsx>
import sys, os, re
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))   # tools/labform (tplkit)
from tplkit import Book
NBSP = '\u00a0'      # CHAR(160)은 코드 페이지를 따라 U+00A0이 아닐 수 있음 → 글자 그대로

CALC = '계산과정(As)'
REC = '시험기록부(As)'
RAWQ = "'rawdata(As)'"
RAW = f"{RAWQ}!$A$1:$AZ$3000"
ROWS = f"ROW({RAWQ}!$A$1:$A$3000)"
COLS = f"COLUMN({RAWQ}!$A$1:$AZ$1)"
C = f"'{CALC}'!"          # 기록부에서 계산과정 칸을 가리킬 때
MSG = '기기 자료 확인'

# 이름 열 전체(배열)와 정규화: 대소문자·빈칸(보통/NBSP/전각)·'_'↔'-' 무시
NAMES = f"INDEX({RAW},0,$Q$4)"
NN = f'UPPER(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({NAMES}&"","_","-")," ",""),"{NBSP}",""),"　",""))'


def nkey(cell):
    return f'UPPER(SUBSTITUTE(SUBSTITUTE({cell},"_","-")," ",""))'


def nh(hr):
    """머리글 줄(hr)의 칸 글을 정규화한 가로 배열"""
    return f'UPPER(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(INDEX({RAW},{hr},0)&"",CHAR(10),""),CHAR(13),"")," ",""),"{NBSP}",""))'


AKEY = 'UPPER(SUBSTITUTE($Q$5," ",""))'


def cond_conc(hr):
    h = nh(hr)
    unit = (f'(ISNUMBER(SEARCH("G/ML",{h}))*(1-ISNUMBER(SEARCH("NG/ML",{h})))*(1-ISNUMBER(SEARCH("MG/ML",{h})))'
            f'+ISNUMBER(SEARCH("MG/L",{h}))+ISNUMBER(SEARCH("PPM",{h}))>0)')
    return f'(LEFT({h},LEN({AKEY}))={AKEY})*{unit}'


def cond_cps(hr):
    h = nh(hr)
    return f'(LEFT({h},LEN({AKEY}))={AKEY})*ISNUMBER(SEARCH("CPS",{h}))'


# 표준 이름: 앞부분($Q$6, 예 'As') + 마지막 낱말 = 농도
LAST = (f'TRIM(RIGHT(SUBSTITUTE(TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({NAMES}&"","_"," "),"-"," "),"{NBSP}"," "))," ",REPT(" ",99)),99))')
PRE = f'(UPPER(LEFT(TRIM(SUBSTITUTE({NAMES}&"","{NBSP}"," ")),LEN($Q$6)))=UPPER($Q$6))'

GROUPS = [  # (첫 줄, 이름, 열쇠 3개, 열 찾기 줄)
    (9, '입자상 시료', ['-P-1-1', '-P-1-2', '-P-1-3'], 37),
    (12, '입자상 FB', ['-P-FB-1-1', '-P-FB-1-2', '-P-FB-1-3'], 38),
    (15, '가스상 시료', ['-G-1-1', '-G-1-2', '-G-1-3'], 39),
    (18, '가스상 FB', ['-G-FB-1-1', '-G-FB-1-2', '-G-FB-1-3'], 40),
]
STDS = [  # (첫 줄, 이름, 기록부 농도 첫 칸 줄, 기록부 표 첫 줄, 검정곡선 열 찾기 줄)
    (21, '입자상 표준', 34, 41),
    (28, '가스상 표준', 72, 42),
]


def build(src, dst):
    b = Book(src)
    sv = lambda ref, v: b.setv(CALC, ref, v)
    # 파일 안에는 엑셀 2010 함수 이름을 _xlfn. 붙여 저장해야 엑셀·리브레오피스가 읽는다
    X = lambda f: f.replace('AGGREGATE(', '_xlfn.AGGREGATE(')
    sf = lambda ref, f: b.setf(CALC, ref, X(f))

    # ── 도우미 칸 (인쇄 영역 A1:N27 밖, P~U열) ──
    sv('P1', '기기 자료 위치(자동)')
    sv('P2', "rawdata(As) 시트에서 시료 이름·머리글로 찾은 줄·열. Q열 글(찾을 이름 끝·성분·표준 이름 앞부분)은 이름 규칙이 바뀔 때만 고치고 나머지 수식은 손대지 마세요. 못 찾거나 겹치면 결과 칸에 '기기 자료 확인'")
    sv('P4', "이름 열 번호 (머리글 'Sample Id')")
    sf('Q4', f'IFERROR(AGGREGATE(15,6,COLUMN({RAW})/(UPPER(SUBSTITUTE(SUBSTITUTE({RAW}&""," ",""),"{NBSP}",""))="SAMPLEID"),1),"")')
    sv('P5', '값 열 머리글의 성분 (앞부분)')
    sv('Q5', 'AsO 91')
    sv('P6', '표준 이름 앞부분 (뒤 낱말 = 농도)')
    sv('Q6', 'As')
    for ref, t in zip('PQRSTU', ['역할', '찾을 이름 끝 / 농도', '찾은 개수', '찾은 줄', '찾은 이름', '상태']):
        sv(f'{ref}8', t)

    for r0, label, keys, kr in GROUPS:
        rows = range(r0, r0 + 3)
        for i, (r, key) in enumerate(zip(rows, keys)):
            sv(f'P{r}', f'{label} 1-{i + 1}')
            sv(f'Q{r}', key)
            m = f'(RIGHT({NN},LEN({nkey(f"$Q{r}")}))={nkey(f"$Q{r}")})'
            sf(f'R{r}', f'IF($Q$4="",0,SUMPRODUCT(--{m}))')
            sf(f'S{r}', f'IF($R{r}=1,AGGREGATE(15,6,{ROWS}/{m},1),"")')
            sf(f'T{r}', f'IF($S{r}="","",INDEX({RAW},$S{r},$Q$4)&"")')
        S = f'$S${r0}:$S${r0 + 2}'
        # OR은 모든 인수를 계산하므로, 이름 열($Q$4)을 못 찾으면(기기 자료가 비었거나 머리글이 없음) SUMPRODUCT가 #VALUE! → 먼저 거름
        sf(f'U{r0}', f'IF($Q$4="","{MSG}",IF(OR(COUNT({S})=0,COUNTIF($R${r0}:$R${r0 + 2},">1")>0,$R${kr}="",'
                     f'SUMPRODUCT(({ROWS}>$Q${kr})*({ROWS}<MAX({S}))*({NN}="SAMPLEID"))>0),"{MSG}",""))')
        # 열 찾기: 이 묶음이 들어 있는 표의 머리글 줄 → AsO 91 농도 열
        sv(f'P{kr}', f'{label} 표: 성분 농도 열 (μg/mL·mg/L·ppm)')
        sf(f'Q{kr}', f'IF(COUNT({S})=0,"",IFERROR(AGGREGATE(14,6,{ROWS}/(({ROWS}<MIN({S}))*({NN}="SAMPLEID")),1),""))')
        sf(f'R{kr}', f'IF($Q${kr}="","",IF(SUMPRODUCT({cond_conc(f"$Q${kr}")})=1,AGGREGATE(15,6,{COLS}/({cond_conc(f"$Q${kr}")}),1),""))')
        sf(f'S{kr}', f'IF($R${kr}="","",INDEX({RAW},$Q${kr},$R${kr})&"")')

    for (r0, label, frow, kr), dk, sr in zip(STDS, [(37, 38), (39, 40)], ['$S$9:$S$14', '$S$15:$S$20']):
        # 검정곡선 표 = 이 상(입자상/가스상)의 자료 표 바로 위 표
        sv(f'P{kr}', f'{label.replace("표준", "검정곡선")} 표: 성분 cps 열')
        sf(f'Q{kr}', f'IF(COUNT($Q${dk[0]}:$Q${dk[1]})=0,"",IFERROR(AGGREGATE(14,6,{ROWS}/(({ROWS}<MIN($Q${dk[0]}:$Q${dk[1]}))*({NN}="SAMPLEID")),1),""))')
        sf(f'R{kr}', f'IF($Q${kr}="","",IF(SUMPRODUCT({cond_cps(f"$Q${kr}")})=1,AGGREGATE(15,6,{COLS}/({cond_cps(f"$Q${kr}")}),1),""))')
        sf(f'S{kr}', f'IF($R${kr}="","",INDEX({RAW},$Q${kr},$R${kr})&"")')
        sf(f'T{kr}', f'IF($Q${kr}="","",IFERROR(AGGREGATE(15,6,{ROWS}/(({ROWS}>$Q${kr})*(({NN}="")+({NN}="SAMPLEID"))),1)-1,3000))')
        # 같은 측정인지: 검정곡선 표 첫 줄과 이 상의 시료·FB 줄의 방법 파일(Method File)이 같아야 함 (그 열이 없으면 건너뜀)
        sf(f'U{kr}', f'IF($Q${kr}="","",IFERROR(AGGREGATE(15,6,{COLS}/({nh(f"$Q${kr}")}="METHODFILE"),1),""))')
        sf(f'V{kr}', f'IF(OR($U${kr}="",COUNT({sr})=0),"",IF(INDEX({RAW},$Q${kr}+1,$U${kr})&""=INDEX({RAW},MIN({sr}),$U${kr})&"","","다른 측정"))')
        inr = f'({ROWS}>$Q${kr})*({ROWS}<=$T${kr})'
        frng = f"'{REC}'!$F${frow}:$F${frow + 6}"
        for k in range(7):
            r = r0 + k
            fcell = f"'{REC}'!F{frow + k}"
            sv(f'P{r}', f'{label} {k + 1}')
            sf(f'Q{r}', f'IF({fcell}="","",{fcell})')
            eq = f'{inr}*{PRE}*(VALUE({LAST})=$Q{r})'
            sf(f'R{r}', f'IF(OR($Q${kr}="",NOT(ISNUMBER($Q{r}))),"",SUMPRODUCT(--ISNUMBER(1/({eq}))))')
            spare = f'{inr}*{PRE}*(VALUE({LAST})>0)*(COUNTIF({frng},VALUE({LAST}))=0)'
            sf(f'S{r}', f'IF($Q${kr}="","",IF(ISNUMBER($Q{r}),IF($R{r}=1,AGGREGATE(15,6,{ROWS}/({eq}),1),""),'
                        f"IFERROR(AGGREGATE(15,6,{ROWS}/({spare}),COUNTBLANK('{REC}'!$F${frow}:F{frow + k})),\"\")))")
            sf(f'T{r}', f'IF($S{r}="","",INDEX({RAW},$S{r},$Q$4)&"")')
            sf(f'U{r}', f'IF(ISNUMBER($Q{r}),IF(OR($S{r}="",$R${kr}="",$V${kr}<>""),"{MSG}",""),IF(AND($S{r}<>"",OR($R${kr}="",$V${kr}<>"")),"{MSG}",""))')
    for ref, t in zip('PQRSTUV', ['열 찾기 (표)', '머리글 줄', '찾은 열', '찾은 머리글', '표 끝 줄', '방법 파일 열', '같은 측정 확인']):
        sv(f'{ref}36', t)

    # ── 계산과정: 고정 위치 읽기 → INDEX(이름·머리글로 찾은 줄·열) ──
    def val(row, col):
        x = f'INDEX({RAW},{row},{col})'
        return (f'IF(TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","{NBSP}"," "),"　"," "))="","",'
                f'IF(ISNUMBER({x}),MAX({x},0),IFERROR(MAX(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","{NBSP}"," "),"　"," "))),0),0)))')

    plan = [  # (이름 칸 열, 값 칸 열, 첫 줄, 묶음 첫 도우미 줄, 열 찾기 줄, 질량 열, 부피 칸)
        ('D', 'E', 5, 9, 37, 'H', '$E$16'),
        ('D', 'E', 9, 12, 38, 'H', '$E$16'),
        ('J', 'K', 5, 15, 39, 'N', '$F$16'),
        ('J', 'K', 9, 18, 40, 'N', '$F$16'),
    ]
    for nc, vc, cr0, hr0, kr, mc, vol in plan:
        for i in range(3):
            cr, hr = cr0 + i, hr0 + i
            sf(f'{nc}{cr}', f'IF($S${hr}="","",INDEX({RAW},$S${hr},$Q$4))')
            sf(f'{vc}{cr}', f'IF($U${hr0}<>"",$U${hr0},IF($S${hr}="","",{val(f"$S${hr}", f"$R${kr}")}))')
            sf(f'{mc}{cr}', f'IF({vc}{cr}="","",IF(ISNUMBER({vc}{cr}),{vc}{cr}*{vol},{vc}{cr}))')
    T = lambda c: f'{c}&""="{MSG}"'
    # 실측산소: 숫자(숫자 모양 글자 포함)로 읽어 비었거나·숫자가 아니거나·21 % 이상이면 "실측산소 입력" (다른 기록부 O2_FIX와 같은 규칙)
    O2V = f'IFERROR(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE($E$22&"","{NBSP}"," "),"　"," "))),-1)'
    sf('H8', f'IF(COUNTIF(H5:H7,"{MSG}")>0,"{MSG}",IFERROR(IF(AVERAGE(H5:H7)<0,0,AVERAGE(H5:H7)),""))')
    sf('H12', f'IF(COUNTIF(H9:H11,"{MSG}")>0,"{MSG}",IFERROR(IF(AVERAGE(H9:H11)<0,0,AVERAGE(H9:H11)),""))')
    sf('N8', f'IF(COUNTIF(N5:N7,"{MSG}")>0,"{MSG}",IFERROR(AVERAGE(N5:N7),""))')
    sf('N12', f'IF(COUNTIF(N9:N11,"{MSG}")>0,"{MSG}",IFERROR(IF(AVERAGE(N9:N11)<0,0,AVERAGE(N9:N11)),""))')
    sf('H13', f'IF(OR({T("H8")},{T("H12")}),"{MSG}",IFERROR(IF((H8-H12)<0,0,(H8-H12)),""))')
    sf('N13', f'IF(OR({T("N8")},{T("N12")}),"{MSG}",IFERROR(IF((N8-N12)<0,0,(N8-N12)),""))')
    sf('E25', f'IF(OR({T("H13")},{T("N13")}),"{MSG}",IFERROR(((H13+N13)/$E$23),""))')
    sf('F25', f'IF(OR(E21="",E21="-",E21="X"),"",IF(OR({T("H13")},{T("N13")}),"{MSG}",IF(OR(E22="",{O2V}<0,{O2V}>=21),"실측산소 입력",((H13+N13)/$E$23)*((21-$E$21)/(21-{O2V})))))')
    sf('E27', f"IF({T('E25')},E25,IFERROR(IF(ISNUMBER(E25*22.41/74.92),TRUNC(ROUND(E25*22.41/74.92,'기준'!$E$2+5),'기준'!$E$2),E25*22.41/74.92),\"\"))")

    # ── 시험기록부 ──
    rf = lambda ref, f: b.setf(REC, ref, X(f))
    for r0, label, frow, kr in STDS:
        for k in range(7):
            hr, rr = r0 + k, frow + k
            for col, vcol in (('D', f'{C}$Q$4'), ('H', f'{C}$R${kr}')):
                x = f'INDEX({RAW},{C}$S${hr},{vcol})'
                xv = f'IFERROR(VALUE(TRIM({x})),{x})' if col == 'H' else x     # 값 칸: 숫자 모양 글자도 숫자로 (표 서식·차트)
                rf(f'{col}{rr}', f'IF({C}$U${hr}<>"",{C}$U${hr},IF({C}$S${hr}="","",IF({x}="","",{xv})))')
        fr, lr = frow, frow + 4
        cnt = f'COUNTIF(H{fr}:I{lr},"{MSG}")>0'
        ar = frow + 20  # 54 / 92
        rf(f'O{ar}', f'IF({cnt},"{MSG}",IFERROR(SLOPE(H{fr}:I{lr},F{fr}:G{lr}),""))')
        rf(f'P{ar}', f'IF({cnt},"{MSG}",IFERROR(INTERCEPT(H{fr}:I{lr},F{fr}:G{lr}),""))')
        rf(f'Q{ar}', f'IF({cnt},"{MSG}",IFERROR(RSQ(H{fr}:I{lr},F{fr}:G{lr}),""))')
        rf(f'R{ar}', f'IF(O{ar}&""="{MSG}",O{ar},IFERROR((N{ar}-P{ar})/O{ar},""))')
    for c in ('E23', 'G23', 'E26', 'G26'):
        src_ = {'E23': 'D23:D25', 'G23': 'F23:F25', 'E26': 'D26:D28', 'G26': 'F26:F28'}[c]
        rf(c, f'IF(COUNTIF({src_},"{MSG}")>0,"{MSG}",IFERROR(AVERAGE({src_}),""))')
    j23 = b.wb[REC]['J23'].value[1:]
    rf('J23', f'IF({C}E27&""="{MSG}","{MSG}",{j23})')
    d18 = b.wb[REC]['D18'].value[1:]
    rf('D18', f'IF(OR(J23&""="{MSG}",L23&""="{MSG}"),"{MSG}",{d18})')

    # 도우미 열 너비 (T: 찾은 이름, U: 상태)
    s = b.sx(CALC)
    s = s.replace('<col min="20" max="16384" width="8.88671875" style="102"/>',
                  '<col min="20" max="20" width="34" style="102" customWidth="1"/><col min="21" max="21" width="16" style="102" customWidth="1"/>'
                  '<col min="22" max="16384" width="8.88671875" style="102"/>')
    b.setsx(CALC, s)
    for sh in (CALC, REC):
        b.drop_cached(sh)
    b.finish(dst)
    return b.log


if __name__ == '__main__':
    log = build(sys.argv[1], sys.argv[2])
    print(len(log), 'cells written')
