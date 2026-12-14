# 원본 기록부의 계산 수식 오류 고치기 (결과 수식 앞 단계). 독립 수식 감사(LibreOffice에 값을 넣어 재현)로 찾고,
# 원본 파일·공정시험기준 원문으로 하나씩 확인한 것만 고친다. 각 항목에 근거를 적는다.
import re, os, posixpath

VOCS = ['Benzene', '1,3-Butadiene', 'Dichloromethane', 'Trichloroethylene', 'Tetrachloroethylene', '1,2-Dichloroethane',
        'Chloroform', 'Acrylonitrile', 'Styrene', 'Ethylbenzene', 'Carbon tetrachloride', 'VInyl chloride']

# 파일 이름 조각 → [(시트, 칸, 새 값(=으로 시작하면 수식), 까닭)]
FIXES = {
    'PAHs': [
        ('시험기록부', 'J21', '=AVERAGE(I24:I26)-AVERAGE(I21:I23)',
         '시료 − 현장바탕으로 (원본은 21~23행 현장바탕(FB) − 24~26행 시료로 거꾸로 빼서 시료가 늘 음수·불검출)'),
    ],
    '중금속': [
        ('베릴륨화합물', 'J22', '=IF((E22-G22)*100/I22<0,0,(E22-G22)*100/I22)',
         '베릴륨 농도를 자기 시트 값으로 (원본은 계산과정 H25 = 카드뮴 열을 읽음. 다른 6종과 같은 식)'),
        ('베릴륨화합물', 'D20', None, '머리글 "Cd" → "Be"'),
        ('시험기록부-금속화합물', 'A16', '납화합물', '요약에 빠진 납 (수식은 있고 물질 이름만 비어 있었음)'),
        ('시험기록부-금속화합물', 'A17', '카드뮴화합물', '요약에 빠진 카드뮴'),
        ('시험기록부-금속화합물', 'A18', '베릴륨화합물', '요약에 빠진 베릴륨'),
    ],
    '이황화메틸': [
        (None, 'I32', None, '최종 농도를 ppb 그대로 (원본은 이황화탄소 양식의 ppb→ppm 환산 /1000이 남아 결과가 1000배 작음. 머리글·기준·방법검출한계는 ppb)'),
        (None, 'J27', 'ppb', '허가배출기준 단위를 결과 단위(ppb)와 같게 (원본 ppm이면 초과 비교가 1000배 어긋남)'),
    ],
    '브롬': [('계산과정', 'N3', None, '표준상태 시료채취량 분모를 760 mmHg로 (ES 01502.3 식 4: (Pa+Pm)/760. 원본은 대기압으로 나눔)')],
    '브로민': [('계산과정', 'N3', None, '표준상태 시료채취량 분모를 760 mmHg로 (ES 01502.3 식 4)')],
    '불소': [('계산과정', 'N3', None, '표준상태 시료채취량 분모를 760 mmHg로 (ES 01311.2 식: (Pa+Pm)/760)')],
    '플루오린': [('계산과정', 'N3', None, '표준상태 시료채취량 분모를 760 mmHg로 (ES 01311.2)')],
    '염화수소': [('계산과정', 'N3', None, '표준상태 시료채취량 분모를 760 mmHg로 (ES 01305.1e 식: (Pa+Pm)/760)')],
    'VOCs': [('시험기록부-VOCs', 'A37', 'Vinyl chloride', '요약에 빠진 염화바이닐 (수식은 있고 물질 이름만 비어 있었음; 시트 이름 VInyl chloride와는 대소문자만 달라 INDIRECT로 찾아짐)')],
}


def blank(x):
    """x가 비었거나 띄어쓰기뿐(보통 띄어쓰기·줄바꿈 없는 띄어쓰기 U+00A0·전각 U+3000)이면 참"""
    # U+00A0은 글자 그대로 넣음: CHAR(160)은 코드 페이지를 따라 한국어 윈도우 엑셀(cp949)·UTF-8 LibreOffice에서는 U+00A0이 아님
    return f'TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","\u00a0"," "),"　"," "))=""'


def dilf(x):
    """희석배수 칸 x: 비면 1, 숫자는 그대로, "2"·"2배"·"x2"·"X2"·"×2"·"*2"·"2배 희석" 같은 글자는 숫자로, 그래도 읽을 수 없으면 1
    (v2.3.2 3차 재검증: 기록부마다 빈 희석배수가 0이거나 1이고, 숫자 모양 글자를 1로 보던 것을 하나로)"""
    cl = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({clean(x)},"희석",""),"배",""),"×",""),"x",""),"X",""),"*","")," ","")'   # 전각·줄바꿈 없는 띄어쓰기도 지움
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE({cl}),1))'
    return f'IF({blank(x)},1,IF({v}=0,1,{v}))'     # 0도 1 (빈 칸을 옮겨 온 칸은 엑셀에서 숫자 0, LibreOffice에서 글자 "0")


def clean(x):
    """숫자로 바꾸기 전 글자 정리: 줄바꿈 없는 띄어쓰기(U+00A0)·전각 띄어쓰기(U+3000)도 지움 (TRIM은 보통 띄어쓰기만 지움)"""
    return f'TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","\u00a0"," "),"　"," "))'


def num0(x):
    """기기 값 x: 비면 빈칸(분석 안 함, 평균에서 뺌), 숫자는 그대로, 숫자 모양 글자(" 0.30 ")는 숫자로, 그 밖의 글자(n.a.·ND·"-")는 0(불검출)"""
    return f'IF({blank(x)},"",IF(ISNUMBER({x}),{x},IFERROR(VALUE({clean(x)}),0)))'


def pos(x):
    """기기 값 x (빈칸은 밖에서 거름): 숫자는 음수면 0, 숫자 모양 글자는 숫자로(음수면 0, 앞뒤 전각 띄어쓰기도 지움), 그 밖의 글자("-"·n.a.·ND·"<0.001")는 0"""
    return f'IF(ISNUMBER({x}),MAX({x},0),IFERROR(MAX(VALUE({clean(x)}),0),0))'


def num0p(x):
    """num0과 같고 음수는 0 (사용자 결정: 모든 기록부에서 기기 값 음수·"-"는 0, 빈칸만 평균에서 뺌)"""
    return f'IF({blank(x)},"",{pos(x)})'


def gcms(k, o):
    """GC/MS 표 한 줄(데이터 이름 k, 농도 o): 이름·농도가 모두 비면 분석 안 함(빈칸, 평균에서 뺌).
    이름이 있으면 분석한 것: 농도가 비거나(피크 없음) ND·n.a. 같은 글자면 0(불검출), 숫자 모양 글자는 숫자로"""
    return f'IF(AND({blank(k)},{blank(o)}),"",{pos(o)})'          # 음수는 0 (사용자 결정)


GCMS_WHY = '기기 표 한 줄: 데이터 이름·농도가 모두 비면 분석 안 함(평균에서 뺌), 이름이 있는데 농도가 비거나 ND면 0(불검출) (원본은 빈 바탕을 0으로 넣어 바탕 평균이 절반이 되거나, ND를 평균에서 뺌)'


def _vocs_fixes():
    """VOCs 12종을 1,3-Butadiene 식으로 통일: 희석배수 200/주입량을 한 번만(H열), 주입 반복은 평균, 음수는 숫자 0"""
    out = []
    for sh in VOCS:
        out += [(sh, f'L{r}', '=' + gcms(f'K{r - 34}', f'O{r - 34}'), GCMS_WHY) for r in range(51, 62)]
        for k, (r, lr) in enumerate([(32, 53), (33, 56), (34, 59)]):
            out += [(sh, f'N{lr}', f'=200/M{lr}', '희석배수 = 200 / 주입량 (Benzene은 원본이 거꾸로 주입량/200)'),
                    (sh, f'O{lr}', f'=IFERROR(AVERAGE(L{lr}:L{lr + 2}),"")', '반복 주입 평균, 희석배수는 여기서 곱하지 않음 (원본 4종은 여기와 H열에서 두 번 곱함). 주입값이 모두 비면 빈칸(분석 안 한 시료), 0을 적으면 0'),
                    (sh, f'D{r}', f'=O{lr}', '시료 농도 = 반복 주입 평균 (원본 6종은 첫 주입값만)'),
                    (sh, f'H{r}', f'=IF(D{r}="","",(D{r}*F{r})-G$32)', '분석 안 한 시료는 빈칸으로 평균에서 뺌(0을 적은 시료는 0으로 들어감), 음수도 숫자로 (Dichloromethane은 원본이 글자 "0.000"으로 바꿔 평균에서 빠짐)')]
        out.append((sh, 'O51', '=IFERROR(AVERAGE(L51:L52),0)', '바탕시료 평균을 미리 반올림하지 않음 (맺음은 결과 칸에서 한 번)'))
        out += [(sh, f'P{lr}', f'=IF(O{lr}="","",O{lr}-O$51)', '분석 안 한 시료는 빈칸 (빈칸 − 바탕은 엑셀에서 #VALUE!)') for lr in (53, 56, 59)]
        out += [(sh, f'B{r}', f'=IFERROR(LEFT(K{lr},FIND(".",K{lr})-1),K{lr}&"")', '시료명: 파일 이름에 점이 없거나 비면 그대로 (원본은 #VALUE!)') for r, lr in [(32, 53), (33, 56), (34, 59)]]
        out.append((sh, 'I32', '=IFERROR(IF((AVERAGE(H32:H34)/1000)<0,0,TRUNC(ROUND(AVERAGE(H32:H34)/1000,8),3)),"")', '시료 평균은 분석한 시료만 (원본은 빈 시료가 0으로 평균에 들어가 결과가 작아짐), 시료가 모두 비면 결과 빈칸'))
    return out


def apply(b, path):
    """b: tplkit.Book (물질 이름을 바꾼 뒤). 고친 내용 목록"""
    import os
    base = os.path.basename(path)
    todo = [x for k, v in FIXES.items() if k in base for x in v]
    if 'VOCs' in base:
        todo += _vocs_fixes()
    first = next((ws.title for ws in b.wb.worksheets if '시험기록부' in str(ws['A1'].value or '').replace(' ', '')), None)
    log = []
    for sheet, ref, val, why in todo:
        sheet = sheet or first
        if sheet not in b.sheets:
            continue
        cur = b.wb[sheet][ref].value
        new = val
        if ref == 'N3' and isinstance(cur, str):
            new = re.sub(r'\(\(K3\+J3\)/K3\)', '((K3+J3)/760)', cur)
            m_ = re.fullmatch(r'=ROUND\((.*),\s*\d\)', new)      # 염화수소: 시료량을 미리 반올림하지 않음
            if m_:
                new = '=' + m_.group(1)
        elif ref == 'I32' and '/1000' in str(cur) and '이황화메틸' in base:
            new = str(cur).replace('/1000', '')
        elif ref == 'D20' and isinstance(cur, str):
            new = cur.replace('Cd', 'Be')
        if new is None or new == cur:
            continue
        if isinstance(new, str) and new.startswith('='):
            b.setf(sheet, ref, new[1:])
        else:
            b.setv(sheet, ref, new)
        b.wb[sheet][ref].value = new
        log.append(f'{sheet}!{ref}: {why}')
    if ('브롬' in base or '브로민' in base) and '계산과정' in b.sheets and '시험기록부' in b.sheets:
        log += _bromine_o2(b)
    return log


def _bromine_o2(b):
    """브로민: 산소 보정 칸을 플루오린·염화수소(같은 이온크로마토그래피 양식)와 같게.
    원본은 계산과정 L3(기준 산소농도)·M3(실측산소)에 '-'만 적혀 있고 어느 식도 안 읽어, 허가배출기준에 표준산소 (n)이 있어도
    보정 없이 결과가 나왔다. 플루오린 원본과 같은 P3(표준산소 적용 값)·시험기록부 J21(P3가 있으면 그 값)을 넣고 L3·M3는 빈 입력 칸으로.
    L3은 뒤 단계(o2_excess)가 허가배출기준 괄호 안 숫자로 잇고, P3는 O2_FIX가 실측산소 확인·맺음 규칙을 붙인다."""
    C, R = '계산과정', '시험기록부'
    if b.wb[C]['P3'].value not in (None, ''):
        return []
    k = '(22.4/79.904)'
    s_val = b.style_of(C, 'O3'); s_hdr = b.style_of(C, 'O2')
    for ref in ('L3', 'M3'):
        b.setv(C, ref, None); b.wb[C][ref].value = None
    b.setv(C, 'P2', '최종 결과값\n표준산소 적용(ppm)', style=s_hdr); b.wb[C]['P2'].value = '최종 결과값\n표준산소 적용(ppm)'
    f3 = f'IF(L3="","",ROUND((((E3-F3)*100)/N3)*{k}*((21-L3)/(21-M3)),2)&"("&L3&")")'
    b.setf(C, 'P3', f3, style=s_val); b.wb[C]['P3'].value = '=' + f3
    j = f'IF(계산과정!P3="",(((F21-G21)*100)/I21)*{k},계산과정!P3)'
    b.setf(R, 'J21', j); b.wb[R]['J21'].value = '=' + j
    return ['계산과정!L3·M3·P3, 시험기록부!J21: 산소 보정 칸을 플루오린·염화수소와 같게 (원본은 L3·M3 "-"이고 보정 식이 없어 표준산소 (n)이 있어도 보정 안 됨)']



NEED_O2 = '실측산소 입력'
# 표준산소(허가배출기준 괄호 안)가 있을 때만 실측산소로 보정. 표준산소가 없으면 보정하지 않은 값, 있는데 실측산소가 비면 "실측산소 입력"
# 실측산소가 21 % 이상이면(보정식 분모가 0·음수) 같은 "실측산소 입력" (v2.3.3 독립 점검: 전에는 음수 보정값 → 불검출로 보였음, 프로그램과 같게)
# 암모니아·황화수소: 한 흡수액(회차)을 분석하지 않아 보정 전 값이 빈칸이면 보정값도 빈칸 (전에는 빈칸 × 보정 → #VALUE!)
# (사용자 결정. 원본은 실측산소가 비면 0 %로 보고 보정하거나, 괄호가 없으면 결과가 빈칸이었다)
# 파일 이름 조각 → [(시트, 칸, 새 수식)]
O2_FIX = {
    '황화수소': [('계산과정', 'P3', '=IF(OR(M3="",M3="-",M3="X"),"",IF(OR(N3="",N(N3)>=21),"{N}",IF(ISNUMBER(O6),O6*((21-M3)/(21-N3)),"")))'),
                 ('시험기록부', 'L21', '=IF(OR(계산과정!M3="",계산과정!M3="-",계산과정!M3="X"),"",IF(ISNUMBER(계산과정!P3),TEXT(ROUND(TRUNC(ROUND(계산과정!P3,\'기준\'!$E$2+5),\'기준\'!$E$2),\'기준\'!$F$2),IF(\'기준\'!$F$2=0,"0","0."&REPT("0",\'기준\'!$F$2)))&"("&계산과정!M3&")",계산과정!P3))')],   # 보정값 표시 칸: 맺음 규칙 같게, 최종 자리까지 0도 (6.0(12), 결과 칸과 같게), 글자면 그대로
    '수은': [('계산과정', 'R3', '=IF(O3="","",IF(OR(Q15="",Q15="-",Q15="X"),O3,IF(OR(Q16="",N(Q16)>=21),"{N}",IF(N(O3)>0,O3*((21-Q15)/(21-Q16)),0))))')],
    '암모니아': [('계산과정', 'R7', '=IF(OR(O4="",O4="-",O4="X"),"",IF(OR(P4="",N(P4)>=21),"{N}",IF(ISNUMBER(Q7),Q7*(21-O4)/(21-P4),"")))'),
                 ('계산과정', 'R13', '=IF(OR(O10="",O10="-",O10="X"),"",IF(OR(P10="",N(P10)>=21),"{N}",IF(ISNUMBER(Q13),Q13*(21-O10)/(21-P10),"")))')],
    '플루오린': [('계산과정', 'P3', '=IF(OR(L3="",L3="-",L3="X"),"",IF(OR(M3="",N(M3)>=21),"{N}",TEXT(ROUND((((E3-F3)*100)/N3)*(22.4/18.998)*((21-L3)/(21-M3)),2),IF(\'기준\'!$E$2=0,"0","0."&REPT("0",\'기준\'!$E$2)))&"("&L3&")"))')],
    '불소': [('계산과정', 'P3', '=IF(OR(L3="",L3="-",L3="X"),"",IF(OR(M3="",N(M3)>=21),"{N}",TEXT(ROUND((((E3-F3)*100)/N3)*(22.4/18.998)*((21-L3)/(21-M3)),2),IF(\'기준\'!$E$2=0,"0","0."&REPT("0",\'기준\'!$E$2)))&"("&L3&")"))')],
    '비소': [('계산과정(As)', 'F25', '=IF(OR(E21="",E21="-",E21="X"),"",IF(OR(E22="",N(E22)>=21),"{N}",((H13+N13)/$E$23)*((21-$E$21)/(21-$E$22))))')],
    '브로민': [('계산과정', 'P3', '=IF(OR(L3="",L3="-",L3="X"),"",IF(OR(M3="",N(M3)>=21),"{N}",TEXT(ROUND((((E3-F3)*100)/N3)*(22.4/79.904)*((21-L3)/(21-M3)),2),IF(\'기준\'!$E$2=0,"0","0."&REPT("0",\'기준\'!$E$2)))&"("&L3&")"))')],
    '브롬': [('계산과정', 'P3', '=IF(OR(L3="",L3="-",L3="X"),"",IF(OR(M3="",N(M3)>=21),"{N}",TEXT(ROUND((((E3-F3)*100)/N3)*(22.4/79.904)*((21-L3)/(21-M3)),2),IF(\'기준\'!$E$2=0,"0","0."&REPT("0",\'기준\'!$E$2)))&"("&L3&")"))')],
    '먼지': [('계산과정', 'N3', '=IF(OR(L$3="",L$3="-",L$3="X"),"",IF(OR(M3="",N(M3)>=21),"{N}",K3*((21-L3)/(21-M3))))'),
             ('시험기록부', 'J18', '=IF(OR(계산과정!L3="",계산과정!L3="-",계산과정!L3="X"),ROUND(계산과정!K3,2),계산과정!N3)')],
    '염화수소': [('계산과정', 'P3', '=IF(OR(L3="",L3="-",L3="X"),"",IF(OR(M3="",N(M3)>=21),"{N}",TEXT(ROUND((((E3-F3)*100)/N3)*(22.4/35.453)*((21-L3)/(21-M3)),2),IF(\'기준\'!$E$2=0,"0","0."&REPT("0",\'기준\'!$E$2)))&"("&L3&")"))')],
    'SOx': [('계산과정', f'I{r}', f'=IF(D{r}="","",IF(OR(F{r}="",F{r}="-",F{r}="X"),D{r},IF(OR(G{r}="",N(G{r})>=21),"{{N}}",D{r}*((21-F{r})/(21-G{r})))))') for r in range(5, 14)],
    '중금속': [('계산과정', f'{c}27', f'=IF(OR({c}$22="",{c}$22="-",{c}$22="X"),{c}25,IF(OR($C$23="",N($C$23)>=21),"{{N}}",{c}$25*((21-{c}$22)/(21-$C$23))))') for c in 'CDEFGHI'],
}
def o2v(x):
    """실측산소 칸 x를 숫자로 (숫자 모양 글자·앞뒤 띄어쓰기 포함), 비었거나 숫자가 아니면 -1"""
    return f'IFERROR(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE({x}&"","\u00a0"," "),"　"," "))),-1)'


def _o2_guard(f):
    """O2_FIX 수식: 실측산소 X가 비었거나·숫자가 아니거나·21 % 이상이면 "실측산소 입력", 보정식의 X는 숫자로 읽은 값
    (v2.3.3 재점검: N(X)는 글자 '22'를 0으로 봐 거르지 못했고, 전각 띄어쓰기가 붙은 글자는 보정식에서 #VALUE!)"""
    m = re.search(r'IF\(OR\((\$?[A-Z]+\$?\d+)="",N\(\1\)>=21\)', f)
    if not m:
        return f
    x = m.group(1); bare = x.replace('$', '')
    V = o2v(x)
    f = f.replace(m.group(0), f'IF(OR({x}="",{V}<0,{V}>=21)')
    col, row = re.match(r'([A-Z]+)(\d+)', bare).groups()
    for form in {bare, f'${col}${row}', f'{col}${row}', f'${col}{row}'}:
        f = f.replace(f'(21-{form})', f'(21-{V})')
    return f


O2_FIX = {k: [(sh, ref, _o2_guard(f)) for sh, ref, f in v] for k, v in O2_FIX.items()}


OTHER_FIX = {
    '아세트알데하이드': [('계산과정', f'D{r}', '=C8', '현장바탕 평균(C8)을 뺌 (원본은 0으로 박혀 있어 빼지 않음. 폼알데하이드와 같게, 사용자 결정)') for r in (3, 4, 5)],
    '총탄화수소': [('계산과정', 'C122', '=AVERAGE(C2:C121)', '평균을 반올림하지 않고 다음 계산에 (맺음은 결과 칸에서 한 번, 사용자 결정)')],
}

METALS = [('C', '구리화합물'), ('D', '납화합물'), ('E', '아연화합물'), ('F', '크로뮴화합물'), ('G', '니켈화합물'), ('H', '카드뮴화합물'), ('I', '베릴륨화합물')]


def post_apply(b, path):
    """결과 수식·표준산소 연결을 마친 뒤 손질. 중금속: 계산과정 22행(표준산소)을 금속마다 자기 시트의 표준산소(K17)로
    (계산과정 열 순서 = Raw data Cu·Pb·Zn·Cr·Ni·Cd·Be). 전에는 구리 시트 기준만 C·D열에 들어가 나머지 금속은 보정이 안 되거나 구리 기준으로 됨"""
    import os
    log = []
    if '중금속' in os.path.basename(path) and '계산과정' in b.sheets:
        for col, sh in METALS:
            if sh not in b.sheets:
                continue
            f = f"=IF('{sh}'!K17=\"\",\"\",'{sh}'!K17)"
            if b.wb['계산과정'][f'{col}22'].value != f:
                b.setf('계산과정', f'{col}22', f[1:]); b.wb['계산과정'][f'{col}22'].value = f
                log.append(f'계산과정!{col}22: 표준산소 = {sh} 기준의 괄호 안 숫자 (전에는 구리 기준만 C·D열에)')
    base = os.path.basename(path)
    for key, lst in O2_FIX.items():
        if key not in base:
            continue
        for sh, ref, f in lst:
            if sh not in b.sheets:
                continue
            f = f.replace('{N}', NEED_O2)
            if b.wb[sh][ref].value != f:
                b.setf(sh, ref, f[1:]); b.wb[sh][ref].value = f
                log.append(f'{sh}!{ref}: 표준산소가 있을 때만 실측산소로 보정, 없으면 보정 안 한 값, 실측산소가 비면 "{NEED_O2}"')
    for key, lst in OTHER_FIX.items():
        if key not in base:
            continue
        for sh, ref, f, why in lst:
            if sh in b.sheets and b.wb[sh][ref].value != f:
                b.setf(sh, ref, f[1:]); b.wb[sh][ref].value = f
                log.append(f'{sh}!{ref}: {why}')
    # 암모니아 (전체): 원본은 보정값이 없는지를 MAX(K21:L32)="" 로 봤는데 MAX는 빈칸만 있어도 0이라 늘 거짓 → 표준산소가 없으면
    # 결과가 0(불검출)이 됨. 보정값(숫자)이 하나도 없으면 보정 전 값의 큰 값, 실측산소가 비었으면 그 글자를 그대로.
    # 결과 수식은 이미 바뀐 뒤라 시트 XML에서 바꾼다 (수식 안의 > 는 &gt;)
    if '암모니아' in base:
        old = 'IF(MAX(K21:L32)="",MAX(J21:J32),MAX(K21:L32))'
        # 보정 전 값도 하나도 없으면(시료나 현장바탕을 모두 비움) 빈칸 → 결과 빈칸 (MAX(빈칸뿐) = 0 → 불검출이던 것, v2.3.3 재점검)
        new = 'IF(COUNTIF(K21:L32,"실측산소 입력")&gt;0,"실측산소 입력",IF(COUNT(K21:L32)=0,IF(COUNT(J21:J32)=0,"",MAX(J21:J32)),MAX(K21:L32)))'
        for sh in list(b.sheets):
            x = b.sx(sh)
            if old in x:
                b.setsx(sh, x.replace(old, new))
                log.append(f'{sh}: 표준산소가 없으면 보정 전 값의 큰 값 (원본은 MAX(…)="" 비교가 늘 거짓이라 0 → 불검출)')
    log += blank_rows(b, path)
    log += audit_fixes(b, path)
    log += text_fixes(b, path)
    log += consistency_fixes(b, path)
    log += neg_zero(b, path)
    log += qa_fixes(b, path)
    log += zero_and_text(b)
    # 글자가 될 수 있는 칸(빈칸 "" 또는 "실측산소 입력")을 ROUND로 감싼 표시 칸: 숫자일 때만 맺고 아니면 그대로 (엑셀은 ROUND("")가 #VALUE!)
    ref_re = re.compile(r"^=ROUND\(((?:'[^']+'|[^!(),'=]+)!)?\$?([A-Z]{1,3})\$?(\d+),(\d)\)$")
    for ws in b.wb.worksheets:
        if ws.title == '기준':
            continue
        for row in ws.iter_rows():
            for c in row:
                m = ref_re.match(str(c.value or ''))
                if not m:
                    continue
                sh2 = (m.group(1) or '').rstrip('!').strip("'") or ws.title
                if sh2 not in b.sheets:
                    continue
                tv = str(b.wb[sh2][f'{m.group(2)}{m.group(3)}'].value or '')
                if tv.startswith('=') and ('""' in tv or '실측산소' in tv):
                    x = (m.group(1) or '') + f'{m.group(2)}{m.group(3)}'
                    n_ = int(m.group(4))     # 표시는 그 자릿수까지 버림: 결과 칸이 이 칸을 다시 읽어도(암모니아 전체) 반올림이 두 번 되지 않게
                    if _set(b, ws.title, c.coordinate, f'=IF(ISNUMBER({x}),TRUNC(ROUND({x},{n_ + 5}),{n_}),{x}&"")'):
                        log.append(f'{ws.title}!{c.coordinate}: 보정값이 빈칸·「실측산소 입력」이면 그대로 표시')
    return log


def o2_cells(b, path, r_cells):
    """결과가 읽는 계산값 칸이 다시 가리키는 칸(한 단계 더): 예) 염화수소 결과 J21 → 계산과정!P3(보정값).
    거기의 ROUND(…, n)도 계산 자릿수 버림으로 바꾼다 (계산 자릿수 이상에서 버리면 결과는 같고, 그 아래에서 반올림하던 것만 고쳐짐)"""
    cell_re = re.compile(r"(?<![:A-Za-z$])(?:(?:'([^']+)'|([^\s!(),=<>&\"'+*/:-]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?![\d(:])")   # 범위(H32:H34)는 빼고
    out = []
    for sh, ref, item, sheet in r_cells:
        v = b.wb[sh][ref].value
        if not (isinstance(v, str) and v.startswith('=')):
            continue
        for m in cell_re.finditer(re.sub(r'"[^"]*"', '', v)):
            s2 = m.group(1) or m.group(2) or sh
            if s2 in b.sheets:
                out.append((s2, f'{m.group(3)}{m.group(4)}', item, sheet))
    return out


def _unshare(b, sh):
    """공유 수식(한 칸 수식을 여러 칸이 같이 씀)을 칸마다 풀어 둔다. 원본 칸을 바꾸면 나머지 칸 수식이 비는 것을 막음"""
    if 't="shared"' in b.sx(sh):
        b.unshare(sh)


def _wrap_blank(b, sh, ref, cond):
    """칸 수식을 IF(cond="","",원래 수식)으로: cond(입력 칸)가 비면 빈칸 → 평균(AVERAGE)에서 빠진다"""
    v = b.wb[sh][ref].value
    if not (isinstance(v, str) and v.startswith('=')) or v.startswith(f'=IF({cond}="",""'):
        return False
    f = f'=IF({cond}="","",{v[1:]})'
    _unshare(b, sh)
    b.setf(sh, ref, f[1:]); b.wb[sh][ref].value = f
    return True


def _set(b, sh, ref, f):
    if b.wb[sh][ref].value == f:
        return False
    _unshare(b, sh)
    b.setf(sh, ref, f[1:]); b.wb[sh][ref].value = f
    return True


def blank_rows(b, path):
    """분석하지 않은 값(입력 칸이 빔)은 평균에서 뺀다. 0이나 n.a.(검출 안 됨)는 0으로 평균에 넣는다 (사용자 결정).
    엑셀은 빈 칸을 가리키는 수식(=B11)과 빈 칸의 곱(B×C)을 0으로 계산하므로, 입력 칸이 비었는지를 직접 보고 빈칸("")을 돌려준다"""
    import os
    base = os.path.basename(path); log = []
    def note(ok, where, why):
        if ok:
            log.append(f'{where}: {why}')
    W = lambda sh: sh in b.sheets
    if '암모니아' in base and W('계산과정'):
        for r in range(4, 16):
            note(_wrap_blank(b, '계산과정', f'E{r}', f'B{r}'), f'계산과정!E{r}', '측정값 빈칸이면 평균에서 뺌')
    if '황화수소' in base and W('계산과정'):
        for r in range(3, 9):
            note(_wrap_blank(b, '계산과정', f'D{r}', f'B{r}'), f'계산과정!D{r}', '측정값 빈칸이면 평균에서 뺌')
    if ('사이안화수소' in base or '시안화수소' in base) and W('계산과정'):
        for r in range(3, 9):
            note(_wrap_blank(b, '계산과정', f'E{r}', f'B{r}'), f'계산과정!E{r}', '측정값 빈칸이면 평균에서 뺌')
    if any(k in base for k in ('브롬', '브로민', '불소', '플루오린', '염화수소')) and W('계산과정'):
        for r in range(8, 14):
            raw = f'rawdata!H{r + 6}'
            note(_set(b, '계산과정', f'B{r}', '=' + num0p(raw)), f'계산과정!B{r}', '기기값 빈칸이면 빈칸(평균에서 뺌), 음수·n.a. 같은 글자는 0, 숫자 모양 글자는 숫자로')
        dil = dilf      # 희석배수 칸: 비면 1, "2"·"2배"도 숫자로 (0을 곱해 평균을 끌어내리지 않게)
        note(_set(b, '계산과정', 'E3', f'=IF(COUNT(C3:C5)=0,"",(IF(ISNUMBER(C3),C3*{dil("D3")},0)+IF(ISNUMBER(C4),C4*{dil("D4")},0)+IF(ISNUMBER(C5),C5*{dil("D5")},0))/COUNT(C3:C5))'),
             '계산과정!E3', '시료 평균은 측정한 반복만, 희석배수가 비면 1')
        for r0 in (8, 11):          # 반복이 모두 비면 빈칸 (#DIV/0!가 인쇄되지 않게)
            note(_set(b, '계산과정', f'C{r0}', f'=IF(COUNT(B{r0}:B{r0 + 2})=0,"",AVERAGE(B{r0}:B{r0 + 2}))'), f'계산과정!C{r0}', '반복이 모두 비면 빈칸')
        # 현장바탕을 하나도 분석하지 않았으면(모두 빈칸) 결과 빈칸 (v2.3.3 독립 점검: 기록부마다 0·빈칸이 달랐음 → 모든 기록부 빈칸, 사용법 "모두 비면 결과 빈칸")
        note(_set(b, '계산과정', 'F3', '=IF(COUNT(B8:B10)=0,"",C8)'), '계산과정!F3', '현장바탕을 분석하지 않았으면 빈칸(결과 빈칸)')
        first = next((ws.title for ws in b.wb.worksheets if '시험기록부' in str(ws['A1'].value or '').replace(' ', '')), None)
        if first:   # 브로민·플루오린도 염화수소처럼 (빈 반복 × 시료량은 엑셀에서 #VALUE!)
            note(_set(b, first, 'F21', f'=IF(COUNT(D21:D23)=0,"",(IF(ISNUMBER(D21),D21*{dil("E21")},0)+IF(ISNUMBER(D22),D22*{dil("E22")},0)+IF(ISNUMBER(D23),D23*{dil("E23")},0))/COUNT(D21:D23))'),
                 f'{first}!F21', '시료 평균은 측정한 반복만, 희석배수가 비면 1')
    if any(k in base for k in ('아세트알데하이드', '포름알데하이드', '폼알데하이드')) and W('계산과정'):
        for r0 in (8, 11, 14, 17):     # 반복 평균: 모두 비면 빈칸 (AVERAGE가 #DIV/0!)
            note(_set(b, '계산과정', f'C{r0}', f'=IF(COUNT(B{r0}:B{r0 + 2})=0,"",AVERAGE(B{r0}:B{r0 + 2}))'), '계산과정!C8·C11·C14·C17', '반복을 모두 분석하지 않았으면 빈칸')
        # 현장바탕·시료가 있는지는 반복 평균 칸(C8·C11·C14·C17, 빈칸 아닌 반복으로 평균: 숫자 모양 글자·ND·"-"도 반복)으로 봄
        #   (v2.3.3 독립 점검: COUNT()는 숫자만 세어 숫자 모양 글자·ND로 적은 시료를 통째로 빼고, 바탕을 0으로 봤음)
        for r, b0 in ((3, 11), (4, 14), (5, 17)):
            note(_set(b, '계산과정', f'D{r}', '=IF(C8&""="","",C8)'), f'계산과정!D{r}', '현장바탕 평균 (분석하지 않았으면 빈칸 → 결과 빈칸)')
            v = b.wb['계산과정'][f'N{r}'].value
            if isinstance(v, str) and v.startswith('=') and 'COUNT(' not in v:
                note(_set(b, '계산과정', f'N{r}', f'=IF(OR(C{b0}&""="",D{r}&""=""),"",{v[1:]})'), f'계산과정!N{r}', '시료나 현장바탕을 분석하지 않았으면 빈칸(평균에서 뺌)')
    if '비소' in base and W('계산과정(As)'):
        sh = '계산과정(As)'
        for r in (5, 6, 7, 9, 10, 11):
            for c in ('E', 'K'):
                v = b.wb[sh][f'{c}{r}'].value
                m = re.search(r"('rawdata\(As\)'!\$?[A-Z]+\$?\d+)", str(v))
                if m:
                    note(_wrap_blank(b, sh, f'{c}{r}', m.group(1)), f'{sh}!{c}{r}', '기기값 빈칸이면 평균에서 뺌')
            note(_wrap_blank(b, sh, f'H{r}', f'E{r}'), f'{sh}!H{r}', '빈칸이면 평균에서 뺌')
            note(_wrap_blank(b, sh, f'N{r}', f'K{r}'), f'{sh}!N{r}', '빈칸이면 평균에서 뺌')
    if '중금속' in base and W('계산과정'):
        for col in 'CDEFGHI':
            for r in (6, 7, 8, 11, 12, 13):
                v = b.wb['계산과정'][f'{col}{r}'].value
                m = re.search(r"('Raw data'!\$?[A-Z]+\$?\d+)", str(v))
                if m:
                    note(_wrap_blank(b, '계산과정', f'{col}{r}', m.group(1)), f'계산과정!{col}{r}', '기기값 빈칸이면 평균에서 뺌')
    if '총탄화수소' in base and W('계산과정'):
        for r in range(2, 122):
            v = b.wb['계산과정'][f'C{r}'].value
            m = re.search(r"('Raw data'!\$?[A-Z]+\$?\d+)", str(v))
            if m:
                raw_ = m.group(1)
                note(_set(b, '계산과정', f'C{r}', f'=IF({raw_}="","",IF({raw_}<0,0,{raw_}))'), '계산과정!C2:C121', '측정이 없는 시각은 평균에서 뺌, 기기값을 미리 반올림하지 않음')
            # 시각: 기기 파일의 " 2026/11/05 13:08:05"에서 시·분·초를 숫자로 꺼냄 (TIMEVALUE는 엑셀 지역 설정·앞 공백에 따라 #VALUE!),
            # 엑셀이 날짜·시각으로 바꿔 넣은 값이면 시각 부분, 비면 빈칸
            rb = f"'Raw data'!B{r + 12}"
            t = f'RIGHT(TRIM({rb}),8)'
            # 끝 8글자가 hh:mm:ss 꼴일 때만 그 자리에서 꺼내고(엑셀 지역 설정과 무관), 아니면(초 소수점·hh:mm·오후 등) VALUE·TIMEVALUE로
            hms = f'TIME(VALUE(MID({t},1,2)),VALUE(MID({t},4,2)),VALUE(MID({t},7,2)))'
            alt = f'IFERROR(MOD(VALUE(TRIM({rb})),1),IFERROR(MOD(TIMEVALUE(MID(TRIM({rb}),FIND(" ",TRIM({rb})&" ")+1,30)),1),""))'
            # 오후·PM이면 12시간 더함, 오전·AM 12시는 0시 (끝 8글자 자리에서 꺼낸 값에만; VALUE·TIMEVALUE는 스스로 처리)
            pm = f'OR(ISNUMBER(SEARCH("오후",{rb})),ISNUMBER(SEARCH("PM",{rb})))'
            am = f'OR(ISNUMBER(SEARCH("오전",{rb})),ISNUMBER(SEARCH("AM",{rb})))'
            hms = f'MOD({hms}+IF(AND({pm},{hms}<0.5),0.5,0)-IF(AND({am},{hms}>=0.5),0.5,0),1)'
            note(_set(b, '계산과정', f'B{r}', f'=IFERROR(IF(ISNUMBER({rb}),MOD({rb},1),IF(TRIM({rb})="","",IF(AND(MID({t},3,1)=":",MID({t},6,1)=":"),{hms},{alt}))),"")'),
                 '계산과정!B2:B121', '시각을 시·분·초 숫자로 (끝이 hh:mm:ss면 그 자리에서, 아니면 VALUE·TIMEVALUE), 비면 빈칸')
            ev = b.wb['계산과정'][f'E{r}'].value
            if isinstance(ev, str) and ev.startswith('=') and not ev.startswith(f'=IF(C{r}="",""'):
                note(_wrap_blank(b, '계산과정', f'E{r}', f'C{r}'), '계산과정!E2:E121', '측정이 없는 시각은 빈칸 (빈칸 × K는 엑셀에서 #VALUE!)')
    if 'CS2' in base or '이황화메틸' in base:
        # 최종 결과값(H32:H37)이 원본부터 숫자 0으로 박혀 있어 시료 농도가 결과에 들어가지 않음 → 시료 농도 × 희석배수 (VOCs와 같게).
        # 이황화탄소: 시료 농도 ppm(표준가스 5.01 ppm, 검정곡선 0.25~2.5) → 결과값 ppb는 ×1000, 이황화메틸: ppb 그대로
        sh = next((ws.title for ws in b.wb.worksheets if '시험기록부' in str(ws['A1'].value or '').replace(' ', '')), None)
        cs2 = 'CS2' in base; col = 'D' if cs2 else 'E'; k = '*1000' if cs2 else ''; d = '/1000' if cs2 else ''
        if sh:
            for r in range(32, 38):
                note(_set(b, sh, f'{col}{r}', '=' + gcms(f'K{r - 16}', f'O{r - 16}')), f'{sh}!{col}32:{col}37', GCMS_WHY)
                note(_set(b, sh, f'H{r}', f'=IF({col}{r}="","",{col}{r}*{dilf(f"G{r}")}{k})'), f'{sh}!H32:H37', '최종 결과값 = 시료 농도 × 희석배수(비면 1, "2배"도 숫자로) (원본은 숫자 0으로 박혀 있어 시료 농도가 결과에 들어가지 않음)')
            S_, B_ = f'AVERAGE(H35:H37){d}', f'IF(COUNT(H32:H34)=0,0,AVERAGE(H32:H34){d})'
            note(_set(b, sh, 'I32', f'=IF(COUNT(H35:H37)=0,"",IF({S_}-{B_}<0,0,TRUNC(ROUND({S_}-{B_},8),3)))'), f'{sh}!I32', '시료 평균 − 바탕 평균 (바탕을 분석하지 않았으면 0), 시료가 모두 비면 빈칸')
    if 'PAHs' in base and W('계산과정'):
        # 검증시료(Re_STD) 상대감응계수: 원본은 검증시료의 벤조(a)피렌 면적을 다른 주입(표준용액)의 내부표준 면적·농도로 나눔
        # → 같은 주입의 값으로 (ES 01525.1a 식 9: RRF = An/Ais × Cis/Cn, 모두 그 표준용액의 값)
        for r in range(55, 62):
            v = b.wb['계산과정'][f'B{r}'].value
            if isinstance(v, str) and v.startswith('=') and f'MATCH(A{r},' in v:
                new = re.sub(r'MATCH\(A\d+,', f'MATCH(A{r},', v)
                note(_set(b, '계산과정', f'B{r}', new), f'계산과정!B{r}', '검증시료 RRF를 같은 주입의 내부표준 면적·농도로 (식 9)')
    if 'PAHs' in base and W('시험기록부'):
        for r in range(21, 27):
            v = b.wb['시험기록부'][f'I{r}'].value
            if isinstance(v, str) and v.startswith('=') and 'ISTEXT' not in v:
                note(_set(b, '시험기록부', f'I{r}', f'=IF(ISTEXT(B{r}),{v[1:]},"")'), f'시험기록부!I{r}', '시료명이 없는 줄은 평균에서 뺌 (면적 n.a.는 0)')
    # 같은 메시지는 한 번만
    out = []
    for l in log:
        if l not in out:
            out.append(l)
    return out


def audit_fixes(b, path):
    """v2.3.2 독립 재검증(손계산·반박 검증 2명씩)에서 재현된 계산 결함 고치기. 각 항목에 근거"""
    base = os.path.basename(path); log = []
    def note(ok, where, why):
        if ok:
            log.append(f'{where}: {why}')
    W = lambda sh: sh in b.sheets
    first = next((ws.title for ws in b.wb.worksheets if '시험기록부' in str(ws['A1'].value or '').replace(' ', '')), None)
    # 페놀: 기록부 희석배수 f(F21:F23)가 계산에 들어가지 않았다 (원본부터). 계산식 C = (a−b) × 20 × f / Vs 그대로: 시료 줄마다 (시료 − 바탕 평균) × f.
    # f 칸이 비면 1
    if '페놀' in base and W('계산과정') and first:
        for r in range(3, 9):       # 분석하지 않은 값(빈칸)은 평균에서 뺌 (사용자 결정, 사이안화수소·황화수소와 같게. 원본은 빈칸이 0으로 평균에 들어감)
            v = str(b.wb['계산과정'][f'E{r}'].value or '')
            if re.fullmatch(rf'=B{r}\*10', v):
                note(_set(b, '계산과정', f'E{r}', f'=IF(B{r}="","",B{r}*10)'), '계산과정!E3:E8', '측정값 빈칸이면 평균에서 뺌')
        bl = 'IF(COUNT($L$3:$L$5)=0,"",AVERAGE($L$3:$L$5))'    # 바탕을 하나도 분석하지 않았으면 빈칸 → 결과 빈칸 (모든 기록부 같게)
        for i, r in enumerate((6, 7, 8)):
            fc = f'{first}!F{21 + i}'
            fv = dilf(fc)
            note(_set(b, '계산과정', f'M{r}', f'=IFERROR((L{r}-{bl})*{fv},"")'),
                 f'계산과정!M{r}', f'(시료 − 바탕 평균) × 희석배수 f({fc}, 비면 1, "2배"·"x2"·숫자 모양 글자도 숫자로) (원본은 f를 적어도 계산에 안 들어감, 계산식 (a−b)×20×f/Vs)')
        v = str(b.wb[first]['E21'].value or '')
        if v.startswith('=IF(AVERAGE(계산과정!E3:E5)'):
            note(_set(b, first, 'E21', '=IF(COUNT(계산과정!E3:E5)=0,0,IF(AVERAGE(계산과정!E3:E5)<0,0,AVERAGE(계산과정!E3:E5)))'), f'{first}!E21', '바탕 평균: 측정한 것만, 없으면 0')
    # SOx·NOx·CO: 실측산소가 비면 결과가 빈칸이 되거나 그 회차만 빠진 평균이 경고 없이 나옴 → 결과까지 "실측산소 입력".
    # NOx·CO 줄의 실측산소(=$G$5)는 엑셀에서 빈 칸이면 0 → 0 %로 보정돼 작게 나옴 → 빈 칸은 빈칸 그대로
    if 'SOx' in base and W('계산과정') and first:
        for r in range(8, 14):
            v = str(b.wb['계산과정'][f'G{r}'].value or '')
            m = re.fullmatch(r'=\$G\$(\d+)', v)
            if m:
                note(_set(b, '계산과정', f'G{r}', f'=IF($G${m.group(1)}="","",$G${m.group(1)})'), '계산과정!G8:G13', '실측산소 칸이 비면 0이 아니라 빈칸 (엑셀은 빈 칸 참조가 0 → 0 %로 보정돼 작게 나옴)')
        for r in (23, 26, 29):
            note(_set(b, first, f'H{r}', f'=IF(COUNTIF(G{r}:G{r + 2},"{NEED_O2}")>0,"{NEED_O2}",IFERROR(AVERAGE(G{r}:G{r + 2}),""))'),
                 f'{first}!H23·H26·H29', f'실측산소가 빈 회차가 있으면 평균 대신 "{NEED_O2}" (원본은 그 회차를 빼고 평균하거나 결과가 빈칸)')
    # 비소: 실측산소가 비면 F25가 "실측산소 입력"인데 F27이 그 글자를 곱해 #VALUE! → 결과 빈칸. 글자는 그대로 넘김
    if '비소' in base and W('계산과정(As)'):
        sh = '계산과정(As)'
        v = str(b.wb[sh]['F27'].value or '')
        m = re.fullmatch(r'=IF\(F25="","",(F25\*.+)\)', v)
        if m:
            note(_set(b, sh, 'F27', f'=IF(F25="","",IF(ISNUMBER(F25),{m.group(1)},F25))'), f'{sh}!F27', f'"{NEED_O2}"이면 그 글자 그대로 (원본 식은 글자를 곱해 #VALUE! → 결과 빈칸)')
        fs = next((t for t in b.sheets if t.startswith('시험기록부(As)')), None)
        if fs:
            v = str(b.wb[fs]['L23'].value or '')
            m = re.fullmatch(r"=IF\(('계산과정\(As\)'!E21)=\"\",\"\",(.*)\)", v)
            F27 = "'계산과정(As)'!F27"
            if m and 'ISNUMBER(' not in m.group(2):
                note(_set(b, fs, 'L23', f'=IF({m.group(1)}="","",IF(ISNUMBER({F27}),{m.group(2)},{F27}))'), f'{fs}!L23', f'보정값이 "{NEED_O2}"이면 그 글자를 결과까지')
    # 희석배수 칸이 비면 0을 곱하던 기록부 (사이안화수소 E=B×C×D, 암모니아 E=B×C×D, 황화수소 D=B×20×C, 수은 F=C/D×E): 비면 1, 글자도 숫자로
    if W('계산과정'):
        cs = b.wb['계산과정']
        if '사이안화수소' in base or '시안화수소' in base or '암모니아' in base:
            for r in range(3, 16):
                if re.fullmatch(rf'=IF\(B{r}="","",B{r}\*C{r}\*D{r}\)', str(cs[f'E{r}'].value or '')):
                    note(_set(b, '계산과정', f'E{r}', f'=IF(B{r}="","",B{r}*{dilf(f"C{r}")}*D{r})'), '계산과정!E열', '희석배수 C가 비면 1, "2배"도 숫자로 (전에는 빈 칸이 0으로 곱해져 평균에 들어감)')
        if '황화수소' in base:
            # 2026-10 새 양식 (A-30): 원문 ES 01310.1d 식 7 그대로 — a·b = 정량에 쓴 20 mL 속 황화 이온 질량(μg) = 농도(μg/mL) × 20 mL,
            # C = (a − b) × 10 / Vs × 22.4/32.06 (10 = 200 mL / 20 mL, 계산과정 F3). 예전 양식(mg, 0.2·0.698)은 받지 않음 (사용자: 예전 양식이었음)
            for r in range(3, 9):
                if re.fullmatch(rf'=IF\(B{r}="","",B{r}\*20\*C{r}\)', str(cs[f'D{r}'].value or '')):
                    note(_set(b, '계산과정', f'D{r}', f'=IF(B{r}="","",B{r}*20*{dilf(f"C{r}")})'), '계산과정!D3:D8',
                         '분취 20 mL 속 질량 a(μg) = 농도(μg/mL) × 20 mL × 희석배수. 희석배수 C가 비면 1, "2배"도 숫자로')
            # 식 7의 10(= 200 mL / 20 mL)은 원문 고정 부피 → 숫자로 (사용자 결정 "원문 고정 부피는 숫자로", 중금속 100 mL·플루오린 V와 같게).
            # 새 양식은 입력 칸 F3을 곱해 F3을 지우면 0 → 불검출로 조용히 바뀜 (v2.3.4 독립 점검). F3·F6은 보여 주는 칸 (F6 = F3)
            if str(cs['O6'].value or '') == '=(E6-E3)*F3/L3*22.4/32.06':
                note(_set(b, '계산과정', 'O6', '=(E6-E3)*10/L3*22.4/32.06'), '계산과정!O6',
                     '식 7의 10 = 전체 200 mL / 정량 20 mL을 숫자로 (원문 고정 부피, F3을 지워도 0 → 불검출이 되지 않게)')
            if str(cs['F6'].value) == '10':
                note(_set(b, '계산과정', 'F6', '=IF(F3="","",F3)'), '계산과정!F6', '시료 줄의 부피 비도 F3과 같은 값 (따로 적힌 10이 계산에 안 쓰였음)')
            rec = next((ws.title for ws in b.wb.worksheets if '시험기록부' in str(ws['A1'].value or '').replace(' ', '')), None)
            if rec:
                for i in range(3):      # 기록부 희석배수 f: 계산에 쓴 배수 (빈 칸 참조가 0으로 찍히던 것), 분석하지 않은 반복은 빈칸
                    ref, r = f'E{21 + i}', 6 + i
                    if str(b.wb[rec][ref].value or '') == f'=계산과정!C{r}':
                        note(_set(b, rec, ref, f'=IF(계산과정!D{r}="","",{dilf(f"계산과정!C{r}")})'), f'{rec}!E21:E23',
                             '희석배수 f = 계산에 쓴 배수 (비면 1, 전에는 빈 칸이 0으로 찍힘), 분석하지 않은 반복은 빈칸')
                # 화면 배율: 예전 황화수소·같은 자외선가시선 기록부(사이안화수소·암모니아·페놀)처럼 70 %, 맨 위(A1)부터
                x = b.sx(rec); m = re.search(r'<sheetView\b[^>]*>', x)
                if m and 'zoomScale="70"' not in m.group(0):
                    sv = re.sub(r'\s(?:topLeftCell|zoomScale|zoomScaleSheetLayoutView)="[^"]*"', '', m.group(0))
                    sv = sv.replace('<sheetView', '<sheetView zoomScale="70" zoomScaleSheetLayoutView="70"', 1)
                    b.setsx(rec, x[:m.start()] + sv + x[m.end():])
                    note(True, f'{rec} 화면', '배율 70 %·맨 위부터 (원본 새 양식은 100 %, 7행부터)')
        if '수은' in base:      # 분석하지 않은 반복(Hg ng 빈칸)은 평균에서 뺌 (사용자 결정 c, 원본은 0으로 평균에 들어감) + 희석배수
            for r in range(3, 15):
                if re.fullmatch(rf'=(?:IFERROR\()?C{r}/D{r}\*E{r}(?:,""\))?', str(cs[f'F{r}'].value or '')):
                    note(_set(b, '계산과정', f'F{r}', f'=IF(C{r}="","",IFERROR(C{r}/D{r}*{dilf(f"E{r}")},""))'), '계산과정!F3:F14', 'Hg 양이 빈 반복은 평균에서 뺌, 희석배수가 비면 1')
            if first:
                for r in range(26, 32):
                    v = str(b.wb[first][f'D{r}'].value or '')
                    m = re.fullmatch(r'=계산과정!C(\d+)', v)
                    if m:
                        note(_set(b, first, f'D{r}', f'=IF(계산과정!C{m.group(1)}="","",계산과정!C{m.group(1)})'), f'{first}!D26:D31', '분석하지 않은 반복은 빈칸으로 표시 (0.0000 대신)')
    # 비소: 기록부 표준산소 칸 K18에 "-"·"X"를 적으면(표준산소 없음, 다른 기록부와 같은 약속 문자) 결과가 빈칸 → 보정 안 한 값
    if '비소' in base:
        fs = next((t for t in b.sheets if t.startswith('시험기록부(As)')), None)
        if fs:
            v = str(b.wb[fs]['D18'].value or '')
            if 'IF(K18="",' in v:
                note(_set(b, fs, 'D18', v.replace('IF(K18="",', 'IF(OR(K18="",K18="-",K18="X"),')), f'{fs}!D18', '표준산소 칸 "-"·"X"는 표준산소 없음 (보정 안 한 값, 원본은 결과 빈칸)')
            if W('계산과정(As)'):
                v = str(b.wb['계산과정(As)']['E21'].value or '')
                k18 = f"'{fs}'!K18"
                if v.startswith(f'=IF(ISNUMBER({k18})'):
                    note(_set(b, '계산과정(As)', 'E21', f'=IF(OR({k18}="-",{k18}="X"),"",{v[1:]})'), '계산과정(As)!E21', '표준산소 칸 "-"·"X"면 표준산소 없음 (보정값 칸도 빈칸)')
    # SOx: 기록부 측정 농도·실측산소 표시 칸 — 계산과정 칸이 비면 빈칸 (엑셀은 빈 칸 참조를 0으로 찍음)
    if 'SOx' in base and first and W('계산과정'):
        for r in range(23, 32):
            for c, src in (('D', 'D'), ('F', 'G')):
                v = str(b.wb[first][f'{c}{r}'].value or '')
                m = re.fullmatch(rf'=계산과정!{src}(\d+)', v)
                if m:
                    x = f'계산과정!{src}{m.group(1)}'
                    note(_set(b, first, f'{c}{r}', f'=IF({x}="","",{x})'), f'{first}!D23:D31·F23:F31', '계산과정 칸이 비면 빈칸 (0.00으로 찍히지 않게)')
    # 총탄화수소: K가 기록부(F18)와 계산과정(D2) 두 곳에 따로 있어 계산과정 최종 결과값이 기록부 결과와 어긋날 수 있음 → 계산과정은 기록부 값을
    if '총탄화수소' in base and first and W('계산과정') and isinstance(b.wb['계산과정']['D2'].value, (int, float)):
        note(_set(b, '계산과정', 'D2', f'={first}!F18'), '계산과정!D2', f'K = 기록부 {first}!F18 (한 곳에서만 입력)')
    # 암모니아 H2O2·(전체): 측정결과 옆 표준산소 "(12)"가 숫자로 박혀 있어 표준산소가 없어도 찍힘 → BA 시트처럼 계산과정 표준산소에서
    if '암모니아' in base and W('계산과정'):
        for sh, o in (('시험기록부 (H2O2)', 'O10'), ('시험기록부 (전체)', 'O4')):
            if W(sh) and str(b.wb[sh]['F17'].value or '').strip() == '(12)':
                note(_set(b, sh, 'F17', f'=IF(계산과정!{o}="","","("&계산과정!{o}&")")'), f'{sh}!F17', '표준산소 표시를 계산과정 값에서 (숫자 "(12)" 대신)')
                from form_style import Styles, _set_styles, _cell_style      # 수식 칸은 셀에 맞춤 (서식 기준)
                S_ = Styles(b); _set_styles(b, sh, {(17, 6): S_.with_shrink(_cell_style(b.sx(sh), 'F17', None, {}, 6))})
    # 중금속: 시험기한의 13시 전 규칙이 시각(E6) 대신 라벨 칸 F6("시")을 봄 → 늘 거짓 (원본부터, 다른 16개 기록부는 시각 칸)
    if '중금속' in base:
        for ws in b.wb.worksheets:
            for row in ws.iter_rows(max_row=12):
                for c in row:
                    v = c.value
                    if isinstance(v, str) and 'IF(F6<13' in v and str(ws['F6'].value or '').strip() == '시' and isinstance(ws['E6'].value, (int, float, type(None))):
                        note(_set(b, ws.title, c.coordinate, v.replace('IF(F6<13', 'IF(E6<13')), f'{ws.title}!{c.coordinate}', '시험기한 13시 전 규칙을 인수 시각 칸(E6)으로 (원본은 라벨 칸 F6 "시"를 봐서 늘 거짓)')
        # 시료 용액 부피는 100 mL 숫자 고정(사용자 결정): 표준산소가 없을 때(기록부 J22)는 100, 있을 때(계산과정 C25)는 입력 칸 C16을 써서
        # C16을 바꾸면 같은 시료가 두 경로에서 다르게 나왔다 → 두 경로 모두 100
        if W('계산과정'):
            for c in 'CDEFGHI':
                v = str(b.wb['계산과정'][f'{c}25'].value or '')
                if '$C$16' in v:
                    note(_set(b, '계산과정', f'{c}25', v.replace('$C$16', '100')), '계산과정!C25:I25', '시료 용액 부피를 100 mL 숫자로 (기록부 J22와 같게, 사용자 결정 "원문 고정 값은 숫자로")')
    # VOCs Benzene: 2·3번째 주입 줄의 희석배수가 아직 주입량/200 (원본 역수, 첫 줄만 고쳤었음)
    if 'VOCs' in base:
        for sh in VOCS:
            if not W(sh):
                continue
            for r in range(53, 62):
                if str(b.wb[sh][f'N{r}'].value or '').replace(' ', '') == f'=M{r}/200':
                    note(_set(b, sh, f'N{r}', f'=200/M{r}'), f'{sh}!N54:N61', '희석배수 = 200 / 주입량 (원본은 역수)')
    # 기록부에 보이는 값이 계산에 쓰는 계산과정 값을 따라가게 (원본은 숫자로 박혀 있어 계산과정에서 바꿔도 기록부 표시는 그대로. 결과는 원래 맞음)
    disp = []
    if ('사이안화수소' in base or '시안화수소' in base) and W('계산과정') and first:
        disp += [(first, f'E{21 + i}', f'계산과정!C{6 + i}', '희석배수 f') for i in range(3)]
    if '수은' in base and W('계산과정') and first:
        disp += [(first, f'E{r}', f'계산과정!E{r - 23}', '희석배수 f') for r in range(26, 32)]
        disp += [(first, f'G{r}', f'계산과정!D{r - 23}', '분석용 시료용액의 양 Va') for r in range(26, 32)]
        disp += [(first, 'H26', '계산과정!H3', '시료 용액의 최종 부피 V'), (first, 'H29', '계산과정!H6', '시료 용액의 최종 부피 V')]
    for sh, ref, src, what in disp:
        if W(sh) and not str(b.wb[sh][ref].value or '').startswith('='):
            note(_set(b, sh, ref, f'=IF({src}="","",{src})'), f'{sh}!{ref}', f'{what} 표시를 계산과정({src}) 값으로 (원본은 숫자로 박혀 계산과정을 바꿔도 그대로)')
    if '암모니아' in base:            # (전체) 시료 NH3 부피: 계산과정 B×D(희석배수 빠짐) → 계산과정 E(= B×C×D, H2O2 시트와 같게)
        for ws in b.wb.worksheets:
            for r in range(21, 33):
                v = str(ws[f'D{r}'].value or '')
                m = re.fullmatch(r'=계산과정!B(\d+)\*계산과정!D\1', v)
                if m:
                    note(_set(b, ws.title, f'D{r}', f'=계산과정!E{m.group(1)}'), f'{ws.title}!D21:D32', '시료 NH3 부피에 희석배수까지 (계산과정 E = 농도×희석배수×분취량, H2O2 시트와 같게)')
    if 'VOCs' in base:                # 요약 시트 시료 주입량: 물질마다 자기 시트 값 (원본은 첫 줄이 다른 물질(Acrylonitrile) 칸, 나머지는 200으로 박힘)
        for ws in b.wb.worksheets:
            if '시험기록부' not in str(ws['A1'].value or '').replace(' ', '') or ws.title in VOCS:
                continue
            if '주입량' not in str(ws['F25'].value or ''):
                continue
            for r in range(26, 41):          # 물질 목록(A열)은 엑셀 매크로가 탭 색 있는 시트로 다시 채우므로, 다른 열(D·G·I)처럼 A열 이름을 따라감
                if str(ws[f'D{r}'].value or '').startswith('=') or str(ws[f'A{r}'].value or '').strip():
                    note(_set(b, ws.title, f'F{r}', f'=IFERROR(INDIRECT("\'"&A{r}&"\'!E32"),"")'), f'{ws.title}!F26:F40', '시료 주입량을 그 줄 물질(A열) 시트 값으로 (원본은 다른 물질 칸이나 200으로 박힘)')
        for sh in VOCS:             # 인쇄 영역 밖 '최종농도' 보조 칸을 결과 경로와 같게 (원본: 희석배수 없이 ROUND 3자리)
            if W(sh) and str(b.wb[sh]['Q53'].value or '').startswith('=ROUND('):
                note(_set(b, sh, 'Q53', '=IFERROR(AVERAGE(H32:H34),"")'), f'{sh}!Q53·R53', '최종농도 보조 칸 = 결과 경로 값 (희석배수·바탕 반영)')
                _set(b, sh, 'R53', '=I32')
    if '중금속' in base and W('베릴륨화합물'):
        v = str(b.wb['베릴륨화합물']['F20'].value or '')
        if 'Cd' in v and not v.startswith('='):
            b.setv('베릴륨화합물', 'F20', v.replace('Cd', 'Be')); b.wb['베릴륨화합물']['F20'].value = v.replace('Cd', 'Be')
            note(True, '베릴륨화합물!F20', '머리글 "바탕시료 Cd 농도" → "Be" (D20만 고쳐져 있었음)')
    # 중금속 금속 시트 기기 조작조건(D10)의 파장: 기기 자료(Raw data) 머리글의 실제 파장으로, 단위 Hz → nm
    #   원본: 구리 Cu 327.393(기기는 324.752), 크로뮴·베릴륨은 다른 금속(Cu·Cd) 줄을 복사, 카드뮴 288.802(기기는 228.802), 일곱 시트 모두 단위 Hz
    if '중금속' in base and W('Raw data'):
        SYMS = {'구리': 'Cu', '납': 'Pb', '아연': 'Zn', '크로뮴': 'Cr', '크롬': 'Cr', '니켈': 'Ni', '카드뮴': 'Cd', '베릴륨': 'Be'}
        wl = {}
        for row in b.wb['Raw data'].iter_rows(max_row=60):
            for c in row:
                m = re.match(r'\s*([A-Z][a-z]?)\s+(\d{3}\.\d{1,3})\s*(?:\n|\(|$)', str(c.value or ''))
                if m and '(IS)' not in str(c.value):
                    wl.setdefault(m.group(1), m.group(2))
        for sh in list(b.sheets):
            sym = next((v for k, v in SYMS.items() if sh == k + '화합물'), None)
            v = b.wb[sh]['D10'].value if sym else None
            if not (sym and isinstance(v, str) and sym in wl):
                continue
            new = re.sub(r'(?m)^([A-Z][a-z]?)\s+\d{3}\.\d{1,3}\s*(?:Hz|nm)\s*$', f'{sym} {wl[sym]} nm', v, count=1)
            if new != v:
                b.setv(sh, 'D10', new); b.wb[sh]['D10'].value = new
                old = re.search(r'(?m)^([A-Z][a-z]?\s+\d{3}\.\d{1,3}\s*(?:Hz|nm))\s*$', v)
                note(True, f'{sh}!D10', f'파장 "{old.group(1) if old else "?"}" → "{sym} {wl[sym]} nm" (기기 자료 머리글의 파장, 단위 nm)')
    # PAHs: 계산과정 B87(RE_STD 평균)이 시료 줄(78)과 빈 줄(81)까지 평균 (C87:F87은 79:80, 복사 오류, 원본부터. 결과에는 안 쓰이는 칸)
    #   (이 단계의 수식은 아직 IFERROR로 감싸기 전: =AVERAGE(B78:B81) — 감싼 꼴도 받음)
    if 'PAHs' in base and W('계산과정') and str(b.wb['계산과정']['B87'].value or '') in ('=AVERAGE(B78:B81)', '=IFERROR(AVERAGE(B78:B81),"")') \
            and str(b.wb['계산과정']['C87'].value or '') in ('=AVERAGE(C79:C80)', '=IFERROR(AVERAGE(C79:C80),"")'):
        note(_set(b, '계산과정', 'B87', '=IFERROR(AVERAGE(B79:B80),"")'), '계산과정!B87', 'RE_STD 평균 범위를 C87:F87과 같게 79:80 (원본은 78:81)')
    # PAHs: 계산과정 B8이 B16을 검사하고 B17을 돌려줌 (복사 오류, 원본부터)
    if 'PAHs' in base and W('계산과정'):
        v = str(b.wb['계산과정']['B8'].value or '')
        if '!B16")="","",INDIRECT' in v and v.endswith('!B17"))'):
            note(_set(b, '계산과정', 'B8', v.replace('!B16")="","",INDIRECT', '!B17")="","",INDIRECT')), '계산과정!B8', '검사하는 칸을 돌려주는 칸(B17)과 같게 (원본 복사 오류)')
    return log


def _args(f, i):
    """f[i]가 여는 괄호 바로 뒤일 때: (닫는 괄호 다음 위치, [인수 글]) — 괄호 짝·따옴표를 센다"""
    j, depth, start, out = i, 1, i, []
    while j < len(f) and depth:
        ch = f[j]
        if ch == '"':
            j = f.index('"', j + 1)
        elif ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
            if depth == 0:
                out.append(f[start:j])
        elif ch == ',' and depth == 1:
            out.append(f[start:j]); start = j + 1
        j += 1
    return j, out


def _dyn(f, E):
    """TRUNC(ROUND(x, n+5), n) (n 숫자) → TRUNC(ROUND(x, E+5), E): 버림 자릿수를 '기준' 계산 자릿수 칸 E로"""
    out, i = [], 0
    pat = re.compile(r'(?<![A-Z_.])TRUNC\(\s*ROUND\(')
    while True:
        m = pat.search(f, i)
        if not m:
            out.append(f[i:]); break
        j_in, inner = _args(f, m.end())                  # ROUND 인수
        if len(inner) != 2:
            out.append(f[i:m.end()]); i = m.end(); continue
        k = j_in
        while k < len(f) and f[k] == ' ':
            k += 1
        if k >= len(f) or f[k] != ',':
            out.append(f[i:m.end()]); i = m.end(); continue
        j_out, rest = _args(f, k + 1)                     # TRUNC 둘째 인수
        a, n = inner[1].strip(), (rest[0].strip() if rest else '')
        if re.fullmatch(r'\d+', a) and re.fullmatch(r'\d+', n) and int(a) == int(n) + 5:
            out.append(f[i:m.start()]); out.append(f'TRUNC(ROUND({_dyn(inner[0], E)},{E}+5),{E})'); i = j_out
        else:
            out.append(f[i:m.end()]); i = m.end()
    return ''.join(out)


def hop_cells(b, cells, SHEET='기준'):
    """결과 경로 칸이 한 단계 더 가리키는 칸 (범위 포함, '기준' 시트는 뺌): [(시트, 칸, 물질, 결과 시트)]"""
    out = []
    for sh, ref, item, sheet in cells:
        if sh not in b.sheets:
            continue
        v = b.wb[sh][ref].value
        if isinstance(v, str) and v.startswith('='):
            out += [(s2, r2, item, sheet) for s2, r2 in _refs(v[1:], sh) if s2 in b.sheets and s2 != SHEET]
    return out


def dyn_digits(b, cells, SHEET='기준', COL=None):
    """결과 경로 칸(결과가 읽는 칸·범위·한 단계 더)의 박힌 버림 자릿수를 '기준' 계산 자릿수 참조로.
    빌드 때의 계산 자릿수가 숫자로 박혀 있어, '기준'에서 자릿수를 올리면 마지막 자리가 반올림 대신 버림이 됐다 (v2.3.2 재검증)"""
    ccol = (COL or {}).get('calc', 'E')
    log, seen = [], set()
    for sh, ref, row in cells:
        if (sh, ref) in seen or sh not in b.sheets:
            continue
        seen.add((sh, ref))
        v = b.wb[sh][ref].value
        if not (isinstance(v, str) and v.startswith('=') and 'TRUNC(' in v):
            continue
        nv = '=' + _dyn(v[1:], f"'{SHEET}'!${ccol}${row}")
        if _set(b, sh, ref, nv):
            log.append(f"{sh}!{ref}: 버림 자릿수를 숫자 대신 '{SHEET}' {row}행 계산 자릿수로 (자릿수를 바꾸면 따라감)")
    return log


def helper_digits(b, path, rows, SHEET='기준', COL=None):
    """계산과정의 '최종 결과값' 보조 칸·기록부의 보정값 표시 칸을 기록부 결과 경로와 같은 규칙(계산 자릿수에서 버림)으로.
    (log, 표시 칸 [(시트, 칸, 기준 줄)]) — 표시 칸은 유효숫자 표시에서 계산 자릿수 이상으로 보이게 결과 경로 칸과 같이 다룬다"""
    base = os.path.basename(path); log = []; cells = []
    if not rows:
        return log, cells
    Ec = (COL or {}).get('calc', 'E')
    E = f"'{SHEET}'!${Ec}${rows[0]['row']}"
    if '계산과정' in b.sheets:
        for key, ref in (('염화수소', 'O3'), ('총탄화수소', 'E122')):
            if key not in base:
                continue
            v = str(b.wb['계산과정'][ref].value or '')
            m = re.fullmatch(r'=IFERROR\(ROUND\((.*),\s*\d+\),""\)', v) or re.fullmatch(r'=ROUND\((.*),\s*\d+\)', v)
            if m and _set(b, '계산과정', ref, f'=IFERROR(TRUNC(ROUND({m.group(1)},{E}+5),{E}),"")'):
                log.append(f'계산과정!{ref}: 최종 결과값 보조 칸을 기록부 결과 경로처럼 계산 자릿수에서 버림')
            cells.append(('계산과정', ref, rows[0]['row']))
            if key == '총탄화수소':
                cells += [('계산과정', f'F{r}', rows[0]['row']) for r in range(2, 122)]
    # 암모니아 BA: 보정값 표시 칸이 (전체) 시트 칸을 그대로 가져와 (전체)의 계산 자릿수로 버려짐 → BA 자기 계산과정 값·자기 기준 줄로
    if '암모니아' in base and '시험기록부(BA)' in b.sheets and '계산과정' in b.sheets:
        rb = next((r['row'] for r in rows if r['sheet'] == '시험기록부(BA)'), None)
        v = str(b.wb['시험기록부(BA)']['K24'].value or '')
        if rb and "'시험기록부 (전체)'!K24" in v:
            Eb = f"'{SHEET}'!${Ec}${rb}"
            if _set(b, '시험기록부(BA)', 'K24', f'=IF(ISNUMBER(계산과정!R7),TRUNC(ROUND(계산과정!R7,{Eb}+5),{Eb}),계산과정!R7&"")'):
                log.append(f"시험기록부(BA)!K24: 보정값 표시를 자기 계산과정 값(R7)·자기 기준 {rb}행 계산 자릿수로 (전에는 (전체) 시트 칸)")
    # 기록부의 보정값 표시 칸 IF(ISNUMBER(x),TRUNC(ROUND(x,n+5),n),x&"") (post_apply에서 만든 것): 그 기록부의 계산 자릿수를 따라가게
    one = {}
    for r in rows:
        one.setdefault(r['sheet'], set()).add(r['row'])
    disp = re.compile(r'^=IF\(ISNUMBER\((.+?)\),TRUNC\(ROUND\(\1,(.+?)\),(.+?)\),\1&""\)$')
    for sh, rs in one.items():
        if len(rs) != 1 or sh not in b.sheets:
            continue
        row_ = next(iter(rs)); E1 = f"'{SHEET}'!${Ec}${row_}"
        for row in b.wb[sh].iter_rows():
            for c in row:
                m = disp.match(str(c.value or ''))
                if not m:
                    continue
                if re.fullmatch(r'\d+', m.group(2)) and re.fullmatch(r'\d+', m.group(3)) and int(m.group(2)) == int(m.group(3)) + 5:
                    if _set(b, sh, c.coordinate, '=' + _dyn(c.value[1:], E1)):
                        log.append(f'{sh}!{c.coordinate}: 보정값 표시 칸의 버림 자릿수를 계산 자릿수 참조로')
                ec = re.search(r"'" + re.escape(SHEET) + r"'!\$" + Ec + r"\$(\d+)", str(b.wb[sh][c.coordinate].value))
                cells.append((sh, c.coordinate, int(ec.group(1)) if ec else row_))
    return log, cells


_REF1 = r"(?:(?:'(?:[^']|'')+'|[^\s!(),=<>&\"'+*/:;^-]+)!)?\$?[A-Z]{1,3}\$?\d+"


def _mirror_of(f):
    """수식이 칸 하나를 그대로(또는 음수 0·계산 자릿수 버림만 해서) 보여 주면 그 칸 글자: =X, =IFERROR(X,""), =IF(X<0,0,X),
    =IF(ISNUMBER(X),TRUNC(ROUND(X,…),…),X), =TRUNC(ROUND(X,…),…)"""
    if not (isinstance(f, str) and f.startswith('=')):
        return None
    body = f[1:]
    m = re.fullmatch(r'IFERROR\((.*),""\)', body)
    if m:
        body = m.group(1)
    for pat in (rf'({_REF1})', rf'IF\(({_REF1})<0,0,\1\)', rf'IF\(ISNUMBER\(({_REF1})\),TRUNC\(ROUND\(\1,[^()]*(?:\([^()]*\))?[^()]*\),[^()]*\),\1(?:&"")?\)',
                rf'TRUNC\(ROUND\(({_REF1}),[^()]*\),[^()]*\)'):
        m = re.fullmatch(pat, body)
        if m:
            return m.group(1)
    return None


def _addr(tok, sh):
    m = re.fullmatch(r"(?:(?:'((?:[^']|'')+)'|([^\s!(),=<>&\"'+*/:;^-]+))!)?\$?([A-Z]{1,3})\$?(\d+)", tok)
    return ((m.group(1) or '').replace("''", "'") or m.group(2) or sh, f'{m.group(3)}{m.group(4)}') if m else None


def trunc_extra(b, path, rows):
    """결과 경로 밖 '최종 결과값'·같은 농도를 따로 계산하는 계산과정 칸 [(시트, 칸, 기준 줄)] — 기록부 값 칸과 같은 글자로 찍히게"""
    base = os.path.basename(path); out = []
    if not rows or '계산과정' not in b.sheets:
        return out
    r0 = rows[0]['row']
    for key, refs in (('플루오린', ['O3']), ('불소', ['O3']), ('브로민', ['O3']), ('브롬', ['O3']), ('먼지', ['K3', 'N3']), ('수은', ['O3'])):
        if key in base:
            out += [('계산과정', ref, r0) for ref in refs]
    if '중금속' in base:
        for i, sh in enumerate(METAL_SHEETS):
            rw = next((r['row'] for r in rows if r['sheet'] == sh), None)
            if rw:
                c = 'CDEFGHI'[i]
                out += [('계산과정', f'{c}25', rw), ('계산과정', f'{c}27', rw)]
    return out


def trunc_value_cells(b, cells, SHEET='기준', COL=None, extra=(), rows=(), share=()):
    """결과가 읽는 값을 계산 자릿수에서 한 번만 버린 값으로 찍히게 (v2.3.2 3차 재검증 반영):
    결과가 읽는 칸(cells)에서 옮겨 보여 주기만 하는 칸(=X, 음수 0, 버림 표시)을 거슬러 올라가 값을 실제로 계산하는 칸을 찾아
    그 칸에서 버린다 → 계산과정·기록부에 같은 값이 같은 글자로 찍힘. 다만
    - 그 칸을 다른 계산(산소 보정 ×(21−Os)/(21−O) 등)이 쓰면, 그 계산식 안에 원래 식을 그대로 넣은 뒤 버린다(두 번 버려지지 않게)
    - 기준 줄 여러 개(암모니아 (전체)·BA·H2O2)가 같이 쓰는 칸은 버리지 않는다(각 기록부의 표시 칸이 자기 계산 자릿수로 버림)
    extra: 결과 경로 밖 '최종 결과값' 보조 칸 [(시트, 칸, 기준 줄)]. 바꾼 칸 [(시트, 칸, 기준 줄)]을 돌려준다"""
    from raw_layout import is_raw_paste
    Ec = (COL or {}).get('calc', 'E'); log = []; done = []
    raws = {ws.title for ws in b.wb.worksheets if '시험기록부' not in _norm(ws['A1'].value) and is_raw_paste(ws)}
    F = {}
    for ws in b.wb.worksheets:
        if ws.title == SHEET or ws.title in raws:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    F[(ws.title, c.coordinate)] = c.value
    users = {}
    for k, f in F.items():
        for t in _refs(f[1:], k[0]):
            users.setdefault(t, set()).add(k)
    results = {(r['sheet'], it['result']) for r in rows for it in r.get('results', [])}
    src_rows, chain_of = {}, {}
    def walk(sh, ref, row):
        cur = (sh, ref); seen = [cur]
        for _ in range(6):
            t = _mirror_of(F.get(cur))
            nx = _addr(t, cur[0]) if t else None
            if not nx or nx in seen or nx[0] not in b.sheets:
                break
            cur = nx; seen.append(cur)
        src_rows.setdefault(cur, set()).add(row)
        for c in seen:
            chain_of.setdefault(cur, set()).add(c)
        return cur
    srcs = []
    for sh, ref, row in cells:
        srcs.append(walk(sh, ref, row))
    for sh, ref, row in share:      # 다른 결과 경로 칸(범위·한 단계 더)이 같은 칸에 닿으면 그 기준 줄도 세어 둠 (여러 줄이 쓰는 칸은 버리지 않음)
        walk(sh, ref, row)
    for sh, ref, row in extra:
        if (sh, ref) in F:
            src_rows.setdefault((sh, ref), set()).add(row); chain_of.setdefault((sh, ref), set()).add((sh, ref)); srcs.append((sh, ref))
    def occurrences(f, S, sh_f):
        """수식 f(시트 sh_f) 안에서 칸 S를 가리키는 자리들 (앞뒤 글자)"""
        out = []
        for m in re.finditer(_REF1, re.sub(r'"[^"]*"', lambda q: ' ' * len(q.group(0)), f)):
            if _addr(m.group(0), sh_f) == S:
                out.append((f[:m.start()].rstrip()[-1:], f[m.end():].lstrip()[:1], m.start(), m.end()))
        return out
    for S in dict.fromkeys(srcs):
        rows_ = src_rows.get(S, set())
        if len(rows_) != 1 or S not in F:
            continue
        row = next(iter(rows_)); E = f"'{SHEET}'!${Ec}${row}"
        f = F[S]; body = f[1:]
        if 'TRUNC(ROUND(' in body and f"'{SHEET}'!$" in body:
            continue
        ok = True; inl = []
        for M in chain_of.get(S, set()) - {S}:      # 옮겨 보여 주는 칸을 다른 계산이 쓰면(총탄화수소 D18×K) 버리지 않음
            for U in users.get(M, set()) - chain_of.get(S, set()) - results:
                if any((p_ and p_ in '*/+-^') or (n_ and n_ in '*/+-^') for p_, n_, _, _ in occurrences(F.get(U, ''), M, U[0])):
                    ok = False
        for U in users.get(S, set()) - chain_of.get(S, set()) - results:
            fu = F.get(U, '')
            occ = occurrences(fu, S, U[0])
            if any((p_ and p_ in '*/+-^') or (n_ and n_ in '*/+-^') for p_, n_, _, _ in occ):
                if U[0] == S[0] and len(body) < 700:
                    inl.append((U, occ))
                else:
                    ok = False
        if not ok:
            continue
        for U, occ in inl:          # 다른 계산식 안에 원래 식을 넣음 (그 계산은 버리기 전 값으로)
            fu = F[U]
            for _, _, a_, z_ in sorted(occ, key=lambda t: -t[2]):
                fu = fu[:a_] + '(' + body + ')' + fu[z_:]
            if _set(b, U[0], U[1], fu):
                F[U] = fu
                log.append(f'{U[0]}!{U[1]}: {S[1]}을 버리기 전 식으로 계산 (버림이 두 번 되지 않게)')
        if body.startswith('IFERROR(') and body.endswith(',"")'):
            x = body[len('IFERROR('):-len(',"")')]
            nf = f'=IFERROR(IF(ISNUMBER({x}),TRUNC(ROUND({x},{E}+5),{E}),{x}),"")'
        else:
            nf = f'=IF(ISNUMBER({body}),TRUNC(ROUND({body},{E}+5),{E}),{body})'
        if _set(b, S[0], S[1], nf):
            F[S] = nf
            log.append(f'{S[0]}!{S[1]}: 값을 계산 자릿수({E})에서 버린 값으로 (이 칸을 옮겨 보여 주는 칸·결과가 같은 값)')
        done.append((S[0], S[1], row))
    return log, done


def _trunc_rounds(f, calc=None):
    """수식 글의 ROUND(식, n)(n은 숫자)을 TRUNC(ROUND(식, n+5), n)으로: n자리까지 계산(아래 버림). 괄호 짝을 센다"""
    out, i = [], 0
    pat = re.compile(r'(?<![A-Z_.])ROUND\(')
    while True:
        m = pat.search(f, i)
        if not m:
            out.append(f[i:]); break
        j, depth, comma = m.end(), 1, None
        while j < len(f) and depth:
            ch = f[j]
            if ch == '"':
                j = f.index('"', j + 1)
            elif ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == ',' and depth == 1:
                comma = j
            j += 1
        n = f[comma + 1:j - 1].strip() if comma else ''
        if re.fullmatch(r'-?\d+', n) and not f[max(0, m.start() - 6):m.start()].endswith('TRUNC('):
            k = max(int(n), calc) if calc is not None else int(n)
            out.append(f[i:m.start()]); out.append(f'TRUNC(ROUND({_trunc_rounds(f[m.end():comma], calc)},{k + 5}),{k})'); i = j
        else:
            out.append(f[i:m.end()]); i = m.end()
    return ''.join(out)


def _guard_truncs(f):
    """TRUNC(식, n)(n은 숫자, 식이 ROUND로 시작하지 않음) → TRUNC(ROUND(식, n+5), n): 이진 소수 오차(0.025 → 0.02499…)로
    버림이 한 단위 내려가지 않게"""
    out, i = [], 0
    pat = re.compile(r'(?<![A-Z_.])TRUNC\(')
    while True:
        m = pat.search(f, i)
        if not m:
            out.append(f[i:]); break
        j, depth, comma = m.end(), 1, None
        while j < len(f) and depth:
            ch = f[j]
            if ch == '"':
                j = f.index('"', j + 1)
            elif ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == ',' and depth == 1:
                comma = j
            j += 1
        n = f[comma + 1:j - 1].strip() if comma else ''
        arg = f[m.end():comma] if comma else ''
        if re.fullmatch(r'-?\d+', n) and not arg.lstrip().startswith('ROUND('):
            out.append(f[i:m.start()]); out.append(f'TRUNC(ROUND({_guard_truncs(arg)},{int(n) + 5}),{n})'); i = j
        else:
            out.append(f[i:m.end()]); i = m.end()
    return ''.join(out)


def strip_pre_rounding(b, sheet, ref, calc=None):
    """결과 수식이 읽는 계산값 칸 R의 ROUND(식, n)을 버림(TRUNC)으로: 결과 수식이 계산 자릿수에서 버리고 최종 자릿수에서
    한 번 맺으므로, 앞에서 먼저 반올림하면 맺음이 두 번이 된다(0.0249 → 0.025 → 0.03). 표시 자릿수는 그대로. 바뀌면 True"""
    v = b.wb[sheet][ref].value
    if not (isinstance(v, str) and v.startswith('=')):
        return False
    nv = '=' + _guard_truncs(_trunc_rounds(v[1:], calc))
    if nv == v:
        return False
    b.setf(sheet, ref, nv[1:])
    b.wb[sheet][ref].value = nv
    return True


# ── 시험 기초자료 방법검출한계·정량한계: 유효숫자 표시 (정도보증 ES 01001.b 4.3.4.4 「유효 숫자는 2 개 이하로 표기한다」) ──
# 유효숫자 개수는 물질마다·방법검출한계와 정량한계마다 따로: 숨김 '기준' 시트 L열(방법검출한계)·M열(정량한계).
# 기본값은 원문 제시값의 유효숫자 (구리 0.016 → 2, 0.05 → 1). 빈칸이면 입력한 값 그대로 표시.


def _norm(v):
    return re.sub(r'\s+', '', str(v or ''))


def lab_cells(ws):
    """시험 기초자료 표의 방법검출한계·정량한계 입력 칸 [(칸, 'mdl'|'loq', 줄 이름)] (수식 칸은 뺌)"""
    out = []
    for row in ws.iter_rows(max_row=min(ws.max_row, 60), max_col=4):
        for c in row:
            if not _norm(c.value).startswith('시험기초자료'):
                continue
            head = c.row; cols = {}
            for rr in range(c.row, c.row + 2):
                for cc in range(3, 15):
                    h = _norm(ws.cell(rr, cc).value)
                    if ('검출한계' in h or '정량한계' in h or '정량범위' in h) and '방법바탕' not in h:
                        cols[cc] = 'mdl' if '검출' in h else 'loq'; head = rr
            for rr in range(head + 1, head + 6):
                if re.fullmatch(r'\d{1,2}', str(ws.cell(rr, 1).value or '').strip()):
                    break                      # 다음 번호 칸(측정결과 등)
                cells = [(ws.cell(rr, cc), k) for cc, k in cols.items()]
                if all(x.value is None for x, _ in cells):
                    break
                lim = min(cols) if cols else 15
                label = next((str(ws.cell(rr, cc).value).strip() for cc in range(2, lim) if isinstance(ws.cell(rr, cc).value, str)
                              and not _norm(ws.cell(rr, cc).value).startswith('시험기초자료')), '')
                out += [(x.coordinate, k, label) for x, k in cells if not (isinstance(x.value, str) and x.value.startswith('='))
                        and (x.value is None or isinstance(x.value, (int, float)))]
            return out
    return out


def _numfmt_dxfs(b, decs):
    """소수 자릿수마다 표시 형식만 바꾸는 조건부 서식 스타일(dxf) 번호"""
    st = b.text('xl/styles.xml')
    ids = [int(x) for x in re.findall(r'numFmtId="(\d+)"', st)]
    base = max(ids + [163]) + 1
    code = lambda d: '0' if d == 0 else '0.' + '0' * d
    m = re.search(r'<dxfs count="\d+"\s*/>', st)
    if m:
        st = st.replace(m.group(0), '<dxfs count="0"></dxfs>')
    m = re.search(r'<dxfs count="(\d+)">(.*?)</dxfs>', st, re.S)
    if not m:
        st = re.sub(r'(</cellStyles>)', r'\1<dxfs count="0"></dxfs>', st, count=1)
        m = re.search(r'<dxfs count="(\d+)">(.*?)</dxfs>', st, re.S)
    items = re.findall(r'<dxf>.*?</dxf>|<dxf/>', m.group(2), re.S)
    idx = {}
    for d in decs:
        old = next((i for i, it in enumerate(items) if it.startswith('<dxf><numFmt') and it.endswith(f'formatCode="{code(d)}"/></dxf>')), None)
        if old is None:
            items.append(f'<dxf><numFmt numFmtId="{base + d}" formatCode="{code(d)}"/></dxf>'); old = len(items) - 1
        idx[d] = old
    st = st.replace(m.group(0), f'<dxfs count="{len(items)}">{"".join(items)}</dxfs>')
    b.put('xl/styles.xml', st)
    return idx


DECS = range(0, 10)


def sig_rule(ref, S):
    """칸 ref를 유효숫자 S개(S = '기준' 칸 참조)로 나타낼 때 소수 자릿수 = MAX(0, S-1-INT(LOG10(|S개로 맺은 값|)))
    맺은 값으로 자릿수를 정해 0.00996 → 0.010처럼 자리가 올라가도 맞게. LOG10의 이진 오차는 1E-9로 막음"""
    lg = lambda x: f'INT(LOG10(ABS({x}))+1E-9)'
    r = f'ROUND({ref},{S}-1-{lg(ref)})'
    return f'MAX(0,{S}-1-{lg(r)})'


def sig_figs(b, path, rows, SHEET='기준', COL=None):
    """시험 기초자료 칸: 값을 길게 적어도 '기준' 시트 L·M열의 유효숫자 개수로 보이게 (소수 자릿수마다 조건부 서식).
    저장값은 그대로 (결과 수식은 이 칸을 읽지 않음). 유효숫자 칸이 비면 그 칸의 원래 표시 형식"""
    log = []
    D = None
    col = {'mdl': (COL or {}).get('sig_mdl', 'L'), 'loq': (COL or {}).get('sig_loq', 'M')}
    for ws in b.wb.worksheets:
        if ws.sheet_state != 'visible' or '시험기록부' not in _norm(ws['A1'].value):
            continue
        mine = [r for r in rows if r['sheet'] == ws.title]
        if not mine:
            continue
        cells = lab_cells(ws)
        if not cells:
            continue
        D = D or _numfmt_dxfs(b, DECS)
        s = b.sx(ws.title)
        pri = max([int(x) for x in re.findall(r'priority="(\d+)"', s)] + [0])
        cf = ''; done = []
        for ref, kind, label in cells:
            r = next((r for r in mine if label and _norm(r['item']) == _norm(label)), mine[0])   # SOx·NOx·CO: 줄 이름 = 물질
            S = f"N('{SHEET}'!${col[kind]}${r['row']})"
            if f'<conditionalFormatting sqref="{ref}"><cfRule type="expression" dxfId="{D[0]}"' in s:
                continue
            rules = ''
            for d in DECS:
                pri += 1
                rules += (f'<cfRule type="expression" dxfId="{D[d]}" priority="{pri}"><formula>'
                          f'AND(ISNUMBER({ref}),{ref}&lt;&gt;0,{S}&gt;=1,{sig_rule(ref, S)}={d})</formula></cfRule>')
            cf += f'<conditionalFormatting sqref="{ref}">{rules}</conditionalFormatting>'
            done.append(f'{ref}({"검출" if kind == "mdl" else "정량"} ' + (f'{r["sig_" + kind]}개' if r['sig_' + kind] else '빈칸: 입력값 그대로') + ')')
        if not cf:
            continue
        m = re.search(r'<(dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|drawing|legacyDrawing|tableParts|extLst)\b', s)
        s = s[:m.start()] + cf + s[m.start():] if m else s.replace('</worksheet>', cf + '</worksheet>')
        b.setsx(ws.title, s)
        log.append(f'{ws.title}: 시험 기초자료 ' + ', '.join(done))
    return log



METAL_SHEETS = ['구리화합물', '납화합물', '아연화합물', '크로뮴화합물', '니켈화합물', '카드뮴화합물', '베릴륨화합물']   # 중금속 계산과정 C~I열 순서


def _rects(cells):
    """칸 주소 집합 → 직사각형 묶음 [(r1, c1, r2, c2)]: 줄마다 이어진 칸을 묶고, 같은 열 범위가 아래로 이어지면 합친다"""
    rows = {}
    for r, c in cells:
        rows.setdefault(r, []).append(c)
    runs = []
    for r in sorted(rows):
        cs = sorted(rows[r]); a = cs[0]
        for i in range(1, len(cs) + 1):
            if i == len(cs) or cs[i] != cs[i - 1] + 1:
                runs.append((r, a, cs[i - 1])); a = cs[i] if i < len(cs) else None
    out = []
    open_ = {}
    for r, a, z in runs:
        k = (a, z)
        if k in open_ and open_[k][2] == r - 1:
            open_[k][2] = r
        else:
            if k in open_:
                out.append(tuple(open_[k]))
            open_[k] = [open_[k][0] if False else r, a, r, z]
    out += [tuple(v) for v in open_.values()]
    return [(r1, a, r2, z) for r1, a, r2, z in out]


def fmt_decs(nf):
    """표시 형식의 소수 자릿수: 일반(General) → None, 고정 소수 → 자릿수, 날짜·시각·%·글자·지수 → 'skip'
    ([Red]·"글자"·\\x·_x·*x는 날짜 글자로 보지 않음)"""
    if not nf or nf == 'General':
        return None
    t = re.sub(r'"[^"]*"|\\.|_.|\*.', '', nf.split(';')[0])
    if any(re.fullmatch(r'h+|m+|s+', x, re.I) for x in re.findall(r'\[([^\]]*)\]', t)):
        return 'skip'
    t = re.sub(r'\[[^\]]*\]', '', t)
    if re.search(r'[ymdhs]|AM/PM|%|@|E[+-]', t, re.I):
        return 'skip'
    if 'general' in t.lower():
        return None
    m = re.search(r'\.([0#?]+)', t)
    return len(m.group(1)) if m else (0 if re.search(r'[0#?]', t) else None)


REF_RE = re.compile(r"(?:(?:'((?:[^']|'')+)'|([^\s!(),=<>&\"'+*/:;^-]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\d(A-Za-z_])")


def _refs(f, sh):
    """수식 글이 가리키는 칸 [(시트, 칸)] (범위는 200칸까지 펼침, 따옴표 안 글자는 뺌)"""
    from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL
    out = []
    for m in REF_RE.finditer(re.sub(r'"[^"]*"', '""', f)):
        s2 = (m.group(1) or '').replace("''", "'") or m.group(2) or sh
        if m.group(5):
            c1, r1, c2, r2 = CI(m.group(3)), int(m.group(4)), CI(m.group(5)), int(m.group(6))
            if (c2 - c1 + 1) * (r2 - r1 + 1) <= 200:
                out += [(s2, f'{GL(c)}{r}') for c in range(c1, c2 + 1) for r in range(r1, r2 + 1)]
        else:
            out.append((s2, f'{m.group(3)}{m.group(4)}'))
    return out


SIG_DECS = range(0, 16)


def _value_cf(tl, S, d, k, E):
    """측정값 칸 조건부 서식 한 줄 (소수 d자리 형식이 맞을 때 참). M = 유효숫자 규칙 자릿수 (결과 경로 칸은 MAX(규칙, 계산 자릿수 E)).
    일반 서식(k=None): 값의 소수가 M자리보다 길 때만 M자리로 (짧으면 그대로 — 0을 덧붙이지 않음).
    고정 서식(k자리): 그 자리보다 줄이지 않음(사용자 결정). 값에 k자리보다 의미 있는 소수가 더 있으면 MIN(M, 값의 소수 자리)까지 보임"""
    M = sig_rule(tl, S) if not E else f'MAX({sig_rule(tl, S)},{E})'
    base = f'ISNUMBER({tl}),{tl}<>0,{tl}<>INT({tl}),{S}>=1'
    if k is None:
        f = f'AND({base},{M}={d},ROUND({tl},{d})<>{tl})'
    else:
        f = f'AND({base},ROUND({tl},{d - 1})<>{tl},OR({M}={d},AND({M}>{d},ROUND({tl},{d})={tl})))'
    return f.replace('<', '&lt;').replace('>', '&gt;')


def fmt_with_decs(nf, d):
    r"""칸 자체 표시 형식(nf)에서 소수 자릿수만 d로 바꾼 형식: 구역(;)마다, 따옴표 글자·[Red]·\x·_x는 그대로 (예: "("#")" → "("#.0")",
    0.000_);[Red]\(0.000\) → 0.00000_);[Red]\(0.00000\)). 일반(General)이면 0.000… (v2.3.2: 전에는 형식 전체를 바꿔 괄호·빨간 음수가 사라짐)"""
    if not nf or nf == 'General':
        return '0' if d == 0 else '0.' + '0' * d
    out = []
    for sec in re.findall(r'(?:"[^"]*"|\\.|[^;])+|(?<=;)(?=;)|(?<=;)$', nf):
        toks = re.findall(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.|[^"\[\\_*]+', sec)
        done = False
        for i, t in enumerate(toks):
            if done or t[0] in '"[\\_*':
                continue
            m = re.search(r'[#0?,]*[#0?](?:\.[#0?]*)?', t)
            if m:
                ip = re.match(r'[#0?,]*[#0?]', m.group(0)).group(0)
                if d > 0 and '0' not in ip:      # "#"뿐이면 소수 앞 0이 빠지므로(.5) 마지막 자리를 0으로
                    ip = ip[:-1] + '0'
                toks[i] = t[:m.start()] + ip + ('.' + '0' * d if d > 0 else '') + t[m.end():]
                done = True
        out.append(''.join(toks))
    return ';'.join(out)


def _dxf_for(b, code, cache):
    """표시 형식 code만 바꾸는 조건부 서식 스타일(dxf) 번호 (같은 형식은 하나)"""
    if code in cache:
        return cache[code]
    from xml.sax.saxutils import escape as _esc
    st = b.text('xl/styles.xml')
    m = re.search(r'<dxfs count="\d+"\s*/>', st)
    if m:
        st = st.replace(m.group(0), '<dxfs count="0"></dxfs>')
    m = re.search(r'<dxfs count="(\d+)">(.*?)</dxfs>', st, re.S)
    if not m:
        st = re.sub(r'(</cellStyles>)', r'\1<dxfs count="0"></dxfs>', st, count=1)
        m = re.search(r'<dxfs count="(\d+)">(.*?)</dxfs>', st, re.S)
    items = re.findall(r'<dxf>.*?</dxf>|<dxf/>', m.group(2), re.S)
    xc = _esc(code, {'"': '&quot;'})
    old = next((i for i, it in enumerate(items) if it.startswith('<dxf><numFmt ') and it.endswith(f' formatCode="{xc}"/></dxf>')), None)
    if old is None:
        ids = [int(x) for x in re.findall(r'numFmtId="(\d+)"', st)]
        items.append(f'<dxf><numFmt numFmtId="{max(ids + [163]) + 1}" formatCode="{xc}"/></dxf>'); old = len(items) - 1
    st = st.replace(m.group(0), f'<dxfs count="{len(items)}">{"".join(items)}</dxfs>')
    b.put('xl/styles.xml', st)
    cache[code] = old
    return old


def _norm_unit(u):
    return re.sub(r'\s', '', str(u or '')).lower().replace('³', '3').replace('μ', 'u').replace('µ', 'u')


def value_sig_figs(b, path, rows, SHEET='기준', COL=None, permits=None, path_cells=(), direct_cells=()):
    """측정값 칸 (기록부·계산과정 시트의 숫자 칸): 자릿수가 길게 들어와도 '기준' 시트 N열(측정값 유효숫자, 기본 3)의 개수로 보이게.
    저장값·계산은 그대로 (표시 형식만, 조건부 서식). 정수는 그대로(희석배수 1이 1.00이 되지 않게), 큰 수는 정수부 그대로(1000.7 → 1001).
    - 원래 소수 자리가 정해진 칸(저울값 0.0000 등)은 그 자리보다 줄이지 않음 (사용자 결정, v2.3.2). 칸 형식의 글자·괄호·빨간 음수는 그대로
    - 값보다 긴 0을 덧붙이지 않음 (0.9 → 0.9, 버림한 0.56 → 0.56)
    - 결과 단위 칸은 계산 자릿수보다 짧게 보이지 않음: MAX(유효숫자 규칙, '기준' 계산 자릿수). 결과가 직접 읽는 칸(direct_cells)과,
      결과에서 거슬러 올라가는 칸 가운데 머리글 단위가 결과 단위와 같은 칸(NOx 측정 농도 ppm 등). 부피(L)·산소(%)처럼 단위가 다르면 유효숫자만
    - 칸마다 그 칸이 계산에 쓰이는 물질의 N (결과에서 거슬러 올라가 찾음: SOx·NOx·CO, 암모니아, 중금속 7종), 요약 시트는 INDIRECT가 가리키는 물질
    - 양식에 비어 있던 입력 칸(결과 계산에 쓰이는 칸)·요약 시트도
    빼는 칸: 기기 자료 시트, 날짜·시각·%·글자 칸, 결과 칸, 방법검출한계·정량한계·허가배출기준 칸(요약 시트의 옮긴 칸 포함), 시험 기초자료 유효숫자 칸"""
    from openpyxl.utils import range_boundaries, get_column_letter as CL_
    from raw_layout import is_raw_paste
    col = (COL or {}).get('sig_val', 'N'); ecol = (COL or {}).get('calc', 'E')
    log = []; cache = {}
    if not rows:
        return log
    by_sheet = {}
    for r in rows:
        by_sheet.setdefault(r['sheet'], []).append(r)
    first = rows[0]
    unit_of = {r['row']: _norm_unit(r.get('unit')) for r in rows}
    raws = {ws.title for ws in b.wb.worksheets if '시험기록부' not in _norm(ws['A1'].value) and is_raw_paste(ws)}
    skip = {(r['sheet'], r.get('mdl_cell')) for r in rows} | {(r['sheet'], r.get('loq_cell')) for r in rows} | {(r['sheet'], r.get('method_cell')) for r in rows}
    for r in rows:
        for it in r.get('results', []):
            skip.add((r['sheet'], it['result']))
    for sh, d in (permits or {}).items():
        for res, P in d.items():
            m = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", str(P).split('!')[-1]) if P else None
            if m:
                skip.add((sh, f'{m.group(1)}{m.group(2)}'))
    ind_re = re.compile(r'INDIRECT\("\'"&\$?A\$?(\d+)&"\'!\$?([A-Z]{1,3})\$?(\d+)"\)')
    import names as NM
    pairs = NM.pairs_for(path)
    aname = lambda ws, r_: NM.rename_text(str(ws.cell(r_, 1).value or '').strip(), pairs)   # 메모리 속 A열은 바꾸기 전 이름(크롬화합물)일 수 있음
    def refs_of(ws, v):
        if not (isinstance(v, str) and v.startswith('=')):
            return []
        out = _refs(v[1:], ws.title)
        for m in ind_re.finditer(v):            # 요약 시트: INDIRECT("'"&A26&"'!I32") → A26에 적힌 시트의 I32
            nm = aname(ws, int(m.group(1)))
            if nm in b.sheets:
                out.append((nm, f'{m.group(2)}{m.group(3)}'))
        return out
    def mirror(ws, v):
        """칸 하나를 그대로 보여 주는 수식(=X, =IFERROR(X,""), INDIRECT)의 대상"""
        if not (isinstance(v, str) and v.startswith('=')):
            return None
        body = re.sub(r'^IFERROR\((.*),""\)$', r'\1', v[1:])
        m = ind_re.fullmatch(body)
        if m:
            nm = aname(ws, int(m.group(1)))
            return (nm, f'{m.group(2)}{m.group(3)}') if nm in b.sheets else None
        m = re.fullmatch(r"(?:(?:'((?:[^']|'')+)'|([^\s!(),=<>&\"'+*/:;^-]+))!)?\$?([A-Z]{1,3})\$?(\d+)", body)
        if m:
            return ((m.group(1) or '').replace("''", "'") or m.group(2) or ws.title, f'{m.group(3)}{m.group(4)}')
        return None
    o2re = re.compile(r'VALUE\(MID\(TRIM\(SUBSTITUTE\(')      # 허가배출기준 "4(12)"의 괄호 안 숫자 = 표준산소 (%)
    for ws in b.wb.worksheets:
        if ws.title in raws or ws.title == SHEET:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and o2re.search(c.value):
                    skip.add((ws.title, c.coordinate))
    pathrow = {}
    for sh, ref, row in path_cells:
        pathrow.setdefault((sh, ref), row)
    direct = {(sh, ref): row for sh, ref, row in direct_cells}
    owner = {}
    for r in rows:
        todo = [k for k, v in pathrow.items() if v == r['row']]
        seen = set(todo)
        while todo:
            sh, ref = todo.pop()
            owner.setdefault((sh, ref), r['row'])
            if sh not in b.sheets:
                continue
            for k in refs_of(b.wb[sh], b.wb[sh][ref].value):
                if k not in seen and k[0] in b.sheets and k[0] != SHEET and k[0] not in raws:
                    seen.add(k); todo.append(k)
    from collections import Counter
    row_owner = {}                   # 같은 줄의 다른 칸이 주로 쓰이는 물질 (계산과정에 물질별 줄이 쌓인 SOx·NOx·CO, 암모니아)
    cnt = {}
    for (sh, ref), rw in owner.items():
        cnt.setdefault((sh, int(re.sub(r'[A-Z]', '', ref))), Counter())[rw] += 1
    for k_, c_ in cnt.items():
        top = c_.most_common(2)
        if len(top) == 1 or top[0][1] > top[1][1]:
            row_owner[k_] = top[0][0]
    name_row = {}
    for r in rows:
        name_row.setdefault(_norm(r['sheet']), r['row']); name_row.setdefault(_norm(r['item']), r['row'])
    def header_text(ws, r, c, M):
        """칸의 머리글: 같은 열 위쪽(12줄까지)의 첫 글자 칸 + 같은 줄 왼쪽 글자 칸들"""
        texts = []
        for rr in range(r - 1, 0, -1):          # 위쪽 끝까지 (총탄화수소 계산과정 120줄), "-"·"X" 같은 자리 표시는 건너뜀
            tl = M.get((rr, c), (rr, c))
            v = ws.cell(*tl).value
            if isinstance(v, str) and len(v.strip()) > 1 and not v.startswith('='):
                texts.append(v); break
        for cc in range(c - 1, 0, -1):
            tl = M.get((r, cc), (r, cc))
            v = ws.cell(*tl).value
            if isinstance(v, str) and v.strip() and not v.startswith('='):
                texts.append(v)
        return _norm_unit(' '.join(texts))
    Mc = {}
    def merges_of_(sh):
        if sh not in Mc:
            Mc[sh] = {}
            for g in b.wb[sh].merged_cells.ranges:
                for rr in range(g.min_row, g.max_row + 1):
                    for cc in range(g.min_col, g.max_col + 1):
                        Mc[sh][(rr, cc)] = (g.min_row, g.min_col)
        return Mc[sh]
    from openpyxl.utils import coordinate_to_tuple as c2t
    def src_header(k):
        if not k or k[0] not in b.sheets:
            return ''
        rr, cc = c2t(k[1])
        return header_text(b.wb[k[0]], rr, cc, merges_of_(k[0]))
    for ws in b.wb.worksheets:
        if ws.sheet_state != 'visible' or ws.title == SHEET or ws.title in raws:
            continue
        form = '시험기록부' in _norm(ws['A1'].value)
        mine = by_sheet.get(ws.title)
        own1 = mine[0]['row'] if mine and len({r['row'] for r in mine}) == 1 else None
        lab = {ref for ref, _, _ in lab_cells(ws)} if form else set()
        pa = ws.print_area; pa = pa[0] if isinstance(pa, (list, tuple)) else pa
        c1, r1, c2, r2 = range_boundaries(pa.split('!')[-1].replace('$', '')) if pa else (1, 1, ws.max_column, ws.max_row)
        M = {}
        for g in ws.merged_cells.ranges:
            for rr in range(g.min_row, g.max_row + 1):
                for cc in range(g.min_col, g.max_col + 1):
                    M[(rr, cc)] = (g.min_row, g.min_col)
        groups = {}
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for c in row:
                v = c.value; key = (ws.title, c.coordinate)
                if isinstance(v, bool) or type(c).__name__ == 'MergedCell':
                    continue
                if v is None and key not in owner:
                    continue                 # 빈 칸은 결과 계산에 쓰이는 입력 칸만
                if isinstance(v, str) and not v.startswith('='):
                    continue
                if form and c.column == 1:
                    continue
                if key in skip or c.coordinate in lab:
                    continue
                refs = refs_of(ws, v)
                mt = mirror(ws, v)
                pkey = key if key in pathrow else (mt if mt in pathrow else None)
                dkey = key if key in direct else (mt if mt in direct else None)
                if pkey is None and any(s2 == SHEET for s2, _ in refs):
                    continue                 # '기준' 값을 보여 주는 칸 (방법검출한계 등)
                if pkey is None and any(k in skip for k in refs):
                    continue                 # 결과·허가배출기준·방법검출한계를 옮겨 보여 주는 칸 (요약 시트 포함)
                k = fmt_decs(c.number_format)
                if k == 'skip':
                    continue
                # 이 칸의 유효숫자를 정하는 기준 줄
                rr = pathrow.get(pkey) if pkey else None
                if rr is None and own1 is not None:
                    rr = own1                # 물질이 하나인 시트: 그 물질 (공용 칸을 옮긴 칸도)
                if rr is None:
                    rr = owner.get(key)
                if rr is None:               # 결과 계산에 쓰이는 칸을 옮겨 보여 주는 칸: 그 칸의 물질
                    rr = next((owner[k_] for k_ in refs if k_ in owner), None)
                if rr is None:
                    rr = row_owner.get((ws.title, c.row))
                if rr is None:               # 줄 이름(같은 줄 왼쪽 글자)이 물질 이름 (SOx 시험 기초자료 질소산화물·일산화탄소 줄)
                    for cc in range(c.column - 1, 0, -1):
                        t = _norm(ws.cell(*M.get((c.row, cc), (c.row, cc))).value)
                        hit = next((rw for nm, rw in name_row.items() if nm and nm in t), None) if t else None
                        if hit:
                            rr = hit; break
                if rr is None and mine:      # 한 시트에 물질이 여럿: 칸 위쪽에서 가장 가까운 결과 칸의 물질
                    rr = max(mine, key=lambda r: max([int(re.sub(r'[A-Z$]', '', it['result'])) for it in r['results']
                                                      if int(re.sub(r'[A-Z$]', '', it['result'])) <= c.row] or [-1]))['row']
                if rr is None and '중금속' in os.path.basename(path) and 3 <= c.column <= 9 and not form:
                    rr = next((r['row'] for r in rows if r['sheet'] == METAL_SHEETS[c.column - 3]), None)
                if rr is None:
                    rr = next((by_sheet[s2][0]['row'] for s2, _ in refs if s2 in by_sheet), None)
                if rr is None:
                    rr = name_row.get(_norm(ws.cell(c.row, 1).value))
                if rr is None:
                    rr = first['row']
                # 계산 자릿수 바닥: 결과가 직접 읽는 칸, 또는 결과 경로·선행 칸 가운데 머리글 단위가 결과 단위와 같은 칸
                # (옮겨 보여 주는 칸은 원래 칸의 머리글로도 봄: SOx 기록부 시료 농도 = 계산과정 D열 ppm)
                erow = None
                if dkey:
                    erow = direct[dkey]
                else:
                    for kk, hd in ((key, lambda: header_text(ws, c.row, c.column, M)), (mt, lambda: src_header(mt))):
                        if not kk or erow:
                            continue
                        er = pathrow.get(kk) or owner.get(kk) if kk != key else (pathrow.get(pkey) if pkey else owner.get(key))
                        u = unit_of.get(er)
                        if er and u and u in hd():
                            erow = er
                vb = re.sub(r'^IFERROR\((.*),""\)$', r'\1', v[1:]) if isinstance(v, str) and v.startswith('=') else ''
                dyn = f'$A{c.row}' if ind_re.fullmatch(vb) else None     # 요약 시트: 엑셀 매크로가 A열 물질 순서를 바꿔도 그 줄 물질의 N·E를 쓰게
                E = f"N('{SHEET}'!${ecol}${erow})" if erow else ''
                groups.setdefault((rr, k, E, c.number_format if k is not None else None, dyn and (dyn, bool(erow))), set()).add((c.row, c.column))
        if not groups:
            continue
        s = b.sx(ws.title)
        pri = max([int(x) for x in re.findall(r'priority="(\d+)"', s)] + [0])
        cf = ''; n = 0; nfix = npath = 0
        bcol = (COL or {}).get('sheet', 'B')
        for (row_, k, E, nf, dyn), cells in sorted(groups.items(), key=lambda t: (t[0][0], -1 if t[0][1] is None else t[0][1], t[0][2], t[0][3] or '', str(t[0][4]))):
            for ra, ca, rb, cb in _rects(cells):
                tl = f'{CL_(ca)}{ra}'
                sq = tl if (ra, ca) == (rb, cb) else f'{tl}:{CL_(cb)}{rb}'
                S = f"N('{SHEET}'!${col}${row_})"; E2 = E
                if dyn:              # 그 줄 A열 물질의 기준 줄 (못 찾으면 만들 때의 줄)
                    mt_ = f"MATCH($A{ra},'{SHEET}'!${bcol}$1:${bcol}$200,0)"
                    S = f"N(IFERROR(INDEX('{SHEET}'!${col}$1:${col}$200,{mt_}),'{SHEET}'!${col}${row_}))"
                    if dyn[1] and E:
                        E2 = f"N(IFERROR(INDEX('{SHEET}'!${ecol}$1:${ecol}$200,{mt_}),'{SHEET}'!${ecol}${E[E.rindex('$') + 1:-1]}))"
                rules = ''
                for d in (SIG_DECS if k is None else range(k + 1, SIG_DECS.stop)):
                    pri += 1
                    rules += f'<cfRule type="expression" dxfId="{_dxf_for(b, fmt_with_decs(nf, d), cache)}" priority="{pri}"><formula>{_value_cf(tl, S, d, k, E2)}</formula></cfRule>'
                if rules:
                    cf += f'<conditionalFormatting sqref="{sq}">{rules}</conditionalFormatting>'
            n += len(cells); nfix += len(cells) if k is not None else 0; npath += len(cells) if E else 0
        s = b.sx(ws.title)
        m = re.search(r'<(dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|drawing|legacyDrawing|tableParts|extLst)\b', s)
        s = s[:m.start()] + cf + s[m.start():] if m else s.replace('</worksheet>', cf + '</worksheet>')
        b.setsx(ws.title, s)
        log.append(f'{ws.title}: 측정값 유효숫자 표시 {n}칸 (고정 소수 칸 {nfix}: 그 자리보다 안 줄임, 계산 자릿수 바닥 {npath}칸, 기준 {", ".join(str(x) for x in sorted({g[0] for g in groups}))}행 N열)')
    return log


# 글자·단위·차트 고치기 (값·계산은 그대로). 근거: 같은 파일 안의 자료(검정곡선 표·기기 자료 머리글·계산과정 단위)와 같은 꼴의 다른 기록부
#   (파일 이름 정규식(옛 이름 포함), 시트, 칸, 바꿀 글자, 새 글자, 이유)
TEXT_FIXES = [
    ('총탄화수소', '시험기록부', 'H7', '현장측정', '현장분석', '시험검사기간: SOx·CO·NOx와 같게 「현장분석」 (사용자 결정)'),
    ('암모니아', '시험기록부(BA)', 'D11', 'y = 0.4277x - 0.0069', 'y = 0.4277x + 0.0069', '상관식 절편 부호 (검정곡선 표로 다시 구하면 +0.0069)'),
    ('암모니아', '시험기록부 (H2O2)', 'D11', '농도범위 : 0 ~ 1 μL/mL', '농도범위 : 0.1 ~ 1 μL/mL', '농도범위 = 표준 0.1~1 (상관식도 0 없이 6점)'),
    ('암모니아', '시험기록부(BA)', 'D11', '농도범위 : 0 ~ 1 μL/mL', '농도범위 : 0.1 ~ 1 μL/mL', '농도범위 = 표준 0.1~1 (상관식도 0 없이 6점)'),
    ('황화수소', '시험기록부', 'D11', '농도범위 : 0 ~ 1.0 mg/L', '농도범위 : 0.2 ~ 1.0 μg/mL', '농도범위 = 표준 0.2~1.0 (상관식도 0 없이), 단위는 검정곡선 표 Conc. (μg/mL)와 같게'),
    ('수은', '시험기록부', 'D11', 'Mercury 0.5 ng ~ 10 ng', 'Mercury 0.3 ng ~ 30 ng', '농도범위 = 검정곡선 표 0.3~30 ng'),
    ('염화수소', '시험기록부', 'D20', '(mg/mL)', '(ug/mL)', '단위: 기기 값·계산과정·기호 설명이 ug/mL (브로민·플루오린과 같게)'),
    ('염화수소', '시험기록부', 'F20', '(mg/mL)', '(ug/mL)', '단위 ug/mL'),
    ('염화수소', '시험기록부', 'G20', '(mg/mL)', '(ug/mL)', '단위 ug/mL'),
    ('브로민|브롬', '계산과정', 'H2', 'Vs (SL)', 'Vs (L)', '가스미터에서 읽은 부피 (표준상태는 N열, 염화수소·플루오린과 같게)'),
    ('사이안화수소|시안화수소', '계산과정', 'B2', '사이안화수소\n농도', '사이안화 이온\n농도', '기기 값은 사이안화 이온(CN⁻) 농도 (식의 26.017 = CN⁻, 기록부·기호 설명도 CN⁻)'),
    ('사이안화수소|시안화수소', '계산과정', 'E2', '시료 HCN 질량', '시료 CN- 질량', 'CN⁻ 질량'),
    ('사이안화수소|시안화수소', '계산과정', 'F2', '평균시료 HCN 질량', '평균시료 CN- 질량', 'CN⁻ 질량'),
    ('먼지', '계산과정', 'C2', '여지\n무게', '먼지\n무게', '채취 전후 무게 차 = 먼지 무게 (기록부·기호 설명 md = 먼지량)'),
    ('PAHs', '시험기록부', 'F15', '(ng/m3)', '(ng/Sm3)', '표준상태 단위 (같은 표 H15·J15, 결과 ng/Sm3)'),
    ('PAHs', '계산과정', 'G93', 'Conc.(ng/m3)', 'Conc.(ng/Sm3)', 'Vm(Sm3)로 나눈 값'),
    ('PAHs', '계산과정', 'M42', '제조농도[ng/ml]', '제조농도[ng]', '표준 양(ng): 기록부 F30 Conc. (ng)·기기 자료 Concentration (ng)과 같게'),
    ('CS2', '시험기록부-이황화탄소', 'U4', 'Conc.(ppb)', 'Conc.(ppm)', '표준 5.01 ppm 희석값 (검량선 표 F44 ppm)'),
    ('이황화메틸', '시험기록부-이황화메틸', 'U15', '평균농도(ppm)', '평균농도(ppb)', '평균하는 S열이 ppb'),
    ('알데하이드', '시험기록부', 'D10', '\n5) Detector', '\n7) Detector', '번호 5)가 두 번 → 7)'),
    ('이황화메틸', '시험기록부-이황화메틸', 'J25', '정량범위(ppb)', '정량한계(ppb)', '값 하나 = 정량한계 (다른 기록부와 같게)'),
    ('중금속', '시험기록부-금속화합물', 'D3', '크롬', '크로뮴', '공정시험기준 표기 (물질 시트 이름과 같게)'),
    ('황화수소', '계산과정', 'D2', '질량 [ug]\n(황화수소 농도 ug/mL) *20 mL)', '질량 (μg)\n(황화이온 농도 μg/mL × 20 mL)', '괄호 짝, 단위 μg (기록부 표·원문 식 7과 같게), 곱하는 것은 황화 이온 농도'),
    ('황화수소', '계산과정', 'B2', '황화수소농도\n[ug/mL]', '황화이온 농도\n(μg/mL)', '기기 값은 황화 이온(S²⁻) 농도 (표준 = 황화 이온 표준용액, 식 7의 32.06 = S, 사이안화수소 B2와 같게), 단위 μg'),
    ('황화수소', '계산과정', 'E2', '평균 질량(ug)', '평균 질량 (μg)', '단위 μg (기록부 표와 같게)'),
    ('황화수소', '계산과정', 'F2', '시료용액의\n부피(mL)\n(분석용시료 전체부피 200mL/20)', '부피 비\n(전체 200 mL /\n정량 20 mL)', '이 칸 10은 부피(mL)가 아니라 원문 식 7의 10 = 전체 200 mL / 정량에 쓴 20 mL'),
    ('폼알데하이드|포름알데하이드', '시험기록부', 'D10', ' Analytica\n', ' Analytical\n', '끝 글자 빠짐'),
    ('알데하이드', '계산과정', 'G2', 'Vm (L)', '(가스미터, L)', '가스미터에서 읽은 부피 (공정시험기준 식의 Vm은 표준상태 부피 = K열, 기록부 Vm 칸도 K열)'),
    ('알데하이드', '계산과정', 'K2', '최종 채취 시료량\nVs (L)', '표준상태 시료량\nVm (L)', '공정시험기준 식 3의 Vm (기록부 Vm 칸 = 이 값)'),
] + [('중금속', f'{m}화합물', 'H20', '가스량(L)', '가스량(m3)', '값은 계산과정 C18 = m³ (1.05 m³, L로 읽으면 1000배 차이)')
       for m in ('구리', '납', '아연', '크로뮴', '크롬', '니켈', '카드뮴', '베릴륨')]
# 글자 오타 (기기 자료 시트 빼고 모든 시트)
TYPOS = [('검정곡성', '검정곡선'), ('UV0Sis', 'UV-Vis'), ('Injecttion', 'Injection'), ('bandwith', 'bandwidth'), ('Sample fluch', 'Sample flush'),
         ('Concentaration', 'Concentration'), ('Concentraion', 'Concentration'), ('incresed', 'increased'), ('dtector temp', 'detector temp'), ('Responsible', 'Response')]
# 차트 글자·계열 (파일 이름에 든 말, 차트가 놓인 시트, 바꿀 글자, 새 글자, 이유)
CHART_FIXES = [
    ('암모니아', '시험기록부(BA)', "'시험기록부 (H2O2)'!$", "'시험기록부(BA)'!$", 'BA 검정곡선 차트가 H2O2 시트 표준을 그림 (복사 흔적) → BA 표준'),
    ('암모니아', '시험기록부(BA)', 'y = 0.4277x - 0.0069', 'y = 0.4277x + 0.0069', '추세선 글 절편 부호'),
    ('암모니아', '시험기록부 (전체)', 'y = 0.4246x - 0.0009', 'y = 0.4253x - 0.0064', '추세선 글 = 그려진 표준의 회귀 (H2O2 상관식과 같음)'),
    ('암모니아', '시험기록부 (전체)', 'R² = 0.9999', 'R² = 0.9997', '결정계수'),
    ('암모니아', '*', 'Absorbence', 'Absorbance', '축 제목 오타'),
    ('페놀', '시험기록부', 'y = 0.130 x - 0.010', 'y = 0.131 x - 0.010', '추세선 글 = 표준 회귀 (기울기 0.13056)'),
    ('페놀', '시험기록부', 'R² = 0.995', 'R² = 0.994', '결정계수 0.99415'),
    ('이황화메틸', '시험기록부-이황화메틸', 'Concentration(ppm)', 'Concentration(ppb)', 'x축 = ppb 표준 (S열)'),
    ('플루오린|불소', '시험기록부', '<a:t>불소</a:t>', '<a:t>플루오린</a:t>', '차트 제목을 공정시험기준 표기로'),
    ('총탄화수소', '*', 'hyrocarbon', 'hydrocarbon', '차트 제목 오타'),
    ('알데하이드', '시험기록부', '<a:t>제조농도</a:t>', '<a:t>제조농도 (ug/mL)</a:t>', 'x축 단위 = 표 F31 Conc. (ug/mL)'),
    ('황화수소', '시험기록부', '<a:t>ug/mL)', '<a:t>μg/mL)', 'x축 단위 = 표 G27 Conc. (μg/mL)'),
]


def neg_zero(b, path):
    """사용자 결정 (v2.3.3): 모든 기록부에서 기기 값이 음수이거나 "-"·n.a. 같은 글자면 0, 빈칸(띄어쓰기뿐 포함)만 분석 안 함(평균에서 뺌).
    중금속·비소·총탄화수소·IC 3종·GC/MS는 기기 자료를 읽는 수식에서, 연구소가 계산과정에 직접 적는 기록부는 그 값을 쓰는 첫 수식에서"""
    base = os.path.basename(path); log = []
    if '계산과정' not in b.sheets:
        return log
    cs = b.wb['계산과정']
    def fix(ref, pat, rep, why):
        v = str(cs[ref].value or '')
        m = re.fullmatch(pat, v, re.S)
        if m:
            w = rep(m)
            if w != v and _set(b, '계산과정', ref, w):
                log.append(f'계산과정!{ref}: {why}')
    WHY = '기기 값 음수·"-" 같은 글자는 0, 빈칸만 평균에서 뺌'
    if re.search('사이안화수소|시안화수소', base):
        for r in range(3, 9):
            fix(f'E{r}', rf'=IF\(B{r}="","",B{r}\*(.*)\)', lambda m, r=r: f'=IF({blank(f"B{r}")},"",{pos(f"B{r}")}*{m.group(1)})', WHY)
    if '암모니아' in base:
        for r in range(3, 16):
            fix(f'E{r}', rf'=IF\(B{r}="","",B{r}\*(.*)\)', lambda m, r=r: f'=IF({blank(f"B{r}")},"",{pos(f"B{r}")}*{m.group(1)})', WHY)
    if '황화수소' in base:
        for r in range(3, 9):
            fix(f'D{r}', rf'=IF\(B{r}="","",B{r}\*20\*(.*)\)', lambda m, r=r: f'=IF({blank(f"B{r}")},"",{pos(f"B{r}")}*20*{m.group(1)})', WHY)
    if '수은' in base:
        for r in range(3, 15):
            fix(f'F{r}', rf'=IF\(C{r}="","",IFERROR\(C{r}/(.*)\)', lambda m, r=r: f'=IF({blank(f"C{r}")},"",IFERROR({pos(f"C{r}")}/{m.group(1)})', WHY)
    if '페놀' in base:
        for r in range(3, 9):
            fix(f'E{r}', rf'=IF\(B{r}="","",B{r}\*10\)', lambda m, r=r: f'=IF({blank(f"B{r}")},"",{pos(f"B{r}")}*10)', WHY)
    if '알데하이드' in base:
        for r0 in (8, 11, 14, 17):
            rs = [f'B{r0 + i}' for i in range(3)]
            n = '+'.join(f'IF({blank(x)},0,1)' for x in rs); sm = '+'.join(f'IF({blank(x)},0,{pos(x)})' for x in rs)
            fix(f'C{r0}', rf'=IF\(COUNT\(B{r0}:B{r0 + 2}\)=0,"",AVERAGE\(B{r0}:B{r0 + 2}\)\)', lambda m, n=n, sm=sm: f'=IF(({n})=0,"",({sm})/({n}))', WHY + ' (평균)')
    if '먼지' in base:
        # 여지 무게(채취 전·후, 현장바탕 전·후): 숫자 모양 글자도 숫자로 평균 (AVERAGE는 글자를 조용히 빼서 무게 차가 틀렸음).
        # 무게는 "검출 안 됨"이 없으므로 빈칸·숫자 아닌 글자는 평균에서 뺌, 하나도 없으면 빈칸
        for col in 'ABDE':
            xs = [f'{col}{r}' for r in (11, 12, 13)]
            v = lambda x: f'IF(ISNUMBER({x}),{x},IFERROR(VALUE({clean(x)}),""))'
            n = '+'.join(f'ISNUMBER({v(x)})' for x in xs)
            sm = '+'.join(f'N({v(x)})' for x in xs)
            fix(f'{col}14', rf'=(?:IFERROR\()?AVERAGE\({col}11:{col}13\)(?:,""\))?', lambda m, n=n, sm=sm: f'=IF(({n})=0,"",({sm})/({n}))',
                '여지 무게 평균: 숫자 모양 글자도 숫자로, 빈칸·글자는 평균에서 뺌')
    if 'SOx' in base:
        for r in range(5, 14):
            v = str(cs[f'I{r}'].value or '')
            if v.startswith(f'=IF(D{r}="","",') and pos(f'D{r}') not in v:
                body = v[len(f'=IF(D{r}="","",'):]
                body = re.sub(rf'(?<![A-Z$])D{r}(?!\d)', pos(f'D{r}'), body)
                if _set(b, '계산과정', f'I{r}', f'=IF({blank(f"D{r}")},"",' + body):
                    log.append(f'계산과정!I{r}: {WHY}')
    if '수은' in base and '시험기록부' in b.sheets:
        v = str(b.wb['시험기록부']['K26'].value or '')
        if '<0,"0",' in v and _set(b, '시험기록부', 'K26', v.replace('<0,"0",', '<0,0,')):
            log.append('시험기록부!K26: 음수일 때 글자 "0" 대신 숫자 0 (칸 서식 0.000000대로)')
    return log


def _rich_inline(b, sh, ref):
    """글자 칸(inlineStr)의 평문 첨자(m3, Sm3, NH3 …)를 위·아래첨자 글자로 (scripts_rule.convert_si)"""
    import scripts_rule as SR
    fonts, font_of = SR._fonts(b)
    x = b.sx(sh)
    m = re.search(rf'<c r="{ref}"([^>]*)>\s*<is>(.*?)</is>\s*</c>', x, re.S)
    if not m:
        return False
    st = re.search(r' s="(\d+)"', m.group(1))
    fid = font_of[int(st.group(1))] if st and int(st.group(1)) < len(font_of) else 0
    new = SR.convert_si('<si>' + m.group(2) + '</si>', fonts[fid] if fid < len(fonts) else fonts[0])
    if not new:
        return False
    b.setsx(sh, x[:m.start(2)] + new[len('<si>'):-len('</si>')] + x[m.end(2):])
    return True


def _shrink_style(b, st):
    """칸 서식 st를 본떠 "셀에 맞춤"을 켠 서식 번호 (수식·숫자 칸은 셀에 맞춤 — 9가지 기준 ④)"""
    x = b.text('xl/styles.xml')
    cx = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', x, re.S)
    xfs = re.findall(r'<xf\b[^>]*?(?:/>|>.*?</xf>)', cx.group(2), re.S)
    xf = xfs[int(st)]
    if 'shrinkToFit="1"' in xf:
        return st
    if '<alignment' in xf:
        new = re.sub(r'<alignment\b', '<alignment shrinkToFit="1"', xf, count=1).replace('wrapText="1"', 'wrapText="0"')
    elif xf.endswith('/>'):
        new = xf[:-2] + ' applyAlignment="1"><alignment shrinkToFit="1"/></xf>'
    else:
        new = xf.replace('</xf>', '<alignment shrinkToFit="1"/></xf>')
    if 'applyAlignment' not in new:
        new = new.replace('<xf ', '<xf applyAlignment="1" ', 1)
    b.put('xl/styles.xml', x.replace(cx.group(0), f'<cellXfs count="{int(cx.group(1)) + 1}">{cx.group(2)}{new}</cellXfs>'))
    return str(int(cx.group(1)))


def _charts_of(b, sheet):
    """시트에 놓인 차트 파트들"""
    sp = b.sheets[sheet]; rp = sp.replace('worksheets/', 'worksheets/_rels/') + '.rels'
    out = []
    for d in re.findall(r'Target="([^"]*drawings/drawing\d+\.xml)"', b.text(rp) if rp in b.parts else ''):
        dp = posixpath.normpath(posixpath.join(posixpath.dirname(sp), d)); drp = dp.replace('drawings/', 'drawings/_rels/') + '.rels'
        for c in re.findall(r'Target="([^"]*charts/chart\d+\.xml)"', b.text(drp) if drp in b.parts else ''):
            out.append(posixpath.normpath(posixpath.join(posixpath.dirname(dp), c)))
    return out


def text_fixes(b, path):
    from raw_layout import is_raw_paste
    base = os.path.basename(path); log = []
    touched = set()
    for key, sh, ref, old, new, why in TEXT_FIXES:
        if re.search(key, base) and sh in b.sheets:
            v = b.wb[sh][ref].value
            if isinstance(v, str) and not v.startswith('=') and old in v:
                b.setv(sh, ref, v.replace(old, new, 1)); b.wb[sh][ref].value = v.replace(old, new, 1)
                log.append(f'{sh}!{ref}: "{old}" → "{new}" ({why})'); touched.add((sh, ref))
    for sh, ref in sorted(touched):     # 새로 쓴 글자의 m3·Sm3 같은 첨자도 서식 있는 글자로 (run_all의 첨자 규칙과 같게)
        _rich_inline(b, sh, ref)
    for ws in b.wb.worksheets:
        if is_raw_paste(ws):
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and not v.startswith('=') and any(o in v for o, _ in TYPOS):
                    w = v
                    for o, n in TYPOS:
                        w = w.replace(o, n)
                    b.setv(ws.title, c.coordinate, w); c.value = w
                    log.append(f'{ws.title}!{c.coordinate}: 오타 ' + ', '.join(f'{o}→{n}' for o, n in TYPOS if o in v))
    for key, sh, old, new, why in CHART_FIXES:
        if not re.search(key, base):
            continue
        for s2 in ([sh] if sh != '*' else list(b.sheets)):
            if s2 not in b.sheets:
                continue
            for cp in _charts_of(b, s2):
                x = b.text(cp)
                if old in x:
                    b.put(cp, x.replace(old, new)); log.append(f'{s2} 차트 {posixpath.basename(cp)}: "{old}" → "{new}" ({why})')
    # 여러 물질 시트가 있는 기록부(중금속·VOCs): 물질 시트의 시험검사기간을 요약 시트와 같게 (요약 시트만 예시 값이 바뀌어
    # 물질 시트 기간·시험기한이 요약과 달랐음: 중금속 6일 ↔ 2일, VOCs 9일 → 시험기한 4/13 ↔ 4/2)
    lab = lambda v: re.sub(r'\s', '', str(v or '')) == '시험검사기간'
    def period_cell(ws):
        for row in ws.iter_rows(max_row=12):
            for c in row:
                if lab(c.value):
                    return ws.cell(c.row, c.column + 1)
    summ = next((t for t in b.sheets if t in ('시험기록부-금속화합물', '시험기록부-VOCs')), None)
    if summ:
        sc = period_cell(b.wb[summ])
        for t in b.sheets:
            if t == summ or t not in b.wb.sheetnames:      # 기준 시트는 XML에만 있음
                continue
            ws = b.wb[t]
            if is_raw_paste(ws):
                continue
            pc = period_cell(ws)
            if sc is None or pc is None or (isinstance(pc.value, str) and pc.value.startswith('=')):
                continue
            st = b.style_of(t, pc.coordinate)
            f = f"'{summ}'!{sc.coordinate}"
            b.setf(t, pc.coordinate, f, style=_shrink_style(b, b.style_with_format(st, '0"일"')) if st is not None else None); pc.value = '=' + f; pc.number_format = '0"일"'
            log.append(f'{t}!{pc.coordinate}: 시험검사기간 = 요약 시트 {summ}!{sc.coordinate} (고정 값 {"6일" if "금속" in summ else "9일"}이 요약과 달랐음)')
    # SOx: 공정시험기준 정량한계 칸이 숫자 0 → 기준 시트 값('-': 원문에 제시값 없음)
    if 'SOx' in base and '기준' in b.sheets:      # 기준 시트(add_sheet)는 XML에만 있음: 줄 순서 황산화물·질소산화물·일산화탄소
        rec = next((t for t in b.sheets if t.startswith('시험기록부-SOx')), None)
        kx = b.sx('기준')
        if rec:
            for r0, row, want in ((18, 2, '황산화물'), (19, 3, '질소산화물'), (20, 4, '일산화탄소')):
                c = b.wb[rec][f'J{r0}']; item = str(b.wb[rec][f'D{r0}'].value or '').strip()
                if c.value == 0 and item == want and want in kx:
                    _set(b, rec, f'J{r0}', f"='기준'!$H${row}")
                    log.append(f'{rec}!J{r0}: 정량한계 0 → 기준 시트 {item} 값 (원문에 제시값 없음 "-")')
    return log


def _rich_pieces(b, sh, ref, parts):
    """parts [(글자, None|'superscript'|'subscript')] → 그 칸을 서식 있는 글자로 (글꼴은 칸 서식 그대로)"""
    import scripts_rule as SR
    from xml.sax.saxutils import escape
    text = ''.join(t for t, _ in parts)
    b.setv(sh, ref, text); b.wb[sh][ref].value = text
    fonts, font_of = SR._fonts(b)
    x = b.sx(sh)
    m = re.search(rf'<c r="{ref}"([^>]*)>\s*<is>(.*?)</is>\s*</c>', x, re.S)
    if not m:
        return False
    st = re.search(r' s="(\d+)"', m.group(1))
    fid = font_of[int(st.group(1))] if st and int(st.group(1)) < len(font_of) else 0
    fx = fonts[fid] if fid < len(fonts) else fonts[0]
    body = ''.join(f'<r>{SR.rpr_of(fx, va)}<t xml:space="preserve">{escape(t)}</t></r>' for t, va in parts if t)
    b.setsx(sh, x[:m.start(2)] + body + x[m.end(2):])
    return True


def _split_scripts(text, toks):
    """toks {글자 조각: [(글자, 첨자)]}: text 안 조각마다 그 첨자 나눔으로"""
    parts = [(text, None)]
    for tok, rep in toks.items():
        out = []
        for t, va in parts:
            if va is not None or tok not in t:
                out.append((t, va)); continue
            segs = t.split(tok)
            for i, sg in enumerate(segs):
                if sg:
                    out.append((sg, None))
                if i < len(segs) - 1:
                    out += rep
        parts = out
    return parts


EQ_RE = re.compile(r'(?s)^(.*?상관식\s*:\s*y\s*=\s*)(-?\d+\.(\d+))\s*x\s*([+-])\s*(\d+\.(\d+))(\s*\n.*?결정계수\s*:\s*R(?:\^2|²)\s*=\s*)(\d+\.(\d+))(.*)$')


def _trend_ranges(b, sh):
    """시트 차트에서 추세선이 있는 계열의 (x 범위, y 범위)"""
    for cp in _charts_of(b, sh):
        for ser in re.findall(r'<c:ser>.*?</c:ser>', b.text(cp), re.S):
            if '<c:trendline>' in ser:
                xf = re.search(r'<c:xVal>.*?<c:f>(.*?)</c:f>', ser, re.S); yf = re.search(r'<c:yVal>.*?<c:f>(.*?)</c:f>', ser, re.S)
                if xf and yf:
                    return xf.group(1), yf.group(1)
    return None


def consistency_fixes(b, path):
    """v2.3.3 독립 점검: 같은 파일 안 같은 값이 시트마다 따로 적혀 어긋나는 곳을 연결, 손으로 적은 상관식·추세선 글을 표에서 계산,
    첨자·괄호·계산과정 식 기호를 기록부와 같게"""
    base = os.path.basename(path); log = []
    q = lambda t: "'" + t.replace("'", "''") + "'"
    # ① VOCs 물질 시트의 시료 인수 시각(E6): 요약 시트 값으로 (물질 시트마다 17·18로 따로 적혀 시험기한이 요약과 달라질 수 있었음)
    if 'VOCs' in base and '시험기록부-VOCs' in b.wb.sheetnames:
        for t in b.wb.sheetnames:
            ws = b.wb[t]
            if t in ('시험기록부-VOCs', '기준') or not str(ws['D6'].value or '').startswith("='시험기록부-VOCs'"):
                continue
            e6 = ws['E6'].value
            if isinstance(e6, (int, float)) and _set(b, t, 'E6', "='시험기록부-VOCs'!E6"):
                log.append(f'{t}!E6: 시료 인수 시각 = 요약 시트 E6 (따로 적은 {e6})')
            d9 = ws['D9'].value
            if isinstance(d9, str) and d9.count('(') == d9.count(')') + 1 and d9.rstrip().endswith('5977B'):
                b.setv(t, 'D9', d9.rstrip() + ')'); ws['D9'].value = d9.rstrip() + ')'
                log.append(f'{t}!D9: 괄호 짝 ")"')
    # ② 암모니아: BA·전체 시트의 인수 시각(F6)·시험검사기간(I7)을 H2O2 시트로 (같은 값을 따로 적음)
    #    (전체 시트 방법바탕·정량한계·방법검출한계 H16·J16·K16은 기준 시트 시험 기초자료 줄로 따로 관리·유효숫자 표시하므로 연결하지 않음)
    #    H2O2 시트의 표준산소·실측산소(D16·E16)는 H2O2 줄(계산과정 O10·P10) (BA 줄 O4·P4를 보여 계산에 쓴 값과 다를 수 있었음)
    if '암모니아' in base:
        h = '시험기록부 (H2O2)'
        if h in b.wb.sheetnames:
            H = b.wb[h]
            for t, refs in (('시험기록부(BA)', ('F6', 'I7')), ('시험기록부 (전체)', ('F6', 'I7'))):
                if t not in b.wb.sheetnames:
                    continue
                for ref in refs:
                    v, hv = b.wb[t][ref].value, H[ref].value
                    if isinstance(v, (int, float)) and v == hv and _set(b, t, ref, f"={q(h)}!{ref}"):
                        log.append(f'{t}!{ref}: = {h}!{ref} (같은 값 {v}을 따로 적음)')
            for ref, old, new in (('D16', '=계산과정!O4', '=계산과정!O10'), ('E16', '=계산과정!P4', '=계산과정!P10')):
                if H[ref].value == old and _set(b, h, ref, new):
                    log.append(f'{h}!{ref}: {old[1:]} → {new[1:]} (H2O2 결과에 쓰는 산소 농도)')
            # (전체) 시트: 두 흡수액(BA 줄 P4, H2O2 줄 P10)의 실측산소가 다르면 "BA / H2O2" 둘 다 (한 칸에 BA 값만 보여 H2O2 줄 결과와 안 맞던 것)
            t = '시험기록부 (전체)'
            if t in b.wb.sheetnames and b.wb[t]['E16'].value == '=계산과정!P4':
                P4, P10 = '계산과정!P4', '계산과정!P10'
                f = f'=IF({P4}&""={P10}&"",{P4},IF({P4}&""="",{P10},IF({P10}&""="",{P4},{P4}&" / "&{P10})))'
                if _set(b, t, 'E16', f):
                    log.append(f'{t}!E16: 실측산소가 두 흡수액에서 다르면 "BA / H2O2" 둘 다 보임')
    # ③ 손으로 적은 상관식·결정계수(D11) → 검정곡선 표에서 계산 (SLOPE·INTERCEPT·RSQ, 원래 적힌 자릿수대로). 표를 바꾸면 따라감
    for t in list(b.wb.sheetnames):
        ws = b.wb[t]
        if t == '기준':
            continue
        v = ws['D11'].value
        m = EQ_RE.match(v) if isinstance(v, str) and not v.startswith('=') else None
        rg = _trend_ranges(b, t) if m else None
        if not (m and rg):
            continue
        X, Y = rg
        fmt = lambda d: '"0.' + '0' * len(d) + '"'
        lit = lambda txt: '&CHAR(10)&'.join('"' + seg.replace('"', '""') + '"' for seg in txt.split('\n'))
        a = f'IFERROR(TEXT(SLOPE({Y},{X}),{fmt(m.group(3))}),"")'
        sg = f'IFERROR(IF(INTERCEPT({Y},{X})<0," - "," + "),"")'
        c = f'IFERROR(TEXT(ABS(INTERCEPT({Y},{X})),{fmt(m.group(6))}),"")'
        r2 = f'IFERROR(TEXT(RSQ({Y},{X}),{fmt(m.group(9))}),"")'
        f = f'={lit(m.group(1))}&IF({a}="","",{a}&"x"&{sg}&{c})&{lit(m.group(7))}&{r2}&{lit(m.group(10))}'   # 표가 비면 식 자리도 빈칸 ("y = x"가 찍히지 않게)
        if _set(b, t, 'D11', f):
            log.append(f'{t}!D11: 상관식·결정계수를 검정곡선 표({X}, {Y})에서 계산 (적혀 있던 "{m.group(2)}x {m.group(4)} {m.group(5)}, {m.group(8)}"와 같은 자릿수)')
    # ④ 차트 추세선 글: 손으로 적은 글(c:tx) 대신 엑셀이 계산하는 글 (적힌 자릿수 그대로 표시 서식)
    for t in b.sheets:
        for cp in _charts_of(b, t):
            x = b.text(cp); y = x
            for lbl in re.findall(r'<c:trendlineLbl>.*?</c:trendlineLbl>', x, re.S):
                tx = re.search(r'<c:tx>.*?</c:tx>', lbl, re.S)
                if not tx:
                    continue
                nums = re.findall(r'\d+\.(\d+)', ''.join(re.findall(r'<a:t>(.*?)</a:t>', tx.group(0))))
                d = max((len(n) for n in nums), default=4)
                new = lbl.replace(tx.group(0), '')
                new = re.sub(r'<c:numFmt [^>]*/>', '', new)
                nf = f'<c:numFmt formatCode="0.{"0" * d}" sourceLinked="0"/>'
                new = re.sub(r'(<c:trendlineLbl>(?:<c:layout>.*?</c:layout>|<c:layout/>)?)', lambda mm: mm.group(1) + nf, new, count=1, flags=re.S)
                # 손으로 적은 글의 글꼴(크기·색)을 c:txPr로 옮김 (없으면 엑셀 기본 글꼴로 작게 찍힘; 순서: … numFmt, spPr, txPr)
                if '<c:txPr>' not in new:
                    rich = re.search(r'<c:rich>(.*?)</c:rich>', tx.group(0), re.S)
                    rx = rich.group(1) if rich else ''
                    bp = (re.search(r'<a:bodyPr\b[^>]*?(?:/>|>.*?</a:bodyPr>)', rx, re.S) or [None])[0] or '<a:bodyPr/>'
                    dr = re.search(r'<a:defRPr\b[^>]*?(?:/>|>.*?</a:defRPr>)', rx, re.S)
                    if dr:
                        drx = dr.group(0)
                    else:
                        rp = re.search(r'<a:rPr\b([^>]*?)(/>|>(.*?)</a:rPr>)', rx, re.S)
                        drx = (f'<a:defRPr{rp.group(1)}>{rp.group(3)}</a:defRPr>' if rp and rp.group(3) else f'<a:defRPr{rp.group(1)}/>') if rp else ''
                    if drx:
                        drx = re.sub(r'\s(?:lang|altLang|dirty|err)="[^"]*"', '', drx)
                        tp = f'<c:txPr>{bp}<a:lstStyle/><a:p><a:pPr>{drx}</a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>'
                        new = new.replace('</c:trendlineLbl>', tp + '</c:trendlineLbl>') if '<c:extLst>' not in new else new.replace('<c:extLst>', tp + '<c:extLst>', 1)
                y = y.replace(lbl, new)
            if y != x:
                b.put(cp, y); log.append(f'{t} 차트 {posixpath.basename(cp)}: 추세선 글을 엑셀이 계산하게 (손으로 적은 식은 표를 바꿔도 그대로였음)')
    # ⑤ 차트 축 제목 끝의 탭 글자
    for cp in sorted({c for t in b.sheets for c in _charts_of(b, t)}):
        x = b.text(cp); y = re.sub(r'\t+</a:t>', '</a:t>', x)
        if y != x:
            b.put(cp, y); log.append(f'차트 {posixpath.basename(cp)}: 글자 끝 탭 지움')
    # ⑥ 첨자 (README 10: 화학식·이온)
    SUP = 'superscript'; SUB = 'subscript'
    sc = []
    if '황화수소' in base:
        sc += [('시험기록부', 'D20', {'S2-': [('S', None), ('2-', SUP)]}), ('시험기록부', 'A26', {'Na2S': [('Na', None), ('2', SUB), ('S', None)], 'H2O': [('H', None), ('2', SUB), ('O', None)]})]
    if re.search('사이안화수소|시안화수소', base):
        sc += [('계산과정', 'E2', {'CN-': [('CN', None), ('-', SUP)]}), ('계산과정', 'F2', {'CN-': [('CN', None), ('-', SUP)]})]
    if '아세트알데하이드' in base:
        sc += [('계산과정', 'L2', {'CH3CHO': [('CH', None), ('3', SUB), ('CHO', None)]})]
    if '알데하이드' in base:
        sc += [('시험기록부', 'D10', {'% H2O': [('% H', None), ('2', SUB), ('O', None)]})]
    for sh, ref, toks in sc:
        v = b.wb[sh][ref].value if sh in b.wb.sheetnames else None
        if isinstance(v, str) and not v.startswith('=') and any(k in v for k in toks):
            if _rich_pieces(b, sh, ref, _split_scripts(v, toks)):
                log.append(f'{sh}!{ref}: 첨자 ' + ', '.join(k for k in toks if k in v))
    # ⑦ 폼알데하이드: 차트 뒤에 숨은 숫자(A38 = 8524, 인쇄 영역 안·PDF 글자에 남음)
    if re.search('폼알데하이드|포름알데하이드', base) and '시험기록부' in b.wb.sheetnames:
        if b.wb['시험기록부']['A38'].value == 8524:
            b.clear('시험기록부', ['A38']); b.wb['시험기록부']['A38'].value = None
            log.append('시험기록부!A38: 차트 뒤에 숨은 숫자 8524 지움')
            # 빈 차트 칸이 된 A38:J46에 차트를 그림 규칙대로 다시 놓음 (아세트알데하이드와 같은 자리·크기: 9가지 기준 ⑧)
            import layout_rules as LR
            ws = b.wb['시험기록부']; pa = ws.print_area
            rng = (pa if isinstance(pa, str) else pa[0]).split('!')[-1].replace('$', '') if pa else None
            if rng:
                LR.place(b, '시험기록부', rng, ws=ws)
                log.append('시험기록부: 검량선 차트를 빈 차트 칸 A38:J46에 그림 규칙대로 다시 놓음')
    # ⑧ 알데하이드 계산과정 식(인쇄 영역 밖 수식 개체): 공정시험기준 식 3대로 분모를 Vm(표준상태 부피)만 (기록부 식 그림과 같게)
    if '알데하이드' in base:
        for dp in [p for p in b.parts if re.match(r'xl/drawings/drawing\d+\.xml$', p)]:
            x = b.text(dp)
            if '<m:oMath' not in x or '760' not in x:
                continue
            i = x.find('<m:den>', x.find('<m:oMath'))
            depth, j = 0, i
            for mm in re.finditer(r'<(/?)m:den>', x[i:]):
                depth += -1 if mm.group(1) else 1
                if depth == 0:
                    j = i + mm.end(); break
            den = x[i:j]
            first = den[:den.find('</m:sSub>') + len('</m:sSub>')]
            if '760' in den and '𝑉' in first and '𝑚' in first:
                x = x[:i] + first + '</m:den>' + x[j:]
                fb0 = x.find('<mc:Fallback'); fb1 = x.find('</mc:Fallback>')
                fb = x[fb0:fb1]
                runs = re.findall(r'<a:r>.*?</a:r>', fb, re.S)
                if runs:
                    r0 = re.sub(r'<a:t>.*?</a:t>', '<a:t>((𝐴_𝑎−𝐴_𝑏)×𝑉)/𝑉_𝑚 ×22.4/〖𝑀𝑊〗_𝑎 ×𝐵</a:t>', runs[0], flags=re.S)
                    fb2 = fb.replace(runs[0], r0, 1)
                    for r_ in runs[1:]:
                        fb2 = fb2.replace(r_, '', 1)
                    x = x[:fb0] + fb2 + x[fb1:]
                b.put(dp, x); log.append(f'계산과정 식 개체({posixpath.basename(dp)}): 분모 Vm × Pa/760 × 273/(273+Ta) → Vm (표준상태 부피, 공정시험기준 식 3·기록부 식과 같게)')
    return log


def qa_fixes(b, path):
    """결과 경로 밖 수식 손질 (시험기한·정도관리 판정)"""
    import os
    base = os.path.basename(path); log = []
    form = next((ws.title for ws in b.wb.worksheets if '시험기록부' in str(ws['A1'].value or '').replace(' ', '')), None)
    if not form:
        return log
    v = lambda ref: str(b.wb[form][ref].value or '')
    # 시험기한 = 시료인수일부터 시험검사 기간(일) 근무일, 인수 시각이 13시 전이면 그날을 하루로 (다른 17개 기록부와 같게)
    if '황화수소' in base and 'DAY((LEFT(' in v('J7'):
        if _set(b, form, 'J7', '=IF(D6="","",WORKDAY(D6,IF(F6<13,(I7-1),I7),N7))'):
            log.append(f'{form}!J7: 시험기한 — 13시 전 인수 규칙 넣고 기간을 숫자로 (원본은 DAY(LEFT(기간,1))이라 10일 이상이면 틀리고 시각 규칙 없음)')
    if 'CS2' in base and v('I7').endswith(',0)+1'):
        if _set(b, form, 'I7', v('I7')[:-2]):
            log.append(f'{form}!I7: 시험기한 끝의 +1 뺌 (다른 기록부와 같게, 원본은 하루 늦게 나옴)')
    # 벤조(a)피렌 정도관리 판정: 회수율 50 %∼150 %, RRF 상대표준편차 30 % 이내는 경계 포함 (ES 01525.1a 6.1.3·6.1.4)
    if 'PAHs' in base:
        f52 = '=IF(AND(D53>=50,D53<=150,E53>=50,E53<=150,F53>=50,F53<=150),"적합","부적합")'
        f53 = '=IF(AND(G53>=-30,G53<=30),"적합","부적합")'
        if 'D53>50' in v('J52') and _set(b, form, 'J52', f52):
            log.append(f'{form}!J52: 회수율 50 %∼150 % 경계 포함 (원본은 50·150을 부적합)')
        if 'G53>-30' in v('J53') and _set(b, form, 'J53', f53):
            log.append(f'{form}!J53: RRF 상대표준편차 30 % 이내 경계 포함')
    return log


RAWREAD = re.compile(r"IF\((?P<r>(?:'[^']+'|[A-Za-z_][\w ]*)!\$?[A-Z]+\$?\d+)=\"\",\"\",IF\((?P=r)<0,0,(?P=r)\)\)")


def zero_and_text(b):
    """계산과정 시트 손질 (기록부 시트는 그대로)
    ① 음수를 0으로 바꿀 때 글자 "0"이 아니라 숫자 0: 글자 "0"은 엑셀에서 어떤 숫자보다 크게 비교돼 불검출 판정·반올림이 틀어지고, 같은 줄에 0.0000과 0이 섞여 보인다
    ② 기기 값을 읽는 칸: 숫자가 아닌 값("-", "<0.001", "N/A" 등 기기가 검출 못 했다는 표시)은 0으로 본다. 원래는 그대로 넘어가 평균이 안 나오고 최종 농도가 빈칸이 됐다. 빈 칸은 그대로 빈칸"""
    log = []
    from raw_layout import is_raw_paste
    raws = [ws.title for ws in b.wb.worksheets if '시험기록부' not in str(ws['A1'].value or '').replace(' ', '') and is_raw_paste(ws)]
    # 기기 값이 띄어쓰기뿐인 칸도 빈칸(분석 안 함)으로: IF(기기칸="","",…) → IF(TRIM(기기칸&"")="","",…) (IC 3종과 같게)
    raw_blank = re.compile(r"IF\((?P<r>(?:" + '|'.join(re.escape("'" + t + "'") + '|' + re.escape(t) for t in raws) + r")!\$?[A-Z]+\$?\d+)=\"\",\"\"") if raws else None
    for ws in b.wb.worksheets:
        if '시험기록부' in str(ws['A1'].value or '').replace(' ', '') or ws.title == '기준':
            continue
        n1 = n2 = n3 = 0
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith('=')):
                    continue
                w = v.replace('<0,"0",', '<0,0,')
                n1 += w != v
                w2 = RAWREAD.sub(lambda m: f'IF({m["r"]}="","",IF(ISNUMBER({m["r"]}),MAX({m["r"]},0),IFERROR(MAX(VALUE({clean(m["r"])}),0),0)))', w)
                n2 += w2 != w
                w3 = raw_blank.sub(lambda m: f'IF({blank(m["r"])},""', w2) if raw_blank else w2
                n3 += w3 != w2
                if w3 != v:
                    _set(b, ws.title, c.coordinate, w3)
        if n1:
            log.append(f'{ws.title}: 음수일 때 글자 "0" → 숫자 0 ({n1}칸)')
        if n2:
            log.append(f'{ws.title}: 기기 값이 "-" 같은 글자면 0(불검출)으로 계산 ({n2}칸, 원래는 최종 농도가 빈칸)')
        if n3:
            log.append(f'{ws.title}: 기기 값이 띄어쓰기뿐이면 빈칸(분석 안 함)으로 ({n3}칸)')
    return log
