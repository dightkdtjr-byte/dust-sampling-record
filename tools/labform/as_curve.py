# 비소화합물: 검정곡선 표를 「시료 표 바로 위 표」가 아니라 「성분 cps 머리글이 있는 표」로 찾음 (가스상 표준물질 줄이 모두 「기기 자료 확인」이던 것)
#   예전: 검정곡선 표 = 그 상(입자상·가스상) 시료 표 바로 위의 표. 그래서 검정곡선 하나를 두 상이 같이 쓰거나(검정곡선 → 입자상 표 → 가스상 표),
#         검정곡선끼리·시료 표끼리 모아 붙이면(검정곡선 2개 → 시료 표 2개) 가스상은 「바로 위 표」가 입자상 시료 표(농도 표)라 cps 열을 못 찾음
#   지금: ① 그 상 시료와 방법 파일(Method File)이 같은 cps 표 — 시료 표 위에서 가장 가까운 것, 위에 없으면 아래 것
#         ② 방법 파일 열이 없으면 시료 표 위에서 가장 가까운 cps 표   ③ 방법 파일이 같은 표가 없으면 위의 가장 가까운 cps 표를 잡되 「다른 측정」→ 알림
#   계산과정(As) Q41·Q42(머리글 줄)·V41·V42(같은 측정 확인)를 바꾸고 W(시료 표의 방법 파일 열)·X(시료의 방법 파일)를 더함. 여러 번 돌려도 같음
import re
from xmlbook import Book, formula, esc

NBSP = '\u00a0'
CALC = '계산과정(As)'
RAWQ = "'rawdata(As)'"
RAW = f"{RAWQ}!$A$1:$AZ$3000"
RAW2 = f"{RAWQ}!$A$2:$AZ$3001"      # 한 줄 아래 (머리글 다음 줄 = 그 표의 첫 자료 줄)
COLS = f"COLUMN({RAWQ}!$A$1:$AZ$1)"
AKEY = 'UPPER(SUBSTITUTE($Q$5," ",""))'
N2 = f'UPPER(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({RAW}&"",CHAR(10),""),CHAR(13),"")," ",""),"{NBSP}",""))'
CPS2 = f'(LEFT({N2},LEN({AKEY}))={AKEY})*ISNUMBER(SEARCH("CPS",{N2}))'      # 성분 cps 머리글 칸 (시트 전체)
ROWS2 = f'ROW({RAW})'
ROWS_KR = [(41, (37, 38), '$S$9:$S$14'), (42, (39, 40), '$S$15:$S$20')]      # (도우미 줄, 시료·FB 표 머리글 줄 칸, 그 상의 시료·FB 줄)
HEAD = {'W36': '시료 표의 방법 파일 열', 'X36': '시료의 방법 파일'}


def nh(hr):
    return f'UPPER(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(INDEX({RAW},{hr},0)&"",CHAR(10),""),CHAR(13),"")," ",""),"{NBSP}",""))'


def formulas(kr, dk, sr, agg='_xlfn.AGGREGATE'):
    dq = f'$Q${dk[0]}:$Q${dk[1]}'; d = f'MIN({dq})'; same = f'(INDEX({RAW2},0,$W${kr})&""=$X${kr})'
    near = f'{agg}(14,6,{ROWS2}/(({ROWS2}<{d})*{CPS2}),1)'
    above = f'{agg}(14,6,{ROWS2}/(({ROWS2}<{d})*{CPS2}*{same}),1)'
    other = f'{agg}(15,6,{ROWS2}/({CPS2}*{same}),1)'
    return {
        f'W{kr}': f'IF(COUNT({dq})=0,"",IFERROR({agg}(15,6,{COLS}/({nh(d)}="METHODFILE"),1),""))',
        f'X{kr}': f'IF(OR($W${kr}="",COUNT({sr})=0),"",INDEX({RAW},MIN({sr}),$W${kr})&"")',
        f'Q{kr}': f'IF(COUNT({dq})=0,"",IFERROR(IF($X${kr}="",{near},IFERROR({above},IFERROR({other},{near}))),""))',
        f'V{kr}': f'IF(OR($U${kr}="",$X${kr}=""),"",IF(INDEX({RAW},$Q${kr}+1,$U${kr})&""=$X${kr},"","다른 측정"))',
    }


def put(x, a, inner):   # 칸 a 를 새로 쓰거나 줄 끝에 더함 (그 줄의 마지막 칸보다 오른쪽일 때만)
    r = re.search(r'\d+$', a).group(0); cell = f'<c r="{a}"{inner}</c>'
    m = re.search(rf'<c r="{a}"[^>]*?(?:/>|>.*?</c>)', x, re.S)
    if m: return x[:m.start()] + cell + x[m.end():]
    m = re.search(rf'<row r="{r}"[^>]*>(.*?)</row>', x, re.S); assert m, a; return x[:m.end(1)] + cell + x[m.end(1):]


def fix(name, data, log=None):
    if '비소' not in name: return data
    b = Book(data); x = b.get(CALC); n = 0
    if re.search(r'<c r="W41"[^>]*><f>', x):
        q = re.search(r'<c r="Q42"[^>]*><f>([^<]*)</f>', x).group(1); assert 'CPS' in q, name; return data      # 이미 고친 양식
    for kr, dk, sr in ROWS_KR:
        old = re.search(rf'<c r="Q{kr}"[^>]*><f>([^<]*)</f>', x); assert old and 'SAMPLEID' in old.group(1) and 'CPS' not in old.group(1), (name, kr)
        for a, f in formulas(kr, dk, sr).items():
            if a[0] in 'WX': x = put(x, a, f'><f>{esc(f)}</f>')
            else: x = formula(x, a, lambda _old, f=f: f)
            n += 1
    for a, t in HEAD.items(): x = put(x, a, f' t="inlineStr"><is><t xml:space="preserve">{esc(t)}</t></is>')
    for a, t in (('P41', '입자상'), ('P42', '가스상')): x = put(x, a, f' t="inlineStr"><is><t xml:space="preserve">{t} 검정곡선 표: 성분 cps 열 (시료와 방법 파일이 같은 cps 표, 없으면 시료 표 위에서 가장 가까운 cps 표)</t></is>')
    b.put(CALC, x)
    if log is not None: log.append(f'{name}: 검정곡선 표를 cps 머리글·방법 파일로 찾음 ({n}칸)')
    return b.save()
