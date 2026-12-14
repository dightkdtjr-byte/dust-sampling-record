# IC (염화수소·플루오린화합물·브로민화합물) 기기 자료를 시료 이름·열 제목으로 찾는 시제품
#   (실행은 tools/labform/rawfind.py)
# rawdata 시트는 손대지 않는다. 계산과정 아래(인쇄 범위 밖) 16행부터 "기기 자료 위치(자동)" 칸을 두고,
# rawdata를 칸 위치로 읽던 수식을 INDEX(rawdata!$A$1:$AZ$3000, 찾은 행, 찾은 열)로 바꾼다.
import sys, re, json
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))   # tools/labform (tplkit)
import openpyxl
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from tplkit import Book
from raw_layout import is_raw_paste

RAW = 'rawdata'
CALC = '계산과정'
REC = '시험기록부'
RNG = f"{RAW}!$A$1:$AZ$3000"
NCOL = 52
CHECK = '기기 자료 확인'
STYLE = '13'          # 계산과정 기본 칸 서식 (맑은 고딕 11, 일반)
REF = re.compile(rf"(?<![A-Za-z_가-힣]){RAW}!\$?([A-Z]{{1,3}})\$?(\d+)")


# ── 원래 배치에서 역할·열 열쇠를 자동으로 끌어낸다 (일반 규칙) ──
def nrm_name(s):
    s = str(s if s is not None else '').replace(' ', ' ').replace('　', ' ').strip().upper()
    s = re.sub(r'\s+', ' ', s).replace('-', '_').replace(' ', '_')
    while '__' in s:
        s = s.replace('__', '_')
    return '_' + s.replace('STD_', 'STD') + '_'


def htok(s):
    s = str(s if s is not None else '')
    for a in (' ', '\n', '(', '[', '　'):
        s = s.replace(a, ' ')
    s = s.strip().upper()
    return s.split(' ')[0] if s else ''


def derive(path):
    wb = openpyxl.load_workbook(path)
    raw = wb[RAW]
    assert is_raw_paste(raw)
    grid = {(c.row, c.column): c.value for row in raw.iter_rows() for c in row if c.value is not None}
    hdr = [(r, c) for (r, c), v in grid.items() if isinstance(v, str) and v.strip().upper() == 'NAME']
    assert len(hdr) == 1, hdr
    hrow, ncol = hdr[0]
    data_rows = sorted({r for (r, c) in grid if r > hrow and c == ncol})
    first = data_rows[0]
    refs = []
    for ws in wb.worksheets:
        if ws.title == RAW:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    for m in REF.finditer(c.value):
                        refs.append((ws.title, c.coordinate, CI(m.group(1)), int(m.group(2))))
    cols, rows = {}, {}
    for _, _, rc, rr in refs:
        if rc == ncol:
            cols[rc] = ('NAME', None)
        else:
            sub = [grid.get((r, rc)) for r in range(hrow + 1, first)]
            cols[rc] = (htok(grid.get((hrow, rc))), str(sub[-1]).strip())      # (열 제목 첫 낱말, 성분 줄)
        name = str(grid.get((rr, ncol), ''))
        n = nrm_name(name)
        m = re.search(r'_STD(\d+)_', n)
        toks = name.strip().split('-')
        tail = '-'.join(toks[next((i for i, t in enumerate(toks) if t.startswith('#')), len(toks) - 3) + 1:])
        if m:
            rows[rr] = ('표준', int(m.group(1)), f'STD{m.group(1)}')
        elif '_FB_' in n:
            rows[rr] = ('현장바탕', int(toks[-1]), tail)
        else:
            rows[rr] = ('시료', int(toks[-1]), tail)
    return dict(hrow=hrow, ncol=ncol, first=first, refs=refs, cols=cols, rows=rows)


# ── 수식 조각 ──
def NRM(x):
    return ('"_"&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER(TRIM(SUBSTITUTE(SUBSTITUTE('
            f'{x}&"","\u00a0"," "),"　"," "))),"-","_")," ","_"),"__","_"),"__","_"),"STD_","STD")&"_"')


def HN(x):
    return f'UPPER(TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"","\u00a0"," "),CHAR(10)," "),"("," "),"["," "),"　"," ")))'


def TOK(x):
    return f'LEFT({HN(x)},FIND(" ",{HN(x)}&" ")-1)'


NAMES = f'INDEX({RNG},0,$D$19)'
ROWS = f'ROW({RAW}!$A$1:$A$3000)'
COLS = f'COLUMN({RAW}!$A$1:$AZ$1)'


def row_cond(kind, keycell):
    N, K = NRM(NAMES), keycell          # keycell = 맞춘 찾는 값 (I열)
    if kind == '표준':
        return f'ISNUMBER(SEARCH({K},{N}))'
    c = f'(RIGHT({N},LEN({K}))={K})'
    if kind == '시료':
        c += f'*ISERROR(SEARCH("_FB_",{N}))'
    return c


def col_cond(keycell):
    hdr = f'INDEX({RNG},$C$19,0)'
    blk = f'INDEX({RNG},$C$19,1):INDEX({RNG},$C$19+9,{NCOL})'
    return f'({TOK(hdr)}=UPPER(TRIM({keycell})))*(UPPER(TRIM(SUBSTITUTE(SUBSTITUTE({blk}&"","\u00a0"," "),"\u3000"," ")))=UPPER(TRIM($B$20)))'


def status(r):
    return f'=IF(ISNUMBER($F{r}),"직접 지정",IF($E{r}=1,"정상",IF($E{r}=0,"없음","여러 개")))'


# ── 파일별 (결과 칸 목록만 파일마다 다름) ──
FILES = {
    '염화수소': dict(ion='Cl', results=dict(
        fb=[(CALC, 'C8'), (CALC, 'F3')],
        smp=[(CALC, 'C11'), (CALC, 'E3'), (REC, 'F21')],
        res=[(CALC, 'O3'), (REC, 'J21'), (REC, 'D17'), (REC, 'L18')],
        p3=True)),
    '플루오린화합물': dict(ion='F', results=dict(
        fb=[(CALC, 'C8'), (CALC, 'F3')],
        smp=[(CALC, 'C11'), (CALC, 'E3'), (REC, 'F21')],
        res=[(CALC, 'O3'), (REC, 'J21'), (REC, 'D17'), (REC, 'M19')],
        p3=True)),
    '브로민화합물': dict(ion='Br', results=dict(
        fb=[(CALC, 'C8'), (CALC, 'F3')],
        smp=[(CALC, 'C11'), (CALC, 'E3'), (REC, 'F21')],
        res=[(CALC, 'O3'), (REC, 'J21'), (REC, 'D17')],   # v2.5.1: 산소 보정 P3를 플루오린과 같게 넣음 (form_fixes._bromine_o2)
        p3=True)),
}


def build(src, dst):
    key = next(k for k in FILES if k in src)
    cfg = FILES[key]
    d = derive(src)
    b = Book(src)
    wb = b.wb
    ion = sorted({v[1] for v in d['cols'].values() if v[1]})
    assert ion == [cfg['ion']], (ion, cfg['ion'])

    # 역할 표 (원래 배치에서 끌어낸 순서: 현장바탕 1..3, 시료 1..3, 표준 1..n)
    roles = sorted(d['rows'].items(), key=lambda t: ({'현장바탕': 0, '시료': 1, '표준': 2}[t[1][0]], t[1][1]))
    role_row = {}                      # 원래 raw 행 → 도움 칸 행
    r = 23
    for rr, (kind, idx, k) in roles:
        role_row[rr] = (r, kind, idx, k); r += 1
    last_role = r - 1
    colkey_row = {}
    for rc, (tok, comp) in d['cols'].items():
        colkey_row[rc] = 19 if tok == 'NAME' else {'AMOUNT': 21, 'AREA': 22}[tok]

    S = lambda ref, v: b.setv(CALC, ref, v, style=STYLE)
    F = lambda ref, f: b.setf(CALC, ref, f, style=STYLE)
    # 머리
    S('A16', '기기 자료 위치(자동)')
    S('A17', "rawdata에서 시료 이름과 열 제목으로 찾은 위치 (인쇄되지 않음). 상태가 '정상'이 아니면 결과 칸에 '기기 자료 확인'이 나옵니다. "
             "같은 이름이 여러 줄이면 '직접 지정'에 rawdata 행(열) 번호를 넣으세요.")
    for c, t in zip('ABCDEFGHI', ['항목', '찾는 값', '행', '열', '찾은 개수', '직접 지정', '상태', '찾은 이름·열 제목', '비교용 찾는 값']):
        S(f'{c}18', t)
    # 19: 이름 열 (Name)
    S('A19', '이름 열'); S('B19', 'Name')
    eq_name = f'(UPPER(TRIM(SUBSTITUTE(SUBSTITUTE({RNG}&"","\u00a0"," "),"\u3000"," ")))=UPPER(TRIM($B$19)))'
    F('E19', f'SUMPRODUCT({eq_name}*1)')
    F('C19', f'IF($E$19=1,_xlfn.AGGREGATE(15,6,ROW({RNG})/{eq_name},1),"")')
    F('D19', f'IF(ISNUMBER($C$19),_xlfn.AGGREGATE(15,6,{COLS}/(UPPER(TRIM(SUBSTITUTE(SUBSTITUTE(INDEX({RNG},$C$19,0)&"","\u00a0"," "),"\u3000"," ")))=UPPER(TRIM($B$19))),1),"")')
    F('G19', '=IF($E$19=1,"정상",IF($E$19=0,"없음","여러 개"))'[1:])
    F('H19', f'IF(ISNUMBER($D$19),TRIM(INDEX({RNG},$C$19,$D$19)&""),"")')
    # 20: 성분
    S('A20', '성분(이온)'); S('B20', cfg['ion'])
    S('H20', '열 제목 줄 아래 성분 줄에서 찾음')
    # 21/22: 농도·면적 열
    for rr, lab, tok in [(21, '농도 열', 'Amount'), (22, '면적 열', 'Area')]:
        S(f'A{rr}', lab); S(f'B{rr}', tok)
        cc = col_cond(f'$B{rr}')
        F(f'E{rr}', f'IF(ISNUMBER($C$19),SUMPRODUCT({cc}),0)')
        F(f'D{rr}', f'IF(ISNUMBER($F{rr}),$F{rr},IF($E{rr}=1,_xlfn.AGGREGATE(15,6,{COLS}/({cc}),1),""))')
        S(f'F{rr}', None)
        F(f'G{rr}', status(rr)[1:])
        F(f'H{rr}', f'IF(AND(ISNUMBER($C$19),ISNUMBER($D{rr})),TRIM(INDEX({RNG},$C$19,$D{rr})&"")&" / "&$B$20,"")')
    # 농도 열 단위 (열 제목 아래 3줄 안에서 '/'가 있거나 PP로 시작하는 칸): ug/mL·mg/L·ppm(모두 같은 값)만 받음, 다르면 결과에 '기기 자료 확인'
    S('J18', '농도 단위'); S('K18', '단위 상태')
    ucell = lambda k: f'TRIM(INDEX({RNG},$C$19+{k},$D$21)&"")'
    isu = lambda x: f'OR(ISNUMBER(FIND("/",{x})),LEFT(UPPER({x}),2)="PP")'
    F('J21', 'IF(COUNT($C$19,$D$21)<2,"",' + ''.join(f'IF({isu(ucell(k))},{ucell(k)},' for k in (1, 2, 3)) + '""))))')
    # µ·μ·Μ·㎍(U+338D)→u, ㎎→mg, ㎖→ml, 괄호·띄어쓰기(줄바꿈 없는 것 포함) 지움
    un = '$J$21'
    for a, b_ in (('\u00b5', 'u'), ('\u03bc', 'u'), ('\u039c', 'u'), ('\u338d', 'ug'), ('\u338e', 'mg'), ('\u3396', 'ml'),
                  ('[', ''), (']', ''), ('(', ''), (')', ''), ('\u00a0', ''), (' ', '')):
        un = f'SUBSTITUTE({un},"{a}","{b_}")'
    UN = f'UPPER({un})'
    F('K21', f'IF(OR($J$21="",ISNUMBER(MATCH({UN},{{"UG/ML","MG/L","PPM"}},0))),"정상","{CHECK}: 농도 단위 확인 (ug/mL·mg/L·ppm만)")')
    # 23..: 역할
    lab = {'현장바탕': '현장바탕', '시료': '시료', '표준': '표준'}
    for rr, (hr, kind, idx, k) in role_row.items():
        S(f'A{hr}', f'{lab[kind]} {idx}'); S(f'B{hr}', k)
        F(f'I{hr}', NRM(f'$B{hr}'))
        cond = row_cond(kind, f'$I{hr}')
        F(f'E{hr}', f'IF(ISNUMBER($D$19),SUMPRODUCT(({cond})*1),0)')
        F(f'C{hr}', f'IF(ISNUMBER($F{hr}),$F{hr},IF($E{hr}=1,_xlfn.AGGREGATE(15,6,{ROWS}/({cond}),1),""))')
        S(f'F{hr}', None)
        F(f'G{hr}', status(hr)[1:])
        F(f'H{hr}', f'IF(AND(ISNUMBER($C{hr}),ISNUMBER($D$19)),IFERROR(INDEX({RNG},$C{hr},$D$19)&"",""),"")')
    fb = [h for h, kd, _, _ in role_row.values() if kd == '현장바탕']
    sm = [h for h, kd, _, _ in role_row.values() if kd == '시료']
    fr = last_role + 1
    def grp(rows_):
        a, z = min(rows_), max(rows_)
        return (f'IF(AND(ISNUMBER($D$19),ISNUMBER($D$21),COUNTIF($G${a}:$G${z},"여러 개")=0,COUNT($C${a}:$C${z})>0),0,1)')
    S(f'A{fr}', '현장바탕 확인'); F(f'C{fr}', grp(fb)); S(f'D{fr}', '0 = 정상, 1 = 기기 자료 확인')
    S(f'A{fr+1}', '시료 확인'); F(f'C{fr+1}', grp(sm))
    S(f'A{fr+2}', '결과 확인'); F(f'C{fr+2}', f'IF(OR($C${fr}<>0,$C${fr+1}<>0,$K$21<>"정상"),1,0)')
    S(f'A{fr+3}', 'rawdata 표준 줄 수'); F(f'C{fr+3}', f'IF(ISNUMBER($D$19),SUMPRODUCT(ISNUMBER(SEARCH("_STD",{NRM(NAMES)}))*1),0)')
    S(f'D{fr+3}', f'기록부 표 {sum(1 for v in role_row.values() if v[1] == "표준")}줄')
    FLAG_FB, FLAG_SM, FLAG_RES = f'$C${fr}', f'$C${fr+1}', f'$C${fr+2}'

    # ── rawdata 위치 읽기 → INDEX(찾은 행, 찾은 열) ──
    changed = []
    for sheet in (CALC, REC):
        ws = wb[sheet]
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith('=') and REF.search(v)):
                    continue
                pre = '' if sheet == CALC else f'{CALC}!'
                hits = {(CI(m.group(1)), int(m.group(2))) for m in REF.finditer(v)}
                assert len(hits) == 1, (sheet, c.coordinate, hits)
                rc, rr = hits.pop()
                hr, kind, _, _ = role_row[rr]
                rcell, ccell = f'{pre}$C${hr}', f'{pre}$D${colkey_row[rc]}'
                body = REF.sub(f'INDEX({RNG},{rcell},{ccell})', v[1:])
                if rc != d['ncol'] and REF.fullmatch(v[1:]):      # 값을 그대로 보여 주는 칸: 숫자 모양 글자도 숫자로 (표 서식대로)
                    body = f'IFERROR(VALUE(TRIM({body})),{body})'
                miss = '""' if kind != '표준' else f'"{CHECK}"'
                new = f'IF(COUNT({rcell},{ccell})<2,{miss},{body})'
                b.setf(sheet, c.coordinate, new)
                changed.append((sheet, c.coordinate, v, '=' + new))
    # ── 결과 칸: 역할 무리가 통째로 없거나 겹치면 글로 ──
    res = cfg['results']
    for flag, cells in ((FLAG_FB, res['fb']), (FLAG_SM, res['smp']), (FLAG_RES, res['res'])):
        for sheet, ref in cells:
            v = wb[sheet][ref].value
            pre = '' if sheet == CALC else f'{CALC}!'
            new = f'IF({pre}{flag}<>0,"{CHECK}",{v[1:]})'
            b.setf(sheet, ref, new)
            changed.append((sheet, ref, v, '=' + new))
    if res['p3']:
        v = wb[CALC]['P3'].value
        head = 'IF(OR(L3="",L3="-",L3="X"),"",'
        assert v[1:].startswith(head), v
        new = head + f'IF({FLAG_RES}<>0,"{CHECK}",' + v[1 + len(head):] + ')'
        b.setf(CALC, 'P3', new)
        changed.append((CALC, 'P3', v, '=' + new))
    # 브로민: 시험기록부 시료명이 rawdata를 바로 읽음 → 위에서 INDEX로 바뀜
    s = b.sx(CALC)
    s = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:P{max(fr+3, 41)}"/>', s)
    b.setsx(CALC, s)
    b.finish(dst)
    return dict(file=key, derive={k: v for k, v in d.items() if k != 'refs'}, nrefs=len(d['refs']),
                role_row={str(k): v for k, v in role_row.items()}, colkey_row={str(k): v for k, v in colkey_row.items()},
                flags=dict(fb=FLAG_FB, smp=FLAG_SM, res=FLAG_RES), changed=changed)


if __name__ == '__main__':
    info = build(sys.argv[1], sys.argv[2])
    if len(sys.argv) > 3:
        json.dump(info, open(sys.argv[3], 'w'), ensure_ascii=False, indent=1, default=str)
    print(info['file'], 'raw refs', info['nrefs'], 'rows', info['role_row'], 'cols', info['colkey_row'])
