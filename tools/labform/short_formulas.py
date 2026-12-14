# 결과 칸(기록부의 측정결과) 긴 수식 줄이기: 수식 안에서 되풀이되는 덩어리를 인쇄 범위 밖 「중간 계산」 칸으로 옮기고
# 결과 칸은 그 칸을 부른다. 덩어리 글자를 그대로 옮기므로 계산은 같다 (옮긴 칸이 같은 시트, 같은 칸들을 읽음).
#   옮기지 않는 것 (옮기면 값이 달라질 수 있어서):
#   - 칸 자체를 돌려줄 수 있는 식 (J22 같은 칸, IF(…,J22,…)·IFERROR(…,J22)·INDEX 등): 빈칸을 칸에 담으면 0이 되어 &"" 결과가 달라짐
#   - 범위(K21:L32)를 COUNT·MAX 같은 함수 밖에서 쓰는 식, 배열로 계산하는 함수(SUMPRODUCT 등) 안의 식, ROW()·COLUMN()
#   중간 칸 오류 막기: 결과 수식 맨 앞의 「비었으면 빈칸」·「실측산소 입력」 같은 먼저 거르는 조건이 참이면 중간 칸도 빈칸
#   (그 조건이 참이면 결과 칸은 중간 칸을 읽지 않으므로 결과는 같다)
#   python3 -I tools/labform/short_formulas.py <기록부 폴더> <master.json>
import sys, os, re, glob, json, html, warnings
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from tplkit import Book

MIN_LEN = 30
REF_FUNCS = {'IF', 'IFERROR', 'IFNA', 'IFS', 'CHOOSE', 'INDEX', 'OFFSET', 'INDIRECT', 'SWITCH', 'XLOOKUP', 'LET'}
RANGE_OK = {'COUNT', 'COUNTA', 'COUNTIF', 'COUNTIFS', 'COUNTBLANK', 'MAX', 'MIN', 'SUM', 'SUMIF', 'SUMIFS', 'AVERAGE',
            'AVERAGEIF', 'AVERAGEIFS', 'MATCH', 'VLOOKUP', 'HLOOKUP', 'LOOKUP', 'LARGE', 'SMALL', 'STDEV', 'STDEV.S', 'MAXA', 'MINA'}
ARRAY_FUNCS = {'SUMPRODUCT', 'AGGREGATE', '_XLFN.AGGREGATE', 'MMULT', 'TRANSPOSE', 'FREQUENCY', 'INDEX', 'LOOKUP'}
CELL = r"(?:'[^']+'|[A-Za-z0-9_가-힣.]+)?!?\$?[A-Z]{1,3}\$?\d+"
RANGE = re.compile(r"(?:(?:'[^']+'|[A-Za-z0-9_가-힣.]+)!)?\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+")
BARE_REF = re.compile(rf"^\(*\s*{CELL}\s*\)*$")


# ── 수식 읽기 (글자 "…" 안은 건너뜀) ──
def strings_mask(f):
    m = [False] * len(f); i = 0
    while i < len(f):
        if f[i] == '"':
            j = i + 1
            while j < len(f):
                if f[j] == '"' and j + 1 < len(f) and f[j + 1] == '"':
                    j += 2; continue
                if f[j] == '"':
                    break
                j += 1
            for k in range(i, min(j + 1, len(f))):
                m[k] = True
            i = j + 1
        else:
            i += 1
    return m


def calls(f):
    """함수 호출 [(시작, 끝(포함 안 함), 이름)]"""
    mask = strings_mask(f); out = []
    for m in re.finditer(r'(?<![A-Za-z0-9_.$!\'])([A-Z][A-Z0-9_.]*)\(', f):
        if mask[m.start()]:
            continue
        depth, j = 0, m.end() - 1
        while j < len(f):
            if not mask[j]:
                if f[j] == '(':
                    depth += 1
                elif f[j] == ')':
                    depth -= 1
                    if depth == 0:
                        break
            j += 1
        out.append((m.start(), j + 1, m.group(1).upper()))
    return out


def args(call):
    """'NAME(a,b,c)' → ['a','b','c'] (맨 위 쉼표로 나눔)"""
    s = call[call.index('(') + 1:-1]; mask = strings_mask(s); out, depth, last = [], 0, 0
    for i, ch in enumerate(s):
        if mask[i]:
            continue
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        elif ch == ',' and depth == 0:
            out.append(s[last:i]); last = i + 1
    out.append(s[last:])
    return out


def strip_paren(e):
    e = e.strip()
    while e.startswith('(') and e.endswith(')'):
        mask = strings_mask(e); depth = 0; ok = True
        for i, ch in enumerate(e):
            if mask[i]:
                continue
            depth += ch == '('; depth -= ch == ')'
            if depth == 0 and i < len(e) - 1:
                ok = False; break
        if not ok:
            break
        e = e[1:-1].strip()
    return e


def whole_call(e):
    cs = calls(e)
    return next((c for c in cs if c[0] == 0 and c[1] == len(e)), None)


def returns_ref(e):
    """칸(참조)을 그대로 돌려줄 수 있으면 True"""
    e = strip_paren(e)
    if BARE_REF.match(e) or RANGE.fullmatch(e):
        return True
    c = whole_call(e)
    if not c:
        return False            # 맨 위에 연산자(&, + …)나 글자·숫자 → 값
    n = c[2]
    if n in ('IF',):
        a = args(e); return any(returns_ref(x) for x in a[1:3])
    if n in ('IFERROR', 'IFNA'):
        a = args(e); return any(returns_ref(x) for x in a[:2])
    return n in REF_FUNCS


def safe(e, ctx_names):
    """중간 칸으로 옮겨도 값이 같은 식인가. ctx_names: 이 식을 감싸는 함수들"""
    if len(e) < MIN_LEN or returns_ref(e):
        return False
    if any(n in ARRAY_FUNCS for n in ctx_names):
        return False
    if re.search(r'(?<![A-Z0-9_.])(ROW|COLUMN|OFFSET|CELL|NOW|TODAY|RAND)\(\s*\)?', e):
        return False
    # 범위는 COUNT·MAX 같은 함수에 바로 넣은 것만
    mask = strings_mask(e)
    for m in RANGE.finditer(e):
        if mask[m.start()]:
            continue
        enc = [c for c in calls(e) if c[0] < m.start() < c[1]]
        if not enc:
            return False
        inner = min(enc, key=lambda c: c[1] - c[0])
        if inner[2] not in RANGE_OK:
            return False
    return True


def candidates(f):
    """덩어리 → (옮겨도 되는 것들, 옮기면 안 되는 자리에 있는 것들)"""
    cs = calls(f); ok, bad = set(), set()
    for (a, b, n) in cs:
        ctx = [c[2] for c in cs if c[0] < a and b <= c[1] and c != (a, b, n)]
        e = f[a:b]
        (ok if safe(e, ctx) else bad).add(e)
    return ok, bad


def count(f, e):
    n, i, mask = 0, 0, None
    while True:
        j = f.find(e, i)
        if j < 0:
            return n
        if j == 0 or not re.match(r"[A-Za-z0-9_.$!']", f[j - 1]):
            n += 1; i = j + len(e)
        else:
            i = j + 1


def replace(f, e, r):
    out, i = [], 0
    while True:
        j = f.find(e, i)
        if j < 0:
            out.append(f[i:]); return ''.join(out)
        if j == 0 or not re.match(r"[A-Za-z0-9_.$!']", f[j - 1]):
            out.append(f[i:j]); out.append(r); i = j + len(e)
        else:
            out.append(f[i:j + 1]); i = j + 1


def guards(f):
    """결과 수식 맨 앞에서 먼저 거르는 조건들과 그 뒤 본문: IFERROR(IF(c1,v1,IF(c2,v2,본문)),"")"""
    g = []
    body = strip_paren(f)
    c = whole_call(body)
    if c and c[2] == 'IFERROR':
        a = args(body)
        if len(a) == 2:
            body = strip_paren(a[0])
    while True:
        c = whole_call(body)
        if not c or c[2] != 'IF':
            break
        a = args(body)
        if len(a) != 3:
            break
        v = a[1].strip()
        if not (re.fullmatch(r'"(?:[^"]|"")*"', v) or BARE_REF.match(v)):
            break
        if '⟦' in a[0]:
            break
        g.append(a[0].strip()); body = strip_paren(a[2])
    return g, body


# ── 이름표 ──
def label(e, judge_col, final_col):
    s = e.replace(' ', '')
    if '"불검출"' in s:
        return '판정 (불검출이면 불검출, 아니면 표시 글자)'
    src = sorted(set(re.findall(r'IFERROR\(VALUE\(LEFT\(([^&(),]+)&""', s)))
    at = f' {",".join(src)}' if len(src) == 1 else (' (산소 보정 고른 값)' if len(src) > 1 else '')
    if s.startswith('ROUND(TRUNC(ROUND(') or s.startswith('ROUND($'):
        if re.search(rf"\${judge_col}\$\d+\)$", s):
            return f'판정값{at} (검출한계와 비교하는 자리로 맺음)'
        if re.search(rf"\${final_col}\$\d+\)$", s):
            return f'표시값{at} (최종 자리로 맺음)'
        return f'맺은 값{at}'
    if s.startswith('TRUNC(ROUND('):
        return f'측정값{at} (계산 자리 아래 버림)'
    if s.startswith('TEXT('):
        return f'표시 글자{at} (최종 자리 수만큼)'
    if s.startswith('IF(ISNUMBER(FIND("("') or (s.startswith('MID(') and 'FIND("("' in s):
        r = re.search(r'FIND\("\(",([^&(),]+)&""', s)
        return f'표준산소 괄호{" " + r.group(1) if r else ""} (예: (12))'
    if 'VALUE(TRIM(LEFT(' in s:
        return '허가배출기준 숫자 (괄호 앞)'
    if s.startswith('TRIM(SUBSTITUTE('):
        return '허가배출기준 글자 (줄바꿈 뺌)'
    if re.fullmatch(r'IF\([^()]*=0,"0","0\."&REPT\("0",[^()]*\)\)', s):
        return '표시 자리 서식 (0.000 꼴)'
    if re.match(r'IF\(COUNTIF\(', s) or re.match(r'IF\(COUNT\(', s):
        return '쓸 값 (측정값 중 고름)'
    return '중간 계산'


def shrink(f):
    """결과 수식 하나를 줄인다. 돌려줌: (새 결과 수식, [중간 식]). 식 안의 ⟦n⟧ = n번째 중간 칸"""
    main, helpers = f, []
    while True:
        texts = [main] + helpers
        ok, bad = set(), set()
        for t in texts:
            o, b_ = candidates(t); ok |= o; bad |= b_
        # 가장 긴 것 먼저, 길이가 같으면 글자 순(집합 순서는 python3 -I 에서 회차마다 바뀜 →
        # ROUND(x,'기준'!$F$n) 과 ROUND(x,'기준'!$K$n) 의 줄 순서가 섞였음). F(최종)가 K(판정)보다 먼저
        rep = [e for e in ok - bad if sum(count(t, e) for t in texts) >= 2]
        best = min(rep, key=lambda e: (-len(e), e)) if rep else None
        if not best and len(main) > 160:
            # 한 번만 나오는 덩어리도 결과 칸에 길게 남으면 옮김 (가장 긴 것부터)
            o, b_ = candidates(main)
            big = [e for e in o - bad if len(e) >= 60 and whole_call(e) and whole_call(e)[2] in ('ROUND', 'TRUNC', 'TEXT', 'VALUE')]
            best = min(big, key=lambda e: (-len(e), e)) if big else None
        if not best:
            return main, helpers
        tag = f'⟦{len(helpers)}⟧'
        main = replace(main, best, tag)
        helpers = [replace(h, best, tag) for h in helpers] + [best]


def free_block(ws, rows_needed, start_row, min_col):
    M = list(ws.merged_cells.ranges)
    def free(c):
        return all(ws.cell(r, c).value is None for r in range(start_row, start_row + rows_needed)) and not any(
            m.min_col <= c <= m.max_col and m.min_row < start_row + rows_needed and m.max_row >= start_row for m in M)
    c = min_col
    while not (free(c) and free(c + 1)):
        c += 1
    return c


def print_last_col(ws):
    pa = ws.print_area
    if not pa:
        return ws.max_column
    if isinstance(pa, (list, tuple)):
        pa = pa[0]
    m = re.findall(r'\$?([A-Z]{1,3})\$?\d+', str(pa))
    return max(CI(x) for x in m) if m else ws.max_column


AGG = re.compile(r'IF\(COUNTIF\((?P<K>\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+),"(?P<msg>[^"]+)"\)>0,"(?P=msg)",IF\(COUNT\((?P=K)\)=0,IF\(COUNT\((?P<J>\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\)=0,"",MAX\((?P=J)\)\),MAX\((?P=K)\)\)\)')


def one_cell_result(b, ws, sh, ref, f, path, report):
    """여러 시료 중 큰 값을 결과로 쓰는 칸(암모니아 「시험기록부 (전체)」): 다른 기록부처럼 결과가 칸 두 개
    (보정 전 큰 값 · 보정 후 큰 값)만 읽게 → IF(보정후="",보정전,보정후). 값은 같다:
    보정 후 칸 = 실측산소 알림 또는 보정값 큰 값(없으면 빈칸), 보정 전 칸 = 측정값 큰 값(없으면 빈칸)"""
    m = AGG.search(f)
    if not m:
        return f
    K, J, msg = m.group('K'), m.group('J'), m.group('msg')
    row0 = int(re.sub(r'\D', '', ref))
    min_col = max(print_last_col(ws), ws.max_column, paste_end(path, sh)) + 2
    c0 = free_block(ws, 3, row0, min_col)
    L, V = CL(c0), CL(c0 + 1)
    q, r = f'${V}${row0 + 1}', f'${V}${row0 + 2}'
    b.setv(sh, f'{L}{row0}', f'{ref} 결과가 읽는 값 (인쇄 안 됨)')
    b.setv(sh, f'{V}{row0}', '여러 시료 중 큰 값')
    b.setv(sh, f'{L}{row0 + 1}', '보정 전 측정값 중 큰 값 (없으면 빈칸)')
    b.setf(sh, f'{V}{row0 + 1}', f'IF(COUNT({J})=0,"",MAX({J}))')
    b.setv(sh, f'{L}{row0 + 2}', f'표준산소 보정값 중 큰 값 (실측산소가 비면 「{msg}」, 보정값이 없으면 빈칸)')
    b.setf(sh, f'{V}{row0 + 2}', f'IF(COUNTIF({K},"{msg}")>0,"{msg}",IF(COUNT({K})=0,"",MAX({K})))')
    for rr in range(row0, row0 + 3):
        ws.cell(rr, c0).value = ws.cell(rr, c0 + 1).value = 'x'      # 자리 차지 (아래 중간 칸과 겹치지 않게)
    new = AGG.sub(lambda _m: f'IF({r}="",{q},{r})', f)
    b.setf(sh, ref, new)
    report.append(f'{sh}!{ref} 여러 시료 중 큰 값을 칸 두 개로 ({L}{row0}:{V}{row0 + 2}) → 결과는 IF(보정후="",보정전,보정후)')
    return new


def build(path, rows):
    warnings.simplefilter('ignore')
    wb = openpyxl.load_workbook(path, keep_vba=path.endswith('m'))
    b = Book(path)
    sheets = {}
    for r in rows:
        for ref in [x.strip() for x in str(r['result']).split(',')]:
            sheets.setdefault(r['sheet'], []).append((ref, r))
    judge_col, final_col = CI_COL('judge'), CI_COL('final')
    report = []
    for sh, cells in sheets.items():
        if sh not in b.sheets:
            continue
        b.unshare(sh)
        ws = wb[sh]
        plan = []
        for ref, r in cells:
            x = b.sx(sh)
            m = re.search(rf'<c r="{ref}"[^>]*>\s*<f>(.*?)</f>', x, re.S)
            if not m:
                continue
            f = html.unescape(m.group(1))
            f = one_cell_result(b, ws, sh, ref, f, path, report)
            new, helpers = shrink(f)
            if not helpers:
                continue
            plan.append((ref, f, new, helpers))
        if not plan:
            continue
        # 자리: 인쇄 범위 오른쪽, 결과 칸 줄부터 아래로 (이름표 열 + 식 열)
        # 이미 쓴 칸과 기기 자료 붙이는 칸(빈 양식에선 비어 있음: CS2·이황화메틸·VOCs는 기록부 시트 K~S열) 오른쪽
        min_col = max(print_last_col(ws), ws.max_column, paste_end(path, sh)) + 2
        used = set()
        for ref, f, new, helpers in plan:
            row0 = int(re.sub(r'\D', '', ref))
            g, body = guards(new)
            # 거르는 조건에 쓰인 중간 칸(과 그 칸이 쓰는 칸)은 거르지 않음
            in_guard = set()
            todo = [int(k) for gg in g for k in re.findall(r'⟦(\d+)⟧', gg)]
            while todo:
                k = todo.pop()
                if k not in in_guard:
                    in_guard.add(k); todo += [int(j) for j in re.findall(r'⟦(\d+)⟧', helpers[k])]
            guarded = [i for i in range(len(helpers)) if i not in in_guard]
            has_g = bool(g and guarded)
            n = len(helpers) + (1 if has_g else 0)
            need = n + 1
            c0 = free_block(ws, need, row0, min_col)
            while any((c0, rr) in used or (c0 + 1, rr) in used for rr in range(row0, row0 + need)):
                c0 = free_block(ws, need, row0, c0 + 2)
            for rr in range(row0, row0 + need):
                used.add((c0, rr)); used.add((c0 + 1, rr))
            L, V = CL(c0), CL(c0 + 1)
            off = 1 if has_g else 0          # 맨 위 칸 = 건너뜀 조건
            addr = [f'${V}${row0 + 1 + off + i}' for i in range(len(helpers))]
            sub = lambda t: re.sub(r'⟦(\d+)⟧', lambda mm: addr[int(mm.group(1))], t)
            b.setv(sh, f'{L}{row0}', f'{ref} 결과 칸 중간 계산 (인쇄 안 됨)')
            b.setv(sh, f'{V}{row0}', '결과 칸이 아래 칸들을 씀')
            if has_g:
                gref = f'${V}${row0 + 1}'
                b.setv(sh, f'{L}{row0 + 1}', '건너뜀 (측정값이 비었거나 알림이면 TRUE → 아래 칸 비움)')
                b.setf(sh, f'{V}{row0 + 1}', 'OR(' + ','.join(sub(x) for x in g) + ')' if len(g) > 1 else sub(g[0]))
            for i, h in enumerate(helpers):
                expr = sub(h)
                if has_g and i not in in_guard:
                    expr = f'IF({gref},"",{expr})'
                b.setv(sh, f'{L}{row0 + 1 + off + i}', f'{CIRCLED[i] if i < len(CIRCLED) else i + 1} {label(h_full(h, helpers), judge_col, final_col)}')
                b.setf(sh, f'{V}{row0 + 1 + off + i}', expr)
            b.setf(sh, ref, sub(new))
            hide_errors(b, sh, f'{V}{row0 + 1}:{V}{row0 + n}')
            report.append(f'{sh}!{ref} {len(f)}자 → {len(sub(new))}자 (중간 칸 {n}개, {L}{row0}:{V}{row0 + n})')
    b.finish(path)
    return report


def hide_errors(b, sheet, rng):
    """중간 칸이 오류면 글자를 흰색으로 (값은 그대로: 결과 칸이 그 값을 쓰지 않는 경우라 화면에서만 감춤)"""
    st = b.text('xl/styles.xml')
    dxf = '<dxf><font><color rgb="FFFFFFFF"/></font></dxf>'
    m = re.search(r'<dxfs count="(\d+)">(.*?)</dxfs>', st, re.S)
    if m:
        idx = int(m.group(1)); st = st.replace(m.group(0), f'<dxfs count="{idx + 1}">{m.group(2)}{dxf}</dxfs>', 1)
    else:
        idx = 0
        st = re.sub(r'<dxfs count="0"\s*/>', '', st)
        st = st.replace('</cellStyles>', f'</cellStyles><dxfs count="1">{dxf}</dxfs>', 1)
    b.put('xl/styles.xml', st)
    x = b.sx(sheet)
    pr = max([int(p_) for p_ in re.findall(r'priority="(\d+)"', x)] + [0]) + 1
    cf = f'<conditionalFormatting sqref="{rng}"><cfRule type="expression" dxfId="{idx}" priority="{pr}"><formula>ISERROR({rng.split(":")[0]})</formula></cfRule></conditionalFormatting>'
    for tag in ('<dataValidations', '<hyperlinks', '<printOptions', '<pageMargins', '<pageSetup', '<headerFooter', '<drawing', '<legacyDrawing', '<tableParts', '<extLst', '</worksheet>'):
        i = x.find(tag)
        if i >= 0:
            x = x[:i] + cf + x[i:]
            break
    b.setsx(sheet, x)


PASTE = {'CS2': 'S', '이황화메틸': 'Q', 'VOCs': 'S'}   # 기록부 시트 안 기기 자료 붙이는 칸 끝 열 (rawfind.py와 같음)


def paste_end(path, sheet):
    k = next((k for k in PASTE if k in os.path.basename(path)), None)
    return CI(PASTE[k]) if k and sheet != '기준' else 0


CIRCLED ='①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'


def h_full(h, helpers):
    """이름표를 붙이려고 자리표를 원래 식으로 되돌림"""
    for _ in range(30):
        h2 = re.sub(r'⟦(\d+)⟧', lambda m: helpers[int(m.group(1))], h)
        if h2 == h:
            return h
        h = h2
    return h


def CI_COL(key):
    import apply_master as AM
    return AM.COL[key]


if __name__ == '__main__':
    folder, master = sys.argv[1], sys.argv[2]
    rows = json.load(open(master, encoding='utf8'))
    by = {}
    for r in rows:
        by.setdefault(r['file'], []).append(r)
    for p in sorted(glob.glob(os.path.join(folder, '*.xls[xm]'))):
        f = os.path.basename(p)
        if f in by:
            rep = build(p, by[f])
            print(f'{f}: 결과 칸 {len(rep)}개 줄임')
            for x in rep:
                print('   ', x)
