# 정리한 시험기록부 양식이 6가지 기준을 지키는지 차례로 검사한다.
#   python3 -I verify.py <정리본 폴더> [--ref <원본 폴더>] [--pdf <PDF 폴더>]
#   ① 서명란 크기·인쇄 배율이 모든 양식에서 같은가
#   ② 쪽이 항목 경계에서만 나뉘고, 병합 칸·항목이 쪽 사이로 잘리지 않으며, 한 쪽 높이를 넘지 않는가
#   ③ 테두리가 원본과 같은가 (--ref), 표 밖으로 남은 선이 없는가
#   ④ 글자가 칸을 넘거나 단어 중간에서 잘리지 않는가 (글자 폭은 추정값), 날짜·숫자 칸이 ###으로 찍히지 않는가 (--pdf)
#   ⑤ 정렬·글꼴이 원본과 같은가 (--ref)
#   ⑥ 문서번호가 인쇄되는 모든 시트의 바닥글에 있고, PDF 모든 쪽에 찍히는가 (--pdf)
#   ⑦ 정렬이 정렬 기준(layout_rules.py)과 같은가: 기준을 한 번 더 적용해도 바뀌는 칸이 없어야 한다
#   ⑧ 수식·그림: 기준대로 놓였는가(다시 적용해도 1px 넘게 움직이지 않음), 수식이 계산식 칸·기호 설명을 침범하지 않는가, 사진이 글자를 가리지 않는가
#   ⑨ 위첨자·아래첨자: 글자 칸에 평문 Sm3·m3·화학식 숫자(NH3·H2S…)·RRFavg가 남지 않았는가, 예시 이름이 오설록인가
# 원본과 정리본은 파일 이름 앞부분(확장자·'labtest-' 뺀 것)으로 짝짓는다.
import sys, os, re, glob, subprocess, warnings, zipfile
import openpyxl
from openpyxl.utils import get_column_letter as CL, range_boundaries
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from form_style import raw_borders
from std import SIGN_W, TOTAL_PX, REAL_PX, ROW1, ROW2, MARGINS, PAGE_PT, DOCNO, px, text_px, wrap_lines

warnings.filterwarnings('ignore')
SIGN_WORDS = ('담당', '기술책임자', '담당자', '품질책임자', '검토', '승인', '작성')

args = sys.argv[1:]
def opt(name):
    if name in args:
        i = args.index(name); v = args[i + 1]; del args[i:i + 2]; return v
ref_dir, pdf_dir = opt('--ref'), opt('--pdf')
out_dir = args[0]

key = lambda p: re.sub(r'^labtest-', '', os.path.splitext(os.path.basename(p))[0])
files = sorted(glob.glob(os.path.join(out_dir, '*.xls[xm]')))
refs = {key(p): p for p in glob.glob(os.path.join(ref_dir, '*.xls[xm]'))} if ref_dir else {}
problems = {}


def bad(form, crit, msg):
    problems.setdefault(form, {}).setdefault(crit, []).append(msg)


def area_of(ws):
    pa = ws.print_area
    if not pa:
        return 1, 1, ws.max_column, ws.max_row
    pa = pa[0] if isinstance(pa, (list, tuple)) else pa
    return range_boundaries(pa.split('!')[-1].replace('$', ''))


def col_w(ws, c):
    d = ws.column_dimensions.get(CL(c))
    # openpyxl은 min~max로 묶인 열을 첫 열에만 둔다
    for k, v in ws.column_dimensions.items():
        if v.min and v.max and v.min <= c <= v.max and v.width:
            return v.width
    return (d.width if d and d.width else None) or ws.sheet_format.defaultColWidth or 8.43


def row_h(ws, r):
    h = ws.row_dimensions[r].height
    return h if h is not None else (ws.sheet_format.defaultRowHeight or 15)


def merges_of(ws):
    m = {}
    for g in ws.merged_cells.ranges:
        for r in range(g.min_row, g.max_row + 1):
            for c in range(g.min_col, g.max_col + 1):
                m[(r, c)] = (g.min_col, g.min_row, g.max_col, g.max_row)
    return m


def last_shown(ws, r):
    # 숨긴 줄(표 끝의 빈 줄을 숨긴 것)은 없는 줄로 본다: 그 줄 뒤의 쪽 나눔·표 끝은 바로 위 보이는 줄의 것
    while r > 1 and ws.row_dimensions[r].hidden:
        r -= 1
    return r


def next_shown(ws, r):
    while r < ws.max_row and ws.row_dimensions[r].hidden:
        r += 1
    return r


def breaks_of(ws):
    return sorted({last_shown(ws, b.id) for b in ws.row_breaks.brk})


def first_sheet_borders(path):
    z = zipfile.ZipFile(path)
    wbx = z.read('xl/workbook.xml').decode('utf8'); rels = z.read('xl/_rels/workbook.xml.rels').decode('utf8')
    rid = re.search(r'<sheet\b[^>]*r:id="([^"]+)"', wbx).group(1)
    tgt = re.search(rf'<Relationship\b[^>]*Id="{rid}"[^>]*Target="([^"]+)"', rels) or re.search(rf'<Relationship\b[^>]*Target="([^"]+)"[^>]*Id="{rid}"', rels)
    part = 'xl/' + re.sub(r'^/?xl/', '', tgt.group(1))
    return raw_borders(z.read(part).decode('utf8'), z.read('xl/styles.xml').decode('utf8'))


class _Side:
    def __init__(self, st): self.style = st


class _Bd:
    def __init__(self, t): self.left, self.right, self.top, self.bottom = (_Side(x) for x in t)


def footer_docno(ws):
    t = (ws.oddFooter.right.text or '') + (ws.oddFooter.center.text or '') + (ws.oddFooter.left.text or '')
    m = DOCNO.search(t)
    return m.group(0) if m else None


summary = []
import scripts_rule as SR
for f in files:
    form = key(f)
    wb = openpyxl.load_workbook(f)
    ws = wb.worksheets[0]
    # ⑨ 위첨자·아래첨자, 예시 이름
    # 보이는 시트의 칸이 실제로 쓰는 글자만 (공유 문자열 표에 남은 안 쓰는 글자는 인쇄되지 않음)
    zz = zipfile.ZipFile(f)
    wbx = zz.read('xl/workbook.xml').decode('utf8'); rels = zz.read('xl/_rels/workbook.xml.rels').decode('utf8')
    vis_parts = []
    from raw_layout import is_raw_paste
    raw_names = {w_.title for w_ in wb.worksheets if is_raw_paste(w_) and '시험기록부' not in re.sub(r'\s', '', str(w_['A1'].value or ''))}   # 기기 자료 붙이는 시트는 원본 그대로 (방식 17)
    for m_ in re.finditer(r'<sheet\b[^>]*>', wbx):
        if 'state="hidden"' in m_.group(0) or 'state="veryHidden"' in m_.group(0):
            continue
        if re.search(r'name="([^"]+)"', m_.group(0)).group(1).replace('&amp;', '&') in raw_names:
            continue
        rid = re.search(r'r:id="([^"]+)"', m_.group(0)).group(1)
        tgt = re.search(rf'<Relationship[^>]*Id="{rid}"[^>]*Target="([^"]+)"', rels) or re.search(rf'<Relationship[^>]*Target="([^"]+)"[^>]*Id="{rid}"', rels)
        vis_parts.append('xl/' + re.sub(r'^/?xl/', '', tgt.group(1)))
    used, inl = set(), []
    for vp in vis_parts:
        x_ = zz.read(vp).decode('utf8')
        used |= {int(m_.group(2)) for m_ in re.finditer(r'<c r="[A-Z]+\d+"([^>]*?)>\s*<v>(\d+)</v>', x_) if 't="s"' in m_.group(1)}
        inl += re.findall(r'<c(?=[^>]*t="inlineStr")[^>]*>\s*<is>(.*?)</is>', x_, re.S)
    sst_ = re.findall(r'<si>.*?</si>', zz.read('xl/sharedStrings.xml').decode('utf8'), re.S) if 'xl/sharedStrings.xml' in zz.namelist() else []
    for si in [sst_[i] for i in sorted(used) if i < len(sst_)] + ['<si>' + t_ + '</si>' for t_ in inl]:
        for rpr, t in SR._runs_of_si(si):
            if not (rpr and 'vertAlign' in rpr) and SR.pieces(t):
                bad(form, '⑨', f'평문으로 남은 첨자: {t[:30]!r}')
    names = [str(c.value) for row in ws.iter_rows(max_row=3) for c in row if isinstance(c.value, str) and '(인)' in c.value]
    if any('오 설 록' not in n_ for n_ in names):
        bad(form, '⑨', f'서명란 예시 이름: {names}')
    c1, r1, c2, r2 = area_of(ws); r2 = last_shown(ws, r2)
    M = merges_of(ws)
    RB = first_sheet_borders(f)
    BD = lambda r, c: _Bd(RB(r, c))

    # ① 서명란·배율
    sign = []
    for c in range(c1, c2 + 1):
        v = ws.cell(r1, c).value
        if isinstance(v, str) and re.sub(r'\s', '', v) in SIGN_WORDS:
            a, _, z, _ = M.get((r1, c), (c, r1, c, r1))
            sign.append(sum(int(col_w(ws, k) * 8 + 0.5) for k in range(a, z + 1)))   # 엑셀 화면 너비(px) = trunc(8w+0.5), 여러 열 서명 칸도 같아야 함
    tot = sum(int(col_w(ws, c) * 8 + 0.5) for c in range(c1, c2 + 1))     # 엑셀 화면 너비 합 — 모든 양식 같아야 함
    ps, pm = ws.page_setup, ws.page_margins
    fit = ws.sheet_properties.pageSetUpPr.fitToPage if ws.sheet_properties.pageSetUpPr else False
    row = dict(form=form, sign=sign, h1=row_h(ws, r1), h2=row_h(ws, r1 + 1), total=tot,
               fit=f'{ps.fitToWidth}x{ps.fitToHeight}' if fit else f'scale {ps.scale}',
               margin=(pm.left, pm.right, pm.top, pm.bottom), paper=ps.paperSize, orient=ps.orientation)
    summary.append(row)
    if len(sign) < 2:
        bad(form, '①', '서명란(담당·기술책임자)을 찾지 못함')
    for w in sign:
        if w != int(SIGN_W * 8 + 0.5):
            bad(form, '①', f'서명 칸 너비 {w}px (기준 {int(SIGN_W * 8 + 0.5)}px)')
    if abs(row['h1'] - ROW1) > .01 or abs(row['h2'] - ROW2) > .01:
        bad(form, '①', f'서명란 줄 높이 {row["h1"]}/{row["h2"]}pt (기준 {ROW1}/{ROW2})')
    if tot != REAL_PX:
        bad(form, '①', f'인쇄 열 너비 합 {tot}px (기준 {REAL_PX}px) → 양식마다 표 너비가 달라짐')
    from std import WORST_SCALE
    if fit or ps.scale != WORST_SCALE:
        bad(form, '①', f'배율 설정 {row["fit"]} (기준: {WORST_SCALE} % 고정)')
    if (pm.left, pm.right, pm.top, pm.bottom) != (MARGINS['left'], MARGINS['right'], MARGINS['top'], MARGINS['bottom']):
        bad(form, '①', f'여백 {row["margin"]}')

    # ② 쪽 나눔
    # 항목 시작: 번호가 있는 줄, 또는 번호 칸이 회색 머리 칸인 줄(번호 없는 표 머리, 예: "시료명")
    starts = {r for r in range(r1, r2 + 1) if re.fullmatch(r'\d{1,2}', str(ws.cell(r, c1).value or '').strip())
              or (isinstance(ws.cell(r, c1).value, str) and ws.cell(r, c1).value.strip() and not ws.cell(r, c1).value.startswith('=')
                  and __import__('layout_rules')._gray(ws.cell(r, c1)))}
    cuts = [r1 - 1] + [b for b in breaks_of(ws) if r1 <= b < r2] + [r2]
    for b in cuts[1:-1]:
        if next_shown(ws, b + 1) not in starts:
            bad(form, '②', f'{b}행 뒤에서 쪽이 나뉨: 다음 줄({b + 1}행)이 항목 시작이 아님')
        _row = [ws.cell(b, c) for c in range(c1, c2 + 1)]
        _fill = [c for c in _row if type(c).__name__ != 'MergedCell' and c.value not in (None, '')]
        _gr = [c for c in _fill if __import__('layout_rules')._gray(c)]
        if b in starts and not re.fullmatch(r'\d{1,2}', str(ws.cell(b, c1).value or '').strip()) and len(_gr) >= 3 and len(_gr) >= 0.6 * len(_fill):
            bad(form, '②', f'표 머리 줄({b}행 "{str(ws.cell(b, c1).value).strip()[:8]}")이 쪽 끝에 혼자 남고 자료는 다음 쪽으로 감')
        for (a, top, z, bot) in set(M.values()):
            if top <= b < bot and z >= c1 and a <= c2:      # 인쇄 영역 밖 열의 병합 칸은 찍히지 않음
                bad(form, '②', f'병합 칸 {CL(a)}{top}:{CL(z)}{bot} 가 쪽 사이로 잘림')
    for a, b in zip(cuts, cuts[1:]):
        h = sum(row_h(ws, r) for r in range(a + 1, b + 1) if not ws.row_dimensions[r].hidden)   # 숨긴 줄은 인쇄 안 됨
        if h > PAGE_PT + 0.5:
            bad(form, '②', f'{a + 1}~{b}행 높이 {h:.1f}pt > 한 쪽 {PAGE_PT:.1f}pt → 엑셀이 중간에서 자동으로 나눔')

    # ③ 테두리: 표 밖(인쇄 범위 아래·오른쪽)에 남은 선, 내용 없이 선만 있는 맨 아래 줄
    for r in range(r2 + 1, min(ws.max_row, r2 + 20) + 1):
        if ws.row_dimensions[r].hidden:
            continue
        for c in range(c1, c2 + 1):
            b = BD(r, c)
            if any(getattr(b, s).style for s in ('left', 'right', 'top', 'bottom')):
                bad(form, '③', f'인쇄 범위 밖 {CL(c)}{r}에 테두리가 남음'); break
    # 표 아래쪽 내용 없는 줄에 남은 가로선: 맨 아래 테두리 한 줄 말고는 없어야 한다
    def hline(r):  # r행 아래 경계에 선이 그어진 열
        return {c for c in range(c1, c2 + 1)
                if BD(r, c).bottom.style or (r < r2 and BD(r + 1, c).top.style)}
    last_content = max((r for r in range(r1, r2 + 1) if any(ws.cell(r, c).value is not None for c in range(c1, c2 + 1))), default=r1)
    lines = [(r, hline(r)) for r in range(last_content, r2 + 1)]
    lines = [(r, cols) for r, cols in lines if cols]
    full = [r for r, cols in lines if len(cols) == c2 - c1 + 1]
    part = [(r, cols) for r, cols in lines if len(cols) < c2 - c1 + 1]
    if len(full) > 2:   # 마지막 항목 머리줄 아래 선 + 맨 아래 선
        gap = [r for r in full[1:-1]]
        bad(form, '③', f'표 아래 빈 줄에 가로선이 겹침: {", ".join(f"{r}행 아래" for r in gap)} (맨 아래 선은 {full[-1]}행)')
    for r, cols in part:
        if r > last_content:
            bad(form, '③', f'{r}행 아래에 일부 열({CL(min(cols))}~{CL(max(cols))})에만 가로선이 남음')
    # 인쇄 범위 바깥 오른쪽 열에 선만 있는 줄
    # ④ 글자 넘침·잘림 (값이 있는 글자 칸만; 수식 결과는 빼고 본다)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            v = cell.value
            if type(cell).__name__ == 'MergedCell' or not isinstance(v, str) or v.startswith('=') or not v.strip() \
                    or cell.alignment.text_rotation in (90, 180, 255):
                continue
            a, top, z, bot = M.get((r, c), (c, r, c, r))
            z = min(z, c2)
            size = cell.font.sz or 11; bold = bool(cell.font.b)
            dotum = (cell.font.name or '') in ('돋움', '굴림', '바탕', '돋움체', '굴림체')
            inner = sum(px(col_w(ws, k)) for k in range(a, z + 1)) - 6
            avail = sum(row_h(ws, k) for k in range(top, bot + 1))
            lh = size * 1.3
            if cell.alignment.wrap_text:
                n = wrap_lines(v, inner, size, bold, dotum)
                if n * lh > avail + 1:
                    bad(form, '④', f'{CL(c)}{r} "{v[:16].strip()}" {n}줄 필요({n * lh:.0f}pt) > 칸 높이 {avail:.0f}pt')
            else:
                lines = v.split('\n')
                w = max(text_px(t, size, bold, dotum) for t in lines)
                spill = (a == z and top == bot and c < c2 and cell.alignment.horizontal in (None, 'general', 'left')
                         and ws.cell(r, c + 1).value is None and (r, c + 1) not in M)
                if w > inner and not spill:
                    bad(form, '④', f'{CL(c)}{r} "{v[:16].strip()}" 글자 폭 {w:.0f}px > 칸 {inner}px')
                if len(lines) > 1 and len(lines) * lh > avail + 1:
                    bad(form, '④', f'{CL(c)}{r} "{v[:16].strip()}" {len(lines)}줄 > 칸 높이 {avail:.0f}pt')

    # ③ 테두리 굵기 규칙: 바깥·쪽 경계 = 굵은 선, 안쪽 = 가는 선만
    brk = set(b for b in breaks_of(ws) if r1 <= b < r2)
    wrong = []
    for r in range(r1, r2 + 1):
        if ws.row_dimensions[r].hidden:
            continue
        for c in range(c1, c2 + 1):
            a, top, z, bot = M.get((r, c), (c, r, c, r))
            bd = BD(r, c)
            want = {'left': 'medium' if c == c1 else None, 'right': 'medium' if c == c2 else None,
                    'top': 'medium' if (r == r1 or last_shown(ws, r - 1) in brk) else None,
                    'bottom': 'medium' if (r == r2 or r in brk) else None}
            for side, w in want.items():
                st = getattr(bd, side).style
                edge = (side == 'left' and c == a) or (side == 'right' and c == z) or (side == 'top' and r == top) or (side == 'bottom' and r == bot)
                if not edge:
                    continue
                if w and st != w:
                    wrong.append(f'{CL(c)}{r} {side} {st}(굵은 선이어야 함)')
                elif not w and st not in (None, 'thin'):
                    wrong.append(f'{CL(c)}{r} {side} {st}(가는 선이어야 함)')
    if wrong:
        bad(form, '③', f'테두리 굵기가 규칙과 다른 곳 {len(wrong)}군데: ' + ', '.join(wrong[:5]))
    # ⑤ 서식 통일: 제목 글꼴, 서명란 글자, 한 줄 머리 정렬
    t = ws.cell(r1, c1)
    row['title'] = (t.font.name, t.font.sz, bool(t.font.b))
    row['signtext'] = tuple(str(ws.cell(r1, c).value) for c in range(c1, c2 + 1) if isinstance(ws.cell(r1, c).value, str) and re.sub(r'\s', '', ws.cell(r1, c).value) in SIGN_WORDS)
    for r in range(r1 + 2, r2 + 1):
        if re.fullmatch(r'\d{1,2}', str(ws.cell(r, c1).value or '').strip()):
            a, top, z, bot = M.get((r, c1 + 1), (c1 + 1, r, c1 + 1, r))
            lab = ws.cell(top, a)
            if z == c2 and top == bot and isinstance(lab.value, str) and lab.alignment.horizontal != 'left':
                bad(form, '⑤', f'{CL(a)}{r} "{lab.value[:12]}" 한 줄 머리가 왼쪽 정렬이 아님')

    # ③·⑤ 원본과 비교
    if form in refs:
        rb = openpyxl.load_workbook(refs[form]); rw = rb.worksheets[0]; RR = first_sheet_borders(refs[form])
        nb = nf = na = 0; ex = {'b': [], 'f': [], 'a': []}
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                x, y = ws.cell(r, c), rw.cell(r, c)
                bx = tuple(getattr(BD(r, c), s).style for s in ('left', 'right', 'top', 'bottom'))
                by = tuple(getattr(_Bd(RR(r, c)), s).style for s in ('left', 'right', 'top', 'bottom'))
                if bx != by:
                    nb += 1; ex['b'].append(f'{CL(c)}{r} {by}→{bx}')
                fx, fy = (x.font.name, x.font.sz, x.font.b, x.font.i), (y.font.name, y.font.sz, y.font.b, y.font.i)
                if fx != fy:
                    nf += 1; ex['f'].append(f'{CL(c)}{r} {fy}→{fx}')
                ax, ay = (x.alignment.horizontal, x.alignment.vertical), (y.alignment.horizontal, y.alignment.vertical)
                if ax != ay:
                    na += 1; ex['a'].append(f'{CL(c)}{r} {ay}→{ax}')
        if nb: bad(form, '③', f'원본과 테두리가 다른 칸 {nb}개: ' + ', '.join(ex['b'][:6]))
        if nf: bad(form, '⑤', f'원본과 글꼴이 다른 칸 {nf}개: ' + ', '.join(ex['f'][:6]))
        if na: bad(form, '⑤', f'원본과 정렬이 다른 칸 {na}개: ' + ', '.join(ex['a'][:6]))

    # ④·⑤ 글자 맞춤·굵기·글꼴: 기준을 다시 적용해 보고 달라지는 것이 있으면 문제
    from tplkit import Book as _Book
    import content_rules as CR
    from std import Layout as _Layout
    bk2 = _Book(f); sh2 = wb.sheetnames[0]; a2 = f'{CL(c1)}{r1}:{CL(c2)}{r2}'
    # 기록부 양식 시트 모두 (VOCs 물질별 시트 등)
    for wsx in wb.worksheets:
        if not wsx.print_area or wsx.sheet_state != 'visible':
            continue
        pa_ = wsx.print_area[0] if isinstance(wsx.print_area, (list, tuple)) else wsx.print_area
        ax = pa_.split('!')[-1].replace('$', '')
        cx1, _, cx2, _ = range_boundaries(ax)
        if sum(int(col_w(wsx, k) * 8 + 0.5) for k in range(cx1, cx2 + 1)) != REAL_PX:
            continue   # 기록부 양식이 아닌 계산·자료 시트는 글꼴·바닥글만 맞춘다
        lay2 = _Layout(bk2, wsx.title, ax)
        wr2 = CR.fit_cells(lay2)
        ch = [n for n in lay2.notes if not n.startswith('날짜')] + [f'{w} 줄바꿈 필요' for w in wr2]
        tag = '' if wsx.title == sh2 else f'[{wsx.title}] '
        if ch:
            bad(form, '④', f'{tag}글자 맞춤이 기준과 다른 곳 {len(ch)}군데: ' + ', '.join(ch[:5]))
        if any(n.startswith('날짜') for n in lay2.notes):
            bad(form, '④', f'{tag}날짜·숫자·수식 칸에 "셀에 맞춤"이 꺼진 곳: ' + [n for n in lay2.notes if n.startswith('날짜')][0])
    nb = CR.bold_rule(bk2, sh2, a2)
    if nb:
        bad(form, '⑤', nb[0].replace('맞춤', '가 기준과 다름'))
    zf = zipfile.ZipFile(f)
    from raw_layout import is_raw_paste
    fonts = {c_.font.name for w_ in wb.worksheets if w_.sheet_state == 'visible' and not (is_raw_paste(w_) and '시험기록부' not in re.sub(r'\s', '', str(w_['A1'].value or '')))
             for row_ in w_.iter_rows() for c_ in row_ if c_.value is not None and c_.font is not None and c_.font.name} - {CR.FONT}   # 기기 자료 시트 칸은 원본 글꼴 그대로 (방식 17)
    for n_ in zf.namelist():
        if re.match(r'xl/(drawings/drawing|charts/chart)\d+\.xml$', n_):
            fonts |= set(re.findall(r'<a:(?:latin|ea|cs) typeface="([^"]+)"', zf.read(n_).decode('utf8'))) - {CR.FONT, 'Cambria Math'}
    for n_ in zf.namelist():
        if re.match(r'xl/(sharedStrings|comments\d*|worksheets/sheet\d+)\.xml$', n_):
            fonts |= set(re.findall(r'<rFont val="([^"]+)"/>', zf.read(n_).decode('utf8'))) - {CR.FONT}
    if fonts:
        bad(form, '⑤', f'맑은 고딕이 아닌 글꼴 (모든 시트·일부 글자 서식·메모·글상자·차트): {", ".join(sorted(fonts))}')

    # ⑦·⑧ 정렬·수식·그림: 기준을 다시 적용해 보고 달라지는 것이 있으면 문제
    from tplkit import Book
    import layout_rules as LR
    bk = Book(f); sh = wb.sheetnames[0]
    area_s = f'{CL(c1)}{r1}:{CL(c2)}{r2}'
    ns = LR.align(bk, sh, area_s)
    if ns:
        bad(form, '⑦', ns[0])
    part = LR._drawing_part(bk, sh)
    if part:
        G = LR.Grid(ws)
        before = {i: LR._box(G, a.group(0)) for i, a in enumerate(LR._anchors(bk.text(part)))}
        kinds = {i: ('수식' if ('m:oMath' in a.group(0) or 'a14:m' in a.group(0)) else '차트' if 'c:chart' in a.group(0) else '도형')
                 for i, a in enumerate(LR._anchors(bk.text(part)))}
        LR.place(bk, sh, area_s, ws=ws)
        after = {i: LR._box(G, a.group(0)) for i, a in enumerate(LR._anchors(bk.text(part)))}
        if len(after) != len(before):
            bad(form, '⑧', f'보이지 않는 그림이 남아 있음 ({len(before) - len(after)}개)')
        else:
            for i in before:
                d = max(abs(p - q) for p, q in zip(before[i], after[i]))
                if d > 1.5 and kinds[i] != '도형':
                    bad(form, '⑧', f'{kinds[i]} 위치가 기준과 {d:.0f}px 다름')
        # 수식이 계산식 칸 안에 있고 기호 설명과 겹치지 않는가
        secs = LR._sections(ws, c1, r1, r2)
        calc = [(a_, e_) for a_, e_, n_ in secs if n_ == '계산식']
        for i, bx in before.items():
            if kinds[i] != '수식' or not calc:
                continue
            a_, e_ = calc[0]
            lab = M.get((a_, c1 + 1), (c1 + 1, a_, c1 + 1, a_)); cl = lab[2] + 1
            x0, y0, x1, y1 = bx
            if x0 < G.x(cl) or y0 < G.y(a_) - 1 or y1 > G.y(e_ + 1) + 1:
                bad(form, '⑧', f'수식이 계산식 칸({a_}~{e_}행) 밖으로 나감')
            for r in range(a_, e_ + 1):
                for c in range(cl, c2 + 1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and LR.LEGEND.match(v):
                        cx0, cy0, cy1 = G.x(c), G.y(r), G.y(r + 1)
                        if x1 > cx0 + 2 and y1 > cy0 + 2 and y0 < cy1 - 2 and x0 < G.x(c2 + 1):
                            bad(form, '⑧', f'수식이 기호 설명 {CL(c)}{r}과 겹침')

        # 사진(그림)이 글자를 가리지 않는가: 사진 상자와 글자가 찍히는 자리(정렬·글자 폭으로 추정)가 겹치면 문제
        # (v2.3.2 재검증: 사이안화수소 14번 메모가 pH 시험지 사진 밑에 들어감). 계산식·기호 설명 그림은 뺌
        for i, a in enumerate(LR._anchors(bk.text(part))):
            ax = a.group(0)
            if '<xdr:pic>' not in ax or re.search(r'name="(계산식|기호 설명)', ax):
                continue
            px0, py0, px1, py1 = before[i]
            for row_ in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
                for cell in row_:
                    v = cell.value
                    if type(cell).__name__ == 'MergedCell' or not isinstance(v, str) or not v.strip() or v.startswith('='):
                        continue
                    ca, ct, cz, cb = M.get((cell.row, cell.column), (cell.column, cell.row, cell.column, cell.row))
                    cx0, cx1, cy0, cy1 = G.x(ca), G.x(cz + 1), G.y(ct), G.y(cb + 1)
                    if px1 <= cx0 or px0 >= cx1 or py1 <= cy0 or py0 >= cy1:
                        continue
                    sz = cell.font.sz or 11
                    lines = [t for t in v.split('\n') if t.strip()] or [v]
                    tw = min(cx1 - cx0 - 6, max(text_px(t.strip(), sz, bool(cell.font.b), False) for t in lines))
                    hz = cell.alignment.horizontal
                    tx0 = cx0 + 3 if hz in (None, 'general', 'left', 'justify', 'distributed') else (cx1 - 3 - tw if hz == 'right' else (cx0 + cx1 - tw) / 2)
                    th = min(cy1 - cy0, len(lines) * sz * 1.45 * 96 / 72)
                    ty0 = cy0 if cell.alignment.vertical == 'top' else (cy1 - th if cell.alignment.vertical == 'bottom' else (cy0 + cy1 - th) / 2)
                    ox = max(0, min(px1, tx0 + tw) - max(px0, tx0)); oy = max(0, min(py1, ty0 + th) - max(py0, ty0))
                    if ox * oy > 0.2 * tw * th:
                        bad(form, '⑧', f'사진이 글자 {cell.coordinate} "{v.strip()[:12]}"의 {ox * oy / (tw * th):.0%}를 가림')

    # ⑥ 문서번호: 기록부 시트(A1이 "시험기록부")는 바닥글에 있고, 로우데이터·계산과정 시트에는 없어야 한다
    is_form_ws = lambda s: re.sub(r'\s', '', str(s['A1'].value or '')).startswith('시험기록부')
    n_form_pages = 0
    # 실제 문서번호 글자(바닥글에서): 시료명(…-HCN-FB-1-1)이 문서번호 꼴과 닮아 패턴으로 세면 틀린다
    doc_txt = ''
    for s in wb.worksheets:
        if s.sheet_state == 'visible' and is_form_ws(s) and footer_docno(s):
            k_ = DOCNO.search(footer_docno(s) if isinstance(footer_docno(s), str) else ((s.oddFooter.right.text or '') + (s.oddFooter.center.text or '') + (s.oddFooter.left.text or '')))
            doc_txt = k_.group(0) if k_ else ''
            break
    for s in wb.worksheets:
        if s.sheet_state != 'visible':
            continue
        if is_form_ws(s):
            n_form_pages += len(breaks_of(s)) + 1
            if not footer_docno(s):
                bad(form, '⑥', f'"{s.title}" 시트 바닥글에 문서번호 없음')
        elif footer_docno(s):
            bad(form, '⑥', f'"{s.title}"(로우데이터·계산 시트) 바닥글에 문서번호가 있음')
    if pdf_dir:
        from raw_layout import is_raw_paste
        raw_txt = [{str(c_.value).strip() for row_ in w_.iter_rows() for c_ in row_ if isinstance(c_.value, str) and len(str(c_.value).strip()) >= 4}
                   for w_ in wb.worksheets if is_raw_paste(w_) and '시험기록부' not in re.sub(r'\s', '', str(w_['A1'].value or ''))]
        # 기기 자료 시트 쪽: 그 시트의 글자 칸이 3개 넘게 찍힌 쪽 (원본 그대로 두므로 ### 검사에서 뺌)
        is_raw_page = lambda t: any(sum(1 for v_ in st_ if v_ in t) >= min(3, len(st_)) for st_ in raw_txt if st_)
        cand = [p for p in glob.glob(os.path.join(pdf_dir, '*.pdf')) if key(p) == form]
        if not cand:
            bad(form, '⑥', 'PDF 없음')
        else:
            n = int(re.search(r'Pages:\s+(\d+)', subprocess.run(['pdfinfo', cand[0]], capture_output=True, text=True).stdout).group(1))
            n_doc = 0
            for i in range(1, n + 1):
                t = subprocess.run(['pdftotext', '-f', str(i), '-l', str(i), cand[0], '-'], capture_output=True, text=True).stdout
                n_doc += bool(doc_txt) and doc_txt in re.sub(r'\s', '', t)
                if '###' in t and not is_raw_page(t):
                    bad(form, '④', f'PDF {i}쪽에 ###이 찍힘 (칸이 좁은 숫자·날짜)')
                t_ = re.sub(r'\d{1,2}/\d{1,2}/(19|20)\d{2}\s+\d{1,2}:\d{2}(:\d{2})?\s*(AM|PM)?', '', t)   # 기기 원자료 시각 표기(글자)는 원본 그대로
                if re.search(r'\b\d{1,2}/\d{1,2}/(19|20)\d{2}\b|\b\d{2}-\d{2}-\d{2}\b|\b(19|20)\d{2}-\d{2}-\d{2}\b', t_):
                    bad(form, '⑤', f'PDF {i}쪽에 yyyy.mm.dd가 아닌 날짜가 찍힘')
                import anonymize as AN
                if AN.leftovers(t):
                    bad(form, '⑨', f'PDF {i}쪽에 실제 사업장명: {AN.leftovers(t)[:3]}')
            if n_doc != n_form_pages:
                bad(form, '⑥', f'PDF에서 문서번호가 찍힌 쪽 {n_doc}개, 기록부 쪽 {n_form_pages}개')

print('양식        서명칸(px)     서명줄(pt)    열합(px) 배율      여백')
for s in summary:
    print(f'{s["form"]:<10} {str(s["sign"]):<14} {s["h1"]}/{s["h2"]:<8} {s["total"]:<7} {s["fit"]:<8} {s["margin"]}')
same = len({(tuple(s['sign']), s['h1'], s['h2'], s['total'], s['fit'], s['margin']) for s in summary}) == 1
for k, label in (('title', '제목 글꼴'), ('signtext', '서명란 글자')):
    vals = {s[k] for s in summary}
    if len(vals) > 1:
        for s_ in summary:
            bad(s_['form'], '⑤', f'{label}가 양식마다 다름: {s_[k]}')
print('→ 서명란·배율', '모두 같음' if same else '양식마다 다름')
print()
for crit in '①②③④⑤⑥⑦⑧⑨':
    hits = {f: p[crit] for f, p in problems.items() if crit in p}
    print(f'{crit} ' + ('통과' if not hits else f'문제 {sum(len(v) for v in hits.values())}건'))
    for f, msgs in hits.items():
        for m in msgs:
            print(f'    {f}: {m}')
sys.exit(1 if problems else 0)
