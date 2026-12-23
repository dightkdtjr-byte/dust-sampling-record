# 머리글 줄 수 줄이기: 칸이 좁아 여러 줄로 꺾인 머리글·항목 이름을, 글자를 조금(최대 SHRINK pt) 줄여 더 적은 줄로 넣는다.
#  · 단위 "(ppm)"·기호+단위 "a (ug/mL)"는 마지막 줄에 따로 둔다 (한 줄에 다 들어가면 한 줄)
#  · 낱말 가운데에서는 나누지 않는다. 줄 수가 줄어들 때만 고친다 (값·수식·줄 높이·열 너비는 그대로)
#   python3 -I fit_text.py <기록부 폴더> [--dry]   (제자리에서 고침, 두 번 돌려도 같음)
import sys, os, re, glob, warnings
warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
import openpyxl
from openpyxl.utils import range_boundaries, get_column_letter as CL
from tplkit import Book
from std import text_px, px
from content_rules import join_breaks, FIT
from form_style import Styles, _set_styles, _cell_style

SHRINK, FLOOR, LINE = 2.0, 10.5, 1.35
UNI_PT = {'시험검사기간': 11, '방법검출한계': 11, '정량한계': 11}      # 좁은 칸에 한 줄로 들어가는 크기로 모든 양식 같게
UNI_ONE = ()            # 좁은 칸의 두 줄 머리글은 글자 기준(④)대로 둔다
UNI_AL = {}                 # 정렬은 정렬 기준(layout_rules.py)을 따른다
ROOMY = 1.5                # 네 줄 넘는 칸의 줄 높이 = 글자 크기 × ROOMY (맑은 고딕에서 잘리지 않게)
UNIT = re.compile(r'^\(.{1,12}\)$')
SYM = re.compile(r'[A-Za-z]{1,3}')
COMPOUND = re.compile('시험검사 기간|방법 검출한계|정량 한계|희석 배수|검출 한계|공정 시험기준|공정시험 기준')   # 좁은 칸 때문에 갈라졌던 한 낱말


def pack(words, inner, size, bold):
    out, cur = [], ''
    for w in words:
        if text_px(w, size, bold, False) > inner:
            return None
        cand = (cur + ' ' + w) if cur else w
        if text_px(cand, size, bold, False) <= inner:
            cur = cand
        else:
            out.append(cur); cur = w
    return out + [cur] if cur else out


def layout(words, inner, size, bold):
    """낱말들을 줄로. 끝의 단위 "(ppm)"·기호+단위 "a (ug/mL)"·기호 "f"는 늘 마지막 줄에 따로 둔다."""
    tail = []
    if len(words) >= 2 and UNIT.match(words[-1]):
        tail = [words[-1]]
        if len(words) >= 3 and SYM.fullmatch(words[-2]) and text_px(words[-2] + ' ' + words[-1], size, bold, False) <= inner:
            tail = [words[-2] + ' ' + words[-1]]
    elif len(words) >= 2 and SYM.fullmatch(words[-1]):
        tail = [words[-1]]
    if tail and text_px(tail[0], size, bold, False) > inner:
        return None
    head = words[:len(words) - len(tail[0].split())] if tail else words
    got = pack(head, inner, size, bold)
    return None if got is None else got + tail


def anchors(p):
    """시트 이름 → [(첫 줄, 끝 줄, 첫 열, 끝 열)] : 그림·차트·도형 자리 (1부터 셈)"""
    import zipfile, posixpath
    out = {}
    with zipfile.ZipFile(p) as z:
        names = set(z.namelist()); wbx = z.read('xl/workbook.xml').decode('utf-8'); rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        tg = {}
        for m in re.finditer(r'<Relationship\b[^>]*>', rels):
            i, t = re.search(r'\bId="([^"]+)"', m.group(0)), re.search(r'\bTarget="([^"]+)"', m.group(0))
            if i and t:
                tg[i.group(1)] = t.group(1)
        for m in re.finditer(r'<sheet\b[^>]*>', wbx):
            nm, rid = re.search(r'\bname="([^"]+)"', m.group(0)), re.search(r'\br:id="([^"]+)"', m.group(0))
            if not nm or not rid or rid.group(1) not in tg:
                continue
            t = tg[rid.group(1)]; sp = t.lstrip('/') if t.startswith('/') else 'xl/' + t
            rp = posixpath.dirname(sp) + '/_rels/' + posixpath.basename(sp) + '.rels'
            if rp not in names:
                continue
            title = nm.group(1).replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'")
            for d in re.findall(r'Target="([^"]*drawings/drawing\d+\.xml)"', z.read(rp).decode('utf-8')):
                dp = posixpath.normpath(posixpath.join(posixpath.dirname(sp), d)) if not d.startswith('/') else d.lstrip('/')
                if dp not in names:
                    continue
                dx = z.read(dp).decode('utf-8')
                for a in re.finditer(r'<xdr:(twoCellAnchor|oneCellAnchor)\b.*?</xdr:\1>', dx, re.S):
                    f = re.search(r'<xdr:from>.*?<xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>', a.group(0), re.S)
                    t2 = re.search(r'<xdr:to>.*?<xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>', a.group(0), re.S)
                    if f:
                        fc, fr = int(f.group(1)) + 1, int(f.group(2)) + 1
                        e = re.search(r'<xdr:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', a.group(0))   # 한 칸에만 매인 도형은 크기로 끝 줄을 어림 (한 줄 ≈ 20pt)
                        out.setdefault(title, []).append((fr, int(t2.group(2)) + 1 if t2 else fr + (int(e.group(2)) // 254000 if e else 3), fc, int(t2.group(1)) + 1 if t2 else fc + (int(e.group(1)) // 600000 if e else 3)))
    return out


def run(p, dry):
    absorbed = set(); ANCH = anchors(p)
    wb = openpyxl.load_workbook(p, keep_vba=p.endswith('.xlsm'), rich_text=True); b = Book(p); S = Styles(b); notes = []
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible' or not ws.print_area:
            continue
        if re.search(r'raw', ws.title, re.I):
            continue                                   # 기기 자료 시트는 그대로 둔다
        pa = ws.print_area[0] if isinstance(ws.print_area, list) else ws.print_area
        try:
            c1, r1, c2, r2 = range_boundaries(str(pa).split('!')[-1].replace('$', '').split(',')[0])
        except Exception:
            continue
        dw = ws.sheet_format.defaultColWidth or 8.43; colw = {}
        for d in ws.column_dimensions.values():
            for c in range(d.min or 0, (d.max or 0) + 1):
                colw[c] = d.width or dw
        mg = {(m.min_row, m.min_col): (m.max_row, m.max_col) for m in ws.merged_cells.ranges}
        dh = ws.sheet_format.defaultRowHeight or 15
        s_xml = b.sx(ws.title); new = {}
        # 양식 통일: 같은 뜻의 머리글은 같은 글자·같은 크기·같은 정렬로 (첨자 든 칸·수식 칸은 그대로)
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or type(v).__name__ == 'CellRichText' or v.startswith('=') or len(v) > 24:
                    continue
                k = re.sub(r'\s', '', v); nv = v
                if k in ('배출허용기준', '배출허가기준'):
                    nv = '허가배출기준'
                elif k.startswith('측정산소농도'):
                    nv = v.replace('측정산소', '실측산소')
                elif k.startswith('채취시료량'):
                    nv = re.sub(r'채취\s*시료량', '시료채취량', v)
                    er_, ec_ = mg.get((cell.row, cell.column), (cell.row, cell.column))
                    in_ = (sum(px(colw.get(q, dw)) for q in range(cell.column, min(ec_, c2) + 1)) - 6) * FIT
                    if text_px('시료채취량', cell.font.sz or 11, bool(cell.font.b), False) > in_:
                        nv = v                         # 칸이 좁아 한 낱말로 못 넣는 곳은 그대로
                if nv != v:
                    notes.append(f'{ws.title}!{cell.coordinate} {v!r} → {nv!r} (머리글 통일)')
                    if not dry:
                        b.setv(ws.title, cell.coordinate, nv)
                    cell.value = v = nv; k = re.sub(r'\s', '', v)
                st = None
                if k in UNI_ONE and '\n' in v:            # 칸이 좁아 두 줄이던 곳: 한 줄 + 칸에 맞춰 줄임 (다른 양식과 같은 모양)
                    notes.append(f'{ws.title}!{cell.coordinate} {k} 한 줄로 (통일)')
                    if not dry:
                        b.setv(ws.title, cell.coordinate, k)
                        new[(cell.row, cell.column)] = S.with_shrink(S.with_font(_cell_style(s_xml, cell.coordinate, None, {}, cell.column), size=UNI_PT[k]))
                    cell.value = k
                    continue
                if k in UNI_PT and '\n' not in v and (cell.font.sz or 11) != UNI_PT[k]:
                    st = S.with_font(_cell_style(s_xml, cell.coordinate, None, {}, cell.column), size=UNI_PT[k])
                    notes.append(f'{ws.title}!{cell.coordinate} {k} 글자 {cell.font.sz:g}→{UNI_PT[k]:g}pt (통일)')
                if k in UNI_AL and cell.alignment.horizontal != UNI_AL[k]:
                    st = S.with_align(st or _cell_style(s_xml, cell.coordinate, None, {}, cell.column), UNI_AL[k], 'center')
                    notes.append(f'{ws.title}!{cell.coordinate} {k} 정렬 {UNI_AL[k]} (통일)')
                if st and not dry:
                    new[(cell.row, cell.column)] = st
        if new and not dry:
            _set_styles(b, ws.title, new); s_xml = b.sx(ws.title); new = {}
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and re.fullmatch(r'시험 ?기초자료\s*\(QA/?QC\)', v.strip()):      # "(QAQC)" 덧말은 지운다
                    notes.append(f'{ws.title}!{cell.coordinate} {v!r} → 시험 기초자료')
                    if not dry:
                        b.setv(ws.title, cell.coordinate, '시험 기초자료')
                    continue
                if not isinstance(v, str) or type(v).__name__ == 'CellRichText' or v.startswith('=') or '\n' not in v.strip() or len(v) > 48:
                    continue
                if type(v).__name__ == 'CellRichText':
                    continue                           # 첨자가 든 칸(NH₃·Sm³)은 그대로 둔다 (글자만 바꾸면 첨자가 사라짐)
                if type(cell).__name__ == 'MergedCell' or cell.alignment.text_rotation:
                    continue
                cur = [t for t in v.split('\n')]
                if all(len(t.strip()) <= 1 for t in cur):
                    continue                           # 세로로 한 글자씩 쓴 칸 ("흡/수/액")
                er, ec = mg.get((cell.row, cell.column), (cell.row, cell.column))
                inner = (sum(px(colw.get(k, dw)) for k in range(cell.column, min(ec, c2) + 1)) - 6) * FIT
                size = cell.font.sz or 11; bold = bool(cell.font.b)
                words = COMPOUND.sub(lambda m: m.group(0).replace(' ', ''), ' '.join(join_breaks(v).split())).split()
                if not words or any(re.search(r'[.:;]$', w) for w in words[:-1]) or any(len(re.findall(r'\d', w)) >= 5 for w in words):
                    continue                           # 문장(설명 글)은 건드리지 않는다
                best = None; sz = size
                while sz >= max(FLOOR, size - SHRINK) - 1e-9:
                    got = layout(words, inner, sz, bold)
                    if got and (best is None or len(got) < len(best[0])):
                        best = (got, sz)
                    sz -= 0.5
                have = len([t for t in cur if t.strip()])
                if not best or len(best[0]) >= have or (er > cell.row and have <= er - cell.row + 1):
                    continue
                got, sz = best
                if len(got) == 1 and re.sub(r'\s', '', got[0]) in UNI_PT:
                    sz = min(sz, UNI_PT[re.sub(r'\s', '', got[0])])      # 통일 크기
                avail = sum((ws.row_dimensions[k].height or dh) for k in range(cell.row, er + 1))
                if len(got) * sz * LINE + 2 > avail + 0.5:
                    continue
                notes.append(f'{ws.title}!{cell.coordinate} {v!r} → {chr(10).join(got)!r}' + (f' {size:g}→{sz:g}pt' if sz != size else ''))
                if not dry:
                    b.setv(ws.title, cell.coordinate, '\n'.join(got))
                    if sz != size:
                        new[(cell.row, cell.column)] = S.with_font(_cell_style(s_xml, cell.coordinate, None, {}, cell.column), size=sz)
                        for rr in (er + 1, cell.row - 1):          # 바로 위·아래의 같은 너비 머리글도 같은 크기로 (방법검출한계 / 정량한계)
                            o = ws.cell(rr, cell.column) if r1 <= rr <= r2 else None
                            if o is None or type(o).__name__ == 'MergedCell' or not isinstance(o.value, str) or o.value.startswith('=') or '\n' in o.value:
                                continue
                            if (o.font.sz or 11) != size or mg.get((rr, cell.column), (rr, cell.column))[1] != ec or (rr, cell.column) in new or len(o.value) > 12 or o.fill.fgColor.rgb != cell.fill.fgColor.rgb:
                                continue
                            new[(rr, cell.column)] = S.with_font(_cell_style(s_xml, o.coordinate, None, {}, cell.column), size=sz)
                            notes.append(f'{ws.title}!{o.coordinate} {o.value!r} 짝 맞춰 {size:g}→{sz:g}pt')
        if new and not dry:
            _set_styles(b, ws.title, new)
        # "(여 백)" 칸 바로 아래에 남은 빈 한 줄(표 너비 전체 병합, 내용 없음)은 여백 칸에 합친다
        for m in list(ws.merged_cells.ranges):
            if re.sub(r'\s', '', str(ws.cell(m.min_row, m.min_col).value or '')) != '(여백)':
                continue
            nx = [k for k in ws.merged_cells.ranges if k.min_row == k.max_row == m.max_row + 1 and k.min_col == m.min_col and k.max_col == m.max_col]
            if not nx or any(c.value is not None for c in ws[nx[0].min_row]):
                continue
            absorbed.add((ws.title, nx[0].min_row))
            old, gone, neu = str(m), str(nx[0]), f'{CL(m.min_col)}{m.min_row}:{CL(m.max_col)}{m.max_row + 1}'
            notes.append(f'{ws.title}!{old} (여백) 아래 빈 줄 {gone} 합침')
            if not dry:
                x = b.sx(ws.title)
                x = x.replace(f'<mergeCell ref="{gone}"/>', '').replace(f'<mergeCell ref="{old}"/>', f'<mergeCell ref="{neu}"/>')
                x = re.sub(r'<mergeCells count="\d+"', lambda _: '<mergeCells count="%d"' % x.count('<mergeCell '), x)
                b.setsx(ws.title, x)
    # 줄 높이: 네 줄 넘게 꺾인 칸이 빠듯하면(글꼴에 따라 위아래가 잘림) 마지막 줄을 조금 늘린다
    # 표 끝에 남은 빈 한 줄(쪽 끝·인쇄 범위 끝의 내용 없는 낮은 줄): 숨기고 그 줄의 아래 테두리를 윗줄로 옮긴다
    wb2 = openpyxl.load_workbook(p, keep_vba=p.endswith('.xlsm'))
    for ws in wb2.worksheets:
        if ws.sheet_state != 'visible' or not ws.print_area or re.search(r'raw', ws.title, re.I):
            continue
        pa = ws.print_area[0] if isinstance(ws.print_area, list) else ws.print_area
        try:
            c1, r1, c2, r2 = range_boundaries(str(pa).split('!')[-1].replace('$', '').split(',')[0])
        except Exception:
            continue
        dh = ws.sheet_format.defaultRowHeight or 15
        mg = {(m.min_row, m.min_col): m for m in ws.merged_cells.ranges}
        H = lambda r: ws.row_dimensions[r].height or dh
        grow = {}
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or v.startswith('=') or v.count('\n') < 3 or not cell.alignment.wrap_text:
                    continue
                m = mg.get((cell.row, cell.column)); er = m.max_row if m else cell.row
                have = sum(H(r) for r in range(cell.row, er + 1)); want = (v.count('\n') + 1) * (cell.font.sz or 11) * ROOMY + 4
                if want > have + 0.5:
                    grow[er] = max(grow.get(er, 0), want - have)
        hide = []
        drawn = {k for (ra, rb, ca, cb) in ANCH.get(ws.title, []) if ca <= c2 and cb >= c1 for k in range(ra, rb + 1)}   # 그림·차트·도형이 놓인 줄
        def blank(k):
            if k <= r1 or ws.row_dimensions[k].hidden or k in drawn or (ws.title, k) in absorbed:
                return False
            if any(ws.cell(k, c).value is not None for c in range(c1, c2 + 1)):
                return False
            return not any(m.min_row <= k <= m.max_row and m.min_col <= c2 and m.max_col >= c1 and ws.cell(m.min_row, m.min_col).value is not None for m in ws.merged_cells.ranges)
        for r in sorted({r2} | {k.id for k in ws.row_breaks.brk if r1 < k.id <= r2}):
            top = r + 1
            while blank(top - 1):
                top -= 1
            run_ = list(range(top, r + 1))
            if len(run_) != 1 or top - 1 < r1:
                continue                                 # 표 끝(쪽 끝)에 의미 없이 남은 빈 한 줄만 없앤다 (여러 줄 빈칸은 적는 자리라 그대로)
            if H(r) > 25:
                continue
            if not any(ws.cell(top - 1, c).value is not None or type(ws.cell(top - 1, c)).__name__ == 'MergedCell' for c in range(c1, c2 + 1)):
                continue
            if len(run_) > 2 and re.fullmatch(r'\d{1,2}', str(ws.cell(top - 1, c1).value or '').strip()):
                run_ = run_[2:]                          # 바로 위가 「14 전처리 및 기타 참고사항」 같은 제목 줄이면 적을 자리 두 줄은 남긴다
            for k in run_:
                hide.append(k); ws.row_dimensions[k].hidden = True
        if not grow and not hide:
            continue
        x = b.sx(ws.title); S = Styles(b); new = {}
        def row_attr(x, r, fn):
            m = re.search(rf'<row r="{r}"([^>]*?)(/?)>', x)
            return x if not m else x[:m.start()] + f'<row r="{r}"{fn(m.group(1))}{m.group(2)}>' + x[m.end():]
        for r, d in grow.items():
            nh = round(H(r) + d, 2)
            notes.append(f'{ws.title}!{r}행 줄 높이 {H(r):g}→{nh:g}pt (여러 줄 글자가 빠듯함)')
            x = row_attr(x, r, lambda a: re.sub(r'\s(ht|customHeight)="[^"]*"', '', a) + f' ht="{nh:g}" customHeight="1"')
        # 늘린 만큼 같은 쪽의 (여 백) 칸을 줄여 쪽이 넘치지 않게 한다
        brks = sorted(k.id for k in ws.row_breaks.brk)
        seg = lambda r: sum(1 for k in brks if k < r)
        for r, d in list(grow.items()):
            yb = [m for m in ws.merged_cells.ranges if re.sub(r'\s', '', str(ws.cell(m.min_row, m.min_col).value or '')) == '(여백)' and seg(m.min_row) == seg(r) and m.min_row > r]
            if yb:
                t = max(range(yb[0].min_row, yb[0].max_row + 1), key=H)
                if H(t) - d >= 10:
                    x = row_attr(x, t, lambda a: re.sub(r'\s(ht|customHeight)="[^"]*"', '', a) + f' ht="{round(H(t) - d, 2):g}" customHeight="1"')
                    ws.row_dimensions[t].height = round(H(t) - d, 2)
        for r in hide:
            notes.append(f'{ws.title}!{r}행 표 끝 빈 줄 숨김')
            x = row_attr(x, r, lambda a: re.sub(r'\shidden="[^"]*"', '', a) + ' hidden="1"')
            u = r - 1
            while u > r1 and ws.row_dimensions[u].hidden:
                u -= 1                                   # 바로 위가 숨긴 줄이면 그 위 보이는 줄로
            for c in range(c1, c2 + 1):
                up, me = ws.cell(u, c).border, ws.cell(r, c).border
                if me.bottom.style and me.bottom.style != up.bottom.style:
                    new[(u, c)] = S.with_border(_cell_style(x, f'{CL(c)}{u}', None, {}, c), (up.left.style, up.right.style, up.top.style, me.bottom.style))
        if not dry:
            b.setsx(ws.title, x)
            if new:
                _set_styles(b, ws.title, new)
    # 시료명 칸: 이름이 길어도 잘리지 않게 "셀에 맞춤" (빠진 칸만)
    wv = openpyxl.load_workbook(p, data_only=True, keep_vba=p.endswith('.xlsm'))
    for ws in wb2.worksheets:
        if ws.sheet_state != 'visible' or not ws.print_area or re.search(r'raw', ws.title, re.I):
            continue
        pa = ws.print_area[0] if isinstance(ws.print_area, list) else ws.print_area
        try:
            c1, r1, c2, r2 = range_boundaries(str(pa).split('!')[-1].replace('$', '').split(',')[0])
        except Exception:
            continue
        x = b.sx(ws.title); S = Styles(b); new = {}
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for cell in row:
                v = wv[ws.title][cell.coordinate].value
                if isinstance(v, str) and len(v) < 40 and re.search(r'#[A-Z]?\d+.*[-_]', v) and not cell.alignment.shrink_to_fit:
                    new[(cell.row, cell.column)] = S.with_shrink(_cell_style(x, cell.coordinate, None, {}, cell.column))
                    notes.append(f'{ws.title}!{cell.coordinate} 시료명 칸 셀에 맞춤')
        if new and not dry:
            _set_styles(b, ws.title, new)
    if notes and not dry:
        b.finish(p)
    return notes


if __name__ == '__main__':
    d = sys.argv[1]; dry = '--dry' in sys.argv; n = 0
    for p in sorted(glob.glob(d + '/*.xls[xm]')):
        ns = run(p, dry); n += len(ns)
        for x in ns:
            print(os.path.basename(p)[6:-5], x)
    print(f'머리글 줄 수 줄임: {n}칸')
