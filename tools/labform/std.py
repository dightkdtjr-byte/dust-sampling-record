# 시험기록부 양식의 인쇄 모양을 한 기준으로 맞춘다.
#  ① 서명란(담당·기술책임자)의 너비·높이를 모든 양식에서 같게  ② 인쇄 폭·배율·여백을 같게
#  ③ 열을 좁혀 글자가 넘치게 된 칸은 줄바꿈을 켜고 줄 높이를 늘림  ④ 쪽은 항목 경계에서만 나누고 한 쪽에 다 들어가게
#  ⑤ 문서번호는 칸 대신 바닥글에 넣어 모든 쪽에 찍히게
import io, re
import openpyxl
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI, range_boundaries
from tplkit import CELL, split_ref, escape

MDW = 8                       # 기본 글꼴(돋움 11)의 숫자 한 자 너비(px)
SIGN_W = 17.5                 # 서명 칸 하나의 너비(글자 수)
TOTAL_PX = 1048               # 인쇄되는 열 너비의 합(px, 열마다 여백 5점을 더한 옛 셈): 먼지 양식(A~J)의 값
REAL_PX = 998                 # 엑셀 화면 너비(열마다 trunc(8w+0.5))의 합: 모든 양식 같게 (v2.3.2 재검증: 열 수에 따라 998/993/988px로 달랐음)
planned_total = lambda ncols: REAL_PX + 5 * ncols
ROW1, ROW2 = 30.75, 59.25     # 서명란 이름 줄·서명 줄 높이(pt)
# 인쇄 배율은 숫자로 박지 않고 "한 쪽 너비에 맞춤"으로 둔다: 배율을 박으면 프린터·글꼴에 따라 마지막 열이 다음 쪽으로 넘어갈 수 있다.
# 모든 양식의 열 너비 합(TOTAL_PX)과 여백이 같으므로 엑셀이 정하는 배율도 모두 같다 (이 너비·여백에서는 65~66%).
MARGINS = dict(left=0.45, right=0.45, top=0.45, bottom=0.45, header=0.2, footer=0.2)
WORST_SCALE = 66              # 기록부 인쇄 배율(%) 고정. 너비 맞춤 배율은 엑셀(맑은 고딕 11, 한 글자 8점)에서 71 %, 글꼴이 6 % 넓은 LibreOffice(나눔바른고딕)에서 66.5 %로 프로그램마다 달라
# 쪽 높이가 흔들린다 (엑셀에서 쪽 끝 표가 다음 쪽으로 밀림). 66 %로 고정하면 어느 프로그램에서도 너비가 한 쪽에 들어가고 쪽 높이가 같다
PAGE_PT = (11.69 - MARGINS['top'] - MARGINS['bottom']) * 72 / (WORST_SCALE / 100) * 0.975  # 한 쪽에 들어가는 줄 높이 합(pt)
DOCNO = re.compile(r'[A-Z]{2,6}-[A-Z]{1,4}-\d{1,3}-\d{1,3}')
# 문서번호 칸: 칸 전체가 "■ MAMO-QP-14-01" 꼴 (시료명 "0629-TCW-#A1-DMDS-FB-1-1" 같은 것을 문서번호로 잘못 읽지 않게).
# ■가 반드시 있어야 함: 19개 원본의 문서번호 칸은 모두 ■로 시작하고, ■ 없는 시약 lot 번호 "IC-MAN-04-1"(염화수소·플루오린·브로민)을
# 문서번호로 읽어 지우던 것을 막음 (v2.3.2 재검증)
DOCNO_CELL = re.compile(r'\s*■\s*[A-Z]{2,6}-[A-Z]{1,4}-\d{1,3}-\d{1,3}\s*')
is_docno = lambda v: isinstance(v, str) and DOCNO_CELL.fullmatch(v) is not None

px = lambda w: int(w * MDW + 5)
width_of = lambda p: round((p - 5) / MDW, 4)


def load(b):
    buf = io.BytesIO()
    import zipfile
    with zipfile.ZipFile(buf, 'w') as z:
        for n, d in b.parts.items():
            z.writestr(n, d)
    buf.seek(0)
    return openpyxl.load_workbook(buf, keep_vba=False)


def em(ch, dotum):
    o = ord(ch)
    if ch == ' ':
        return 0.32
    if 0xAC00 <= o <= 0xD7A3 or 0x3130 <= o <= 0x318F or 0x4E00 <= o <= 0x9FFF or 0xFF00 <= o <= 0xFFEF or 0x3000 <= o <= 0x33FF or 0x2460 <= o <= 0x27BF or 0x2100 <= o <= 0x22FF or 0x25A0 <= o <= 0x25FF:
        return 1.0 if dotum else 0.95
    if ch.isdigit():
        return 0.56
    if ch.isupper():
        return 0.68
    if ch.islower():
        return 0.55
    if o > 0x2000:
        return 0.9
    return 0.4


def text_px(text, size, bold, dotum):
    return sum(em(ch, dotum) for ch in text) * size * 96 / 72 * (1.06 if bold else 1)


def wrap_lines(text, inner, size, bold, dotum):
    # 낱말 단위로 줄을 바꾸고, 한 낱말이 칸보다 길면 글자 단위로 자른다
    lines = 0
    for para in str(text).split('\n'):
        cur = 0.0; n = 1
        for word in re.split(r'(\s+)', para):
            w = text_px(word, size, bold, dotum)
            if cur + w <= inner:
                cur += w; continue
            if w > inner and not word.isspace():
                for ch in word:
                    cw = text_px(ch, size, bold, dotum)
                    if cur + cw > inner:
                        n += 1; cur = 0.0
                    cur += cw
            elif not word.isspace():
                n += 1; cur = w
        lines += n
    return lines


class Layout:
    """한 시트의 인쇄 범위·열 너비·줄 높이·병합을 읽고 고친다."""

    def __init__(self, b, sheet, area):
        self.b, self.sheet = b, sheet
        c1, r1, c2, r2 = range_boundaries(area)
        self.c1, self.c2, self.r1, self.r2 = c1, c2, r1, r2
        self.ws = load(b)[sheet]
        ws = self.ws
        dflt_w = ws.sheet_format.defaultColWidth or 8.43
        widths, _ = b.col_widths(sheet)
        self.w = {c: widths.get(c, dflt_w) for c in range(c1, c2 + 1)}
        self.w0 = dict(self.w)
        dflt_h = ws.sheet_format.defaultRowHeight or 13.5
        self.h = {r: (ws.row_dimensions[r].height if ws.row_dimensions[r].height is not None else dflt_h) for r in range(r1, r2 + 1)}
        self.h0 = dict(self.h)
        # 숨긴 줄은 인쇄되지 않으므로 쪽 높이 합에서 뺀다 (VOCs 요약 37~40행: 전에는 세어서 반쯤 빈 두 쪽으로 나뉨)
        self.hidden = {r for r in range(r1, r2 + 1) if ws.row_dimensions[r].hidden}
        self.merge = {}
        self.merges = []
        for m in ws.merged_cells.ranges:
            if m.max_col >= c1 and m.min_col <= c2:     # 인쇄 영역 밖 열의 병합 칸(암모니아 M21:M38 등)은 쪽 나눔을 막지 않게 뺌
                self.merges.append((m.min_col, m.min_row, m.max_col, m.max_row))
            for r in range(m.min_row, m.max_row + 1):
                for c in range(m.min_col, m.max_col + 1):
                    self.merge[(r, c)] = (m.min_col, m.min_row, m.max_col, m.max_row)
        self.notes = []

    def box(self, r, c):
        return self.merge.get((r, c), (c, r, c, r))

    # ── ① 서명란 ──
    def sign_groups(self):
        groups = []
        for c in range(self.c1, self.c2 + 1):
            v = self.ws.cell(self.r1, c).value
            if isinstance(v, str) and re.sub(r'\s', '', v) in ('담당', '기술책임자', '담당자', '품질책임자', '검토', '승인', '작성'):
                a, _, z, _ = self.box(self.r1, c)
                groups.append((a, z))
        return groups

    def set_widths(self, like=None):
        groups = self.sign_groups()
        if len(groups) < 2:
            # 서명란이 없는 쪽(물질별 시트 등): 같은 열 짜임의 첫 장과 같은 너비를 쓰고, 없으면 전체를 같은 비율로 맞춘다
            if like is not None and set(like.w) == set(self.w):
                self.w = dict(like.w)
                self.notes.append('서명란 없음 → 첫 장과 같은 열 너비')
            else:
                tot = sum(self.w0.values()); acc = 0; cols = sorted(self.w0); T = planned_total(len(cols))
                for i, c in enumerate(cols):
                    p = round(T * self.w0[c] / tot) if i < len(cols) - 1 else T - acc
                    acc += p; self.w[c] = width_of(p)
                self.notes.append('서명란 없음 → 열 너비를 같은 비율로 맞춤')
            return
        sign_cols = {c for a, z in groups for c in range(a, z + 1)}
        newpx = {}
        for a, z in groups:
            tot = sum(self.w0[c] for c in range(a, z + 1))
            target = px(SIGN_W) if a == z else None
            if a == z:
                newpx[a] = target
            else:
                # 여러 열을 합친 서명 칸: 엑셀에서 보이는 너비가 한 칸짜리 서명 칸과 같게 나눈다. px()는 열마다 여백 5점을 더한 값이라
                # (엑셀 화면 너비 = trunc(8w+0.5) = px − 5) 열 수만큼 5점씩 더 준다 (전에는 두 열짜리가 5점 좁았음: 135 대 140)
                want = px(SIGN_W) + 5 * (z - a)
                parts = [max(12, round(want * self.w0[c] / tot)) for c in range(a, z + 1)]
                parts[-1] += want - sum(parts)
                for c, p in zip(range(a, z + 1), parts):
                    newpx[c] = p
        rest = [c for c in range(self.c1, self.c2 + 1) if c not in sign_cols]
        T = planned_total(len(self.w))
        rest_target = T - sum(newpx.values())
        rest_tot = sum(self.w0[c] for c in rest)
        acc = 0
        for i, c in enumerate(rest):
            p = round(rest_target * self.w0[c] / rest_tot)
            if i == len(rest) - 1:
                p = rest_target - acc
            newpx[c] = p; acc += p
        for c, p in newpx.items():
            self.w[c] = width_of(p)
        assert sum(px(self.w[c]) for c in self.w) == T, (self.sheet, sum(px(self.w[c]) for c in self.w))
        self.h[self.r1] = ROW1; self.h[self.r1 + 1] = ROW2
        self.notes.append(f'서명란 열 {[(CL(a), CL(z)) for a, z in groups]} → 칸마다 {SIGN_W}자 너비, 나머지 열 ×{rest_target / sum(px(self.w0[c]) for c in rest):.3f}')

    # ── ③ 글자 맞춤 ──
    def fit_text(self):
        wrap_cells = []
        for r in range(self.r1, self.r2 + 1):
            for c in range(self.c1, self.c2 + 1):
                cell = self.ws.cell(r, c)
                v = cell.value
                if type(cell).__name__ == 'MergedCell' or not isinstance(v, str) or v.startswith('=') or not v.strip():
                    continue
                a, top, z, bot = self.box(r, c)
                z = min(z, self.c2)
                size = cell.font.sz or 11; bold = bool(cell.font.b); dotum = (cell.font.name or '') in ('돋움', '굴림', '바탕', '돋움체', '굴림체')
                inner0 = sum(px(self.w0[k]) for k in range(a, z + 1)) - 6
                inner1 = sum(px(self.w[k]) for k in range(a, z + 1)) - 6
                wrap = bool(cell.alignment.wrap_text)
                spill = (a == z and top == bot and c < self.c2 and cell.alignment.horizontal in (None, 'general', 'left')
                         and self.ws.cell(r, c + 1).value is None and (r, c + 1) not in self.merge)
                if inner1 >= inner0 and (spill or not self._overflows(v, inner1, size, bold, dotum, wrap, top, bot)):
                    continue
                lh = size * 1.45
                avail = sum(self.h[k] for k in range(top, bot + 1))
                if wrap:
                    l0 = wrap_lines(v, inner0, size, bold, dotum); l1 = wrap_lines(v, inner1, size, bold, dotum)
                    if l1 > l0 or l1 * lh + 3 > avail:
                        add = max(0.0, l1 * lh + 3 - avail)
                        if add > 0:
                            self.h[bot] += add
                            self.notes.append(f'{CL(c)}{r} "{v[:14].strip()}…" 줄 수 {l0}→{l1}, {bot}행 +{add:.1f}pt')
                else:
                    longest = max(text_px(line, size, bold, dotum) for line in v.split('\n'))
                    if longest > inner1 and not spill:
                        l1 = wrap_lines(v, inner1, size, bold, dotum)
                        add = max(0.0, l1 * lh + 3 - avail)
                        wrap_cells.append(f'{CL(c)}{r}')
                        if add > 0:
                            self.h[bot] += add
                        self.notes.append(f'{CL(c)}{r} "{v[:14].strip()}" 칸보다 길어져 줄바꿈 켬' + (f', {bot}행 +{add:.1f}pt' if add > 0 else ''))
        return wrap_cells

    def _overflows(self, v, inner, size, bold, dotum, wrap, top, bot):
        avail = sum(self.h[k] for k in range(top, bot + 1)); lh = size * 1.45
        if wrap:
            return wrap_lines(v, inner, size, bold, dotum) * lh + 3 > avail
        return max(text_px(t, size, bold, dotum) for t in v.split('\n')) > inner

    # ── ④ 쪽 나누기 ──
    def row_empty(self, r):
        # 여러 줄에 걸친 병합 칸에 글자가 있으면 그 줄들은 빈 줄이 아니다 (줄이면 병합 칸 글자가 잘림: VOCs 기기 조건 D16:J19)
        # 단, "(여 백)" 표시만 든 병합 칸(남은 칸이 비어 있다는 표시)은 빈 자리로 본다: 줄여도 표시는 남음 (중금속 7종 26~28행)
        if not hasattr(self, '_text_rows'):
            self._text_rows = {q for (c0, top, c1_, bot) in self.merges if bot > top and self.ws.cell(top, c0).value not in (None, '')
                               and re.sub(r'\s', '', str(self.ws.cell(top, c0).value)) != '(여백)'
                               for q in range(top, bot + 1)}
        if r not in self._text_rows and re.sub(r'\s', '', str(self.ws.cell(r, self.c1).value or '')) == '(여백)':
            return True
        return r not in self._text_rows and all(self.ws.cell(r, c).value is None for c in range(self.c1, self.c2 + 1))

    def yeobaek(self, r):
        """(여 백) 표시가 든 줄 (줄일 수는 있지만 4pt까지 낮추면 표시가 잘림)"""
        if not hasattr(self, '_yb_rows'):
            self._yb_rows = {q for (c0, top, c1_, bot) in self.merges if re.sub(r'\s', '', str(self.ws.cell(top, c0).value or '')) == '(여백)'
                             for q in range(top, bot + 1)}
            self._yb_rows |= {q for q in range(self.r1, self.r2 + 1) if re.sub(r'\s', '', str(self.ws.cell(q, self.c1).value or '')) == '(여백)'}
        return r in self._yb_rows

    def tail_ok(self, r):
        """맨 끝 빈 줄을 4pt까지 낮춰도 되는 줄: 차트·그림이 걸친 줄, 여러 줄 병합 칸(기록란)·(여 백) 줄은 안 됨
        (v2.3.2 재검증: 암모니아 검정곡선 차트가 54 %로, 알데하이드 14번 기록란이 1.1 cm로 눌렸음)"""
        if not hasattr(self, '_boxrows'):
            self._boxrows = {q for (c0, top, c1_, bot) in self.merges if bot > top for q in range(top, bot + 1)}
        return self.row_empty(r) and not self.yeobaek(r) and r not in self.covered_rows() and r not in self._boxrows

    def tail_floor(self, r):
        """맨 끝 빈 줄을 줄일 때 남길 높이: 원래 높이의 40 % (4pt 이상) — 기록란이 한 줄 띠가 되지 않게"""
        return max(4.0, 0.4 * self.h0.get(r, self.h[r]))

    def can_break_after(self, r):
        return not any(top <= r < bot for (_, top, _, bot) in self.merges)

    def section_starts(self):
        # A열에 항목 번호가 있는 줄, 또는 A열이 회색 머리 칸인 줄(번호 없는 표 머리, 예: "시료명")이 항목의 시작
        from layout_rules import _gray
        out = []
        for r in range(self.r1, self.r2 + 1):
            cell = self.ws.cell(r, self.c1)
            if type(cell).__name__ == 'MergedCell' or cell.value is None:
                continue
            v = str(cell.value).strip()
            if re.fullmatch(r'\d{1,2}', v) or (isinstance(cell.value, str) and v and not v.startswith('=') and _gray(cell)):
                out.append(r)
        return out

    def paginate(self, hints):
        H = self.h
        hid = self.hidden
        total = lambda a, b: sum(H[r] for r in range(a, b + 1) if r not in hid)
        starts = set(self.section_starts())
        # 번호 없는 회색 머리 줄(표 머리, 예: "시료명") 바로 뒤에서는 나누지 않는다: 머리 줄만 앞 쪽에 남고 자료가 다음 쪽으로 가면 안 됨
        # (자료 첫 줄의 세로 병합 머리 "흡수액"도 회색이라 항목 시작처럼 보인다)
        from layout_rules import _gray
        def is_head(r):
            # 표 머리 줄: 번호 없는 시작 줄이면서 줄의 글자 칸 대부분(3칸 이상, 60% 이상)이 회색 머리 칸
            # (VOCs 요약처럼 A열만 회색인 목록 줄은 표 머리가 아님 → 그 사이에서는 나눌 수 있다)
            if r not in starts or re.fullmatch(r'\d{1,2}', str(self.ws.cell(r, self.c1).value).strip()):
                return False
            cells = [self.ws.cell(r, c) for c in range(self.c1, self.c2 + 1)]
            filled = [c for c in cells if type(c).__name__ != 'MergedCell' and c.value not in (None, '')]
            gray = [c for c in filled if _gray(c)]
            return len(gray) >= 3 and len(gray) >= 0.6 * len(filled)
        strong = [r for r in range(self.r1, self.r2) if (r + 1) in starts and self.can_break_after(r) and not is_head(r)]
        # 원본의 쪽 나눔 자리는 다음 줄이 항목 시작일 때만 쓴다 (아니면 항목 경계에서 다시 정한다)
        # 원본 쪽 나눔 자리도 번호 매긴 항목 경계일 때만 (항목 안 표 머리 앞의 원본 나눔은 버림: 한 항목이 두 쪽으로 갈림)
        numrow = lambda r: re.fullmatch(r'\d{1,2}', str(self.ws.cell(r, self.c1).value or '').strip()) is not None
        ends = sorted(set(h for h in hints if self.r1 <= h < self.r2 and self.can_break_after(h) and (h + 1) in starts and not is_head(h) and (numrow(h + 1) or is_head(h + 1))) | {self.r2})
        # 쪽 나누기를 한꺼번에 고른다: 나눌 수 있는 자리 = 번호 항목 경계와 회색 머리 줄로 시작하는 새 표 앞.
        # 쪽마다 한 쪽에 들어가야 하고(빈 줄을 줄여 들어가면 그것도 됨), 그 가운데 쪽 수가 가장 적고 쪽마다 고르게 찬 것을 고른다.
        # 한 묶음이 한 쪽보다 길어 이렇게 나눌 수 없으면 아래의 앞에서부터 채우는 방법으로
        numrow1 = lambda r: re.fullmatch(r'\d{1,2}', str(self.ws.cell(r, self.c1).value or '').strip()) is not None
        bpos = [self.r1 - 1] + [r for r in range(self.r1, self.r2) if self.can_break_after(r) and (numrow1(r + 1) or is_head(r + 1)) and not is_head(r)] + [self.r2]
        fits = {}
        def tail_room(a_, e_):
            # 맨 끝 빈 줄(쓰는 칸)을 4pt까지 낮춰 얻는 자리
            room = 0.0
            for r in range(e_, a_, -1):
                if not self.tail_ok(r):
                    break
                room += max(0.0, H[r] - self.tail_floor(r))
            return room
        def fit_page(a_, e_, dry):
            over = total(a_, e_) - PAGE_PT
            if over <= 0:
                return True
            if self.squeeze(a_, e_, dry=True):
                return True if dry else self.squeeze(a_, e_)
            if over <= tail_room(a_, e_):
                if not dry:
                    for r in range(e_, a_, -1):
                        if over <= 0 or not self.tail_ok(r):
                            break
                        cut = min(over, max(0.0, H[r] - self.tail_floor(r))); H[r] = round(H[r] - cut, 2); over -= cut
                    self.notes.append(f'{a_}~{e_}행: 맨 끝 빈 줄 높이를 줄여 한 쪽에 넣음')
                return True
            return False
        def ok(i, j):
            k = (i, j)
            if k not in fits:
                fits[k] = fit_page(bpos[i] + 1, bpos[j], True)
            return fits[k]
        INF = (10 ** 9, 0, 0, 0, 0.0)
        best = [INF] * len(bpos); prev = [None] * len(bpos); best[0] = (0, 0, 0, 0, 0.0)
        for j in range(1, len(bpos)):
            for i in range(j - 1, -1, -1):
                if total(bpos[i] + 1, bpos[j]) > PAGE_PT * 1.25:
                    break
                if best[i] == INF or not ok(i, j):
                    continue
                fill = min(1.0, total(bpos[i] + 1, bpos[j]) / PAGE_PT)
                # 같은 쪽 수면: 줄을 눌러야 들어가는 쪽이 적은 것 → 번호 항목 안(새 표 머리 앞)에서 나누는 횟수가 적은 것 → 고르게 찬 것
                # (중금속 14번 항목이 갈리던 것. 항목을 지키려고 차트·기록란을 누르는 배치는 고르지 않음 — v2.3.2 재검증)
                over_ = max(0.0, total(bpos[i] + 1, bpos[j]) - PAGE_PT)
                forced = 1 if over_ > 0 else 0
                inside = 1 if (j < len(bpos) - 1 and not numrow1(bpos[j] + 1)) else 0
                # 쪽 수 → 눌러야 하는 쪽 수 → 눌러야 하는 높이(5pt 단위) → 항목 안 나눔 → 고르게 (알데하이드 14번 기록란이 눌리던 것)
                cand_ = (best[i][0] + 1, best[i][1] + forced, best[i][2] + round(over_ / 5), best[i][3] + inside, best[i][4] + (1 - fill) ** 2)
                if cand_ < best[j]:
                    best[j] = cand_; prev[j] = i
        if best[-1] != INF:
            chain = []; j = len(bpos) - 1
            while j:
                chain.append((bpos[prev[j]] + 1, bpos[j])); j = prev[j]
            pages = chain[::-1]
            for a_, e_ in pages:
                fit_page(a_, e_, False)
            self.pages = pages
            return pages
        pages = []
        a = self.r1
        for e in ends:
            # 원래 한 쪽이던 구간이 한 쪽에 안 들어가면 항목 경계에서 더 나눈다
            while total(a, e) > PAGE_PT:
                # 쪽 나눔 자리: 번호 매긴 항목 경계, 또는 항목 안이라도 회색 머리 줄로 시작하는 새 표 바로 앞 (표 가운데·표와 그 아래 차트
                # 사이에서는 나누지 않는다). 항목 경계를 지키느라 앞 쪽이 75 %도 안 차면 새 표 앞에서 나눈다
                num = lambda r: re.fullmatch(r'\d{1,2}', str(self.ws.cell(r + 1, self.c1).value or '').strip()) is not None
                c_num = [r for r in strong if a <= r < e and total(a, r) <= PAGE_PT and num(r)]
                c_head = [r for r in range(a, e) if is_head(r + 1) and self.can_break_after(r) and total(a, r) <= PAGE_PT]
                cand = c_num
                if c_head and (not c_num or (c_head[-1] > c_num[-1] and total(a, c_num[-1]) < PAGE_PT * 0.75)):
                    cand = sorted(set(c_num) | {c_head[-1]})
                if not cand:
                    cand = [r for r in strong if a <= r < e and total(a, r) <= PAGE_PT]
                if not cand:
                    # 항목 경계에서 나눌 수 없으면: 먼저 빈 줄·넉넉한 줄을 줄여 한 쪽에 넣어 보고, 그래도 안 되면 항목 안에서 나눈다
                    if self.squeeze(a, e, dry=True):
                        self.squeeze(a, e)
                        break
                    # 넘치는 것이 맨 끝 빈 줄뿐이면 그 줄을 낮춘다 (빈 줄 하나만 다음 쪽으로 넘어가지 않게)
                    tail = []
                    for r in range(e, a, -1):
                        if not self.tail_ok(r):
                            break
                        tail.append(r)
                    over = total(a, e) - PAGE_PT
                    room = sum(max(0.0, H[r] - self.tail_floor(r)) for r in tail)
                    if tail and over <= room:
                        for r in tail:
                            cut = min(over, max(0.0, H[r] - self.tail_floor(r))); H[r] = round(H[r] - cut, 2); over -= cut
                        self.notes.append(f'{a}~{e}행: 맨 끝 빈 줄 {tail} 높이를 줄여 한 쪽에 넣음')
                        break
                    cand = [r for r in range(a, e) if self.can_break_after(r) and total(a, r) <= PAGE_PT]
                if not cand:
                    break
                pages.append((a, cand[-1])); a = cand[-1] + 1
            pages.append((a, e)); a = e + 1
        # 이웃한 쪽을 합쳐도 (빈 줄을 조금 줄이면) 한 쪽에 들어가면 합친다
        i = 0
        while i < len(pages) - 1:
            a, e = pages[i][0], pages[i + 1][1]
            if self.squeeze(a, e, dry=True):
                self.squeeze(a, e)
                pages[i:i + 2] = [(a, e)]
            else:
                i += 1
        for a, e in pages:
            if total(a, e) > PAGE_PT and not self.squeeze(a, e):
                self.notes.append(f'!! {a}~{e}행이 한 쪽({PAGE_PT:.0f}pt)을 넘음: {total(a, e):.0f}pt')
        self.pages = pages
        return pages

    def covered_rows(self):
        """차트·그림·글상자가 걸쳐 있는 줄 번호(1부터)"""
        if getattr(self, '_covered', None) is not None:
            return self._covered
        from layout_rules import _drawing_part, _anchors, _pos
        out = set()
        part = _drawing_part(self.b, self.sheet)
        if part and part in self.b.parts:
            for m in _anchors(self.b.text(part)):
                f, t = _pos(m.group(0), 'from'), _pos(m.group(0), 'to')
                if f and t:
                    out |= set(range(f[2] + 1, t[2] + 2))
                elif f:
                    e = re.search(r'<xdr:ext cx="\d+" cy="(\d+)"', m.group(0))
                    hpt = int(e.group(1)) / 12700 if e else 0
                    r, acc = f[2] + 1, 0
                    while acc < hpt and r <= self.r2:
                        out.add(r); acc += self.h.get(r, 15); r += 1
        self._covered = out
        return out

    def squeeze(self, a, e, dry=False):
        # 넘치는 만큼: 먼저 내용 없는 큰 줄(여백·그림 자리)을 35%까지, 그래도 모자라면 넉넉한 줄 전체를 3%까지 줄인다
        H = self.h
        hid = getattr(self, 'hidden', set())
        over = sum(H[r] for r in range(a, e + 1) if r not in hid) - PAGE_PT
        if over <= 0:
            return True
        # 줄일 수 있는 빈 줄: 큰 빈 줄(45pt 이상) + 빈 줄이 3줄 이상 이어진 곳(차트·그림 자리)
        emp = [r for r in range(a, e + 1) if self.row_empty(r) and r not in hid]
        runs, cur_ = [], []
        for r in emp:
            if cur_ and r != cur_[-1] + 1:
                runs.append(cur_); cur_ = []
            cur_.append(r)
        if cur_:
            runs.append(cur_)
        under = self.covered_rows()      # 차트·그림이 놓인 빈 줄은 15%까지만 (더 줄이면 그림 글자가 겹친다)
        cand_ = {r for run in runs for r in run if len(run) >= 3} | {r for r in emp if H[r] >= 45}
        fill = sorted(cand_ - under)
        chart = sorted(cand_ & under)
        loose = [r for r in range(a, e + 1) if r not in cand_ and r not in hid and H[r] >= 26 and r not in (self.r1, self.r1 + 1)
                 and r not in getattr(self, 'tight', set())]   # 글자가 꽉 찬 줄은 줄이지 않는다
        steps = [(fill, 0.35, '빈 줄'), (chart, 0.15, '그림 자리 빈 줄'), (loose, 0.03, '줄 높이를 고르게')]
        if over > sum(sum(H[r] for r in rows) * k for rows, k, _ in steps):
            return False
        if dry:
            return True
        for rows, k, label in steps:
            if over <= 0.01 or not rows:
                continue
            tot = sum(H[r] for r in rows)
            cut = min(over, tot * k); f = cut / tot
            for r in rows:
                H[r] = round(H[r] * (1 - f) - (0.005 if label.startswith('줄') else 0), 2)
            over -= cut
            self.notes.append(f'{a}~{e}행: {label} {f * 100:.1f}% 줄임' + (f' {rows}' if label != '줄 높이를 고르게' else ''))
        return True

    # ── 고친 값을 XML에 적는다 ──
    def write(self, wrap_cells, docno):
        b, sheet = self.b, self.sheet
        s = b.sx(sheet)
        # 열 너비
        cols = re.search(r'<cols>.*?</cols>', s, re.S)
        attrs = {}; tail = []
        for m in re.finditer(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"([^>]*)/>', cols.group(0)):
            lo, hi = int(m.group(1)), int(m.group(2))
            extra = re.sub(r'\s*(customWidth|bestFit)="[^"]*"', '', m.group(4))
            for c in range(lo, min(hi, self.c2) + 1):
                attrs[c] = extra
            if hi > self.c2:
                tail.append(f'<col min="{max(lo, self.c2 + 1)}" max="{hi}" width="{m.group(3)}"{m.group(4)}/>')
        items = [f'<col min="{c}" max="{c}" width="{self.w[c]}"{attrs.get(c, "")} customWidth="1"/>' for c in range(self.c1, self.c2 + 1)]
        s = s.replace(cols.group(0), '<cols>' + ''.join(items) + ''.join(tail) + '</cols>')
        # 줄 높이
        # 모든 줄을 높이 고정(customHeight): 엑셀이 열 때 줄 높이를 자동으로 다시 맞추면 쪽 나눔이 어긋난다
        for r in range(self.r1, self.r2 + 1):
            m = re.search(rf'<row r="{r}"([^>]*?)(/?)>', s)
            if abs(self.h[r] - self.h0[r]) < 0.005 and m and 'customHeight="1"' in m.group(1):
                continue
            if not m:
                continue
            a = re.sub(r'\s*(ht|customHeight)="[^"]*"', '', m.group(1))
            s = s[:m.start()] + f'<row r="{r}"{a} ht="{self.h[r]:g}" customHeight="1"{m.group(2)}>' + s[m.end():]
        b.setsx(sheet, s)
        # 줄바꿈 켜기
        cache = {}
        for ref in wrap_cells:
            st = b.style_of(sheet, ref)
            if st not in cache:
                cache[st] = style_with_wrap(b, st)
            s = b.sx(sheet)
            m = CELL(ref).search(s)
            new = re.sub(r' s="\d+"', f' s="{cache[st]}"', m.group(0), count=1)
            b.setsx(sheet, s[:m.start()] + new + s[m.end():])
        # 문서번호 칸은 비우고 바닥글로
        for r in range(self.r1, self.ws.max_row + 1):      # 인쇄 범위 밖(표 바로 아래)에 남은 문서번호 칸도
            for c in range(self.c1, self.c2 + 1):
                cell = self.ws.cell(r, c)
                if type(cell).__name__ != 'MergedCell' and is_docno(cell.value):
                    b.setv(sheet, f'{CL(c)}{r}', None)
        page_setup(b, sheet, docno, breaks=[e for _, e in self.pages[:-1]], last_col=self.c2, fixed_scale=WORST_SCALE)


def style_with_wrap(b, base):
    st = b.text('xl/styles.xml')
    cx = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
    xfs = re.findall(r'<xf\b[^>]*?(?:/>|>.*?</xf>)', cx.group(2), re.S)
    x = xfs[int(base)]
    if '<alignment' in x:
        x = re.sub(r'<alignment\b([^>]*?)/>', lambda m: '<alignment' + re.sub(r'\s*(wrapText|shrinkToFit)="[^"]*"', '', m.group(1)) + ' wrapText="1"/>', x, count=1)
    else:
        x = re.sub(r'<xf\b([^>]*?)/>', r'<xf\1><alignment wrapText="1"/></xf>', x, count=1) if x.endswith('/>') else x.replace('</xf>', '<alignment wrapText="1"/></xf>')
    if 'applyAlignment' not in x:
        x = x.replace('<xf ', '<xf applyAlignment="1" ', 1)
    st = st.replace(cx.group(0), f'<cellXfs count="{int(cx.group(1)) + 1}">{cx.group(2)}{x}</cellXfs>')
    b.put('xl/styles.xml', st)
    return str(int(cx.group(1)))


def page_setup(b, sheet, docno, breaks=(), last_col=None, fixed_scale=False, landscape=False):
    s = b.sx(sheet)
    pm = '<pageMargins ' + ' '.join(f'{k}="{v}"' for k, v in MARGINS.items()) + '/>'
    assert '<pageMargins' in s, sheet
    s = re.sub(r'<pageMargins[^>]*/>', pm, s)
    if fixed_scale:
        ps = f'<pageSetup paperSize="9" scale="{fixed_scale}" orientation="portrait"/>'
    else:
        ps = f'<pageSetup paperSize="9" fitToWidth="1" fitToHeight="0" orientation="{"landscape" if landscape else "portrait"}"/>'
    s = re.sub(r'<pageSetup[^>]*/>', '', s)
    s = re.sub(r'<headerFooter\b[^>]*?(?:/>|>.*?</headerFooter>)', '', s, flags=re.S)
    s = re.sub(r'<printOptions[^>]*/>', '', s)
    s = re.sub(r'<rowBreaks.*?</rowBreaks>', '', s, flags=re.S)
    s = re.sub(r'<colBreaks.*?</colBreaks>', '', s, flags=re.S)
    # 문서번호: 인쇄 배율과 상관없이 같은 크기로, 오른쪽 여백선에 맞춰 모든 쪽 아래에
    hf = ''
    if docno:
        hf = f'<headerFooter scaleWithDoc="0" alignWithMargins="1"><oddFooter>&amp;R&amp;"맑은 고딕,Regular"&amp;9{escape(docno)}</oddFooter></headerFooter>'
    rb = ''
    if breaks:
        rb = f'<rowBreaks count="{len(breaks)}" manualBreakCount="{len(breaks)}">' + ''.join(f'<brk id="{r}" max="{(last_col or 16384) - 1}" man="1"/>' for r in breaks) + '</rowBreaks>'
    s = s.replace(pm, '<printOptions horizontalCentered="1"/>' + pm + ps + hf + rb)
    # 배율 고정 / 한 쪽 너비에 맞춤
    fit = '0' if fixed_scale else '1'
    if '<pageSetUpPr' in s:
        s = re.sub(r'<pageSetUpPr[^>]*/>', f'<pageSetUpPr fitToPage="{fit}"/>', s)
    elif re.search(r'<sheetPr[^>]*/>', s):
        s = re.sub(r'<sheetPr([^>]*)/>', rf'<sheetPr\1><pageSetUpPr fitToPage="{fit}"/></sheetPr>', s, count=1)
    elif '<sheetPr' in s:
        s = s.replace('</sheetPr>', f'<pageSetUpPr fitToPage="{fit}"/></sheetPr>', 1)
    else:
        s = re.sub(r'(<worksheet[^>]*>)', rf'\1<sheetPr><pageSetUpPr fitToPage="{fit}"/></sheetPr>', s, count=1)
    b.setsx(sheet, s)
    rels_part = b.sheets[sheet].replace('worksheets/', 'worksheets/_rels/') + '.rels'
    if rels_part in b.parts:
        b.put(rels_part, re.sub(r'<Relationship\b[^>]*printerSettings[^>]*/>', '', b.text(rels_part)))


def find_docno(b, sheet):
    ws = load(b)[sheet]
    for row in ws.iter_rows():
        for c in row:
            if is_docno(c.value):
                return c.value.strip()
    # 이미 정리한 양식: 문서번호가 칸에서 바닥글로 옮겨져 있다. 다시 돌려도 바닥글을 잃지 않게 바닥글에서 찾는다
    m = re.search(r'<oddFooter>(.*?)</oddFooter>', b.sx(sheet), re.S)
    if m:
        t = re.sub(r'&amp;(?:"[^"]*"|\d+|[A-Z])', '', m.group(1))
        k = DOCNO.search(t)
        if k:
            return t[max(0, t.rfind('■', 0, k.start())):k.end()].strip()
    return None


def docno_rows(b, sheet):
    ws = load(b)[sheet]
    return [c.row for row in ws.iter_rows() for c in row if is_docno(c.value)]


def standardize(b, sheet, area, docno, hints=(), like=None):
    from form_style import trim_area, unify, raw_borders
    from content_rules import unify_fonts, examples, fit_cells, bold_rule
    pre = unify_fonts(b)
    main = any(isinstance(c.value, str) and re.sub(r'\s', '', c.value) in ('담당', '기술책임자') for c in load(b)[sheet][range_boundaries(area)[1]])
    pre += examples(b, sheet, area, fill=main)   # 예시 값은 서명란이 있는 첫 장에만, 날짜 형식은 모든 양식 시트에
    area0 = area
    area, old_r2 = trim_area(load(b)[sheet], area, raw_borders(b.sx(sheet), b.text('xl/styles.xml')))
    # 정렬·굵기는 글자 맞춤보다 먼저 (굵게·가운데로 바뀐 글이 나중에 칸을 넘지 않게)
    from layout_rules import align as _align
    pre += _align(b, sheet, area)
    pre += bold_rule(b, sheet, area)
    lay = Layout(b, sheet, area)
    lay.notes += pre
    if area != area0:
        lay.notes.append(f'표 아래 내용 없는 줄 {range_boundaries(area)[3] + 1}~{range_boundaries(area0)[3]}행을 인쇄 범위에서 뺌')
    lay.set_widths(like)
    wraps = fit_cells(lay)
    hints = sorted(set(hints) | set(docno_rows(b, sheet)))
    pages = lay.paginate(hints)
    lay.write(wraps, docno)
    b.print_area(sheet, area)
    lay.notes += unify(b, sheet, area, [e for _, e in pages[:-1]], old_r2=range_boundaries(area0)[3])
    from layout_rules import align, place
    lay.notes += align(b, sheet, area)     # 테두리 단계에서 바뀐 한 줄 머리 등 마무리 (대부분 바뀌는 것 없음)
    lay.notes += place(b, sheet, area)
    # 수식이 들어가게 줄을 늘린 뒤(place) 쪽이 넘치면: 줄 높이를 다시 읽어 쪽 나누기·테두리를 다시 한다
    for _ in range(2):
        ws2 = load(b)[sheet]
        hh = {r: (ws2.row_dimensions[r].height if ws2.row_dimensions[r].height is not None else lay.h0.get(r, 15)) for r in lay.h}
        if all(sum(hh[r] for r in range(a, e + 1)) <= PAGE_PT + 0.5 for a, e in pages):
            break
        lay.notes.append('수식 줄을 늘린 뒤 쪽이 넘쳐 쪽 나누기를 다시 함')
        lay.h = dict(hh); lay.h0 = dict(hh)
        pages = lay.paginate(hints)
        lay.write([], docno)
        b.print_area(sheet, area)
        lay.notes += unify(b, sheet, area, [e for _, e in pages[:-1]], old_r2=range_boundaries(area0)[3])
        lay.notes += place(b, sheet, area)
    return lay, pages
