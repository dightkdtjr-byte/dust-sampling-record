# 시험기록부의 글꼴·굵기·글자 맞춤·예시 값을 모든 양식에서 같은 기준으로 맞춘다.
#
#  글꼴   · 모든 시트(rawdata·계산과정·물질별 포함)의 모든 칸, 칸 안 일부 글자 서식, 메모, 글상자, 차트 글자를 맑은 고딕으로
#            (수식 글꼴 Cambria Math는 그대로)
#  굵기   · 굵게: 제목, 기본 정보 줄(시험항목·의뢰기관·측정대상·시료인수일·분석일자·시험방법·분석기기)에 적는 값 칸(빈 입력 칸 포함)
#          · 그 밖(항목명, 회색 머리 칸, 표, 설명)은 굵지 않게
#  글자   · 칸에 다 들어가지 않는 글은 띄어쓰기 자리에 줄바꿈을 직접 넣는다
#            (Excel은 한글을 글자 단위로도 줄바꿈해서, 자동 줄바꿈에 맡기면 단어 중간이 잘린다)
#          · 좁고 세로로 긴 칸(병합)에 안 들어가는 글은 90° 돌려 세로로 쓴다 ("Sample", "Field Blank" 등)
#          · 그 밖에 낱말 하나가 칸보다 길면 그 칸의 글자 크기를 줄인다 (MIN_PT까지)
#          · 날짜·숫자·수식 칸은 "셀에 맞춤"을 켠다: 값이 칸보다 길어도 ###이 아니라 작게 찍힌다
#  날짜   · 날짜 칸의 표시 형식을 yyyy.mm.dd로 (2000.00.00 꼴)
#  예시   · 기본 정보 입력 칸에 모든 양식 같은 예시 값을 넣는다 (이미 수식·글이 있는 칸은 그대로)
import re, datetime
from openpyxl.utils import get_column_letter as CL, range_boundaries
from tplkit import escape

FONT = '맑은 고딕'
MIN_PT = 8
FIT = 0.92                 # 글자 폭 추정이 틀려도 잘리지 않게 칸 안쪽 너비의 92%까지만 쓴다
LINE = 1.35                # 줄 높이 = 글자 크기 × LINE
DATE_FMT = 'yy". "mm". "dd".";;'   # 날짜는 26. 10. 21. 꼴, 끝에 점 (사용자 결정)
BOLD_ROWS = {'시험항목', '의뢰기관', '측정대상', '시료인수일', '시료채취일', '분석일자', '시험방법', '분석기기'}
# 예시 값: 사용자가 준 먼지 원본 기록(A16)의 값을 2027년 기준 날짜로 (인수·채취 3월 31일, 분석 다음 날 4월 1일)
EXAMPLE = {
    '의뢰기관': '수도권대기환경청 대기총량과',
    '측정대상': '가람산업(주) #A16',      # 지어낸 사업장명 (anonymize.py)
    '시료채취일': datetime.date(2027, 3, 31),
    '분석일자': datetime.date(2027, 4, 1),
    '시각': 17,
    '시험검사기간': 2,
    '허가배출기준': '8(12)',
    '시료명': '0331-GRS-#A16-P-1',
}
# OVERWRITE: 원본 기록을 양식으로 바꿀 때 True. 기본 정보 칸(의뢰기관·측정대상·날짜·시각·기간·서명)에 원본마다 다른 실제 값이
# 들어 있으면 표준 예시로 바꿔 모든 양식을 같게 한다. 시료명·허가배출기준·측정값 같은 물질별 예시는 원본 값을 둔다.
OVERWRITE = False
OVERWRITE_KEYS = {'의뢰기관', '측정대상', '시료채취일', '시료인수일', '분석일자', '시료인수 시각'}
# 시험검사기간은 물질마다 정해진 기간(먼지 2일, 염화수소 3일, VOCs 9일 …)이라 예시로 바꾸지 않고 원본 값을 숫자로만 고친다
PERIOD_FMT = '0"일"'
SIGN_NAMES = ('오 설 록 (인)', '오 설 록 (인)')   # 담당, 기술책임자 (예시 이름은 오설록으로 통일)
_norm = lambda s: re.sub(r'\s', '', str(s or ''))


# ───────── 글꼴 ─────────
def _keep_raw_fonts(b, st):
    """기기 자료 붙이는 시트(b.raw_sheets)의 칸은 원본 글꼴 그대로: 그 칸이 쓰는 서식을 복사해 원본 글꼴 사본을 가리키게 하고 칸을 사본으로 돌린다.
    글꼴 사본은 <keepfont>로 표시해 두어 글꼴 통일에서 빠지게 한다 (통일 뒤 <font>로 되돌림)"""
    raws = [sh for sh in getattr(b, 'raw_sheets', []) if sh in b.sheets]
    if not raws:
        return st
    fm = re.search(r'<fonts count="(\d+)"([^>]*)>(.*?)</fonts>', st, re.S)
    fonts = re.findall(r'<font\b[^>]*/>|<font\b[^>]*>.*?</font>', fm.group(3), re.S)
    cm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
    xfs = re.findall(r'<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>', cm.group(2), re.S)
    font_map, xf_map, new_fonts, new_xfs = {}, {}, [], []
    def clone_font(fid):
        if fid not in font_map:
            font_map[fid] = len(fonts) + len(new_fonts)
            new_fonts.append(fonts[fid].replace('<font', '<keepfont', 1).replace('</font>', '</keepfont>'))
        return font_map[fid]
    def clone_xf(i):
        if i in xf_map:
            return xf_map[i]
        x = xfs[i]; fid = int((re.search(r'fontId="(\d+)"', x) or [0, 0])[1])
        clone_font(fid)
        y = re.sub(r'fontId="\d+"', f'fontId="{font_map[fid]}"', x) if 'fontId=' in x else x.replace('<xf ', f'<xf fontId="{font_map[fid]}" ', 1)
        xf_map[i] = len(xfs) + len(new_xfs); new_xfs.append(y)
        return xf_map[i]
    for sh in raws:
        x = b.sx(sh)
        x2 = re.sub(r'(<c r="[A-Z]+\d+"[^>]*?\ss=")(\d+)(")', lambda m: m.group(1) + str(clone_xf(int(m.group(2)))) + m.group(3), x)
        x2 = re.sub(r'<c r="([A-Z]+\d+)"(?![^>]*\ss=")', lambda m: f'<c r="{m.group(1)}" s="{clone_xf(0)}"', x2)   # 서식 번호가 없는 칸 = 0번 서식
        x2 = re.sub(r'(<row\b[^>]*?\ss=")(\d+)(")', lambda m: m.group(1) + str(clone_xf(int(m.group(2)))) + m.group(3), x2)
        x2 = re.sub(r'(<col\b[^>]*?\sstyle=")(\d+)(")', lambda m: m.group(1) + str(clone_xf(int(m.group(2)))) + m.group(3), x2)   # 열 기본 서식은 style="N"
        x2 = re.sub(r'(<phoneticPr\b[^>]*?\sfontId=")(\d+)(")', lambda m: m.group(1) + str(clone_font(int(m.group(2)))) + m.group(3), x2)   # 윗주 글꼴도 원본대로
        if x2 != x:
            b.setsx(sh, x2)
    if new_xfs or new_fonts:
        st = st.replace(fm.group(0), f'<fonts count="{len(fonts) + len(new_fonts)}"{fm.group(2)}>{fm.group(3)}{"".join(new_fonts)}</fonts>')
        cm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
        st = st.replace(cm.group(0), f'<cellXfs count="{len(xfs) + len(new_xfs)}">{cm.group(2)}{"".join(new_xfs)}</cellXfs>')
    return st


def unify_fonts(b):
    if getattr(b, '_fonts_done', False):
        return []
    b._fonts_done = True
    notes = []
    st = b.text('xl/styles.xml')
    names = set(re.findall(r'<name val="([^"]+)"/>', st))
    def fix_font(m):
        f = m.group(0)
        f = re.sub(r'<name val="[^"]*"/>', f'<name val="{FONT}"/>', f)
        f = re.sub(r'<scheme val="[^"]*"/>', '', f)
        f = re.sub(r'<family val="\d+"/>', '<family val="3"/>', f)
        if '<charset' in f:
            f = re.sub(r'<charset val="\d+"/>', '<charset val="129"/>', f)
        else:
            f = f.replace(f'<name val="{FONT}"/>', f'<name val="{FONT}"/><charset val="129"/>')
        return f
    st = _keep_raw_fonts(b, st)
    st = re.sub(r'<font\b[^>]*>.*?</font>', fix_font, st, flags=re.S)
    st = st.replace('<keepfont ', '<font ').replace('<keepfont>', '<font>').replace('</keepfont>', '</font>')
    b.put('xl/styles.xml', st)
    if names - {FONT}:
        notes.append('칸 글꼴 ' + ', '.join(sorted(names - {FONT})) + f' → {FONT}')
    # 칸 안 일부 글자에 따로 지정된 글꼴(서식 있는 텍스트)과 메모의 글꼴
    rich = set()
    for p in [p for p in b.parts if re.match(r'xl/(sharedStrings|comments\d*|worksheets/sheet\d+)\.xml$', p)]:
        x = b.text(p)
        rich |= set(re.findall(r'<rFont val="([^"]+)"/>', x)) - {FONT}
        y = re.sub(r'<rFont val="[^"]*"/>', f'<rFont val="{FONT}"/>', x)
        y = re.sub(r'<scheme val="[^"]*"/>', '', y) if y != x else y
        if y != x:
            b.put(p, y)
    for p in [p for p in b.parts if re.match(r'xl/drawings/vmlDrawing\d+\.vml$', p)]:
        x = b.text(p)
        y = re.sub(r'(face|font-family)(=|:)"?[^";>]*"?', lambda m: f'{m.group(1)}{m.group(2)}"{FONT}"', x)
        if y != x:
            b.put(p, y)
    if rich:
        notes.append('일부 글자·메모 글꼴 ' + ', '.join(sorted(rich)) + f' → {FONT}')
    n = 0
    for p in [p for p in b.parts if re.match(r'xl/(drawings/drawing|charts/chart)\d+\.xml$', p)]:
        x = b.text(p)
        y = re.sub(r'<a:(latin|ea|cs) typeface="(?!Cambria Math)[^"]*"([^>]*)/>', lambda m: f'<a:{m.group(1)} typeface="{FONT}"/>', x)
        if y != x:
            b.put(p, y); n += 1
    if n:
        notes.append(f'글상자·차트 {n}개 글꼴 → {FONT}')
    return notes


# ───────── 예시 값·날짜 형식 ─────────
def _serial(d):
    return (d - datetime.date(1899, 12, 30)).days


def examples(b, sheet, area, fill=True):
    from std import load
    from form_style import Styles, _set_styles, _cell_style
    ws = load(b)[sheet]
    c1, r1, c2, r2 = range_boundaries(area)
    M = {}
    for g in ws.merged_cells.ranges:
        for r in range(g.min_row, g.max_row + 1):
            for c in range(g.min_col, g.max_col + 1):
                M[(r, c)] = (g.min_col, g.min_row, g.max_col, g.max_row)
    notes = []
    S = Styles(b)
    fmt_cache = {}

    def put(r, c, val, why):
        cell = ws.cell(r, c)
        if type(cell).__name__ == 'MergedCell':
            return
        cur = cell.value
        if why == '시험검사기간' and cur not in (None, ''):
            # 원본 기간 유지: 날짜로 적힌 값(1900-01-04 = 4일)·「4일」 글자 → 숫자 + 「0"일"」 표시
            n = cur.day if isinstance(cur, (datetime.date, datetime.datetime)) and cur.year == 1900 and cur.month == 1 else None
            if n is None and isinstance(cur, (int, float)) and not isinstance(cur, bool):
                n = int(cur)
            if n is None and isinstance(cur, str):
                m = re.fullmatch(r'\s*(\d+)\s*일?\s*', cur)
                n = int(m.group(1)) if m else None
            if n is None:
                return                                       # 「현장측정」 같은 글자는 그대로
            ref = f'{CL(c)}{r}'
            b.setv(sheet, ref, n, style=b.style_with_format(_cell_style(b.sx(sheet), ref, None, {}, c), PERIOD_FMT))
            notes.append(f'{ref} {why} = {n} (원본 기간, 표시 형식 {PERIOD_FMT})')
            return
        if cur not in (None, ''):
            if not (OVERWRITE and why in OVERWRITE_KEYS) or (isinstance(cur, str) and (cur.startswith('=') or '현장' in cur)):
                return
            if cur == val or (isinstance(val, datetime.date) and isinstance(cur, datetime.datetime) and cur.date() == val):
                return
        ref = f'{CL(c)}{r}'
        if why == '시험검사기간' and 'd' in (cell.number_format or '').replace('"일"', ''):
            # 날짜로 적혀 있던 기간(1900-01-02 = 2일)을 숫자로
            b.setv(sheet, ref, val, style=b.style_with_format(_cell_style(b.sx(sheet), ref, None, {}, c), PERIOD_FMT))
            notes.append(f'{ref} {why} = {val} (표시 형식 {PERIOD_FMT})')
            return
        if isinstance(val, datetime.date):
            b.setv(sheet, ref, _serial(val))
        else:
            b.setv(sheet, ref, val)
        notes.append(f'{ref} {why} = {val}')

    def right_of(r, c):   # 칸(병합 포함) 바로 오른쪽 칸
        z = M.get((r, c), (c, r, c, r))[2]
        return z + 1

    def sample_name(r, c):
        # 시료명 표 첫 줄의 시료명 칸. 다른 시트에서 끌어오는 수식이면 그 원래 칸에 넣는다
        a, top, z, bot = M.get((r, c), (c, r, c, r))
        rr = bot + 1
        for cc in range(a, z + 1):
            cell = ws.cell(rr, cc)
            if type(cell).__name__ == 'MergedCell':
                continue
            v = cell.value
            if isinstance(v, str) and v.startswith('='):
                m = re.search(r"=IF\((?:'([^']+)'|([^!'\s(]+))!\$?([A-Z]+)\$?(\d+)=\"\"", v)
                if m:
                    src = m.group(1) or m.group(2); ref = f'{m.group(3)}{m.group(4)}'
                    if src not in b.sheets:
                        return
                    # 같은 시트 안에서 수식을 따라가 실제 입력 칸을 찾는다 (예: A9 = A3&"-1" → A3)
                    sw = load(b)[src]; name = EXAMPLE['시료명']
                    for _ in range(5):
                        fv = sw[ref].value
                        if not (isinstance(fv, str) and fv.startswith('=')):
                            break
                        k = re.search(r'=(?:IF\(\$?([A-Z]+)\$?(\d+)=""\s*,\s*""\s*,\s*)?\$?([A-Z]+)\$?(\d+)((?:&"[^"]*")*)', fv)
                        if not k:
                            return
                        for tail in re.findall(r'&"([^"]*)"', k.group(5) or ''):
                            if name.endswith(tail):
                                name = name[:len(name) - len(tail)]
                        ref = f'{k.group(3)}{k.group(4)}'
                    if sw[ref].value in (None, ''):
                        b.setv(src, ref, name)
                        notes.append(f'{src}!{ref} 시료명 = {name} ({CL(cc)}{rr}에 {EXAMPLE["시료명"]}로 나옴)')
                return
            if v is None:
                put(rr, cc, EXAMPLE['시료명'], '시료명'); return
            # 세로 머리글(흡수액 등)은 건너뛴다

    if fill:
        # 서명란 이름
        signs = [c for c in range(c1, c2 + 1) if _norm(ws.cell(r1, c).value) in ('담당', '기술책임자')]
        for c, name in zip(signs, SIGN_NAMES):
            cell = ws.cell(r1 + 1, c)
            if type(cell).__name__ != 'MergedCell' and (_norm(cell.value) in ('', '(인)') or (OVERWRITE and not str(cell.value).startswith('=') and _norm(cell.value) != _norm(name))):
                b.setv(sheet, f'{CL(c)}{r1 + 1}', name)
                notes.append(f'{CL(c)}{r1 + 1} 서명란 = {name}')
    for r in (range(r1 + 2, r2 + 1) if fill else ()):
        for c in range(c1, c2 + 1):
            v = ws.cell(r, c).value
            k = _norm(v)
            if not k or type(ws.cell(r, c)).__name__ == 'MergedCell':
                continue
            if k in ('의뢰기관', '측정대상', '분석일자', '시료채취일', '시료인수일', '시험검사기간'):
                t = right_of(r, c)
                if t <= c2:
                    put(r, t, EXAMPLE['시료채취일'] if k == '시료인수일' else EXAMPLE[k], k)
            if k == '시' and c > c1:
                put(r, c - 1, EXAMPLE['시각'], '시료인수 시각')
            if k == '허가배출기준' and v.strip() == str(v).strip() and '\n' not in str(v):
                t = right_of(r, c)
                if t <= c2:
                    put(r, t, EXAMPLE['허가배출기준'], '허가배출기준')
            if k == '시료명':
                sample_name(r, c)
    # 날짜 칸 표시 형식
    s_xml = b.sx(sheet)
    new = {}
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            f = cell.number_format or ''
            if type(cell).__name__ == 'MergedCell' or f == DATE_FMT:
                continue
            if re.search(r'(^|[^"])(yy|mm-dd|m/d|d/m)', f) and 'h' not in f.lower() and f != DATE_FMT:
                st = _cell_style(s_xml, f'{CL(c)}{r}', None, {}, c)
                if st not in fmt_cache:
                    fmt_cache[st] = b.style_with_format(st, DATE_FMT)
                new[(r, c)] = fmt_cache[st]
    if new:
        _set_styles(b, sheet, new)
        notes.append(f'날짜 칸 {len(new)}개 표시 형식 → {DATE_FMT}')
    return notes


# ───────── 굵기 ─────────
def bold_rule(b, sheet, area):
    from std import load
    from form_style import Styles, _set_styles, _cell_style
    import layout_rules as LR
    ws = load(b)[sheet]
    c1, r1, c2, r2 = range_boundaries(area)
    secs = LR._sections(ws, c1, r1, r2)
    name = {}
    for a, e, n in secs:
        for r in range(a, e + 1):
            name[r] = n
    M = {}
    for g in ws.merged_cells.ranges:
        M[(g.min_row, g.min_col)] = (g.min_col, g.min_row, g.max_col, g.max_row)
    S = Styles(b); s_xml = b.sx(sheet)
    new = {}
    for r in range(r1, r2 + 1):
        lab_end = M.get((r, c1 + 1), (c1 + 1, r, c1 + 1, r))[2]
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            if type(cell).__name__ == 'MergedCell':
                continue
            if r == r1 and c == c1:
                want = True                                  # 제목
            elif r < r1 + 2:
                want = False                                 # 서명란
            elif name.get(r) in BOLD_ROWS and c > lab_end and not LR._gray(cell) \
                    and not (c > lab_end + 1 and isinstance(cell.value, str) and len(_norm(cell.value)) <= 3 and not cell.value.startswith('=')):
                want = True                                  # 기본 정보 값 칸 ("시" 같은 단위 칸 빼고)
            else:
                want = False
            if cell.value is None and not want:
                continue
            if bool(cell.font.b) != want:
                st = _cell_style(s_xml, f'{CL(c)}{r}', None, {}, c)
                new[(r, c)] = S.with_font(st, bold=want)
    if new:
        _set_styles(b, sheet, new)
        return [f'굵기 {len(new)}칸 맞춤 (제목·기본 정보 값만 굵게)']
    return []


# ───────── 글자 맞춤 ─────────
# 띄어쓰기 없는 한글 복합어를 나눌 수 있는 자리: 뒤쪽이 이 낱말로 시작하는 곳 (방법|검출한계, 현장바탕|시료용액의)
WORD_PARTS = ('시험기준', '시료용액', '검출한계', '정량한계', '한계', '바탕시료', '시료', '용액', '농도', '부피', '질량', '결과값', '결과', '면적',
              '배수', '자료', '기간', '조건', '기준', '물질', '시험', '채취', '측정', '분석', '표준', '평균', '최종', '전체',
              '산소', '흡수액', '희석', '온도', '압력', '유량', '시간', '데이터', '작성', '검정', '곡선')


def _pieces(w):
    """긴 낱말을 나눌 수 있는 조각으로: 영문 이름은 "-" 뒤·"(" 앞, 한글 복합어는 WORD_PARTS 앞"""
    if not re.search(r'[가-힣]', w):
        return re.findall(r'[^-(]*-|\(?[^-(]+', w)
    # 긴 낱말이 맞는 자리를 먼저 잡고, 그 낱말 안쪽에서는 자르지 않는다 (방법|검출한계, 공정|시험기준)
    cuts, inside_until = [], 0
    for i in range(2, len(w) - 1):
        if i < inside_until or not re.match(r'[가-힣]', w[i - 1]):
            continue
        hit = [p for p in WORD_PARTS if w.startswith(p, i)]
        if hit:
            cuts.append(i); inside_until = i + max(len(p) for p in hit)
    out, prev = [], 0
    for i in cuts:
        if i - prev >= 2:
            out.append(w[prev:i]); prev = i
    out.append(w[prev:])
    return out


def _keep_parens(words, inner, size, bold, measure):
    """괄호 안 낱말들은 한 덩어리로 (예: "(정전위 전해법)"이 "(정전위" / "전해법)"으로 갈라지지 않게). 한 줄에 안 들어가면 그대로"""
    out, buf, depth = [], [], 0
    for w in words:
        if depth > 0:
            buf.append(w)
        elif '(' in w and w.count('(') > w.count(')'):
            buf = [w]
        else:
            out.append(w); continue
        depth = sum(x.count('(') - x.count(')') for x in buf)
        if depth <= 0:
            g = ' '.join(buf)
            out += [g] if measure(g, size, bold) <= inner else [buf[0]] + _keep_parens(buf[1:], inner, size, bold, measure)   # 바깥 괄호가 길면 안쪽 괄호만
            buf, depth = [], 0
    return out + buf


def split_lines(text, inner, size, bold, measure):
    """띄어쓰기 자리에서만 나눠 inner(px)에 들어가게. 낱말 하나가 넘치면 None"""
    out = []
    for para in text.split('\n'):
        words = _keep_parens(para.split(' '), inner, size, bold, measure)
        # 띄어쓰기 없이 긴 영문 이름(d12-Benzo(a)pyrene 등)은 "-" 뒤, "(" 앞에서도 나눌 수 있게
        if any(measure(w, size, bold) > inner for w in words):
            words = [p for w in words for p in (_pieces(w) if measure(w, size, bold) > inner else [w])]
            return _join_parts(words, inner, size, bold, measure, out, text)
        cur = ''
        for w in words:
            cand = (cur + ' ' + w) if cur else w
            if measure(cand, size, bold) <= inner:
                cur = cand
            else:
                if measure(w, size, bold) > inner:
                    return None
                if cur:
                    out.append(cur)
                cur = w
        out.append(cur)
    return out


def _join_parts(parts, inner, size, bold, measure, out, text):
    # 쪼갠 조각을 이어 붙이되, 원래 띄어쓰기가 있던 자리만 공백을 넣는다
    rest = text.split('\n')[len(out)] if len(out) < len(text.split('\n')) else ''
    pos = 0; cur = ''; lines = list(out)
    for p in parts:
        i = rest.find(p, pos)
        sep = ' ' if i > pos and rest[pos:i].strip() == '' and pos > 0 else ''
        pos = i + len(p) if i >= 0 else pos
        cand = cur + (sep if cur else '') + p
        if measure(cand, size, bold) <= inner:
            cur = cand
        else:
            if measure(p, size, bold) > inner:
                return None
            if cur:
                lines.append(cur)
            cur = p
    lines.append(cur)
    # 남은 문단은 원래 방식으로
    remain = '\n'.join(text.split('\n')[len(out) + 1:])
    if remain:
        more = split_lines(remain, inner, size, bold, measure)
        if more is None:
            return None
        lines += more
    return lines


ENDINGS = ('를', '을', '이', '가', '는', '은', '의', '에', '에서', '으로', '로', '와', '과', '도', '만', '한다', '하다', '한', '하여', '된다', '함', '됨', '임')


def join_breaks(v):
    """한글 사이 줄바꿈: 뒤 조각이 조사·어미(를·을·한다…)면 앞 낱말에 붙이고(원본 "이\n를", "사용\n한다."), 아니면 띄어쓰기로
    (v2.3.2 3차 재검증: "표준산소적용\n총 Hg"가 "적용총"으로 붙던 것)"""
    def rep(m):
        nxt = re.match(r'[가-힣]+', v[m.end():]).group(0)
        return '' if nxt in ENDINGS else ' '
    return re.sub(r'(?<=[가-힣])\n(?=[가-힣])', rep, v)


def fit_cells(lay):
    """Layout의 열 너비·줄 높이로 글자가 칸에 들어가게 한다. 줄바꿈을 켜야 하는 칸 목록을 돌려준다."""
    from std import px, text_px, is_docno
    from form_style import Styles, _set_styles, _cell_style
    b, sheet, ws = lay.b, lay.sheet, lay.ws
    S = Styles(b)
    measure = lambda t, sz, bold: text_px(t, sz, bold, False)
    wraps, size_fix, shrink, rotate = [], {}, {}, {}
    lay.tight = getattr(lay, 'tight', set())
    s_xml = b.sx(sheet)
    for r in range(lay.r1, lay.r2 + 1):
        for c in range(lay.c1, lay.c2 + 1):
            cell = ws.cell(r, c)
            v = cell.value
            if type(cell).__name__ == 'MergedCell' or v is None or is_docno(v):
                continue                 # 문서번호 칸은 바닥글로 옮겨 지우므로 높이를 잡지 않는다 (전에는 빈 띠로 남음)
            # 다른 시트의 글자 칸을 그대로 보여 주는 수식(='시험기록부 (H2O2)'!G30:H30): 그 글자로 높이를 잡는다
            # (전에는 수식이라 건너뛰어 암모니아 BA·전체 시트의 제조방법 글자가 위아래로 잘림). 칸 값(수식)은 바꾸지 않음
            a, top, z, bot = lay.box(r, c)
            z = min(z, lay.c2)
            inner = (sum(px(lay.w[k]) for k in range(a, z + 1)) - 6) * FIT
            is_ref = False
            if isinstance(v, str) and v.startswith('='):
                m_ = re.fullmatch(r"=(?:'([^']+)'|([^'!=]+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?[A-Z]{1,3}\$?\d+)?", v)
                s2 = m_ and (m_.group(1) or m_.group(2))
                if s2 and s2 in ws.parent.sheetnames:
                    tv = ws.parent[s2][f'{m_.group(3)}{m_.group(4)}'].value
                    # 줄글(띄어쓰기·줄바꿈 있음)이 칸보다 길 때만 그 글자로 줄 높이를 잡는다. 시료명 같은 한 덩어리나 칸에 들어가는 글자는
                    # 다른 수식 칸처럼 "셀에 맞춤" (v2.3.2 재검증: 시료명 칸 28개의 셀에 맞춤이 빠져 양끝이 잘렸음)
                    if isinstance(tv, str) and tv.strip() and not tv.startswith('=') and re.search(r'[ \n]', tv.strip()):
                        sz_ = cell.font.sz or 11; bd_ = bool(cell.font.b)
                        lines_ = split_lines(' '.join(join_breaks(tv).split()), inner, sz_, bd_, measure) or tv.split('\n')
                        avail_ = sum(lay.h[k] for k in range(top, bot + 1))
                        # 한 줄이 칸보다 길거나, 칸 너비로 나눈 줄 수가 칸 높이에 안 들어가면 그 글자로 줄 높이를 잡음 (암모니아 BA·전체 제조방법 7줄)
                        if any(measure(t, sz_, bd_) > inner for t in tv.split('\n')) or len(lines_) * sz_ * LINE + 4 > avail_ + 0.5:
                            v = tv; is_ref = True
            avail = sum(lay.h[k] for k in range(top, bot + 1))
            ref = f'{CL(c)}{r}'
            if not is_ref and (not isinstance(v, str) or v.startswith('=')):
                # 날짜·숫자·수식: 셀에 맞춤 (### 대신 작게)
                # 단, 글자 결과가 옆 빈칸으로 넘쳐 보일 수 있는 왼쪽 정렬 수식 칸(표시 형식이 일반)은 줄이지 않는다
                text_spill = (isinstance(v, str) and (cell.number_format or 'General') == 'General' and a == z and top == bot
                              and c < lay.c2 and cell.alignment.horizontal in (None, 'general', 'left')
                              and ws.cell(r, c + 1).value is None and (r, c + 1) not in lay.merge)
                if text_spill and cell.alignment.shrink_to_fit:
                    lay.notes.append(f'!! {ref} 넘쳐 보여야 할 칸에 셀에 맞춤이 켜져 있음')
                if not text_spill and not cell.alignment.shrink_to_fit and not cell.alignment.wrap_text:
                    shrink[(r, c)] = True
                elif (cell.alignment.wrap_text and not cell.alignment.shrink_to_fit and (cell.number_format or 'General') not in ('General', '@')
                      and re.fullmatch(r'[#0.,?_ )\-]+', (cell.number_format or '').split(';')[0])):
                    shrink[(r, c)] = True      # 숫자 형식 칸은 줄바꿈이 소용없어 ### 대신 셀에 맞춤 (황화수소 농도 K21)
                continue
            if not v.strip():
                continue
            size = cell.font.sz or 11; bold = bool(cell.font.b)
            hpx = avail * 96 / 72
            if cell.alignment.text_rotation in (90, 180, 255):
                one = ' '.join(v.split())
                if measure(one, size, bold) > (hpx - 6) * FIT:
                    lay.notes.append(f'!! {ref} "{v[:12]}" 세로로 써도 칸 높이보다 김')
                continue
            spill = (a == z and top == bot and c < lay.c2 and cell.alignment.horizontal in (None, 'general', 'left')
                     and not cell.alignment.wrap_text and ws.cell(r, c + 1).value is None and (r, c + 1) not in lay.merge)
            lines = v.split('\n')
            if all(measure(t, size, bold) <= inner for t in lines):
                need = len(lines)
            elif spill and len(lines) == 1:
                continue
            else:
                new_size = size
                v = join_breaks(v)     # 낱말 가운데의 줄바꿈("이\n를", "사용\n한다")은 이어 붙이고, 낱말 사이 줄바꿈은 띄어쓰기로 바꿔 다시 나눔
                got = split_lines(v, inner, new_size, bold, measure)
                one = ' '.join(v.split())
                if got is None and top < bot and hpx > inner * 2 and measure(one, size, bold) <= (hpx - 6) * FIT and not is_ref:
                    rotate[(r, c)] = True
                    if one != cell.value and not is_ref:      # 원래 값과 견줌 (줄바꿈이 남아 줄바꿈 꺼진 세로 칸에서 낱말이 붙던 것)
                        b.setv(sheet, ref, one)
                    lay.notes.append(f'{ref} "{one[:12]}" 좁고 긴 칸이라 90° 돌려 세로로')
                    continue
                while got is None and new_size > MIN_PT:
                    new_size -= 0.5
                    got = split_lines(v, inner, new_size, bold, measure)
                if got is None:
                    lay.notes.append(f'!! {ref} "{v[:12]}" {MIN_PT}pt로도 안 들어감')
                    continue
                if new_size != size:
                    size_fix[(r, c)] = new_size
                    lay.notes.append(f'{ref} "{v[:12].strip()}" 글자 {size:g}→{new_size:g}pt')
                    size = new_size
                newv = '\n'.join(got)
                if newv != cell.value and not is_ref:
                    b.setv(sheet, ref, newv)
                    lay.notes.append(f'{ref} "{v[:12].strip()}" 띄어쓰기 자리에서 {len(got)}줄로')
                need = len(got)
            if need > 1 and not cell.alignment.wrap_text:
                wraps.append(ref)
            want = need * size * LINE + 4
            if want >= avail - 3:
                lay.tight |= set(range(top, bot + 1))      # 글자가 꽉 찬 줄: 쪽 맞춤에서 줄이지 않는다
            if want > avail + 0.5:
                lay.h[bot] = round(lay.h[bot] + want - avail, 2)
                lay.notes.append(f'{ref} {need}줄이 들어가게 {bot}행 +{want - avail:.1f}pt')
    s_xml = b.sx(sheet)
    new = {}
    for (r, c), sz in size_fix.items():
        new[(r, c)] = S.with_font(_cell_style(s_xml, f'{CL(c)}{r}', None, {}, c), size=sz)
    for (r, c) in rotate:
        new[(r, c)] = S.with_rotation(_cell_style(s_xml, f'{CL(c)}{r}', None, {}, c), 90)
    for (r, c) in shrink:
        new[(r, c)] = S.with_shrink(new.get((r, c)) or _cell_style(s_xml, f'{CL(c)}{r}', None, {}, c))
    if new:
        _set_styles(b, sheet, new)
    if shrink:
        lay.notes.append(f'날짜·숫자·수식 칸 {len(shrink)}개 "셀에 맞춤" 켬')
    return wraps


# ───────── 계산·자료 시트 ─────────
def tidy_other(b, sheet):
    """기록부가 아닌 시트(계산과정·rawdata·기기 자료): 날짜 표시 형식 yyyy.mm.dd, 숫자·수식 칸 셀에 맞춤(### 방지)."""
    from std import load
    from form_style import Styles, _set_styles, _cell_style
    ws = load(b)[sheet]
    if ws.max_row < 1:
        return []
    area = f'A1:{CL(max(ws.max_column, 1))}{max(ws.max_row, 1)}'
    notes = examples(b, sheet, area, fill=False)
    ws = load(b)[sheet]
    S = Styles(b); s_xml = b.sx(sheet); new = {}
    from std import text_px
    M = {(g.min_row, g.min_col): (g.min_col, g.max_col) for g in ws.merged_cells.ranges}
    inside = {(r, c) for g in ws.merged_cells.ranges for r in range(g.min_row, g.max_row + 1) for c in range(g.min_col, g.max_col + 1)}
    wpx = lambda c: int((ws.column_dimensions[CL(c)].width or ws.sheet_format.defaultColWidth or 8.43) * 8)
    ntext = 0
    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if v is None or type(cell).__name__ == 'MergedCell':
                continue
            if cell.alignment.shrink_to_fit or cell.alignment.wrap_text:
                continue
            if isinstance(v, str) and not v.startswith('='):
                # 글자 칸: 칸(병합 칸)보다 길고 옆 칸이 차 있거나 병합 칸이라 넘쳐 보일 수 없으면 셀에 맞춤 (잘려 찍히지 않게, v2.3.2 재검증:
                # PAHs 계산과정 'Injection Concentration (ng/ml)' 머리글·회수율 표 시료명이 잘림)
                a, z = M.get((cell.row, cell.column), (cell.column, cell.column))
                inner = sum(wpx(k) for k in range(a, z + 1)) - 6
                longest = max(text_px(t, cell.font.sz or 11, bool(cell.font.b), False) for t in v.split('\n'))
                blocked = a != z or ws.cell(cell.row, z + 1).value is not None or (cell.row, z + 1) in inside or z >= ws.max_column
                if longest > inner and blocked:
                    new[(cell.row, cell.column)] = S.with_shrink(_cell_style(s_xml, cell.coordinate, None, {}, cell.column)); ntext += 1
                continue
            new[(cell.row, cell.column)] = S.with_shrink(_cell_style(s_xml, cell.coordinate, None, {}, cell.column))
    if new:
        _set_styles(b, sheet, new)
        notes.append(f'숫자·수식 칸 {len(new) - ntext}개' + (f', 칸보다 긴 글자 칸 {ntext}개' if ntext else '') + ' 셀에 맞춤')
    return notes


def wrap_errors(b, sheet, refs):
    """원본을 다시 계산했을 때 오류(#REF!, #DIV/0! 등)가 나는 수식을 IFERROR(…,"")로 감싸 빈칸으로 보이게"""
    s = b.sx(sheet); n = 0
    for ref in refs:
        # <f ca="1"> 처럼 속성이 붙은 수식(INDIRECT 등)도. 남아 있던 오류 표시값(t="e", <v>#REF!</v>)은 지운다
        m = re.search(rf'(<c r="{ref}"[^>]*?)(/?)>(?:<f([^>]*)>([^<]*)</f>)(<v>[^<]*</v>)?', s)
        if not m or m.group(2) or m.group(4).startswith('IFERROR('):
            continue
        head = re.sub(r'\s+t="e"', '', m.group(1))
        s = s[:m.start()] + head + '>' + f'<f{m.group(3)}>IFERROR({m.group(4)},"")</f>' + s[m.end():]
        n += 1
    b.setsx(sheet, s)
    return n
