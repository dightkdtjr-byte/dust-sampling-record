# 시험기록부 원본 기록(xlsx/xlsm)을 모두 같은 기준으로 양식화한다. 양식마다 코드를 따로 쓰지 않는 공통 실행기.
#   python3 -I tools/labform/run_all.py <원본 폴더(하위 폴더 포함)> <결과 폴더>
# 파일마다:
#   · A1에 "시험기록부"가 있는 보이는 시트 = 기록부 양식 → std.standardize (8가지 기준 + 예시 값)
#     본문 범위: 오른쪽 끝은 서명란 끝 열, 없으면 문서번호 칸의 열, 그것도 없으면 첫 기록부와 같은 열. 아래 끝은 인쇄 범위(없으면 마지막 줄)
#   · 나머지 시트(계산과정·rawdata 등) → 글꼴·바닥글(문서번호)·여백만
#   · 시험기한 수식의 DAY() 버그를 고친다 (기간을 날짜로 적고 DAY()로 꺼내면 31일을 넘을 때 틀린다)
#   · 기본 정보 칸(의뢰기관·측정대상·날짜·시각·기간·서명)은 표준 예시로 바꾼다 (content_rules.OVERWRITE)
#   · 원본을 LibreOffice로 다시 계산해 오류(#REF!·#DIV/0! 등)가 나는 수식은 IFERROR(…,"")로 감싼다 (빈 줄의 INDIRECT, 빈 자료의 AVERAGE 등)
#   · 계산·자료 시트도 날짜 yyyy.mm.dd, 숫자·수식 칸 셀에 맞춤
import sys, os, re, glob, warnings
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
warnings.filterwarnings('ignore')
from openpyxl.utils import get_column_letter as CL, range_boundaries
from tplkit import Book
import content_rules as CR
import subprocess, shutil, tempfile, openpyxl
from std import standardize, page_setup, find_docno, load, is_docno

DEFAULT_DOCNO = '■ MAMO-QP-14-01'
SRC, DST = sys.argv[1], sys.argv[2]
os.makedirs(DST, exist_ok=True)
CR.OVERWRITE = True


_TITLES = {}


def fix_titles(b, sheets):
    import names as NM
    if not _TITLES:
        _TITLES.update(NM.official_titles(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'work', 'ref_zip')) or {'_': ''})
    n = 0
    for sh in sheets:
        ws = b.wb[sh]
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and not v.startswith('=') and re.search(r'ES\s*\d{5}\.\w', v):
                    nv = NM.fix_method(NM.rename_text(v), _TITLES)
                    if nv != v:
                        b.setv(sh, c.coordinate, nv); c.value = nv; n += 1
    return n


def item_name(path):
    n = os.path.splitext(os.path.basename(path))[0]
    m = re.search(r'시험기록부_([^_]+)', n)
    return (m.group(1) if m else n).strip()


def is_form(ws):
    return ws.sheet_state == 'visible' and '시험기록부' in str(ws['A1'].value or '').replace(' ', '')


def body_area(ws, first_c2=None):
    pa = ws.print_area
    pa = pa[0] if isinstance(pa, (list, tuple)) else pa
    if pa:
        c1, r1, c2, r2 = range_boundaries(pa.split('!')[-1].replace('$', ''))
    else:
        c1, r1, c2, r2 = 1, 1, ws.max_column, ws.max_row
    M = {}
    for g in ws.merged_cells.ranges:
        M[(g.min_row, g.min_col)] = g.max_col
    sign = [M.get((1, c), c) for c in range(1, 40) if re.sub(r'\s', '', str(ws.cell(1, c).value or '')) in ('담당', '기술책임자')]
    doc_c = [c.column for row in ws.iter_rows() for c in row if is_docno(c.value)]
    if sign:
        c2 = max(sign)
    elif doc_c:
        c2 = max(doc_c)
    elif first_c2:
        c2 = first_c2
    # 아래 끝: 인쇄 범위가 없으면 내용이 있는 마지막 줄
    if not pa:
        r2 = max((c.row for row in ws.iter_rows() for c in row if c.value is not None and c.column <= c2), default=r2)
    return f'A1:{CL(c2)}{r2}', c2


def fix_due(b, sheet):
    s = b.sx(sheet); n = 0
    def fx(m):
        nonlocal n
        f = m.group(0)
        if 'WORKDAY' not in f:
            return f
        g = re.sub(r'DAY\((\$?[A-Z]+\$?\d+)\s*-\s*1\)', r'(\1-1)', f)
        g = re.sub(r'DAY\((\$?[A-Z]+\$?\d+)\)', r'\1', g)
        if g != f:
            n += 1
        return g
    s = re.sub(r'<f\b[^>]*>[^<]*</f>', fx, s)
    b.setsx(sheet, s)
    return n


ERR = ('#REF!', '#DIV/0!', '#VALUE!', '#N/A', '#NAME?', '#NUM!', '#NULL!')


def error_cells(path):
    """원본을 LibreOffice로 강제 재계산해 오류 값이 나는 칸: {시트: [칸]}"""
    tmp = tempfile.mkdtemp(dir=os.path.join(os.path.dirname(DST.rstrip('/')) or '.', ''))
    ext = os.path.splitext(path)[1]
    shutil.copy(path, os.path.join(tmp, 'x' + ext))
    subprocess.run([os.path.join(os.path.dirname(os.path.abspath(__file__)), 'lo.sh'), tmp], capture_output=True, timeout=400)
    out = {}
    calc = os.path.join(tmp, 'lo', 'x.xlsx')
    if os.path.exists(calc):
        wb = openpyxl.load_workbook(calc, data_only=True)
        for ws in wb.worksheets:
            refs = [c.coordinate for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.strip() in ERR]
            if refs:
                out[ws.title] = refs
    shutil.rmtree(tmp, ignore_errors=True)
    return out


from raw_layout import is_raw_paste


def run(path):
    errs = error_cells(path)
    b = Book(path)
    wb = b.wb
    forms, others, raws = [], [], []
    first_c2 = None
    for ws in wb.worksheets:
        if is_form(ws):
            area, c2 = body_area(ws, first_c2)
            first_c2 = first_c2 or c2
            forms.append((ws.title, area))
        elif ws.sheet_state == 'visible':
            if is_raw_paste(ws):
                raws.append(ws.title)       # 기기 자료를 그대로 붙여 넣는 시트: 칸·서식·너비·높이·그림·인쇄 설정 모두 원본 그대로 (익명화만)
            else:
                others.append(ws.title)
    if not forms:
        return None, ['기록부 시트 없음']
    log = [f'기기 자료 붙이는 시트 (손대지 않음): {raws}'] if raws else []
    b.raw_sheets = raws
    for sheet, refs in errs.items():
        if sheet in b.sheets:
            b.unshare(sheet)
            k = CR.wrap_errors(b, sheet, refs)
            if k:
                log.append(f'{sheet}: 오류 나는 수식 {k}곳 IFERROR로 감쌈 ({", ".join(refs[:4])}{" …" if len(refs) > 4 else ""})')
    for sheet, _ in forms:
        b.unshare(sheet)
        k = fix_due(b, sheet)
        if k:
            log.append(f'{sheet}: 시험기한 수식 DAY() 버그 고침 {k}곳')
    # 시험방법 제목을 원문 제목으로 먼저 고친다 (글자 맞춤·줄바꿈이 고친 글자로 되게)
    k = fix_titles(b, [sh for sh, _ in forms])
    for sh_, _ in forms:     # 항목 번호가 끊기면 이어지게 (원본 3개 기록부: 13번 다음 항목이 다시 12번)
        ws_ = load(b)[sh_]; prev = None
        for r in range(1, ws_.max_row + 1):
            v = str(ws_.cell(r, 1).value or '').strip()
            if re.fullmatch(r'\d{1,2}', v):
                n = int(v)
                if prev is not None and n != prev + 1 and n <= prev:
                    b.setv(sh_, f'A{r}', prev + 1, style_from=f'A{r}') if 'style_from' in b.setv.__code__.co_varnames else b.setv(sh_, f'A{r}', prev + 1)
                    ws_.cell(r, 1).value = prev + 1
                    log.append(f'{sh_}!A{r}: 항목 번호 {n} → {prev + 1} (앞 번호에 이어지게)')
                    n = prev + 1
                prev = n
    if k:
        log.append(f'시험방법 제목을 원문 제목으로 {k}칸')
    doc = find_docno(b, forms[0][0]) or DEFAULT_DOCNO
    first = None
    for sheet, area in forms:
        hints = [brk.id for brk in b.wb[sheet].row_breaks.brk]
        lay, pages = standardize(b, sheet, area, doc, hints, like=first)
        first = first or lay
        warn = [n for n in lay.notes if n.startswith('!!')]
        log.append(f'{sheet} {area} → {len(pages)}쪽' + (f' 경고 {warn}' if warn else ''))
    import raw_layout as RL
    for sheet, _ in forms:
        log += RL.trim_form_merges(b, sheet)
        log += RL.text_beside_picture(b, sheet, load(b)[sheet])
    import equations as EQ                   # 계산식을 한 모양의 식 그림으로
    from openpyxl.utils import range_boundaries as _rb
    log += EQ.apply(b, path, [sh for sh, _ in forms], {sh: _rb(ar)[2] for sh, ar in forms}, load(b))
    for sheet in others:
        land = (load(b)[sheet].page_setup.orientation == 'landscape')
        page_setup(b, sheet, None, landscape=land)   # 문서번호 바닥글은 기록부 시트에만 (로우데이터·계산과정 시트는 뺌)
        CR.tidy_other(b, sheet)
    import raw_layout as RL
    log += RL.tidy(b, others, load(b))       # raw data·계산과정 시트 인쇄 모양 (그림 시트는 한 줄 세로 배치)
    import scripts_rule as SR
    k = SR.unify_scripts(b, [sh for sh, _ in forms] + others)
    if k:
        log.append(f'위첨자·아래첨자 통일 {k}칸 (Sm3·m3의 3 위첨자, 화학식 숫자·RRFavg 아래첨자)')
    # 원본부터 있던 파일 문제: 가리키는 곳이 없는 이름 정의(#REF!)와 한 그림 파일 안의 겹친 도형 번호(cNvPr id)
    wbx = b.text('xl/workbook.xml')
    dead = re.findall(r'<definedName\b[^>]*name="([^"]+)"[^>]*>[^<]*#REF![^<]*</definedName>', wbx)
    if dead:
        b.put('xl/workbook.xml', re.sub(r'<definedName\b[^>]*>[^<]*#REF![^<]*</definedName>', '', wbx))
        log.append(f'가리키는 곳이 없는 이름 정의(#REF!) {len(dead)}개 지움: {", ".join(dead)}')
    import raw_layout as RL2
    raw_dps = {RL2.drawing_of(b, sh_) for sh_ in getattr(b, 'raw_sheets', [])}     # 기기 자료 시트 그림은 손대지 않음
    for dp_ in [p_ for p_ in b.parts if re.match(r'xl/drawings/drawing\d+\.xml$', p_) and p_ not in raw_dps]:
        dx_ = b.text(dp_); ids = re.findall(r'<xdr:cNvPr id="(\d+)"', dx_)
        if len(ids) != len(set(ids)):
            nxt = [max(int(i) for i in ids) + 1]; seen_ = set()
            def renum(m_):
                if m_.group(1) in seen_:
                    nxt[0] += 1
                    return f'<xdr:cNvPr id="{nxt[0] - 1}"'
                seen_.add(m_.group(1)); return m_.group(0)
            b.put(dp_, re.sub(r'<xdr:cNvPr id="(\d+)"', renum, dx_))
            log.append(f'{dp_}: 겹친 도형 번호 다시 매김')
    import anonymize as AN
    k = AN.anonymize(b)
    if k:
        log.append(f'예시 사업장명·시료명 약어를 지어낸 이름으로 {k}곳')
    ext = os.path.splitext(path)[1]
    dst = os.path.join(DST, f'시험기록부_{item_name(path)}{ext}')
    b.finish(dst)
    return dst, log


files = sorted(p for p in glob.glob(os.path.join(SRC, '**', '*.xls*'), recursive=True) if not os.path.basename(p).startswith('~$'))


def job(p):
    """파일 하나 (다른 파일과 상관없어 여러 개를 동시에 돌린다: LibreOffice는 파일마다 따로 임시 프로필)"""
    try:
        dst, log = run(p)
        return p, dst, log, None
    except Exception as e:
        import traceback
        return p, None, [], repr(e) + '\n' + traceback.format_exc(limit=3)


if __name__ == '__main__':
    from concurrent.futures import ProcessPoolExecutor
    jobs = int(os.environ.get('LABFORM_JOBS', min(4, os.cpu_count() or 1)))
    if jobs > 1:
        with ProcessPoolExecutor(jobs) as ex:
            results = list(ex.map(job, files))
    else:
        results = [job(p) for p in files]
    ok = 0
    for p, dst, log, err in results:
        if err:
            print('!! 실패', os.path.basename(p), err)
            continue
        print('ok' if dst else '--', os.path.basename(p))
        for l in log:
            print('    ', l)
        ok += bool(dst)
    print(f'{ok}/{len(files)} 파일 처리')
