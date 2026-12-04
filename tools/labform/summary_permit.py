# 중금속·VOCs: 허가배출기준을 첫 장에 적으면 물질 시트의 허가배출기준 칸이 그 값을 가져오게 한다.
#   전에는 물질 시트마다 따로 적어야 했고, 시트 여러 장을 골라 한꺼번에 적으면 숨긴 칸 때문에 안 들어갔다.
#   - 첫 장 인쇄 범위 오른쪽(L·M열)에 「허가배출기준 입력」 표: 물질 순서가 고정 (탭색을 칠하고 지워도, 매크로가 요약표 줄을 바꿔도 그대로)
#     매크로가 숨기는 요약표 줄(중금속 12~18, VOCs 26~40)과 겹치지 않게 위쪽(3행부터)에 둔다
#   - 물질 시트 허가배출기준 칸 = IF('첫 장'!M칸="","",'첫 장'!M칸)  (짧은 수식, 빈칸이면 빈칸)
#   - 요약표 허가배출기준(G열) 수식은 그대로(물질 시트 칸을 읽음). 숫자 서식만 「일반」: 적은 자리 그대로 보임
#     (줄마다 소수 자리 서식이 달라, 매크로가 물질 순서를 바꾸면 다른 물질의 자리 수로 보이던 것)
#   python3 -I tools/labform/summary_permit.py <기록부 폴더>
import sys, os, re, glob, warnings
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from tplkit import Book

FILES = ('중금속', 'VOCs')
TOP = 2          # 표 머리글 줄 2, 물질은 3행부터. 열은 인쇄 범위(A~J) 오른쪽에서 비어 있는(병합도 없는) 두 열 (L열부터 찾음)
IND = re.compile(r"""^=(?:IFERROR\()?INDIRECT\("'"&A(\d+)&"'!([A-Z]+\d+)"\)(?:,""\))?$""", re.I)


def sheet_of(names, label):
    return next((n for n in names if n.lower() == str(label).strip().lower()), None)


def set_widths(b, sheet, widths):   # {열 번호: 너비}. 그 열을 덮는 <col> 범위는 나눔
    x = b.sx(sheet)
    cols = re.search(r'<cols>(.*?)</cols>', x, re.S)
    items = []
    if cols:
        for m in re.finditer(r'<col\b[^>]*/>', cols.group(1)):
            a = int(re.search(r'min="(\d+)"', m.group(0)).group(1)); z = int(re.search(r'max="(\d+)"', m.group(0)).group(1))
            for lo, hi in _minus(a, z, set(widths)):
                items.append((lo, re.sub(r'max="\d+"', f'max="{hi}"', re.sub(r'min="\d+"', f'min="{lo}"', m.group(0)))))
    for c, w in widths.items():
        items.append((c, f'<col min="{c}" max="{c}" width="{w}" customWidth="1"/>'))
    body = '<cols>' + ''.join(t for _, t in sorted(items)) + '</cols>'
    x = x.replace(cols.group(0), body) if cols else re.sub(r'(<sheetData\b)', body + r'\1', x, count=1)
    b.setsx(sheet, x)


def _minus(a, z, drop):
    out, s = [], None
    for c in range(a, z + 1):
        if c in drop:
            if s is not None:
                out.append((s, c - 1)); s = None
        elif s is None:
            s = c
    if s is not None:
        out.append((s, z))
    return out


def build(path):
    warnings.simplefilter('ignore')
    wb = openpyxl.load_workbook(path, keep_vba=path.endswith('m'))
    first = wb.worksheets[0]; S = first.title
    hdr = next(((c.row, c.column) for row in first.iter_rows(max_row=40) for c in row if isinstance(c.value, str) and c.value.replace(' ', '').startswith('허가배출기준')), None)
    assert hdr, f'{path}: 요약표에 허가배출기준 머리글 없음'
    gcol = openpyxl.utils.get_column_letter(hdr[1])
    rows, cell_of = [], None
    r = hdr[0] + 1
    while r <= first.max_row:
        f = first[f'{gcol}{r}'].value
        m = IND.match(f) if isinstance(f, str) else None
        if not m:
            break
        cell_of = cell_of or m.group(2).upper()
        assert m.group(2).upper() == cell_of and int(m.group(1)) == r, f'{S}!{gcol}{r} 참조가 다름'
        rows.append(r); r += 1
    assert rows, f'{path}: 요약표 허가배출기준 수식 없음'
    # 물질: 요약표에 적힌 순서·이름 그대로 (시트 탭 오타 VInyl → 양식 글 Vinyl)
    subs = []
    for i in rows:
        lab = first[f'A{i}'].value
        sh = sheet_of(wb.sheetnames[1:], lab) if lab else None
        if sh:
            subs.append((str(lab).strip(), sh))
    last = TOP + len(subs)
    assert last < rows[0], f'{S}: 입력 표가 요약표 줄과 겹침'
    CL = openpyxl.utils.get_column_letter
    def free(c):
        return all(first.cell(i, c).value is None for i in range(TOP, last + 1)) and not any(
            m.min_col <= c <= m.max_col and m.min_row <= last and m.max_row >= TOP for m in first.merged_cells.ranges)
    c0 = next(c for c in range(12, 60) if free(c) and free(c + 1))
    LCOL, VCOL = CL(c0), CL(c0 + 1)
    b = Book(path)
    gen = {}
    def general(sheet, ref, base=None):   # 그 칸 서식에 숫자 서식만 「일반」으로
        st = base or b.style_of(sheet, ref) or '0'
        if st not in gen:
            gen[st] = b.style_with_format(st, 'General')
        return gen[st]
    unit = re.search(r'\(([^)]*)\)', str(first.cell(*hdr).value).replace('\n', ''))
    lab_st, val_st = b.style_of(S, f'A{rows[0]}'), b.style_of(S, f'{gcol}{rows[0]}')
    b.setv(S, f'{LCOL}{TOP}', '물질', style=lab_st)
    b.setv(S, f'{VCOL}{TOP}', '허가배출기준' + (f' ({unit.group(1).strip()})' if unit else '') + ' 입력', style=lab_st)
    for k, (lab, sh) in enumerate(subs):
        i = TOP + 1 + k
        v = wb[sh][cell_of].value
        b.setv(S, f'{LCOL}{i}', lab, style=lab_st)
        b.setv(S, f'{VCOL}{i}', None if isinstance(v, str) and v.startswith('=') else v, style=general(S, None, val_st))
        ref = f"'{S}'!{VCOL}{i}"
        b.setf(sh, cell_of, f'IF({ref}="","",{ref})', style=general(sh, cell_of))
    x = b.sx(S)
    for i in rows:   # 수식은 그대로, 서식(s=)만
        st = general(S, f'{gcol}{i}')
        x = re.sub(rf'<c r="{gcol}{i}"(\s[^>]*?)?(/?>)', lambda m: f'<c r="{gcol}{i}"' + re.sub(r'\ss="\d+"', '', m.group(1) or '') + f' s="{st}"' + m.group(2), x, count=1)
    b.setsx(S, x)
    set_widths(b, S, {c0: 22, c0 + 1: 16})
    b.finish(path)
    return f'{os.path.basename(path)}: 첫 장 {LCOL}{TOP + 1}:{VCOL}{last} 입력 표 {len(subs)}종, 물질 시트 {cell_of} ← 첫 장, 요약표 {gcol}열 서식 일반'


if __name__ == '__main__':
    for p in sorted(glob.glob(os.path.join(sys.argv[1], '*.xls[xm]'))):
        if any(k in os.path.basename(p) for k in FILES):
            print(build(p))
