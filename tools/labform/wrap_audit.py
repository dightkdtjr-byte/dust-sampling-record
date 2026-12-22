# 글자 넘침 검사: 인쇄 범위 안의 칸에서 글자가 칸보다 길어 두 줄로 꺾이거나(짧은 머리글), 잘리거나, 옆 칸을 넘는 곳을 찾는다.
#   python3 -I wrap_audit.py <기록부 폴더> [--json out.json]
# 너비는 글자 수로 어림한다 (한글 1em · 영문·숫자 0.56em · 빈칸 0.3em). 줄 높이 1.3em. 축소 맞춤(shrinkToFit) 칸은 통과.
import sys, os, glob, json, math, warnings
warnings.filterwarnings('ignore')
import openpyxl
from openpyxl.utils import range_boundaries, get_column_letter as CL

def tw(s, pt):
    em = pt * 96 / 72; w = 0
    for ch in s:
        o = ord(ch)
        w += 1.0 if o >= 0x1100 else 0.3 if ch == ' ' else 0.62 if ch.isupper() or ch in 'mwMW%' else 0.56
    return w * em

def scan(path):
    out = []
    wb = openpyxl.load_workbook(path, data_only=True, keep_vba=path.endswith('.xlsm'))
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible': continue
        pa = ws.print_area
        if not pa: continue
        if isinstance(pa, list): pa = pa[0]
        pa = str(pa).split('!')[-1].replace('$', '').split(',')[0]
        try: c1, r1, c2, r2 = range_boundaries(pa)
        except Exception: continue
        dw = ws.sheet_format.defaultColWidth or 8.43; dh = ws.sheet_format.defaultRowHeight or 15
        colw = {}
        for k, d in ws.column_dimensions.items():
            lo, hi = (d.min or 0), (d.max or 0)
            for c in range(lo, hi + 1): colw[c] = 0 if d.hidden else (d.width if d.width else dw)
        cw = lambda c: int(colw.get(c, dw) * 8 + 5)
        rh = lambda r: (0 if ws.row_dimensions[r].hidden else (ws.row_dimensions[r].height or dh)) * 96 / 72
        merged = {}
        for m in ws.merged_cells.ranges: merged[(m.min_row, m.min_col)] = (m.max_row, m.max_col)
        inside = set()
        for (a, b), (c, d) in merged.items():
            for r in range(a, c + 1):
                for cc in range(b, d + 1):
                    if (r, cc) != (a, b): inside.add((r, cc))
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for cell in row:
                v = cell.value
                if v is None or (cell.row, cell.column) in inside: continue
                if isinstance(v, float): s = ('%.6g' % v)
                else: s = str(v)
                if not s.strip(): continue
                er, ec = merged.get((cell.row, cell.column), (cell.row, cell.column))
                W = sum(cw(c) for c in range(cell.column, ec + 1)) - 6; H = sum(rh(r) for r in range(cell.row, er + 1))
                if W <= 0 or H <= 0: continue
                al = cell.alignment; pt = (cell.font.sz or 11)
                if al.shrink_to_fit and not al.wrap_text: continue
                if al.text_rotation in (90, 180, 255): continue
                lines = s.split('\n'); lh = pt * 96 / 72 * 1.3
                widest = max(tw(x, pt) for x in lines)
                if al.wrap_text:
                    need = sum(max(1, math.ceil(tw(x, pt) / W)) for x in lines)
                    if need * lh > H + 3: out.append((ws.title, cell.coordinate, 'clip', s, pt, round(W), round(H), need))
                    elif need > len(lines) and len(s) <= 14 and '\n' not in s: out.append((ws.title, cell.coordinate, 'two', s, pt, round(W), round(H), need))
                else:
                    if widest > W + 2:
                        num = isinstance(v, (int, float))
                        nxt = ws.cell(row=cell.row, column=ec + 1).value if ec + 1 <= c2 else 'edge'
                        left = (al.horizontal in (None, 'left', 'general')) and not num
                        if num or not left or nxt not in (None, ''): out.append((ws.title, cell.coordinate, 'over', s, pt, round(W), round(H), round(widest)))
                    if len(lines) * lh > H + 3: out.append((ws.title, cell.coordinate, 'tall', s, pt, round(W), round(H), len(lines)))
    return out

if __name__ == '__main__':
    d = sys.argv[1]; res = {}; n = 0
    for f in sorted(glob.glob(d + '/*.xls[xm]')):
        r = scan(f); res[os.path.basename(f)] = r; n += len(r)
        by = {}
        for x in r: by[x[2]] = by.get(x[2], 0) + 1
        print(os.path.basename(f), by)
    if '--json' in sys.argv: json.dump(res, open(sys.argv[sys.argv.index('--json') + 1], 'w'), ensure_ascii=False, indent=0)
    print('글자 넘침: 파일 %d개 · 의심 %d곳' % (len(res), n))
