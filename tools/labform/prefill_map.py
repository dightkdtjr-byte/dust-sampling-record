# 기본정보 넣기(프로그램)용 칸 지도를 기록부에서 읽어 만든다.
#   의뢰기관·측정대상·시료인수일(+시각)·시료채취일·분석일자 칸, 물질별 허가배출기준 칸,
#   물질 시트가 여러 개인 파일(VOCs·중금속)의 탭색·요약표 줄
# 글자를 직접 넣는 칸만 '쓰는 칸'으로 잡는다 (다른 칸을 따라가는 수식 칸은 건드리지 않음: formula=True로 표시만)
import os, re, glob, warnings
import openpyxl
from openpyxl.utils import get_column_letter as CL
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import apply_master as AM

LABELS = {'의뢰기관': 'client', '측정대상': 'target', '시료인수일': 'receipt', '시료채취일': 'sample', '분석일자': 'analysis'}


def _merged(ws):
    M = {}
    for g in ws.merged_cells.ranges:
        for r in range(g.min_row, g.max_row + 1):
            for c in range(g.min_col, g.max_col + 1):
                M[(r, c)] = (g.min_row, g.min_col, g.max_col)
    return M


def _isf(v):
    return isinstance(v, str) and v.startswith('=')


def sheet_info(ws):
    """기록부 시트 한 장의 기본정보 칸. 인쇄 범위(A~L열, 3~8행)의 라벨만 본다"""
    M, out = _merged(ws), {}
    for row in ws.iter_rows(min_row=3, max_row=8, max_col=12):
        for c in row:
            if not isinstance(c.value, str):
                continue
            k = LABELS.get(re.sub(r'\s', '', c.value))
            if not k or k in out:
                continue
            g = M.get((c.row, c.column), (c.row, c.column, c.column))
            v = ws.cell(c.row, g[2] + 1)
            e = {'cell': v.coordinate, 'formula': _isf(v.value)}
            if isinstance(v.value, str) and not e['formula'] and k in ('receipt', 'analysis'):
                e['text'] = v.value                       # '현장분석'처럼 날짜가 아닌 글자: 쓰지 않음
            if _isf(v.value):
                m = re.fullmatch(r'=\$?([A-Z]+)\$?(\d+)', v.value)   # 같은 시트의 다른 칸을 따라감 (=D6)
                if m:
                    e['follows'] = m.group(1) + m.group(2)
            out[k] = e
            if k == 'receipt':                             # 인수 시각: 오른쪽 숫자 칸 + '시'
                for cc in range(v.column + 1, v.column + 4):
                    a, b = ws.cell(c.row, cc), ws.cell(c.row, cc + 1)
                    if str(b.value or '').strip() == '시' and not _isf(a.value):
                        out['hour'] = {'cell': a.coordinate, 'formula': False}
                        break
    return out


def build(golden, rows):
    """rows: master_checked.json 줄. 돌려줌: {파일: {sheets, permit, tabs}}"""
    warnings.simplefilter('ignore')
    by = {}
    for r in rows:
        by.setdefault(r['file'], []).append(r)
    res = {}
    for p in sorted(glob.glob(os.path.join(golden, '*.xls*'))):
        f = os.path.basename(p)
        wb = openpyxl.load_workbook(p, keep_vba=p.endswith('m'))
        sheets = {}
        for ws in wb:
            if ws.sheet_state != 'visible':
                continue
            si = sheet_info(ws)
            if 'client' in si or 'target' in si:
                sheets[ws.title] = si
        permit = {}
        for r in by.get(f, []):
            ws = wb[r['sheet']]
            pc = AM.permit_cell(ws, dict(r, result=r['result'].split(', ')[0]))   # 결과 칸이 둘이면 첫 칸 기준
            if not pc:
                continue
            c = ws[pc]
            permit[str(r['row'])] = {'sheet': r['sheet'], 'cell': c.coordinate, 'formula': _isf(c.value)}
        tabs = None
        subs = [r for r in by.get(f, []) if len({x['sheet'] for x in by[f]}) > 1 and not r.get('linked')]
        first = wb.worksheets[0]
        if f.endswith('.xlsm') and subs:
            # 요약표: 첫 시트 A열에 물질 시트 이름이 적힌 줄 (매크로가 탭색 있는 시트를 여기에 적음)
            names = {r['sheet'] for r in subs}
            rr = [c.row for c in first['A'] if isinstance(c.value, str) and (c.value in names or c.value.lower() in {n.lower() for n in names})]
            color = next((wb[r['sheet']].sheet_properties.tabColor.rgb for r in subs if wb[r['sheet']].sheet_properties.tabColor), 'FF92D050')
            if rr:
                lo, hi = min(rr), min(rr) + len(subs) - 1
                # 매크로가 쓰는 범위 끝까지 (VOCs 26:40, 중금속 12:18): 표 아래 빈 줄도 숨김 대상
                while hi + 1 <= first.max_row and first.row_dimensions[hi + 1].hidden:
                    hi += 1
                tabs = {'summary': first.title, 'first': lo, 'last': hi, 'color': color,
                        'sheets': [{'row': str(r['row']), 'sheet': r['sheet'], 'on': bool(wb[r['sheet']].sheet_properties.tabColor)} for r in subs]}
        res[f] = {'sheets': sheets, 'permit': permit, 'tabs': tabs}
    return res


if __name__ == '__main__':
    import sys, json
    print(json.dumps(build(sys.argv[1], json.load(open(sys.argv[2], encoding='utf8'))), ensure_ascii=False, indent=1))
