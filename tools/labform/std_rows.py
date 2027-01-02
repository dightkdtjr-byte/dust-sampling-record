# 표준물질 표: 기록부 양식에서 「표준물질 · 제조사 · 파기일 · 농도 · 번호」가 적힌 칸을 모두 찾는다 (프로그램의 「표준물질」 화면 자료).
# 표의 첫 머리글은 「표준물질」 (std_head.py 로 통일). 예전 양식: 표준물질명 · 표준용액(사이안화수소·이황화탄소·이황화메틸·VOCs) · 표준물질 사용시약(황화수소·암모니아)
# 다른 시트를 따라가는 수식 칸(VOCs·암모니아)은 값만 따라 읽고 고칠 칸(c)에는 넣지 않음: 원래 칸을 고치면 같이 바뀌므로 수식을 지우지 않는다
import re, datetime
NAME = ('표준물질', '표준물질명', '표준용액', '표준물질사용시약')
KIND = lambda t: ('name' if t in NAME else 'maker' if t == '제조사' else 'exp' if t in ('파기일', '만기일', '유효기간') else 'conc' if t in ('농도', '표준물질농도')
                  else 'lot' if re.fullmatch(r'[A-Za-z]+NO\.?', t, re.I) else None)
REF = re.compile(r"=(?:(?:'((?:[^']|'')+)'|([^'!=()+*/&,]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?[A-Z]{1,3}\$?\d+)?")
sq = lambda v: re.sub(r'\s', '', str(v or ''))


def value(wb, ws, ref, depth=0):   # 「=다른시트!A40」 을 끝까지 따라간 값
    v = ws[ref].value; m = REF.fullmatch(v.strip()) if isinstance(v, str) and v.startswith('=') else None
    if not m: assert not (isinstance(v, str) and v.startswith('=')), (ws.title, ref, v); return v
    assert depth < 6, (ws.title, ref); sh = (m.group(1) or '').replace("''", "'") or m.group(2)
    return value(wb, wb[sh] if sh else ws, m.group(3) + m.group(4), depth + 1)


def day(v):   # 글자로 적힌 날짜 「27. 01. 22.」 「2027.02.04」 → 2027-01-22
    m = re.fullmatch(r'(?:20)?(\d\d)[.\-/]\s*(\d{1,2})[.\-/]\s*(\d{1,2})\.?', str(v or '').strip()); return f'20{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}' if m else None


def rows(wb):   # [{sheet, c:{고칠 칸}, d:{양식 값}, lot:'번호 칸 이름', t:1 파기일이 글자}]
    out = []
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible' or re.search('raw', ws.title, re.I): continue
        for row in ws.iter_rows(min_row=1, max_row=150, max_col=20):
            if not any(sq(c.value) in NAME for c in row): continue
            top = next(c for c in row if sq(c.value) in NAME); k = 1
            while k == 1 or re.match(r'd\d+-', str(ws.cell(top.row + k, top.column).value or '')):   # 아래로 이어지는 내부표준물질 줄 (is_rows.py)
                cells, d, e = {}, {}, {'lot': 'lot NO.'}; n, k = k, k + 1
                for h in row:
                    q = KIND(sq(h.value))
                    if not q or q in d: continue
                    at = ws.cell(h.row + n, h.column); v = value(wb, ws, at.coordinate)
                    if not (isinstance(at.value, str) and at.value.startswith('=')): cells[q] = at.coordinate
                    if isinstance(v, (datetime.date, datetime.datetime)): v = v.strftime('%Y-%m-%d')
                    elif q == 'exp' and v is not None:
                        assert day(v), (ws.title, at.coordinate, v); v = day(v); e['t'] = 1
                    d[q] = '' if v is None else str(v).strip()
                    if q == 'lot': e['lot'] = str(h.value).strip()
                if d.get('name') and 'maker' in d: out.append({'sheet': ws.title, 'c': cells, 'd': d, **e})
    return out
