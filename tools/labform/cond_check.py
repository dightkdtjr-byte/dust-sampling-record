# 검증 방식 25: 기기 조작조건 글자 ↔ 기기 자료
#   중금속 금속 시트마다 기기 조작조건(D10)의 파장 줄이 그 시트 금속의 것이고, 기기 자료(Raw data) 머리글의 파장과 같으며 단위가 nm인지.
#   모든 기록부에서 파장처럼 보이는 숫자(100~999.xxx)에 Hz가 붙은 곳이 없는지.
#   python3 -I tools/labform/cond_check.py <기록부 폴더>
import sys, os, re, glob, warnings
warnings.filterwarnings('ignore')
import openpyxl

SYMS = {'구리': 'Cu', '납': 'Pb', '아연': 'Zn', '크로뮴': 'Cr', '크롬': 'Cr', '니켈': 'Ni', '카드뮴': 'Cd', '베릴륨': 'Be'}
ok = bad = 0
for p in sorted(glob.glob(os.path.join(sys.argv[1], '*.xls[xm]'))):
    wb = openpyxl.load_workbook(p)
    name = os.path.basename(p)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and re.search(r'\b\d{3}\.\d{1,3}\s*Hz\b', c.value):
                    bad += 1; print(f'✖ {name} {ws.title}!{c.coordinate}: 파장에 Hz — {c.value[:60]!r}')
    if 'Raw data' not in wb.sheetnames:
        continue
    wl = {}
    for row in wb['Raw data'].iter_rows(max_row=60):
        for c in row:
            m = re.match(r'\s*([A-Z][a-z]?)\s+(\d{3}\.\d{1,3})\s*(?:\n|\(|$)', str(c.value or ''))
            if m and '(IS)' not in str(c.value):
                wl.setdefault(m.group(1), m.group(2))
    for ws in wb.worksheets:
        sym = next((v for k, v in SYMS.items() if ws.title == k + '화합물'), None)
        if not sym:
            continue
        lines = re.findall(r'(?m)^([A-Z][a-z]?)\s+(\d{3}\.\d{1,3})\s*(\S*)\s*$', str(ws['D10'].value or ''))
        want = (sym, wl.get(sym), 'nm')
        if lines == [want]:
            ok += 1
        else:
            bad += 1; print(f'✖ {name} {ws.title}!D10: {lines} ≠ {want}')
print(f'기기 조작조건 ↔ 기기 자료: 맞음 {ok}, 틀림 {bad}')
