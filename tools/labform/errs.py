import sys, glob, os, re, zipfile, openpyxl, warnings
warnings.filterwarnings('ignore')
def intended_na(lo_file):
    """다시 계산하기 전 파일에서 수식이 NA()인 칸: 차트에 점을 찍지 않으려고 일부러 #N/A를 내는 칸 (인쇄 영역 밖 차트 자료)"""
    stem = os.path.splitext(os.path.basename(lo_file))[0]
    src = next(iter(glob.glob(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(lo_file))), stem + '.xls[xm]'))), None)
    if not src:
        return set()
    w = openpyxl.load_workbook(src)
    out = {(ws.title, c.coordinate) for ws in w.worksheets for row in ws.iter_rows() for c in row if isinstance(c.value, str) and 'NA()' in c.value}
    # 결과 칸 중간 계산 칸 (short_formulas.py): 결과 칸이 쓰지 않는 쪽 값은 오류일 수 있음 (화면에선 흰 글자로 감춤)
    for ws in w.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.endswith('결과 칸 중간 계산 (인쇄 안 됨)'):
                    r = c.row + 1
                    while ws.cell(r, c.column).value:
                        out.add((ws.title, ws.cell(r, c.column + 1).coordinate, '중간')); r += 1
    return out


for f in sorted(glob.glob(sys.argv[1] + '/*.xlsx')):
    wb = openpyxl.load_workbook(f, data_only=True)
    bad = []
    skip = intended_na(f)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if ((ws.title, c.coordinate) in skip and c.value == '#N/A') or (ws.title, c.coordinate, '중간') in skip:
                    continue
                if isinstance(c.value, str) and c.value.strip() in ('#REF!', '#DIV/0!', '#VALUE!', '#N/A', '#NAME?', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'):
                    bad.append(f'{ws.title}!{c.coordinate}={c.value}')
    print(os.path.basename(f), '오류 칸', len(bad), bad[:12])

# 원본 칸이 없는 공유 수식(엑셀에서 수식이 비어 보임): 다시 계산하기 전 파일(lo/의 위 폴더)에서
src = os.path.dirname(os.path.abspath(sys.argv[1]))
for f in sorted(glob.glob(src + '/*.xls[xm]')):
    z = zipfile.ZipFile(f); bad = 0
    for n in z.namelist():
        if n.startswith('xl/worksheets/sheet'):
            x = z.read(n).decode('utf8', 'ignore')
            masters = {m.group(1) for m in re.finditer(r'<f t="shared"(?=[^>]*\bref=")[^>]*\bsi="(\d+)"', x)}
            bad += sum(1 for s_ in re.findall(r'<f t="shared"[^>]*si="(\d+)"[^>]*/>', x) if s_ not in masters)
            bad += len(re.findall(r'<f>\s*</f>|<f/>', x))
    if bad:
        print(os.path.basename(f), '빈 수식 칸', bad)
