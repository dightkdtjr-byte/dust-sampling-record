# 기기 자료(기기에서 내보낸 것을 그대로 붙이는 시트)를 고정 줄·열 대신 시료 이름·열 머리글로 찾게 바꾼다.
#   기록부 폴더 안 파일을 제자리에서 바꾼다. 기기 자료 시트 자체는 손대지 않는다 (계산과정·기록부 수식과 도움 칸만).
#   python3 -I tools/labform/rawfind.py <기록부 폴더>
# 기록부마다 rawfind/<이름>.py 의 build(원본, 결과)가 한다. 찾는 규칙·도움 칸 위치는 각 파일 맨 위 설명.
import sys, os, re, glob, zipfile
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from rawfind import metals, arsenic, thc, ic, pahs, gcms

BUILDERS = [
    # (파일 이름에 든 말, 만드는 함수, 알림 칸(시트, 칸), 기기 자료 시트들)
    ('중금속', lambda s, d: metals.build(s, d), ('계산과정', 'L25'), ['Raw data', '검정곡선']),
    ('비소', lambda s, d: arsenic.build(s, d), ('계산과정(As)', 'Q43'), ['rawdata(As)']),
    ('총탄화수소', lambda s, d: thc.build(s, d), None, ['Raw data']),       # 빈 기기 자료면 원래부터 빈칸 (상태 칸이 빈칸)
    ('염화수소', lambda s, d: ic.build(s, d), ('계산과정', 'B41'), ['rawdata']),
    ('플루오린', lambda s, d: ic.build(s, d), ('계산과정', 'B41'), ['rawdata']),
    ('브로민', lambda s, d: ic.build(s, d), ('계산과정', 'B41'), ['rawdata']),
    # GC/MS: 기기 표를 기록부 시트 안(붙이는 칸)에 붙임 → 빈 양식 판단은 그 붙이는 칸의 숫자로
    ('CS2', lambda s, d: gcms.build(s, d), ('시험기록부-이황화탄소', 'BM2'), ["'시험기록부-이황화탄소'!$K$1:$S$39"]),
    ('이황화메틸', lambda s, d: gcms.build(s, d), ('시험기록부-이황화메틸', 'BM2'), ["'시험기록부-이황화메틸'!$K$1:$Q$39"]),
    ('VOCs', lambda s, d: gcms.build(s, d), ('시험기록부-VOCs', 'Z2'),
     lambda bk: [f"'{t}'!$K$1:$S$35" for t in bk.sheets if t not in ('시험기록부-VOCs', '기준')]),
    ('PAHs', lambda s, d: pahs.build(s, d), ('계산과정', 'Q64'),
     ['Benzo(a)pyrene', 'd12-Benzo(e)pyrene', 'd12-Benzo(a)pyrene', 'd14-Terphenyl', 'd10-Fluoranthene', 'd10-Pyrene']),
]
MSG = '기기 자료 확인'
# 엑셀 2010에 새로 생긴 함수는 파일 안에서 _xlfn. 을 붙여야 엑셀이 알아봄 (LibreOffice는 둘 다 읽음)
XLFN = re.compile(r'(?<![\w.])(AGGREGATE)\(')


def xlfn(path):
    """_xlfn. 붙이기 + 원본에 남은 깨진 숨은 이름(_xlpm.*, 값 #NAME?: LET/LAMBDA를 쓰다 만 흔적) 지우기"""
    z = zipfile.ZipFile(path); items = [(i, z.read(i.filename)) for i in z.infolist()]; z.close()
    n = 0
    out = []
    for i, data in items:
        if re.match(r'xl/worksheets/sheet\d+\.xml$', i.filename):
            t = data.decode('utf8'); t2, k = XLFN.subn(r'_xlfn.\1(', t); n += k; data = t2.encode('utf8')
        if i.filename == 'xl/workbook.xml':
            t = data.decode('utf8')
            t = re.sub(r'<definedName name="_xlpm\.[^"]*"[^>]*>#NAME\?</definedName>', '', t)
            t = re.sub(r'<definedNames>\s*</definedNames>', '', t)
            data = t.encode('utf8')
        out.append((i, data))
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as w:
        for i, data in out:
            w.writestr(i, data)
    return n


def msg_cell(path, sheet, ref, raws):
    """수식 안의 알림 글 "기기 자료 확인"을 알림 칸 참조로: 기기 자료 시트에 숫자가 하나도 없으면(새 빈 양식) 알림 대신 빈칸(띄어쓰기 한 칸)"""
    from tplkit import Book
    b = Book(path)
    assert b.wb[sheet][ref].value is None, f'{sheet}!{ref} 이미 씀'
    col, row = re.match(r'([A-Z]+)(\d+)', ref).groups()
    from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL
    lab = CL(CI(col) - 1) if CI(col) > 1 else None
    if lab and b.wb[sheet][f'{lab}{row}'].value is None:
        b.setv(sheet, f'{lab}{row}', '알림 글 (기기 자료 시트에 숫자가 없으면 빈칸)')
    if callable(raws):
        raws = raws(b)
    cnt = '+'.join(f"COUNT({r})" if '!' in r else f"COUNT('{r}'!$A$1:$AZ$3000)" for r in raws)      # 숫자가 하나도 없으면 빈 양식 (연구소가 적은 제목 글자는 셈하지 않음)
    # 빈 양식이면 띄어쓰기 한 칸(" "): 화면·인쇄는 빈칸이고, "알림이 있는지(<>"")" 검사는 그대로 참이라 뒤 계산이 멈춤
    b.setf(sheet, ref, f'IF({cnt}=0," ","{MSG}")')
    target = f"'{sheet}'!${col}${row}"
    n = 0
    for sh in list(b.sheets):
        x = b.sx(sh)
        def fix(m):
            nonlocal n
            body = m.group(2)
            if f'"{MSG}"' not in body or (sh == sheet and m.group(0).find(f'IF({cnt}=0') >= 0):
                return m.group(0)
            k = body.count(f'"{MSG}"'); n += k
            return m.group(1) + body.replace(f'"{MSG}"', target) + m.group(3)
        x2 = re.sub(r'(<f(?:\s[^>]*)?>)(.*?)(</f>)', fix, x, flags=re.S)
        if x2 != x:
            b.setsx(sh, x2)
    b.finish(path)
    return n


for p in sorted(glob.glob(os.path.join(sys.argv[1], '*.xls[xm]'))):
    base = os.path.basename(p)
    for key, fn, mc, raws in BUILDERS:
        msh, mref = mc or (None, None)
        if key in base:
            tmp = p + '.rawfind' + os.path.splitext(p)[1]
            fn(p, tmp)
            m = msg_cell(tmp, msh, mref, raws) if msh else 0
            n = xlfn(tmp)
            os.replace(tmp, p)
            print(f'{base}: 기기 자료를 이름·머리글로 찾게 바꿈' + (f' (알림 글 {m}곳 → {msh}!{mref})' if msh else '') + (f' (_xlfn 붙임 {n}곳)' if n else ''))
