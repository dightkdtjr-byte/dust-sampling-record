# 수식 줄이기 전·후가 같은 값을 내는지: 같은 무작위 값을 두 파일의 같은 칸에 넣고 다시 계산해 모든 칸을 비교한다.
#   넣는 칸 = 줄이기 전 결과 수식이 읽는 칸 전부 (같은 시트·기준 시트·다른 시트, 범위 안 칸 포함)
#   값: 숫자(0·음수·자리 경계·큰 값), "0.5(12)" 꼴, 빈칸, "실측산소 입력", 알림 글, 엉뚱한 글자, 기준 자리수 0~4, 검출한계 "-"
#   python3 -I equiv_test.py <전 폴더> <후 폴더> <master.json> <결과 폴더> <경우 수> <씨앗>
import sys, os, re, json, glob, random, shutil, subprocess, warnings, html
sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import openpyxl
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL
from tplkit import Book

old_dir, new_dir, master, out, K, seed = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4], int(sys.argv[5]), int(sys.argv[6])
rows = json.load(open(master, encoding='utf8'))
warnings.simplefilter('ignore')
REF = re.compile(r"(?:('[^']+'|[A-Za-z0-9_가-힣.]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")


def inputs(f, sheet):
    """수식이 읽는 칸 {(시트, 칸)}"""
    f = re.sub(r'"(?:[^"]|"")*"', '""', f)
    out = set()
    for m in REF.finditer(f):
        if m.start() > 0 and re.match(r'[A-Za-z0-9_.(]', f[m.start() - 1]) and not m.group(1):
            continue
        sh = (m.group(1) or sheet).strip("'")
        c1, r1 = CI(m.group(2)), int(m.group(3))
        c2, r2 = (CI(m.group(4)), int(m.group(5))) if m.group(4) else (c1, r1)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                out.add((sh, f'{CL(c)}{r}'))
    return out


def value(rng, sh, ref):
    if sh == '기준':
        col = re.sub(r'\d', '', ref)
        if col in ('E', 'F', 'K'):                     # 계산·최종·판정 자리
            return rng.choice([0, 1, 2, 3, 4])
        if col == 'G':                                 # 방법검출한계
            return rng.choice([0.001, 0.01, 0.05, 0.1, 0.5, 1, 5, '-', ''])
        return rng.choice([0, 1, 2, '', 0.1])
    x = rng.random()
    if x < 0.45:
        mag = 10 ** rng.randint(-4, 3)
        v = rng.choice([round(rng.uniform(0, 10) * mag, rng.randint(0, 7)), 0.05, 0.005, 0.0049999, 0.15, 1.25, 2.5, 0.1, 8, 12, 0])
        return -v if rng.random() < 0.05 else v
    if x < 0.65:
        return f'{round(rng.uniform(0, 20), rng.randint(0, 4))}({rng.choice([4, 6, 12, 13])})'
    if x < 0.75:
        return None
    return rng.choice(['실측산소 입력', '기기 자료 확인', '불검출', 'abc', ' ', '8 (12)', '0.5\n(12)', '해당없음', '-', '1,000'])


by = {}
for r in rows:
    by.setdefault(r['file'], []).append(r)
work = os.path.join(out, 'cases'); shutil.rmtree(work, ignore_errors=True); os.makedirs(work)
cases = []
for f, rs in sorted(by.items()):
    po, pn = os.path.join(old_dir, f), os.path.join(new_dir, f)
    if not (os.path.exists(po) and os.path.exists(pn)):
        continue
    wo = openpyxl.load_workbook(po, keep_vba=f.endswith('m'))
    ins = set()
    results = []
    for r in rs:
        for ref in [x.strip() for x in str(r['result']).split(',')]:
            v = wo[r['sheet']][ref].value
            if isinstance(v, str) and v.startswith('='):
                ins |= inputs(v[1:], r['sheet']); results.append((r['sheet'], ref))
    ins = sorted(x for x in ins if x[0] in wo.sheetnames and x not in set(results))
    stem, ext = os.path.splitext(f)
    for k in range(K):
        rng = random.Random(f'{seed}|{f}|{k}')
        vals = {x: value(rng, *x) for x in ins}
        for tag, src in (('old', po), ('new', pn)):
            b = Book(src)
            for (sh, ref), v in vals.items():
                b.setv(sh, ref, v)
            b.finish(os.path.join(work, f'{stem}__{k}__{tag}{ext}'))
        cases.append((f, k, results))
print('경우', len(cases), '파일 만들기 끝', flush=True)
# 한 번에 다시 계산하는 시간이 280초로 묶여 있어 24개씩 나눠서
allf = sorted(x for x in os.listdir(work) if re.search(r'\.xls[xm]$', x))
os.makedirs(os.path.join(work, 'lo'), exist_ok=True)
for i in range(0, len(allf), 24):
    chunk = os.path.join(out, f'chunk{i // 24:03d}'); shutil.rmtree(chunk, ignore_errors=True); os.makedirs(chunk)
    for x in allf[i:i + 24]:
        shutil.copy(os.path.join(work, x), chunk)
    subprocess.run(['bash', os.path.join(HERE, 'lo.sh'), chunk], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    for x in os.listdir(os.path.join(chunk, 'lo')) if os.path.isdir(os.path.join(chunk, 'lo')) else []:
        shutil.move(os.path.join(chunk, 'lo', x), os.path.join(work, 'lo', x))
    shutil.rmtree(chunk, ignore_errors=True)
    print('다시 계산', min(i + 24, len(allf)), '/', len(allf), flush=True)

ok = bad = 0; fails = []
miss = 0
for f, k, results in cases:
    stem = os.path.splitext(f)[0]
    if not all(os.path.exists(os.path.join(work, 'lo', f'{stem}__{k}__{t}.xlsx')) for t in ('old', 'new')):
        miss += 1; print('다시 계산 못 함:', f, k); continue
    a = openpyxl.load_workbook(os.path.join(work, 'lo', f'{stem}__{k}__old.xlsx'), data_only=True)
    b = openpyxl.load_workbook(os.path.join(work, 'lo', f'{stem}__{k}__new.xlsx'), data_only=True)
    src_new = openpyxl.load_workbook(os.path.join(new_dir, f), keep_vba=f.endswith('m'))
    src_old = openpyxl.load_workbook(os.path.join(old_dir, f), keep_vba=f.endswith('m'))
    for ws in a.worksheets:
        wn = b[ws.title]; so, sn = src_old[ws.title], src_new[ws.title]
        cells = {c.coordinate for row in ws.iter_rows() for c in row if c.value is not None} | {c.coordinate for row in wn.iter_rows() for c in row if c.value is not None}
        for ref in cells:
            if so[ref].value is None and sn[ref].value is not None:
                continue                                  # 새로 만든 중간 계산 칸
            va, vb = ws[ref].value, wn[ref].value
            same = va == vb or (isinstance(va, float) and isinstance(vb, float) and abs(va - vb) <= 1e-12 * max(1, abs(va)))
            if same:
                ok += 1
            else:
                bad += 1; fails.append(f'{f} 경우{k} {ws.title}!{ref}: 전 {va!r} / 후 {vb!r}')
    res_vals = [(sh, ref, a[sh][ref].value) for sh, ref in results]
    print(f'{f} 경우{k}: ' + ' | '.join(f'{ref}={v!r}' for sh, ref, v in res_vals[:3]), flush=True)
for x in fails[:30]:
    print('다름:', x)
print(f'수식 줄이기 전후 같은 값 시험: 경우 {len(cases) - miss}개, 칸 {ok + bad}개 중 같음 {ok}, 다름 {bad}' + (f', 계산 못 한 경우 {miss}' if miss else ''))
