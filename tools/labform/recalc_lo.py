# 프로그램 안 계산(verify_js/recalc_lo.cjs 결과)과 리브레오피스 다시 계산 값(<golden>/lo)을 칸마다 견준다.
#   python3 -I recalc_lo.py <golden 폴더> <recalc json> <master_checked.json>
# 같음: 숫자는 상대 오차 1e-9 이내, 글자·참거짓은 그대로, 빈칸과 "" 는 같은 것. 엑셀과 리브레오피스가 원래 다르게 계산하는 칸(KNOWN)은 따로 셈.
import sys, os, json, re, datetime, warnings
import openpyxl
from openpyxl.utils.datetime import to_excel

KNOWN = {('시험기록부_PAHs.xlsx', '계산과정', 'D%d' % r) for r in range(102, 109)}   # 빈 MATCH 열쇠: 엑셀 "" (엔진도 같음), 리브레오피스 0
ERR = {'#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'}


def norm_lo(v):
    if v is None or v == '':
        return ('blank', None)
    if isinstance(v, bool):
        return ('bool', v)
    if isinstance(v, (int, float)):
        return ('num', float(v))
    if isinstance(v, (datetime.datetime, datetime.date)):
        return ('num', float(to_excel(v)))
    if isinstance(v, datetime.time):
        return ('num', (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400.0)
    if isinstance(v, str):
        return ('err', v) if v in ERR else ('str', v)
    return ('other', repr(v))


def norm_js(v):
    if v is None or v == '':
        return ('blank', None)
    if isinstance(v, bool):
        return ('bool', v)
    if isinstance(v, (int, float)):
        return ('num', float(v))
    if v == '#FAIL!':
        return ('failed', v)
    return ('err', v) if v in ERR else ('str', v)


def same(a, b):
    if a[0] != b[0]:
        return False
    if a[0] == 'num':
        x, y = a[1], b[1]
        return x == y or abs(x - y) <= 1e-9 * max(abs(x), abs(y))
    return a[1] == b[1]


def key(k):
    s, a = k.rsplit('!', 1)
    if s.startswith("'") and s.endswith("'"):
        s = s[1:-1].replace("''", "'")
    return s, a.replace('$', '')


def main():
    golden, js_path, master_path = sys.argv[1:4]
    warnings.simplefilter('ignore')
    d = json.load(open(js_path, encoding='utf8'))
    rows = json.load(open(master_path, encoding='utf8'))
    tot = dict(cells=0, same=0, diff=0, known=0, failed=0, missing=0)
    m_ok = m_n = cf_ok = cf_n = 0
    bad = []
    for f, r in sorted(d['files'].items()):
        lo_path = os.path.join(golden, 'lo', os.path.splitext(f)[0] + '.xlsx')
        lo = openpyxl.load_workbook(lo_path, data_only=True)
        gf = openpyxl.load_workbook(os.path.join(golden, f), keep_vba=f.endswith('m'))
        formulas = {(ws.title, c.coordinate) for ws in gf.worksheets for row in ws.iter_rows() for c in row
                    if c.data_type == 'f' or type(c.value).__name__ in ('ArrayFormula', 'DataTableFormula')}   # '=…' 로 시작하는 글자 칸은 빼고
        vals = {key(k): v for k, v in r['values'].items()}
        n = dict(cells=0, same=0, diff=0, known=0, failed=0, missing=0)
        for (s, a) in sorted(formulas):
            n['cells'] += 1
            if (s, a) not in vals:
                n['missing'] += 1; bad.append((f, s, a, 'engine 에 없음', None)); continue
            j, l = norm_js(vals[(s, a)]), norm_lo(lo[s][a].value)
            if j[0] == 'failed':
                n['failed'] += 1; bad.append((f, s, a, j, l)); continue
            if same(j, l):
                n['same'] += 1
            elif (f, s, a) in KNOWN:
                n['known'] += 1
            else:
                n['diff'] += 1; bad.append((f, s, a, j, l))
        for k in tot:
            tot[k] += n[k]
        # 기준표 결과 칸 (42칸: 결과 칸이 둘인 줄 포함)
        for row in (x for x in rows if x['file'] == f):
            for cell in [c.strip() for c in str(row['result']).split(',') if c.strip()]:
                m_n += 1
                j, l = norm_js(vals.get((row['sheet'], cell))), norm_lo(lo[row['sheet']][cell].value)
                if same(j, l):
                    m_ok += 1
                else:
                    bad.append((f, row['sheet'], cell, 'master', j, l))
        # computeFile (prepareZip 경로) 의 결과·상태·계산 칸
        for k, v in r['cf'].items():
            s, a = key(k)
            cf_n += 1
            if same(norm_js(v), norm_lo(lo[s][a].value)) or (f, s, a) in KNOWN:
                cf_ok += 1
            else:
                bad.append((f, s, a, 'computeFile', norm_js(v), norm_lo(lo[s][a].value)))
        print(f'{f:34} 수식 {n["cells"]:6} 같음 {n["same"]:6} 다름 {n["diff"]} 알려진 차이 {n["known"]} 계산 못 함 {n["failed"]} 빠짐 {n["missing"]}'
              f'  화면 계산 {r["allMs"]:.0f} ms (computeFile {r["cfMs"]:.0f} ms)')
    print(f'합계: 수식 칸 {tot["cells"]}, 같음 {tot["same"]}, 다름 {tot["diff"]}, 알려진 차이 {tot["known"]} (PAHs 계산과정!D102:D108), '
          f'계산 못 함 {tot["failed"]}, 빠짐 {tot["missing"]}')
    print(f'기준표 결과 칸 {m_ok}/{m_n} 같음 · computeFile 결과·상태·계산 칸 {cf_ok}/{cf_n} 같음 · 엔진 {d.get("version")}')
    for b in bad[:30]:
        print('  !!', b)
    sys.exit(0 if not bad else 1)


if __name__ == '__main__':
    main()
