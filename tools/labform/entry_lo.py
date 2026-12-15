# 값 넣기 시험 (v2.5 S1 시험 5·6) 견주기: verify_js/entry_lo.cjs 가 내려받은 기록부를 리브레오피스로 다시 계산해
#   (가) 리브레오피스 값 = 화면 값 (표시 칸·계산값·산소 보정값·최종값)
#   (나) 내려받은 파일의 저장값(엔진이 쓴 캐시) = 화면 값
#   (다) 새는 값 없음: ENTRY 칸 = 친 값 또는 빈칸 (이름 규칙 칸도 시료번호 없으면 빈칸) · 양식 값 칸(constant·batch) = 양식 그대로
#        · ENTRY 밖 글자·숫자 칸(수식 아닌 칸) = 양식 그대로 ('기준' 시트와 기본정보가 쓰는 칸만 뺌) · 기기 자료 시트 그대로
#   python3 -I entry_lo.py <출력 폴더> <golden 폴더> [--no-lo]
# 같음: 숫자는 상대 오차 1e-9 이내, 글자는 그대로, 빈칸과 "" 는 같은 것 (recalc_lo.py 와 같은 규칙). 값은 출력하지 않고 칸 이름만.
import sys, os, json, subprocess, warnings, collections
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ERR = {'#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'}


def norm(v):
    if v is None or v == '':
        return ('blank', None)
    if isinstance(v, bool):
        return ('bool', v)
    if isinstance(v, (int, float)):
        return ('num', float(v))
    if isinstance(v, str):
        return ('err', v) if v in ERR else ('str', v)
    return ('other', repr(v))


def same(a, b):
    if a[0] != b[0]:
        return False
    if a[0] == 'num':
        x, y = a[1], b[1]
        return x == y or abs(x - y) <= 1e-9 * max(abs(x), abs(y))
    return a[1] == b[1]


def screen_norm(v, as_text=False):  # noqa   # 화면 값: 계산값·최종값은 엔진 값 그대로, 표시 칸은 글자(숫자면 숫자 모양 글자)
    if as_text:
        if v is None or v == '':
            return ('blank', None)
        try:
            return ('num', float(v))
        except ValueError:
            return ('str', v)
    return norm(v)


def split(c):
    s, a = c.rsplit('!', 1)
    return s, a


def raw_cells(wb):   # 수식 아닌 칸 값 {(시트, 칸): 값}
    out = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is None or c.data_type == 'f' or type(c.value).__name__ in ('ArrayFormula', 'DataTableFormula'):
                    continue
                out[(ws.title, c.coordinate)] = c.value
    return out


def formula_cells(wb):
    return {(ws.title, c.coordinate) for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if c.data_type == 'f' or type(c.value).__name__ in ('ArrayFormula', 'DataTableFormula')}


def main():
    out, golden = sys.argv[1:3]
    use_lo = '--no-lo' not in sys.argv
    warnings.simplefilter('ignore')
    d = json.load(open(os.path.join(out, 'sets.json'), encoding='utf8'))
    if use_lo:
        for ch in sorted({os.path.dirname(s['path']) for s in d['sets']}):
            subprocess.run(['bash', os.path.join(HERE, 'lo.sh'), os.path.join(out, ch)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    tpl, tpl_raw, tpl_f = {}, {}, {}
    n = collections.Counter()
    bad = []

    def chk(kind, cond, where):
        n[kind + (' 통과' if cond else ' 실패')] += 1
        if not cond:
            bad.append((kind, where))

    for s in d['sets']:
        f, p = s['file'], os.path.join(out, s['path'])
        if f not in tpl:
            tpl[f] = openpyxl.load_workbook(os.path.join(golden, f), keep_vba=f.endswith('m'))
            tpl_raw[f], tpl_f[f] = raw_cells(tpl[f]), formula_cells(tpl[f])
        tag = '%s #%d %s' % (os.path.basename(p), s['k'], s['name'])
        cached = openpyxl.load_workbook(p, data_only=True)
        dl = openpyxl.load_workbook(p, keep_vba=f.endswith('m'))
        lo = None
        if use_lo:
            lp = os.path.join(os.path.dirname(p), 'lo', os.path.splitext(os.path.basename(p))[0] + '.xlsx')
            if os.path.exists(lp):
                lo = openpyxl.load_workbook(lp, data_only=True)
            chk('리브레오피스 파일', lo is not None, tag)
        # (가)(나) 결과 칸
        for r in s['results']:
            sc = next(x for x in s['screen'] if x['row'] == r['row'])
            for k in ('display', 'calc', 'calcO2', 'final'):
                c = r.get(k)
                if not c:
                    continue
                sh, a = split(c)
                if k == 'display':   # 표시 칸: 글자 칸은 글자 그대로, 숫자 칸은 화면 글자(15자리)를 숫자로
                    def eqd(got, t=sc['d']):
                        if got[0] == 'num':
                            return same(got, screen_norm(t, True))
                        return same(got, ('blank', None) if (t or '') == '' else norm(t))   # 화면 글자가 #DIV/0! 같은 오류면 오류 값으로 견줌
                else:
                    want = screen_norm(sc[k])
                    def eqd(got, want=want):
                        return same(got, want)
                got_c = norm(cached[sh][a].value)
                chk('저장값=화면 ' + k, eqd(got_c), '%s %s %s' % (tag, c, got_c[0]))
                if lo is not None:
                    got_l = norm(lo[sh][a].value)
                    chk('리브레오피스=화면 ' + k, eqd(got_l), '%s %s %s' % (tag, c, got_l[0]))
            chk('화면 카드=표시 칸', sc['shown'].strip() == (sc['d'] or '').strip() or (sc['shown'] == '—' and not sc['d']), '%s 행 %s' % (tag, r['row']))
        # (다) 새는 값
        typed = s['typed']
        ent = {}
        for u in s['units']:
            ent[tuple(split(u['c']))] = u
        drow = raw_cells(dl)
        for (sh, a), u in ent.items():
            v = dl[sh][a].value
            c = sh + '!' + a
            if c in typed and str(typed[c]).strip() != '':
                try:
                    ok = isinstance(v, (int, float)) and float(v) == float(typed[c])
                except ValueError:
                    ok = False
                chk('친 값 그대로', ok, '%s %s' % (tag, c))
            elif u['pol'] in ('constant', 'batch') and u['g'] != 'name':
                chk('양식 값 그대로', same(norm(v), norm(tpl[f][sh][a].value)), '%s %s' % (tag, c))
            elif u['g'] == 'name':
                w = next((x for x in s['writes'] if x[0] == sh and x[1] == a), None)
                want = norm(tpl[f][sh][a].value) if w is None else norm(w[2] if w[2] != '' else None)
                chk('이름 칸 (규칙·양식)', same(norm(v), want), '%s %s' % (tag, c))
            else:
                chk('빈칸 (예시 값 없음)', v is None or v == '', '%s %s' % (tag, c))
        skip = {tuple(split(c)) for c in s['infoCells']}
        keys = set(tpl_raw[f]) | set(drow)
        moved = [k for k in keys if k not in ent and k not in skip and k[0] != '기준' and k not in tpl_f[f]
                 and not same(norm(drow.get(k)), norm(tpl_raw[f].get(k)))]
        chk('ENTRY 밖 칸 양식 그대로', not moved, '%s %s' % (tag, ' '.join('%s!%s' % k for k in sorted(moved)[:6])))
    for k in sorted(n):
        print(k, n[k])
    for kind, where in bad[:40]:
        print('  ✕', kind, where)
    fails = sum(v for k, v in n.items() if k.endswith('실패'))
    print('entry_lo: 세트 %d · 견줌 %d · 실패 %d%s' % (len(d['sets']), sum(n.values()), fails, ' · 콘솔 오류 %d' % len(d.get('errors', [])) if d.get('errors') else ''))
    sys.exit(1 if fails or d.get('errors') else 0)


if __name__ == '__main__':
    main()
