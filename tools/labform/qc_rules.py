# 정확도·정밀도 대조: 기록부 「시험 기초자료」의 정확도·정밀도 값과 공정시험기준 원문 기준(정도관리 목표)
#   기록부 값: 기준 줄의 방법검출한계 칸(mdl_cell)이 있는 표에서 머리 칸이 「정확도」·「정밀도」로 시작하는 칸의 바로 아래 칸들
#              (비소처럼 두 줄이면 두 값 모두). 다른 칸을 가리키는 수식이면 그 칸 값을 따라간다 (암모니아 (전체) → (H2O2))
#   원문 기준: ES 원문 글에서 「정밀도는 10 % 이내, 정확도는 (75 ～ 125) % 이내」 또는 「정밀도: 10 % 이내 정확도: 75 % ～ 125 % 범위 내」
#              같은 번호의 원문 글이 없으면 같은 방법 번호(예: 01310.1e → 01310.1d)의 글을 쓰고 그 사실을 적는다
import os, re, glob, warnings
warnings.filterwarnings('ignore')

TXT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'work', 'ref_zip', 'txt')
_SQ = lambda s: re.sub(r'\s+', ' ', s)


def _txt_for(code):
    if not code or not os.path.isdir(TXT):
        return None, None
    fs = glob.glob(os.path.join(TXT, f'ES {code} *.txt'))
    if fs:
        return fs[0], code
    m = re.match(r'(\d{5}\.\d+)[a-z]?$', code)
    if m:
        fs = sorted(glob.glob(os.path.join(TXT, f'ES {m.group(1)}[a-z] *.txt')) + glob.glob(os.path.join(TXT, f'ES {m.group(1)} *.txt')))
        if fs:
            return fs[-1], re.match(r'ES (\S+)', os.path.basename(fs[-1])).group(1)
    return None, None


def criteria(code):
    """원문 정도관리 목표 → dict(prec_max, acc_lo, acc_hi, src, text) 또는 None"""
    p, used = _txt_for(code)
    if not p:
        return None
    t = _SQ(open(p, encoding='utf8').read())
    t = t.replace('∼', '～').replace('~', '～')
    pm = re.search(r'정밀도(?:는|:)\s*(\d+(?:\.\d+)?)\s*%\s*이내', t)
    am = re.search(r'정확도(?:는|:)\s*\(?\s*(\d+(?:\.\d+)?)\s*%?\s*～\s*(\d+(?:\.\d+)?)\s*\)?\s*%', t)
    if not pm and not am:
        return None
    a, b = (pm or am).start(), max((pm or am).end(), (am or pm).end())
    hi = float(am.group(2)) if am else None
    if am and am.group(2).startswith('1252'):     # 원문 글 뽑기에서 위첨자 2가 붙은 것 (ES 01509.1d 「125 %」 뒤 R² 의 2)
        hi = 125.0
    return dict(prec_max=float(pm.group(1)) if pm else None,
                acc_lo=float(am.group(1)) if am else None, acc_hi=hi,
                src=f'ES {used}' + ('' if used == code else f' (기록부 시험방법 ES {code}의 같은 방법 원문)'),
                text=t[max(0, a - 10):b + 15].strip())


def _val(wb, ws, cell, depth=0):
    v = cell.value
    if isinstance(v, str) and v.startswith('=') and depth < 4:
        m = re.fullmatch(r"=\s*(?:'([^']+)'|([^!'\s]+))!\$?([A-Z]{1,3})\$?(\d+)", v.strip())
        if m:
            sh = m.group(1) or m.group(2)
            if sh in wb.sheetnames:
                ws2 = wb[sh]
                return _val(wb, ws2, ws2[f'{m.group(3)}{m.group(4)}'], depth + 1)
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    try:
        return float(str(v).strip())
    except Exception:
        return None


def values(wb, sheet, mdl_cell):
    """기록부 정확도·정밀도 값: {'acc': [(칸, 값)], 'prec': [(칸, 값)]}"""
    import openpyxl
    if sheet not in wb.sheetnames or not mdl_cell:
        return None
    ws = wb[sheet]
    m = re.match(r'([A-Z]+)(\d+)', str(mdl_cell))
    if not m:
        return None
    mr = int(m.group(2))
    out = {}
    for rr in range(max(1, mr - 8), mr + 1):
        for c in range(1, min(ws.max_column, 80) + 1):
            v = ws.cell(rr, c).value
            if not isinstance(v, str):
                continue
            t = re.sub(r'\s', '', v)
            for k, w in (('acc', '정확도'), ('prec', '정밀도')):
                if t.startswith(w) and k not in out:
                    got = []
                    for r2 in range(rr + 1, rr + 4):
                        x = ws.cell(r2, c)
                        if x.value is None or (isinstance(x.value, str) and not x.value.startswith('=') and _val(wb, ws, x) is None):
                            break
                        xv = _val(wb, ws, x)
                        if xv is None:
                            break
                        got.append((x.coordinate, xv))
                    if got:
                        out[k] = got
    return out or None


def build(golden, rows):
    """기준 줄마다 qc = {acc:[[칸,값]], prec:[[칸,값]], crit:{...}}. 기초자료 표에 정확도·정밀도 칸이 없는 기록부(먼지·SOx)는 None"""
    import openpyxl
    wbs, res = {}, {}
    for r in rows:
        f = r['file']
        if f not in wbs:
            p = os.path.join(golden, f)
            wbs[f] = openpyxl.load_workbook(p, keep_vba=f.endswith('m')) if os.path.exists(p) else None
        wb = wbs[f]
        if wb is None:
            continue
        v = values(wb, r['sheet'], r.get('mdl_cell'))
        if not v:
            continue
        R = r.get('ref') or {}
        crit = criteria(R.get('via') or R.get('code'))
        res[f"{f}|{r['row']}"] = dict(acc=[list(x) for x in v.get('acc', [])], prec=[list(x) for x in v.get('prec', [])], crit=crit)
    return res


if __name__ == '__main__':
    import sys, json
    rows = json.load(open(sys.argv[2], encoding='utf8'))
    q = build(sys.argv[1], rows)
    for k, v in q.items():
        print(k[6:40], v['acc'], v['prec'], (v['crit'] or {}).get('prec_max'), (v['crit'] or {}).get('acc_lo'), (v['crit'] or {}).get('acc_hi'), (v['crit'] or {}).get('src'))
    print(len(q), '줄')
