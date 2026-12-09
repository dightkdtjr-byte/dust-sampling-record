# 시험용: short_formulas.py 가 결과 칸 수식의 덩어리를 「중간 계산」 칸으로 옮긴 것을 다시 펼쳐 원래 모양의 수식으로
#   (경계값·초과 시험은 결과 수식 모양에서 계산값 칸·허가배출기준 칸을 찾으므로)
import re


def _helpers(ws, ref):
    """결과 칸 ref 의 중간 칸 {'$V$r': 식} (이름표 「<ref> 결과 칸 중간 계산」 아래)"""
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith(f'{ref} 결과 칸 중간 계산'):
                V, out, r = c.column + 1, {}, c.row + 1
                vl = ws.cell(r, V).column_letter
                while isinstance(ws.cell(r, V).value, str) and ws.cell(r, V).value.startswith('='):
                    out[f'${vl}${r}'] = ws.cell(r, V).value[1:]
                    r += 1
                return out
    return {}


def expand(ws, ref):
    f = ws[ref].value
    if not isinstance(f, str) or not f.startswith('='):
        return str(f)
    hs = _helpers(ws, ref)
    if not hs:
        return f
    # 건너뜀 칸(맨 위, OR(...) 조건)의 래퍼 IF($V$g,"",식) 은 벗김: 펼친 결과 수식은 그 조건을 이미 맨 앞에서 거름
    keys = list(hs)
    def body(k):
        e = hs[k]
        for g in keys:
            p = f'IF({g},"",'
            if e.startswith(p) and e.endswith(')'):
                return e[len(p):-1]
        return e
    # 덩어리를 글자 그대로 옮겼으므로 괄호 없이 되돌리면 원래 수식
    for _ in range(10):
        new = re.sub(r'\$[A-Z]{1,3}\$\d+', lambda m: body(m.group(0)) if m.group(0) in hs else m.group(0), f)
        if new == f:
            break
        f = new
    return f
