# 허가배출기준을 다른 장에서 그대로 가져오는 칸: 원래 칸이 비면 0 이 아니라 빈칸
#   암모니아 「시험기록부(BA)」·「시험기록부 (전체)」 K17 ='시험기록부 (H2O2)'!K17 → 측정에서 기준을 넣지 않아 H2O2 장 K17 이 비면 0 으로 읽혀
#   기준이 「0」으로 찍히고 모든 값이 「(초과)」가 되던 것. (중금속·VOCs 물질 장은 이미 =IF(첫 장 칸="","",첫 장 칸))
#   prefill_map.py 가 「첫 장 입력 표」로 읽는 꼴(=IF(x="","",x))과 겹치지 않게 &"" 를 붙인 꼴로 적는다 (이 칸은 계속 「원래 칸을 따르는 수식 칸」)
import re
from xmlbook import Book, esc, unesc

SRC = "'시험기록부 (H2O2)'!K17"
NEW = f'IF({SRC}&""="","",{SRC})'
CELLS = {'암모니아': [('시험기록부(BA)', 'K17'), ('시험기록부 (전체)', 'K17')]}


def fix(name, data, log=None):
    key = next((k for k in CELLS if k in name), None)
    if not key: return data
    b = Book(data); n = 0
    for sh, a in CELLS[key]:
        x = b.get(sh); m = re.search(rf'<c r="{a}"[^>]*>.*?</c>', x, re.S); assert m, (name, sh, a)
        f = re.search(r'<f>([^<]*)</f>', m.group(0)); assert f, (name, sh, a); old = unesc(f.group(1))
        if old == NEW: continue                      # 이미 고친 양식
        assert old == SRC, (name, sh, a, old)        # 모르는 식이면 멈춤
        b.put(sh, x[:m.start()] + m.group(0).replace(f.group(0), f'<f>{esc(NEW)}</f>') + x[m.end():]); n += 1
    for sh, a in CELLS[key]:                         # 고친 뒤 확인
        g = re.search(rf'<c r="{a}"[^>]*>.*?</c>', b.get(sh), re.S).group(0); assert f'<f>{esc(NEW)}</f>' in g, (name, sh, a)
    if log is not None: log.append(f'{name}: 허가배출기준을 따르는 칸 {n}개 (빈칸이면 빈칸)')
    return b.save() if n else data
