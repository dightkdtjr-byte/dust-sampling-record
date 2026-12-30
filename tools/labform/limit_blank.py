# 허가배출기준을 다른 장에서 그대로 가져오는 칸: 원래 칸이 비면 0 이 아니라 빈칸
#   암모니아 「시험기록부(BA)」·「시험기록부 (전체)」 K17 ='시험기록부 (H2O2)'!K17 → 측정에서 기준을 넣지 않아 H2O2 장 K17 이 비면 0 으로 읽혀
#   기준이 「0」으로 찍히고 모든 값이 「(초과)」가 되던 것. (중금속·VOCs 물질 장은 이미 =IF(첫 장 칸="","",첫 장 칸))
#   prefill_map.py 가 「첫 장 입력 표」로 읽는 꼴(=IF(x="","",x))과 겹치지 않게 &"" 를 붙인 꼴로 적는다 (이 칸은 계속 「원래 칸을 따르는 수식 칸」)
import re
from xmlbook import Book, esc, unesc

SRC = "'시험기록부 (H2O2)'!K17"
NEW = f'IF({SRC}&""="","",{SRC})'
CELLS = {'암모니아': [('시험기록부(BA)', 'K17'), ('시험기록부 (전체)', 'K17')]}
# 첫 장 요약표의 허가배출기준 칸: 그 줄 물질 장의 기준 칸을 그대로 가져옴 (=INDIRECT("'"&A12&"'!J17")) → 받은 엑셀에서 물질 장의 기준 칸을 지우면 요약표에 「0」이 찍히던 것.
#   물질 장 칸에 기준이 있으면 그 글 그대로, 비면 빈칸. 줄마다 원래 있던 IFERROR 감싸기는 그대로 둠
SUMMARY = {'중금속': ('시험기록부-금속화합물', range(12, 19), 'J17'), 'VOCs': ('시험기록부-VOCs', range(26, 41), 'I27')}


def _summary(name, b):
    key = next((k for k in SUMMARY if k in name), None)
    if not key: return 0
    sh, rows, src = SUMMARY[key]; x = b.get(sh); n = 0
    for r in rows:
        ind = f'INDIRECT("\'"&A{r}&"\'!{src}")'; new = f'IF({ind}&""="","",{ind})'; m = re.search(rf'<c r="G{r}"[^>]*>.*?</c>', x, re.S); assert m, (name, sh, r)
        f = re.search(r'(<f\b[^>]*>)([^<]*)</f>', m.group(0)); assert f, (name, sh, r); old = unesc(f.group(2))
        if old in (new, f'IFERROR({new},"")'): continue      # 이미 고친 양식
        assert old in (ind, f'IFERROR({ind},"")'), (name, sh, r, old)   # 모르는 식이면 멈춤
        c = re.sub(r'<v>[^<]*</v>', '', m.group(0).replace(f.group(0), f.group(1) + esc(old.replace(ind, new)) + '</f>')); c = re.sub(r'^(<c\b[^>]*?)\s+t="\w+"', r'\1', c)   # 저장된 값은 지움 (받을 때 다시 계산)
        x = x[:m.start()] + c + x[m.end():]; n += 1
    if n: b.put(sh, x)
    return n


def fix(name, data, log=None):
    key = next((k for k in CELLS if k in name), None)
    if not key and not any(k in name for k in SUMMARY): return data
    b = Book(data); n = _summary(name, b)
    if not key:
        if n and log is not None: log.append(f'{name}: 요약표 허가배출기준 칸 {n}개 (물질 장 칸이 비면 빈칸)')
        return b.save() if n else data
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
