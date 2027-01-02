# 검정곡선 칸 바로잡기 (rebuild_from_built.py 의 마지막 단계)
# 1) 사이안화수소·황화수소: page_split.down() 이 표를 한 줄 내릴 때 9번 「상관식」(D11)의 범위는 그대로라 가장 진한 표준이 빠지던 것
# 2) 암모니아 (BA) 2쪽의 13번 제목이 좁은 칸에서 네 줄로 접히던 것 → (H2O2) 와 같은 한 줄 제목
# 3) 수은·아세트알데하이드·폼알데하이드: 표준의 감응값(Area, Resp.)을 측정마다 비우는 입력 칸으로 (전에는 양식의 예시 값이 그대로 인쇄됨)
import re
from page_split import Book, ROW, height

D11 = {'사이안화수소': (28, 33), '황화수소': (28, 32)}   # 고치기 전 범위의 첫 줄·끝 줄
RESP = {'수은화합물': ('I36:I43', 'area', 'Area', 8), '아세트알데하이드': ('H32:H37', 'area', 'Resp.', 6), '폼알데하이드': ('H32:H37', 'area', 'Resp.', 6)}
key = lambda f: re.sub(r'^시험기록부_|\.xls\w$', '', f)


def fix(name, data, log=None):
    k = key(name)
    if k in D11:
        b = Book(data); sh = '시험기록부'; x = b.get(sh); lo, hi = D11[k]; m = re.search(r'<c r="D11"[^>]*>.*?</c>', x, re.S); t = m.group(0)
        if f'$I${lo}:$I${hi}' not in t: assert f'$I${lo + 1}:$I${hi + 1}' in t, k; return data
        n = t.count(f'${lo}:'); assert n and n == len(re.findall(rf'\${hi}\b', t)), (k, n)
        t = re.sub(rf'\${hi}\b', f'${hi + 1}', t.replace(f'${lo}:', f'${lo + 1}:')); t = re.sub(r'<v>.*?</v>', '', t, flags=re.S)
        b.put(sh, x[:m.start()] + t + x[m.end():])
        for p in b.parts:   # 그래프와 같은 범위
            if re.fullmatch(r'xl/charts/chart\d+\.xml', p): assert f'$I${lo + 1}:$I${hi + 1}' in b.text(p), (k, p)
        if log is not None: log.append(f'{name}: 상관식 범위 {lo + 1}~{hi + 1}행')
        return b.save()
    if k == '암모니아':
        b = Book(data); sh = '시험기록부(BA)'; x = b.get(sh)
        if '<mergeCell ref="B28:L28"/>' in x: return data
        r = ROW(28).search(b.get('시험기록부 (H2O2)')).group(0); st = dict(re.findall(r'<c r="([B-L])28" s="(\d+)"', r)); assert len(st) == 11
        x = re.sub(r'<c r="B28"[^>]*>.*?</c>', f'<c r="B28" s="{st["B"]}" t="inlineStr"><is><t>검량선 작성 및 관련 데이터</t></is></c>', x, count=1, flags=re.S)
        for c in 'CDEFGHIJKL': x, n = re.subn(rf'(<c r="{c}28" s=")\d+"', rf'\g<1>{st[c]}"', x, count=1); assert n == 1, c
        x = height(x.replace('</mergeCells>', '<mergeCell ref="B28:L28"/></mergeCells>', 1), 28, 30); x = re.sub(r'<mergeCells count="\d+"', f'<mergeCells count="{x.count("<mergeCell ")}"', x)
        b.put(sh, x)
        if log is not None: log.append(f'{name}: (BA) 13번 제목 한 줄')
        return b.save()
    return data


def entry(E):   # 감응값 칸: 사이안화수소의 Absorbance 와 같은 「기록만」 칸 (계산에는 안 들어감)
    n = 0
    for f, e in E.items():
        if key(f) not in RESP: continue
        rg, u, lab, k = RESP[key(f)]; c = '시험기록부!' + rg; e['fields'] = [x for x in e['fields'] if x['c'] != c]; rec = e.setdefault('record', [])
        if not any(x['c'] == c for x in rec): rec.append({'c': c, 'g': 'ana', 'k': 'abs', 'u': u, 'lab': lab, 'pol': 'sample', 'grid': {'rows': [f'표준 {i + 1}' for i in range(k)]}}); n += 1
    assert n == len(RESP), n; return n
