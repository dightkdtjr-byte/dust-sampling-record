# 표준물질 표의 첫 머리글을 모든 기록부에서 「표준물질」로 (사용자 결정 2027-01-02). 예전: 표준물질명(중금속·염화수소 …) · 표준용액(사이안화수소·이황화탄소·이황화메틸·VOCs) · 표준물질 사용시약(황화수소·암모니아)
import io, re, zipfile
WANT = {'CS2': 1, 'PAHs': 1, 'VOCs': 12, '브로민화합물': 1, '비소화합물': 2, '사이안화수소': 1, '수은화합물': 1, '아세트알데하이드': 1, '암모니아': 3, '염화수소': 1, '이황화메틸': 1, '중금속': 7, '페놀화합물': 1, '폼알데하이드': 1, '플루오린화합물': 1, '황화수소': 1}   # 기록부마다 바뀌는 칸 수


def fix(name, data, log=None):
    key = re.sub(r'^시험기록부_|\.xls[xm]$', '', name)
    if key not in WANT: return data
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}; p = 'xl/sharedStrings.xml'; s = parts[p].decode('utf8'); hit = []; n = [-1]
    def one(m):
        n[0] += 1; t = re.fullmatch(r'<si>(<t(?: [^>]*)?>)(표준물질 ?명|표준용액|표준물질 ?사용시약)</t>(.*?)</si>', m.group(0), re.S)
        if not t: return m.group(0)
        hit.append(n[0]); return f'<si><t>표준물질</t>{t.group(3)}</si>'
    s = re.sub(r'<si>.*?</si>|<si/>', one, s, flags=re.S)
    if not hit: return data   # 이미 바꾼 양식
    cells = [c for f in parts if re.match(r'xl/worksheets/sheet\d+\.xml$', f) for c, v in re.findall(r'<c r="([A-Z]+\d+)"[^>]*t="s"[^>]*><v>(\d+)</v>', parts[f].decode('utf8')) if int(v) in hit]
    assert len(cells) == WANT[key] and all(c[0] == 'A' and c[1:].isdigit() for c in cells), (name, cells)   # 표 머리글(A열)에만 쓰인 글자
    parts[p] = s.encode('utf8'); out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    if log is not None: log.append(f'{name}: 표준물질 표 머리글 「표준물질」 {len(cells)}칸')
    return out.getvalue()
