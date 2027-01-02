# 벤조(a)피렌 기록부의 표준물질 표에 동위원소 치환 내부표준물질(서로게이트) 5줄 (사용자 요청 2027-01-02, ES 01525.1a 표 2·3·4)
# 시료채취용 d14-Terphenyl · 전처리용 d12-Benzo(a)pyrene, d10-Fluoranthene · 주사기첨가용 d12-Benzo(e)pyrene, d10-Pyrene : 회수율·RRF 계산에 이미 쓰는 것과 같은 5종
# 제조사·파기일·농도·번호는 원본에 없어 빈칸 (프로그램의 「표준물질」에서 한 번 적으면 들어감)
# 30~38행(검정곡선 표)을 5줄 내리고 그래프 칸(39~51행)을 44~51행으로: 52행(회수율)부터는 칸 번호가 그대로. 그래프 높이도 그대로 (줄 높이를 키움)
import io, re, zipfile
NAMES = ['d14-Terphenyl', 'd12-Benzo(a)pyrene', 'd10-Fluoranthene', 'd12-Benzo(e)pyrene', 'd10-Pyrene']
N = len(NAMES); HT = 30 * 13 / 8; EMU = 12700


def fix(name, data, log=None):
    if 'PAHs' not in name: return data
    zi = zipfile.ZipFile(io.BytesIO(data)); P = {i.filename: zi.read(i.filename) for i in zi.infolist()}; sh = 'xl/worksheets/sheet1.xml'; x = P[sh].decode('utf8')
    if NAMES[-1] in x: return data   # 이미 넣은 양식
    row = lambda r: re.search(rf'<row r="{r}"[^>]*>.*?</row>', x, re.S).group(0)
    assert 'xl/calcChain.xml' not in P and '<dataValidation' not in x and re.search(r'<c r="A29"[^>]*><v>', row(29)) and row(38).count('<f>') == 4 and not re.search(r'<f [^>]*>', ''.join(row(r) for r in range(28, 52)))
    def move(t, a, b):   # a행 → b행 (L·M열 차트 자료 식은 같은 줄의 F·H를 봄)
        t = t.replace(f'<row r="{a}"', f'<row r="{b}"', 1); t = re.sub(rf'<c r="([A-Z]+){a}"', rf'<c r="\g<1>{b}"', t)
        return re.sub(rf'<c r="[LM]{b}"><f>[^<]*</f>', lambda m: re.sub(rf'\b([FH]){a}\b', rf'\g<1>{b}', m.group(0)), t)
    tall = lambda t: re.sub(r' ht="30"', f' ht="{HT:g}"', t, count=1)
    new = []
    for i, n in enumerate(NAMES):
        t = re.sub(r'<c r="([A-Z]+29)"( s="\d+")[^>]*>(?:<v>[^<]*</v>)</c>', r'<c r="\1"\2/>', row(29)); t = move(t, 29, 30 + i); assert '<v>' not in t
        t, k = re.subn(rf'(<c r="A{30 + i}" s="\d+")/>', rf'\1 t="inlineStr"><is><t>{n}</t></is></c>', t); assert k == 1; new.append(t)
    new += [move(row(r), r, r + N) for r in range(30, 39)]
    new += [tall(move(row(39), 39, 44)), *(tall(row(r)) for r in range(45, 52))]
    i, j = x.index(row(30)), x.index(row(51)) + len(row(51)); x = x[:i] + ''.join(new) + x[j:]
    def mg(m):
        a, r1, b, r2 = m.groups(); r1, r2 = int(r1), int(r2)
        if (r1, r2) == (39, 51): return f'<mergeCell ref="{a}44:{b}51"/>'
        assert not (r1 < 30 <= r2 or r1 < 52 <= r2) and not 39 <= r1 <= 51, m.group(0)
        out = f'<mergeCell ref="{a}{r1 + N}:{b}{r2 + N}"/>' if 30 <= r1 <= 38 else m.group(0)
        return out + ''.join(f'<mergeCell ref="{a}{30 + i}:{b}{30 + i}"/>' for i in range(N)) if r1 == 29 else out
    x = re.sub(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', mg, x); x = re.sub(r'<mergeCells count="\d+"', f'<mergeCells count="{x.count("<mergeCell ")}"', x); P[sh] = x.encode('utf8')
    d = P['xl/drawings/drawing1.xml'].decode('utf8'); a = re.search(r'(<xdr:from><xdr:col>\d+</xdr:col><xdr:colOff>\d+</xdr:colOff><xdr:row>)38(</xdr:row><xdr:rowOff>\d+</xdr:rowOff></xdr:from><xdr:to><xdr:col>\d+</xdr:col><xdr:colOff>\d+</xdr:colOff><xdr:row>50</xdr:row><xdr:rowOff>)(\d+)', d)
    assert a and d.count('<xdr:to>') == 1 and all(int(r) < 29 or r == '38' for r in re.findall(r'<xdr:from>.*?<xdr:row>(\d+)<', d, re.S))   # 움직일 그림은 검정곡선 그래프뿐
    P['xl/drawings/drawing1.xml'] = (d[:a.start()] + a.group(1) + str(38 + N) + a.group(2) + str(int(a.group(3)) + round((HT - 30) * EMU)) + d[a.end():]).encode('utf8')
    c = P['xl/charts/chart1.xml'].decode('utf8'); c, k = re.subn(r'(<c:f>시험기록부!\$([LM])\$)31(:\$\2\$)38<', rf'\g<1>{31 + N}\g<3>{38 + N}<', c); assert k == 2; P['xl/charts/chart1.xml'] = c.encode('utf8')
    for f in P:   # 다른 시트가 옮긴 칸을 보지 않는지
        if re.match(r'xl/worksheets/sheet\d+\.xml$', f) and f != sh: assert not re.search(r"시험기록부'?!\$?[A-Z]+\$?(3\d|4\d|5[01])\b", P[f].decode('utf8')), f
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, P[i.filename], zipfile.ZIP_DEFLATED)
    if log is not None: log.append(f'{name}: 표준물질 표에 내부표준물질 {N}줄')
    return out.getvalue()
