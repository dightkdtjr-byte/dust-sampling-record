# 수은화합물 시험기록부 8번 「분석기기 조작조건」: 기기 출력지 한 장(다른 날 로우데이터)을 통째로 넣고 위쪽만 잘라 보이던 그림을 빼고, 그 조건을 글자로 적는다.
# 자르기를 읽지 않는 화면·프로그램에서는 로우데이터가 그대로 보였고, 파일 안에도 다른 시료 값이 남아 있었다. rawdata 시트는 건드리지 않는다.
import io, re, zipfile
TEXT = ' 1) Pretreatment : without\n 2) (1+1) H₂SO₄ : 0.9 mL\n 3) 10 w/v% SnCl₂ : 0.5 mL\n 4) Measurement time (s) : 120'


def fix(data):
    """엑셀 바이트 → 고친 바이트. 이미 고쳤거나 그림이 없으면 그대로"""
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}
    dp, sp = 'xl/drawings/drawing1.xml', 'xl/worksheets/sheet1.xml'; rp = 'xl/drawings/_rels/drawing1.xml.rels'
    d = parts[dp].decode('utf8'); hit = [a for a in re.findall(r'<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>', d, re.S) if '<a:srcRect ' in a and '<xdr:row>9</xdr:row>' in a]
    if not hit: return data
    assert len(hit) == 1, '조작조건 그림이 하나가 아님'
    rid = re.search(r'r:embed="([^"]+)"', hit[0]).group(1); d = d.replace(hit[0], ''); parts[dp] = d.encode('utf8')
    if f'"{rid}"' not in d:
        rel = parts[rp].decode('utf8'); m = re.search(rf'<Relationship\b[^>]*Id="{rid}"[^>]*/>', rel); img = 'xl/' + re.search(r'Target="\.\./([^"]+)"', m.group()).group(1)
        parts[rp] = rel.replace(m.group(), '').encode('utf8'); base = img.rsplit('/', 1)[1]
        if not any(('/' + base).encode() in v for n, v in parts.items() if n.endswith('.rels')): del parts[img]
    x, n = re.subn(r'<c r="D10" s="(\d+)"[^>]*?(?:/>|>.*?</c>)', lambda m: f'<c r="D10" s="{m.group(1)}" t="inlineStr"><is><t xml:space="preserve">{TEXT}</t></is></c>', parts[sp].decode('utf8'), count=1, flags=re.S)
    assert n == 1, 'D10 칸 없음'; parts[sp] = x.encode('utf8')
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist():
            if i.filename in parts: zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    return out.getvalue()
