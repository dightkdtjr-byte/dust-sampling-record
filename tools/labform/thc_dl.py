# 총탄화수소: 공정시험기준 원문에 방법검출한계 제시값이 없음 → 「시험 기초자료」 검출한계 칸의 양식 값 3 을 「-」로 (실험실에서 정한 값은 QA/QC에 넣음)
import io, re, zipfile


def fix(name, data):
    if '총탄화수소' not in name: return data
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}
    wb = parts['xl/workbook.xml'].decode('utf8'); rid = re.search(r'<sheet [^>]*name="시험기록부"[^>]*r:id="([^"]+)"', wb).group(1)
    rel = parts['xl/_rels/workbook.xml.rels'].decode('utf8'); tag = next(x for x in re.findall(r'<Relationship [^>]*>', rel) if f'Id="{rid}"' in x)
    p = re.search(r'Target="([^"]+)"', tag).group(1).lstrip('/'); p = p if p.startswith('xl/') else 'xl/' + p
    x, k = re.subn(r'<c r="I14"((?: s="\d+")?)(?: t="n")?><v>3(?:\.0)?</v></c>', r'<c r="I14"\1 t="inlineStr"><is><t>-</t></is></c>', parts[p].decode('utf8')); assert k <= 1
    if not k: assert re.search(r'<c r="I14"[^>]*inlineStr', x), '총탄화수소 I14'
    parts[p] = x.encode('utf8'); out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    return out.getvalue()
