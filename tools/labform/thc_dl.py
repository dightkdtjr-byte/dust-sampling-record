# 공정시험기준 원문에 방법검출한계 제시값이 없는 가스 항목: 「시험 기초자료」 검출한계 칸의 양식 값을 「-」로 (먼지처럼. 실험실에서 정한 값은 QA/QC에 넣음)
#   총탄화수소 3 ppm · 황산화물·질소산화물·일산화탄소 5 ppm
import io, re, zipfile

CELLS = [('총탄화수소', '시험기록부', ['I14'], '3'), ('SOx', '시험기록부-SOx, CO, NOx', ['I18', 'I19', 'I20'], '5')]


def fix(name, data):
    hit = next((c for c in CELLS if c[0] in name), None)
    if not hit: return data
    _, sheet, refs, old = hit
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}
    wb = parts['xl/workbook.xml'].decode('utf8'); rid = re.search(r'<sheet [^>]*name="' + re.escape(sheet) + r'"[^>]*r:id="([^"]+)"', wb).group(1)
    rel = parts['xl/_rels/workbook.xml.rels'].decode('utf8'); tag = next(x for x in re.findall(r'<Relationship [^>]*>', rel) if f'Id="{rid}"' in x)
    p = re.search(r'Target="([^"]+)"', tag).group(1).lstrip('/'); p = p if p.startswith('xl/') else 'xl/' + p
    x = parts[p].decode('utf8')
    for ref in refs:
        x, k = re.subn(rf'<c r="{ref}"((?: s="\d+")?)(?: t="n")?><v>{old}(?:\.0)?</v></c>', rf'<c r="{ref}"\1 t="inlineStr"><is><t>-</t></is></c>', x); assert k <= 1
        if not k: assert re.search(rf'<c r="{ref}"[^>]*inlineStr', x), f'{name} {ref}'
    parts[p] = x.encode('utf8'); out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    return out.getvalue()
