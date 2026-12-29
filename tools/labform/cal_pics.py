# 중금속 양식의 「검정곡선」 시트에서 예전 검정곡선 캡처 그림(원소 7개)을 뺌. 표·칸·열 너비·인쇄 설정은 그대로 (기기 자료를 붙이는 자리)
import io, re, zipfile, posixpath as pp

SHEETS = [('중금속', '검정곡선')]


def _rel(xml, rid):
    tag = next(x for x in re.findall(r'<Relationship [^>]*>', xml) if f'Id="{rid}"' in x)
    return tag, re.search(r'Target="([^"]+)"', tag).group(1)


def fix(name, data, log=None):
    hit = next((s for k, s in SHEETS if k in name), None)
    if not hit: return data
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}; T = lambda p: parts[p].decode('utf8')
    rid = re.search(r'<sheet [^>]*name="' + re.escape(hit) + r'"[^>]*r:id="([^"]+)"', T('xl/workbook.xml')).group(1)
    sp = pp.normpath(pp.join('xl', _rel(T('xl/_rels/workbook.xml.rels'), rid)[1])); x = T(sp); d = re.search(r'<drawing\b[^>]*r:id="([^"]+)"[^>]*/>', x)
    if not d: return data   # 이미 뺌
    rp = pp.join(pp.dirname(sp), '_rels', pp.basename(sp) + '.rels'); tag, tg = _rel(T(rp), d.group(1)); dp = pp.normpath(pp.join(pp.dirname(sp), tg)); dx = T(dp)
    n = len(re.findall(r'<xdr:(?:twoCell|oneCell|absolute)Anchor\b', dx)); assert n == dx.count('<xdr:pic>') == 7, f'{name} {hit}: 그림 말고 다른 것이 있음 ({n})'
    dr = pp.join(pp.dirname(dp), '_rels', pp.basename(dp) + '.rels'); pics = {pp.normpath(pp.join(pp.dirname(dp), t)) for t in re.findall(r'Target="([^"]+)"', T(dr))}
    parts[sp] = x.replace(d.group(0), '').encode('utf8'); parts[rp] = T(rp).replace(tag, '').encode('utf8'); drop = {dp, dr}
    rest = ''.join(T(p) for p in parts if p.endswith('.rels') and p != dr); drop |= {p for p in pics if pp.basename(p) not in rest}   # 다른 시트도 쓰는 그림은 둠
    ct = T('[Content_Types].xml')
    for p in drop: ct = re.sub(r'<Override [^>]*PartName="/' + re.escape(p) + r'"[^>]*/>', '', ct)
    parts['[Content_Types].xml'] = ct.encode('utf8'); out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist():
            if i.filename not in drop: zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    if log is not None: log.append(f'{name} {hit}: 검정곡선 그림 {n}장 뺌')
    return out.getvalue()
