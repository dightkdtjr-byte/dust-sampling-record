# 검증 방식 23: 파일 내부 연결 검사 — 모든 .rels 연결(외부 링크 제외)의 대상 파일이 실제로 있는지, 모든 부품의 형식 선언이
# [Content_Types].xml에 있는지, 시트 XML의 r:id가 그 시트 .rels에 있는지. 끊어진 연결이 있으면 엑셀이 "복구" 경고를 띄울 수 있다.
#   같은 확장자(대소문자만 달라도)를 두 번 선언했는지도 본다.
#   python3 -I tools/labform/pkg_check.py <기록부 폴더>
import sys, os, re, glob, zipfile, posixpath

bad = 0; n = 0
for p in sorted(glob.glob(os.path.join(sys.argv[1], '*.xls[xm]'))):
    z = zipfile.ZipFile(p); names = set(z.namelist()); probs = []
    ct = z.read('[Content_Types].xml').decode()
    dlist = [m.lower() for m in re.findall(r'<Default Extension="([^"]+)"', ct)]
    defaults = set(dlist)
    probs += [f'같은 확장자 형식 선언 두 번 ({e})' for e in sorted(defaults) if dlist.count(e) > 1]   # 대소문자만 다른 것도 OPC 위반
    overrides = set(re.findall(r'<Override PartName="/([^"]+)"', ct))
    for nm in names:
        if nm.endswith('/'):
            continue
        if nm not in overrides and nm.rsplit('.', 1)[-1].lower() not in defaults and nm != '[Content_Types].xml':
            probs.append(f'형식 선언 없음 {nm}')
    for o in overrides:
        if o not in names:
            probs.append(f'형식 선언만 있고 파일 없음 {o}')
    for rp in [x for x in names if x.endswith('.rels')]:
        base = posixpath.dirname(posixpath.dirname(rp))           # xl/worksheets/_rels/sheet1.xml.rels → xl/worksheets
        ids = set()
        for m in re.finditer(r"<Relationship\b([^>]*)/>", z.read(rp).decode("utf-8", "replace")):
            a = m.group(1)
            ids.add((re.search(r'Id="([^"]+)"', a) or [0, ''])[1])
            if 'TargetMode="External"' in a:
                continue
            t = re.search(r'Target="([^"]+)"', a).group(1)
            tgt = t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join(base, t))
            n += 1
            if tgt not in names:
                probs.append(f'끊어진 연결 {rp} → {t}')
        src = posixpath.join(base, posixpath.basename(rp)[:-5])
        if src in names and src.endswith('.xml'):
            used = set(re.findall(r'\br:(?:id|embed|link|pict)="([^"]+)"', z.read(src).decode("utf-8", "replace")))
            for u in used - ids:
                probs.append(f'{src}의 r:id="{u}"가 .rels에 없음')
    if probs:
        bad += 1
        print(f'✖ {os.path.basename(p)}: ' + '; '.join(sorted(set(probs))[:6]) + (f' 외 {len(set(probs)) - 6}건' if len(set(probs)) > 6 else ''))
print(f'파일 내부 연결 검사: 파일 {len(glob.glob(os.path.join(sys.argv[1], "*.xls[xm]")))}개, 연결 {n}개, 문제 있는 파일 {bad}개')
