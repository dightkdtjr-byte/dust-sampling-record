# 기록부의 날짜 표시: 26. 10. 21. (띄어 쓰고 끝에 점, 채취기록부와 같게 월·일 두 자리). 표시 형식만 바꾸고 날짜 값은 그대로. 글자로 적힌 날짜(표준가스 파기일)도 같은 꼴로
import io, re, zipfile
CODE = 'yy&quot;. &quot;mm&quot;. &quot;dd&quot;.&quot;;;'   # ;; = 빈칸을 따라가는 칸(0)은 비워 보임


def shrink(st):   # 날짜 칸은 모두 「셀에 맞춤」: 칸이 좁아도 #### 로 나오지 않게
    ids = {re.search(r'numFmtId="(\d+)"', x).group(1) for x in re.findall(r'<numFmt [^>]*>', st) if CODE in x}
    def one(m):
        x = m.group(0)
        if re.search(r'numFmtId="(\d+)"', x).group(1) not in ids or 'shrinkToFit="1"' in x: return x
        x = re.sub(r' (?:wrapText|shrinkToFit)="[^"]*"', '', x)
        if '<alignment' in x: x = x.replace('<alignment', '<alignment shrinkToFit="1"', 1)
        elif x.endswith('/>'): x = x[:-2] + '><alignment shrinkToFit="1"/></xf>'
        else: x = re.sub(r'^(<xf [^>]*>)', r'\1<alignment shrinkToFit="1"/>', x)
        x = x.replace('applyAlignment="0"', 'applyAlignment="1"')
        return x if 'applyAlignment' in x else x.replace('<xf ', '<xf applyAlignment="1" ', 1)
    return re.sub(r'(<cellXfs[^>]*>)(.*?)(</cellXfs>)', lambda m: m.group(1) + re.sub(r'<xf [^>]*/>|<xf [^>]*[^/]>.*?</xf>', one, m.group(2), flags=re.S) + m.group(3), st, count=1, flags=re.S)


def fix(data):
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}
    st = parts['xl/styles.xml'].decode('utf8')
    st = re.sub(r'formatCode="(?:yyyy\\?\.mm\\?\.dd|m&quot;/&quot;d)(?:;@)?"', f'formatCode="{CODE}"', st)
    parts['xl/styles.xml'] = shrink(st).encode('utf8')
    day = lambda m: f'{m.group(1)}{m.group(2)}. {m.group(3)}. {m.group(4)}.{m.group(5)}'
    for n in parts:
        if n == 'xl/sharedStrings.xml' or re.match(r'xl/worksheets/sheet\d+\.xml$', n):
            parts[n] = re.sub(r'(<t(?: [^>]*)?>)(?:20)?(\d\d)\.(\d\d)\.(\d\d)(</t>)', day, parts[n].decode('utf8')).encode('utf8')
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    return out.getvalue()
