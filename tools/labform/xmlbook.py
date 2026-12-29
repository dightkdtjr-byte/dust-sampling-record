# 엑셀 양식(xlsx/xlsm)을 압축 안의 글자째로 고치는 공통 도구. 그림·매크로·차트·메모를 그대로 두려고 openpyxl 로 저장하지 않음
import io, re, zipfile

esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
unesc = lambda s: s.replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'").replace('&amp;', '&')
num = lambda s: sum((ord(c) - 64) * 26 ** i for i, c in enumerate(reversed(s)))


def col(k):
    s = ''
    while k: k, r = divmod(k - 1, 26); s = chr(65 + r) + s
    return s


def ref(a): m = re.match(r'\$?([A-Z]+)\$?(\d+)$', a); return num(m.group(1)), int(m.group(2))


class Book:
    def __init__(self, data):
        self.zi = zipfile.ZipFile(io.BytesIO(data)); self.parts = {i.filename: self.zi.read(i.filename) for i in self.zi.infolist()}
        self.wb = self.text('xl/workbook.xml'); rel = re.findall(r'<Relationship\b[^>]*>', self.text('xl/_rels/workbook.xml.rels')); self.sheets = {}; self.order = []
        for t in re.findall(r'<sheet\b[^>]*>', self.wb):
            rid = re.search(r'r:id="([^"]+)"', t).group(1); tg = re.search(r'Target="([^"]+)"', next(x for x in rel if f'Id="{rid}"' in x)).group(1); nm = unesc(re.search(r'\bname="([^"]*)"', t).group(1))
            self.sheets[nm] = tg.lstrip('/') if tg.startswith('/') else 'xl/' + tg; self.order.append((nm, 'state="' in t and 'state="visible"' not in t))

    def text(self, p): return self.parts[p].decode('utf8')
    def get(self, sh): return self.text(self.sheets[sh])
    def put(self, sh, x): self.parts[self.sheets[sh]] = x.encode('utf8')

    def area(self, i):   # i 번째 시트의 인쇄 범위 (첫 칸 열, 행, 끝 칸 열, 행)
        m = re.search(rf'<definedName\b(?=[^>]*_xlnm\.Print_Area)(?=[^>]*localSheetId="{i}")[^>]*>([^<]*)<', self.wb)
        g = m and re.search(r'!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$', unesc(m.group(1)).strip()); return g and (num(g.group(1)), int(g.group(2)), num(g.group(3)), int(g.group(4)))

    def save(self):
        out = io.BytesIO()
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
            for i in self.zi.infolist(): zo.writestr(i, self.parts[i.filename], zipfile.ZIP_DEFLATED)
        return out.getvalue()


def formula(x, a, fn):   # 칸 a 의 수식을 fn(수식) 으로 (저장된 값은 지움: 받을 때·계산할 때 다시 채워짐)
    m = re.search(rf'<c r="{a}"([^>]*)>(.*?)</c>', x, re.S); assert m, a; f = re.search(r'<f[^>]*>([^<]*)</f>', m.group(2)); new = fn(unesc(f.group(1)) if f else None)
    assert new and len(new) < 8000, (a, len(new or '')); at = re.sub(r'\s+t="\w+"', '', m.group(1)); return x[:m.start()] + f'<c r="{a}"{at}><f>{esc(new)}</f></c>' + x[m.end():]


def validate(x, rules):   # 데이터 유효성 검사: [(칸들, 속성, 식1, 식2, 제목, 글)]
    assert '<dataValidations' not in x; q = lambda s: esc(s).replace('"', '&quot;')
    b = ''.join(f'<dataValidation {at} allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="{q(t)}" error="{q(msg)}" sqref="{sq}"><formula1>{esc(a)}</formula1>' + (f'<formula2>{esc(c)}</formula2>' if c else '') + '</dataValidation>' for sq, at, a, c, t, msg in rules)
    m = re.search(r'<(?:hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|drawing|legacyDrawing)\b', x); i = m.start() if m else x.index('</worksheet>')
    return x[:i] + f'<dataValidations count="{len(rules)}">{b}</dataValidations>' + x[i:]
