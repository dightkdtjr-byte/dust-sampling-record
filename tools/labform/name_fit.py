# 인쇄하면 글자가 잘리던 머리글·이름 칸을 칸에 다 들어가게 (글은 그대로, 글자 크기·맞춤만. 수식·값은 건드리지 않음)
#   중금속 「계산과정」 C4:I4 (물질명 = 기기 자료의 원소 머리글 'Cu 324.752↵(mg/L)'): 굵은 13pt 는 칸(12.78자)보다 넓어 세 줄로 꺾이고 두 줄 높이(41pt)를 넘어 잘림
#     → 10pt (굵게·줄 바꿈 그대로) + 4·5행 높이 22.5 (세 줄 45pt: 'Cu 324.752 uncorrected↵(mg/L)' 같은 긴 머리글도 들어감)
#   그 밖에 같은 까닭으로 잘리거나 넘치던 칸 (LibreOffice 로 다시 계산한 양식 값 + std.text_px 너비 어림, 여유 8%)은 TODO 에 적은 대로:
#     shrink = 한 줄 칸을 「셀에 맞춤」(들어가면 그대로, 넘칠 때만 줄어듦)   wrap = 높이가 넉넉한 칸을 줄 바꿈   size = 글자 크기
#     wide   = 시험방법·분석기기 줄(D8·D9): 옆 빈칸으로 넘쳐 쓰다 인쇄 범위 끝에서 잘리던 것 → 인쇄 범위 끝 열까지 합치고 「셀에 맞춤」 (비소 양식 D8 과 같은 꼴)
# 두 번 돌려도 같음. 칸 글·수식이 예상과 다르면 멈춤(assert)
import re
from xmlbook import Book, col, num, unesc

METAL = ('중금속', '계산과정', 'CDEFGHI', 4, 10, (4, 5), 22.5)
TODO = [   # (양식, 시트, 칸, 할 일, 값, 칸 글·수식에 있어야 할 글)
    ('PAHs', '계산과정', 'A42', 'shrink', None, 'Injection Name'), ('PAHs', '계산과정', 'A56', 'shrink', None, 'Injection Name'), ('PAHs', '계산과정', 'A63', 'shrink', None, 'Injection Name'),
    ('PAHs', '계산과정', 'A70', 'shrink', None, 'Injection Name'), ('PAHs', '계산과정', 'A93', 'shrink', None, 'Injection Name'),
    ('PAHs', '계산과정', 'F42', 'shrink', None, 'd10-Fluoranthene'), ('PAHs', '계산과정', 'F70', 'shrink', None, 'd10-Fluoranthene'), ('PAHs', '계산과정', 'D65', 'shrink', None, 'd10-Fluoranthene'),
    ('PAHs', '계산과정', 'B93', 'size', 9, 'Benzo(a)pyrene'), ('PAHs', '계산과정', 'C93', 'size', 9, 'd12-Benzo(a)pyrene'),
    ('PAHs', '시험기록부', 'D9', 'wide', None, '기체크로마토그래피'),
    ('비소화합물', '계산과정(As)', 'F15', 'shrink', None, '가스상 비소화합물'),
    ('수은화합물', '계산과정', 'D2', 'wrap', None, '분석용 시료용액의 양'),
    ('페놀화합물', '계산과정', 'E2', 'size', 10, '정량에 사용된 시료용액'),
    ('플루오린화합물', '계산과정', 'C7', 'wrap', None, '평균값'),
    ('CS2', '시험기록부-이황화탄소', 'D8', 'wide', None, "'기준'!$D$2"), ('사이안화수소', '시험기록부', 'D8', 'wide', None, "'기준'!$D$2"), ('아세트알데하이드', '시험기록부', 'D8', 'wide', None, "'기준'!$D$2"),
    ('이황화메틸', '시험기록부-이황화메틸', 'D8', 'wide', None, "'기준'!$D$2"), ('페놀화합물', '시험기록부', 'D8', 'wide', None, "'기준'!$D$2"), ('폼알데하이드', '시험기록부', 'D8', 'wide', None, "'기준'!$D$2"),
]


class Styles:   # 칸 모양(cellXfs)을 베껴 글자 크기·맞춤만 바꾼 새 모양 번호
    def __init__(self, b):
        self.b = b; self.x = b.text('xl/styles.xml'); grab = lambda t: re.search(rf'<{t}\b[^>]*>(.*?)</{t}>', self.x, re.S).group(1)
        self.fonts = re.findall(r'<font\b[^>]*/>|<font\b.*?</font>', grab('fonts'), re.S); self.xfs = re.findall(r'<xf\b[^>]*/>|<xf\b.*?</xf>', grab('cellXfs'), re.S); self.dirty = False

    def _xf(self, xf):
        if xf not in self.xfs: self.xfs.append(xf); self.dirty = True
        return self.xfs.index(xf)

    def size(self, s, z):
        xf = self.xfs[s]; fid = int(re.search(r'fontId="(\d+)"', xf).group(1)); f = self.fonts[fid]; assert '<sz ' in f, f
        nf = re.sub(r'<sz val="[^"]*"/>', f'<sz val="{z:g}"/>', f)
        if nf == f: return s
        if nf not in self.fonts: self.fonts.append(nf); self.dirty = True
        xf = re.sub(r'fontId="\d+"', f'fontId="{self.fonts.index(nf)}"', xf, count=1)
        return self._xf(xf if 'applyFont=' in xf else xf.replace('<xf', '<xf applyFont="1"', 1))

    def align(self, s, **kw):   # wrapText / shrinkToFit 를 "1" 로 또는 None 으로(뺌)
        xf = self.xfs[s]; m = re.search(r'<alignment\b([^>]*?)/>', xf); at = m.group(1) if m else ''
        for k, v in kw.items(): at = re.sub(rf'\s*{k}="[^"]*"', '', at) + (f' {k}="{v}"' if v is not None else '')
        al = f'<alignment{at}/>'
        if m: xf = xf[:m.start()] + al + xf[m.end():]
        elif xf.endswith('/>'): xf = xf[:-2] + '>' + al + '</xf>'
        else: xf = xf.replace('</xf>', al + '</xf>')
        xf = re.sub(r'applyAlignment="\w+"', 'applyAlignment="1"', xf) if 'applyAlignment=' in xf else xf.replace('<xf', '<xf applyAlignment="1"', 1)
        return self._xf(xf)

    def save(self):
        if not self.dirty: return
        for t, L in (('fonts', self.fonts), ('cellXfs', self.xfs)):
            self.x = re.sub(rf'<{t}\b([^>]*)>.*?</{t}>', lambda m: f'<{t}' + re.sub(r'count="\d+"', f'count="{len(L)}"', m.group(1)) + '>' + ''.join(L) + f'</{t}>', self.x, count=1, flags=re.S)
        self.b.parts['xl/styles.xml'] = self.x.encode('utf8')


def cell(x, a):
    m = re.search(rf'<c r="{a}"([^>]*?)(/>|>(.*?)</c>)', x, re.S); assert m, a; return m


def style(x, a, fn):   # 칸 a 의 모양 번호를 fn(번호) 로. (새 시트 글, 바뀌었나)
    m = cell(x, a); s = re.search(r'\bs="(\d+)"', m.group(1)); old = int(s.group(1)) if s else 0; new = fn(old)
    if new == old: return x, False
    at = re.sub(r'\s*\bs="\d+"', '', m.group(1)); return x[:m.start()] + f'<c r="{a}" s="{new}"{at}{m.group(2)}' + x[m.end():], True


def shown(b, m):   # 칸에 적힌 글·수식 (예상한 칸인지 보려고)
    body = m.group(3) or ''; f = re.search(r'<f[^>]*>([^<]*)</f>', body)
    if f: return unesc(f.group(1))
    if 't="s"' in m.group(1):
        it = re.findall(r'<si\b[^>]*?/>|<si\b.*?</si>', b.text('xl/sharedStrings.xml'), re.S)[int(re.search(r'<v>(\d+)</v>', body).group(1))]; return unesc(''.join(re.findall(r'<t\b[^>]*>([^<]*)</t>', it)))
    return unesc(''.join(re.findall(r'<t\b[^>]*>([^<]*)</t>', body)))


def runs(b, x, a, z):   # 글 조각마다 크기가 따로 적힌 칸(공유 문자열): 그 크기도 z 로 (새 문자열을 만들어 이 칸만 가리킴. 다른 칸이 같이 쓰는 문자열은 그대로)
    m = cell(x, a)
    if 't="s"' not in m.group(1): return x, False
    ss = b.text('xl/sharedStrings.xml'); items = re.findall(r'<si\b[^>]*?/>|<si\b.*?</si>', ss, re.S); i = int(re.search(r'<v>(\d+)</v>', m.group(3)).group(1)); new = re.sub(r'<sz val="[^"]*"/>', f'<sz val="{z:g}"/>', items[i])
    if new == items[i]: return x, False
    j = items.index(new) if new in items else len(items)
    if j == len(items):
        ss = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{j + 1}"', ss, count=1).replace('</sst>', new + '</sst>'); b.parts['xl/sharedStrings.xml'] = ss.encode('utf8')
    return x[:m.start(3)] + f'<v>{j}</v>' + x[m.end(3):], True


def row_height(x, r, ht):
    m = re.search(rf'<row r="{r}"([^>]*)>', x); assert m, r; at = re.sub(r'\s*\b(ht|customHeight)="[^"]*"', '', m.group(1).rstrip('/')); sl = '/' if m.group(1).endswith('/') else ''
    new = f'<row r="{r}"{at} ht="{ht:g}" customHeight="1"{sl}>'; return x[:m.start()] + new + x[m.end():], new != m.group(0)


def merge(x, a, c2):   # a 칸을 같은 줄 c2 열까지 합침 (사이 칸은 비어 있어야 함)
    c1, r = re.match(r'([A-Z]+)(\d+)', a).groups(); r = int(r); ref = f'{a}:{col(c2)}{r}'; mc = re.search(r'<mergeCells\b[^>]*>(.*?)</mergeCells>', x, re.S); refs = re.findall(r'ref="([^"]+)"', mc.group(1)) if mc else []
    if ref in refs: return x, False
    for q in refs:
        g = re.match(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', q); assert not (int(g.group(2)) <= r <= int(g.group(4)) and num(g.group(1)) <= c2 and num(g.group(3)) >= num(c1)), (a, q)
    for c in range(num(c1) + 1, c2 + 1):
        m = re.search(rf'<c r="{col(c)}{r}"([^>]*?)(/>|>(.*?)</c>)', x, re.S); assert not m or not re.search(r'<[vf]\b|<is>', m.group(3) or ''), (a, col(c))
    refs.append(ref); new = f'<mergeCells count="{len(refs)}">' + ''.join(f'<mergeCell ref="{q}"/>' for q in refs) + '</mergeCells>'
    if mc: return x[:mc.start()] + new + x[mc.end():], True
    m = re.search(r'<(?:phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|drawing|legacyDrawing)\b', x); assert m; return x[:m.start()] + new + x[m.start():], True


def fix(name, data, log=None):
    todo = [t for t in TODO if t[0] in name]; metal = METAL[0] in name
    if not todo and not metal: return data
    b = Book(data); st = Styles(b); n = 0; did = []
    names = [nm for nm, _ in b.order]
    if metal:
        _, sh, cols, r, z, rows, ht = METAL; x = b.get(sh)
        for c in cols:
            m = cell(x, f'{c}{r}'); assert "INDEX('Raw data'!" in shown(b, m), (c, shown(b, m))
            x, k = style(x, f'{c}{r}', lambda s: st.align(st.size(s, z), wrapText='1', shrinkToFit=None)); n += k
        for q in rows: x, k = row_height(x, q, ht); n += k
        b.put(sh, x); did.append(f'{sh}!{cols[0]}{r}:{cols[-1]}{r} {z}pt·{rows[0]}~{rows[-1]}행 높이 {ht:g}')
    for _, sh, a, what, val, has in todo:
        x = b.get(sh); m = cell(x, a); assert has in shown(b, m), (name, sh, a, shown(b, m)[:60]); k2 = False
        if what == 'shrink': x, k = style(x, a, lambda s: st.align(s, wrapText=None, shrinkToFit='1'))
        elif what == 'wrap': x, k = style(x, a, lambda s: st.align(s, wrapText='1', shrinkToFit=None))
        elif what == 'size': x, k = style(x, a, lambda s: st.size(s, val)); x, k2 = runs(b, x, a, val)
        elif what == 'wide':
            ar = b.area(names.index(sh)); assert ar, (name, sh); x, k2 = merge(x, a, ar[2]); x, k = style(x, a, lambda s: st.align(s, wrapText=None, shrinkToFit='1'))
        n += k + k2; b.put(sh, x); did.append(f'{sh}!{a} {what}{"" if val is None else " " + str(val)}')
    if not n: return data
    st.save()
    if log is not None: log.append(f'{name}: 잘리던 글자 칸 맞춤 — ' + ', '.join(did))
    return b.save()
