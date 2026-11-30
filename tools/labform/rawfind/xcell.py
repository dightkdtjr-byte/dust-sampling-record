# Fast batch cell writer for sheet XML (keeps everything else in the package untouched).
import re, sys
from xml.sax.saxutils import escape
sys.path.insert(0, '/home/user/dust-sampling-record/tools/labform')
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL

ROW_RE = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"((?: [^>]*?)?)(?:/>|>(.*?)</c>)', re.S)


def split(ref):
    m = re.match(r'([A-Z]+)(\d+)$', ref)
    return m.group(1), int(m.group(2))


def cell_xml(ref, spec, old_attrs):
    st = re.search(r' s="(\d+)"', old_attrs or '')
    s = f' s="{st.group(1)}"' if st else ''
    if spec is None:
        return f'<c r="{ref}"{s}/>'
    kind, val = spec
    if kind == 'f':
        f = val[1:] if val.startswith('=') else val
        return f'<c r="{ref}"{s}><f>{escape(f)}</f></c>'
    if kind == 'n':
        return f'<c r="{ref}"{s}><v>{val!r}</v></c>' if isinstance(val, float) else f'<c r="{ref}"{s}><v>{val}</v></c>'
    if kind == 's':
        return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(val))}</t></is></c>'
    raise ValueError(kind)


def spec_of(v):
    """python value -> spec"""
    if v is None:
        return None
    if isinstance(v, str) and v.startswith('='):
        return ('f', v)
    if isinstance(v, bool):
        return ('n', int(v))
    if isinstance(v, (int, float)):
        return ('n', v)
    return ('s', v)


def set_cells(xml, cells):
    """cells: {ref: spec or None(clear)}; returns new xml"""
    byrow = {}
    for ref, spec in cells.items():
        c, r = split(ref)
        byrow.setdefault(r, {})[CI(c)] = (ref, spec)
    m0 = re.search(r'<sheetData\s*/>', xml)
    if m0:
        xml = xml[:m0.start()] + '<sheetData></sheetData>' + xml[m0.end():]
    sd0 = xml.index('<sheetData>') + len('<sheetData>')
    sd1 = xml.index('</sheetData>')
    body = xml[sd0:sd1]
    rows = {}
    order = []
    for m in ROW_RE.finditer(body):
        r = int(m.group(1)); rows[r] = (m.group(2), m.group(3) or ''); order.append(r)
    for r, cmap in byrow.items():
        attrs, inner = rows.get(r, ('', ''))
        cells_existing = {}
        for cm in CELL_RE.finditer(inner):
            cells_existing[CI(cm.group(1))] = (cm.group(0), cm.group(3))
        for ci, (ref, spec) in cmap.items():
            old = cells_existing.get(ci)
            if spec is None and old is None:
                continue
            cells_existing[ci] = (cell_xml(ref, spec, old[1] if old else ''), None)
        inner2 = ''.join(cells_existing[k][0] for k in sorted(cells_existing))
        attrs = re.sub(r'\sspans="[^"]*"', '', attrs)
        rows[r] = (attrs, inner2)
        if r not in order:
            order.append(r)
    out = []
    for r in sorted(set(order)):
        attrs, inner = rows[r]
        out.append(f'<row r="{r}"{attrs}>{inner}</row>' if inner else f'<row r="{r}"{attrs}/>')
    xml = xml[:sd0] + ''.join(out) + xml[sd1:]
    # widen <dimension>
    return xml


def zone_refs(c1, r1, c2, r2):
    return [f'{CL(c)}{r}' for r in range(r1, r2 + 1) for c in range(CI(c1), CI(c2) + 1)]
