# 기록부 값 넣기(프로그램 안 입력 화면)용 칸 지도 ENTRY 를 만든다.
#   입력: 빌드의 golden 폴더(이름 바뀐 기록부 19종), work/maps/*.json (기록부별 입력·결과 칸 지도, 회사 양식 예시 값이
#         들어 있어 저장소에 올리지 않음), entry_rules.json (저장소에 올림: 칸 주소·묶음·규칙만, 값·사업장 이름 없음)
#   결과: { 파일: { on, heavy, sel, slots, fields, record, raw, status, found, results, derived, names, sp } }
#   build_program.py 가 부르고 "__ENTRY__" 자리에 넣는다. maps 폴더가 없으면 {} (모든 값 넣기 탭이 '준비 중').
#   지도가 기록부와 맞지 않으면 빌드를 멈춘다 (아래 NEED 1~9, prefill_map.NEED 와 같은 방식).
import os, re, json, glob, warnings
import openpyxl
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL

# 채취 칸 종류(map kind) → ENTRY k
SAMP_K = {'sample_volume_m3': 'volM3', 'sample_volume_L': 'volL', 'meter_temp_C': 'temp', 'baro_mmHg': 'baro',
          'orifice_mmH2O': 'dH', 'meter_pressure': 'gauge', 'measured_o2_pct': 'o2'}
SAMP_LAB = {'volM3': '채취량', 'volL': '채취량', 'temp': '가스미터 온도', 'baro': '대기압', 'dH': '오리피스 차압',
            'gauge': '가스미터 압력', 'o2': '실측산소'}
SAMP_U = {'volM3': 'm3', 'volL': 'L', 'temp': '℃', 'baro': 'mmHg', 'dH': 'mmH2O', 'o2': '%'}
ZERO = {'temp', 'gauge', 'baro', 'dH'}                    # 비면 엑셀이 0 으로 계산하는 칸
# 분석 칸 종류 → (k, pol)  (spec §A5 표)
ANA = {'weight_g': ('weight', 'sample'), 'blank': ('blank', 'sample'), 'absorbance': ('abs', 'sample'), 'other': ('x', 'sample'),
       'dilution': ('dil', 'constant'), 'final_volume_mL': ('volmL', 'constant'), 'factor': ('factor', 'constant'),
       'calibration_point': ('cal', 'batch'), 'qc_value': ('qc', 'batch')}
ANA_LAB = {'weight': '무게', 'blank': '현장바탕', 'abs': '흡광도', 'x': '측정값', 'dil': '희석배수', 'volmL': '최종 부피',
           'factor': '계수', 'cal': '표준 농도', 'qc': '정도관리'}
VOLATILE = re.compile(r'(?<![A-Za-z0-9_.])(TODAY|NOW|RAND|RANDBETWEEN)\s*\(', re.I)
STATUS_TEXT = '기기 자료 확인'
# 알림 글만 담아 둔 칸(rawfind.msg_cell): 기기 자료에 숫자가 있으면 늘 이 글이라 상태가 아님
NOTICE = re.compile(r'^=?IF\(COUNT\(.*=0," ","' + STATUS_TEXT + r'"\)$', re.S)
UNIT_RE = re.compile(r'[A-Za-zµμ㎍%]{1,4}/[A-Za-z0-9³]{1,4}')
XL_MAX = (1048576, 16384)                                 # 엑셀 시트 끝 (XFD1048576)
SHEET_MAX = (3000, 52)                                    # 기기 자료 시트: 수식이 찾는 범위 A1:AZ3000
# ENTRY 안에 있어도 되는 열쇠 (NEED 9: 예시 값이 들어갈 자리가 없게)
KEYS = {
    'file': {'on', 'heavy', 'sel', 'slots', 'fields', 'record', 'raw', 'status', 'found', 'results', 'derived', 'names', 'sp', 'table'},
    'slot': {'id', 'label', 'date'},
    'field': {'c', 'slot', 'g', 'k', 'u', 'lab', 'pol', 'req', 'zero', 'grid', 'rows'},
    'raw': {'slot', 'sheet', 'mode', 'anchor', 'max', 'need', 'lab'},
    'result': {'row', 'display', 'calc', 'calcO2', 'final', 'send', 'tab'},
    'derived': {'c', 'lab', 'u', 'vs', 'scale'},
    'names': {'rule', 'cells'},
    'sp': {'rows', 'slot'},
}


NOTES = []                                                # 빌드는 멈추지 않는 알림 (build() 가 찍음)


class BuildError(SystemExit):
    pass


def fail(msgs):
    raise BuildError('entry_map: 지도와 기록부가 맞지 않음 (%d건)\n  ' % len(msgs) + '\n  '.join(msgs[:60]))


def a1(r, c):
    return f'{CL(c)}{r}'


def addr(sheet, r1, c1, r2=None, c2=None):
    s = f'{sheet}!{a1(r1, c1)}'
    return s if r2 is None or (r2, c2) == (r1, c1) else s + ':' + a1(r2, c2)


class Book:
    """golden 기록부 한 권: 시트·수식·병합 칸"""
    def __init__(self, path):
        warnings.simplefilter('ignore')
        self.wb = openpyxl.load_workbook(path, keep_vba=path.endswith('m'))
        self.names = self.wb.sheetnames
        self.merged = {}
        for ws in self.wb.worksheets:
            for g in ws.merged_cells.ranges:
                for r in range(g.min_row, g.max_row + 1):
                    for c in range(g.min_col, g.max_col + 1):
                        self.merged[(ws.title, r, c)] = (g.min_row, g.min_col, g.max_row, g.max_col)
        alt = '|'.join(re.escape(s) for s in sorted(self.names, key=len, reverse=True))
        self.ref_re = re.compile(r"(?<![A-Za-z0-9_가-힣])(?:'?(%s)'?!)?\$?([A-Z]{1,3})\$?([0-9]{1,7})(?::\$?([A-Z]{1,3})\$?([0-9]{1,7}))?(?![A-Za-z0-9_(])" % alt)
        self._f = None

    def formula(self, sheet, r, c):
        cell = self.wb[sheet].cell(r, c); v = cell.value
        if isinstance(v, str) and v.startswith('=') and cell.data_type == 'f':   # '=Sample-F.B.' 같은 글자 칸은 수식 아님
            return v
        if type(v).__name__ in ('ArrayFormula', 'DataTableFormula'):
            return '=' + str(getattr(v, 'text', '') or '')
        return None

    def formulas(self):
        """[(시트, 행, 열, 수식)] 모든 수식 칸 (공유 수식은 openpyxl 이 칸마다 풀어 줌)"""
        if self._f is None:
            self._f = []
            for ws in self.wb.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        f = self.formula(ws.title, c.row, c.column)
                        if f:
                            self._f.append((ws.title, c.row, c.column, f))
        return self._f

    def text(self, ref):
        s, r, c = ref
        v = self.wb[s].cell(r, c).value
        return None if v is None or self.formula(s, r, c) else str(v)

    def refs(self, text, sheet=None, only_start=False, carry=True):
        """'시트!A1:B2, C3' 같은 글 → [(시트, r1, c1, r2, c2)].
        carry=True (지도 주소 목록): 시트 없는 칸은 앞 칸의 시트(없으면 sheet).
        carry=False (수식): 시트 없는 칸은 언제나 그 수식의 시트(sheet) — 엑셀과 같음.
        엑셀 범위(1048576행·XFD열) 밖 주소가 있으면 None (못 읽음)"""
        out, cur = [], sheet
        for m in self.ref_re.finditer(text):
            if only_start and (out or m.start() > 0):
                break
            sh = m.group(1) or cur
            if sh is None:
                return None
            if carry:
                cur = sh
            c1, r1 = CI(m.group(2)), int(m.group(3))
            c2, r2 = (CI(m.group(4)), int(m.group(5))) if m.group(4) else (c1, r1)
            if not (1 <= min(r1, r2) and max(r1, r2) <= XL_MAX[0] and max(c1, c2) <= XL_MAX[1]):
                return None
            out.append((sh, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)))
        return out


def cells_of(box):
    s, r1, c1, r2, c2 = box
    return [(s, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def runs(cells):
    """칸 목록 → 이어진 줄(세로 또는 가로) 묶음 [(시트, r1, c1, r2, c2)]. 순서 유지"""
    out = []
    for s, r, c in cells:
        if out:
            S, r1, c1, r2, c2 = out[-1]
            if S == s and c1 == c2 == c and r == r2 + 1 and (r1 == r2 or True) and c1 == c:
                out[-1] = (S, r1, c1, r, c2); continue
            if S == s and r1 == r2 == r and c == c2 + 1:
                out[-1] = (S, r1, c1, r2, c); continue
        out.append((s, r, c, r, c))
    # 같은 높이의 세로 줄이 나란히 붙으면 한 칸 표로 (예: V16:W21)
    merged = []
    for b in out:
        if merged:
            S, r1, c1, r2, c2 = merged[-1]
            if b[0] == S and b[1] == r1 and b[3] == r2 and b[2] == c2 + 1 and b[2] == b[4] and r2 > r1:
                merged[-1] = (S, r1, c1, r2, b[4]); continue
        merged.append(b)
    return merged


def box_str(b):
    return addr(b[0], b[1], b[2], b[3], b[4])


def norm_label(t):
    t = re.sub(r'\s+', ' ', str(t or '')).strip()
    return t[:40]


def feeds_any(x):
    f = x.get('feeds')
    return bool(f) if isinstance(f, list) else bool(f)


def grid_of(b, kind):
    s, r1, c1, r2, c2 = b
    nr, nc = r2 - r1 + 1, c2 - c1 + 1
    if nr * nc == 1:
        return None
    lab = (lambda i: f'표준 {i}') if kind == 'cal' else (lambda i: str(i))
    g = {}
    if nr > 1:
        g['rows'] = [lab(i + 1) for i in range(nr)]
    if nc > 1:
        g['cols'] = [str(i + 1) for i in range(nc)] if nr > 1 else [lab(i + 1) for i in range(nc)]
    return g


def build_file(f, path, m, R, rows, info, rules):
    B = Book(path)
    err = []
    D = [r for r in rows if r['file'] == f]
    # 허가배출기준 칸: 기본정보가 쓰므로 값 넣기 칸으로 만들지 않음
    permit = set()
    for e in (info or {}).get('permit', {}).values():
        for b in B.refs(e['sheet'] + '!' + e['cell']) or []:
            permit.update(cells_of(b))
    for key in ('permit_limit_cells', 'permit_inputs'):
        for x in m.get(key, []) or []:
            for b in B.refs(x['cell'] if isinstance(x, dict) else x) or []:
                permit.update(cells_of(b))
    for x in m['results']:
        if x.get('permit_cell'):
            for b in B.refs(x['permit_cell']) or []:
                permit.update(cells_of(b))
    raw_sheets = []
    raw = m.get('raw') or {}
    if raw.get('mode') in ('sheet', 'region'):
        raw_sheets = raw['sheet'] if isinstance(raw['sheet'], list) else [raw['sheet']]

    def parse(text, where):
        t = str(text)
        mm = re.match(r'\s*each substance sheet:\s*(.*)$', t)
        if mm:
            out = []
            for s in raw_sheets:
                out += B.refs(mm.group(1), sheet=s) or []
            return out
        b = B.refs(t)
        if not b:
            err.append(f'{f}: 칸 주소를 못 읽음 ({where}): {t[:60]}')
            return []
        return b

    # 묶음(slot)
    slots = R.get('slots') or [{'id': 'main', 'label': '', 'date': True}]
    slot_cell = {}
    for s in slots:
        for t in s.get('cells', []):
            for b in parse(t, 'entry_rules slots'):
                for c in cells_of(b):
                    slot_cell[c] = s['id']
    for t in R.get('shared', []):
        for b in parse(t, 'entry_rules shared'):
            for c in cells_of(b):
                slot_cell[c] = '*'
    used = {}
    fields, record, derived = [], [], []
    feeds_of = {}                          # 값 넣기 칸 → 지도 feeds 의 기준표 행 (NEED 10)
    drop = set()
    for t in R.get('drop', []):
        for b in parse(t, 'entry_rules drop'):
            drop.update(cells_of(b))
    labels = R.get('labels', {})
    # 지도의 입력 칸 전부 (값 넣기·이름·채취): 이 칸의 양식 값은 예시 값이므로 이름표로 쓰지 않음 (NEED 9)
    inputs_all = set()
    for key in ('sampling_inputs', 'manual_analytic_inputs', 'sample_name_cells'):
        for x in m.get(key, []) or []:
            for t in ([x['cell']] if x.get('cell') else []) + list(x.get('cells') or []):
                for b in (parse(t, key) if B.refs(str(t)) or str(t).strip().startswith('each substance') else []):
                    inputs_all.update(cells_of(b))

    def header_above(b):
        """칸 묶음 b 바로 위쪽으로 올라가며 처음 만나는 제목 글 (숫자·수식·빈칸·입력 칸은 건너뜀, 12줄까지)"""
        s_, r_, c_ = b[0], b[1], b[2]
        for rr in range(r_ - 1, max(0, r_ - 13), -1):
            if (s_, rr, c_) in inputs_all:
                continue
            v = B.wb[s_].cell(rr, c_).value
            if isinstance(v, str) and not B.formula(s_, rr, c_) and re.search(r'[A-Za-z가-힣]', v):
                return norm_label(v)
        return ''

    def take(b, what):
        cs = cells_of(b)
        for c in cs:
            if c in used:
                return False
        for c in cs:
            used[c] = what
        return True

    # 1. 채취 칸
    samp = []
    for x in m['sampling_inputs']:
        bs = parse(x['cell'], 'sampling_inputs')
        if not bs:
            continue
        b = bs[0]
        if cells_of(b)[0] in drop:
            continue
        kind = x.get('kind')
        if kind == 'std_dry_volume':
            derived.append({'c': box_str(b), 'kind': x.get('unit')})
            continue
        k = SAMP_K.get(kind)
        u = x.get('unit') or ''
        if k == 'gauge':
            u = 'mmHg' if 'mmHg' in u else 'mmH2O' if 'H2O' in u or 'H₂O' in u else u
        elif k:
            u = SAMP_U[k]
        c0 = cells_of(b)[0]
        lab = labels.get(box_str(b)) or SAMP_LAB.get(k) or norm_label(B.text((b[0], b[1] - 1, b[2])) or x.get('label')) or '채취 값'
        if not feeds_any(x) or not k:
            if take(b, 'record'):
                record.append({'c': box_str(b), 'g': 'samp', 'lab': lab, 'u': u, 'pol': 'record'} | ({'k': k} if k else {}))
            continue
        sl = slot_cell.get(c0, 'main' if len(slots) == 1 else None)
        if sl is None:
            err.append(f'{f}: 채취 칸 {box_str(b)} 의 묶음(slot)이 entry_rules 에 없음')
            continue
        if not take(b, 'samp'):
            err.append(f'{f}: 칸이 두 번 나옴 {box_str(b)}')
            continue
        e = {'c': box_str(b), 'slot': sl, 'g': 'samp', 'k': k, 'u': u, 'lab': lab, 'pol': 'sample', 'req': 'o2' if k == 'o2' else 1}
        feeds_of[e['c']] = feed_rows(x)
        if k in ZERO:
            e['zero'] = 1
        samp.append(e)
    # 같은 묶음에 같은 종류가 여럿이면 번호 (SOx 실측산소 1·2·3)
    for e in samp:
        same = [x for x in samp if x['k'] == e['k'] and x['slot'] == e['slot']]
        if len(same) > 1 and not labels.get(e['c']):
            e['lab'] = f"{SAMP_LAB.get(e['k'], e['lab'])} {same.index(e) + 1}"
    fields += samp
    # 최소 입력 칸 (NEED 8)
    mis, mis_skip = [], 0
    for t in m.get('minimal_input_set', []):
        b = B.refs(str(t), only_start=True)
        if b:
            mis += b
        else:
            mis_skip += 1
    mis_cells = set(c for b in mis for c in cells_of(b))
    # 2. 분석 칸
    for x in m['manual_analytic_inputs']:
        kind = x.get('kind')
        k, pol = ANA.get(kind, ('x', 'sample'))
        if x.get('cells'):                 # 칸 목록: 이어진 줄끼리 묶음
            cs = []
            for t in x['cells']:
                for b in parse(t, 'manual_analytic_inputs'):
                    cs += cells_of(b)
            bs = runs([c for c in cs if c not in permit and c not in drop])
        else:                              # 'A1:B3, C5' 꼴: 적힌 범위 그대로 (허가배출기준 칸이 끼면 그 범위만 줄로 나눔)
            bs = []
            for b in parse(x['cell'], 'manual_analytic_inputs'):
                cs = cells_of(b)
                bs += [b] if not any(c in permit or c in drop for c in cs) else runs([c for c in cs if c not in permit and c not in drop])
        if not bs:
            continue
        base = norm_label(B.text(B.refs(x['label_cell'])[0][:3]) if x.get('label_cell') and B.refs(x['label_cell']) else None) \
            or norm_label(x.get('label')) or ANA_LAB[k]
        rec = not feeds_any(x) and kind not in ('calibration_point', 'qc_value')
        for i, b in enumerate(bs):
            if not take(b, 'ana'):
                err.append(f'{f}: 칸이 두 번 나옴 {box_str(b)}')
                continue
            above = header_above(b) if len(bs) > 1 and ' / ' in base else ''   # 'A / B / C' 꼴 묶음: 칸마다 위쪽 제목
            if above:
                same = [y for y in bs if y[0] == b[0] and header_above(y) == above]
                if len(same) > 1:
                    above = f'{above} {same.index(b) + 1}'
            lab = labels.get(box_str(b)) or above or (base if len(bs) == 1 else f'{base} {i + 1}')
            e = {'c': box_str(b), 'g': 'qc' if k == 'qc' else 'ana', 'k': k, 'u': x.get('unit') or '', 'lab': lab, 'pol': pol}
            if all(c in mis_cells for c in cells_of(b)):
                e['req'] = 1
            g = grid_of(b, k)
            if g:
                e['grid'] = (R.get('grids') or {}).get(box_str(b), g)
            if not rec and feeds_any(x):   # 검량·정도관리 칸은 feeds:[] 이면 표·그림용이라 검사하지 않음
                feeds_of[e['c']] = feed_rows(x)
            (record if rec else fields).append(e)
    # 3. 시료 이름 칸 (직접 적는 칸만)
    for x in m['sample_name_cells']:
        if x.get('derived'):
            continue
        cs = [c for b in parse(x['cell'], 'sample_name_cells') for c in cells_of(b)]
        cs = [c for c in cs if c not in drop and c not in used]
        role = str(x.get('role', ''))
        nm = ('이름 조각' if re.search(r'name part|이름 조각', role) else '직접 지정' if re.search(r'직접 지정|override', role)
              else '표준 이름' if re.search(r'standard|표준', role) else '현장바탕 이름' if re.search(r'field blank|현장바탕', role)
              else '시료 이름')
        bs = runs(cs)
        for i, b in enumerate(bs):
            take(b, 'name')
            e = {'c': box_str(b), 'g': 'name', 'k': 'key', 'u': '', 'lab': labels.get(box_str(b)) or (nm if len(bs) == 1 else f'{nm} {i + 1}'), 'pol': 'constant'}
            if all(c in mis_cells for c in cells_of(b)):
                e['req'] = 1
            g = grid_of(b, 'key')
            if g:
                e['grid'] = g
            fields.append(e)
    # 4. 기기 자료
    rawl = []
    cover_raw = set()
    if raw.get('mode') == 'sheet':
        extra = [raw['second_sheet']['sheet']] if isinstance(raw.get('second_sheet'), dict) else []
        for s in raw_sheets + extra:
            if s not in B.names:
                err.append(f'{f}: 기기 자료 시트 없음 {s}'); continue
            rawl.append({'slot': s, 'sheet': s, 'mode': 'sheet', 'anchor': 'A1', 'max': list(SHEET_MAX),
                         'need': (R.get('need') or {}).get(s, []), 'lab': (R.get('rawlab') or {}).get(s, s)})
            cover_raw.add(s)
    elif raw.get('mode') == 'region':
        ext = B.refs(str(raw.get('extent')).split(' ')[0], sheet=raw_sheets[0])
        if not ext:
            err.append(f'{f}: 기기 자료 범위를 못 읽음 {raw.get("extent")}')
        else:
            _, r1, c1, r2, c2 = ext[0]
            mm = re.search(r'Row (\d+) must stay empty', str(raw.get('extent_notes') or ''))
            last = int(mm.group(1)) - 1 if mm else r2          # 넘침 검사 줄은 비워 둠 (CS2 39행 → K1:S38)
            for s in raw_sheets:
                if s not in B.names:
                    err.append(f'{f}: 기기 자료 시트 없음 {s}'); continue
                rawl.append({'slot': s, 'sheet': s, 'mode': 'region', 'anchor': a1(r1, c1), 'max': [last - r1 + 1, c2 - c1 + 1],
                             'need': (R.get('need') or {}).get(s, []), 'lab': (R.get('rawlab') or {}).get(s, s)})
                cover_raw.update(cells_of((s, r1, c1, r2, c2)))
    # 5. 결과 칸
    results = []
    for x in m['results']:
        calc, calcO2 = x['calc_numeric_cell'], None
        if x.get('calc_numeric_cell_no_o2'):
            calc, calcO2 = x['calc_numeric_cell_no_o2'], x.get('calc_numeric_cell_o2')
        elif '/' in str(calc):
            mm = re.match(r'\s*(.+?)\s*\(표준산소 없음\)\s*/\s*(.+?)\s*\(표준산소 있음\)', calc)
            if mm:
                calc, calcO2 = mm.group(1), mm.group(2)
        e = {'row': int(x['row']), 'display': x['display_cell'], 'calc': calc, 'calcO2': calcO2, 'final': x['final_numeric_cell'], 'send': True, 'tab': None}
        for k, v in ((R.get('results') or {}).get(str(e['row'])) or {}).items():   # entry_rules 가 지도 칸을 고침
            if k not in ('display', 'calc', 'calcO2', 'final'):
                err.append(f'{f}: entry_rules results 에 모르는 열쇠 {k}'); continue
            if v == e[k]:
                NOTES.append(f'{f}: entry_rules results {e["row"]}행 {k} 가 지도와 같음 → 규칙을 지워도 됨')
            e[k] = v
        results.append(e)
    only = R.get('send_only_item')
    if only:   # 암모니아: (전체) 줄만 성적서로 (열린 질문 Q3)
        for e in results:
            r = next((r for r in D if int(r['row']) == e['row']), None)
            e['send'] = bool(r and only in str(r['sheet']) + str(r['item']))
        if sum(e['send'] for e in results) != 1:
            err.append(f'{f}: send_only_item {only!r} 에 맞는 결과 줄이 하나가 아님')
    sel = bool(info and info.get('tabs'))
    if sel:
        for e in results:
            e['tab'] = e['display'].split('!')[0]
    # 6. 계산된 표준상태 채취량 (확인용)
    for x in m.get('derived_sampling_cells', []) or []:
        if x.get('kind') == 'std_dry_volume':
            b = parse(x['cell'], 'derived_sampling_cells')
            if b:
                derived.append({'c': box_str(b[0]), 'kind': x.get('unit')})
    if not derived:   # 지도에 없으면: 채취량 칸을 쓰고 273·760 이 든 같은 시트 수식 (표준상태 환산)
        for e in samp:
            if e['k'] not in ('volL', 'volM3'):
                continue
            s, ref = e['c'].split('!')
            pat = re.compile(r"(?<![A-Z$])\$?%s\$?%s(?![0-9])" % (re.match(r'[A-Z]+', ref).group(0), re.search(r'\d+', ref).group(0)))
            for (fs, r, c, fx) in B.formulas():
                if fs == s and '273' in fx and '760' in fx and pat.search(fx) and not re.search(r'!\$?%s' % ref, fx):
                    derived.append({'c': addr(s, r, c), 'kind': 'L' if e['k'] == 'volL' else 'Sm3'}); break
    dv = []
    for d in derived:
        if any(x['c'] == d['c'] for x in dv):
            continue
        m3 = 'm' in str(d['kind']).lower()
        dv.append({'c': d['c'], 'lab': '표준상태 채취량', 'u': 'Sm3' if m3 else 'L', 'vs': 'stdL', 'scale': 1000 if m3 else 1})
    # 7. 상태 칸: 수식에 '기기 자료 확인' 이 든 칸
    status = [addr(s, r, c) for (s, r, c, fx) in B.formulas() if STATUS_TEXT in fx and not NOTICE.match(fx)]
    # 8. 이름 규칙
    names = R.get('names')
    if names:
        b = parse(names['cells'], 'entry_rules names')
        names = {'rule': names['rule'], 'cells': [box_str(x) for x in b]}
    sp = {}
    for x in rules.get('SP_ROWS', []):
        if f in sp_files(x):
            sp.setdefault(x.get('slot') or 'main', []).append(x['row'])
    E = {'on': f in rules.get('on', []), 'heavy': f in rules.get('heavy', []), 'sel': sel,
         'slots': [{k: s[k] for k in ('id', 'label', 'date') if k in s} | {'date': s.get('date', True)} for s in slots],
         'fields': fields, 'record': record, 'raw': rawl, 'status': status, 'found': [], 'results': results,
         'derived': dv, 'names': names, 'sp': [{'rows': sorted(set(v)), 'slot': k} for k, v in sp.items()]}
    # 칸이 쓰이는 결과 줄 (지도 feeds): 화면이 결과 줄마다 빠진 값을 셈 (SOx: 황산화물만 재도 됨). 없으면 모든 줄
    for e in fields:
        rr = feeds_of.get(e['c'])
        if rr and len(results) > 1:
            e['rows'] = sorted(rr)
    # 값 넣기 화면의 표 (entry_rules table): 줄 = 반복, 열 = 칸 묶음. 칸은 모두 fields 안에 있어야 하고, 줄 수와 칸 수가 같아야 함
    tb = R.get('table')
    if tb:
        fc = set()
        for x in fields:
            for b in B.refs(x['c']) or []:
                fc.update(cells_of(b))
        cols = []
        for col in tb.get('cols', []):
            cs = []
            for t in ([col['c']] if isinstance(col.get('c'), str) else list(col.get('c') or [])):
                for b in B.refs(t) or []:
                    cs += cells_of(b)
            if len(cs) != len(tb.get('rows', [])):
                err.append(f'{f}: entry_rules table 열 {col.get("lab")} 칸 {len(cs)}개 ≠ 줄 {len(tb.get("rows", []))}개')
            miss = [addr(*c) for c in cs if c not in fc]
            if miss:
                err.append(f'{f}: entry_rules table 칸이 값 넣기 칸이 아님 {miss[:3]}')
            cols.append({'lab': str(col.get('lab') or ''), 'grp': str(col.get('grp') or ''), 'cells': [addr(*c) for c in cs]})
        E['table'] = {'where': 'samp' if tb.get('where') == 'samp' else 'ana', 'lab': str(tb.get('lab') or ''), 'rows': [str(x) for x in tb.get('rows', [])], 'cols': cols}
    # ───── NEED: 빌드가 멈추는 검사 ─────
    def box(t):
        b = B.refs(t)
        if not b or len(b) != 1:
            err.append(f'{f}: 주소가 아님 {t}'); return None
        if b[0][0] not in B.names:
            err.append(f'{f}: 시트 없음 {t}'); return None
        return b[0]
    # NEED 1·2: 입력 칸은 있고, 수식이 아니고, 병합 칸은 왼쪽 위 칸
    for e in fields + record:
        b = box(e['c'])
        if not b:
            continue
        for c in cells_of(b):
            if B.formula(*c):
                err.append(f'{f}: 입력 칸이 수식 {addr(*c)} ({e["lab"]})')
            mg = B.merged.get(c)
            if mg and (mg[0], mg[1]) != (c[1], c[2]):
                err.append(f'{f}: 입력 칸이 병합 칸의 왼쪽 위가 아님 {addr(*c)}')
    # NEED 1·3: 결과·상태·계산 칸은 수식
    for e in results:
        for k in ('display', 'calc', 'calcO2', 'final'):
            if e[k]:
                b = box(e[k])
                if b and not B.formula(b[0], b[1], b[2]):
                    err.append(f'{f}: 결과 칸이 수식이 아님 {e[k]} ({k})')
    for t in status + [d['c'] for d in dv]:
        b = box(t)
        if b and not B.formula(b[0], b[1], b[2]):
            err.append(f'{f}: 계산 칸이 수식이 아님 {t}')
    # NEED 4·5: 기기 자료 자리에 수식·병합 없음
    for r in rawl:
        s = r['sheet']
        r1, c1 = B.refs(s + '!' + r['anchor'])[0][1:3]
        r2, c2 = r1 + r['max'][0] - 1, c1 + r['max'][1] - 1
        fx = [addr(fs, rr, cc) for (fs, rr, cc, _) in B.formulas() if fs == s and r1 <= rr <= r2 and c1 <= cc <= c2]
        if fx:
            err.append(f'{f}: 기기 자료 자리에 수식 {fx[:3]}')
        if r['mode'] == 'sheet' and s not in R.get('raw_merge_ok', []):   # 예시 내보내기의 제목 줄 병합: 양식 그대로 두기로 한 시트만 허용
            mg = [k for k in B.merged if k[0] == s and r1 <= k[1] <= r2 and c1 <= k[2] <= c2]
            if mg:
                err.append(f'{f}: 기기 자료 시트에 병합 칸 {addr(*mg[0])}')
    # NEED 6: 기준표 줄마다 결과 하나
    rs = [e['row'] for e in results]
    for r in D:
        if rs.count(int(r['row'])) != 1:
            err.append(f'{f}: 기준 {r["row"]}행({r["item"]})의 결과 칸이 {rs.count(int(r["row"]))}개')
        else:
            e = next(x for x in results if x['row'] == int(r['row']))
            want = f"{r['sheet']}!{str(r['result']).split(',')[0].strip()}"
            if e['display'] != want:
                err.append(f'{f}: 결과 칸이 기준표와 다름 {e["display"]} ≠ {want}')
    for x in rs:
        if not any(int(r['row']) == x for r in D):
            err.append(f'{f}: 기준표에 없는 결과 줄 {x}')
    # NEED 7: 결과에 TODAY·NOW·RAND 가 닿지 않음 (기록부 전체에 없으면 바로 통과, 있으면 결과 칸부터 거슬러 찾기)
    C = Cone(B)
    vol = [(s, r, c) for (s, r, c, fx) in B.formulas() if VOLATILE.search(STRIP.sub('""', fx))]
    if vol:
        hit = cone_hits(B, [box(t) for e in results for t in (e['display'], e['calc'], e['calcO2'], e['final']) if t], set(vol), C)
        if hit:
            err.append(f'{f}: 결과 계산에 TODAY·NOW·RAND {addr(*hit)}')
    # NEED 10: 칸이 정말 이어져 있음 — 계산·최종 칸은 표시 칸의 계산 길 위(또는 표시 칸이 그 칸의 길 위),
    #          값 넣기 칸(지도 feeds 있음)은 그 기준표 줄 결과 칸의 계산에 쓰임. 빈칸·옆 수식 칸으로 밀린 지도를 막는다
    #          최종 칸은 기준 시트의 '최종 자릿수'(그 줄)로 반올림하고 '판정 자릿수'는 쓰지 않음 (성적서로 가는 숫자 = 화면 글자의 숫자)
    def top(t):
        b = box(t) if t else None
        return (b[0], b[1], b[2]) if b else None
    hdr = {}
    if '기준' in B.names:
        for cell in B.wb['기준'][1]:
            if cell.value in ('최종 자릿수', '판정 자릿수'):
                hdr[cell.value] = cell.column
    def judge_twin(e):
        """final 이 판정 자릿수(K)로 반올림한 칸이면, 같은 시트에서 K 만 최종 자릿수(F)로 바뀐 같은 수식 칸 (없거나 여럿이면 None).
        기록부를 만들 때(short_formulas) 두 칸의 줄 순서가 회차마다 바뀔 수 있어, 지도가 판정 쪽을 가리키면 표시값 칸으로 고친다"""
        fin = top(e['final'])
        fx = B.formula(*fin) if fin else None
        if not fx or len(hdr) != 2:
            return None
        jl, fl = CL(hdr['판정 자릿수']), CL(hdr['최종 자릿수'])
        pat = re.compile(r"('?기준'?!\$?)%s(\$?%d)(?![0-9])" % (jl, e['row']))
        if not pat.search(fx):
            return None
        want = pat.sub(lambda mm: mm.group(1) + fl + mm.group(2), fx)
        hit = [(s_, r_, c_) for (s_, r_, c_, f_) in B.formulas() if s_ == fin[0] and f_ == want]
        return addr(*hit[0]) if len(hit) == 1 else None
    res_cells = {}
    for e in results:
        tw = judge_twin(e)
        if tw:
            NOTES.append(f'{f}: {e["row"]}행 final {e["final"]} 은 판정 자릿수 칸 → 같은 식의 최종 자릿수 칸 {tw} 로 씀 (지도 고칠 것)')
            e['final'] = tw
        d, fin = top(e['display']), top(e['final'])
        res_cells[e['row']] = [x for x in (top(e[k]) for k in ('display', 'calc', 'calcO2', 'final')) if x]
        if not (d and fin):
            continue
        if fin != d and not C.has([d], fin):
            err.append(f'{f}: final 칸 {e["final"]} 이 표시 칸 {e["display"]} 의 계산에 안 쓰임 ({e["row"]}행)')
        for k in ('calc', 'calcO2'):
            x = top(e[k])
            if x and x != fin and not C.has([fin], x):
                err.append(f'{f}: {k} 칸 {e[k]} 이 final 칸 {e["final"]} 의 계산에 안 쓰임 ({e["row"]}행)')
        if len(hdr) != 2:
            err.append(f'{f}: 기준 시트에 최종 자릿수·판정 자릿수 머리글이 없음'); continue
        fb = [b for b in (B.refs(STRIP.sub('""', B.formula(*fin) or ''), sheet=fin[0], carry=False) or []) if b[0] == '기준']
        on = lambda col: any(b[1] <= e['row'] <= b[3] and b[2] <= col <= b[4] for b in fb)
        if not on(hdr['최종 자릿수']) or on(hdr['판정 자릿수']):
            err.append(f'{f}: final 칸 {e["final"]} 이 최종 자릿수(기준!{CL(hdr["최종 자릿수"])}{e["row"]})로 반올림한 칸이 아님 ({e["row"]}행)'
                       + (' — 판정 자릿수 칸' if on(hdr['판정 자릿수']) else ''))
    every = [x for v in res_cells.values() for x in v]
    for e in fields:
        if e['g'] == 'name' or e['c'] not in feeds_of:
            continue
        rows_ = feeds_of[e['c']]
        starts = [x for r_ in sorted(rows_ or []) for x in res_cells.get(r_, [])] if rows_ and rows_ <= set(res_cells) else every
        b = box(e['c'])
        miss = [c for c in cells_of(b) if not C.has(starts, c)] if b else []
        if miss:
            err.append(f'{f}: 값 넣기 칸 {addr(*miss[0])} ({e["lab"]}) 이 결과 계산에 안 쓰임'
                       + (f' (기준 {",".join(map(str, sorted(rows_)))}행)' if rows_ else ''))
    # NEED 8: 최소 입력 칸이 모두 값 넣기 칸·기기 자료·허가배출기준 안에
    have = set(c for e in fields for c in cells_of(B.refs(e['c'])[0])) | permit
    for b in mis:
        miss = [c for c in cells_of(b) if c not in have and c[0] not in cover_raw and c not in cover_raw]
        if miss:
            err.append(f'{f}: 최소 입력 칸이 값 넣기에 없음 {box_str(b)} (예: {addr(*miss[0])})')
    # NEED 9: 예시 값 없음 — 정해진 열쇠만, 그리고 지도의 예시 글이 ENTRY 글에 들어 있지 않음
    check_keys(f, E, err)
    ex = set()
    collect_examples(m, ex)
    ex = {x for x in ex if x not in B.names and not UNIT_RE.fullmatch(x)}   # 시트 이름·단위 글은 예시 값이 아님
    blob = json.dumps(E, ensure_ascii=False)
    strs = set(re.findall(r'"((?:[^"\\]|\\.)*)"', blob))
    leak = sorted(x for x in ex if any(x in s for s in strs))
    if leak:
        err.append(f'{f}: ENTRY 에 지도 예시 글이 들어감 {leak[:3]}')
    # NEED 9 (이름표): 이름표가 숫자뿐이거나, 지도 입력 칸의 양식 값(예시 값)과 같으면 멈춤 (짧은 숫자 예시도 막음)
    tvals = {}
    for c in inputs_all:
        v = B.wb[c[0]].cell(c[1], c[2]).value if c[0] in B.names else None
        if v is not None and not B.formula(*c) and str(v).strip():
            tvals.setdefault(norm_label(v), c)
    for e in fields + record + dv:
        t = norm_label(e.get('lab'))
        if re.fullmatch(r'[-+]?[\d.,\s]+(e[-+]?\d+)?', t, re.I) or t in tvals:
            err.append(f'{f}: 이름표가 예시 값 {e["c"]} ← {addr(*tvals[t]) if t in tvals else "숫자"}')
    return E, err, mis_skip


def collect_examples(o, out, under=False):
    if isinstance(o, dict):
        for k, v in o.items():
            collect_examples(v, out, under or k.startswith('example'))
    elif isinstance(o, list):
        for v in o:
            collect_examples(v, out, under)
    elif under and isinstance(o, str):
        t = o.strip()
        if len(t) >= 5 and not re.fullmatch(r'[A-Za-z]{1,4}|[\d.]+|[-–=]+', t):
            out.add(t)


def check_keys(f, E, err):
    bad = set(E) - KEYS['file']
    for k, items in (('slot', E['slots']), ('field', E['fields'] + E['record']), ('raw', E['raw']), ('result', E['results']),
                     ('derived', E['derived']), ('sp', E['sp'])):
        for x in items:
            bad |= set(x) - KEYS[k]
    if E['names']:
        bad |= set(E['names']) - KEYS['names']
    if bad:
        err.append(f'{f}: ENTRY 에 정해지지 않은 열쇠 {sorted(bad)}')
    for e in E['fields'] + E['record']:
        for k in ('lab', 'u'):
            if not isinstance(e.get(k, ''), str):
                err.append(f'{f}: {e["c"]} {k} 가 글이 아님')


STRIP = re.compile(r'"(?:[^"]|"")*"')
# INDIRECT("'"&A5&"'!I12") : 시트 이름은 칸 값, 칸 주소는 고정 → 모든 시트의 그 칸으로 봄 (VOCs·중금속)
IND_SHEETCELL = re.compile(r"""INDIRECT\(\s*"'"\s*&\s*'?[^&()]*?\$?[A-Z]{1,3}\$?[0-9]{1,7}\s*&\s*"'!\$?([A-Za-z]{1,3})\$?([0-9]{1,7})"\s*\)""", re.I)
DYNAMIC = re.compile(r'(?<![A-Za-z0-9_.])(INDIRECT|OFFSET)\s*\(', re.I)


class Cone:
    """결과 칸에서 참조를 거슬러 올라가는 길 (NEED 7·10).
    walk(시작 칸들) → (지난 수식 칸 set, 참조한 범위 list, 전체 여부). 수식 안 시트 없는 칸은 그 수식의 시트.
    INDIRECT("'"&A1&"'!B2") 꼴은 모든 시트의 B2 로, 그 밖의 INDIRECT·OFFSET 은 기록부 전체로 봄"""
    def __init__(self, B):
        self.B = B
        self.F = {(s, r, c): fx for (s, r, c, fx) in B.formulas()}
        self.by_sheet = {}
        for (s, r, c) in self.F:
            self.by_sheet.setdefault(s, []).append((r, c))
        self.edges = {}
        self.memo = {}

    def deps(self, k):
        """수식 칸 k 가 읽는 범위 [(시트, r1, c1, r2, c2)], 기록부 전체면 None"""
        if k not in self.edges:
            raw = self.F[k]
            fx = STRIP.sub('""', raw)
            boxes = list(self.B.refs(fx, sheet=k[0], carry=False) or [])
            n_ind = len(IND_SHEETCELL.findall(raw))
            for col, row in IND_SHEETCELL.findall(raw):
                c, r = CI(col.upper()), int(row)
                boxes += [(s, r, c, r, c) for s in self.B.names]
            n_dyn = len(DYNAMIC.findall(fx))
            self.edges[k] = None if n_dyn > n_ind else boxes
        return self.edges[k]

    def walk(self, starts):
        key = tuple(sorted(set(starts)))
        if key in self.memo:
            return self.memo[key]
        seen, boxes, whole = set(), [], False
        todo = [k for k in key if k in self.F]
        while todo:
            k = todo.pop()
            if k in seen:
                continue
            seen.add(k)
            d = self.deps(k)
            if d is None:
                whole = True
                todo += [x for x in self.F if x not in seen]
                continue
            for b in d:
                boxes.append(b)
                s, r1, c1, r2, c2 = b
                if (r2 - r1 + 1) * (c2 - c1 + 1) <= 64:
                    todo += [(s, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (s, r, c) in self.F and (s, r, c) not in seen]
                else:
                    todo += [(s, r, c) for (r, c) in self.by_sheet.get(s, []) if r1 <= r <= r2 and c1 <= c <= c2 and (s, r, c) not in seen]
        self.memo[key] = out = (seen, boxes, whole)
        return out

    def has(self, starts, cell):
        """cell(시트, 행, 열) 이 starts 의 계산에 쓰이는가"""
        seen, boxes, whole = self.walk(starts)
        if whole or cell in seen:
            return True
        s, r, c = cell
        return any(b[0] == s and b[1] <= r <= b[3] and b[2] <= c <= b[4] for b in boxes)


def cone_hits(B, starts, targets, C=None):
    """결과 칸 starts 에서 거슬러 올라가 targets(TODAY 등이 든 칸)에 닿으면 그 칸 하나"""
    C = C or Cone(B)
    seen, _, whole = C.walk([(b[0], b[1], b[2]) for b in starts if b])
    hit = sorted(seen & set(targets))
    return hit[0] if hit else (sorted(targets)[0] if whole and targets else None)


def feed_rows(x):
    """지도 feeds → 기준표 행 번호 set ([2] 또는 ['row 2 (…)'] 꼴). 못 읽으면 None (모든 결과 줄)"""
    out = set()
    for v in (x.get('feeds') or []):
        if isinstance(v, int) or str(v).strip().isdigit():
            out.add(int(v))
        else:
            out.update(int(n) for n in re.findall(r'\brows?\s+(\d+)', str(v)))
    return out or None


def sp_files(x):
    """SP_ROWS 한 줄이 값을 주는 기록부들 (forms: 스택파일럿 이름에 따라 바뀜 → 모두)"""
    out = [x['file']] if x.get('file') else []
    for fs in (x.get('forms') or {}).values():
        out += [f for f in fs if f not in out]
    return out


def sp_check(rules, files):
    """SP_ROWS 검사: 줄 번호 13~58 한 번씩, 기록부 이름이 golden 에 있음, 19종 모두 덮음"""
    err, seen, cover = [], set(), set()
    for x in rules.get('SP_ROWS', []):
        r = x.get('row')
        if not isinstance(r, int) or not 13 <= r <= 58 or r in seen:
            err.append(f'SP_ROWS: 줄 번호가 이상함 {r}')
        seen.add(r)
        if not str(x.get('name') or '').strip() or x.get('kind') not in ('particle', 'gas', 'analyzer', 'box', 'thc', 'plain'):
            err.append(f'SP_ROWS {r}: 이름·kind 없음')
        for f in sp_files(x):
            if f not in files:
                err.append(f'SP_ROWS {r}: 기록부에 없는 파일 {f}')
            cover.add(f)
    if seen and seen != set(range(13, 59)):
        err.append(f'SP_ROWS: 빠진 줄 {sorted(set(range(13, 59)) - seen)}')
    if seen and set(files) - cover:
        err.append(f'SP_ROWS: 스택파일럿 줄이 없는 기록부 {sorted(set(files) - cover)}')
    return err


def build(golden, maps_dir, rules_path, rows, info=None, log=print):
    """ENTRY 전체. maps_dir 가 없으면 {}"""
    if not maps_dir or not os.path.isdir(maps_dir):
        log('ENTRY: 지도 폴더 없음 → 값 넣기 준비 중', maps_dir)
        return {}
    rules = json.load(open(rules_path, encoding='utf8'))
    out, errs = {}, []
    files = sorted(os.path.basename(p) for p in glob.glob(os.path.join(golden, '*.xls*')))
    errs += sp_check(rules, files)
    for f in files:
        mp = os.path.join(maps_dir, os.path.splitext(f)[0] + '.json')
        if not os.path.exists(mp):
            errs.append(f'{f}: 지도 없음 {mp}'); continue
        m = json.load(open(mp, encoding='utf8'))
        E, err, skip = build_file(f, os.path.join(golden, f), m, (rules.get('files') or {}).get(f, {}), rows, (info or {}).get(f), rules)
        errs += err
        out[f] = E
        ids = {x['id'] for x in E['slots']}
        errs += [f'{f}: SP_ROWS 묶음 {x["slot"]} 이 ENTRY 묶음 {sorted(ids)} 에 없음' for x in E['sp'] if x['slot'] not in ids]
    for f in rules.get('files', {}):
        if f not in files:
            errs.append(f'entry_rules.json: 기록부에 없는 파일 {f}')
    for x in NOTES:
        log('ENTRY 알림:', x)
    NOTES.clear()
    if errs:
        fail(errs)
    n = sum(len(e['fields']) for e in out.values())
    log(f'ENTRY: 기록부 {len(out)}종, 값 넣기 칸 {n}개, 기록용 {sum(len(e["record"]) for e in out.values())}개, '
        f'기기 자료 {sum(len(e["raw"]) for e in out.values())}곳, 결과 {sum(len(e["results"]) for e in out.values())}줄, 켬 {sum(e["on"] for e in out.values())}')
    return out


if __name__ == '__main__':
    import sys
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import prefill_map
    golden, master, maps = sys.argv[1:4]
    rows = json.load(open(master, encoding='utf8'))
    E = build(golden, maps, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'entry_rules.json'), rows, prefill_map.build(golden, rows), log=lambda *a: print(*a, file=sys.stderr))
    print(json.dumps(E, ensure_ascii=False, indent=1) if '--json' in sys.argv else f'{len(json.dumps(E, ensure_ascii=False)) / 1e3:.1f} KB')
