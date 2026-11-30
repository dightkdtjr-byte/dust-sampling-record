# GC/MS 기록부 3종(이황화탄소·이황화메틸·VOCs): 기록부 시트 안에 붙이는 기기 표(K1:S39 등)를 고정 줄·열 대신 이름·머리글로 (실행은 tools/labform/rawfind.py)
import sys, re, os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))   # tools/labform (tplkit)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from tplkit import Book, unescape
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL
import xcell

QCLIST = '{"QC","CCV","CC-","MBS","MB-","LCS","CHK","CHECK","BLK","BLANK","SPIKE","SPK","RINSE","WASH","SOLVENT","TUNE","BFB","AIR"}'
DIGITS = '{"0","1","2","3","4","5","6","7","8","9"}'
OK = '정상'
CHECK = '기기 자료 확인'


class Helper:
    def __init__(self, zone, base='AH', roles=(), slot_rule='last', guard=None, unit='PPB'):
        self.slot_rule = slot_rule
        self.unit = unit                   # 수식이 전제로 하는 결과 농도 단위 (이황화탄소 ppm, 이황화메틸·VOCs ppb)
        self.guard = guard or {}           # 붙이는 칸 넘침 확인: sent=[(칸, 원래 글)], blank=[비어 있어야 하는 범위]
        (self.zc1, self.zr1, self.zc2, self.zr2) = zone
        self.Z = f'${self.zc1}${self.zr1}:${self.zc2}${self.zr2}'
        self.ZOFF = f'-COLUMN(${self.zc1}${self.zr1})+1'
        self.b = CI(base)
        self.h0 = 4                        # first helper data row (paste row zr1)
        self.n = self.zr2 - self.zr1 + 1
        self.col = {k: CL(self.b + i) for i, k in enumerate(
            ['p', 'name', 'stem', 'hdr', 'nres', 'nexp', 'nresp', 'typec', 'resc', 'expc', 'respc', 'type', 'cls', 'num', 'pre', 'num2', 'slot', 'body', 'key'])}
        self.col['runit'] = CL(self.b + 19)      # 결과 농도 머리글 단위가 수식이 쓰는 단위가 아니면 1 (역할 표 앞의 빈 열)
        self.rt = self.b + 20
        self.rcol = {k: CL(self.rt + i) for i, k in enumerate(['label', 'key', 'row', 'name', 'vc', 'rc'])}
        self.gt = self.rt + 7
        self.gk, self.gv = CL(self.gt), CL(self.gt + 1)
        self.roles = list(roles)           # (label, key, kind)
        self.role_row = {}                 # key -> helper row index in role table
        self.g = {}                        # global name -> abs ref

    def hrow(self, p):
        return self.h0 + (p - self.zr1)

    def rng(self, k):
        c = self.col[k]
        return f'${c}${self.h0}:${c}${self.h0 + self.n - 1}'

    def conds(self, p, toks):
        rng = f'${self.zc1}{p}:${self.zc2}{p}'
        H = f'UPPER(SUBSTITUTE(SUBSTITUTE(TRIM({rng}&"")," ",""),".",""))'
        return rng, '+'.join(f'({H}="{t}")+(LEFT({H},{len(t) + 1})="{t}(")+(LEFT({H},{len(t) + 1})="{t}[")' for t in toks)

    def agg(self, p, toks):
        rng, conds = self.conds(p, toks)
        return f'IFERROR(_xlfn.AGGREGATE(15,6,COLUMN({rng})/(({conds})>0),1),"")'

    def cnt(self, p, toks):
        rng, conds = self.conds(p, toks)
        return f'SUMPRODUCT(--(({conds})>0))'

    def zindex(self, rowexpr, colexpr):
        r = rowexpr if self.zr1 == 1 else f'{rowexpr}-{self.zr1}+1'
        return f'INDEX({self.Z},{r},{colexpr}{self.ZOFF})'

    def build(self):
        cells = {}
        c = self.col
        NCref = None
        # global table rows
        gnames = ['nc', 'nstd', 'nfb', 'ns', 'nqc', 'fstd', 'ffb', 'fs', 'unused', 'sbody', 'sother', 'fbbody', 'fbother',
                  'novc', 'nostdc', 'dupres', 'dupstd', 'status', 'stdstatus', 'badunit', 'overflow']
        glabels = {'nc': '이름 열 번호 (머리글 Data)', 'nstd': '표준(STD) 행 수', 'nfb': '현장바탕(FB) 행 수', 'ns': '시료 행 수',
                   'nqc': 'QC·CCV·바탕 등 쓰지 않는 행 수', 'fstd': '찾은 표준 역할 수', 'ffb': '찾은 현장바탕 역할 수', 'fs': '찾은 시료 역할 수',
                   'unused': '칸에 못 넣은 시료·바탕 행 수 (번호 중복·초과·번호 없음)', 'sbody': '시료 이름 (끝 번호 뺀 것)',
                   'sother': '다른 이름의 시료 행 수', 'fbbody': '현장바탕 이름 (끝 번호 뺀 것)', 'fbother': '다른 이름의 현장바탕 행 수',
                   'novc': '결과 농도 열을 못 찾은 역할 수', 'nostdc': '표준 농도·감응 열을 못 찾은 칸 수',
                   'dupres': '결과 농도 머리글이 둘 이상인 머리글 행 수', 'dupstd': '표준 농도·감응 머리글이 둘 이상인 머리글 행 수',
                   'status': '자료 상태 (결과)', 'stdstatus': '자료 상태 (검량선 표)', 'badunit': f'결과 농도 단위가 {self.unit.lower()}가 아닌 머리글 행 수',
                   'overflow': '붙이는 칸 넘침 (칸 끝 줄에 자료·칸 밖 글자가 바뀜·칸 오른쪽에 자료)'}
        for i, k in enumerate(gnames):
            self.g[k] = f'${self.gv}${self.h0 + i}'
        G = self.g
        NC = G['nc']
        # titles
        cells[f'{c["p"]}1'] = ('s', f'기기 자료 위치(자동) — 붙인 기기 자료({self.Z.replace("$", "")})를 시료 이름·머리글로 찾습니다. 이 칸들은 손대지 마세요.')
        heads = {'p': '붙인 행', 'name': '이름(정리)', 'stem': '이름(확장자 뺌)', 'hdr': '머리글 행', 'nres': '결과 농도 머리글 수',
                 'nexp': '표준 농도 머리글 수', 'nresp': '감응 머리글 수', 'typec': 'Type 열', 'resc': '결과 농도 열',
                 'expc': '표준 농도 열', 'respc': '감응 열', 'type': 'Type', 'cls': '구분', 'num': '끝 번호', 'pre': '끝 번호 앞부분',
                 'num2': '앞 번호', 'slot': '칸 번호', 'body': '이름 몸통', 'key': '역할 열쇠', 'runit': '결과 단위 다름'}
        for k, t in heads.items():
            cells[f'{c[k]}3'] = ('s', t)
        first = self.hrow(self.zr1)
        for p in range(self.zr1, self.zr2 + 1):
            h = self.hrow(p)
            R = lambda k: f'{c[k]}{h}'
            P = lambda k: f'{c[k]}{h - 1}'
            nm, st = R('name'), R('stem')
            cells[R('p')] = ('n', p)
            cells[R('name')] = ('f', f'=IF({NC}="","",TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER({self.zindex(p, NC)}&""),"\u00a0"," "),"　"," "),"_","-")))')
            dot = f'FIND("|",SUBSTITUTE({nm},".","|",LEN({nm})-LEN(SUBSTITUTE({nm},".",""))))'
            ext = f'MID({nm},{dot}+1,9)'
            cells[st] = ('f', f'=IF(ISERROR(FIND(".",{nm})),{nm},IF(AND(LEN({ext})<=4,SUMPRODUCT(--ISNUMBER(FIND({DIGITS},{ext})))=0),LEFT({nm},{dot}-1),{nm}))')
            ishdr = f'OR({st}="DATA",SUBSTITUTE({st}," ","")="DATAFILE",SUBSTITUTE({st}," ","")="SAMPLENAME")'
            prev = (lambda k: '""') if h == first else P
            cells[R('hdr')] = ('f', f'=IF({ishdr},{p},{prev("hdr")})')
            TOK = {'typec': ['TYPE', 'SAMPLETYPE'], 'resc': ['FINALCONC', 'AMOUNT', 'CALCCONC'], 'expc': ['EXPCONC', 'EXPCON'], 'respc': ['RESP', 'AREA']}
            for kc, kk in (('nres', 'resc'), ('nexp', 'expc'), ('nresp', 'respc')):
                cells[R(kc)] = ('f', f'=IF({R("hdr")}={p},{self.cnt(p, TOK[kk])},"")')
            cells[R('typec')] = ('f', f'=IF({R("hdr")}={p},{self.agg(p, TOK["typec"])},{prev("typec")})')
            for kc, kk in (('nres', 'resc'), ('nexp', 'expc'), ('nresp', 'respc')):   # 같은 머리글이 둘 이상이면 열을 비워 둔다 (아무 열이나 쓰지 않게)
                cells[R(kk)] = ('f', f'=IF({R("hdr")}={p},IF({R(kc)}>1,"",{self.agg(p, TOK[kk])}),{prev(kk)})')
            # 결과 농도 머리글의 괄호 안 단위: 없거나 수식이 쓰는 단위(ppb·ppbv 또는 ppm·ppmv)면 0, 다른 단위면 1
            hu = f'UPPER(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({self.zindex(p, R("resc"))}&"")," ",""),"[","("),"]",")"))'
            un = f'SUBSTITUTE(IFERROR(MID({hu},FIND("(",{hu})+1,20),""),")","")'
            # 괄호 안 앞 세 글자가 PPB/PPM이면 같은 단위 (ppbv·ppb v/v·ppm(v)도), 단위가 없으면 그대로
            cells[R('runit')] = ('f', f'=IF(OR({R("hdr")}<>{p},{R("resc")}=""),"",IF(OR({un}="",LEFT({un},3)="{self.unit}"),0,1))')
            cells[R('type')] = ('f', f'=IF(OR({R("typec")}="",{st}=""),"",UPPER(TRIM({self.zindex(p, R("typec"))}&"")))')
            ty, hd, tc = R('type'), R('hdr'), R('typec')
            fb = f'OR(ISNUMBER(SEARCH("-FB-","-"&{st}&"-")),LEFT({st},2)="FB",ISNUMBER(SEARCH("FIELD",{st})),ISNUMBER(SEARCH("현장바탕",{st})))'
            cells[R('cls')] = ('f', f'=IF(OR({st}="",{hd}="",{hd}={p},LEFT({st},1)="<",LEFT({st},1)="("),"",IF({ty}="CAL","STD",'
                                     f'IF(AND({ty}<>"",{ty}<>"SAMPLE"),"QC",IF(AND({ty}="",{tc}<>""),"",'
                                     f'IF(SUMPRODUCT(--(LEFT({st},LEN({QCLIST}))={QCLIST}))>0,"QC",'
                                     f'IF(LEFT({st},3)="STD",IF({ty}="SAMPLE","QC","STD"),IF({fb},"FB","S")))))))')
            cl = R('cls')
            dash = f'FIND("|",SUBSTITUTE({st},"-","|",LEN({st})-LEN(SUBSTITUTE({st},"-",""))))'
            fbs = f'OR({cl}="FB",{cl}="S")'
            cells[R('num')] = ('f', f'=IF({fbs},IFERROR(--MID({st},IFERROR({dash},0)+1,9),""),"")')
            cells[R('pre')] = ('f', f'=IF({fbs},IFERROR(LEFT({st},{dash}-1),""),"")')
            pr = R('pre')
            dash2 = f'FIND("|",SUBSTITUTE({pr},"-","|",LEN({pr})-LEN(SUBSTITUTE({pr},"-",""))))'
            cells[R('num2')] = ('f', f'=IF(OR({R("num")}="",{pr}=""),"",IFERROR(--MID({pr},IFERROR({dash2},0)+1,9),""))')
            n1, n2 = R('num'), R('num2')
            body1 = f'IF({n1}="",{st},{pr})'
            if self.slot_rule == 'last':          # 칸 번호 = 끝 번호 (이황화탄소·이황화메틸: …-FB-1-<반복>, …-1-<반복>)
                cells[R('slot')] = ('f', f'=IF({fbs},{n1},"")')
                cells[R('body')] = ('f', f'=IF({fbs},{body1},"")')
            else:                                 # VOCs 시료: 칸 번호 = 끝 번호 하나면 그것, 끝 번호가 둘이면 앞 번호 (…-VOCs-<시료>, …_VOC_<시료>-<주입>)
                cells[R('slot')] = ('f', f'=IF({cl}="S",IF({n2}="",{n1},{n2}),IF({cl}="FB",{n1},""))')
                cells[R('body')] = ('f', f'=IF({cl}="S",IF({n2}="",{body1},IFERROR(LEFT({pr},{dash2}-1),"")),IF({cl}="FB",{body1},""))')
            J0, K0 = f'${c["cls"]}${first}', f'${c["slot"]}${first}'
            sl = R('slot')
            cells[R('key')] = ('f', f'=IF({cl}="STD","STD|"&COUNTIF({J0}:{cl},"STD"),IF({fbs},{cl}&"|"&{sl}&"|"&COUNTIFS({J0}:{cl},{cl},{K0}:{sl},{sl}),""))')
        # role table
        rc = self.rcol
        cells[f'{rc["label"]}1'] = ('s', '역할별로 찾은 행·열 (자동)')
        for k, t in {'label': '역할', 'key': '찾는 열쇠', 'row': '찾은 행', 'name': '찾은 이름', 'vc': '값 열', 'rc': '감응 열'}.items():
            cells[f'{rc[k]}3'] = ('s', t)
        rows_by_kind = {'STD': [], 'FB': [], 'S': []}
        for i, (label, key, kind) in enumerate(self.roles):
            h = self.h0 + i
            self.role_row[key] = h
            rows_by_kind[kind].append(h)
            R = lambda k: f'${rc[k]}${h}'
            cells[R('label')] = ('s', label)
            cells[R('key')] = ('s', key)
            cells[R('row')] = ('f', f'=IFERROR(MATCH({R("key")},{self.rng("key")},0)+{self.zr1 - 1},"")')
            cells[R('name')] = ('f', f'=IF({R("row")}="","",{self.zindex(R("row"), NC)}&"")')
            ix = R('row') if self.zr1 == 1 else f'{R("row")}-{self.zr1}+1'
            if kind == 'STD':
                cells[R('vc')] = ('f', f'=IF({R("row")}="","",INDEX({self.rng("expc")},{ix}))')
                cells[R('rc')] = ('f', f'=IF({R("row")}="","",INDEX({self.rng("respc")},{ix}))')
            else:
                cells[R('vc')] = ('f', f'=IF({R("row")}="","",INDEX({self.rng("resc")},{ix}))')
        col = lambda k, hs: ','.join(f'${rc[k]}${h}' for h in hs) or '""'
        # global table
        cells[f'{self.gk}1'] = ('s', '찾은 결과 점검 (자동)')
        cells[f'{self.gk}3'] = ('s', '항목'); cells[f'{self.gv}3'] = ('s', '값')
        for k in gnames:
            cells[f'{self.gk}{G[k][-len(str(int(G[k].split("$")[-1]))):] if False else G[k].split("$")[-1]}'] = ('s', glabels[k])
        Zn = f'UPPER(SUBSTITUTE(SUBSTITUTE(TRIM({self.Z}&"")," ",""),".",""))'
        F = {}
        F['nc'] = f'=IFERROR(_xlfn.AGGREGATE(15,6,COLUMN({self.Z})/((({Zn}="DATA")+({Zn}="DATAFILE")+({Zn}="SAMPLENAME"))>0),1),"")'
        J, L = self.rng('cls'), self.rng('body')
        F['nstd'] = f'=COUNTIF({J},"STD")'
        F['nfb'] = f'=COUNTIF({J},"FB")'
        F['ns'] = f'=COUNTIF({J},"S")'
        F['nqc'] = f'=COUNTIF({J},"QC")'
        F['fstd'] = f'=COUNT({col("row", rows_by_kind["STD"])})'
        F['ffb'] = f'=COUNT({col("row", rows_by_kind["FB"])})'
        F['fs'] = f'=COUNT({col("row", rows_by_kind["S"])})'
        F['unused'] = f'={G["nfb"]}+{G["ns"]}-{G["ffb"]}-{G["fs"]}'
        F['sbody'] = f'=IFERROR(INDEX({L},MATCH("S",{J},0)),"")'
        F['sother'] = f'=IF({G["sbody"]}="",0,COUNTIFS({J},"S",{L},"<>"&{G["sbody"]}))'
        F['fbbody'] = f'=IFERROR(INDEX({L},MATCH("FB",{J},0)),"")'
        F['fbother'] = f'=IF({G["fbbody"]}="",0,COUNTIFS({J},"FB",{L},"<>"&{G["fbbody"]}))'
        F['novc'] = f'={G["ffb"]}+{G["fs"]}-COUNT({col("vc", rows_by_kind["FB"] + rows_by_kind["S"])})'
        F['nostdc'] = f'=2*{G["fstd"]}-COUNT({col("vc", rows_by_kind["STD"])},{col("rc", rows_by_kind["STD"])})'
        F['dupres'] = f'=COUNTIF({self.rng("nres")},">1")'
        F['dupstd'] = f'=COUNTIF({self.rng("nexp")},">1")+COUNTIF({self.rng("nresp")},">1")'
        F['badunit'] = f'=SUM({self.rng("runit")})'
        # 넘침: 붙이는 칸 마지막 줄까지 자료가 차 있거나(더 긴 자료가 잘렸을 수 있음), 칸 바로 밖 고정 글자가 바뀌었거나, 칸 오른쪽에 자료가 있음
        ov = [f'(COUNTA(${self.zc1}${self.zr2}:${self.zc2}${self.zr2})>0)']
        ov += [f'(TRIM({ref}&"")<>"{txt}")' for ref, txt in self.guard.get('sent', [])]
        ov += [f'(COUNTA({rg})>0)' for rg in self.guard.get('blank', [])]
        F['overflow'] = '=' + '+'.join(ov)
        OVF = f'IF({G["overflow"]}>0,"{CHECK}: 기기 자료가 붙이는 칸({self.Z.replace("$", "")})보다 큼",'
        F['status'] = (f'={OVF}IF({NC}="","{CHECK}: Data 머리글 없음",IF({G["dupres"]}>0,"{CHECK}: 결과 농도 머리글이 둘 이상",IF({G["badunit"]}>0,"{CHECK}: 결과 농도 단위가 {self.unit.lower()}가 아님",IF({G["fs"]}=0,"{CHECK}: 시료 행 없음",'
                       f'IF({G["ffb"]}=0,"{CHECK}: 현장바탕(FB) 행 없음",IF({G["novc"]}>0,"{CHECK}: 결과 농도 머리글 없음",'
                       f'IF({G["sother"]}>0,"{CHECK}: 시료 이름이 두 가지 이상",IF({G["fbother"]}>0,"{CHECK}: 현장바탕 이름이 두 가지 이상",'
                       f'IF({G["unused"]}>0,"{CHECK}: 칸에 못 넣은 시료·바탕 행 있음","{OK}"))))))))))')
        F['stdstatus'] = (f'={OVF}IF({NC}="","{CHECK}: Data 머리글 없음",IF({G["dupstd"]}>0,"{CHECK}: 표준 농도·감응 머리글이 둘 이상",IF({G["fstd"]}=0,"{CHECK}: 표준 행 없음",'
                          f'IF({G["nostdc"]}>0,"{CHECK}: 표준 농도·감응 머리글 없음",IF({G["nstd"]}>{G["fstd"]},"{CHECK}: 표준이 칸보다 많음","{OK}"))))))')
        for k, f in F.items():
            cells[G[k].replace('$', '')] = ('f', f)
        self.cells = {k.replace('$', ''): v for k, v in cells.items()}
        return self.cells

    # references for rewritten formulas
    def r(self, key, what):
        h = self.role_row[key]
        return f'${self.rcol[what]}${h}'

    def name_f(self, key, explicit=None, ifblank=True):
        r = self.r(key, 'row')
        x = self.zindex(r, self.g['nc'])
        miss = f'IF({explicit},"{CHECK}","")' if explicit else '""'
        inner = f'IF({x}="","",{x})' if ifblank else x
        return f'=IF({r}="",{miss},{inner})'

    def val_f(self, key, which='vc', ifblank=True):
        r, vc = self.r(key, 'row'), self.r(key, which)
        x = self.zindex(r, vc)
        num = f'IFERROR(VALUE(TRIM({x})),{x})'        # 숫자 모양 글자로 붙은 값도 숫자로 (표 서식대로 보이게)
        inner = f'IF({x}="","",{num})' if ifblank else num
        return f'=IF(OR({r}="",{vc}=""),"",{inner})'

    def rule_f(self, key, orig, namecell, valcell):
        """original value rule with the two positional refs swapped for INDEX lookups"""
        r, vc = self.r(key, 'row'), self.r(key, 'vc')
        f = orig[1:] if orig.startswith('=') else orig
        f2 = re.sub(rf'(?<![A-Z$]){namecell}(?!\d)', self.zindex(r, self.g['nc']), f)
        f2 = re.sub(rf'(?<![A-Z$]){valcell}(?!\d)', self.zindex(r, vc), f2)
        assert f2 != f
        return f'=IF(OR({r}="",{vc}=""),"",{f2})'


D27_OLD = 'IF(OR(I32&""="실측산소 입력"),"실측산소 입력",'
D27_NEW = f'IF(OR(I32&""="실측산소 입력",I32&""="{CHECK}"),I32&"",'


def formula(b, sheet, ref):
    m = re.search(rf'<c r="{ref}"[^>]*>(?:<f>(.*?)</f>)', b.sx(sheet), re.S)
    return '=' + unescape(m.group(1)) if m else None


def roles_cs():
    roles = [(f'표준 {i}', f'STD|{i}', 'STD') for i in range(1, 9)]
    roles += [(f'현장바탕 {k}', f'FB|{k}|1', 'FB') for k in range(1, 4)]
    roles += [(f'시료 {k}', f'S|{k}|1', 'S') for k in range(1, 4)]
    return roles


def build_cs(b, sheet, kind):
    """kind 'cs2' or 'dmds' (same template, different helper columns)"""
    zone = ('K', 1, 'S' if kind == 'cs2' else 'Q', 39)
    nx = 'T' if kind == 'cs2' else 'R'           # 칸 바로 오른쪽 (검량선·시료 도움 표의 고정 글자)
    guard = dict(sent=[(f'{nx}3', '<STD>'), (f'{nx}4', 'Data'), (f'{nx}14', '<SAMPLE>'), (f'{nx}15', 'Data'), ('K40', '<허가배출기준>')])
    for ref, txt in guard['sent']:
        assert str(b.wb[sheet][ref].value).strip() == txt, (sheet, ref, b.wb[sheet][ref].value)
    hp = Helper(zone, 'AH', roles_cs(), guard=guard, unit='PPM' if kind == 'cs2' else 'PPB')
    cells = dict(hp.build())
    if kind == 'cs2':
        nameC, concC, respC, sname, sval, rule_col = 'T', 'U', 'V', 'T', 'U', 'D'
    else:
        nameC, concC, respC, sname, sval, rule_col = 'R', 'S', 'T', 'R', 'S', 'E'
    G = hp.g
    for i in range(1, 9):
        r = 4 + i
        key = f'STD|{i}'
        cells[f'{nameC}{r}'] = ('f', hp.name_f(key, explicit=f'{G["stdstatus"]}<>"{OK}"' if i == 1 else None))
        cells[f'{concC}{r}'] = ('f', hp.val_f(key, 'vc'))
        cells[f'{respC}{r}'] = ('f', hp.val_f(key, 'rc'))
    slots = [('FB|1|1', 16, G['ffb']), ('FB|2|1', 17, None), ('FB|3|1', 18, None), ('S|1|1', 19, G['fs']), ('S|2|1', 20, None), ('S|3|1', 21, None)]
    for key, pr, cnt in slots:
        expl = f'{cnt}=0' if cnt else None
        cells[f'{sname}{pr}'] = ('f', hp.name_f(key, explicit=expl, ifblank=False))
        cells[f'{sval}{pr}'] = ('f', hp.val_f(key, 'vc', ifblank=False))
        br = pr + 16                                  # B32.. reads K16..
        cells[f'B{br}'] = ('f', hp.name_f(key, explicit=expl, ifblank=False))
        orig = formula(b, sheet, f'{rule_col}{br}')
        cells[f'{rule_col}{br}'] = ('f', hp.rule_f(key, orig, f'K{pr}', f'O{pr}'))
    i32 = formula(b, sheet, 'I32')
    cells['I32'] = ('f', f'=IF({G["status"]}="{OK}",{i32[1:]},"{CHECK}")')
    d27 = formula(b, sheet, 'D27')
    assert D27_OLD in d27
    cells['D27'] = ('f', d27.replace(D27_OLD, D27_NEW))
    avgc = 'X' if kind == 'cs2' else 'U'          # 보조 평균 칸: 역할이 통째로 없을 때 #DIV/0! 대신 빈칸
    for r in (16, 19):
        cells[f'{avgc}{r}'] = ('f', f'=IFERROR(AVERAGE({sval}{r}:{sval}{r + 2}),"")')
    if kind == 'dmds':
        cells['F45'] = ('f', '=S5')
        for r in range(46, 51):
            cells[f'F{r}'] = ('f', f'=S{r - 40}')
        for r in range(45, 51):
            cells[f'H{r}'] = ('f', f'=T{r - 40}')
    b.setsx(sheet, xcell.set_cells(b.sx(sheet), cells))
    return hp


def roles_vocs():
    roles = [(f'표준 {i}', f'STD|{i}', 'STD') for i in range(1, 11)]
    roles += [(f'현장바탕 {k}', f'FB|{k}|1', 'FB') for k in range(1, 3)]
    roles += [(f'시료 {n} ({j}번째 행)', f'S|{n}|{j}', 'S') for n in range(1, 4) for j in range(1, 4)]
    return roles


def build_vocs(b, sheet):
    guard = dict(sent=[('K36', '<STD>'), ('K37', 'Data')], blank=['$T$1:$V$35'])
    for ref, txt in guard['sent']:
        assert str(b.wb[sheet][ref].value).strip() == txt, (sheet, ref, b.wb[sheet][ref].value)
    hp = Helper(('K', 1, 'S', 35), 'AH', roles_vocs(), slot_rule='vocs', guard=guard)
    cells = dict(hp.build())
    G = hp.g
    for i in range(1, 11):
        r = 37 + i
        key = f'STD|{i}'
        cells[f'K{r}'] = ('f', hp.name_f(key, explicit=f'{G["stdstatus"]}<>"{OK}"' if i == 1 else None))
        cells[f'L{r}'] = ('f', hp.val_f(key, 'vc'))
        cells[f'M{r}'] = ('f', hp.val_f(key, 'rc'))
    slots = [('FB|1|1', 51, 17, G['ffb']), ('FB|2|1', 52, 18, None)]
    for n in range(1, 4):
        for j in range(1, 4):
            hr = 53 + 3 * (n - 1) + (j - 1)
            slots.append((f'S|{n}|{j}', hr, hr - 34, G['fs'] if (n, j) == (1, 1) else None))
    for key, hr, pr, cnt in slots:
        cells[f'K{hr}'] = ('f', hp.name_f(key, explicit=f'{cnt}=0' if cnt else None))
        orig = formula(b, sheet, f'L{hr}')
        cells[f'L{hr}'] = ('f', hp.rule_f(key, orig, f'K{pr}', f'O{pr}'))
    i32 = formula(b, sheet, 'I32')
    cells['I32'] = ('f', f'=IF({G["status"]}="{OK}",{i32[1:]},"{CHECK}")')
    d27 = formula(b, sheet, 'D27')
    assert D27_OLD in d27
    cells['D27'] = ('f', d27.replace(D27_OLD, D27_NEW))
    # 바탕시료 농도 G32(=O51, 현장바탕 평균): 현장바탕 값이 하나도 없으면 0 대신 빈칸, 시료 계산은 N()으로 0
    assert formula(b, sheet, 'G32') == '=O51', formula(b, sheet, 'G32')
    cells['G32'] = ('f', '=IF(COUNT(L51:L52)=0,"",O51)')
    for r in (32, 33, 34):
        h = formula(b, sheet, f'H{r}')
        assert h.count('-G$32') == 1, h
        cells[f'H{r}'] = ('f', h.replace('-G$32', '-N(G$32)'))
    b.setsx(sheet, xcell.set_cells(b.sx(sheet), cells))
    return hp


def build(src, dst):
    """rawfind.py에서 부름: 파일 이름으로 기록부를 골라 바꿈"""
    fn = os.path.basename(src)
    b = Book(src)
    if 'VOCs' in fn:
        for s in [s for s in b.sheets if s not in ('시험기록부-VOCs', '기준')]:
            build_vocs(b, s)
    elif 'CS2' in fn:
        build_cs(b, '시험기록부-이황화탄소', 'cs2')
    elif '이황화메틸' in fn:
        build_cs(b, '시험기록부-이황화메틸', 'dmds')
    b.finish(dst)


def main(src_dir, dst_dir):
    os.makedirs(dst_dir, exist_ok=True)
    for fn, kind, sheets in (('시험기록부_CS2.xlsx', 'cs2', ['시험기록부-이황화탄소']),
                             ('시험기록부_이황화메틸.xlsx', 'dmds', ['시험기록부-이황화메틸']),
                             ('시험기록부_VOCs.xlsm', 'vocs', None)):
        b = Book(os.path.join(src_dir, fn))
        if kind == 'vocs':
            sheets = [s for s in b.sheets if s not in ('시험기록부-VOCs', '기준')]
            for s in sheets:
                build_vocs(b, s)
        else:
            build_cs(b, sheets[0], kind)
        b.finish(os.path.join(dst_dir, fn))
        print('built', fn, sheets)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
