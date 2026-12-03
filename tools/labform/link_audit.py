# 검증 방식 14: 원본 ↔ 최종 대조 — (가) 원본에서 수식이던 칸이 값·빈칸이 되지 않았는지(따오던 것 유지), 바뀐 수식이 가리키던 칸을
# 그대로 가리키는지(빠진 칸은 의도한 변경 목록과 대조), 없는 시트를 가리키는 수식 (나) 원본의 약속 문자: 표준산소 칸에 "-"·"X"를 적으면 보정 안 함
#   python3 -I tools/labform/link_audit.py <원본 폴더> <기록부 폴더> <작업 폴더>
import sys, os, re, glob, json, collections, shutil, subprocess, warnings
warnings.filterwarnings('ignore'); import openpyxl
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
from tplkit import Book
SRC, G, W = sys.argv[1:4]
if os.path.exists(W): shutil.rmtree(W)
os.makedirs(W)
KEY = {'불소화합물': '플루오린화합물', '브롬': '브로민화합물', '시안화수소': '사이안화수소', '포름알데하이드': '폼알데하이드'}
def key(p):
    k = re.search(r'시험기록부_([^_]+?)(?:_|\.xls)', os.path.basename(p)).group(1); return KEY.get(k, k)
orig = {key(p): p for p in glob.glob(SRC + '/**/*.xls*', recursive=True)}
gold = {key(p): p for p in glob.glob(G + '/*.xls[xm]')}
ref = re.compile(r"(?:(?:'([^']+)'|([^\s!(),=<>&\"'+*/:^-]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")
def refs(f):
    f = re.sub(r'"[^"]*"', '', f)
    return {((m.group(1) or m.group(2) or '').strip(), m.group(3) + m.group(4) + (':' + m.group(5) + m.group(6) if m.group(5) else '')) for m in ref.finditer(f)}
# 의도한 변경: 빠져도 되는 칸 (기록부 열쇠, 칸 정규식, 빠진 칸 정규식, 까닭)
OK = [(r'.*', r'.*', r'^[H-K](1[6-9]|2[0-9])$', '방법검출한계 칸 → 기준 시트'),
      (r'VOCs', r'O(53|56|59)', r'^N\d+$', '희석배수는 H열에서 한 번만'),
      (r'VOCs', r'D(32|33|34)', r'^L\d+$', '시료 농도 = 반복 주입 평균(O열, L열 세 칸의 평균)'),
      (r'PAHs', r'B5[78]', r'^A\d+$', '검증시료 RRF를 같은 주입의 값으로 (식 9)'),
      (r'먼지', r'J18', r'^M3$', '표준산소(L3) 유무로 보정'),
      (r'브로민화합물|플루오린화합물|염화수소', r'F3', r'^B8$', '현장바탕 측정 여부는 B8:B10 개수로'),
      (r'수은화합물', r'R3', r'^[PQ]3$', '표준산소·실측산소 입력 칸(Q15·Q16)을 직접'),
      (r'중금속', r'J22', r'^H25$', '베릴륨이 카드뮴 열을 읽던 것 고침'),
      # v2.3.2 재검증으로 고친 것 (검증결과.md 「v2.3.2에서 바뀐 것」)
      (r'CS2', r'D3[2-7]', r'^U(1[6-9]|2[01])$', 'GC/MS 기기 표 한 줄 규칙: ND 확인을 U열(=O열) 대신 O열·데이터 이름 K열로'),
      (r'이황화메틸', r'E3[2-7]', r'^S(1[6-9]|2[01])$', 'GC/MS 기기 표 한 줄 규칙: ND 확인을 S열(=O열) 대신 O열·데이터 이름 K열로'),
      (r'VOCs', r'F26', r'^E32$', '요약 시료 주입량을 다른 물질(Acrylonitrile) 칸 대신 그 물질 시트 값으로'),
      (r'암모니아', r'D(2[1-9]|3[0-2])', r'^[BD](\d|1[0-5])$', '시료 NH3 부피를 계산과정 E열(농도×희석배수×분취량)로'),
      (r'중금속', r'I7', r'^F6$', '시험기한 13시 전 규칙을 라벨 칸 F6 대신 시각 칸 E6으로'),
      (r'중금속', r'[C-I]25', r'^C16$', '시료 용액 부피 100 mL 숫자 고정 (기록부 J22와 같게, 사용자 결정)'),
      (r'VOCs', r'Q53', r'^P53:P61$', '인쇄 영역 밖 최종농도 보조 칸 = 결과 경로 값(H32:H34 평균, 희석배수·바탕 반영)'),
      (r'VOCs', r'R53', r'^Q53$', '인쇄 영역 밖 최종농도(ppm) 보조 칸 = 결과 I32'),
      (r'암모니아', r'K24', r'^K24:L26$', 'BA 보정값 표시를 (전체) 시트 칸 대신 자기 계산과정 값·자기 기준 줄로'),
      # v2.3.2 3차: 산소 보정 식이 계산 자릿수에서 버린 칸 대신 버리기 전 식을 직접 씀 (버림이 두 번 되지 않게)
      (r'먼지', r'N3', r'^K3$', '산소 보정 식에 K3의 버리기 전 식을 넣음'),
      (r'수은화합물', r'R3', r'^O3$', '산소 보정 식에 O3의 버리기 전 식을 넣음'),
      (r'중금속', r'[C-I]27', r'^[C-I]25$', '산소 보정 식에 25행의 버리기 전 식을 넣음'),
      (r'황화수소', r'P3', r'^O6$', '산소 보정 식에 O6의 버리기 전 식을 넣음'),
      # v2.3.3: 기기 값 음수·"-"는 0, 빈칸만 평균에서 뺌 (사용자 결정) — 평균을 범위 대신 세 칸을 하나씩
      (r'.*알데하이드', r'C(8|11|14|17)', r'^B\d+:B\d+$', '평균: 빈칸만 빼고 음수·"-"는 0으로 (범위 대신 세 칸을 하나씩)'),
      # v2.3.3 rawfind: PAHs 기기 자료를 INDIRECT("'"&C$2&"'!D16") 고정 줄 대신 이름·머리글로 (시트 이름 칸 2행은 성분 확인에만 씀)
      (r'PAHs', r'[B-N]([7-9]|[12]\d|3[0-6])', r'^[C-N]2$', '기기 자료를 시트 이름 칸(2행) + 고정 줄 대신 이름·머리글로 찾음'),
      (r'이황화메틸', r'[FH](4[5-9]|50)', r'^[NO]\d+$', '검량선 표가 붙이는 칸을 직접 읽던 것을 이름으로 찾은 S·T열로'),
      # v2.3.3 독립 점검
      (r'먼지', r'[ABDE]14', r'^[ABDE]11:[ABDE]13$', '여지 무게 평균: 숫자 모양 글자도 숫자로 (범위 대신 세 칸을 하나씩)'),
      (r'암모니아', r'[DE]16', r'^[OP]4$', 'H2O2 시트 표준산소·실측산소 = H2O2 줄(계산과정 O10·P10)'),
      (r'PAHs', r'B87', r'^B78:B81$', 'RE_STD 평균 범위를 C87:F87과 같게 79:80 (원본 복사 오류)'),
      # v2.3.4 새 황화수소 양식: 식 7의 10(= 200 mL / 20 mL)을 입력 칸 F3 대신 숫자로 (원문 고정 부피, F3을 지워도 불검출이 되지 않게)
      (r'황화수소', r'(O6|P3)', r'^F3$', '식 7의 10을 숫자로 (원문 고정 부피, 사용자 결정)')]
# v2.3.3: 기기 자료를 고정 칸 대신 시료 이름·열 머리글로 찾는 기록부 (rawfind.py) — 그 시트를 가리키던 칸이 빠진 것은 의도한 변경
RAWFIND = {'중금속': {'Raw data', '검정곡선'}, '비소화합물': {'rawdata(As)'}, '총탄화수소': {'Raw data'},
           '염화수소': {'rawdata'}, '플루오린화합물': {'rawdata'}, '브로민화합물': {'rawdata'}}
RAWZONE = {'CS2': 'K1:S39', '이황화메틸': 'K1:Q39', 'VOCs': 'K1:S35'}      # GC/MS 기기 표 붙이는 칸 (rawfind/gcms.py)
tot = collections.Counter(); bad = []
for k in sorted(orig):
    if k not in gold: bad.append(f'{k}: 최종 파일 없음'); continue
    wo, wg = openpyxl.load_workbook(orig[k]), openpyxl.load_workbook(gold[k])
    so, sg = wo.sheetnames, [s for s in wg.sheetnames if s != '기준']
    if len(so) != len(sg): bad.append(f'{k}: 시트 수 {len(so)} → {len(sg)}'); continue
    rn = {a: b for a, b in zip(so, sg) if a != b}
    old_names = set(so)
    for a, b in zip(so, sg):
        for row in wo[a].iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith('=')): continue
                if v.strip() == '=': continue      # "=" 한 글자: 칸으로 만든 분수의 등호 글자 (수식 아님, 계산식 그림으로 바뀜)
                tot['원본 수식'] += 1
                w = wg[b][c.coordinate].value
                if not (isinstance(w, str) and w.startswith('=')):
                    bad.append(f'{k} {b}!{c.coordinate}: 수식이 값·빈칸이 됨 ({v[:50]} → {w!r})'); continue
                if w == v: tot['그대로'] += 1; continue
                tot['바뀜'] += 1
                full = lambda sh_, r_: (rn.get(sh_, sh_) if sh_ else b, r_)
                A = {full(*x) for x in refs(v) if not x[0] or x[0] in old_names or x[0] in rn}
                B = {(x[0] or b, x[1]) for x in refs(w)}
                for sh_, r_ in A - B:
                    if sh_ in RAWFIND.get(k, ()) and (sh_, 'A1:AZ3000') in B:      # 새 수식이 그 기기 자료 시트 전체(A1:AZ3000)를 찾아 읽음
                        tot['기기 자료를 이름·머리글로 찾게 바꾼 칸'] += 1
                        continue
                    z_ = RAWZONE.get(k)
                    if z_ and (sh_, z_) in B and re.fullmatch(r'[K-S]\d+(:[K-S]\d+)?', r_):           # GC/MS: 기록부 시트 안 붙이는 칸 전체를 찾아 읽음
                        tot['기기 자료를 이름·머리글로 찾게 바꾼 칸'] += 1      # v2.3.3 rawfind.py: 고정 칸 → INDEX(기기 자료 전체, 찾은 줄, 찾은 열)
                        continue
                    if any(re.fullmatch(kk, k) and re.fullmatch(cc, c.coordinate) and re.fullmatch(gg, r_) for kk, cc, gg, _ in OK):
                        tot['의도한 변경으로 빠진 칸'] += 1
                    else:
                        bad.append(f'{k} {b}!{c.coordinate}: 가리키던 {sh_}!{r_}가 빠짐 ({v[:60]} → {w[:60]})')
    for ws in wg.worksheets:
        for row in ws.iter_rows():
            for c in row:
                w = c.value
                if isinstance(w, str) and w.startswith('=') and 'INDIRECT' not in w:
                    for sh_, _ in refs(w):
                        if sh_ and sh_ not in wg.sheetnames: bad.append(f'{k} {ws.title}!{c.coordinate}: 없는 시트 {sh_}')
print(f"(가) 원본 수식 {tot['원본 수식']}칸: 그대로 {tot['그대로']}, 바뀜 {tot['바뀜']} (의도한 변경으로 빠진 칸 {tot['의도한 변경으로 빠진 칸']}), 문제 {len(bad)}")
for x in bad[:40]: print('   ✖', x)
# (나) 약속 문자
CASES = [('암모니아', '계산과정', 'O4', '시험기록부(BA)', 'D17'), ('황화수소', '계산과정', 'M3', '시험기록부', 'D17'), ('수은화합물', '계산과정', 'Q15', '시험기록부', 'D21')]
exp = []
for i, (k, sh, cell, fs, res) in enumerate(CASES):
    for j, val in enumerate(('', '-', 'X')):
        d = os.path.join(W, f's{i}{j}'); os.makedirs(d)
        b = Book(gold[k]); b.setv(sh, cell, val if val else None); b.finish(os.path.join(d, os.path.basename(gold[k])))
        exp.append((k, val, d, fs, res))
import lo_pool
lo_pool.run(sorted({e[2] for e in exp}))
got = {}
for k, val, d, fs, res in exp:
    p = glob.glob(os.path.join(d, 'lo', '*.xlsx'))
    got[(k, val)] = str(openpyxl.load_workbook(p[0], data_only=True)[fs][res].value) if p else '파일 없음'
nb = 0
for k, *_ in CASES:
    base = got[(k, '')]
    for val in ('-', 'X'):
        ok = got[(k, val)] == base and base not in ('', 'None') and not base.startswith('#')
        nb += not ok
        print(f"   {'✔' if ok else '✖'} {k} 표준산소 칸 \"{val}\": 결과 {got[(k, val)]!r} (빈칸일 때 {base!r})")
print(f'원본 ↔ 최종 대조: 수식 {tot["원본 수식"]}칸 문제 {len(bad)}, 약속 문자 {len(CASES) * 2}건 중 틀림 {nb}')
