# 시험검사기간의 마지막 날(WORKDAY 식)을 모든 기록부에서 같게: 13시 전 인수면 인수일도 하루로 세고(쉬는 날이면 안 셈), 13시부터는 다음 날부터, 주말과 공휴일 빼고.
# 환경분야 시험·검사 업무처리규정 별표 2 비고: 접수일(13시 이후 접수에 한함)·공휴일·휴무토요일은 포함하지 않음.
# 공휴일은 성적서 발급기한이 쓰는 목록(성적서발급시스템.html DEFAULT_HOLIDAY_LIST) 그대로 → 설정에서 고친 목록은 program_template.html 의 dueDays 가 바꿔 넣음
import datetime, io, os, re, zipfile
SRC = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'suite', 'apps', '성적서발급시스템.html'), encoding='utf8').read()
DAYS = re.findall(r"\['(\d{4}-\d\d-\d\d)', '", re.search(r'const DEFAULT_HOLIDAY_LIST = \[(.*?)\n  \];', SRC, re.S).group(1)); assert len(DAYS) > 60
HOL = '{' + ','.join(str((datetime.date.fromisoformat(d) - datetime.date(1899, 12, 30)).days) for d in DAYS) + '}'
PAT = re.compile(r'(<f\b[^>]*>)(?:IF\(D6="","",)?WORKDAY\((\w+),IF\((\w+)&lt;13,\((\w+)-1\),(\w+)\),[^<]*</f>')


def fix(f, data, log):
    zi = zipfile.ZipFile(io.BytesIO(data)); parts = {i.filename: zi.read(i.filename) for i in zi.infolist()}; n = 0; left = 0
    for p in parts:
        if not re.match(r'xl/worksheets/sheet\d+\.xml$', p): continue
        x = parts[p].decode('utf8').replace('IF(D6=&quot;&quot;,&quot;&quot;,WORKDAY', 'IF(D6="","",WORKDAY')
        x, k = PAT.subn(lambda m: f'{m.group(1)}IF(D6="","",WORKDAY(D6-IF({m.group(3)}&lt;13,1,0),{m.group(5)},{HOL}))</f>', x); n += k
        left += len(re.findall(r'WORKDAY\(', x)) - k; parts[p] = x.encode('utf8')
    assert not left, f'{f}: 바꾸지 못한 WORKDAY {left}개'
    log.append(f'{f}: 시험검사기간 식 {n}개')
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist(): zo.writestr(i, parts[i.filename], zipfile.ZIP_DEFLATED)
    return out.getvalue()
