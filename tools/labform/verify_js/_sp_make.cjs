// 견본 시료채취기록부(지어낸 값)를 만드는 파이썬 (openpyxl): a = 가람산업(주) #2 · b = 견본산업(주) #7 · c = 가람산업(주) #1 · memo = 상관없는 엑셀
const PY = `
import sys, datetime
from openpyxl import Workbook
def log(fn, site, stack, day, vol, names=('암모니아',)):
    wb = Workbook(); s = wb.active; s.title = '통합시료채취기록부'
    s['A5'], s['B5'] = '사업장명', site; s['A6'], s['B6'], s['E6'], s['F6'] = '배출시설', '보일러', '배출구', stack
    for i, v in enumerate(['일차', '시료채취일', '', '', '', '', '', '기압'], 1): s.cell(8, i, v or None)
    s.cell(9, 1, '1일차'); s.cell(9, 2, day); s.cell(9, 8, 760)
    for i, v in enumerate(['시료번호', '시험항목', '시료채취일', '', '', '', '', '시료채취량(L)', '가스미터온도(℃)', '압력', '기타참고사항'], 1): s.cell(12, i, v or None)
    for k, nm in enumerate(names):
        for i, v in enumerate(['S-%d' % (k + 1), nm, day, None, None, None, None, vol, 21, 5, ''], 1): s.cell(13 + k, i, v)
    wb.save(fn)
d = sys.argv[1]; D = datetime.datetime.strptime(sys.argv[2], '%Y-%m-%d')
log(d + '/a.xlsx', '가람산업(주)', '#2', D, 20.5); log(d + '/b.xlsx', '견본산업(주)', '#7', D, 19); log(d + '/c.xlsx', '가람산업(주)', '#1', D, 18)
log(d + '/d.xlsx', '가람산업(주)', '#1', D, 18, ('황화수소', '암모니아-1(BA)', '암모니아-2(H2O2)'))
# e: 이틀 채취 + 시작·종료 시각 (황화수소 첫날, 암모니아 둘째 날)
import openpyxl
log(d + '/e.xlsx', '가람산업(주)', '#1', D, 18, ('황화수소', '암모니아-1(BA)', '암모니아-2(H2O2)')); wb = openpyxl.load_workbook(d + '/e.xlsx'); s = wb.active; D2 = D + datetime.timedelta(days=1)
s['A10'], s['B10'], s['H10'] = '2일차', D2, 758; s['D12'], s['E12'] = '시작', '종료'
for r, dd, a, b in ((13, D, datetime.time(10, 20), datetime.time(10, 40)), (14, D2, datetime.time(14, 0), datetime.time(14, 20)), (15, D2, '14:30', '14:50')): s.cell(r, 3, dd); s.cell(r, 4, a); s.cell(r, 5, b)
wb.save(d + '/e.xlsx')
# f: 황화수소를 이틀 채취 (둘째 날 기록부)
log(d + '/f.xlsx', '가람산업(주)', '#1', D2, 19, ('황화수소',)); wb = openpyxl.load_workbook(d + '/f.xlsx'); s = wb.active; s['D12'], s['E12'] = '시작', '종료'; s['D13'], s['E13'] = '09:10', '09:30'; wb.save(d + '/f.xlsx')
wb = Workbook(); wb.active['A1'] = '회의'; wb.save(d + '/memo.xlsx')`;
const fs = require('fs'), os = require('os'), path = require('path'); const { execFileSync } = require('child_process');
exports.make = day => { const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lvat-')); execFileSync('python3', ['-I', '-c', PY, dir, day]); return n => fs.readFileSync(path.join(dir, n)).toString('base64'); };
// 채운 시험기록부 엑셀 (시험기록부 창 f 에서 code 배출구의 re 기록부를 채워 만들고 화면 값은 되돌림)
exports.form = (f, code, re) => f.evaluate(async ([code, re]) => { if (RD.cur !== code) await rdUse(code); const f = FILE_LIST.find(x => new RegExp(re).test(x)), keep = JSON.stringify(entry.wb[f] || null); let i = 0; for (const u of unitsOf(f)) { if (u.fld.g === 'name' || u.fld.pol !== 'sample') continue; entSet(f, u.c, String(Number((1.5 + (i++ % 40) * 0.37).toFixed(2)))); }
  const u8 = await buildFile(f); if (keep === 'null') delete entry.wb[f]; else entry.wb[f] = JSON.parse(keep); saveEntry(); for (const k in CALC) delete CALC[k]; render(); let s = ''; for (let j = 0; j < u8.length; j += 8192) s += String.fromCharCode(...u8.subarray(j, j + 8192)); return btoa(s); }, [code, re]);
// 항목 폴더마다 값 넣기 전 엑셀을 넣어 둠 (「받기」로 받아 그대로 넣은 것처럼): 폴더 안 엑셀이 있어야 하는 검사용
exports.blank = (f, own = true) => f.evaluate(async own => { const h = await LVShare.ready(false), back = RD.cur; let n = 0; for (const c of RD.stacks.slice()) { await rdUse(c); for (const x of rdFilesSafe()) { const d = [...rdFoldPath(c), outDir(x)].filter(Boolean), u8 = await buildFile(x); if (own) fsOwn(d, outName(x), u8); await LVShare.write(h, d, outName(x), u8); n++; } if (own) await shAutoRun(); } if (RD.cur !== back) await rdUse(back); return n; }, own);
