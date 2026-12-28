// 허가배출기준은 허가증에 적힌 자리 그대로 (1.0 → 1.0, 5 → 5): 받은 시험기록부를 LibreOffice 로 계산해 첫 장 입력 표와 물질 장 둘 다 확인 · 수은 조작조건에 기기 출력지 그림이 없음
//   node verify_js/limit_text.cjs <LABVAULT.html>
const H = require('./_flow.cjs'), fs = require('fs'), os = require('os'), path = require('path'), { execFileSync } = require('child_process');
const PY = `
import sys, glob, json, zipfile, openpyxl, re
o = {}
for f in glob.glob(sys.argv[1] + '/o/*.xls*'):
    w = openpyxl.load_workbook(f, data_only=True); r = []
    for s in w:
        for row in s.iter_rows(min_row=1, max_row=40):
            for c in row:
                if c.value is not None and '허가배출기준' in str(c.value).replace(' ', '') and c.row > 10:
                    b = s.cell(c.row, c.column + 2); v = [s.cell(c.row, k) for k in range(c.column + 1, c.column + 4)]; v = [x for x in v if x.value is not None][:1]
                    r += [[s.title, x.coordinate, x.value, x.number_format] for x in v]
    o[f.rsplit('/', 1)[1]] = r
print(json.dumps(o, ensure_ascii=False))`;
(async () => { const T = await H.start(), R = H.report('limit_text'), d = fs.mkdtempSync(path.join(os.tmpdir(), 'lim-')); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), it = (name, unit, l, masterId) => ({ name, unit, limits: [l], masterId });
  await T.make(p, f, { stacks: ['#1'], P: { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [it('구리', 'mg/Sm³', '1.0', 'cu'), it('아연', 'mg/Sm³', '5', 'zn'), it('니켈', 'mg/Sm³', '0.10(12)', 'ni'), it('벤젠', 'ppm', '1.0', 'benzene'), it('스타이렌', 'ppm', '20', 'styrene'), it('황화수소', 'ppm', '5', 'h2s'), it('염화수소', 'ppm', '3.0', 'hcl'), it('수은', 'mg/Sm³', '0.10', 'hg')] }, { code: '#2', items: [it('암모니아', 'ppm', '20', 'nh3')] }] } });
  await f.evaluate(() => { info.manager = '홍길동'; _saveInfo(); }); await f.evaluate(() => { for (const x of rdFilesSafe()) wbOf(x).pick.qa = '김 하나(인)'; saveEntry(); });
  const list = await f.evaluate(async () => { const o = {}; for (const x of rdFilesSafe()) { const u = await buildFile(x); let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); o[x] = btoa(s); } return o; });
  for (const [n, b] of Object.entries(list)) fs.writeFileSync(path.join(d, n.replace('.xlsm', '.xlsx')), Buffer.from(b, 'base64'));
  execFileSync('soffice', ['--headless', '-env:UserInstallation=file://' + d + '/lo', '--convert-to', 'xlsx', '--outdir', d + '/o', ...Object.keys(list).map(n => path.join(d, n.replace('.xlsm', '.xlsx')))], { stdio: 'ignore', timeout: 120000 });
  const o = JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', PY, d]).toString()), of = (re, sh) => (Object.entries(o).find(([n]) => re.test(n)) || [0, []])[1].filter(x => !sh || sh.test(x[0])).map(x => x[2] + (typeof x[2] === 'number' ? ' (숫자 ' + x[3] + ')' : ''));
  R.chk(of(/중금속/, /구리/)[0] === '1.0' && of(/중금속/, /니켈/)[0] === '0.10(12)' && /^5( \(숫자 (General|0)\))?$/.test(of(/중금속/, /아연/)[0]), '① 중금속: 물질 장에 1.0 · 5 · 0.10(12) 그대로', o[Object.keys(o).find(n => /중금속/.test(n))]);
  R.chk(of(/VOC/, /Benzene/)[0] === '1.0' && /^20/.test(of(/VOC/, /Styrene/)[0]), '② VOCs: 물질 장에 1.0 · 20 그대로', of(/VOC/));
  R.chk(of(/황화수소/)[0] === '5' && of(/염화수소/)[0] === '3.0' && of(/수은/)[0] === '0.10', '③ 한 물질 기록부: 5 · 3.0 · 0.10 그대로', [of(/황화수소/), of(/염화수소/), of(/수은/)]);
  const inp = await f.evaluate(async list => { const o = {}; for (const [n, b] of Object.entries(list)) if (/중금속|VOC/.test(n)) { const w = await readBook(b64u8(b)); for (const [k, v] of Object.entries(info.permit)) if (k.startsWith(n) || k.includes(n)) { const r = DATA.find(d => key(d) === k), pi = permitInfo(r); o[r.item] = [v, permitCellVal(pi, v)]; } } return o; }, list);
  R.chk(Object.values(inp).length >= 5 && Object.values(inp).every(([v, c]) => String(c[0]) === String(v)), '④ 첫 장 입력 표에도 적힌 그대로', inp);
  const hg = await f.evaluate(async b => { const z = await JSZip.loadAsync(b, { base64: true }); return { crop: (await z.file('xl/drawings/drawing1.xml').async('string')).includes('srcRect '), d10: ((await z.file('xl/worksheets/sheet1.xml').async('string')).match(/<c r="D10".*?<\/c>/s) || [''])[0], img: !!z.file('xl/media/image1.png') }; }, list[Object.keys(list).find(n => /수은/.test(n))]);
  R.chk(!hg.crop && !hg.img && /SnCl₂ : 0.5 mL/.test(hg.d10), '⑤ 수은 조작조건: 글자로 적힘 · 출력지 그림 없음', hg);
  const sg = JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', `import sys, glob, json, openpyxl
print(json.dumps({f.rsplit('/', 1)[1] + '|' + s.title: [c.value for r in s.iter_rows(max_row=3) for c in r if isinstance(c.value, str) and ('인)' in c.value or '오설록' in c.value.replace(' ', ''))] for f in glob.glob(sys.argv[1] + '/o/*.xls*') for s in openpyxl.load_workbook(f, data_only=True)}, ensure_ascii=False))`, d]).toString()), sl = Object.entries(sg).filter(([, v]) => v.length);
  R.chk(sl.length === 5 && sl.every(([, v]) => v.join() === '김 하 나 (인),홍 길 동 (인)'), '⑥ 받은 시험기록부의 서명란: 붙여 쓴 이름도 「홍 길 동 (인)」 (모든 장)', sl);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); fs.rmSync(d, { recursive: true, force: true }); })();
