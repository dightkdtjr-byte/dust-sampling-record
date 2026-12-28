// 여러 날 유량·산소: 회차·날짜마다 반올림한 값이 아니라 원래 값 전체로 평균하고 마지막에 한 번만 반올림 (화면 = 엑셀 = LibreOffice 계산)
const { chromium } = require('playwright'), path = require('path'), fs = require('fs'), os = require('os'), { pathToFileURL } = require('url'), { execFileSync } = require('child_process');
const r1 = v => Math.round(+(v * 10).toFixed(7)) / 10, r2 = v => Math.round(v * 100) / 100, mean = a => a.reduce((x, y) => x + y, 0) / a.length;
// 반올림을 먼저 하면 답이 달라지는 숫자를 찾음
let s = 7; const rnd = (a, b) => { s = (s * 16807) % 2147483647; return a + (b - a) * s / 2147483647; }; let D = null;
for (let k = 0; k < 400000 && !D; k++) { const o = [[0, 0, 0].map(() => r2(rnd(9, 10))), [0, 0, 0].map(() => r2(rnd(11, 12)))], h = [[0, 0].map(() => +rnd(20000, 26000).toFixed(6)), [0].map(() => +rnd(20000, 26000).toFixed(6))];
  const O = o.map(mean), after = h.flatMap((l, i) => l.map(x => x / 60 * (21 - O[i]) / 9)), raw = { before: r1(mean(h.flat()) / 60), o2: r1(mean(o.flat())), after: r1(mean(after)) };
  const early = { before: r1(mean(h.flat().map(x => r1(x / 60)))), o2: r1(mean(O.map(r1))), after: r1(mean(after.map(r1))) }, early2 = r1(mean(O.map(r2))); if (early.before !== raw.before && early.o2 !== raw.o2 && early.after !== raw.after && early2 !== raw.o2) D = { o, h, raw, early }; }
(async () => { const b = await chromium.launch(), p = await b.newPage(), errs = []; p.on('pageerror', e => errs.push(String(e))); let pass = 0, fail = 0; const ok = (c, l, x) => { c ? pass++ : fail++; console.log(`  ${c ? '✓' : '✕'} ${l}${x !== undefined ? ' · ' + JSON.stringify(x) : ''}`); };
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#reports'); await p.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent) && window.SGS && window.ExcelJS; }, null, { timeout: 60000 });
  const out = await p.evaluate(async D => { const T = window.__sgsTest, permit = { site: '견본산업(주)', permitNo: 'T-1', fileName: 'x.pdf', periods: [], stacks: [{ code: '#A-1', items: [{ name: '먼지', unit: 'mg/Sm³', masterId: 'dust', limits: ['30(12)'] }] }] }, days = ['2026-11-20', '2026-11-21'];
    await T.inboxAutoOne(T.inboxParse2(JSON.stringify({ v: 2, from: 'labform', batches: [{ id: 'b', round: 'r', client: '견본기관', site: '견본산업(주)', stack: '#A-1', sampleDate: days[0], permit, items: [{ masterId: 'dust', item: '먼지', unit: 'mg/Sm³', value: '5.1', text: '5.1' }], skips: [], o2days: days.map((d, i) => ({ date: d, o2s: D.o[i] })), flows: D.h.flatMap((l, i) => l.map(hr => ({ kind: '먼지', hr, day: days[i] }))) }] }))[0]);
    const r = Object.values(T.reports())[0], f = r.pages[0].flow, x = await window.__lvXlsx(r.id), u = new Uint8Array(await x.blob.arrayBuffer()); let t = ''; for (let i = 0; i < u.length; i += 8192) t += String.fromCharCode(...u.subarray(i, i + 8192));
    return { f: [f.before, f.after, f.o2], hr: f.days.map(d => d.runs.filter(q => q.hr).map(q => q.hr)), x: btoa(t) }; }, D);
  ok(!!D, '시험 숫자: 먼저 반올림하면 답이 다름', { 원래값: D.raw, 먼저반올림: D.early });
  ok(JSON.stringify(out.hr) === JSON.stringify(D.h.map(l => l.map(String))), '유량이 반올림되지 않고 그대로 들어옴', out.hr);
  ok(out.f.map(Number).join() === [D.raw.before, D.raw.after, D.raw.o2].join(), '화면 값 = 원래 값으로 낸 평균', out.f);
  const d = fs.mkdtempSync(path.join(os.tmpdir(), 'lvfr-')), fx = path.join(d, 'r.xlsx'); fs.writeFileSync(fx, Buffer.from(out.x, 'base64')); fs.mkdirSync(path.join(d, 'o')); execFileSync('soffice', ['--headless', `-env:UserInstallation=file://${d}/p`, '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', path.join(d, 'o'), fx], { stdio: 'ignore', timeout: 90000 });
  const v = JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', `import sys,json,openpyxl
o=[]
for f in sys.argv[1:]:
    w=openpyxl.load_workbook(f,data_only=True); s=w['유량']; r=[x for x in range(1,s.max_row+1) if '날짜 합친 평균' in str(s.cell(x,1).value)][0]; o.append([s.cell(r,4).value,s.cell(r,6).value,s.cell(r,9).value]+[w.worksheets[0].cell(q.row,q.column).value for q in []])
print(json.dumps(o))`, fx, path.join(d, 'o', 'r.xlsx')]).toString()); const want = [D.raw.before, D.raw.after, D.raw.o2].join();
  ok(v[0].map(Number).map(r1).join() === want, '엑셀에 적어 둔 값', v[0]); ok(v[1].map(Number).map(r1).join() === want, '엑셀 수식을 다시 계산한 값 (LibreOffice)', v[1]);
  ok(!errs.length, '화면 오류 없음', errs); console.log(`flow_raw: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0); })();
