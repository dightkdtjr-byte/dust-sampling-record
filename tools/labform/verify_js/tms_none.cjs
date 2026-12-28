// TMS가 없는 허가증에 TMS가 붙지 않는지: PDF 허가증을 만들어 실제로 읽음 (값·이름은 합성)
//   node verify_js/tms_none.cjs <성적서발급시스템.html>
const { chromium } = require('playwright'), path = require('path'), { pathToFileURL } = require('url');
const SUB = [['먼지', '㎎/S㎥', '30(12)'], ['황산화물', 'ppm', '50(12)'], ['질소산화물', 'ppm', '80(12)'], ['염화수소', 'ppm', '15(12)'], ['일산화탄소', 'ppm', '200(12)'], ['황화수소', 'ppm', '5']], N = SUB.map(x => x[0]);
const F5 = N.slice(0, 5);
// [이름, 배출구 칸, 배출구 머리글, 물질별 측정주기, 물질별 비고, TMS로 나와야 하는 물질]
const C = [
  ['TMS라는 글자가 전혀 없음', '#A1', '배출구', () => '1회/분기', () => '', []],
  ['주기가 「연속측정」·「자동측정」이지만 TMS라는 글자는 없음', '#A1', '배출구', n => F5.includes(n) ? '연속측정' : '1회/분기', () => '자동측정', []],
  ['배출구 칸 「TMS 번호 :」 (번호 없음)', '#A1 TMS 번호 :', '배출구', () => '1회/분기', () => '', []],
  ['배출구 칸 「TMS 번호 : -」', '#A1 TMS 번호 : -', '배출구', () => '1회/분기', () => '', []],
  ['머리글 「배출구(TMS)」, 칸 「#A1 (1)」', '#A1 (1)', '배출구 (TMS)', () => '1회/분기', () => '', []],
  ['비고 「TMS 미부착」', '#A1', '배출구', () => '1회/분기', () => 'TMS 미부착', []],
  ['비고 「TMS 해당없음」', '#A1', '배출구', () => '1회/분기', () => 'TMS 해당없음', []],
  ['비고 「TMS 부착 시 면제」', '#A1', '배출구', () => '1회/분기', () => 'TMS 부착 시 면제', []],
  ['주기 「1회/분기 (굴뚝자동측정기기 설치 시 제외)」', '#A1', '배출구', () => '1회/분기 (굴뚝자동측정기기 설치 시 제외)', () => '', []],
  ['먼지·질소산화물 줄에만 「TMS」', '#A1', '배출구', n => /먼지|질소/.test(n) ? 'TMS' : '1회/분기', () => '', ['먼지', '질소산화물']],
  ['황산화물 줄에 「TMS 부착(자가측정 면제)」', '#A1', '배출구', () => '1회/분기', n => n === '황산화물' ? 'TMS 부착(자가측정 면제)' : '', ['황산화물']],
  ['배출구 칸 「(TMS : NOx)」', '#A1 (TMS : NOx)', '배출구', () => '1회/분기', () => '', ['질소산화물']] ];
const T = (h, rows) => `<table><tr>${h.map(x => `<th>${x}</th>`).join('')}</tr>${rows.map(r => `<tr>${r.map(x => x === null ? '' : typeof x === 'object' ? `<td rowspan="${x.n}">${x.t}</td>` : `<td>${x}</td>`).join('')}</tr>`).join('')}</table>`;
const html = ([, st, sh, fr, no]) => `<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 40px}th,td{border:1px solid #000;padding:6px;text-align:center}</style><p>업소명 : 견본산업(주)</p><h3>허가배출기준</h3>${T([sh, '오염물질', '단위', '허가배출기준', '비고'], SUB.map((x, i) => [i ? null : { t: st, n: SUB.length }, x[0], x[1], x[2], '']))}<div style="break-before:page"></div><h3>자가측정</h3>${T(['배출구', '오염물질', '측정주기', '비고'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], fr(x[0]), no(x[0])]))}`;
(async () => { const b = await chromium.launch(), q = await b.newPage(), p = await b.newPage(), errs = []; p.on('pageerror', e => errs.push(String(e))); let pass = 0, fail = 0; const ok = (c, l, x) => { c ? pass++ : fail++; console.log(`  ${c ? '✓' : '✕'} ${l}${x === undefined ? '' : ' · ' + JSON.stringify(x)}`); };
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#reports'); await p.waitForFunction(() => window.SGS && window.__sgsTest && window.pdfjsLib, null, { timeout: 60000 });
  for (const c of C) { await q.setContent(html(c)); const pdf = (await q.pdf({ format: 'A4' })).toString('base64');
    const r = await p.evaluate(async s => { const u = Uint8Array.from(atob(s), x => x.charCodeAt(0)), m = await SGS.parsePermitPdf(window.pdfjsLib, u, window.__sgsTest.master(), () => {}); return { n: m.stacks.map(s => s.items.length), tms: m.stacks.flatMap(s => s.items.filter(i => i.tms).map(i => i.name)), self: m.selfPagesRead, v: m.tmsv }; }, pdf).catch(e => ({ err: String(e).slice(0, 200) }));
    ok(r.n && r.n.join() === '6' && r.self.length === 1 && r.v === 2 && r.tms.sort().join() === c[5].slice().sort().join(), c[0], r.err ? r : r.tms.length || c[5].length ? r.tms : r.n.join() === '6' && r.self.length ? 'TMS 없음' : r); }
  ok(!errs.length, '화면 오류 없음', errs); console.log(`tms_none: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0); })();
