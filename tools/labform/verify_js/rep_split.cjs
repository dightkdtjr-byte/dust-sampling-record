// 일부 먼저 발급 시험: 성적서를 항목으로 나누면 발급번호가 -1, -2 가 되고, 서버에 둘 다 올라가며, 시험기록부 결과는 각자 자기 항목에만 들어감
//   node verify_js/rep_split.cjs <LABVAULT.html>      서버 대신 브라우저 안 폴더(OPFS), 값은 모두 합성 (견본산업(주))
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
const [html, shot] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_split.cjs <LABVAULT.html>'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 500) : ''); } };
const DUST = '시험기록부_먼지.xlsx';
const P = { site: '견본산업(주)', permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }, { name: '염화수소', unit: 'ppm', masterId: 'hcl', limits: ['3'] }] }] };
const DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8',
  '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500',
  '계산과정!A12': '0.4620', '계산과정!B12': '0.4735', '계산과정!D12': '0.4577', '계산과정!E12': '0.4578',
  '계산과정!A13': '0.4553', '계산과정!B13': '0.4671', '계산과정!D13': '0.4530', '계산과정!E13': '0.4532' };
(async () => {
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { window.__LABFORM_TEST = true; window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault');
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.click('#vault [data-vault]'); await p.waitForFunction(() => document.querySelector('.srvline[data-vault]').innerText === '연결됨');
  await p.evaluate(() => { location.hash = '#work'; });
  const A = await (await p.waitForSelector('iframe[title="시험기록부"]', { state: 'attached', timeout: 120000 })).contentFrame();
  await A.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 });
  await A.evaluate(P => { location.hash = ''; window.__labTest.setPermit(P); }, P); await A.waitForTimeout(500);
  if (!(await A.evaluate(() => RD && RD.stacks.includes('#1')))) await A.click('[data-rd-stack="#1"]');
  await A.waitForTimeout(800);
  await A.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' })));
  await A.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, DUST); await A.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const cells = Object.keys(DUSTV); for (const c of cells) await A.fill(`[data-ec="${c}"]`, DUSTV[c]);
  await A.press(`[data-ec="${cells[cells.length - 1]}"]`, 'Tab');
  await p.waitForTimeout(3000); for (let i = 0; i < 20 && !(await p.evaluate(() => document.body.classList.contains('rep'))); i++) { await p.evaluate(() => repAuto(true)).catch(() => {}); await p.waitForTimeout(2000); }
  const W = () => p.evaluate(() => { const st = frames.report.contentWindow.__inboxState(); return Object.values(st.reports).map(x => ({ id: x.id, no: x.issueNo, part: x.splitPart || 0, base: x.splitBase || '', items: (x.items || []).map(i => [i.name, String(i.result || '')]) })); });
  let reps = []; for (let i = 0; i < 30; i++) { reps = await W(); if (reps.length === 1 && reps[0].items.length === 2 && reps[0].items.some(x => x[0] === '먼지' && x[1])) break; await p.waitForTimeout(1000); }
  ok(reps.length === 1 && reps[0].items.length === 2, '성적서 하나에 두 항목 (먼지 값 들어감)', reps);
  await p.evaluate(() => { const w = frames.report.contentWindow, id = Object.keys(w.__sgsTest.reports())[0]; w.__sgsTest.settings().issuePrefix = '견본-2026-'; });
  let fno = ''; for (let i = 0; i < 60 && !fno; i++) { await p.waitForTimeout(700); fno = await p.evaluate(() => { const w = frames.report.contentWindow, x = Object.values(w.__sgsTest.reports())[0]; return x && !x.folderNo ? w.__sgsTest.suggestIssueNo(x.id) : ''; }); }
  ok(/-01$/.test(fno), '번호 없는 측정(「채취 …」 폴더)의 성적서 번호 제안은 첫 번호 (…-01)', fno);
  await p.click('#repEd').catch(() => {}); const B = await (await p.waitForSelector('iframe[title="성적서"]', { state: 'attached' })).contentFrame();
  await B.waitForSelector('#btnSplit', { timeout: 30000 }); await B.fill('#f-issueNo', '견본-2026-0007'); await B.dispatchEvent('#f-issueNo', 'input');
  await B.click('#btnSplit'); await B.waitForSelector('#splitDlg[open]');
  if (shot) await p.screenshot({ path: shot });
  const pre = await B.$$eval('#splitDlg input', x => x.map(e => [e.parentElement.innerText.trim(), e.checked]));
  ok(pre.length === 2 && pre.some(x => /먼지/.test(x[0]) && x[1]) && pre.some(x => /염화수소/.test(x[0]) && !x[1]), '일부 먼저 발급 창: 값이 있는 항목이 먼저 나갈 쪽으로 골라져 있음', pre);
  await B.click('#splitOk'); await p.waitForTimeout(1500); reps = await W();
  const a = reps.find(x => x.part === 1), c = reps.find(x => x.part === 2);
  ok(reps.length === 2 && a && c && a.no === '견본-2026-0007-1' && c.no === '견본-2026-0007-2' && a.items.length === 1 && a.items[0][0] === '먼지' && c.items.length === 1 && c.items[0][0] === '염화수소', '나누면 발급번호 -1(먼지) · -2(염화수소)', reps);
  const nx = await B.evaluate(() => window.__sgsTest.suggestIssueNo('x')); ok(nx === '견본-2026-0008', '다음 성적서 번호 제안은 원래 번호 다음 (…-0008)', nx);
  const files = async () => p.evaluate(async () => { const out = []; const walk = async (d, path) => { for await (const [n, h] of d.entries()) { if (h.kind === 'directory') await walk(h, [...path, n]); else if (/^성적서_.*\.json$/.test(n)) out.push(n); } }; await walk(await navigator.storage.getDirectory(), []); return out.sort(); });
  let fl = []; for (let i = 0; i < 40; i++) { fl = await files(); if (fl.join() === '성적서_#1-1.json,성적서_#1-2.json') break; await p.waitForTimeout(500); }
  ok(fl.join() === '성적서_#1-1.json,성적서_#1-2.json', '서버에 나눈 두 성적서가 올라가고 예전 파일은 없어짐', fl);
  // 염화수소 값이 나중에 들어오면 -2 에만 들어감 (-1 은 그대로)
  const r2 = await B.evaluate(async (id) => { const T = window.__sgsTest; const p0 = { id: 'b' + Date.now(), round: Object.values(T.reports()).find(x => x.id === id).labRound, stack: '#1', site: '견본산업(주)', sampleDate: '2026-11-20', items: [{ item: '염화수소', masterId: 'hcl', value: '3.5', text: '3.5', unit: 'ppm' }, { item: '먼지', masterId: 'dust', value: '', text: '' }] }; try { const P1 = T.inboxParse(JSON.stringify(Object.assign({ v: 1, from: 'labform' }, p0))); if (!P1) return { err: 'parse' }; P1.round = p0.round; P1.auto = true; const o = await T.inboxAutoOne(P1); return { o, reps: Object.values(T.reports()).map(x => [x.splitPart, (x.items || []).map(i => [i.name, String(i.result || '')])]) }; } catch (e) { return { err: String(e) }; } }, c.id);
  const p2 = r2.reps && r2.reps.find(x => x[0] === 2), p1 = r2.reps && r2.reps.find(x => x[0] === 1);
  ok(p2 && p2[1].length === 1 && /^3\.5/.test(p2[1][0][1]) && p1 && p1[1].length === 1 && p1[1][0][0] === '먼지', '나중에 온 염화수소 결과는 -2 성적서에만 들어감', r2);
  // 발급하면 성적서 엑셀이 그 측정의 「성적서」 폴더에 들어감
  await B.evaluate(async () => { const T = window.__sgsTest, r = Object.values(T.reports()).find(x => x.splitPart === 1); await T.toggleIssued(r.id); });
  const xl = async () => p.evaluate(async () => { const out = []; const walk = async (d, path) => { for await (const [n, h] of d.entries()) { if (h.kind === 'directory') await walk(h, [...path, n]); else if (/^시험성적서\(.*\)\.xlsx$/.test(n)) out.push([...path, n].join('/') + ':' + (await h.getFile()).size); } }; await walk(await navigator.storage.getDirectory(), []); return out; });
  let xs = []; for (let i = 0; i < 60 && !xs.length; i++) { xs = (await xl()).filter(x => !x.endsWith(":0")); if (!xs.length) await p.waitForTimeout(500); }   // 쓰는 중(0)이면 기다림
  ok(xs.length === 1 && /^2026\/(?:\d+\.|채취 [\d. ]+) ?견본산업\(주\) #1\/성적서\/시험성적서\(견본-2026-0007-1\)\.xlsx:\d{4,}$/.test(xs[0]), '발급한 성적서 엑셀이 측정의 「성적서」 폴더에 자동으로 들어감', xs);
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`rep_split: 시험 통과 ${pass}/${pass + fail}`);
  await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 800)); process.exit(1); });
