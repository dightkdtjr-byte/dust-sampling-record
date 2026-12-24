// 성적서 서버 공유 시험 (v3.0): 성적서에서 수정·저장한 값이 서버 회차\성적서\_프로그램용 에 올라가고, 다른 PC가 저장한 값은 이 PC 화면에 반영됨
//   node verify_js/rep_sync.cjs <LABVAULT.html>      서버 대신 브라우저 안 폴더(OPFS), 값은 모두 합성 (견본산업(주))
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
const [html, shot] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_sync.cjs <LABVAULT.html>'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 500) : ''); } };
const DUST = '시험기록부_먼지.xlsx';
const P = { site: '견본산업(주)', permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }] }] };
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
  await p.click('#vault [data-vault]'); await p.waitForFunction(() => document.querySelector('.srvline[data-vault]').innerText === '서버 연결됨');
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
  const find = () => p.evaluate(async () => { const root = await navigator.storage.getDirectory(); const walk = async (d, path) => { for await (const [n, h] of d.entries()) { if (h.kind === 'directory') { const r = await walk(h, [...path, n]); if (r) return r; } else if (/^성적서_.*\.json$/.test(n)) return { path: [...path, n], j: JSON.parse(await (await h.getFile()).text()) }; } return null; }; return walk(root, []); });
  let sf = null; for (let i = 0; i < 60 && !sf; i++) { sf = await find(); if (!sf) await p.waitForTimeout(500); }
  ok(sf && sf.path[0] === '_프로그램용' && /견본산업\(주\).*회차$/.test(sf.path[2]) && sf.path[3] === '성적서' && sf.path[4] === '_프로그램용' && sf.j.report && sf.j.report.stackCode === '#1' && sf.j.permit, '성적서 값이 서버 _프로그램용 에 올라감 (검토 결과서 포함)', sf && sf.path);
  // 이 PC에서 수정 → 서버
  await p.click('#repEd'); const B = await (await p.$('iframe[title="성적서"]')).contentFrame();
  await B.fill('#f-requestNo', '대기-9999'); await B.click('#btnSave');
  let up = false; for (let i = 0; i < 40 && !up; i++) { await p.waitForTimeout(500); const x = await find(); up = !!x && JSON.stringify(x.j.report).includes('대기-9999'); }
  ok(up, '이 PC에서 수정·저장한 의뢰문서 번호 → 서버에 올라감');
  // 다른 PC가 저장 → 이 PC
  await p.evaluate(async sf => { let d = await navigator.storage.getDirectory(); for (const x of sf.path.slice(0, -1)) d = await d.getDirectoryHandle(x); const fh = await d.getFileHandle(sf.path[sf.path.length - 1]); const j = JSON.parse(await (await fh.getFile()).text());
    j.who = '다른PC'; j.report = JSON.parse(JSON.stringify(j.report).replace(/대기-9999/g, '다른PC-0001')); j.report.updatedAt = '2999-01-01T00:00:00.000Z'; const w = await fh.createWritable(); await w.write(JSON.stringify(j)); await w.close(); }, await find());
  let dn = ''; for (let i = 0; i < 40 && dn !== '다른PC-0001'; i++) { await p.waitForTimeout(500); dn = await B.$eval('#f-requestNo', e => e.value).catch(() => ''); }
  const cnt = await p.evaluate(() => Object.values(frames.report.contentWindow.__inboxState().reports).length);
  ok(dn === '다른PC-0001' && cnt === 1, '다른 PC가 저장한 값 → 이 PC 성적서 화면에 반영 (성적서는 하나 그대로)', { dn, cnt });
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`rep_sync: 시험 통과 ${pass}/${pass + fail}`);
  await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 800)); process.exit(1); });
