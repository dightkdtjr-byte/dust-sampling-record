// 실제 양식(xlsm 기록지)으로 이틀 측정: 「연소가스」 시트의 가스분석기 1·2·3회가 날짜마다 한 묶음씩 성적서에 들어감
//   node verify_js/sp_o2days.cjs <LABVAULT.html> <기록지 폴더: 20270111_*.xlsm · 20270112_*.xlsm (양식에 지어낸 값을 넣어 다시 계산한 것)> [스크린샷 앞머리]
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http'); const path = require('path');
(async () => {
  const html = process.argv[2], dir = process.argv[3], shot = process.argv[4];
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault');
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.reload(); await p.waitForSelector('#vault'); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1500);
  await p.evaluate(() => { location.hash = '#work'; }); let f = null; for (let i = 0; i < 120 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); }
  const P = { id: 'x', site: '견본산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#A-1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '암모니아', unit: 'ppm', limits: ['20'], masterId: 'nh3' }] }, { code: '#B-2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }] }] };
  await f.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
  await f.click('.pmc-pick[data-rd-stack="#A-1"]'); await p.waitForTimeout(300); await f.click('#rdStepNext'); await p.waitForTimeout(500);
  await f.fill('#ip-repno', 'MAMO-2027-07'); await f.dispatchEvent('#ip-repno', 'input'); await f.dispatchEvent('#ip-repno', 'change'); await p.waitForTimeout(300); await f.click('#rdInfoSave'); await p.waitForTimeout(2500);
  const files = fs.readdirSync(dir).filter(n => /\.xlsm$/.test(n)).sort().map(n => path.join(dir, n));
  const b64 = files.map(x => [path.basename(x), fs.readFileSync(x).toString('base64')]);   // 화면의 「파일 선택」과 같은 길: 그 입력 칸에 파일을 넣고 change
  await f.evaluate(list => { const dt = new DataTransfer(); for (const [n, d] of list) dt.items.add(new File([Uint8Array.from(atob(d), c => c.charCodeAt(0))], n)); const el = document.querySelector('[data-rd-file="#A-1"]'); el.files = dt.files; el.dispatchEvent(new Event('change', { bubbles: true })); }, b64); let st = null;
  for (let i = 0; i < 60; i++) { await p.waitForTimeout(1000); st = await f.evaluate(() => ({ modal: !!document.querySelector('#modal.on, #modal[open], .modal.on'), files: (entry.job.files || []).map(x => [x.kind, x.day || '', (x.o2s || []).join('/')]), sp: typeof spState !== 'undefined' && spState ? { busy: !!spState.busy, n: (spState.parsed || []).length } : null })).catch(e => ({ err: String(e) })); if (st.files && st.files.length >= files.length) break;
    if (i === 4 && shot) await p.screenshot({ path: shot + '_drop.png' }); if (i === 3) await f.click('.modal.open button:has-text("입력")').catch(() => {}); }
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c ? '' : ' · ' + JSON.stringify(d).slice(0, 500)));
  chk(st.files && st.files.length === files.length && st.files.every(x => x[1] && x[2].split('/').length === 3), `기록지 ${files.length}개(이틀)를 넣으면 파일마다 날짜와 가스분석기 3회 값이 읽힘`, st);
  const bt = await f.evaluate(() => { const b = window.__lvBatch(); return b ? { o2days: b.o2days, flows: b.flows } : null; });
  chk(bt && bt.o2days.length === 2 && bt.o2days[0].date === '2027-01-11' && bt.o2days[0].o2s.join() === '9.8,9.9,10' && bt.o2days[1].date === '2027-01-12' && bt.o2days[1].o2s.join() === '11,11.1,11.2', '성적서로 보내는 묶음: 날짜별 실측산소 두 묶음', bt);
  await f.evaluate(() => rdSetStep('rep')); let rp = null;
  for (let i = 0; i < 60; i++) { await p.waitForTimeout(500); rp = await p.evaluate(() => { try { const w = document.querySelector('.frame[data-app="report"]').contentWindow, r = Object.values(w.__sgsTest.reports())[0]; return r ? { rept: document.body.classList.contains('rept'), days: r.pages[0].flow ? r.pages[0].flow.days.map(d => [d.date || '', (d.o2s || []).join('/'), (d.runs || []).filter(x => x.hr).map(x => x.kind + ':' + x.hr).join(' ')]) : null, sd: r.pages[0].sampleDate } : null; } catch (e) { return { err: String(e) }; } }); if (rp && rp.rept && rp.days && rp.days.length === 2) break; }
  chk(rp && rp.days && rp.days.length === 2 && rp.days[0][1] === '9.8/9.9/10' && rp.days[1][1] === '11/11.1/11.2' && rp.days[1][0] === '2027-01-12', '성적서: 실측산소 1·2·3회가 날짜마다 한 묶음 (이틀 → 두 묶음)', rp);
  if (shot) { await p.evaluate(() => { const d = document.querySelector('.frame[data-app="report"]').contentDocument, e = d.querySelector('[data-fk="stdO2"]'); if (e) e.scrollIntoView({ block: 'end' }); }); await p.waitForTimeout(1200); await p.screenshot({ path: shot + '_rep.png' }); }
  const withFlow = bt && bt.flows.length > 0;   // 값이 다 찬 기록지(유량까지 계산됨)일 때만
  if (withFlow) { const n1 = bt.flows.filter(x => x.day === '2027-01-11').length, n2 = bt.flows.filter(x => x.day === '2027-01-12').length;
    chk(n1 > 0 && n2 > 0 && n1 + n2 === bt.flows.length, '보내는 묶음: 유량에 날짜가 붙음 (이틀)', bt.flows);
    chk(rp && rp.days && rp.days.length === 2 && rp.days[0][2].split(' ').length === Math.min(5, n1) && rp.days[1][2].split(' ').length === Math.min(5, n2) && /먼지:/.test(rp.days[0][2]) && /먼지:/.test(rp.days[1][2]), '성적서: 유량이 날짜별로 나뉘어 들어감 (1일차·2일차)', rp); }
  console.log('  성적서 날짜별:', JSON.stringify(rp && rp.days), rp && rp.sd);
  chk(!errs.length, '화면 오류 없음', errs);
  for (const l of ok) console.log('  ✓ ' + l); for (const l of bad) console.log('  ✕ ' + l); console.log('sp_o2days: 시험 통과 ' + ok.length + '/' + (ok.length + bad.length));
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})();
