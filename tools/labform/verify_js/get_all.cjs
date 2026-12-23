const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const html = process.argv[2], out = process.argv[3], W = +(process.argv[4] || 1440), Hh = +(process.argv[5] || 900);
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: W, height: Hh } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  await p.goto(url); await p.waitForSelector('#vault');
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.reload(); await p.waitForSelector('#vault'); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1500);
  const go = async h => { await p.evaluate(h => { location.hash = h; }, h); await p.waitForTimeout(1200); };
  await go('#work'); let f = null; for (let i = 0; i < 120 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); }
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }, { name: '암모니아', unit: 'ppm', limits: ['20'], masterId: 'nh3' }] }, { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
  await f.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
  await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(300); if (await f.locator('#rdStepNext').count()) { await f.click('#rdStepNext'); await p.waitForTimeout(250); await f.click('#rdInfoSave'); }
  let mk = null; for (let i = 0; i < 40; i++) { mk = await f.evaluate(async () => { try { const h = await LVShare.ready(false), pp = await LVShare.phys(h, rdFoldPath('#1')); if (!pp) return null; return (await LVShare.list(LVShare.raw(h), pp.slice(0, 2))).filter(x => x.kind === 'directory').map(x => x.name); } catch (e) { return null; } }); if (mk && ['채취기록부', '시험기록부', '성적서'].every(k => mk.includes(k))) break; await p.waitForTimeout(500); }
  // 값을 하나도 넣지 않은 채로: 서버의 그 측정 폴더에 항목별 시험기록부 엑셀이 생겨야 함 (누구나 받을 수 있게)
  let got = null; for (let i = 0; i < 80; i++) { got = await f.evaluate(async () => { try { const h = await LVShare.ready(false), pp = await LVShare.phys(h, rdFoldPath('#1')); if (!pp) return null; const xs = (await LVShare.list(LVShare.raw(h), pp)).filter(x => /\.xls[xm]$/i.test(x.name)); return { pp, names: xs.map(x => x.name), want: rdFilesSafe().length }; } catch (e) { return { err: String(e) }; } }); if (got && got.names && got.want && got.names.length >= got.want) break; await p.waitForTimeout(1000); }
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c ? '' : ' · ' + JSON.stringify(d).slice(0, 300)));
  chk(mk && ['채취기록부', '시험기록부', '성적서'].every(k => mk.includes(k)), '기본정보 「만들기」 → 서버에 측정 폴더(채취기록부·시험기록부·성적서)가 만들어짐', mk);
  chk(got && got.names && got.want > 0 && got.names.length >= got.want, '값 넣기 전에도 서버 측정 폴더에 항목별 시험기록부 엑셀이 있음', got);
  chk(got && got.pp && /^\d{4}$/.test(got.pp[0]) && /^\d+\. 가람산업\(주\) #1$/.test(got.pp[1]) && got.pp[2] === '시험기록부', '실제 폴더 = 연도\\「번호 사업장 배출구」\\시험기록부', got && got.pp);
  const fin = await f.evaluate(async () => { await fbGoJob('#1'); await new Promise(r => setTimeout(r, 800)); return { path: FB.path, rows: document.querySelectorAll('#rdTree [data-fb-pv]').length }; });
  chk(fin.rows >= got.want && fin.path.join('/') === got.pp.join('/'), '파인더가 그 실제 폴더를 열고 기록부 줄을 보여 줌', fin);
  const up = await f.evaluate(async () => { fbGo([]); await fbLoad(); return FB.items.map(x => x.name); });
  chk(up.includes(got.pp[0]) && !up.some(n => /^_/.test(n)), '파인더 맨 위 = LABVAULT 실제 폴더 (연도 폴더 보임 · _프로그램용 숨김)', up);
  chk(!errs.length, '화면 오류 없음', errs);
  for (const l of ok) console.log('  ✓ ' + l); for (const l of bad) console.log('  ✕ ' + l); console.log('get_all: 시험 통과 ' + ok.length + '/' + (ok.length + bad.length));
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})();
