// 공유 폴더 · 측정 회차 시험 (v2.7, tools/suite/공유폴더.md): 공유 폴더 대신 브라우저 안 폴더(OPFS)
//   허가증(합성) → 배출구 #1·#2 → #1 먼지 값 → 사업장\「첫 채취일 회차」\시험기록부\#1 자동 저장 (회차 폴더 안 시험기록부·채취기록부·로우데이터·성적서, 사업장\허가증)
//   → #2 SOx 값 + 기기 자료(로우데이터) → …\시험기록부\#2 · …\로우데이터\#2\*.csv · 회차.json (배출구 둘)
//   → 다른 PC처럼 브라우저 값 지우고 공유 폴더에서 회차 열기 → 배출구 둘·값·허가증 그대로 → 폴더 화면: 사업장 안 회차 먼저, 회차 안 종류 순서, 「이어서 하기」
//   node verify_js/round_share.cjs <시험기록부.html>
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const [html] = process.argv.slice(2);
  if (!html) { console.log('쓰는 법: node verify_js/round_share.cjs <시험기록부.html>'); process.exit(2); }
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const b = await chromium.launch(); const ctx = await b.newContext(); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); });
  p.on('dialog', d => d.accept());
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 300)));
  const saved = async (after = 0) => p.waitForFunction(a => SHV.at && SHV.at > a && !SHV.busy && !SHV.pending, after, { timeout: 240000 });
  const ls = parts => p.evaluate(async parts => { try { return (await LVShare.list(await LVShare.getDir(), parts)).map(x => x.name).sort(); } catch (e) { return null; } }, parts);
  const SITE = '견본산업(주)', RND = '2026-11-20 회차';
  const P = { site: SITE, permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [
    { code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }] },
    { code: '#2', items: [{ name: '황산화물', unit: 'ppm', masterId: 'so2', limits: ['100'] }, { name: '염화수소', unit: 'ppm', masterId: 'hcl', limits: ['4'] }] }] };
  const DUST = '시험기록부_먼지.xlsx', SOX = '시험기록부_SOx, CO, NOx.xlsx';
  const DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8', '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500' };
  const SOXV = { '계산과정!D5': '42.1', '계산과정!D6': '43.0', '계산과정!D7': '41.6', '계산과정!G5': '10.2' };
  const typeIn = async (f, vals) => {
    await p.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, f); await p.waitForSelector('.entry [data-ec]', { timeout: 60000 });
    const cs = Object.keys(vals); for (const c of cs) await p.fill(`[data-ec="${c}"]`, vals[c]); await p.press(`[data-ec="${cs[cs.length - 1]}"]`, 'Tab');
    await p.evaluate(() => { location.hash = ''; });
  };
  await p.goto(url + '#test'); await p.waitForFunction(() => !!window.LVShare && !!document.querySelector('#btnShare') && window.__labTest, null, { timeout: 120000 }); await p.evaluate(() => { location.hash = ''; });
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.click('#btnShare'); await p.waitForSelector('#shConnect'); await p.click('#shConnect');
  await p.waitForFunction(() => document.querySelector('#btnShare').dataset.st === 'ok');
  await p.evaluate(() => { closeModal(); window.__labTest.setInfo({ tester: '시험자', client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' }); });
  await p.evaluate(P => window.__labTest.setPermit(P), P); await p.waitForTimeout(800); await p.evaluate(() => closeModal());   // 연결 창이 늦게 다시 그려질 수 있음
  await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(600); await p.click('[data-rd-stack="#2"]'); await p.waitForTimeout(600);
  // #1 먼지
  let t0 = await p.evaluate(() => SHV.at || 0);
  await typeIn(DUST, DUSTV); await p.evaluate(() => shAuto(50)); await saved(t0);
  let path1 = await p.evaluate(() => SHV.path);
  chk(JSON.stringify(path1) === JSON.stringify([SITE, RND, '시험기록부', '#1']), '#1 → 사업장\\회차\\시험기록부\\#1', path1);
  chk(JSON.stringify(await ls([SITE])) === JSON.stringify([RND, '허가증'].sort()), '사업장 안: 회차 폴더 + 허가증 (예전 종류 폴더 안 만듦)', await ls([SITE]));
  chk(JSON.stringify(await ls([SITE, RND])) === JSON.stringify(['_프로그램용', '로우데이터', '성적서', '시험기록부', '채취기록부'].sort()), '회차 안: 시험기록부·채취기록부·로우데이터·성적서', await ls([SITE, RND]));
  const f1 = await ls(path1); chk(f1 && f1.some(n => /^\d{2}\. 먼지$|먼지.*\.xlsx$/.test(n)) && !f1.includes('측정정보.txt'), '#1 먼지 항목 폴더 · 측정정보.txt 는 만들지 않음', f1);
  // #2 SOx + 기기 자료
  await p.evaluate(() => window.__labTest.rdUse('#2')); await p.waitForTimeout(600);
  t0 = await p.evaluate(() => SHV.at || 0);
  chk(await p.evaluate(() => SHV.path === null || SHV.path[3] === '#2'), '#2 로 바꾸면 저장 자리도 #2 (#1 자리가 남지 않음)', await p.evaluate(() => SHV.path));
  await typeIn(SOX, SOXV);
  const rawF = await p.evaluate(async () => {
    const f = Object.keys(ENTRY).find(f => ENTRY[f].on && (ENTRY[f].raw || []).some(R => R.mode === 'sheet') && /염화수소/.test(f)) || Object.keys(ENTRY).find(f => (ENTRY[f].raw || []).length);
    const R = ENTRY[f].raw[0]; wbOf(f).on = true; await rawSet(f, R.slot, { grid: [['Sample', 'Area'], ['S1', 12.5], ['S2', '3,4']], name: '기기.csv', from: 'paste' }); saveEntry(); shAuto(50); return [f, R.slot];
  });
  await saved(t0);
  const path2 = await p.evaluate(() => SHV.path);
  chk(JSON.stringify(path2) === JSON.stringify([SITE, RND, '시험기록부', '#2']), '#2 → …\\시험기록부\\#2', path2);
  const rdirs = (await ls([SITE, RND, '로우데이터', '#2'])) || []; let rdir = '', raws = [], rn = 0; for (const d of rdirs) { const x = await ls([SITE, RND, '로우데이터', '#2', d]); if (x && x.length) { rdir = d; raws = x; rn += x.length; } }
  chk(rn === 1 && /\.csv$/.test(raws[0]) && /^\d{2}\. /.test(rdir), '로우데이터\\#2\\항목 폴더 안에 CSV 하나', [rdirs, raws]);
  const csv = raws && raws[0] && await p.evaluate(async parts => LVShare.readText(await LVShare.getDir(), parts[0], parts[1]), [[SITE, RND, '로우데이터', '#2', rdir], raws[0]]);
  chk(csv && csv.replace(/^﻿/, '') === 'Sample,Area\r\nS1,12.5\r\nS2,"3,4"', 'CSV 내용 (쉼표는 따옴표)', csv);
  const R = await p.evaluate(async rp => LVShare.readJSON(await LVShare.getDir(), rp, '회차.json'), [SITE, RND, '_프로그램용']);
  chk(R && JSON.stringify(R.stacks) === '["#1","#2"]' && R.permit && R.permit.stacks.length === 2 && R.id === (await p.evaluate(() => window.__labTest.rd().id)), '회차.json: 배출구 둘·허가증·회차 id', R && { stacks: R.stacks, id: R.id });
  // 다른 PC처럼: 브라우저 값 지우고 공유 폴더에서 회차 열기
  const want = await p.evaluate(() => { const rd = window.__labTest.rd(); return rd; });
  await p.evaluate(() => { for (const k of Object.keys(localStorage)) if (/^labform-/.test(k)) localStorage.removeItem(k); });
  await p.goto('about:blank'); { const q = await p.context().newPage(); await q.route('**/지움', r => r.fulfill({ contentType: 'text/html', body: '' })); await q.goto(new URL('지움', url).href); await q.evaluate(() => { for (const k of Object.keys(localStorage)) if (/^labform-/.test(k)) localStorage.removeItem(k); }); await q.close(); }   // 화면을 닫으면서 저장한 값까지 지움
  await p.goto(url + '#test'); await p.waitForFunction(() => !!window.LVShare && window.__labTest, null, { timeout: 120000 }); await p.evaluate(() => { location.hash = ''; });
  chk(await p.evaluate(() => window.__labTest.rd() === null), '지운 뒤: 회차 없음');
  await p.evaluate(() => shDir(true));
  await p.evaluate(() => shOpenPath(['견본산업(주)', '2026-11-20 회차', '시험기록부', '#2']));
  await p.waitForFunction(() => window.__labTest.rd() && window.__labTest.rd().cur, null, { timeout: 30000 });
  const rd = await p.evaluate(() => window.__labTest.rd());
  chk(JSON.stringify(rd.stacks) === '["#1","#2"]' && rd.cur === '#2' && rd.id === want.id, '공유 폴더에서 회차: 배출구 둘 · 고른 #2', { stacks: rd.stacks, cur: rd.cur });
  chk(await p.evaluate(s => window.__labTest.entry().wb[s] && window.__labTest.entry().wb[s].on, SOX), '#2 SOx 값 그대로');
  chk(await p.evaluate(f => !!(window.__labTest.entry().wb[f] || {}).raw, rawF[0]), '#2 기기 자료 표시 그대로');
  chk(await p.evaluate(() => pm.permit && pm.permit.stacks.length === 2), '허가증 그대로');
  await p.evaluate(() => window.__labTest.rdUse('#1')); await p.waitForTimeout(600);
  const e1 = await p.evaluate(f => window.__labTest.entry().wb[f], DUST);
  chk(e1 && e1.on && JSON.stringify(await p.evaluate(() => SHV.path)) === JSON.stringify(path1), '#1 값·저장 자리 그대로');
  t0 = await p.evaluate(() => SHV.at || 0);
  await typeIn(DUST, { '계산과정!M3': '9.9' }); await p.evaluate(() => shAuto(50)); await saved(t0);
  chk(JSON.stringify(await p.evaluate(() => SHV.path)) === JSON.stringify(path1) && JSON.stringify(await ls([SITE, RND, '시험기록부'])) === '["#1","#2"]', '이어서 고쳐도 같은 자리 (새 폴더 안 생김)', await ls([SITE, RND, '시험기록부']));
  // 폴더 화면
  const v = await p.evaluate(async () => { const el = document.createElement('div'); document.body.appendChild(el); const api = LVShare.browse(el, { start: ['견본산업(주)'], onJob: path => { window.__job = path; } });
    await new Promise(r => setTimeout(r, 400)); const a = api.state().items; await api.go(['견본산업(주)', '2026-11-20 회차']); await new Promise(r => setTimeout(r, 300)); const b = api.state().items;
    await api.go(['견본산업(주)', '2026-11-20 회차', '시험기록부']); await new Promise(r => setTimeout(r, 300)); const c = api.state().items; const btn = el.querySelector('[data-fs-job]'); if (btn) btn.click();
    await new Promise(r => setTimeout(r, 100)); el.remove(); return { a, b, c, job: window.__job }; });
  chk(v.a[0] === RND && v.a[1] === '허가증', '사업장 안: 회차 먼저', v.a);
  chk(JSON.stringify(v.b) === JSON.stringify(['시험기록부', '채취기록부', '로우데이터', '성적서']), '회차 안 순서', v.b);
  chk(JSON.stringify(v.c) === '["#1","#2"]' && JSON.stringify(v.job) === JSON.stringify([SITE, RND, '시험기록부', '#1']), '배출구 줄 「이어서 하기」', v);
  const js = await p.evaluate(async () => (await LVShare.jobs(await LVShare.getDir())).map(j => [j.path.join('/'), j.round]));
  chk(js.length === 2 && js.every(j => j[1] === RND), '측정 목록: 회차 측정 둘', js);
  chk(!errs.length, '화면 오류 없음', errs.slice(0, 4));
  for (const x of bad) console.log('  ✕ ' + x);
  console.log(`공유 폴더 회차: ${ok.length}/${ok.length + bad.length}`);
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
