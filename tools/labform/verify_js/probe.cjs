// 브라우저 저장(IndexedDB)·Worker 계산 시험: 시험기록부를 file:// 로 바로 열 때와 LABVAULT 안(srcdoc 틀)에서 열 때
//   node verify_js/probe.cjs <시험기록부.html> [LABVAULT.html]
// 프로그램은 #test(또는 window.__LABFORM_TEST) 일 때만 시험을 돌려 window.__labTest.probe 에 결과를 둔다.
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
const [html, vault] = process.argv.slice(2);
const show = (where, r) => console.log(`${where}: 저장 ${r.idb.ok ? '됨' : '안 됨'}(${r.idb.mode}/${r.idb.where || r.idb.err}, ${r.idb.ms ?? '-'} ms) · `
  + `Worker ${r.worker.ok ? '됨' : '안 됨'}(${r.worker.ok ? `${r.worker.file} ${r.worker.cells}칸 같음 ${r.worker.ms} ms` : r.worker.err}) · 틀 ${r.framed} · 엔진 ${r.engine}`);
(async () => {
  const b = await chromium.launch(); let bad = 0;
  { // 1. file:// 바로
    const p = await b.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e)));
    await p.goto(pathToFileURL(path.resolve(html)).href + '#test');
    const r = await p.evaluate(() => window.__labTest.probe);
    show('file:// 바로', r); if (!r.idb.ok || !r.worker.ok || errs.length) bad++; if (errs.length) console.log('  오류', errs.slice(0, 3));
    await p.close();
  }
  { // 1-1. IndexedDB 가 막힌 창: localStorage 로 대신 (labform-raw-v1)
    const ctx = await b.newContext(); await ctx.addInitScript(() => { Object.defineProperty(window, 'indexedDB', { get() { throw new Error('막힘'); } }); });
    const p = await ctx.newPage(); await p.goto(pathToFileURL(path.resolve(html)).href + '#test');
    const r = await p.evaluate(() => window.__labTest.probe);
    console.log(`IndexedDB 막힘: 저장 ${r.idb.ok ? '됨' : '안 됨'}(${r.idb.mode}/${r.idb.where || r.idb.err})`); if (!r.idb.ok || r.idb.mode !== 'ls') bad++;
    await ctx.close();
  }
  if (vault) { // 2. LABVAULT 안 (srcdoc 틀)
    const ctx = await b.newContext(); await ctx.addInitScript(() => { if (location.href.startsWith('about:srcdoc')) window.__LABFORM_TEST = true; });
    const p = await ctx.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e)));
    await p.goto(pathToFileURL(path.resolve(vault)).href); await p.evaluate(() => { location.hash = '#app=labform'; });
    let fr = null;
    for (let i = 0; i < 120 && !fr; i++) { fr = p.frames().find(f => f !== p.mainFrame() && f.url().startsWith('about:srcdoc')); if (!fr) await p.waitForTimeout(500); }
    await fr.waitForFunction(() => window.__labTest, null, { timeout: 120000 });
    const r = await fr.evaluate(() => window.__labTest.probe);
    show('LABVAULT 틀', r); if (!r.idb.ok || !r.worker.ok || errs.length) bad++; if (errs.length) console.log('  오류', errs.slice(0, 3));
    await ctx.close();
  }
  await b.close();
  console.log(bad ? `시험 실패 ${bad}` : '시험 통과'); process.exit(bad ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
