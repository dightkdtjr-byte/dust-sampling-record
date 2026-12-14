// 프로그램 안 계산 엔진(LabRecalc)으로 기록부 19종의 모든 수식 칸을 계산해 JSON 으로 적는다 (recalc_lo.py 가 리브레오피스 값과 견줌)
//   node verify_js/recalc_lo.cjs <시험기록부.html> <out.json> [기준일 YYYY-MM-DD] [--frame <LABVAULT.html>]
//   (1) 원본 기록부(FILES) 를 그대로 computeCells → 모든 수식 칸, 시간
//   (2) computeFile(f) (내려받을 파일과 같은 prepareZip 경로) → 결과·상태·계산 칸
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const { pathToFileURL } = require('url');
const [html, out, day] = process.argv.slice(2);
(async () => {
  const b = await chromium.launch(); const p = await b.newPage(); const errors = [];
  p.on('pageerror', e => errors.push(String(e).slice(0, 300)));
  p.on('console', m => { if (m.type() === 'error') errors.push(m.text().slice(0, 300)); });
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test');
  await p.waitForFunction(() => window.__labTest);
  const files = await p.evaluate(() => Object.keys(window.__labTest.FILES));
  const res = { version: await p.evaluate(() => LabRecalc.version), day: day || null, files: {}, errors };
  for (const f of files) {
    const r = await p.evaluate(async ({ f, day }) => {
      const T = window.__labTest, today = day ? new Date(day + 'T12:00:00') : new Date();
      const zip = await JSZip.loadAsync(T.FILES[f], { base64: true });
      const t0 = performance.now();
      const all = await LabRecalc.computeCells(zip, { compat: 'excel', write: false, today });
      const allMs = performance.now() - t0;
      const t1 = performance.now();
      const cf = await T.computeFile(f);
      const cfMs = performance.now() - t1;
      return { values: all.values, failed: all.stats.failed, failures: (all.stats.failures || []).slice(0, 5).map(String), allMs, cells: T.resultCells(f), cf: cf.values, cfFailed: cf.stats.failed, cfMs };
    }, { f, day });
    res.files[f] = r;
    console.log(f.padEnd(34), 'formulas', String(Object.keys(r.values).length).padStart(6), 'failed', r.failed, 'all ms', r.allMs.toFixed(0).padStart(5), '| computeFile cells', r.cells.length, 'ms', r.cfMs.toFixed(0));
  }
  await b.close();
  fs.writeFileSync(out, JSON.stringify(res));
  console.log('page errors', errors.length, errors.slice(0, 3));
})().catch(e => { console.error(e); process.exit(1); });
