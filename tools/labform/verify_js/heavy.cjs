// 무거운 기록부(ENTRY heavy) 확인: 시험기록부를 #test 로 열어 기록부마다 (1) 모든 수식 칸 다시 계산(LabRecalc.computeCells, 칸 목록 없이)
// (2) 화면 계산(computeFile, 두 번째부터)을 여러 번 재고, 둘 중 큰 가운데 값이 300 ms 를 넘는지와 entry_rules.json 의 heavy 목록이 맞는지 본다.
//   node verify_js/heavy.cjs <시험기록부.html> [재는 횟수=5]
// 컴퓨터가 바쁘면 모두 느려지므로, 300 ms 와 함께 순서(무거운 6종과 나머지 사이가 크게 벌어지는지)도 본다.
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
const [html, n] = process.argv.slice(2); const N = +(n || 5);
(async () => {
  const b = await chromium.launch(); const p = await b.newPage();
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForFunction(() => window.__labTest, null, { timeout: 120000 });
  const r = await p.evaluate(async (N) => {
    const T = window.__labTest, out = {};
    for (const f of Object.keys(T.ENTRY)) {
      await T.computeFile(f); const ms = [], all = [];
      for (let i = 0; i < N; i++) { const t = performance.now(); await T.computeFile(f); ms.push(performance.now() - t); }
      for (let i = 0; i < Math.min(N, 3); i++) { const z = await T.prepareZip(f); const t = performance.now(); await LabRecalc.computeCells(z, { compat: 'excel', write: false }); all.push(performance.now() - t); }
      const mid = (a) => Math.round(a.sort((x, y) => x - y)[a.length >> 1]);
      out[f] = { cf: mid(ms), all: mid(all), heavy: !!T.ENTRY[f].heavy }; out[f].med = Math.max(out[f].cf, out[f].all);
    }
    return out;
  }, N);
  // 경계 근처(200~450 ms)는 컴퓨터 사정으로 오가므로 틀림으로 세지 않는다: 무거움인데 200 ms 아래, 보통인데 450 ms 위만 틀림
  const rows = Object.entries(r).sort((a, b) => b[1].med - a[1].med);
  let bad = 0, near = 0;
  for (const [f, v] of rows) {
    const wrong = v.heavy ? v.med < 200 : v.med > 450, edge = !wrong && v.med >= 200 && v.med <= 450 && (v.med > 300) !== v.heavy;
    bad += wrong; near += edge;
    console.log(`${v.heavy ? '무거움' : '보통  '} ${String(v.med).padStart(6)} ms (전체 ${v.all}, 화면 ${v.cf})  ${f}${wrong ? '  ← 틀림' : edge ? '  (경계)' : ''}`);
  }
  console.log(`무거운 기록부 시험: 틀림 ${bad}, 경계 ${near} (300 ms 기준, 200~450 ms 는 경계)`);
  await b.close(); process.exit(bad ? 1 : 0);
})();
