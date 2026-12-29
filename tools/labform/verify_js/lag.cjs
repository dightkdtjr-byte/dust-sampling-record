// 엑셀을 넣을 때 화면이 멈추지 않는지: 결과 계산·엑셀 만들기를 일꾼(Worker)이 하고, 값과 엑셀 안쪽이 화면에서 계산한 것과 똑같은지.
//   node verify_js/lag.cjs <시험기록부.html>
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
(async () => {
  let bad = 0; const ok = (c, t) => { console.log((c ? 'OK  ' : '✕ 틀림  ') + t); if (!c) bad++; };
  const b = await chromium.launch(), url = pathToFileURL(path.resolve(process.argv[2])).href + '#test';
  const open = async init => { const p = await b.newPage(); if (init) await p.addInitScript(init); await p.goto(url); await p.waitForFunction(() => window.__labTest, null, { timeout: 120000 }); return p; };
  const p = await open(), names = await p.evaluate(() => Object.keys(__labTest.ENTRY));
  // 1) 모든 기록부: 숫자를 바꾼 파일을 일꾼과 화면에서 각각 계산
  const one = f => p.evaluate(async f => {
    const T = __labTest, C = T.resultCells(f), mk = async () => { const z = await T.prepareZip(f); let n = 0;
      for (const k of Object.keys(z.files).filter(k => /^xl\/worksheets\/sheet\d+\.xml$/.test(k))) { const x = await z.file(k).async('string'), y = x.replace(/(<c r="[A-Z]+\d+"(?: s="\d+")?><v>)(\d+\.\d+)(<\/v>)/g, (m, a, v, c) => { n++; return a + Number(v) * 1.03 + c; }); if (y !== x) z.file(k, y); } return [z, n]; };
    const [z1, n] = await mk(), [z2] = await mk(), J = r => JSON.stringify(Object.entries(r.values).sort());
    const w = await T.recalc(z1, C), used = !!T.CW.w && !T.CW.dead, h = await LabRecalc.computeCells(z2, { cells: C, compat: 'excel', write: false, today: new Date() });
    const parts = async u => { const z = await JSZip.loadAsync(u), o = {}; for (const k of Object.keys(z.files)) if (!z.files[k].dir) o[k] = await z.file(k).async('base64'); return o; };
    const A = await parts(await T.buildFile(f)); T.CW.dead = true; const w0 = T.CW.w; T.CW.w = null; const B = await parts(await T.buildFile(f)); T.CW.dead = false; T.CW.w = w0;
    const diff = [...new Set([...Object.keys(A), ...Object.keys(B)])].filter(k => A[k] !== B[k]);
    return { used, n, same: J(w) === J(h), cells: C.length, parts: Object.keys(A).length, order: Object.keys(A).join() === Object.keys(B).join(), diff };
  }, f);
  const R = []; for (const f of names) R.push([f, await one(f)]);
  ok(R.every(([, r]) => r.used), `기록부 ${R.length}종 모두 일꾼이 계산`);
  ok(R.every(([, r]) => r.same && r.cells), `결과 칸 ${R.reduce((a, [, r]) => a + r.cells, 0)}개가 화면에서 계산한 값과 같음 ${R.filter(([, r]) => !r.same).map(x => x[0]).join(' ')}`);
  ok(R.every(([, r]) => !r.diff.length && r.order), `엑셀 안쪽 파일 ${R.reduce((a, [, r]) => a + r.parts, 0)}개가 모두 같음 ${R.filter(([, r]) => r.diff.length).map(([f, r]) => f + ':' + r.diff.slice(0, 3)).join(' ')}`);
  // 2) 가장 큰 기록부를 만드는 동안 화면이 멈추는 가장 긴 시간
  const gap = await p.evaluate(async () => {
    const T = __labTest, f = Object.keys(T.ENTRY).find(x => /VOC/i.test(x)), go = async () => { let l = performance.now(), m = 0; const c = new MessageChannel(); let on = true; c.port1.onmessage = () => { const n = performance.now(); m = Math.max(m, n - l); l = n; if (on) c.port2.postMessage(0); }; c.port2.postMessage(0); await T.buildFile(f); await T.computeFile(f); await new Promise(r => setTimeout(r, 30)); on = false; return Math.round(m); };
    await go(); const a = await go(); T.CW.dead = true; const w = T.CW.w; T.CW.w = null; const b = await go(); T.CW.dead = false; T.CW.w = w; return [a, b]; });
  ok(gap[0] < 400 && gap[0] < gap[1] / 2, `VOCs 를 만드는 동안 가장 길게 멈춘 시간 ${gap[0]} ms (화면에서 계산하면 ${gap[1]} ms)`);
  // 3) 값이 바뀌어 낡은 계산은 건너뛰고 마지막 것만 답함
  ok(await p.evaluate(async () => { const T = __labTest, f = Object.keys(T.ENTRY)[0], r = await Promise.all([T.computeFile(f), T.computeFile(f), T.computeFile(f)]); return !r[0] && !r[1] && !!r[2]; }), '같은 기록부를 잇달아 계산하면 마지막 것만 남음');
  ok(await p.evaluate(async () => { const T = __labTest, f = Object.keys(T.ENTRY)[0], r = await Promise.all([T.calcNow(f), T.calcNow(f), T.calcNow(f)]); return r.every(x => x && x.rows && x === r[0]); }), '같은 값을 여러 곳에서 계산해도 모두 결과를 받음');
  // 4) 일꾼이 답하지 않거나 멈춰도 화면에서 계산해 끝냄
  ok(await p.evaluate(async () => { const T = __labTest, f = Object.keys(T.ENTRY)[0]; T.CW.wait = 1500; T.CW.w.terminate(); const [r, u] = await Promise.all([T.computeFile(f), T.buildFile(f)]); return !!r && u.length > 1000 && T.CW.dead; }), '일꾼이 답하지 않으면 화면에서 이어서 계산');
  await p.close();
  const q = await open(() => { window.Worker = function () { throw new Error('막힘'); }; });
  ok(await q.evaluate(async () => { const T = __labTest, f = Object.keys(T.ENTRY)[0], r = await T.computeFile(f), u = await T.buildFile(f); return !!r && u.length > 1000 && T.CW.dead; }), '일꾼을 못 쓰는 브라우저에서도 예전처럼 계산');
  await b.close(); console.log(bad ? `✕ ${bad}건 틀림` : '모두 맞음'); process.exit(bad ? 1 : 0);
})().catch(e => { console.log('✕ ERR', String(e.stack || e).slice(0, 800)); process.exit(1); });
