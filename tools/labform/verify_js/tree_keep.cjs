// 측정 화면 왼쪽 폴더 나무: 폴더에 바뀐 것이 없으면 15초마다 도는 폴더 읽기가 나무를 새로 그리지 않아야 함
// (고치기 전: 읽을 때마다 나무를 통째로 갈아 끼워 내려 둔 스크롤이 맨 위로 튀고, 가리키던 줄이 바뀌어 누름·두 번 누름이 빗나감. fb_many 가 가끔 「Element is not attached」로 떨어지던 까닭)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('tree_keep'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1'], sample: '2026-12-21' }); await p.waitForTimeout(1500); await T.idle(f);
  await p.evaluate(async () => { let d = await navigator.storage.getDirectory(); d = await d.getDirectoryHandle('2026'); for await (const [nm, x] of d.entries()) if (/#1$/.test(nm)) for (let i = 1; i <= 40; i++) { const w = await (await x.getFileHandle(`메모 ${String(i).padStart(2, '0')}.txt`, { create: true })).createWritable(); await w.write('x'); await w.close(); } });
  const rows = () => f.evaluate(() => document.querySelectorAll('#rdTree .fb-r[data-fb-i]').length);
  for (let i = 0; i < 50 && await rows() < 40; i++) await p.waitForTimeout(500);
  R.chk(await rows() >= 40, '밖에서 넣은 파일 40개가 나무에 보임', await rows());
  const s0 = await f.evaluate(() => { const t = document.querySelector('#rdTree'); window.__tree = t; window.__row = t.querySelector('.fb-r[data-fb-i]'); window.__swaps = 0; new MutationObserver(ms => { for (const m of ms) for (const n of m.removedNodes) if (n === window.__tree || (n.id === 'rdTree')) window.__swaps++; }).observe(t.parentNode, { childList: true }); t.scrollTop = 500; return [t.scrollTop, t.scrollHeight, t.clientHeight]; });
  R.chk(s0[0] > 100, '나무를 아래로 내림', s0);
  await p.waitForTimeout(34000);   // 폴더 읽기(15초마다) 두 번
  const s1 = await f.evaluate(() => { const t = document.querySelector('#rdTree'); return { top: t.scrollTop, same: t === window.__tree, row: window.__row.isConnected, swaps: window.__swaps }; });
  R.chk(s1.top === s0[0], '바뀐 것이 없으면 내려 둔 자리 그대로', s1);
  R.chk(s1.same && s1.row && s1.swaps === 0, '나무를 갈아 끼우지 않음', s1);
  // 바뀐 것이 있으면 새로 그리되 내려 둔 자리는 지킴
  await p.evaluate(async () => { let d = await navigator.storage.getDirectory(); d = await d.getDirectoryHandle('2026'); for await (const [nm, x] of d.entries()) if (/#1$/.test(nm)) { const w = await (await x.getFileHandle('메모 41.txt', { create: true })).createWritable(); await w.write('x'); await w.close(); } });
  for (let i = 0; i < 50; i++) { if (await f.evaluate(() => [...document.querySelectorAll('#rdTree .fb-r i')].some(e => e.textContent === '메모 41.txt'))) break; await p.waitForTimeout(500); }
  const s2 = await f.evaluate(() => { const t = document.querySelector('#rdTree'); return { top: t.scrollTop, has: [...t.querySelectorAll('.fb-r i')].some(e => e.textContent === '메모 41.txt') }; });
  R.chk(s2.has, '새 파일은 나무에 나타남', s2); R.chk(s2.top === s0[0], '새로 그려도 내려 둔 자리 그대로', s2);
  // 최종값을 넣어 화면을 다시 그려도 그대로
  await T.quick(f, '#1', '황화수소', '1.2'); await p.waitForTimeout(1500); await T.idle(f);
  const s3 = await f.evaluate(() => ({ top: document.querySelector('#rdTree').scrollTop, v: (document.querySelector('[data-rd-q*="황화수소"]') || {}).value }));
  R.chk(s3.v === '1.2' && s3.top === s0[0], '최종값을 넣은 뒤에도 내려 둔 자리 그대로', s3);
  // 측정 화면만 다시 그림(저장이 끝났을 때처럼): 나무에 바뀐 것이 없으면 있던 줄 그대로
  const s5 = await f.evaluate(() => { const r0 = document.querySelector('#rdTree .fb-r[data-fb-i]'), rd0 = document.querySelector('#round'); if (document.activeElement) document.activeElement.blur(); rdRepaint(); return { round: document.querySelector('#round') !== rd0, row: document.querySelector('#rdTree .fb-r[data-fb-i]') === r0, top: document.querySelector('#rdTree').scrollTop }; });
  R.chk(s5.round && s5.row && s5.top === s0[0], '측정 화면을 다시 그려도 나무의 줄과 내려 둔 자리는 그대로', s5);
  R.chk(!T.errs.length, '오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + (e.stack || e)); } R.done(); await T.close(); })();
