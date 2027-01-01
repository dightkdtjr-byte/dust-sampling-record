// 채취일이 정해져 시험기록부 엑셀 이름(앞 날짜)만 바뀔 때 비어 있는 항목 폴더(「01. 먼지」)가 지워지지 않아야 함
// (고치기 전: 만든 뒤 채취일을 넣거나 시료채취기록부를 넣으면 빈 항목 폴더가 모두 사라졌다가 다음 저장 때 다시 생김 → 그 사이 폴더 나무에서 사라지고, 열어 둔 탐색기 창이 닫힘)
require('./_at.cjs');
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('keep_item_dir'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1'] }); await p.waitForTimeout(1500); await T.idle(f);
  const items = async () => (await T.tree(p, 4)).filter(x => /#1\/시험기록부\/\d{2}\.[^/]*\/$/.test(x)).map(x => x.split('/')[3]);
  const a = await items(); R.chk(a.length === 4, '만든 뒤 항목 폴더 4개', a);
  // 폴더를 계속 지켜봄: 한 번이라도 사라지면 잡음
  await p.evaluate(() => { window.__min = 99; window.__iv = setInterval(async () => { try { let d = await navigator.storage.getDirectory(); d = await d.getDirectoryHandle('2026'); let n = 0; for await (const [nm, x] of d.entries()) if (/#1$/.test(nm)) { const s = await x.getDirectoryHandle('시험기록부'); for await (const [k] of s.entries()) if (/^\d{2}\./.test(k)) n++; } window.__min = Math.min(window.__min, n); } catch (e) {} }, 40); });
  await T.day(f, '2026-12-21'); await p.waitForTimeout(1500); await T.idle(f); await p.waitForTimeout(2500); await T.idle(f);
  const b = await items(), min = await p.evaluate(() => { clearInterval(window.__iv); return window.__min; });
  R.chk(b.length === 4 && b.join() === a.join(), '채취일을 넣은 뒤에도 항목 폴더가 그대로', b);
  R.chk(min === 4, '그 사이 한 번도 사라지지 않음', min);
  await T.day(f, '2026-12-22'); await p.waitForTimeout(1500); await T.idle(f); await p.waitForTimeout(2500); await T.idle(f);
  const c = await items(); R.chk(c.length === 4, '채취일을 한 번 더 바꿔도 그대로', c);
  R.chk(!T.errs.length, '오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + (e.stack || e)); } R.done(); await T.close(); })();
