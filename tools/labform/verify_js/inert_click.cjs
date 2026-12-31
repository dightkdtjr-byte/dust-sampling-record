// 다른 배출구를 뒤에서 저장하는 동안(화면이 잠깐 막힘) 누른 것이 조용히 사라지지 않아야 함
// (고치기 전: 시료채취기록부를 넣고 몇 초 뒤 도는 뒤쪽 저장이 화면을 막는 0.1초~몇 초 사이에 누르면 아무 일도 일어나지 않음. 물음 창의 「넣기」를 눌렀는데 그대로 있던 간헐 현상)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('inert_click'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1', '#2'], sample: '2026-12-21' }); await p.waitForTimeout(3500); await T.idle(f);
  // 막힌 구간을 기록 · 뒤쪽 저장을 느린 공유 폴더처럼 0.7초 걸리게
  await f.evaluate(() => { window.__in = []; let t0 = 0; new MutationObserver(() => { const on = document.documentElement.inert; if (on && !t0) t0 = performance.now(); else if (!on && t0) { window.__in.push(Math.round(performance.now() - t0)); t0 = 0; } }).observe(document.documentElement, { attributes: true, attributeFilter: ['inert'] });
    const c0 = calcRest; calcRest = async function () { await new Promise(r => setTimeout(r, 700)); return c0.apply(this, arguments); }; const s0 = shStale; window.__stale = false; shStale = function (c) { return window.__stale ? (window.__stale = false, true) : s0.apply(this, arguments); }; });
  const want = () => f.evaluate(() => { window.__stale = true; shAllSoon(true); });
  const box = async sel => { const b = await f.locator(sel).first().boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2]; };
  const stepOn = () => f.evaluate(() => ((document.querySelector('.rv-stp.on') || {}).innerText || '').trim());
  // 1) 마우스를 움직이는 동안에는 화면을 막지 않음
  await p.waitForTimeout(1500); await f.evaluate(() => { window.__in.length = 0; }); await want();
  for (let i = 0; i < 14; i++) { await p.mouse.move(600 + (i % 2) * 40, 500 + i * 3); await p.waitForTimeout(300); }
  const n1 = await f.evaluate(() => window.__in.length + (document.documentElement.inert ? 1 : 0));
  R.chk(n1 === 0, '마우스를 움직이는 4초 동안 화면을 막지 않음', n1);
  // 2) 손을 떼면 저장함
  let n2 = 0; for (let i = 0; i < 40 && !n2; i++) { await p.waitForTimeout(250); n2 = await f.evaluate(() => window.__in.length); }
  R.chk(n2 > 0, '손을 떼면 다른 배출구를 저장함 (화면을 막은 시간 ms)', await f.evaluate(() => window.__in));
  await p.waitForTimeout(800); await T.idle(f);
  // 3) 막힌 사이에 누른 「검증」: 풀린 뒤 그 단계로 감
  const [x, y] = await box('.rv-stp[data-rd-step="ck"]'); await p.mouse.move(x, y); await p.waitForTimeout(1600); await f.evaluate(() => { window.__in.length = 0; }); await want();
  let on = false; for (let i = 0; i < 200 && !on; i++) { on = await f.evaluate(() => document.documentElement.inert); if (!on) await p.waitForTimeout(20); }
  R.chk(on, '뒤쪽 저장이 화면을 막음', on);
  await p.mouse.down(); await p.mouse.up();   // 마우스는 그대로 두고 누르기만
  R.chk(/시료채취/.test(await stepOn()), '막힌 사이에는 화면이 그대로', await stepOn());
  let s = ''; for (let i = 0; i < 40; i++) { s = await stepOn(); if (/검증/.test(s)) break; await p.waitForTimeout(150); }
  R.chk(/검증/.test(s), '풀린 뒤 누른 곳(「검증」)이 눌림', s);
  R.chk(await f.evaluate(() => RD.cur) === '#1', '보던 배출구 그대로', await f.evaluate(() => RD.cur));
  R.chk(!T.errs.length, '오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + (e.stack || e)); } R.done(); await T.close(); })();
