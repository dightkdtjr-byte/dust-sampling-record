// 새로고침해도 보던 화면 그대로: 측정의 단계·배출구, 폴더의 위치·펼친 줄·고른 파일, 메뉴 화면
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_reload'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p); await T.make(p, f); await T.quick(f, '#2', '황화수소', '2.5');
  const re = async () => { await p.waitForTimeout(700); await p.reload(); await p.waitForTimeout(3500); };
  for (const [s, code] of [['pm', '#1'], ['info', '#2'], ['in', '#2'], ['ck', '#1'], ['rep', '#2']]) {
    await f.evaluate(async ([s, c]) => { await rdUse(c); rdSetStep(s); }, [s, code]); await p.waitForTimeout(1200); const before = await f.evaluate(() => [rdStep, RD.cur, (document.querySelector('.rv-stp.on') || {}).innerText]);
    await re(); f = await T.lf(p); await p.waitForTimeout(1500); const after = await f.evaluate(() => [rdStep, RD.cur, (document.querySelector('.rv-stp.on') || {}).innerText]), h = await p.evaluate(() => location.hash);
    R.chk(/^#work/.test(h) && JSON.stringify(before) === JSON.stringify(after), `측정 화면 「${before[2]}」 ${code} 그대로`, [h, before, after]); }
  // 폴더 화면
  await T.go(p, '#'); await p.waitForTimeout(2500); const Y = String(new Date().getFullYear()), dir = '37. 가람산업(주) #1', see = () => p.evaluate(() => [location.hash, FW.path.join('/'), [...FW.xp].length, FW.view, document.querySelectorAll('#fwMain [data-fw-p]').length]);
  await p.evaluate(([y, d]) => fwToggle([y, d]), [Y, dir]); await p.waitForTimeout(800); let a = await see(); await re(); let b = await see(); R.chk(a.join() === b.join(), '폴더 화면: 펼친 줄 그대로', [a, b]);
  await p.evaluate(async ([y, d]) => { FW.path = [y, d]; await fwLoad(); }, [Y, dir]); await p.waitForTimeout(800); a = await see(); await re(); b = await see(); R.chk(a.join() === b.join(), '폴더 화면: 들어가 있던 폴더 그대로', [a, b]);
  // 고른 폴더와 파일
  await p.evaluate(async ([y, d]) => { const h = LVShare.raw(await LVShare.ready(false)); await LVShare.write(h, [y, d, '성적서'], '메모.txt', new Blob(['b'])); FW.path = [y, d, '성적서']; await fwLoad(); }, [Y, dir]); await p.locator('#fwMain [data-fw-k="file"]').first().click(); await p.waitForTimeout(800); const on = () => p.evaluate(() => [FW.path.length, FW.file && FW.file.name, document.querySelectorAll('#fwMain .on').length]); a = await on(); await re(); b = await on(); R.chk(a[1] === '메모.txt' && a.join() === b.join(), '폴더 화면: 고른 파일 그대로', [a, b]);
  // 새로 켜면 맨 위부터 (다른 탭)
  { const q = await p.context().newPage(); await q.goto(p.url().split('#')[0]); await q.waitForTimeout(4000); const x = await q.evaluate(() => FW.path.length); R.chk(x === 0, '새로 켜면 맨 위 폴더부터', x); await q.close(); }
  for (const h of ['#set']) { await T.go(p, h); await re(); const x = await p.evaluate(() => location.hash); R.chk(x === h, `${h} 그대로`, x); }
  for (const g of ['reports', 'permits', 'config']) { await T.go(p, '#set'); await p.evaluate(g => { const b = document.querySelector(`[data-rep="${g}"]`); b.click(); }, g); await p.waitForTimeout(800); const x = await p.evaluate(() => location.hash); await re(); const y = await p.evaluate(() => location.hash); R.chk(x === y && x !== '#set', `성적서 메뉴 ${g} 그대로`, [x, y]); }
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
