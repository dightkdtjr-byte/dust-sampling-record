// 보통 순서 그대로: 배출구 고름 → 기본정보에서 (몇 초 뒤) 채취일·번호 넣음 → 만들기. 폴더는 「37. 사업장 배출구」 하나여야 함
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_make'); try {
  for (const [w1, w2] of [[5000, 1500], [5000, 9000]]) {
    const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
    await f.evaluate(P => { lvUsePermit(P); }, H.PERMIT()); await p.waitForTimeout(800);
    await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(400); await f.click('#rdStepNext'); await p.waitForTimeout(w1);
    const seeded = await T.dirs(p);
    await T.setInfo(f, 'ip-sample', '2026-12-10'); await p.waitForTimeout(w2); await T.setInfo(f, 'ip-repno', 'MAMO-2026-37'); await p.waitForTimeout(500);
    const mid = await T.dirs(p);
    await f.click('#rdInfoSave'); for (let i = 0; i < 80; i++) { const s = await f.evaluate(() => (document.querySelector('.rv-stp.on') || {}).innerText || ''); if (/시험기록부/.test(s)) break; await p.waitForTimeout(500); } await T.idle(f); await p.waitForTimeout(9000); await T.idle(f);
    const d = await T.dirs(p); console.log(`기다림 ${w1}/${w2}ms: 「만들기」 전(채취일 넣기 전)`, seeded, '· 번호 넣은 직후', mid, '· 만든 뒤', d);
    R.chk(seeded.length === 0, `(${w2}) 「만들기」를 누르기 전에는 서버에 측정 폴더가 없음`, seeded);
    R.chk(d.length === 1 && d[0] === '37. 가람산업(주) #1', `(${w2}) 만든 뒤 폴더는 「37. 가람산업(주) #1」 하나`, d);
    await p.close();
  }
  console.log('dialogs', T.dialogs.map(x => x.slice(0, 80)), 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
