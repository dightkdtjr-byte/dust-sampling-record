// 값을 넣고 저장이 막 시작되는 순간 다른 배출구로 옮겨도, 두 배출구 값이 저마다 제 폴더에 저장됨
//   node verify_js/save_switch.cjs <LABVAULT.html>
const L = require('./_std.cjs');
(async () => { const srv = await L.serve(process.argv[2]), b = await L.chromium.launch(), ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }), errs = []; let pass = 0, fail = 0;
  const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  OK  ' : '  ✕ ') + m + (c ? '' : ' ' + JSON.stringify(x).slice(0, 500))); };
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  const { p, f } = await L.openPage(ctx, `http://localhost:${srv.address().port}/`, errs, { clear: true });
  await f.evaluate(P => { window.__labTest.setPermit(P); }, L.permit(['#1', '#2'])); await p.waitForTimeout(500);
  for (const c of ['#1', '#2']) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(300); }
  await f.click('#rdStepNext'); await p.waitForTimeout(800); await f.click('#rdInfoSave');
  await f.waitForSelector('input[data-rd-q^="#1|"]', { state: 'visible', timeout: 90000 }); await f.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 60000 });
  const kept = c => f.evaluate(async c => { const h = await LVShare.ready(false), o = await LVShare.readJSON(h, [...rdFoldPath(c), LVShare.P], '측정.json'); return o ? [...new Set([...JSON.stringify(o).matchAll(/"v":"(\d\.\d7)"/g)].map(m => m[1]))] : null; }, c);
  const put = (c, v) => f.evaluate(async ([c, v]) => { await rdUse(c); const e = document.querySelector(`input[data-rd-q^="${c}|"]`), k = e ? e.dataset.rdQ.slice(c.length + 1) : rdFilesSafe()[0] + '|'; entry.quick = entry.quick || {}; entry.quick[k] = { v }; _saveEntry(); rdStash(); shAuto(60000); }, [c, v]);
  // 공유 폴더를 여는 데 1초 걸리는 동안 배출구를 바꿈
  const swap = (to) => f.evaluate(async to => { const r0 = LVShare.ready; LVShare.ready = async (...a) => { await new Promise(r => setTimeout(r, 1000)); return r0(...a); }; shAutoRun(); await new Promise(r => setTimeout(r, 100)); const u = rdUse(to); await new Promise(r => setTimeout(r, 1300)); LVShare.ready = r0; await u; return RD.cur; }, to);
  await put('#2', '2.27'); ok(await swap('#1') === '#1', '배출구가 바뀜', 0); await p.waitForTimeout(1500); const a = [await kept('#1'), await kept('#2')];
  ok(a[1] && a[1].join() === '2.27', '#2 값이 #2 폴더에 저장됨', a); ok(!a[0] || !a[0].includes('2.27'), '#2 값이 #1 폴더에 들어가지 않음', a);
  await put('#1', '1.17'); await swap('#2'); await p.waitForTimeout(1500); const c = [await kept('#1'), await kept('#2')];
  ok(c[0] && c[0].join() === '1.17' && c[1].join() === '2.27', '반대로 옮겨도 저마다 제 값', c);
  // 뒤에서 다른 배출구를 저장하는 사이 위 메뉴의 「하나씩 받기」: 보고 있던 배출구 것이 나옴
  await f.evaluate(async () => { await rdUse('#1'); shAllBusy = true; await rdUse('#2'); }); await p.evaluate(() => { dlDo('pick'); }); await p.waitForTimeout(1200); const early = await f.evaluate(() => document.querySelectorAll('.onel').length);
  await f.evaluate(async () => { await rdUse('#1'); shAllBusy = false; }); await f.waitForSelector('.onel', { timeout: 8000 }); const one = await f.evaluate(() => document.querySelector('.onel > div').innerText); ok(!early && one.includes('#1 측정 물질'), '받기 창은 보고 있던 배출구 것', [early, one]); await f.evaluate(() => closeModal());
  // 엑셀을 만드는 사이 배출구를 바꾸면 다 만든 뒤에 바뀜
  const mix = await f.evaluate(async () => { const log = [], a = buildFile(rdFilesSafe()[0]).then(() => log.push('파일 ' + RD.cur)); await new Promise(r => setTimeout(r, 20)); const u = rdUse('#2').then(() => log.push('배출구 ' + RD.cur)); await Promise.all([a, u]); return log; });
  ok(mix.join() === '파일 #1,배출구 #2', '엑셀을 다 만든 뒤에 배출구가 바뀜', mix);
  ok(!errs.length, '오류 없음', errs); console.log(`save_switch: ${pass}/${pass + fail}`); process.exit(fail ? 1 : 0);
})().catch(e => { console.error('ERR', e.message); process.exit(1); });
