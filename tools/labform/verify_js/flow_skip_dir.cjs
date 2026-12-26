const H = require('./_flow.cjs');
// 허가증 대조에서 제외한 물질의 시험기록부 폴더가 공유 폴더에서도 곧 지워지는가 (다른 배출구를 보고 있을 때 포함)
(async () => { const T = await H.start(), R = H.report('flow_skip_dir'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { repno: { '#1': 'MAMO-2026-37' } });
  const show = async l => console.log(l, JSON.stringify(await T.dirs(p)), JSON.stringify((await T.tree(p, 3)).filter(x => /시험기록부\/\d/.test(x)).map(x => x.replace(/^2026\//, '').replace('가람산업(주) ', ''))), JSON.stringify(await f.evaluate(() => ({ cur: RD.cur, saved: Object.keys(SHV.saved), path: SHV.path, err: SHV.err, msg: SHV.msg }))));
  await show('만든 뒤');
  await f.click('[data-rd-step="pm"]'); await p.waitForTimeout(500);
  await f.evaluate(() => { const S = pm.permit.stacks.find(s => s.code === '#1'); const k = S.items.findIndex(i => i.name === '암모니아'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(800);
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  await show('#1 암모니아 제외 직후');
  await p.waitForTimeout(15000); await T.idle(f); await show('15초 뒤(아무것도 안 함)');
  { const t = (await T.tree(p, 3)).filter(x => /37\. [^/]*#1\/시험기록부\/\d/.test(x)); R.chk(t.length === 3 && !t.some(x => /암모니아/.test(x)), '1. 제외한 #1 암모니아의 시험기록부 폴더가 값을 넣지 않아도 지워짐', t);
    const b = await f.evaluate(() => { const o = JSON.parse(localStorage.getItem('suite-results-v2') || '{}'); return (o.batches || []).filter(x => x.stack === '#1').map(x => (x.skips || []).map(k => k.name)); }); console.log('묶음 제외 목록', JSON.stringify(b)); }
  await T.quick(f, '#1', '황화수소', '1.2'); await show('#1 값 넣은 직후'); await p.waitForTimeout(6000); await T.idle(f); await show('#1 값 넣고 6초 뒤');
  await T.quick(f, '#2', '황화수소', '2.5'); await show('#2 값 넣은 직후'); await p.waitForTimeout(6000); await T.idle(f); await show('#2 값 넣고 6초 뒤');
  await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(6000); await show('성적서 단계 #' );
  await f.click('.rp-st [data-rd-use="#1"]'); await p.waitForTimeout(6000); await show('성적서 단계 #1');
  await f.click('.rp-st [data-rd-use="#2"]'); await p.waitForTimeout(6000); await show('성적서 단계 #2');
  console.log((await T.tree(p, 4)).filter(x => !/허가증|읽어보기/.test(x)).join('\n'));
  console.log('dialogs', T.dialogs, 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
