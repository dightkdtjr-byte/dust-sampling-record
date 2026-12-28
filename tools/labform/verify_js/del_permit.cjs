// 측정을 삭제하면 허가증도: 같은 사업장의 다른 측정이 있으면 남기고, 마지막 측정이면 함께 지움 (첫 화면 폴더 삭제 · 진행 중인 측정 삭제)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('del_permit'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  const put = site => p.evaluate(async site => { let d = await navigator.storage.getDirectory(); for (const x of [String(new Date().getFullYear()), '허가증', site]) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle('허가증.pdf', { create: true })).createWritable(); await w.write('x'); await w.close(); }, site);
  const has = site => p.evaluate(async site => { try { let d = await navigator.storage.getDirectory(); for (const x of [String(new Date().getFullYear()), '허가증', site]) d = await d.getDirectoryHandle(x); return true; } catch (e) { return false; } }, site);
  const till = async g => { for (let i = 0; i < 40; i++) { if (await g()) return true; await p.waitForTimeout(500); } return false; };
  await T.make(p, f, { stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-05', '#2': 'MAMO-2026-06' } }); await put('가람산업(주)'); await put('(주)가나다');
  await T.go(p, '#'); await p.waitForSelector('#fwMain .fw-row');
  // 다른 PC가 만든 같은 사업장 측정 (진행 값 없음)
  await p.evaluate(async () => { const h = await LVShare.ready(false); await LVShare.sub(h, ['가람산업(주)', '2026-03-02 회차', '시험기록부', '#9'], true); await h.rescan(); await fwLoad(); });
  const del = async n => { const row = p.locator('#fwMain .fw-row').filter({ hasText: n }).first(); await row.click(); await p.waitForTimeout(500); await p.locator('#fwFoot [data-fw-do="del"]').click(); await till(async () => !(await T.dirs(p)).some(x => x.includes(n))); await p.waitForTimeout(2500); };
  console.log(await T.dirs(p)); await del('#9'); R.chk(await has('가람산업(주)') && /남깁니다/.test(T.dialogs.at(-1)), '① 같은 사업장의 다른 측정이 있으면 허가증은 남고, 그렇다고 알림', T.dialogs.at(-1));
  await p.click('[data-cur-del]'); const g = await till(async () => !(await has('가람산업(주)')));
  R.chk(g && /허가증도 함께 지워집니다/.test(T.dialogs.at(-1)) && /허가증도 함께 지워집니다\.\n허가/.test(T.dialogs.at(-1)), '② 마지막 측정을 삭제하면 허가증도 지워지고, 지울 파일을 미리 보여 줌', T.dialogs.at(-1));
  R.chk(!(await T.dirs(p)).length && await has('(주)가나다'), '③ 다른 사업장의 허가증은 그대로', await T.dirs(p));
  await p.evaluate(async () => { const h = await LVShare.ready(false); await LVShare.sub(h, ['(주)가나다', '2026-03-02 회차', '시험기록부', '#1'], true); await h.rescan(); await fwLoad(); });
  await del('(주)가나다 #1'); R.chk(!(await has('(주)가나다')), '④ 첫 화면에서 마지막 측정 폴더를 지워도 허가증이 함께 지워짐', T.dialogs.at(-1));
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
