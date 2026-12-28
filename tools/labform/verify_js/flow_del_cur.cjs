// 하고 있는 측정의 폴더를 첫 화면에서 지우면: 되살아나지 않고, 그 배출구만 진행 값에서 빠지고, 마지막이면 측정과 허가증까지 비움
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_del_cur'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const put = site => p.evaluate(async site => { let d = await navigator.storage.getDirectory(); for (const x of [String(new Date().getFullYear()), '허가증', site]) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle('허가증.pdf', { create: true })).createWritable(); await w.write('x'); await w.close(); }, site);
  const has = () => p.evaluate(async () => { try { let d = await navigator.storage.getDirectory(); for (const x of [String(new Date().getFullYear()), '허가증', '가람산업(주)']) d = await d.getDirectoryHandle(x); return true; } catch (e) { return false; } });
  await T.make(p, f, { stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-05', '#2': 'MAMO-2026-06' } }); await T.quick(f, '#1', '황화수소', '1.2'); await p.waitForTimeout(2500); await T.idle(f); await put('가람산업(주)');
  // 두 배출구 모두 성적서 초안까지 공유 폴더에 올라간 상태에서
  await T.quick(f, '#2', '황화수소', '2.5'); await f.evaluate(() => rdUse('#1')); await T.idle(f); await f.evaluate(() => rdSetStep('rep')); const w = await T.rep(p), drafts = () => w.evaluate(() => Object.values(window.__sgsTest.reports()).map(x => x.stackCode).sort().join());
  const files = async () => p.evaluate(async () => { let n = 0; const w = async d => { for await (const [k, x] of d.entries()) { if (x.kind === 'directory') await w(x); else if (/^성적서_.*\.json$/.test(k)) n++; } }; await w(await navigator.storage.getDirectory()); return n; }); for (let i = 0; i < 60 && ((await drafts()) !== '#1,#2' || (await files()) < 2); i++) await p.waitForTimeout(500); const dr0 = [await drafts(), await files()];
  await T.go(p, '#'); await p.waitForSelector('#fwMain .fw-row');
  const del = async n => { const row = p.locator('#fwMain .fw-row').filter({ hasText: n }).first(); await row.click(); await p.waitForTimeout(500); await p.locator('#fwFoot [data-fw-do="del"]').click(); for (let i = 0; i < 40 && (await T.dirs(p)).some(x => x.includes(n)); i++) await p.waitForTimeout(500); };
  await del('가람산업(주) #1'); const ask = T.dialogs.at(-1); R.chk(/넣은 값과 발급 전 성적서 초안도 함께 지워집니다/.test(ask) && /남깁니다/.test(ask), '① 넣은 값과 초안도 지워진다고 알리고, 다른 배출구가 남으므로 허가증은 둔다고 알림', ask);
  await T.go(p, '#work'); await p.waitForTimeout(9000); const dr1 = [await drafts(), await files()]; R.chk(dr0.join() === '#1,#2,2' && dr1.join() === '#2,1', '①-2 지운 배출구의 성적서 초안도 되살아나지 않음', [dr0, dr1]); await T.go(p, '#'); await p.waitForTimeout(5000); let d = await T.dirs(p), r = await f.evaluate(() => [RD && RD.stacks, RD && Object.keys(RD.jobs)]);
  R.chk(d.join() === '06. 가람산업(주) #2' && JSON.stringify(r) === '[["#2"],["#2"]]' && await has(), '② 14초 뒤에도 되살아나지 않고, 남은 배출구는 그대로', [d, r]);
  // 복사해 둔 폴더만 지우면 쓰던 폴더와 진행 값은 그대로
  await p.evaluate(async () => { const r = await (await navigator.storage.getDirectory()).getDirectoryHandle(String(new Date().getFullYear())); const cp = async (a, b) => { for await (const [n, x] of a.entries()) { if (x.kind === 'directory') await cp(x, await b.getDirectoryHandle(n, { create: true })); else { const w = await (await b.getFileHandle(n, { create: true })).createWritable(); await w.write(await x.getFile()); await w.close(); } } }; await cp(await r.getDirectoryHandle('06. 가람산업(주) #2'), await r.getDirectoryHandle('06. 가람산업(주) #2 복사본', { create: true })); await (await LVShare.ready(false)).rescan(); await fwLoad(); });
  await del('복사본'); await p.waitForTimeout(2500); R.chk((await T.dirs(p)).join() === '06. 가람산업(주) #2' && await f.evaluate(() => !!RD && RD.stacks.join() === '#2'), '②-2 복사본만 지우면 쓰던 폴더와 진행 값은 그대로', await T.dirs(p));
  await del('가람산업(주) #2'); const ask2 = T.dialogs.at(-1); R.chk(/허가증도 함께 지워집니다/.test(ask2), '③ 마지막 배출구면 허가증도 지운다고 알림', ask2);
  await p.waitForTimeout(12000); d = await T.dirs(p); R.chk(!d.length && !(await has()) && await f.evaluate(() => !RD), '④ 측정도 허가증도 남지 않음', [d, await has()]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
