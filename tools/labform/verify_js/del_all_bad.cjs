// 전체 삭제가 잘못될 수 있는 때: 드라이브가 끊김(누르는 순간 · 도중) → 지우지 못한 것을 지웠다고 하지 않고 이 PC 것도 그대로 · 엑셀이 열려 있어 일부가 남음 → 다시 누르면 지워짐 · 물어본 뒤 넣은 허가증은 둠
//   node verify_js/del_all_bad.cjs <LABVAULT.html>
const H = require('./_flow.cjs'), WL = require('./_wipe.cjs'), GA = '가람산업(주)', GY = '견본산업(주)';
(async () => { const T = await H.start(), R = H.report('del_all_bad'); try {
  const p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); const X = await WL.tools(T, p);
  const mk = async (site, day) => { await T.go(p, '#work'); await w(700); await T.make(p, X.f, { P: H.PERMIT(site), stacks: ['#1'], repno: {}, sample: day }); await X.quick('#1', '황화수소', '1.4'); await w(1500); await T.idle(X.f); };
  const put = (site, name) => p.evaluate(async ([site, name]) => { let d = await navigator.storage.getDirectory(); for (const x of ['2026', '허가증', site]) d = await d.getDirectoryHandle(x, { create: true }); const o = await (await d.getFileHandle(name, { create: true })).createWritable(); await o.write('x'); await o.close(); }, [site, name]);
  await mk(GA, '2026-12-10'); await mk(GY, '2026-12-22'); await X.f.evaluate(() => rdSetStep('rep')); const rw = await T.rep(p), reps = () => rw.evaluate(() => Object.keys(window.__inboxState().reports).length); await X.till(reps, 60); await w(4000); await put(GA, '허가증.pdf'); await put(GY, '허가증.pdf');
  // 드라이브 끊김 흉내: 공유 폴더를 읽거나 지우는 일이 모두 실패
  await p.evaluate(() => { const P = FileSystemDirectoryHandle.prototype; window.__off = false; window.__lock = ''; window.__left = -1; const E = P.entries, G = P.getDirectoryHandle, D = P.removeEntry, bad = () => new DOMException('끊김', 'NotFoundError');
    P.entries = function () { if (window.__off) throw bad(); return E.call(this); }; P.getDirectoryHandle = function (...a) { return window.__off ? Promise.reject(bad()) : G.apply(this, a); };
    P.removeEntry = async function (n, o) { if (window.__off) throw bad(); if (window.__lock && n === window.__lock) throw new DOMException('열려 있음', 'NoModificationAllowedError'); const r = await D.call(this, n, o); if (window.__left > 0 && --window.__left === 0) window.__off = true; return r; };
    window.__toasts = []; const t0 = window.toast; try { window.toast = t => { window.__toasts.push(t); return t0(t); }; } catch (e) {} });
  const open = async () => { await T.go(p, '#set'); await w(700); await p.locator('[data-wipe]').click(); await p.waitForSelector('#wipeQ[open]', { timeout: 60000 }); await p.fill('#wipeQ input', '전체 삭제'); };
  const go = async () => { await p.evaluate(() => { window.__toasts.length = 0; document.querySelector('#wipeQ .wq-go').click(); }); await w(300); await p.waitForFunction(() => !LVShare.busyOn() && window.__toasts.length, null, { timeout: 90000 }); await w(800); return p.evaluate(() => window.__toasts.join(' / ')); };
  const n0 = await reps(), rd = () => X.f.evaluate(() => !!RD);
  await open(); await p.evaluate(() => { window.__off = true; }); let t = await go(); await p.evaluate(() => { window.__off = false; });
  R.chk(/아무것도 지우지 않았습니다/.test(t) && (await T.dirs(p)).length === 2 && await reps() === n0 && n0 > 0 && await rd(), '1. 누르는 순간 드라이브가 끊기면 아무것도 안 지우고 그렇게 알림', [t, await T.dirs(p), n0, await reps()]);
  await open(); await p.evaluate(() => { window.__left = 1; }); t = await go(); await p.evaluate(() => { window.__off = false; window.__left = -1; }); await w(500);
  R.chk(!/모두 삭제/.test(t) && await rd() && await reps() === n0, '2. 도중에 끊기면 「모두 삭제했습니다」라고 하지 않고 이 PC 것도 그대로', [t, await T.dirs(p)]);
  const left = (await T.dirs(p)).length; await open(); R.chk(left === 2 && /측정 2개/.test(await p.evaluate(() => document.querySelector('#wipeQ').innerText.replace(/\s+/g, ' '))), '3. 끊겨서 남은 측정은 다시 셈에 들어감', left);
  await p.evaluate(() => { window.__lock = '시험기록부'; }); t = await go(); await p.evaluate(() => { window.__lock = ''; }); R.chk(/지우지 못한 측정 2개/.test(t) && await rd(), '4. 엑셀이 열려 있으면 몇 개가 남았는지 알림', t);
  await put(GA, '허가증.pdf'); await open(); await put(GA, '새 허가증.pdf'); t = await go(); const tr = await T.tree(p, 3); R.chk(/모두 삭제/.test(t) && !(await T.dirs(p)).length && !await rd() && !await reps(), '5. 엑셀을 닫고 다시 누르면 모두 지워짐', [t, tr]);
  R.chk(tr.some(x => /허가증\/가람산업\(주\)\/새 허가증\.pdf$/.test(x)) && !tr.some(x => /허가증\/견본산업/.test(x)), '6. 물어본 뒤에 새로 넣은 허가증은 둠', tr.filter(x => /허가증/.test(x)));
  R.chk(!T.errs.length, '7. 화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '시험이 끝까지 가지 못함', String(e.stack || e).slice(0, 600)); } R.done(); await T.close(); })();
