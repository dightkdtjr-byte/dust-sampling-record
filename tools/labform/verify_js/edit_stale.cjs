// 「수정하기」: 다른 PC가 나중에 고쳐 발급한 성적서를 예전 사본으로 덮지 않음 · 나눠 발급한 성적서는 자동으로 풀지 않음
//   node verify_js/edit_stale.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('edit_stale'); try {
  let p = await T.newPage(true); const w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); let f = await T.lf(p); await T.make(p, f, { stacks: ['#1'], repno: { '#1': 'MAMO-2026-51' }, sample: '2026-12-22' }); for (const n of ['황화수소', '염화수소', '암모니아']) await T.quick(f, '#1', n, '1.4'); await w(2000); await T.idle(f);
  const till = async (g, n = 80) => { for (let i = 0; i < n; i++) { if (await g().catch(() => false)) return true; await w(500); } return false; }, reps = r => r.evaluate(() => Object.values(window.__inboxState().reports).map(x => ({ id: x.id, req: x.requestNo || '', iss: !!x.issued, part: x.splitPart || '' })));
  await f.evaluate(() => rdSetStep('rep')); let r = await T.rep(p); await till(async () => (await reps(r)).length && await p.evaluate(() => document.body.classList.contains('rept'))); await w(3000); await r.click('#btnIssue');
  const js = fn => p.evaluate(async fn => { const out = []; const walk = async (d, pre) => { for await (const [n, x] of d.entries()) { if (x.kind === 'directory') await walk(x, pre + n + '/'); else if (/^성적서_.*\.json$/.test(n)) { const j = JSON.parse(await (await x.getFile()).text()); if (fn) { (0, eval)('(' + fn + ')')(j); const o = await x.createWritable(); await o.write(JSON.stringify(j)); await o.close(); } out.push({ n, req: j.report.requestNo || '', iss: !!j.report.issued }); } } }; await walk(await navigator.storage.getDirectory(), ''); return out; }, fn && String(fn));
  await till(async () => (await js()).some(x => x.iss)); await w(4000);
  // 이 PC를 끈 사이 다른 PC가 의뢰문서 번호를 고쳐 다시 발급
  await p.close(); p = await T.ctx.newPage(); await p.route('**/__b', q => q.fulfill({ contentType: 'text/html', body: '<title>.</title>' })); await p.goto(T.url + '__b'); await js(j => { j.report.requestNo = '대기총량과-777'; j.report.updatedAt = new Date(Date.now() + 1000).toISOString(); }); await p.close();
  p = await T.newPage(); await w(2000); const pick = async () => { await T.go(p, '#'); await w(1000); await p.evaluate(async () => { FW.site = ''; FW.path = ['2026']; FW.dsel = null; FW.file = null; await fwLoad(); }); await w(800); await p.locator('#fwMain .fw-row').filter({ hasText: '51. 가람산업' }).first().click(); return till(() => p.evaluate(() => /수정하기/.test((document.querySelector('#fwPv .fp-go') || {}).innerText || '')), 40); };
  R.chk(await pick(), '0. 발급완료한 측정'); await p.click('#fwPv .fp-go'); r = await T.rep(p); const ok = await till(async () => (await reps(r)).every(x => !x.iss), 80); await w(6000);
  R.chk(ok && (await reps(r))[0].req === '대기총량과-777' && (await js())[0].req === '대기총량과-777' && !(await js())[0].iss, '1. 다른 PC가 고친 값을 받은 뒤에 풀림 (예전 사본으로 덮지 않음)', [await reps(r), await js()]);
  // 나눠 발급: -1, -2 모두 발급완료 → 자동으로 풀지 않고 알림
  await p.evaluate(() => { window.__t = []; const t0 = window.toast; window.toast = t => { window.__t.push(t); return t0(t); }; });
  const rr = await r.evaluate(async () => { const a = Object.values(window.__inboxState().reports)[0], put = []; for (const k of [1, 2]) { const b = JSON.parse(JSON.stringify(a)); if (k === 2) b.id = 'zz2'; b.splitBase = a.issueNo; b.splitPart = k; b.issueNo = a.issueNo + '-' + k; b.issued = true; b.issuedAt = '2026-12-31'; b.updatedAt = new Date(Date.now() + 5000).toISOString(); put.push(await window.__lvPutReport({ report: b, permit: null })); } return [put, await window.__lvReopen(a.labRound, '#1'), Object.values(window.__inboxState().reports).map(x => !!x.issued)]; });
  R.chk(rr[1].have === 2 && rr[1].n === 0 && rr[2].every(Boolean), '2. 나눠 발급한 성적서는 자동으로 풀지 않음', rr);
  R.chk(!T.errs.length, '3. 화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '시험이 끝까지 가지 못함', String(e.stack || e).slice(0, 600)); } R.done(); await T.close(); })();
