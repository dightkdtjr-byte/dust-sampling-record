// 채취를 먼저 나가고 성적서 번호는 나중에 정해지는 흐름: 어디서 번호를 넣거나 고쳐도 기본정보·측정 폴더·성적서가 같은 번호
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('repno_late'), shot = process.argv[3]; try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), it = (name, l, masterId) => ({ name, unit: 'ppm', limits: [l], masterId });
  const P = (id, site, st) => ({ id, site, permitNo: '1', periods: [], stacks: st.map(code => ({ code, items: [it('염화수소', '3', 'hcl'), it('황화수소', '5', 'h2s')] })) });
  await T.make(p, f, { P: P('a', '가람산업(주)', ['#1', '#2']), stacks: ['#1', '#2'], repno: {} }); await T.idle(f);
  const wait = async (fn, ms = 40000) => { let v; for (let t = 0; t < ms; t += 500) { v = await fn(); if (v && v.ok) return v; await p.waitForTimeout(500); } return v || {}; };
  const reps = async () => (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => ({ id: x.id, st: x.stackCode, no: x.issueNo, sp: x.splitPart || 0, round: x.labRound }))), no = async st => ((await reps()).filter(x => x.st === st).map(x => x.no).sort().join());
  const inf = c => f.evaluate(c => (c === RD.cur ? info : RD.jobs[c].info).repno, c), dirs = () => T.dirs(p), has = async re => (await dirs()).some(x => re.test(x));
  const file = (parts, o) => p.evaluate(async ([parts, o]) => { let d = await navigator.storage.getDirectory(); const n = parts.pop(); for (const x of parts) d = await d.getDirectoryHandle(x); if (o === null) return d.removeEntry(n).catch(() => {}); if (o) { const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(JSON.stringify(o)); await w.close(); return; } try { return JSON.parse(await (await (await d.getFileHandle(n)).getFile()).text()); } catch (e) { return null; } }, [parts, o]);
  const toRep = async code => { await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(1000); await f.click(`.rp-st [data-rd-use="${code}"]`).catch(() => {}); await wait(async () => ({ ok: await (await T.rep(p)).evaluate(c => (document.querySelector('#f-stack') || {}).value === c, code) })); };
  await T.quick(f, '#1', '염화수소', '1.2'); await T.quick(f, '#2', '염화수소', '2.5'); await T.idle(f);
  // ① 번호 없이 성적서를 저장
  await toRep('#1'); await (await T.rep(p)).click('#btnSave'); await p.waitForTimeout(4500); const n0 = await no('#1'), i0 = await inf('#1'); R.chk(!n0 && !i0, '① 번호 없이 저장: 멋대로 번호를 붙이지 않고 빈칸 그대로', [n0, i0]);
  const msg = []; p.on('dialog', d => msg.push(d.message())); await (await T.rep(p)).click('#btnIssue'); await p.waitForTimeout(800); R.chk([...msg, ...T.dialogs.map(String)].some(x => /(발급번호|성적서 번호)를 넣지 않음/.test(x)), '① 번호 없이 발급하려 하면 물음', [msg, T.dialogs]);
  if (await (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).some(x => x.issued))) { await (await T.rep(p)).click('#btnIssue'); await p.waitForTimeout(800); }
  const n1 = await no('#1');
  // ② 나중에 기본정보에 번호를 침 (만들기를 누르지 않고 칸에 그대로 있음)
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(700); await f.click('.ri-st [data-rd-use="#1"]').catch(() => {}); await f.waitForFunction(() => RD.cur === '#1' && !document.documentElement.inert); await f.click('#ip-repno'); await p.keyboard.press('Control+A'); await p.keyboard.type('MAMO-2026-4', { delay: 40 }); await p.waitForTimeout(6000); R.chk(!await has(/^04\. /) && await no('#1') === n1, '② 치다가 멈춰도 덜 친 번호로 바뀌지 않음', [await dirs(), await no('#1'), n0, await f.evaluate(() => [rdNoBusy(), document.hasFocus(), document.activeElement.id, (document.querySelector('#ip-repno') || {}).value, ((document.querySelector('#ip-repno') || {}).dataset || {}).was])]); await p.keyboard.type('1'); await p.keyboard.press('Tab');
  let v = await wait(async () => { const d = await dirs(), n = await no('#1'); return { ok: d.some(x => /^41\. .*#1$/.test(x)) && n === 'MAMO-2026-41', d, n }; }); R.chk(v.ok && v.d.length === 2, '② 기본정보에 번호를 넣으면 폴더와 이미 저장한 성적서도 41번', v);
  // ③ 성적서에서 번호를 고침
  await toRep('#1'); { const r = await T.rep(p); await r.fill('#f-issueNo', 'MAMO-2026-52'); await r.press('#f-issueNo', 'Tab'); }
  v = await wait(async () => { const d = await dirs(), i = await inf('#1'), n = await no('#1'); return { ok: d.length === 2 && d.some(x => /^52\. .*#1$/.test(x)) && i === 'MAMO-2026-52' && n === 'MAMO-2026-52', d, i, n }; }); R.chk(v.ok && v.d.length === 2, '③ 성적서에서 고치면 기본정보와 폴더도 52번', v);
  await p.waitForTimeout(7000); R.chk(await no('#1') === 'MAMO-2026-52' && await inf('#1') === 'MAMO-2026-52', '③ 옛 번호로 되돌아가지 않음', [await no('#1'), await inf('#1')]);
  // ④ 이 PC에 남은 옛 성적서 사본에 새 번호만 붙여 다른 PC가 고친 성적서를 덮지 않음
  const day = await f.evaluate(() => rdRoundDate().replace(/ 회차$/, '')), rp = ['_프로그램용', '회차', `가람산업(주) ${day} 회차`, '성적서', '_프로그램용', '성적서_#1.json'], q = await file(rp.slice());
  await p.evaluate(() => { window.__hold = repSyncBusy; repSyncBusy = true; }); q.report.memo = '다른 PC에서 고침'; q.report.issueNo = q.report.lvIssue = 'MAMO-2026-58'; q.report.lvAt = q.report.updatedAt = new Date(Date.now() + 1000).toISOString(); await file(rp.slice(), q);
  await f.evaluate(at => { info.repno = 'MAMO-2026-58'; info.repnoAt = at; saveInfo(); rdStash(); rdSave(); }, q.report.lvAt); await p.evaluate(() => { repSyncBusy = false; });
  v = await wait(async () => { const x = (await (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).filter(x => x.stackCode === '#1').map(x => [x.issueNo, x.memo])))[0]; return { ok: x && x[0] === 'MAMO-2026-58' && x[1] === '다른 PC에서 고침', x }; }, 20000); await p.waitForTimeout(4000); const q2 = await file(rp.slice()); R.chk(v.ok && q2.report.memo === '다른 PC에서 고침', '④ 다른 PC가 고친 내용이 남고 번호도 58', [v, q2.report.memo, q2.report.issueNo]);
  // ⑤ 발급한 성적서가 있는데 기본정보가 다른 번호: 발급한 번호로 맞춤
  await (await T.rep(p)).evaluate(async () => { const x = Object.values(window.__sgsTest.reports()).find(x => x.stackCode === '#1'); await window.__sgsTest.toggleIssued(x.id); }); await f.evaluate(() => { info.repno = 'MAMO-2026-90'; info.repnoAt = new Date(Date.now() + 5000).toISOString(); saveInfo(); rdStash(); rdSave(); });
  v = await wait(async () => { const i = await inf('#1'), d = await dirs(); return { ok: i === 'MAMO-2026-58' && d.some(x => /^58\. .*#1$/.test(x)), i, d }; }); await p.waitForTimeout(3500); R.chk(v.ok && await no('#1') === 'MAMO-2026-58' && await inf('#1') === 'MAMO-2026-58', '⑤ 발급한 번호가 기준', [v, await no('#1')]);
  console.log('dialogs', T.dialogs, 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
