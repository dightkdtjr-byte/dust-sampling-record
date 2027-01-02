// 이틀 나간 측정 (첫날 중금속, 둘째 날 수은): 엑셀의 시험기한과 성적서·달력의 발급기한을 물질마다 제 채취일부터 셈
//   node verify_js/due_item.cjs <LABVAULT.html>
const H = require('./_flow.cjs'); const D1 = '2026-12-10', D2 = '2026-12-14';
(async () => { const T = await H.start(), R = H.report('due_item'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), it = (name, unit, l, masterId) => ({ name, unit, limits: [l], masterId });
  await T.make(p, f, { P: { id: 'a', site: '가람산업(주)', permitNo: '1', periods: [], stacks: ['#1', '#2'].map(code => ({ code, items: [it('납화합물', 'mg/Sm³', '0.2', 'pb'), it('수은화합물', 'mg/Sm³', '0.1', 'hg')] })) }, stacks: ['#1'], repno: {}, sample: D1 }); await T.idle(f);
  const wait = async (fn, ms = 25000) => { let v; for (let t = 0; t < ms; t += 500) { v = await fn().catch(e => ({ e: String(e).slice(0, 200) })); if (v && v.ok) return v; await p.waitForTimeout(500); } return v || {}; };
  const day = async (re, v) => { const n = await f.evaluate(re => FILE_LIST.find(x => x.includes(re)), re); await f.fill(`[data-rd-when="#1|${n}|0"]`, v); await p.waitForTimeout(1500); await T.idle(f); };
  const rw = await T.rep(p), due = (d, id) => rw.evaluate(([d, id]) => { const m = SGS.DEFAULT_MASTER.find(x => x.id === id); return SGS.addWorkdays(d, +m.testDays + 2, SGS.DEFAULT_HOLIDAYS); }, [d, id]), days = id => rw.evaluate(id => +SGS.DEFAULT_MASTER.find(x => x.id === id).testDays, id);
  const A = await due(D1, 'pb'), B = await due(D2, 'hg'), A2 = await due(D1, 'hg'), all1 = [A, A2].sort()[1], want = [A, B].sort()[1];
  await f.evaluate(() => rdSetStep('in')); await f.waitForSelector('.rv-when'); await day('수은', D2);
  // 엑셀: 시험기한 식(WORKDAY)이 보는 인수일
  const xl = re => f.evaluate(async re => { const F = FILE_LIST.find(x => x.includes(re)), r = await lvForm(null, '#1', withJob('#1', () => outDir(F))), z = await JSZip.loadAsync(r.bytes), o = []; for (const n of Object.keys(z.files).filter(k => /worksheets\/sheet\d+\.xml$/.test(k))) { const d = new DOMParser().parseFromString(await z.file(n).async('string'), 'text/xml'), C = {}; for (const c of d.getElementsByTagName('c')) C[c.getAttribute('r')] = c; for (const c of Object.values(C)) { const x = c.getElementsByTagName('f')[0]; if (x && /WORKDAY\(D6/.test(x.textContent)) { const g = e => e && e.getElementsByTagName('v')[0] ? new Date(Date.UTC(1899, 11, 30) + e.getElementsByTagName('v')[0].textContent * 864e5).toISOString().slice(0, 10) : ''; o.push([g(C.D6), g(c)]); } } } return o; }, re);
  const wd = (d, id) => rw.evaluate(([d, id]) => SGS.addWorkdays(d, +SGS.DEFAULT_MASTER.find(x => x.id === id).testDays, SGS.DEFAULT_HOLIDAYS), [d, id]), X = [await xl('중금속'), await xl('수은')], W = [await wd(D1, 'pb'), await wd(D2, 'hg')];
  R.chk(X[0].length > 0 && X[0].every(x => x[0] === D1 && x[1] === W[0]), '1. 중금속 엑셀: 첫날 기준', [X[0].slice(0, 2), W[0]]); R.chk(X[1].length > 0 && X[1].every(x => x[0] === D2 && x[1] === W[1]), '2. 수은 엑셀: 둘째 날 기준', [X[1], W[1]]);
  R.chk(want !== all1, '(첫날만 보면 다른 날이 나오는 견본)', [A, A2, B, await days('pb'), await days('hg')]);
  // 결과 전: 달력
  await wait(async () => ({ ok: await f.evaluate(async () => { const j = await LVShare.readJSON(await LVShare.getDir(), [...SHV.path, LVShare.P], '측정.json'); return !!(j && j.idays && j.idays.hg); }) }));
  await p.evaluate(() => { location.hash = '#cal=2026-12'; }); const cal = () => p.evaluate(() => { const o = calList().find(x => x.stack === '#1'); return o ? o.due : ''; }); let v = await wait(async () => { const d = await cal(); return { ok: d === want, d }; }); R.chk(v.ok, '3. 성적서 전에도 달력의 발급기한이 물질마다의 채취일로', [v.d, want]);
  // 결과 뒤: 성적서
  await T.go(p, '#work'); await T.quick(f, '#1', '납', '0.01'); await T.quick(f, '#1', '수은', '0.001'); await f.evaluate(() => rdSetStep('rep')); const rep = () => rw.evaluate(() => { const x = Object.values(window.__inboxState().reports)[0]; return x ? [SGS.computeDeadlines(x, SGS.DEFAULT_MASTER, {}).deadline, x.deadline, x.pages[0].itemDays || null] : []; });
  v = await wait(async () => { const x = await rep(); return { ok: x[0] === want && x[1] === want, x }; }); R.chk(v.ok, '4. 성적서 발급기한: 가장 늦은 물질 기준', [v.x, want]);
  const txt = await wait(async () => { const t = await rw.evaluate(() => { const e = document.querySelector('#deadlineBox'); return e ? e.textContent.replace(/\s+/g, ' ') : ''; }); return { ok: /26\. 12\. 14\./.test(t) && /수은/.test(t), t }; }); R.chk(txt.ok, '5. 어느 물질과 어느 날 기준인지 보임', txt.t);
  if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT });
  // 수은도 첫날로 고치면 되돌아감
  await f.evaluate(() => rdSetStep('in')); await day('수은', D1); await f.evaluate(() => rdSetStep('rep')); v = await wait(async () => { const x = await rep(); return { ok: x[0] === all1 && !x[2], x }; }); R.chk(v.ok, '6. 같은 날로 고치면 첫날 기준으로', [v.x, all1]);
  R.chk(!T.errs.length, '7. 화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '시험이 끝까지 가지 못함', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
