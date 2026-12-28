// 기본정보에는 「방문일」, 채취일·시작·종료는 시료채취 단계: 채취기록부를 넣으면 날마다 저절로, 손으로도 고침
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs');
(async () => { const T = await H.start(), R = H.report('when_step'), shot = process.argv[3]; try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), it = (name, l, masterId) => ({ name, unit: 'ppm', limits: [l], masterId });
  await T.make(p, f, { P: { id: 'a', site: '가람산업(주)', permitNo: '1', periods: [], stacks: ['#1', '#2'].map(code => ({ code, items: [it('황화수소', '5', 'h2s'), it('암모니아', '20', 'nh3')] })) }, stacks: ['#1', '#2'], repno: {} }); await T.idle(f);
  const wait = async (fn, ms = 30000) => { let v; for (let t = 0; t < ms; t += 500) { v = await fn(); if (v && v.ok) return v; await p.waitForTimeout(500); } return v || {}; };
  const W = c => f.evaluate(c => { const s = document.querySelector(`[data-rd-o="${c}"]`), g = k => (s.querySelector(`[data-rd-when="${c}|${k}"]`) || {}).value; return { d: g('sample'), a: g('t1'), b: g('t2'), more: [...s.querySelectorAll('.rv-when .more')].map(x => x.innerText.replace(/\s+/g, ' ').trim()), rows: [...s.querySelectorAll('.rv-tm')].map(x => x.innerText) }; }, c);
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(500); const lab = await f.evaluate(() => document.querySelector('label[for="ip-sample"]').textContent); R.chk(lab === '방문일', '기본정보에는 방문일', lab);
  if (shot) await p.screenshot({ path: shot + '_info.png' });
  await f.evaluate(() => rdSetStep('in')); await f.waitForSelector('.rv-when'); const w0 = await W('#1'), today = await f.evaluate(() => info.sample); R.chk(w0.d === today && !w0.a && !w0.more.length, '처음에는 방문일이 채취일', w0);
  const D1 = '2026-12-10', D2 = '2026-12-11', B = SP.make(D1)('e.xlsx');
  await f.evaluate(async b64 => { if (RD.cur !== '#1') await rdUse('#1'); const s = atob(b64), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); const dt = new DataTransfer(); dt.items.add(new File([u], 'e.xlsx')); const el = document.querySelector('[data-rd-o="#1"] .rv-spd'); el.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt })); }, B);
  await f.waitForSelector('#spApply', { timeout: 20000 }).then(() => f.click('#spApply')).catch(() => {}); await T.idle(f);
  let v = await wait(async () => { const w = await W('#1').catch(() => ({})); return { ok: w.d === D1 && w.a === '10:20' && w.b === '10:40' && w.more.length === 1, w }; }); R.chk(v.ok && v.w.more[0].includes(D2) && /14:00 ~ 14:50/.test(v.w.more[0]), '채취기록부의 날짜·시각이 날마다 저절로 들어감', v.w);
  R.chk(v.w.rows.some(x => /10:20~10:40/.test(x)) && v.w.rows.some(x => /14:00~14:20/.test(x)), '항목마다 채취 시각', v.w.rows);
  if (shot) { await p.waitForTimeout(3000); await p.screenshot({ path: shot + '_when.png' }); }
  const kept = await f.evaluate(() => { const E = cleanEntry(JSON.parse(JSON.stringify(entry))); return [E.job.files[0].times.length, info.dayHand || '']; }); R.chk(kept[0] === 3 && !kept[1], '저장해도 시각이 남음', kept);
  // 손으로 고침 → 채취기록부를 또 넣어도 그대로
  await f.fill('[data-rd-when="#1|sample"]', '2026-12-09'); await f.fill('[data-rd-when="#1|t1"]', '09:15'); await p.waitForTimeout(1500);
  v = { w: await W('#1'), i: await f.evaluate(() => [info.sample, info.t1, info.dayHand]) }; R.chk(v.i[0] === '2026-12-09' && v.i[1] === '09:15' && v.w.d === '2026-12-09' && v.w.a === '09:15' && v.w.b === '10:40' && v.w.more.length === 1, '손으로 고친 채취일·시각', v);
  await f.fill('[data-rd-when="#2|sample"]', '2026-12-08'); for (let q = 0; q < 12; q++) { v = await f.evaluate(() => ['#1', '#2'].map(c => withJob(c, () => info.sample))); if (process.env.DBG) console.log(q, v, await f.evaluate(() => [RD.cur, document.querySelector('[data-rd-when="#2|sample"]').value, document.documentElement.inert])); if (v[1] === '2026-12-08') break; await p.waitForTimeout(1000); } R.chk(v[0] === '2026-12-09' && v[1] === '2026-12-08', '배출구마다 따로', v);
  await T.idle(f); await f.evaluate(() => rdUse('#1')); await p.waitForTimeout(5000); await T.idle(f); v = await f.evaluate(async () => { const j = await LVShare.readJSON(await LVShare.getDir(), [...SHV.path, LVShare.P], '측정.json'); return [j.info.sample, j.info.t1]; }); R.chk(v[0] === '2026-12-09' && v[1] === '09:15', '공유 폴더에도 저장', v);
  if (T.errs.length) R.chk(false, '오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
