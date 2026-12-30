// 넣지 않은 결과는 성적서에 가지 않음(로우데이터 없는 기록부) · 이틀 채취는 첫날 값과 성적서 두 줄 · 성적서에서 고친 채취일 · 값을 넣은 뒤 제외한 항목
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs'), shot = process.argv[3];
(async () => { const T = await H.start(), R = H.report('flow_truth'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), D1 = '2026-12-10', D2 = '2026-12-11';
  await T.make(p, f, { P: H.PERMIT(), stacks: ['#1'], repno: {} });
  const wait = async (fn, ms = 25000) => { let v; for (let t = 0; t < ms; t += 500) { v = await fn(); if (v && v.ok) return v; await p.waitForTimeout(500); } return v || {}; };
  const drop = async b => { await f.evaluate(b64 => { const dt = new DataTransfer(); dt.items.add(new File([Uint8Array.from(atob(b64), c => c.charCodeAt(0))], 'e.xlsx')); document.querySelector('[data-rd-o="#1"] .rv-spd').dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt })); }, b);
    for (let i = 0, was = await f.evaluate(() => JSON.stringify(entry.job || null)); i < 80 && await f.evaluate(w => JSON.stringify(entry.job || null) === w, was); i++) { const b = await f.$('#spApply:not([disabled])'); if (b) await b.click(); await p.waitForTimeout(250); } await p.waitForTimeout(1500);   /* 고를 것이 없으면 확인 창 없이 바로 들어감 */ await T.idle(f); };
  // 1. 염화수소: 채취 값만 있고 로우데이터가 없음 → 계산은 양식 예시 자료로 되지만 결과가 아님
  const HCL = '시험기록부_염화수소.xlsx', H2S = '시험기록부_황화수소.xlsx';
  await f.evaluate(F => { const w = wbOf(F); w.on = true; const s = (ENTRY[F].slots[0] || {}).id || 'main', x = v => ({ v, f: 'x', r: 'x' }); entry.samp[F] = { [s]: { volL: x(40), temp: x(21), baro: x(760), gauge: x(5), dH: x(5) } }; saveEntry(); render(); }, HCL);
  let v = await f.evaluate(async F => { await calcNow(F); const row = ENTRY[F].results[0].row, c = calcOf(F); return { st: c && c.rows[0].st, why: c && c.rows[0].why, d: c && c.rows[0].d, send: sendRows().filter(r => r.f === F).map(r => [r.ok, r.why, r.value]), n: sendCount(), lack: rawLack(F, row) }; }, HCL);
  R.chk(v.st === 'need' && v.why === '로우데이터 없음' && v.d === '' && v.send.length === 1 && !v.send[0][0] && /로우데이터/.test(v.send[0][1]) && v.send[0][2] === '' && v.n === 0, '1. 로우데이터를 안 넣은 염화수소는 결과가 없고 성적서로도 안 감', v);
  await T.quick(f, '#1', '염화수소', '0.52'); v = await f.evaluate(F => sendRows().filter(r => r.f === F).map(r => [r.ok, r.text]), HCL); R.chk(v.length === 1 && v[0][0], '2. 최종값을 바로 넣으면 감', v);
  // 3. 이틀 채취: 첫날 날짜와 첫날 채취량이 함께
  const mk = SP.make(D1); await drop(mk('e.xlsx')); await f.waitForFunction(() => ((entry.job || {}).files || []).length > 0, null, { timeout: 30000 });
  const samp = () => f.evaluate(F => { const s = Object.values(entry.samp[F] || {})[0] || {}; return [s.date && s.date.v, whenDay(F), whenDays(F).join(), Object.keys((entry.wb[F] || {}).alt || {}).join()]; }, H2S), a0 = await samp();
  await f.evaluate(F => { const s = Object.values(entry.samp[F])[0]; s.volL = Object.assign({ f: 'x', r: 'x' }, s.volL, { v: 77 }); saveEntry(); }, H2S);
  await drop(mk('f.xlsx')); v = await samp(); const vol = () => f.evaluate(F => (Object.values(entry.samp[F])[0].volL || {}).v, H2S), v1 = await vol();
  R.chk(a0[0] === D1 && v[0] === D1 && v[1] === D1 && v[2] === `${D1},${D2}` && v[3] === D2 && v1 === 77, '3. 둘째 날 채취기록부를 넣어도 시험기록부 날짜와 채취량은 첫날 것', [a0, v, v1]);
  const cl = await f.evaluate(F => { const e = cleanEntry(JSON.parse(JSON.stringify(entry))); return Object.keys((e.wb[F] || {}).alt || {}).join(); }, H2S); R.chk(cl === D2, '3. 저장했다 읽어도 둘째 날 값이 남음', cl);
  // 4. 성적서: 두 날 두 줄
  await T.quick(f, '#1', '먼지', '3.1'); await f.evaluate(() => rdSetStep('rep')); const w = await T.rep(p);
  const rp = () => w.evaluate(() => { const x = Object.values(window.__sgsTest.reports()).find(x => x.stackCode === '#1'); return x ? { d: x.pages[0].sampleDate, ds: x.pages[0].sampleDays || [], t: SGS.daysText(x.pages[0]), n: x.pages.length } : {}; });
  const days = await f.evaluate(() => jobDates()); v = await wait(async () => { const x = await rp(); return { ok: x.ds && x.ds.length === days.length && x.d === days[0], x }; });
  R.chk(v.ok && days.join() === `${D1},${D2}` && v.x.t.startsWith('26. 12. 10.') && v.x.t.includes('26. 12. 11.') && v.x.t.includes('\n'), '4. 성적서 시료채취일에 채취한 날이 모두, 두 줄로', [days, v.x]);
  await p.waitForTimeout(2500); if (shot) await p.screenshot({ path: shot + '_rep.png' });
  const inp = await w.locator('[data-sdx]').count(); R.chk(inp === days.length - 1, '4. 성적서 화면에도 날마다 칸', inp);
  // 5. 성적서에서 첫날을 고치면 시험기록부도 그날로 바뀌고 날이 늘지 않음
  const N1 = '2026-12-08', sd = w.locator('[data-pk="sampleDate"]').first(); await sd.fill(N1); await sd.press('Tab'); await p.waitForTimeout(600); await w.click('#btnSave');
  v = await wait(async () => { const d = await f.evaluate(() => jobDates()); return { ok: d[0] === N1, d }; }, 40000); await p.waitForTimeout(6000); const s5 = await samp(), d5 = await f.evaluate(() => jobDates());
  R.chk(v.ok && d5.length === days.length && !d5.includes(D1) && s5[0] === N1 && s5[1] === N1, '5. 성적서에서 채취일을 고치면 시험기록부도 그 날로 (날이 늘지 않음)', [days, d5, s5]);
  const x5 = await rp(); R.chk(x5.d === N1 && x5.ds.length === days.length, '5. 성적서도 그대로', x5);
  // 5-2. 첫날을 둘째 날보다 뒤로 고치면 날짜와 채취량이 함께 바뀜 → 되돌림
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800); await f.fill(`[data-rd-when="#1|${H2S}|0"]`, '2026-12-14'); await p.waitForTimeout(1500); v = [await samp(), await vol()]; R.chk(v[0][0] === D2 && v[0][1] === D2 && v[0][3] === '2026-12-14' && v[1] !== 77, '5-2. 첫날을 뒤로 고치면 둘째 날 값이 첫날 값이 됨', v);
  await f.fill(`[data-rd-when="#1|${H2S}|1"]`, N1); await p.waitForTimeout(1500); v = [await samp(), await vol()]; R.chk(v[0][0] === N1 && v[0][2] === `${N1},${D2}` && v[1] === 77, '5-2. 되돌리면 첫날 값도 돌아옴', v);
  // 5-3. 자판으로 15 를 치는 동안 1일로 굳지 않음
  { const q = `[data-rd-when="#1|${H2S}|0"]`; await f.click(q); await f.evaluate(q => { const e = document.querySelector(q); e.focus(); e.__kb = true; for (const x of ['2026-12-01', '2026-12-09']) { e.value = x; e.dispatchEvent(new Event('change', { bubbles: true })); } }, q); await p.waitForTimeout(400); const mid = [(await samp())[1]]; await f.evaluate(q => document.querySelector(q).blur(), q); await p.waitForTimeout(1200); const end = await samp(), all = await f.evaluate(() => jobDates()); R.chk(mid[0] === N1 && end[0] === '2026-12-09' && end[2] === `2026-12-09,${D2}` && !all.includes('2026-12-01'), '5-3. 날짜를 치는 동안은 기다렸다가 칸을 떠날 때 넣음', [mid, end, all]); }
  // 6. 첫날을 지우면 둘째 날 값으로
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800); await f.click(`[data-rd-wdel="#1|${H2S}|0"]`); await p.waitForTimeout(1500); v = await samp(); const v6 = await vol(); R.chk(v[0] === D2 && v[2] === D2 && v[3] === '' && v6 !== 77, '6. 첫날을 지우면 둘째 날의 날짜와 채취량', [v, v6]);
  // 7. 값을 넣은 뒤 제외 → 뒤 단계에 없음 · 다시 포함 → 돌아옴
  const names = () => f.evaluate(() => rdItems('#1').map(x => x.f)); await f.evaluate(F => { entSet(F, unitsOf(F)[0].c, '1', 't'); wbOf(F).on = true; saveEntry(); }, H2S);
  const skip = async () => { await f.evaluate(() => rdSetStep('pm')); await p.waitForTimeout(500); await f.evaluate(() => { const k = pm.permit.stacks[0].items.findIndex(i => i.name === '황화수소'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(800); };
  const n0 = await names(); await skip(); const n1 = await names(), s1 = await f.evaluate(F => sendRows().some(r => r.f === F), H2S); await skip(); const n2 = await names();
  R.chk(n0.includes(H2S) && !n1.includes(H2S) && !s1 && n2.includes(H2S) && await f.evaluate(F => Object.keys(entry.wb[F].vals).length > 0, H2S), '7. 값을 넣어 둔 항목도 제외하면 안 나오고, 다시 포함하면 값과 함께 돌아옴', [n0.length, n1.length, n2.length]);
  // 8. 엑셀 시험기록부의 채취일이 다르면 하루가 이틀로 늘지 않고 옮겨짐
  await f.evaluate(async F => { await formApply({ R: { f: F, name: 'x.xlsx', vals: [], raws: [], date: '2026-12-09' }, code: '#1' }); }, H2S); v = await samp(); R.chk(v[0] === '2026-12-09' && v[2] === '2026-12-09', '8. 엑셀에서 고친 채취일은 옮겨짐 (이틀이 되지 않음)', v);
  // 9. 로우데이터를 넣으면 결과가 나오고, 제외해도 공유 폴더의 로우데이터는 남음
  const raw = await f.evaluate(async F => { delete entry.quick[Object.keys(entry.quick).find(k => k.startsWith(F))]; const R0 = rawSlots(F)[0]; await loadTpl(F); const S = TPLV[F].sheets[R0.sheet], a = splitRef(R0.anchor), g = []; for (let r = a[0]; r < a[0] + 60; r++) { const row = []; for (let c = a[1]; c < a[1] + 20; c++) { const x = S.row(r).get(c); row.push(x && x.v !== undefined && x.t !== 'e' ? x.v : ''); } g.push(row); } await rawSet(F, R0.slot, { grid: g, name: 't.csv', from: 'file' }); await calcNow(F); saveEntry(); render(); shAuto(50); return [sendRows().filter(r => r.f === F).map(r => [r.ok, r.text, r.why]), rawLack(F, ENTRY[F].results[0].row)]; }, HCL);
  R.chk(raw[0].length === 1 && raw[1] === false && !/로우데이터/.test(raw[0][0][2]), '9. 로우데이터를 넣으면 막지 않음', raw);
  await p.waitForTimeout(3000); await T.idle(f); const csv = async () => (await T.tree(p, 6)).filter(x => /염화수소_.*\.csv$/.test(x)).length, c0 = await csv(); await f.evaluate(() => { const k = pm.permit.stacks[0].items.findIndex(i => i.name === '염화수소'); rdSetStep('pm'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(1500); await f.evaluate(() => shAuto(50)); await p.waitForTimeout(3000); await T.idle(f); const c1 = await csv();
  R.chk(c0 === 1 && c1 === 1 && !(await f.evaluate(F => isStarted(F), HCL)), '9. 제외해도 공유 폴더의 로우데이터는 남음', [c0, c1]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
