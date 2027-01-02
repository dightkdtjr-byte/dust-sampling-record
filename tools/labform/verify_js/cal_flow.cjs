// 달력 흐름: 측정을 만들고 값만 넣은 동안에는 날짜 칸에 없다가, 시료채취기록부를 넣으면 그 채취일(이틀이면 두 날)에 바로 나옴. 기록부를 넣지 않은 다른 배출구는 「채취일이 정해지지 않은 측정」에 남음
//   node verify_js/cal_flow.cjs <LABVAULT.html>      (견본 시료채취기록부는 _sp_make.cjs 가 지어냄: python3 + openpyxl)
const need = n => require('./' + n);
const H = process.env.HARN ? require(process.env.HARN) : need('_flow.cjs'), SP = need('_sp_make.cjs');
(async () => { const T = await H.start(), R = H.report('cal_flow'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p); await T.make(p, f, {});   // 오늘 만듦: #1 은 번호 폴더(37.), #2 는 번호 없는 폴더
  await T.quick(f, '#1', '먼지', '1.2'); await T.idle(f);
  const iso = n => p.evaluate(n => calIso(new Date(Date.now() - n * 864e5)), n), today = await iso(0), D = await iso(4), D2 = await iso(3), mon = D.slice(0, 7);
  const list = () => p.evaluate(() => Object.fromEntries(calList().map(o => [o.stack, [o.days.join(), !!o.none, o.due]])));
  const cells = () => p.evaluate(() => Object.fromEntries([...document.querySelectorAll('.cal-c')].map(c => [c.dataset.calDay, [...document.querySelectorAll(`.cal-e.sp[data-cal-on~="${c.dataset.calDay}"]`), ...c.querySelectorAll('.cal-e.s')].map(e => e.innerText.replace(/\s+/g, ' ').trim())]).filter(x => x[1].length)));
  const nod = () => p.evaluate(() => { const h = [...document.querySelectorAll('.cal-p h3')].find(h => /채취일 미정/.test(h.textContent)), rs = []; for (let e = h && h.nextElementSibling; e && e.tagName !== 'H3'; e = e.nextElementSibling) rs.push(e.innerText.replace(/\s+/g, ' ').trim()); return rs; });
  await T.go(p, '#cal'); await p.waitForFunction(() => !CAL.busy && FW.ms && FW.ms.length === 2 && FW.ms.every(m => fwMeta(m)), null, { timeout: 30000 }).catch(() => {}); await p.evaluate(() => calPaint());
  const a = await list(), ac = await cells(), an = await nod();
  R.chk(a['#1'] && a['#1'].join('|') === '|true|' && a['#2'] && a['#2'].join('|') === '|true|', '1. 만들고 값만 넣은 측정: 채취일도 기한도 없음', a);
  R.chk(!Object.keys(ac).length, '1. 날짜 칸이 비어 있음 (만든 날 칸에도 없음)', ac);
  R.chk(an.length >= 1 && an.every(t => /^가람산업\(주\)/.test(t) && /만든 날/.test(t)) && /#1/.test(an.join()) && /#2/.test(an.join()), '1. 두 배출구가 「채취일 미정」에', an);
  // #1 의 시료채취기록부(이틀 채취)를 첫 화면에 놓음 → 그 측정을 찾아 넣고 읽음
  const b64 = SP.make(D); await T.go(p, '#'); await p.waitForTimeout(900);
  await p.evaluate(b => { const dt = new DataTransfer(); dt.items.add(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], '시료채취기록부.xlsx')); document.querySelector('#fwBody').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, b64('e.xlsx'));
  await f.waitForFunction(() => withJob('#1', () => ((entry.job || {}).files || []).length) > 0, null, { timeout: 40000 }).catch(() => {});
  const J = await f.evaluate(() => Object.fromEntries(RD.stacks.map(c => [c, withJob(c, () => [info.sample, ((entry.job || {}).files || []).length].join())])));
  R.chk(J['#1'] === D + ',1' && J['#2'] === D + ',0', '2. 시료채취기록부가 #1 에 들어가 채취일이 파일의 날로 (#2 는 날짜만 따라감)', [J, D]);
  // 폴더에서 읽어 둔 값이 아직 예전 것이어도 바로 달력에
  await T.go(p, '#cal=' + mon); await p.evaluate(() => calPaint()); const b = await list(), bc = await cells(), bn = await nod();
  R.chk(b['#1'] && b['#1'][0] === D + ',' + D2 && b['#1'][1] === false, '2. #1 은 넣자마자 두 채취일에', b);
  R.chk(b['#2'] && b['#2'].join('|') === '|true|', '2. 기록부를 넣지 않은 #2 는 그대로 확정 전', b);
  R.chk((bc[D] || []).join() === '가람산업(주) #1 MAMO-2026-37' && (D2.slice(0, 7) !== mon || (bc[D2] || []).join() === '가람산업(주) #1 MAMO-2026-37') && !(bc[today] || []).length, '2. 칸에 업체명 전체와 배출구, 성적서 번호 (만든 날 칸에는 없음)', bc);
  R.chk(bn.length === 1 && /^가람산업\(주\) ?#2 /.test(bn[0]), '2. 목록에는 #2 만 남음', bn);
  // 저장되고 폴더를 다시 읽은 뒤에도 같고, 기한이 채워짐
  await T.idle(f); await p.evaluate(async () => { await fwLoad(); for (const k of Object.keys(FW.meta)) FW.meta[k].t = 0; return calLoad(); }); await p.waitForFunction(() => !CAL.busy && FW.ms.some(m => m.stack === '#1' && (fwMeta(m) || {}).sp === 1) && calList().some(o => o.stack === '#1' && o.due), null, { timeout: 40000 }).catch(() => {});
  const c = await list(), M = await p.evaluate(() => Object.fromEntries(FW.ms.map(m => [m.stack, (M => M && [M.sp, (M.sd || []).join(), M.days.join()])(fwMeta(m))])));
  R.chk(M['#1'] && M['#1'].join('|') === `1|${D},${D2}|${D},${D2}` && M['#2'] && M['#2'][0] === 0 && M['#2'][1] === '', '3. 폴더에서 읽은 값에 시료채취기록부의 채취일', M);
  R.chk(c['#1'] && c['#1'][0] === D + ',' + D2 && /^20\d\d-\d\d-\d\d$/.test(c['#1'][2]) && c['#1'][2] > D2 && c['#2'].join('|') === '|true|', '3. #1 에 발급기한이 생기고 #2 는 기한 없음', c);
  // 다른 PC처럼 (열어 둔 측정이 아닐 때) 폴더에서 읽은 값만으로도 같음
  const o = await p.evaluate(() => { const k = RSTORE, s = localStorage.getItem(k); localStorage.removeItem(k); const l = Object.fromEntries(calList().map(o => [o.stack, [o.days.join(), !!o.none]])); localStorage.setItem(k, s); return l; });
  R.chk(o['#1'] && o['#1'].join('|') === `${D},${D2}|false` && o['#2'].join('|') === '|true', '4. 열어 두지 않은 PC에서도 같은 결과', o);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR 끝까지 돌지 못함', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
