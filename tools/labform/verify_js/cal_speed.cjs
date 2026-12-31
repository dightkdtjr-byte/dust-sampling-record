// 달력 속도: 느린 공유 폴더(읽을 때마다 40~120 ms)에 측정 350개가 있어도 바로 그리고, 보는 달부터 채우고, 같은 것을 두 번 읽지 않음
//   node verify_js/cal_speed.cjs <LABVAULT.html>        (_calfix.cjs 가 같은 폴더에 있어야 함)
const F = require('./_calfix.cjs'), H = F.H;
(async () => { const T = await H.start(), R = H.report('cal_speed'); try {
  await T.ctx.addInitScript(F.slow); await T.ctx.addInitScript(F.probe);
  let p = await T.newPage(true); const fx = await F.fixture(p, { rel: true });
  await p.evaluate(() => { for (const k of ['lv-meta-v1', 'lv-cal-due-v2', 'lv-cal-hol-v1']) localStorage.removeItem(k); localStorage.setItem('__lat', '120'); history.replaceState(null, '', '#'); });
  await p.reload(); await p.waitForFunction(() => window.__pb && document.readyState === 'complete', null, { timeout: 30000 }); await T.rep(p); await p.waitForFunction(() => (FW.ms || []).length > 100, null, { timeout: 30000 });
  // 재는 틀: 측정 상태(측정.json)를 누가 몇 번 읽는지 · 보는 달 = 20일 전이 든 달 (월초에 돌려도 측정이 넉넉하게)
  const mon = await p.evaluate(() => { window.__mr = { n: 0, by: {}, home: 0 }; const o = fwMetaRead; fwMetaRead = function (R, m) { if (where().v === 'cal') { const k = m.y + '/' + m.dir; __mr.n++; __mr.by[k] = (__mr.by[k] || 0) + 1; if (/fwMetaLoad/.test(new Error().stack || '')) __mr.home++; } return o.apply(this, arguments); };
    window.__vis = mon => FW.ms.filter(m => roundDate(m.round).slice(0, 7) === mon); window.__full = mon => !!CAL.hk && __vis(mon).every(m => { const M = fwMeta(m), c = CAL.due[m.y + '/' + m.dir]; return M && (calNoDay(m, M) || !!c && c.h === CAL.hk); });
    return calIso(new Date(Date.now() - 20 * 864e5)).slice(0, 7); });
  const idle = (ms = 30000) => p.waitForFunction(() => !CAL.busy && !CAL.again, null, { timeout: ms, polling: 100 }).then(() => p.waitForTimeout(300)).then(() => true, () => false);
  // ① 달력을 누르면 폴더 상태를 다시 묻기 전에 바로 그림 (읽기 한 번에 120 ms)
  const first = await p.evaluate(async () => { const P = __pb; P.tl = []; P.html = 0; P.t0 = performance.now(); document.querySelector('.side [data-cal]').click(); for (let i = 0; i < 300 && !P.tl.some(x => x.c > 0); i++) await new Promise(r => setTimeout(r, 10)); return (P.tl.find(x => x.c > 0) || {}).t ?? -1; });
  R.chk(first >= 0 && first < 300, '누르면 0.3초 안에 달력이 그려짐 (읽기마다 120 ms)', first);
  // ② 보는 달부터 채움: 그 달의 측정 상태와 기한이 다 나올 때까지 읽은 측정 수 (읽기마다 40 ms, 읽어 둔 것 없음)
  const b = await p.evaluate(async mon => { __io.lat = 40; __pb.pt = []; if (calMon() !== mon) { history.replaceState(null, '', '#cal=' + mon); calPaint(); calLoad(); } const t0 = performance.now(); let t = -1; for (let i = 0; i < 100; i++) { if (__full(mon)) { t = Math.round(performance.now() - t0); break; } await new Promise(r => setTimeout(r, 100)); }
    return { t, read: __mr.n, vis: __vis(mon).length, home: __mr.home, d: document.querySelectorAll('.cal-c:not(.out) .cal-e.d').length }; }, mon);
  R.chk(b.vis >= 8 && b.t >= 0 && b.t < 8000 && b.read <= 110 && b.d > 0, '보는 달의 기한이 8초 안에, 측정 110개 안쪽만 읽고 다 나옴', b);
  R.chk(b.home <= 1, '달력을 보는 동안 폴더 화면의 차례 읽기는 멈춤', b.home);
  // 나머지는 지연 없이 끝까지
  await p.evaluate(() => { __io.lat = 0; }); const done = await idle(40000);
  const e = await p.evaluate(mon => { const P = __pb, ts = P.tl.map(x => x.t); let burst = 0; for (let i = 0; i < ts.length; i++) { let j = i; while (j < ts.length && ts[j] - ts[i] < 300) j++; burst = Math.max(burst, j - i); }
    return { burst, html: P.html, twice: Object.values(__mr.by).filter(n => n > 1).length, read: __mr.n, full: __full(mon), wait: !!document.querySelector('.cal-l'), meta: FW.ms.filter(m => fwMeta(m)).length, ms: FW.ms.length }; }, mon);
  R.chk(done && e.full && !e.wait && e.meta >= e.ms - 60, '끝까지 읽고 「읽는 중」이 사라짐', e);
  R.chk(e.twice === 0, '같은 측정을 두 번 읽지 않음', [e.twice, e.read]);
  R.chk(e.burst <= 6, '읽는 동안 다시 그리기는 0.3초에 6번 안쪽', [e.burst, e.html]);
  // ③ 읽어 둔 기한이 없을 때(휴일을 고친 뒤 · 처음): 보는 달을 읽고 나면 앞 달에 걸리는 기한도 읽어 두어, 넘기면 그 자리에서 다 그려짐
  await p.evaluate(() => { CAL.due = {}; calLoad(); }); await idle();
  const h = await p.evaluate(() => { __mr.n = 0; const h0 = document.querySelector('.cal-h h1').innerText; document.querySelector('[data-cal-go="-1"]').click(); const W = CALWIN();   // 누른 바로 그때: 새 달에 걸리는 측정 가운데 기한이 아직 없는 것
    const need = FW.ms.filter(m => { const d = roundDate(m.round), M = fwMeta(m), c = CAL.due[m.y + '/' + m.dir]; return d <= W.end && d >= W.from && (!M || !calNoDay(m, M) && !(c && c.h === CAL.hk)); }).length;
    return { was: h0, now: document.querySelector('.cal-h h1').innerText, cells: document.querySelectorAll('.cal-c').length, d: document.querySelectorAll('.cal-e.d').length, need }; }); await idle();
  R.chk(h.was !== h.now && h.cells >= 28 && h.d > 0, '달을 넘기면 그 자리에서 그려짐', h);
  R.chk(h.need === 0, '앞 달로 넘겼을 때 그 달에 걸리는 기한이 이미 있음 (미리 읽어 둠)', h.need);
  const tick = await p.evaluate(async () => { __io.names = {}; __mr.n = 0; CAL.next = 0; const n = __io.n; await calTick(); return { rounds: __io.names['회차.json'] || 0, read: __mr.n, idx: __io.names['측정목록.json'] || 0 }; });
  R.chk(tick.rounds === 0 && tick.read === 0 && tick.idx >= 1, '15초 확인: 바뀐 것이 없으면 측정 목록만 읽음', tick);
  // ④ 성적서 창이 늦게 떠도(4초) 그동안 폴더부터 읽음
  await p.evaluate(mon => { history.replaceState(null, '', '#cal=' + mon); calPaint(); calLoad(); }, mon); await idle();
  await p.evaluate(() => { window.__wo = winOf; winOf = (id, ok, ms) => id === 'report' ? new Promise(r => setTimeout(r, 4000)).then(() => __wo(id, ok, ms)) : __wo(id, ok, ms); FW.meta = {}; CAL.due = {}; calPaint(); calLoad(); });
  await p.waitForTimeout(2500); const c1 = await p.evaluate(mon => [__vis(mon).filter(m => fwMeta(m)).length, __vis(mon).length], mon);
  R.chk(c1[0] === c1[1] && c1[1] > 0, '성적서 창을 기다리는 동안 보는 달의 측정 상태를 읽어 둠', c1);
  await idle(); await p.evaluate(() => { winOf = window.__wo; }); R.chk(await p.evaluate(mon => __full(mon), mon), '성적서 창이 뜨면 기한이 나옴');
  // ⑤ 이 PC의 성적서가 300개여도 한 번 그리는 데 25 ms 안쪽, 고른 성적서는 모두 견준 것과 같음
  const g = await p.evaluate(() => { const keep = CAL.loc; CAL.loc = FW.ms.slice(0, 300).map((m, i) => ({ id: 'L' + i, round: i % 3 ? m.rid : '', stack: m.stack, no: '', name: m.site + ' ' + m.stack, sample: roundDate(m.round), deadline: '', issued: i % 4 > 0, at: '2026-01-01' }));
    let same = typeof calLocOf === 'function', n = 0; if (same) for (const m of FW.ms) { const M = fwMeta(m), a = CAL.loc.filter(x => repOf(x, m, M)).map(x => x.id).join(), b = calLocOf(m, M).filter(x => repOf(x, m, M)).map(x => x.id).join(); if (a) n++; if (a !== b) same = false; }
    calHtml(false); const ts = []; for (let i = 0; i < 7; i++) { const t = performance.now(); calHtml(false); ts.push(performance.now() - t); } CAL.loc = keep; calPaint(); return { same, n, ms: Math.round(ts.sort((a, b) => a - b)[3] * 10) / 10 }; });
  R.chk(g.same && g.n >= 250 && g.ms < 25, '이 PC의 성적서가 많아도 그리기가 빠르고 결과가 같음', g);
  // ⑥ 다른 PC가 측정 목록을 바꿈 (이 PC가 목록을 읽은 바로 뒤여도): 15초 확인이 기억해 둔 목록이 아니라 파일을 다시 읽어 알아챔
  await idle(); const oth = await p.evaluate(async () => { const h = await LVShare.ready(false), raw = LVShare.raw(h), n0 = (await h.measures()).length, d = await raw.getDirectoryHandle('_프로그램용'), fh = await d.getFileHandle('측정목록.json'), j = JSON.parse(await (await fh.getFile()).text()), gone = j.items.pop();
    const w = await fh.createWritable(); await w.write(JSON.stringify(j)); await w.close(); const kept = (await h.measures()).length; __io.names = {}; CAL.next = 0; await calTick(); return { n0, kept, now: FW.ms.length, still: FW.ms.some(m => m.y === gone.y && m.dir === gone.dir), idx: __io.names['측정목록.json'] || 0 }; });
  R.chk(oth.kept === oth.n0 && oth.now === oth.n0 - 1 && !oth.still && oth.idx >= 1, '15초 확인: 다른 PC가 바꾼 측정 목록을 바로 알아챔 (방금 읽어 기억해 둔 목록을 쓰지 않음)', oth);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR 끝까지 돌지 못함', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
