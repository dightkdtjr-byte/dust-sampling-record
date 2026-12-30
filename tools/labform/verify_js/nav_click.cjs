// 폴더 화면: 눌러서 들어가기 (느린 드라이브에서도) — 측정 65개(두 해) · 드라이브 지연 0/50/150/200 ms
//   ① 두 번 눌러 들어감: 첫 누름에 펼친 줄이 읽혀 목록이 다시 그려지는 순간에 둘째 누름이 겹쳐도
//   ② 누르고 있는 사이에 목록·경로·왼쪽 칸을 다시 그려도 눌림이 사라지지 않음
//   ③ 들어가면 바로 제목·경로가 바뀌고 옛 목록이 남지 않음 · 조용한 「읽는 중」 · 읽어 둔 폴더는 바로 보임
//   ④ 읽는 중에 다른 폴더로 가도 마지막에 간 폴더가 그려지고 기록에 둘 다 남음
//   ⑤ 깊이 들어갔다가 한 칸씩 나옴 · 세 번 눌러도 한 번만 들어감 · Enter
//   node nav_click.cjs <LABVAULT.html>
const N = require('./_nav.cjs');
(async () => {
  const T = await N.start(require('path').resolve(process.argv[2] || process.env.LV || 'work/LABVAULT.html')), R = N.report('nav_click');
  try {
    const p = await T.page(); await T.fixture(p); await p.waitForTimeout(2000);
    const site = i => ['가람산업(주)', '(주)가나다', '견본산업(주)'][i % 3], M = (i, y = '2026') => [y, `${String(i).padStart(2, '0')}. ${site(i)} #${1 + i % 4}`];
    const at = () => p.evaluate(() => FW.path.join('/')), home = async () => { await p.evaluate(() => { FW.path = []; FW.site = ''; FW.dsel = null; FW.file = null; return fwLoad(); }); await T.settle(p, []); await p.mouse.click(1000, 885); await p.waitForTimeout(650); };
    const rect = q => p.evaluate(q => { const el = document.querySelector(q); el.scrollIntoView({ block: 'center' }); const r = el.getBoundingClientRect(); return { x: r.x + Math.min(40, r.width / 2), y: r.y + r.height / 2 }; }, q);
    // 화면을 15 ms 마다 적어 둠: 제목 · 경로 · 맨 위 줄이 든 폴더 · 「읽는 중」 · 개수
    const probe = ms => p.evaluate(ms => { const out = [], t0 = performance.now(); window.__probeOut = null; const tick = () => { const m = document.querySelector('#fwMain'), r = m.querySelector('[data-fw-p]'), w = m.querySelector('.fw-wait'), q = r ? JSON.parse(r.dataset.fwP) : null;
      out.push({ t: Math.round(performance.now() - t0), path: FW.path.join('/'), title: document.querySelector('#fwTitle').textContent, crumb: [...document.querySelectorAll('#fwFoot .fw-crumb button')].map(x => x.textContent).slice(1).join('/'), at: q ? q.slice(0, -1).join('/') : null, n: m.querySelectorAll('[data-fw-p]').length, wait: w ? (getComputedStyle(w).visibility === 'hidden' ? 'h' : 's') : '', empty: (m.querySelector('.fw-empty:not(.fw-wait)') || {}).textContent || '', cnt: (document.querySelector('#fwFoot .fw-cnt') || {}).textContent || '', back: !document.querySelector('#fwBack').disabled });
      if (performance.now() - t0 < ms) setTimeout(tick, 15); else window.__probeOut = out; }; tick(); }, ms);
    const probed = async () => { await p.waitForFunction(() => window.__probeOut, null, { timeout: 30000 }); return p.evaluate(() => window.__probeOut); };

    // ① 사람 속도로 두 번 누름 (누름 80 ms · 사이 120 ms) — 지연 50 ms 에서는 펼친 줄이 읽혀 다시 그리는 때가 둘째 누름과 겹침
    await T.lat(p, 50); { let ok = 0; const bad = [];
      for (const i of [36, 33, 30]) { const m = M(i); await p.evaluate(() => { window.__clicks = []; }); await T.dbl(p, m, 120, 80); const went = await p.waitForFunction(k => FW.path.join('/') === k, m.join('/'), { timeout: 2500 }).then(() => true, () => false); if (went) ok++; else bad.push(await p.evaluate(() => window.__clicks.map(c => c[0]).join('·')));
        if (went) await T.settle(p, m, 6000); await home(); }
      R.chk(ok === 3, '① 첫 화면에서 측정 폴더를 두 번 누르면 들어감 (지연 50 ms, 세 번 모두)', { 들어감: ok + '/3', '받은 눌림': bad }); }

    // ② 누르고 있는 사이에 다시 그림 (지연 0)
    await T.lat(p, 0); await home();
    { const m = M(40); let b = await T.box(p, m); await p.mouse.move(b.x, b.y); await p.mouse.down(); await p.evaluate(() => fwPaint()); await p.waitForTimeout(60); await p.mouse.up(); await p.waitForTimeout(250);
      const s = await T.st(p); R.chk(s.dsel === m[1], '② 줄을 누르는 사이에 목록을 다시 그려도 골라짐', s.dsel); }
    await home();
    { const m = M(38); const b = await T.box(p, m); await p.mouse.move(b.x, b.y); await p.mouse.down({ clickCount: 1 }); await p.waitForTimeout(60); await p.mouse.up({ clickCount: 1 }); await p.waitForTimeout(110);
      await p.mouse.down({ clickCount: 2 }); await p.evaluate(() => fwPaint()); await p.waitForTimeout(60); await p.mouse.up({ clickCount: 2 }); const went = await p.waitForFunction(k => FW.path.join('/') === k, m.join('/'), { timeout: 2500 }).then(() => true, () => false);
      R.chk(went, '② 두 번 누름의 둘째 누름 사이에 다시 그려도 들어감', await at()); if (went) await T.settle(p, m); }
    { const m = M(38), C = [...m, '시험기록부']; await p.evaluate(C => { FW.path = C; FW.dsel = null; return fwLoad(); }, C); await T.settle(p, C);
      let b = await rect('#fwFoot [data-fw-up="1"]'); await p.mouse.move(b.x, b.y); await p.mouse.down(); await p.evaluate(() => fwPaint()); await p.waitForTimeout(60); await p.mouse.up(); await p.waitForTimeout(500);
      R.chk(await at() === '2026', '② 경로 단추(2026)를 누르는 사이에 다시 그려도 그 폴더로 감', await at());
      b = await rect('#sideCur .site[data-fw-site="견본산업(주)"]'); await p.mouse.move(b.x, b.y); await p.mouse.down(); await p.evaluate(() => paintSide()); await p.waitForTimeout(60); await p.mouse.up(); await p.waitForTimeout(500);
      { const s = await p.evaluate(() => FW.site); R.chk(s === '견본산업(주)' && await at() === '2026', '② 왼쪽 칸의 사업장을 누르는 사이에 왼쪽 칸을 다시 그려도 그 사업장으로 감', [s, await at()]); } await T.settle(p, ['2026']); }

    // ③ 지연 200 ms: 아직 읽지 않은 폴더로 들어감 → 바로 반응
    await p.evaluate(() => { FW.path = ['2026']; FW.site = ''; FW.dsel = null; return fwLoad(); }); await T.settle(p, ['2026']); await p.mouse.click(1000, 885); await p.waitForTimeout(650); await T.lat(p, 200);
    { const m = M(12), k = m.join('/'); await probe(3600); await T.dbl(p, m, 110, 70); const o = await probed(), i0 = o.findIndex(x => x.path === k), t0 = i0 < 0 ? 0 : o[i0].t, af = i0 < 0 ? [] : o.slice(i0), tT = (af.find(x => x.title === m[1] && x.crumb === k) || {}).t, tL = (af.find(x => x.at === k) || {}).t, old = af.filter(x => x.at !== null && x.at !== k), lie = af.filter(x => x.at !== k && (/빈 폴더|폴더가 없습니다/.test(x.empty) || /\d+개 항목/.test(x.cnt)));
      console.log(`     (지연 200 ms · 들어가기) 제목·경로 ${tT === undefined ? '안 바뀜' : tT - t0 + ' ms'} · 목록 ${tL === undefined ? '3.6초 안에 안 그려짐' : tL - t0 + ' ms'} · 그 사이 옛 목록이 보인 시간 ${old.length ? old[old.length - 1].t - t0 + ' ms' : '0 ms'}`);
      R.chk(i0 >= 0 && tT !== undefined && tT - t0 <= 150, '③ 들어가면 150 ms 안에 제목·경로가 그 폴더로 바뀜 (지연 200 ms)', { '제목·경로': tT === undefined ? null : tT - t0 });
      R.chk(i0 >= 0 && !old.length && !lie.length, '③ 읽는 동안 옛 폴더의 목록·「빈 폴더」·개수가 보이지 않음', { 옛목록: old.length, 거짓표시: lie.slice(0, 2) });
      const w = af.filter(x => x.wait), ws = af.find(x => x.wait === 's'), fast = tL !== undefined && tL - t0 < 380;   // 측정 목록을 다시 읽지 않게 된 뒤로는 지연 200 ms 에서 0.4초 안에 읽힘: 그때는 글이 아예 뜨지 않아야 함 (늦게 읽히는 경우는 아래 지연 600 ms 에서)
      R.chk(w.length && w[0].wait === 'h' && (fast ? !ws : !!ws && ws.t - t0 >= 300 && ws.t - t0 <= 700), '③ 조용한 「읽는 중」: 처음에는 비어 있고, 0.4초 안에 읽히면 글이 깜박이지 않음 (지연 200 ms)', { 처음: (w[0] || {}).wait, '글이 보인 때': ws && ws.t - t0, 목록: tL === undefined ? null : tL - t0 });
      R.chk(tL !== undefined && tL - t0 <= 2500 && (await T.shown(p)) === k, '③ 읽히면 그 폴더의 목록 (2.5초 안)', { 목록: tL === undefined ? null : tL - t0 }); await T.settle(p, m, 6000); }
    // ③ 읽어 둔 폴더로 (뒤로 → 경로 단추): 바로 보임
    { await probe(700); await p.click('#fwBack'); let o = await probed(), i0 = o.findIndex(x => x.path === '2026'), tL = i0 < 0 ? undefined : (o.slice(i0).find(x => x.at === '2026' && x.title === '2026') || {}).t;
      R.chk(tL !== undefined && tL - o[i0].t <= 150, '③ 읽어 둔 폴더로 뒤로 가면 150 ms 안에 목록이 보임 (지연 200 ms)', { 목록: tL === undefined ? null : tL - o[i0].t }); await p.waitForTimeout(1500);
      const s = await T.st(p); R.chk((await T.shown(p)) === '2026' && s.rows >= 40 && s.on === JSON.stringify(M(12)), '③ 다 읽은 뒤에도 그 폴더의 목록 그대로 · 나온 폴더가 골라져 있음', { 줄: s.rows, 고름: s.on }); }

    // ③ 지연 600 ms: 0.4초가 넘게 걸리는 폴더 → 처음에는 비어 있다가 0.4초쯤 뒤에 「읽는 중」, 읽히면 목록
    await T.settle(p, ['2026']); await T.lat(p, 600);
    { const m = M(18), k = m.join('/'); await probe(3600); await T.dbl(p, m, 110, 70); const o = await probed(), i0 = o.findIndex(x => x.path === k), t0 = i0 < 0 ? 0 : o[i0].t, af = i0 < 0 ? [] : o.slice(i0), tL = (af.find(x => x.at === k) || {}).t, w = af.filter(x => x.wait), ws = af.find(x => x.wait === 's'), lie = af.filter(x => x.at !== k && (/빈 폴더|폴더가 없습니다/.test(x.empty) || /\d+개 항목/.test(x.cnt)));
      console.log(`     (지연 600 ms · 들어가기) 「읽는 중」 ${ws ? ws.t - t0 + ' ms' : '안 보임'} · 목록 ${tL === undefined ? '3.6초 안에 안 그려짐' : tL - t0 + ' ms'}`);
      R.chk(i0 >= 0 && w.length && w[0].wait === 'h' && !!ws && ws.t - t0 >= 300 && ws.t - t0 <= 700 && tL !== undefined && tL > ws.t && !lie.length, '③ 조용한 「읽는 중」: 처음에는 비어 있다가 0.4초쯤 뒤에 글이 보이고, 읽히면 목록 (지연 600 ms)', { 처음: (w[0] || {}).wait, '글이 보인 때': ws && ws.t - t0, 목록: tL === undefined ? null : tL - t0, 거짓표시: lie.slice(0, 2) }); await T.settle(p, m, 8000); }

    // ④ 지연 150 ms: 2026 을 읽는 중에 2025 로
    await T.lat(p, 0); await home(); await T.lat(p, 150);
    { await probe(3000); await p.evaluate(() => { FW.path = ['2026']; FW.site = ''; FW.dsel = null; FW.file = null; fwLoad(); }); await p.waitForTimeout(90); await p.evaluate(() => { FW.path = ['2025']; FW.site = ''; FW.dsel = null; FW.file = null; fwLoad(); }); const o = await probed(), i0 = o.findIndex(x => x.path === '2025'), af = i0 < 0 ? [] : o.slice(i0), wrong = af.filter(x => x.at === '2026' || x.title === '2026');
      const s = await T.st(p); R.chk(i0 >= 0 && !wrong.length && (await T.shown(p)) === '2025' && s.title === '2025', '④ 읽는 중에 다른 폴더로: 마지막에 간 폴더가 그려지고 먼저 누른 폴더가 끼어들지 않음', { 끼어듦: wrong.length, 화면: await T.shown(p), 제목: s.title });
      R.chk(s.hist.slice(-2).join('|') === '2026|2025' && s.hi === s.hist.length - 1, '④ 지나간 폴더도 기록에 남음', s.hist.slice(-3));
      await p.click('#fwBack'); const ok = await T.settle(p, ['2026'], 5000); R.chk(ok && await at() === '2026', '④ 뒤로 = 먼저 누른 폴더', await at()); }

    // ⑤ 지연 200 ms: 연도 → 측정 → 시험기록부 → 항목, 그리고 Backspace 로 한 칸씩
    await T.lat(p, 0); await home(); await T.lat(p, 200);
    { const m = M(21), steps = [['2026'], m, [...m, '시험기록부'], [...m, '시험기록부', '01. 먼지']], ms = [], out = []; let ok = true;
      let t = Date.now(); await p.evaluate(() => { FW.path = ['2026']; FW.site = ''; FW.dsel = null; FW.file = null; fwLoad(); }); ok = await T.settle(p, steps[0], 6000) && ok; ms.push(Date.now() - t);
      for (const q of steps.slice(1)) { t = Date.now(); await T.dbl(p, q, 110, 70); ok = await T.settle(p, q, 6000) && ok; ms.push(Date.now() - t); }
      R.chk(ok && await at() === steps[3].join('/'), '⑤ 연도 → 측정 → 시험기록부 → 항목 폴더까지 두 번 눌러 들어감 (지연 200 ms)', { 자리: await at(), ms });
      for (const q of [steps[2], steps[1], steps[0], []]) { t = Date.now(); await p.keyboard.press('Backspace'); const k = await T.settle(p, q, ok ? 5000 : 300); out.push(k ? Date.now() - t : (await at()) + ' ✕'); ok = ok && k; }   // 한 번 안 되면 나머지는 오래 기다리지 않음
      const s = await T.st(p); R.chk(ok && !s.path.length && s.fwd, '⑤ Backspace 로 한 칸씩 나와 전체 폴더까지 (앞으로 단추 켜짐)', { ms: out, fwd: s.fwd });
      console.log(`     (지연 200 ms) 들어가기 ${ms.join(' · ')} ms / 나오기 ${out.join(' · ')} ms`); }

    // ⑤ 세 번 눌러도 한 번만 들어감 · Enter
    await T.lat(p, 50); await p.evaluate(() => { FW.path = ['2026']; FW.dsel = null; return fwLoad(); }); await T.settle(p, ['2026']); await p.mouse.click(1000, 885); await p.waitForTimeout(650);
    { const m = M(15), b = await T.box(p, m); await p.mouse.move(b.x, b.y); for (const n of [1, 2, 3]) { await p.mouse.down({ clickCount: n }); await p.waitForTimeout(50); await p.mouse.up({ clickCount: n }); await p.waitForTimeout(90); } await T.settle(p, m, 5000); await p.waitForTimeout(500);
      R.chk(await at() === m.join('/'), '⑤ 급하게 세 번 눌러도 그 폴더까지만 들어감', await at()); }
    { await p.click('#fwBack'); await T.settle(p, ['2026'], 5000); await p.mouse.click(1000, 885); await p.waitForTimeout(650); const m = M(9), b = await T.box(p, m); await p.mouse.click(b.x, b.y); await p.waitForTimeout(300); await p.keyboard.press('Enter'); const ok = await T.settle(p, m, 5000);
      R.chk(ok && await at() === m.join('/'), '⑤ 고르고 Enter = 들어감', await at()); }
    R.chk(!T.errs.length, '화면 오류 없음', T.errs);
  } catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).replace(/\x1b\[\d+m/g, '').slice(0, 500)); console.log('ERR ' + String(e.message || e).replace(/\x1b\[\d+m/g, '').slice(0, 200)); }
  R.done(); await T.close();
})();
