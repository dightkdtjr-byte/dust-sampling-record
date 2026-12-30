// 폴더 화면: 뒤로 · 앞으로 · 위로 — 뒤로 단추, 브라우저의 뒤로·앞으로(마우스 단추·Alt+← 와 같은 길), Backspace, Alt+↑ 가 한 기록으로 움직임
//   ① 뒤로 단추 뒤에 브라우저 뒤로를 눌러도 한 폴더씩 뒤로 (거꾸로 가지 않음) · 마우스의 뒤로·앞으로 단추
//   ② 느린 드라이브(200 ms)에서 빠르게 여러 번 뒤로 · 앞으로
//   ③ 뒤로 가면 보던 스크롤·고른 줄 그대로 · 위 폴더로 나오면 있던 폴더가 골라짐 · 파일을 보다가 뒤로·앞으로
//   ④ 달력을 다녀와도 그대로 · 새로고침(F5) 뒤에도 같은 폴더·뒤로 단추 · 칸 보기 · 지워진 폴더
//   node nav_hist.cjs <LABVAULT.html>
const N = require('./_nav.cjs');
(async () => {
  const T = await N.start(require('path').resolve(process.argv[2] || process.env.LV || 'work/LABVAULT.html')), R = N.report('nav_hist');
  try {
    const p = await T.page(); await T.fixture(p); await p.waitForTimeout(2000);
    const m = ['2026', '40. (주)가나다 #1'], A = ['2026'], B = m, C = [...m, '시험기록부'], D = [...C, '01. 먼지'], J = x => x.join('/');
    const at = () => p.evaluate(() => FW.path.join('/')), w = ms => p.waitForTimeout(ms), tap = q => p.click(q, { timeout: 1200 }).then(() => true, () => false);   // 꺼진 단추면 기다리지 않고 넘어감
    // 화면이 그 폴더를 보여 주고, 브라우저 기록에 적힌 폴더도 같은가
    const see = async (q, ms = 4000) => { const ok = await T.settle(p, q, ms); const s = await T.st(p).catch(() => ({ path: ['(폴더 화면 없음)'] })); return ok && J(s.path) === J(q) && !!s.hs && !!s.hs.fw && J(JSON.parse(s.hs.fw)[0]) === J(q); };
    const go = async (...qs) => { if (await p.evaluate(() => !/^#?$/.test(location.hash))) { await p.evaluate(() => { location.hash = ''; }); await w(900); } for (const q of qs) { await p.evaluate(q => { FW.path = q; FW.site = ''; FW.dsel = null; FW.file = null; fwLoad(); }, q); await T.settle(p, q, 6000); } };   // 그 폴더들을 차례로 (기록에 남음)
    const dbl = async q => { await T.dbl(p, q, 110, 70); return T.settle(p, q, 4500); };
    const cdp = await p.context().newCDPSession(p), mouse = async button => { for (const type of ['mousePressed', 'mouseReleased']) await cdp.send('Input.dispatchMouseEvent', { type, x: 900, y: 500, button, buttons: button === 'back' ? 8 : 16, clickCount: 1 }); };

    // ① A → B → C → D
    await p.evaluate(() => { FW.path = ['2026']; FW.site = ''; FW.dsel = null; FW.file = null; fwLoad(); }); await T.settle(p, A); await dbl(B); await dbl(C); await dbl(D);
    const len0 = (await T.st(p)).hlen, seen = [];
    await tap('#fwBack'); seen.push(await see(C)); await tap('#fwBack'); seen.push(await see(B));
    R.chk(seen.every(Boolean), '① 뒤로 단추 두 번: D → C → B', [await at(), seen]);
    await p.goBack(); const b1 = await see(A); R.chk(b1, '① 그다음 브라우저 뒤로: B → A (한 폴더 더 뒤로)', await at());
    await p.goForward(); const b2 = await see(B); await tap('#fwFwd'); const b3 = await see(C); R.chk(b2 && b3, '① 브라우저 앞으로 → B, 앞으로 단추 → C', [b2, b3, await at()]);
    await mouse('back'); const b4 = await see(B); await mouse('forward'); const b5 = await see(C); await mouse('forward'); const b6 = await see(D); R.chk(b4 && b5 && b6, '① 마우스의 뒤로 단추 → B · 앞으로 단추 두 번 → C → D', [b4, b5, b6, await at()]);
    { const s = await T.st(p); R.chk(s.hlen === len0 && s.back && !s.fwd && s.hi === s.hist.length - 1, '① 오가는 동안 브라우저 기록이 늘거나 어긋나지 않음 · 맨 끝에서는 앞으로 단추가 꺼짐', { hlen: [len0, s.hlen], back: s.back, fwd: s.fwd }); }

    // ② 지연 200 ms: 빠르게 뒤로 세 번 · 앞으로 세 번
    await go(A, B, C, D); await T.lat(p, 200);
    { for (let i = 0; i < 3; i++) { await tap('#fwBack'); await w(90); } const t = Date.now(), a = await see(A, 6000), ta = Date.now() - t;
      for (let i = 0; i < 3; i++) { await tap('#fwFwd'); await w(90); } const d = await see(D, 6000);
      R.chk(a && d, '② 느린 드라이브(200 ms)에서 빠르게 뒤로 세 번 → A, 앞으로 세 번 → D', { A: a, D: d, 자리: await at(), 'A 까지 ms': ta }); }
    await T.lat(p, 0);

    // ③ 스크롤·고른 줄
    { await go([], A); await p.mouse.click(1000, 885); await w(650);
      const top0 = await p.evaluate(() => { const l = document.querySelector('#fwMain').firstElementChild; l.scrollTop = 1e6; return l.scrollTop; }), q = ['2026', '37. (주)가나다 #2']; await w(150);
      await dbl(q); await tap('#fwBack'); await see(A); await w(400); const s = await T.st(p);
      R.chk(top0 > 100 && Math.abs(s.top - top0) <= 40 && s.on === JSON.stringify(q), '③ 뒤로 가면 보던 스크롤 자리 그대로 · 들어갔던 폴더가 골라져 있음', { 스크롤: [top0, s.top], 고름: s.on });
      await tap('#fwFwd'); await see(q); await dbl([...q, '시험기록부']); await tap('#fwFoot [data-fw-up="1"]'); await see(A); await w(400); const u = await T.st(p), vis = await p.evaluate(() => { const r = document.querySelector('#fwMain .on[data-fw-p]'), b = r && r.getBoundingClientRect(), m = document.querySelector('#fwMain').getBoundingClientRect(); return !!b && b.top >= m.top && b.bottom <= m.bottom + 1; });
      R.chk(u.on === JSON.stringify(q) && vis, '③ 경로 단추로 위 폴더에 나오면 있던 폴더가 골라져 보임', { 고름: u.on, 보임: vis }); }
    { await go(C, D); const F = [...D, '시험기록부_먼지_1.txt'], b = await T.box(p, F); await p.mouse.click(b.x, b.y); await w(500); const f0 = (await T.st(p)).file;
      await p.keyboard.press('Backspace'); const k1 = await T.settle(p, C, 4000); await w(300); const f1 = (await T.st(p)).file; await tap('#fwFwd'); const k2 = await T.settle(p, D, 4000); await w(600); const s = await T.st(p);
      R.chk(f0 === F[4] && k1 && !f1 && k2 && s.file === F[4], '③ 파일을 보다가 Backspace(뒤로) → 전 폴더 · 앞으로 → 그 파일이 다시 골라짐', { 파일: [f0, f1, s.file], 자리: J(s.path) }); }
    { await go(D); await p.mouse.click(1000, 885); await p.keyboard.press('Alt+ArrowUp'); const k1 = await see(C); await p.keyboard.press('Alt+ArrowUp'); const k2 = await see(B); const s = await T.st(p); R.chk(k1 && k2 && s.on === JSON.stringify(C), '③ Alt+↑ = 위 폴더 (두 번: D → C → B)', { 자리: J(s.path), 고름: s.on }); }

    // ④ 달력 다녀오기
    { await go(A, B, C); await p.evaluate(() => { location.hash = '#cal'; }); await w(900); await p.goBack(); await w(300); const k1 = await see(C); await tap('#fwBack'); const k2 = await see(B); await p.goForward(); const k3 = await see(C);
      R.chk(k1 && k2 && k3, '④ 달력에 갔다가 브라우저 뒤로: 보던 폴더 · 뒤로 단추 → 전 폴더 · 브라우저 앞으로 → 다시 그 폴더', [k1, k2, k3, await at()]);
      await p.evaluate(() => { location.hash = '#cal'; }); await w(900); await tap('#sideTree [data-nav-home]'); await w(400); const k4 = await see([]); await tap('#fwBack'); const k5 = await see(C); await p.goBack(); await w(900); const h = await p.evaluate(() => location.hash);
      R.chk(k4 && k5 && /^#cal/.test(h), '④ 달력에서 왼쪽 칸 「전체 폴더」로 돌아옴 → 뒤로 단추 = 전 폴더 · 브라우저 뒤로 = 달력', [k4, k5, h]); await p.goForward(); await w(900); }

    // ④ 새로고침 (지연 100 ms)
    { await go(A, B, D); await T.lat(p, 100); await p.reload(); await p.waitForSelector('#fwMain'); const k1 = await see(D, 12000), s = await T.st(p);
      R.chk(k1 && s.title === '01. 먼지', '④ 새로고침(F5) 뒤에도 보던 폴더 (지연 100 ms)', { 자리: J(s.path), 제목: s.title });
      R.chk(s.back && s.hist.length >= 3, '④ 새로고침 뒤에도 뒤로 단추가 켜져 있음', { back: s.back, 기록: s.hist.length });
      await tap('#fwBack'); const k2 = await see(B, 6000); await p.goBack().catch(() => {}); const k3 = await see(A, 6000); await tap('#fwFwd'); const k4 = await see(B, 6000);
      R.chk(k2 && k3 && k4, '④ 새로고침 뒤: 뒤로 단추 → B · 브라우저 뒤로 → A · 앞으로 단추 → B', [k2, k3, k4, await at()]); await T.lat(p, 0); }

    // ④ 칸 보기: 뒤로 가도 다시 들어가 버리지 않음
    { await go(A, B); await tap('#fw [data-fw-view="cols"]'); await w(900); await p.evaluate(C => { const r = [...document.querySelectorAll('#fwMain [data-fw-p]')].find(x => x.dataset.fwP === JSON.stringify(C)); if (r) r.click(); }, C); await p.waitForFunction(k => FW.path.join('/') === k && FW.cols.length === 4 && !document.querySelector('#fwMain .fw-wait'), J(C), { timeout: 5000 }).catch(() => {}); const a1 = await at();
      await tap('#fwBack'); await w(1200); const a2 = await at(), n2 = await p.evaluate(() => document.querySelectorAll('#fwMain .fw-col').length); await tap('#fw [data-fw-view="list"]'); await w(900);
      R.chk(a1 === J(C) && a2 === J(B) && n2 === 3, '④ 칸 보기: 폴더를 눌러 들어간 뒤 뒤로 → 전 폴더에 머묾', [a1, a2, n2]); }

    // ④ 지워진 폴더로 가면 위 폴더 · 기록도 그 폴더로
    { await go(A, B); await p.evaluate(async () => { const r = await navigator.storage.getDirectory(); await (await r.getDirectoryHandle('기타')).removeEntry('참고', { recursive: true }); FW.path = ['기타', '참고', '깊은 폴더']; FW.site = ''; FW.dsel = null; return fwLoad(); }); const k1 = await see(['기타']), s = await T.st(p); await tap('#fwBack'); const k2 = await see(B);
      R.chk(k1 && s.hist[s.hi] === '기타' && k2, '④ 지워진 폴더로 가면 위 폴더가 열리고, 뒤로는 그 전에 보던 폴더', { 기록: s.hist.slice(-2), 뒤로: await at() }); }
    // ⑤ 목록을 읽는 도중에 달력으로 감: 읽기가 끝나며 달력을 그릴 때(fwMetaLoad 끝의 calPaint) 폴더 화면(#fw)이 아직 #lv 안에 있음 — 그 순서를 그대로 만듦
    { await go(A, B); await p.evaluate(() => { location.hash = '#cal'; calPaint(); }); await w(900); const c1 = await p.evaluate(() => !!document.getElementById('fw') && !!document.querySelector('#lv .cal')); await p.goBack(); const k1 = await see(B); await tap('#fwBack'); const k2 = await see(A);
      R.chk(c1 && k1 && k2, '⑤ 목록을 읽는 도중에 달력으로 가도 폴더 화면이 없어지지 않음 · 돌아오면 보던 폴더 · 뒤로', { 달력에서: c1, 돌아옴: k1, 뒤로: k2 }); }
    R.chk(!T.errs.length, '화면 오류 없음', T.errs);
  } catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).replace(/\x1b\[\d+m/g, '').slice(0, 500)); console.log('ERR ' + String(e.message || e).replace(/\x1b\[\d+m/g, '').slice(0, 200)); }
  if (process.env.NAVDBG) console.log('NAVDBG ' + JSON.stringify(await T.ctx.pages()[0].evaluate(() => [window.__lost || [], !!document.getElementById('fw'), location.hash]).catch(e => String(e)), null, 1).slice(0, 2500));
  R.done(); await T.close();
})();
