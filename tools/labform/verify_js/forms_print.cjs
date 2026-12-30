// 첫 화면 왼쪽 「측정 목록」과 접기 단추 · 메뉴 「시험기록부」: 회차마다 등록 상태, 모두 등록하면 전체 인쇄 (열어 둔 측정 · 뒤에서 여는 측정)
//   node verify_js/forms_print.cjs <LABVAULT.html> [스크린샷 앞머리]
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('forms_print'), shot = process.argv[3]; try {
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p); const w = ms => p.waitForTimeout(ms), pic = async n => { if (shot) await p.screenshot({ path: `${shot}_${n}.png` }); };
  const P = H.PERMIT(); P.stacks[0].items[0].limits = ['10'];   // 표준산소 없음: 값 하나로 끝남
  await T.make(p, f, { P, repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); await T.quick(f, '#1', '황화수소', '1.2'); await T.idle(f);
  // ① 기록 화면: 왼쪽 메뉴는 접힌 채로 시작, 펴면 화면이 옆으로 밀리고(겹치지 않음) 같은 단추로 접힘
  const box = () => p.evaluate(() => { const s = document.querySelector('.side').getBoundingClientRect(), m = document.querySelector('.main').getBoundingClientRect(), b = document.querySelector('.mtop .menuBtn').getBoundingClientRect(), e = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2); return { off: document.body.classList.contains('sideoff'), sr: Math.round(s.right), ml: Math.round(m.left), btn: !!(e && e.closest('.menuBtn')), vis: getComputedStyle(document.querySelector('.side')).visibility + getComputedStyle(document.querySelector('.side')).display }; });
  const b0 = await box(); await p.click('.menuBtn'); await w(350); const b1 = await box(); await pic('open'); await p.click('.menuBtn'); await w(350); const b2 = await box();
  R.chk(b0.off && b0.ml === 0 && b0.btn && !b1.off && b1.ml >= b1.sr && b1.sr > 150 && b1.btn && b2.off && b2.ml === 0, '기록 화면: 왼쪽 메뉴가 브라우저와 겹치지 않고, 같은 단추로 펴고 접음', [b0, b1, b2]);
  await p.click('.menuBtn'); await w(200); await T.go(p, '#'); await T.go(p, '#work'); R.chk((await box()).off, '다른 화면에 갔다 오면 다시 접힌 채', await box());
  // ② 측정 목록: 폴더 나무가 없고, 사업장 아래에 배출구 한 줄씩
  await T.go(p, '#'); await w(800); const ls = await p.evaluate(() => ({ year: [...document.querySelectorAll('#sideTree .si')].length, site: [...document.querySelectorAll('#sideCur .site')].map(x => x.innerText.trim()), row: [...document.querySelectorAll('#sideCur .mr')].map(x => x.innerText.replace(/\s+/g, ' ').trim()), txt: document.querySelector('.side').innerText })); await pic('home');
  R.chk(ls.year === 1 && ls.site.join() === '가람산업(주)' && ls.row.length === 2 && /37\. #1/.test(ls.row[0]) && /38\. #2/.test(ls.row[1]) && /측정 목록/.test(ls.txt), '측정 목록: 사업장 아래 배출구 한 줄씩, 연도 폴더 없음', ls);
  await p.locator('#sideCur .mr').nth(1).click(); await w(1500); R.chk(await f.evaluate(() => RD.cur) === '#2' && (await p.evaluate(() => location.hash)) === '#work', '줄을 누르면 그 배출구가 열림', await f.evaluate(() => RD.cur));
  // ③ 시험기록부: 다 등록하기 전에는 인쇄 단추가 꺼져 있음
  await p.click('.menuBtn'); await w(300); await p.click('[data-forms-open]'); await w(2500); const st = () => p.evaluate(() => [...document.querySelectorAll('.fm-r')].map(r => ({ site: r.querySelector('h2').innerText, c: r.querySelector('.c').innerText, dis: r.querySelector('[data-fm-print]').disabled, rows: [...r.querySelectorAll('.fm-s')].map(x => x.innerText.replace(/\s+/g, ' ').trim()) }))); const s0 = await st(); await pic('left');
  R.chk(s0.length === 1 && s0[0].dis && /등록 1 \/ 6/.test(s0[0].c) && /1 \/ 4/.test(s0[0].rows[0]) && /염화수소/.test(s0[0].rows[0]) && /남음/.test(s0[0].rows[1]), '다 등록하기 전: 단추가 꺼져 있고 남은 항목이 보임', s0);
  await p.locator('.fm-s').first().click(); await w(1500); R.chk(await f.evaluate(() => RD.cur) === '#1' && (await p.evaluate(() => location.hash)) === '#work', '줄을 누르면 그 배출구가 열림', await p.evaluate(() => location.hash));
  await T.quick(f, '#1', '먼지', '2.3'); await T.quick(f, '#1', '염화수소', '0.5'); await T.quick(f, '#1', '암모니아', '3'); await f.evaluate(() => rdUse('#2')); await w(800); await T.quick(f, '#2', '황화수소', '1.1'); await T.quick(f, '#2', '암모니아', '4'); await T.idle(f);
  await T.go(p, '#forms'); await w(1500); const s1 = await st(); await pic('ready'); R.chk(s1.length === 1 && !s1[0].dis && s1[0].c === '모두 등록' && s1[0].rows.every(x => /모두 등록/.test(x)), '모두 등록하면 단추가 켜짐 (저장을 기다리지 않음)', s1);
  // ④ 열어 둔 측정 인쇄: 두 배출구의 모든 기록부가 한 번에
  const go = async () => { await p.evaluate(() => { window.__pr = null; window.__seen = ''; window.__printHold = fr => { window.__pr = { t: fr.contentDocument.title, n: fr.contentDocument.querySelectorAll('.pg').length, txt: fr.contentDocument.body.textContent, busy: LVShare.busyOn() }; }; window.__tm = setInterval(() => { const d = document.querySelector('#lvBusy:not(.q)'); if (d) window.__seen = d.innerText.replace(/\s+/g, ' '); }, 30); }); await p.click('[data-fm-print]'); await p.waitForFunction(() => window.__pr, null, { timeout: 120000 }); await w(300); return p.evaluate(() => { clearInterval(window.__tm); const x = window.__pr; return { t: x.t, n: x.n, busy: x.busy, seen: window.__seen, has: ['황화수소', '염화수소', '먼지', '암모니아', '#1', '#2', '가람산업(주)'].filter(k => !x.txt.includes(k)), toast: document.querySelector('.toast') ? document.querySelector('.toast').innerText : '' }; }); };
  const a = await go(); R.chk(a.n >= 6 && !a.has.length && !a.busy && /만드는 중.*\d+%/.test(a.seen) && /6종/.test(a.toast), '전체 인쇄: 두 배출구의 여섯 기록부가 인쇄 창 하나로, 만드는 동안 진행 창', a);
  R.chk(await f.evaluate(() => RD.cur) === '#2', '보던 배출구는 그대로', await f.evaluate(() => RD.cur));
  await w(6000); await T.idle(f, 60000);
  // ⑤ 이 PC에서 하던 측정이 아닐 때: 뒤에서 읽어 같은 쪽을 인쇄
  await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => r(); }); }); await p.close(); p = await T.newPage(false); await T.go(p, '#forms'); await p.waitForSelector('[data-fm-print]:not([disabled])', { timeout: 30000 }).catch(() => {}); const s2 = await st(); R.chk(s2.length === 1 && !s2[0].dis, '다른 PC에서도 모두 등록으로 보임', s2);
  const b = await go(); R.chk(b.n === a.n && !b.has.length && !(await p.evaluate(() => { const r = RD(); return r && r.stacks.length; })), '열지 않은 측정도 같은 쪽 수로 인쇄되고, 측정이 열리지 않음', [a.n, b]);
  R.chk(!T.errs.length, '오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); process.exit(0); })();
