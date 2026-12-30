// 측정을 삭제하면 흔적이 남지 않음: 공유 폴더(폴더·파일 이름과 내용), 이 PC에 적어 둔 것(localStorage·IndexedDB), 왼쪽 목록·달력·성적서 목록
//   node verify_js/del_trace.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('del_trace'); try {
  const p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); const f = await T.lf(p);
  // 다른 사업장 측정 하나(남아야 함) → 지울 사업장
  await T.make(p, f, { P: H.PERMIT('견본산업(주)'), stacks: ['#1'], repno: { '#1': 'MAMO-2026-11' } }); await T.quick(f, '#1', '황화수소', '1.4'); await w(3000); await T.idle(f); await f.evaluate(() => { rdStash(); });
  await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => r(); }); }); await p.close();
  const p2 = await T.newPage(false); return await rest(p2);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 900)); R.done(); await T.close(); process.exit(0); }
async function rest(p) { const w = ms => p.waitForTimeout(ms); try { await T.go(p, '#work'); const f = await T.lf(p);
  const scan = key => p.evaluate(async key => { const o = []; const walk = async (d, pre) => { for await (const [n, x] of d.entries()) { const q = pre + n; if (n.includes(key)) o.push('이름 ' + q); if (x.kind === 'directory') await walk(x, q + '/'); else { const t = await (await x.getFile()).text(); if (t.includes(key)) o.push('내용 ' + q); } } }; await walk(await navigator.storage.getDirectory(), '');
    for (const [nm, S] of [['PC ', localStorage], ['창 ', sessionStorage]]) for (let i = 0; i < S.length; i++) { const k = S.key(i); if (k.includes(key) || S.getItem(k).includes(key)) o.push(nm + k); }
    for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.open(d.name); q.onerror = () => r(); q.onsuccess = async () => { const b = q.result; for (const s of [...b.objectStoreNames]) { const a = await new Promise(z => { const g = b.transaction(s).objectStore(s).getAll(); g.onsuccess = () => z(g.result); g.onerror = () => z([]); }); let t = ''; try { t = JSON.stringify(a); } catch (e) {} if (t.includes(key)) o.push('DB ' + d.name + '/' + s); } b.close(); r(); }; });
    if (document.querySelector('.side').innerText.includes(key)) o.push('화면 왼쪽 목록'); return o; }, key);
  const keep0 = (await scan('견본산업')).filter(x => /^(이름|내용)/.test(x)).length;
  await T.make(p, f, { stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); for (const [c, n, v] of [['#1', '황화수소', '1.2'], ['#1', '염화수소', '0.5'], ['#1', '암모니아', '3']]) await T.quick(f, c, n, v); await f.evaluate(() => rdUse('#2')); await w(600); await T.quick(f, '#2', '황화수소', '1.1'); await w(3000); await T.idle(f);
  // 성적서 초안과 허가증 파일까지
  await f.evaluate(() => rdUse('#1')); await w(500); await f.evaluate(() => rdSetStep('rep')); const rw = await T.rep(p); for (let i = 0; i < 40 && (await rw.evaluate(() => Object.keys(window.__sgsTest.reports()).length)) < 1; i++) await w(500); await w(4000);
  await p.evaluate(async () => { let d = await navigator.storage.getDirectory(); for (const x of [String(new Date().getFullYear()), '허가증', '가람산업(주)']) d = await d.getDirectoryHandle(x, { create: true }); const s = await (await d.getFileHandle('허가증.pdf', { create: true })).createWritable(); await s.write('x'); await s.close(); });
  await T.go(p, '#cal'); await w(2500); await T.go(p, '#forms'); await w(2000); await T.go(p, '#'); await w(1500); const before = await scan('가람산업'); R.chk(before.length > 8 && before.some(x => /^PC/.test(x)), '삭제하기 전에는 여러 곳에 있음', before.length);
  // ① 배출구 하나만 삭제: 그 배출구 것만
  const del = async n => { await p.locator('#fwMain .fw-row').filter({ hasText: n }).first().click(); await w(500); await p.locator('#fwFoot [data-fw-do="del"]').click(); for (let i = 0; i < 80 && ((await T.dirs(p)).some(x => x.includes(n)) || await p.evaluate(() => LVShare.busyOn())); i++) await w(400); await w(500); };
  await del('가람산업(주) #2'); const m1 = await p.evaluate(() => ({ ls: Object.keys(localStorage).flatMap(k => (localStorage.getItem(k).match(/.{60}가람산업\(주\)[^"]*#2.{40}/g) || []).map(x => k + ': ' + x)), side: [...document.querySelectorAll('#sideCur .mr')].map(x => x.innerText.replace(/\s+/g, ' ')) })); R.chk(!m1.ls.length && !m1.side.some(x => /#2/.test(x)) && (await T.dirs(p)).length === 2, '배출구 하나를 지우면 그 배출구의 흔적만 없어짐', m1);
  await del('가람산업(주) #1'); await w(9000); const left = await scan('가람산업'); R.chk(!left.length, '마지막 배출구까지 지우면 9초 뒤에도 공유 폴더와 이 PC 어디에도 사업장 이름이 없음', left);
  R.chk((await scan('견본산업')).filter(x => /^(이름|내용)/.test(x)).length === keep0 && keep0 > 3, '다른 사업장의 파일은 그대로', [keep0, (await scan('견본산업')).filter(x => /^(이름|내용)/.test(x)).length]);
  const rl = await rw.evaluate(() => Object.values(window.__inboxState().reports || {}).length).catch(() => 0); await T.go(p, '#cal'); await w(1500); const cal = await p.evaluate(() => document.querySelector('#lv').innerText.includes('가람산업')); await T.go(p, '#forms'); await w(1500); const fm = await p.evaluate(() => document.querySelector('#fmL').innerText.includes('가람산업')); R.chk(!cal && !fm && rl === 0, '달력·시험기록부·성적서 목록에도 없음', [cal, fm, rl]);
  R.chk(!T.errs.length, '오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); process.exit(0); } })();
