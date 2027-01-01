// 삭제하면 그 측정·배출구·사업장의 기록이 어디에도 남지 않음: 저장 자리마다 남은 것을 셈 (공유 폴더 · 이 PC의 localStorage·IndexedDB · 화면이 기억한 것)
//   node verify_js/del_wipe.cjs <LABVAULT.html> 1|2|3|4      (사업장·값 모두 지어낸 것, 허가증은 지어낸 PDF를 화면으로 읽음)
//   1: 배출구 하나(폴더 화면 오른쪽 단추) → 측정 하나(첫 화면 「측정 삭제」) → 사업장의 마지막 측정(왼쪽 목록 오른쪽 단추). 이웃 측정(다른 사업장·같은 사업장)은 바이트 그대로
//   2: 여러 개 골라 삭제(사업장의 측정 모두) · 폴더 화면 아래 「삭제」 단추 · 진행 창(%)
//   3: 다른 PC: 다른 곳에서 삭제한 측정의 기록을 가진 PC가 폴더를 보면 제 기록을 버리고 폴더를 되살리지 않음 · 탐색기에서 지운 폴더(표식 없음)의 기록을 새 측정에 쓰지 않음
//   4: 허가증을 다시 읽은 뒤 예전 측정을 열면 예전 허가증에서 온 기준은 새 허가증을 따르고 손으로 넣은 기준은 그대로
const H = require('./_flow.cjs'), WL = require('./_wipe.cjs'), SP = require('./_sp_make.cjs');
const PART = process.argv[3] || '1', GA = '가람산업(주)', GY = '견본산업(주)', GN = '(주)가나다';
(async () => { const T = await H.start(), R = H.report('del_wipe ' + PART), T0 = Date.now(); if (process.env.WIPE_LOG) { const c = R.chk; R.chk = (ok, l, d) => { console.error(((Date.now() - T0) / 1000).toFixed(0) + 's', ok ? 'OK' : 'X', l.slice(0, 60)); return c(ok, l, d); }; } const log = t => { if (process.env.WIPE_LOG) console.error(((Date.now() - T0) / 1000).toFixed(0) + 's', t); }; try {
  const p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); const X = await WL.tools(T, p);
  const pdfOf = async (site, stacks, rows) => X.pdf(WL.doc(site, stacks, rows || WL.ROWS()));
  const mk = async (file, stacks, day, vals) => { await X.fresh(file); await X.pick(stacks); await X.make(day); for (const [c, n, v] of vals || stacks.map(c => [c, '황화수소', '1.2'])) await X.quick(c, n, v); await w(2500); await T.idle(X.f); return X.ids(); };
  const draft = async n => { await X.f.evaluate(() => rdSetStep('rep')); const rw = await T.rep(p); await X.till(() => rw.evaluate(n => Object.keys(window.__sgsTest.reports()).length >= n, n), 60); await w(3500); await T.idle(X.f); return rw; };
  const home = async () => { await T.go(p, '#'); await p.waitForSelector('#fwMain .fw-row', { timeout: 20000 }).catch(() => {}); await w(1200); };
  const seen = async () => { await T.go(p, '#cal'); await w(2200); await T.go(p, '#forms'); await w(1500); await home(); };   // 달력·시험기록부 목록도 한 번씩 그려 둠
  const row = n => p.locator('#fwMain .fw-row').filter({ hasText: n }).first();
  const gone = async n => { await X.till(async () => !(await T.dirs(p)).some(x => x.includes(n)) && !(await p.evaluate(() => LVShare.busyOn())), 120); await w(2500); };
  const keysOf = (ids, cs) => (cs || Object.keys(ids.stacks)).flatMap(c => [ids.stacks[c].sh, ids.stacks[c].job]).filter(Boolean);
  const zero = (c, l) => R.chk(X.total(c) === 0, l, X.brief(c));
  const busySpy = () => p.evaluate(() => { window.__bz = []; const o = new MutationObserver(() => { const e = document.querySelector('#lvBusy'); if (e) { const t = e.innerText.replace(/\s+/g, ' ').trim(); if (window.__bz[window.__bz.length - 1] !== t) window.__bz.push(t); } }); o.observe(document.body, { childList: true, subtree: true, characterData: true }); });
  const busyGot = async () => { const b = await p.evaluate(() => window.__bz || []); return { n: b.length, pct: b.some(t => /\d+\s*%/.test(t)), first: b[0] || '', last: b[b.length - 1] || '' }; };
  const dirOf = async n => (await T.dirs(p)).find(x => x.includes(n)), Y = '2026';

  const put = site => p.evaluate(async site => { let d = await navigator.storage.getDirectory(); for (const x of [String(new Date().getFullYear()), '허가증', site]) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle('허가증.pdf', { create: true })).createWritable(); await w.write('x'); await w.close(); }, site);   // 이웃 사업장의 허가증 파일
  const quickSite = async (site, day, v = '1.4') => { await T.go(p, '#work'); await w(800); await T.make(p, X.f, { P: H.PERMIT(site), stacks: ['#1'], repno: {}, sample: day }); await T.quick(X.f, '#1', '황화수소', v); await w(2500); await T.idle(X.f); await put(site); return X.ids(); };   // 빠르게 만드는 이웃 측정 (허가증 값은 시험 도구로 넣음)
  const snap = async l => JSON.stringify(await Promise.all(l.map(X.bytes)));
  const again = site => p.evaluate(async site => { const h = await LVShare.ready(false); let j = null, files = 0; try { j = await LVShare.readJSON(h, [LVShare.safe(site), '허가증', LVShare.P], '허가증.json'); } catch (e) {} try { files = (await LVShare.list(h, [LVShare.safe(site), '허가증'])).length; } catch (e) {} return { j: !!j, files, pv: !!fwPermit(site) }; }, site);
  const menuDel = async (loc, text) => { await busySpy(); await loc.click({ button: 'right' }); await w(400); await (text ? p.locator('#fwMenu button').filter({ hasText: text }).first() : p.locator('#fwMenu [data-m="del"]')).click(); };
  const A_ROWS = [['#A1', '황화수소', '1.2'], ['#A1', '암모니아', '3'], ['#A2', '황화수소', '1.1']];

  if (PART === '1') {
    const nb = await quickSite(GY, '2026-12-21');
    const old = await mk(await pdfOf(GA, ['#A1', '#A2', '#B1']), ['#A1'], '2026-12-10');
    const A = await mk(await pdfOf(GA, ['#A1', '#A2', '#B1']), ['#A1', '#A2'], '2026-12-22', A_ROWS);
    const xb = await SP.form(X.f, '#A1', '염화수소'); await X.drop([['시험기록부_염화수소.xlsx', xb]]); await draft(2); await seen();
    const dN = await dirOf(GY), dO = await dirOf('12. 10. ' + GA), dA1 = await dirOf('12. 22. ' + GA + ' #A1'), dA2 = await dirOf('12. 22. ' + GA + ' #A2');
    const nbAt = [[Y, dN], [Y, '허가증', GY], ['_프로그램용', '회차', GY + ' 2026-12-21 회차']], oldAt = [[Y, dO], ['_프로그램용', '회차', GA + ' 2026-12-10 회차']], pmAt = [Y, '허가증', GA];
    const nb0 = await snap(nbAt), old0 = await snap(oldAt), pm0 = await snap([pmAt]);
    const kA2 = [...keysOf(A, ['#A2']), dA2, '성적서_#A2'], before = await X.census(kA2, [[A.rid, '#A2']]);
    R.chk(dN && dO && dA1 && dA2 && before['공유 폴더 측정 폴더'].length && before['공유 폴더 회차 자료'].length && before['PC localStorage'].length && before['PC IndexedDB'].length && before['화면 기억'].length, '0. 삭제하기 전에는 배출구 #A2 의 기록이 공유 폴더·이 PC·화면에 있음', X.brief(before));
    // 붙여 넣은 기기 자료의 보관함(IndexedDB labform/raw: 열쇠가 작업 표식이라 이름으로는 못 셈): 배출구마다 한 건씩 넣어 두고 건수를 셈
    const rawIds = await (await T.lf(p)).evaluate(async () => { rdStash(); const o = {}; for (const c of RD.stacks) { const j = ((RD.jobs[c] || {}).entry || {}).job; if (j && j.id) { o[c] = j.id; await rawDb.put({ key: j.id + '|시험기록부_염화수소.xlsx|0', grid: [['1.2']], name: '기기 자료', h: 'x' }); } } return o; });
    const rawN = async id => !id ? -1 : await p.evaluate(id => new Promise(ok => { const r = indexedDB.open('labform'); r.onerror = () => ok(-2); r.onsuccess = () => { try { const q = r.result.transaction('raw').objectStore('raw').getAllKeys(); q.onsuccess = () => { ok(q.result.filter(k => String(k).startsWith(id + '|') && !String(k).endsWith('|_mg|')).length); r.result.close(); }; q.onerror = () => ok(-2); } catch (e) { ok(-3); } }; }), id);
    const raw0 = [await rawN(rawIds['#A1']), await rawN(rawIds['#A2'])];
    // ① 배출구 하나: 폴더 화면에서 오른쪽 단추 › 삭제
    await menuDel(row(GA + ' #A2')); await gone(GA + ' #A2'); await seen();
    const bz1 = await busyGot(); R.chk(bz1.n > 1 && bz1.pct, '①-0 삭제하는 동안 진행 창에 %가 보임', bz1);
    zero(await X.census(kA2, [[A.rid, '#A2']]), '① 배출구 하나를 삭제(폴더 화면 오른쪽 단추): 그 배출구의 기록이 저장 자리마다 0');
    const raw1 = [await rawN(rawIds['#A1']), await rawN(rawIds['#A2'])]; R.chk(raw0[0] === 1 && raw0[1] === 1 && raw1[0] === 1 && raw1[1] === 0, '①-3 지운 배출구가 붙여 넣은 기기 자료(이 PC 보관함)도 0건, 남은 배출구 것은 그대로', [rawIds, raw0, raw1]);
    const a1 = await X.census(keysOf(A, ['#A1']), [[A.rid, '#A1']]); R.chk(a1['공유 폴더 측정 폴더'].length && a1['PC localStorage'].length && a1['PC IndexedDB'].length && (await T.dirs(p)).length === 3, '①-1 같은 측정의 다른 배출구(#A1)는 값·성적서 초안까지 그대로', X.brief(a1));
    R.chk(await snap(nbAt) === nb0 && await snap(oldAt) === old0 && await snap([pmAt]) === pm0, '①-2 이웃 측정(다른 사업장 · 같은 사업장의 다른 날)과 허가증은 바이트 그대로', '');
    // ② 측정 하나: 첫 화면 「측정 삭제」
    await p.waitForSelector('[data-cur-del]', { timeout: 20000 }); await busySpy(); await p.click('[data-cur-del]'); await gone('12. 22. ' + GA); await seen();
    const bz2 = await busyGot(); R.chk(bz2.n > 1 && bz2.pct, '②-0 삭제하는 동안 진행 창에 %가 보임', bz2);
    zero(await X.census([A.rid, ...keysOf(A), '2026-12-22 회차', '26. 12. 22. ' + GA], [[A.rid]]), '② 측정 하나를 삭제(첫 화면 「측정 삭제」): 그 측정의 기록이 저장 자리마다 0');
    R.chk(await rawN(rawIds['#A1']) === 0, '②-3 지운 측정이 붙여 넣은 기기 자료(이 PC 보관함)도 0건', await rawN(rawIds['#A1']));
    R.chk(await snap(nbAt) === nb0 && await snap(oldAt) === old0 && await snap([pmAt]) === pm0 && /남깁니다/.test(T.dialogs.at(-1) || ''), '②-1 같은 사업장의 다른 측정이 남아 있어 허가증(읽은 값·원본)은 바이트 그대로, 이웃 측정도 그대로', T.dialogs.at(-1));
    const ag = await again(GA); R.chk(ag.j && ag.files >= 1, '②-2 남은 측정의 사업장 허가증은 그대로 쓸 수 있음', ag);
  }
  if (PART === '2') {
    const nb = await quickSite(GY, '2026-12-21');
    const old = await mk(await pdfOf(GA, ['#A1', '#A2', '#B1']), ['#A1'], '2026-12-10');
    const A = await mk(await pdfOf(GA, ['#A1', '#A2', '#B1']), ['#A1', '#A2'], '2026-12-22', A_ROWS); await draft(2); await seen();
    const dN = await dirOf(GY), nbAt = [[Y, dN], [Y, '허가증', GY], ['_프로그램용', '회차', GY + ' 2026-12-21 회차']], nb0 = await snap(nbAt);
    const b0 = await X.census(['가람산업']); R.chk(b0['공유 폴더 허가증'].length >= 2 && b0['PC IndexedDB'].length >= 2 && b0['PC localStorage'].length >= 5, '0. 삭제하기 전: 사업장의 측정 셋과 허가증(읽은 값·원본·이 PC 사본)이 있음', X.brief(b0));
    // ③ 사업장의 측정을 모두: 폴더 화면에서 여러 개 골라 삭제
    const rows = p.locator('#fwMain .fw-row').filter({ hasText: GA }); const n0 = await rows.count(); await rows.nth(0).click(); for (let i = 1; i < n0; i++) await rows.nth(i).click({ modifiers: ['Control'] }); await w(400);
    const many = await p.evaluate(() => FW.many.size); await menuDel(rows.nth(0)); await gone(GA); await seen(); await w(5000);
    const bz = await busyGot(); R.chk(n0 === 3 && many === 3 && bz.n > 2 && bz.pct && /3개/.test(bz.first + bz.last + T.dialogs.at(-1)), '③-0 측정 폴더 셋을 골라 삭제: 진행 창에 %가 보임', [n0, many, bz]);
    zero(await X.census(['가람산업', A.rid, old.rid, ...keysOf(A), ...keysOf(old)], [[A.rid], [old.rid]]), '③ 사업장의 측정을 모두 삭제(여러 개 고르기): 측정과 허가증(읽은 값·원본·이 PC 사본·기억)까지 사업장 이름이 저장 자리마다 0');
    R.chk(await snap(nbAt) === nb0, '③-1 다른 사업장의 측정·허가증·회차 자료는 바이트 그대로', '');
    const ag = await again(GA), lf = await X.f.evaluate(() => ({ pm: !!pm.permit, rd: !!RD })); R.chk(!ag.j && !ag.files && !ag.pv && !lf.pm && !lf.rd && /허가증도 함께 지워집니다/.test(T.dialogs.at(-1) || ''), '③-2 그 사업장의 다음 측정은 허가증을 다시 읽어야 함 (저장된 허가증·이 PC 사본 없음), 지우기 전에 그렇게 알림', [ag, lf, (T.dialogs.at(-1) || '').slice(-80)]);
    // ④ 왼쪽 목록에서 오른쪽 단추 › 측정 삭제 (사업장의 하나뿐인 측정)
    const G = await quickSite(GN, '2026-12-15'); await draft(1); await seen();
    const side = p.locator('.side .job, .side [data-sw*="가나다"]').first(); R.chk(await side.count() === 1 && X.total(await X.census(['가나다'])) > 8, '④-0 왼쪽 목록에 그 측정이 있음', await p.evaluate(() => document.querySelector('#sideCur').innerText.replace(/\s+/g, ' ').slice(0, 200)));
    await menuDel(side, '측정 삭제'); await gone(GN); await seen(); await w(4000);
    const bz4 = await busyGot(); R.chk(bz4.n > 1 && bz4.pct, '④-00 삭제하는 동안 진행 창에 %가 보임', bz4);
    zero(await X.census(['가나다', G.rid, ...keysOf(G)], [[G.rid]]), '④ 왼쪽 목록에서 삭제(오른쪽 단추 › 측정 삭제): 측정·허가증·성적서 초안까지 저장 자리마다 0');
    R.chk(await snap(nbAt) === nb0, '④-1 다른 사업장은 바이트 그대로', '');
    // ⑤ 폴더 화면 아래 「삭제」 단추: 마지막으로 남은 측정
    await busySpy(); await row(GY).click(); await w(500); await p.locator('#fwFoot [data-fw-do="del"]').click(); await gone(GY); await seen(); await w(4000);
    zero(await X.census(['견본산업', nb.rid, ...keysOf(nb)], [[nb.rid]]), '⑤ 폴더 화면 아래 「삭제」 단추: 마지막 측정까지 지우면 저장 자리마다 0');
    const left = (await T.tree(p, 4)).filter(x => !/^(읽어보기\.txt|기타\/|\d{4}\/|\d{4}\/허가증\/)$/.test(x)); R.chk(!left.length, '⑤-1 공유 폴더에 측정 폴더·허가증 폴더가 하나도 남지 않음', left.slice(0, 8));
  }
  if (PART === '3') {
    // 이 PC(둘째 PC)가 측정을 만들어 기록을 가짐 → 다른 PC가 삭제 → 이 PC가 다시 켜져 폴더를 봄
    const nb = await quickSite(GY, '2026-12-21'); await draft(1);
    const A = await mk(await pdfOf(GA, ['#A1', '#A2', '#B1']), ['#A1', '#A2'], '2026-12-22', A_ROWS); await draft(3); await seen();
    const dN = await dirOf(GY), nbAt = [[Y, dN], [Y, '허가증', GY], ['_프로그램용', '회차', GY + ' 2026-12-21 회차']], nb0 = await snap(nbAt), kA = ['가람산업', A.rid, ...keysOf(A)];
    log('만듦'); const mine0 = await X.census(kA, [[A.rid]]); await w(800); const dump = await X.localDump(); log('떠 둠'); await p.close();
    await X.localWipe(); const p1 = await T.newPage(false); await T.go(p1, '#'); await p1.waitForSelector('#fwMain .fw-row', { timeout: 30000 }); await p1.waitForTimeout(1500);   // 다른 PC: 이 PC 기록이 없는 채로 폴더 화면에서 삭제
    { const rows = p1.locator('#fwMain .fw-row').filter({ hasText: GA }); await rows.nth(0).click(); await rows.nth(1).click({ modifiers: ['Control'] }); await p1.waitForTimeout(400); await rows.nth(0).click({ button: 'right' }); await p1.waitForTimeout(400); await p1.locator('#fwMenu [data-m="del"]').click();
      for (let i = 0; i < 120; i++) { await p1.waitForTimeout(500); if (!(await T.dirs(p1)).some(x => x.includes(GA)) && !(await p1.evaluate(() => LVShare.busyOn()))) break; } await p1.waitForTimeout(2500); }
    const d1 = await T.dirs(p1), marks = await p1.evaluate(async () => { try { let d = await navigator.storage.getDirectory(); for (const x of ['_프로그램용', '삭제']) d = await d.getDirectoryHandle(x); const o = []; for await (const [n, x] of d.entries()) o.push(n + ' ' + (await (await x.getFile()).text()).replace(/\s+/g, ' ')); return o; } catch (e) { return []; } });
    R.chk(d1.length === 1 && marks.length >= 3 && !marks.some(m => /가람/.test(m)), '0. 다른 PC가 삭제: 측정 폴더 둘과 허가증이 지워지고 삭제 표식이 남음 (표식에 사업장 이름은 없음)', [d1, marks.map(m => m.slice(0, 40))]);
    log('다른 PC 삭제 끝'); await p1.close(); await X.localLoad(dump); log('되돌림');
    const p2 = await T.newPage(false), X2 = await WL.tools(T, p2, false); await T.go(p2, '#'); await p2.waitForTimeout(3000);
    log('둘째 PC 켬');
    let lf2 = null; for (let i = 0; i < 80; i++) { lf2 = await p2.evaluate(() => { try { return JSON.parse(localStorage.getItem('labform-round-v1') || 'null'); } catch (e) { return 1; } }); if (!lf2) break; await p2.waitForTimeout(1000); } await p2.waitForTimeout(9000); log('기다림 끝 ' + JSON.stringify(await p2.evaluate(() => ({ seen: [...SWP.seen.keys()], done: [...SWP.done], at: Date.now() - SWP.at, busy: SWP.busy, ms: (FW.ms || []).length, rd: !!RD(), vs: VS.st })).catch(() => null)));
    const inDump = [Object.entries(dump.ls).filter(([k, v]) => kA.some(t => (k + v).includes(t))).length, dump.dbs.reduce((n, D) => n + D.stores.reduce((m, S) => m + S.rows.filter(r => kA.some(t => JSON.stringify(r).includes(t))).length, 0), 0)];
    R.chk(X.total(mine0) > 15 && inDump[0] >= 6 && inDump[1] >= 3, '1. 이 PC에는 지워진 측정의 기록이 남아 있었음 (localStorage 열쇠 수 · IndexedDB 건수)', inDump);
    const c2 = await X2.census(kA, [[A.rid]]); R.chk(X.total(c2) === 0, '2. 폴더를 보면 삭제 표식을 읽고 이 PC의 기록(하던 값·허가증 사본·성적서 초안·보낸 결과·목록)을 버림: 저장 자리마다 0', X.brief(c2));
    const d2 = await T.dirs(p2), t2 = (await T.tree(p2, 3)).filter(x => /가람/.test(x)); R.chk(d2.length === 1 && !t2.length, '3. 지운 측정 폴더·허가증 폴더·회차 자료를 되살리지 않음', [d2, t2]);
    R.chk(JSON.stringify(await Promise.all(nbAt.map(X2.bytes))) === nb0, '4. 다른 사업장의 측정·허가증은 바이트 그대로', '');
    const nbL = await X2.census([nb.rid, ...keysOf(nb)], [[nb.rid]]); R.chk(nbL['공유 폴더 측정 폴더'].length && nbL['PC IndexedDB'].length && nbL['공유 폴더 회차 자료'].length, '5. 다른 사업장의 기록(성적서 초안)은 이 PC에도 그대로', X.brief(nbL).slice(0, 300));
    // 탐색기에서 지운 폴더(표식 없음): 그 측정의 기록을 같은 사업장·채취일·배출구의 새 측정에 쓰지 않음
    const p3 = p2, f3 = await T.lf(p3) || X2.f, w3 = ms => p3.waitForTimeout(ms), mkG = async v => { await T.go(p3, '#work'); await w3(800); const f = await T.lf(p3); await T.make(p3, f, { P: H.PERMIT(GN), stacks: ['#1'], repno: {}, sample: '2026-12-15' }); await T.quick(f, '#1', '황화수소', v); await w3(2500); await T.idle(f); return f; };
    log('탐색기 삭제 시험'); let f = await mkG('1.2'); await f.evaluate(() => rdSetStep('rep')); const rw = await T.rep(p3); for (let i = 0; i < 60 && !(await rw.evaluate(() => Object.values(window.__sgsTest.reports()).some(r => /가나다/.test(JSON.stringify(r))))); i++) await w3(500); await w3(3500); await T.idle(f);
    const E = await f.evaluate(() => { rdStash(); return { rid: RD.id, sh: RD.jobs['#1'].sh.id, job: entry.job.id }; }), dE = (await T.dirs(p3)).find(x => x.includes(GN));
    await T.go(p3, '#'); await w3(1500); await p3.locator('#fwMain .fw-row').filter({ hasText: GY }).first().dblclick().catch(() => {}); await w3(500);
    await p3.evaluate(async path => { await inLabform(w => w.shOpenPath(path)); }, [GY, '2026-12-21 회차', '시험기록부', '#1']); await w3(4000); f = await T.lf(p3); await T.idle(f);   // 다른 측정을 열어 둠 (지울 측정은 열려 있지 않음)
    const cur = await f.evaluate(() => RD && RD.site); await T.go(p3, '#'); await w3(1200);
    await p3.evaluate(async ([y, d]) => { await (await (await navigator.storage.getDirectory()).getDirectoryHandle(y)).removeEntry(d, { recursive: true }); }, [Y, dE]); await w3(14000);   // 탐색기에서 측정 폴더만 지움
    const stale = (await T.tree(p3, 3)).filter(x => /가나다/.test(x) && /^_프로그램용/.test(x)); 
    R.chk(cur === GY && !(await T.dirs(p3)).some(x => x.includes(GN)), '6. 탐색기에서 지운 측정 폴더는 (열어 두지 않았으면) 되살아나지 않음', [cur, await T.dirs(p3)]);
    f = await mkG('2.7'); await f.evaluate(() => rdSetStep('rep')); await w3(9000); await T.idle(f); await T.go(p3, '#'); await w3(4000);
    const N = await f.evaluate(() => { rdStash(); return { rid: RD.id, sh: RD.jobs['#1'].sh.id, q: JSON.stringify(entry.quick || {}), job: entry.job.id }; });
    const sv = await p3.evaluate(async ([site, old]) => { const h = await LVShare.ready(false), R = await LVShare.readJSON(h, [site, '2026-12-15 회차', LVShare.P], '회차.json').catch(() => null), m = await LVShare.readJSON(h, [site, '2026-12-15 회차', '시험기록부', '#1', LVShare.P], '측정.json').catch(() => null); let reps = []; try { for (const e of await LVShare.list(h, [site, '2026-12-15 회차', '성적서', LVShare.P])) { const j = await LVShare.readJSON(h, [site, '2026-12-15 회차', '성적서', LVShare.P], e.name).catch(() => null); if (j && j.report) reps.push(j.report.labRound); } } catch (e) {}
      const M = (FW.ms || []).find(i => i.site === site), meta = M && FW.meta[M.y + '/' + M.dir]; return { rid: R && R.id, mid: m && m.id, mq: JSON.stringify((m && m.entry && m.entry.quick) || {}), reps, meta: meta && meta.round, out: (JSON.parse(localStorage.getItem('suite-results-v2') || '{}').batches || []).filter(b => b.round === old).length }; }, [GN, E.rid]);
    const drafts = await (await T.rep(p3)).evaluate(([a, b]) => { const rs = Object.values(window.__sgsTest.reports()); return [rs.filter(r => r.labRound === a).length, rs.filter(r => r.labRound === b).map(r => (r.items || []).map(i => String(i.result ?? '')).filter(Boolean).join())]; }, [E.rid, N.rid]);
    R.chk(N.rid !== E.rid && N.sh !== E.sh && /2\.7/.test(N.q) && !/1\.2/.test(N.q) && sv.rid === N.rid && sv.mid === N.sh && /2\.7/.test(sv.mq) && !/1\.2/.test(sv.mq), '7. 같은 사업장·채취일·배출구로 새로 만든 측정은 새 측정: 예전 값이 없고 회차 자료(허가증 사본)도 새 측정 것', [E, N, sv]);
    R.chk(!sv.reps.includes(E.rid) && sv.meta === N.rid && sv.out === 0 && drafts[0] === 0 && drafts[1].length === 1 && /2\.7/.test(drafts[1][0]) && !/1\.2/.test(drafts[1][0]), '8. 예전 측정의 성적서 초안·보낸 결과·읽어 둔 상태가 새 측정에 딸려 오지 않음 (새 성적서에는 새 값만)', [sv, drafts, stale]);
    R.chk((await X2.census([E.rid, E.sh, E.job], [[E.rid]]).then(X.total)) === 0, '9. 탐색기에서 지운 예전 측정의 표식이 어디에도 남지 않음', X.brief(await X2.census([E.rid, E.sh, E.job], [[E.rid]])));
  }
  if (PART === '4') {
    const lim = (c, names) => X.f.evaluate(([c, names]) => withJob(c, () => Object.fromEntries(names.map(n => [n, String(info.permit[key(DATA.find(r => r.item === n))] ?? '')]))), [c, names]), NM4 = ['먼지', '황화수소', '염화수소', '암모니아'];
    const openOld = async (round, c) => { await T.go(p, '#'); await w(1200); await p.evaluate(async path => { await inLabform(w => w.shOpenPath(path)); }, [GA, round + ' 회차', '시험기록부', c]); await w(3500); await T.idle(X.f); await w(2500); await T.idle(X.f); };
    const toasts = () => X.f.evaluate(() => { const e = document.querySelector('#toast'); return e ? e.innerText : ''; });
    // 예전에 읽은 허가증으로 만든 측정 (염화수소 3 · 황화수소 5) + 그 측정에서 손으로 넣은 기준(암모니아 15)
    const old = await mk(await pdfOf(GA, ['#A1', '#A2'], WL.ROWS('3', '5')), ['#A1', '#A2'], '2026-12-10', [['#A1', '황화수소', '1.2']]);
    await X.use('#A1'); await X.f.evaluate(() => { info.permit[key(DATA.find(r => r.item === '암모니아'))] = '15'; _saveInfo(); rdStash(); rdSave(); shAuto(); }); await w(2500); await T.idle(X.f); await w(1500); await T.idle(X.f);
    const l0 = await lim('#A1', NM4); R.chk(l0['염화수소'] === '3' && l0['황화수소'] === '5' && l0['암모니아'] === '15' && l0['먼지'] === '10(12)', '0. 예전 허가증으로 만든 측정: 염화수소 3 · 황화수소 5, 손으로 넣은 암모니아 15', l0);
    // 허가증을 다시 읽어 새 측정 (염화수소 2 · 황화수소 4)
    const neo = await mk(await pdfOf(GA, ['#A1', '#A2'], WL.ROWS('2', '4')), ['#A1'], '2026-12-22', [['#A1', '황화수소', '1.3']]);
    const l1 = await lim('#A1', NM4); R.chk(neo.rid !== old.rid && l1['염화수소'] === '2' && l1['황화수소'] === '4' && l1['암모니아'] === '20', '1. 허가증을 다시 읽어 만든 새 측정: 염화수소 2 · 황화수소 4', l1);
    // 예전 측정을 다시 엶 (새로 만들지 않음)
    await openOld('2026-12-10', '#A1'); const o = await X.f.evaluate(() => ({ rid: RD.id, cur: RD.cur, pm: Object.fromEntries(pm.permit.stacks.map(S => [S.code, S.items.map(i => i.name + ' ' + i.limits.join('/')).join(', ')])) }));
    const a1 = await lim('#A1', NM4), a2 = await lim('#A2', NM4);
    R.chk(o.rid === old.rid && a1['염화수소'] === '2' && a1['황화수소'] === '4' && a1['먼지'] === '10(12)' && a2['염화수소'] === '2' && a2['황화수소'] === '4', '2. 예전 측정을 다시 열면 예전 허가증 사본에서 온 기준이 새로 읽은 허가증을 따름 (배출구 둘 다)', [a1, a2]);
    R.chk(a1['암모니아'] === '15' && a2['암모니아'] === '20', '3. 그 측정에서 손으로 넣은 기준(암모니아 15)은 그대로', [a1['암모니아'], a2['암모니아']]);
    const sv = await p.evaluate(async ([site, key]) => { const h = await LVShare.ready(false), R = await LVShare.readJSON(h, [site, '2026-12-10 회차', LVShare.P], '회차.json'), m = await LVShare.readJSON(h, [site, '2026-12-10 회차', '시험기록부', '#A2', LVShare.P], '측정.json'), S = R.permit.stacks.find(x => x.code === '#A2'); return { pm: S.items.map(i => i.name + ' ' + i.limits.join('/')).join(', '), info: JSON.stringify(m.info.permit) }; }, [GA]);
    R.chk(/염화수소 2/.test(sv.pm) && /황화수소 4/.test(sv.pm) && /"2"/.test(sv.info) && /"4"/.test(sv.info) && !/"3"/.test(sv.info) && !/"5"/.test(sv.info), '4. 공유 폴더에 저장된 예전 측정(회차 자료의 허가증 사본 · 배출구 기본정보)도 새 기준', sv);
    const val = await X.f.evaluate(() => withJob('#A1', () => JSON.stringify(entry.quick || {}))); R.chk(/1\.2/.test(val), '5. 넣은 값은 그대로', val);
    // 새 측정을 다시 열면 바뀌는 것이 없음
    await openOld('2026-12-22', '#A1'); const b1 = await lim('#A1', NM4), id2 = await X.f.evaluate(() => RD.id); R.chk(id2 === neo.rid && b1['염화수소'] === '2' && b1['황화수소'] === '4' && b1['암모니아'] === '20' && !/새 허가증 값으로 바꿨습니다/.test(await toasts()), '6. 새 측정을 다시 열 때는 바뀌는 것이 없음', b1);
    // 새 측정의 대조 화면에서 기준을 고치면(황화수소 4.5) 예전 측정을 다시 열 때 그 값도 따름
    await X.f.evaluate(() => rdSetStep('pm')); await w(1200); const inp = X.f.locator('.pmc-s').filter({ has: X.f.locator('[data-pm-s="#A1"], [data-rd-stack="#A1"]') }).locator('input[data-pm-lim][aria-label^="황화수소"]').first();
    const sel = (await inp.count()) ? inp : X.f.locator('input[data-pm-lim][aria-label^="황화수소"]').first(); await sel.fill('4.5'); await sel.dispatchEvent('change'); await w(2500); await T.idle(X.f); await w(1500);
    const pj = await p.evaluate(async site => { const h = await LVShare.ready(false), j = await LVShare.readJSON(h, [site, '허가증', LVShare.P], '허가증.json'); return j.permit.stacks.map(S => S.code + ': ' + S.items.filter(i => i.name === '황화수소').map(i => i.limits.join('/') + (i.skip ? ' 제외' : '')).join()); }, GA);
    await openOld('2026-12-10', '#A2'); const c1 = await lim('#A1', NM4), c2 = await lim('#A2', NM4), whichS = pj.filter(x => /4\.5/.test(x)).map(x => x.split(':')[0]);
    R.chk(whichS.length === 1 && ((whichS[0] === '#A1' && c1['황화수소'] === '4.5' && c2['황화수소'] === '4') || (whichS[0] === '#A2' && c2['황화수소'] === '4.5' && c1['황화수소'] === '4')) && c1['암모니아'] === '15', '7. 대조 화면에서 고친 기준은 사업장 허가증(읽은 값)에 적히고, 예전 측정을 다시 열면 그 값을 따름', [pj, c1, c2]);
  }
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); process.exit(0); })();
