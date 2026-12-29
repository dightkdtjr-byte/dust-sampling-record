// 예전에 만든 「채취 전 사업장 배출구」 폴더(공유 폴더에 이미 있는 것): 화면에는 바로 「분석 전 …」으로 나오고, 손을 놓은 사이 폴더 이름도 바뀜(파일 그대로, 둘로 늘지 않음).
// 채취일·성적서 번호를 넣으면 「채취 26. 12. 20. …」·「37. …」로 바뀜. 넣어 둔 파일은 그대로
//   node word_old.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('word_old'); try {
  const y = String(new Date().getFullYear()), OLD = '채취 전', NEW = '분석 전', A = '가람산업(주)', B = '견본산업(주)', B1 = `${OLD} ${B} #1 재측정`;
  const p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  const dirs = async () => p.evaluate(async y => { const o = []; try { for await (const [n, x] of (await (await navigator.storage.getDirectory()).getDirectoryHandle(y)).entries()) if (x.kind === 'directory' && n !== '허가증') o.push(n); } catch (e) {} return o.sort(); }, y);
  const wait = async (fn, n = 40) => { for (let i = 0; i < n; i++) { if (fn(await dirs())) break; await p.waitForTimeout(500); } await T.idle(f); return dirs(); };
  const memo = (dir) => p.evaluate(async ([y, dir]) => { try { return await (await (await (await (await (await (await navigator.storage.getDirectory()).getDirectoryHandle(y)).getDirectoryHandle(dir)).getDirectoryHandle('채취기록부')).getFileHandle('현장메모.txt')).getFile()).text(); } catch (e) { return null; } }, [y, dir]);
  await T.make(p, f, { repno: {} }); await wait(x => x.length === 2); await p.waitForTimeout(1500); await T.idle(f);
  // 예전 프로그램이 만든 모양으로: 폴더 이름만 「채취 전 …」(안의 파일은 그대로) + 다른 PC가 만든 측정(사람이 뒤에 이름을 붙임) 하나
  const made = await p.evaluate(async ([y, OLD, A, B, B1]) => { const root = await navigator.storage.getDirectory(), Y = await root.getDirectoryHandle(y), P = await root.getDirectoryHandle('_프로그램용'), C = await P.getDirectoryHandle('회차');
    const wr = async (d, n, v) => { const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(v); await w.close(); };
    const cp = async (a, b, fx) => { for await (const [n, x] of a.entries()) { if (x.kind === 'directory') await cp(x, await b.getDirectoryHandle(n, { create: true }), fx); else { const fl = await x.getFile(); await wr(b, n, fx && /\.json$/.test(n) ? fx(await fl.text()) : await fl.arrayBuffer()); } } };
    const idx = JSON.parse(await (await (await P.getFileHandle('측정목록.json')).getFile()).text()), items = [], was = [];
    for (const it of idx.items) { const to = `${OLD} ${it.site} ${it.stack}`; was.push(it.dir); await wr(await (await Y.getDirectoryHandle(it.dir)).getDirectoryHandle('채취기록부'), '현장메모.txt', '메모 ' + it.stack);
      if (it.dir !== to) { await cp(await Y.getDirectoryHandle(it.dir), await Y.getDirectoryHandle(to, { create: true })); await Y.removeEntry(it.dir, { recursive: true }); } items.push({ ...it, dir: to }); }
    const s = items.find(i => i.stack === '#1'), rid = s.rid, fx = t => t.replaceAll(A, B).replaceAll(rid, 'R9' + rid.slice(2));
    await cp(await Y.getDirectoryHandle(s.dir), await Y.getDirectoryHandle(B1, { create: true }), fx); items.push({ ...JSON.parse(fx(JSON.stringify(s))), dir: B1 });
    for await (const [n, x] of C.entries()) if (n.startsWith(A + ' ')) await cp(x, await C.getDirectoryHandle(fx(n), { create: true }), fx);
    await wr(P, '측정목록.json', JSON.stringify({ v: 1, items })); localStorage.removeItem('lv-meta-v1'); return { was, now: items.map(i => i.dir) }; }, [y, OLD, A, B, B1]);
  await T.go(p, '#'); await p.reload(); await p.waitForSelector('#fwMain', { timeout: 30000 }); await p.waitForFunction(() => (FW.ms || []).length === 3, null, { timeout: 40000 }).catch(() => {});
  await p.evaluate(async y => { FW.path = [y]; FW.dsel = ''; await fwLoad(); }, y); await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row.d .t')].filter(e => /\d단계/.test(e.textContent)).length >= 3, null, { timeout: 20000 }).catch(() => {});
  let d = await dirs(); const all = [`${OLD} ${A} #1`, `${OLD} ${A} #2`, B1];
  R.chk(d.join('|') === all.join('|'), '1. 예전 「채취 전 …」 폴더 셋을 둔 채로 프로그램을 다시 엶 (누르고 있는 동안에는 바꾸지 않음)', { d, made });
  const rows = await p.evaluate(() => [...document.querySelectorAll('#fwMain .fw-row.d')].map(e => e.innerText.replace(/\s+/g, ' ')));
  const shown = n => n.replace(OLD, NEW); R.chk(all.every(n => rows.some(t => t.startsWith(shown(n) + ' ') && /\d단계/.test(t))) && !rows.some(t => t.includes(OLD)), '2. 첫 화면 목록에 예전 폴더가 모두 「분석 전 …」으로 (단계와 함께) 나옴', rows);
  const pick = async n => { await p.locator('#fwMain .fw-row[data-fw-p]').filter({ hasText: n }).first().click(); await p.waitForFunction(n => (document.querySelector('#fwPv h3') || {}).textContent === n && /단계 \d단계/.test(document.querySelector('#fwPv').innerText.replace(/\s+/g, ' ')), n, { timeout: 15000 }).catch(() => {}); return p.evaluate(() => document.querySelector('#fwPv').innerText.replace(/\s+/g, ' ')); };
  let pv = await pick(shown(all[1])); R.chk(/배출구 #2/.test(pv) && pv.includes('채취일 ' + NEW) && /이어서 하기/.test(pv), '3. 이 PC에서 하던 예전 폴더: 미리보기의 채취일 칸은 「분석 전」, 「이어서 하기」', pv.slice(0, 160));
  pv = await pick(shown(B1)); R.chk(pv.includes('사업장 ' + B) && pv.includes('채취일 ' + NEW), '4. 다른 PC가 만든 예전 폴더: 미리보기의 채취일 칸은 「분석 전」', pv.slice(0, 160));
  const L = await p.evaluate(() => calList().map(o => [o.site, o.stack, o.none, o.days.length])); R.chk(L.length === 3 && L.every(o => o[2] === true && o[3] === 0), '5. 달력: 예전 폴더도 채취일이 아직 없는 측정으로 봄(날짜 칸에 넣지 않음)', L);
  // 손을 놓은 사이: 하고 있지 않은 예전 폴더의 이름이 바뀜 (하고 있는 측정은 저장할 때)
  const sc = await p.evaluate(() => { const l = document.querySelector('#fwMain').firstElementChild; lastHand = 0; oldNames(); return l.scrollTop; }); for (let i = 0; i < 60; i++) { d = await dirs(); if (d.includes(shown(B1)) && !d.includes(B1)) break; await p.waitForTimeout(500); } await p.waitForTimeout(1500); d = await dirs();
  R.chk(d.length === 3 && d.includes(shown(B1)) && d.includes(all[0]) && d.includes(all[1]) && await memo(shown(B1)) === '메모 #1', '5-1. 손을 놓은 사이 다른 측정의 예전 폴더 이름이 「분석 전 …」으로 (파일 그대로, 하고 있는 측정은 그대로)', d);
  pv = await p.evaluate(() => (document.querySelector('#fwPv h3') || {}).textContent || ''); R.chk(pv === shown(B1), '5-2. 고른 줄도 그대로 따라감', [pv, sc]); await pick(shown(B1));
  // 다른 PC가 만든 예전 폴더에 첫 화면에서 성적서 번호를 넣음
  await p.waitForSelector('#fwPv [data-no-ed]', { timeout: 20000 }); await p.click('#fwPv [data-no-ed]'); await p.keyboard.type('63', { delay: 40 }); await p.keyboard.press('Enter');
  for (let i = 0; i < 80; i++) { d = await dirs(); if (d.some(n => /^63\. /.test(n))) break; await p.waitForTimeout(500); } await p.waitForTimeout(800); d = await dirs();
  R.chk(d.length === 3 && d.includes(`63. ${B} #1 재측정`) && !d.includes(B1) && await memo(`63. ${B} #1 재측정`) === '메모 #1', '6. 예전 폴더에 번호를 넣으면 「63. 사업장 배출구 재측정」 하나로 바뀌고(뒤에 붙인 이름·파일 그대로) 옛 폴더는 없어짐', d);
  // 이 PC에서 하던 측정을 다시 열어 저장: 예전 이름 그대로 씀 (새 「분석 전 …」 폴더를 또 만들지 않음)
  await T.go(p, '#work'); f = await T.lf(p); await p.waitForFunction(() => !!document.querySelector('#crumb .here'), null, { timeout: 20000 }).catch(() => {}); await T.idle(f);
  const hd = await f.evaluate(() => (document.querySelector('.rv-hd p') || {}).innerText || ''), here = await p.evaluate(() => (document.querySelector('#crumb .here') || {}).textContent || '');
  R.chk(hd.includes(NEW) && !hd.includes(OLD) && here === NEW, '7. 예전 폴더의 측정을 열면 상태 글자는 「분석 전」', [hd, here]);
  await f.evaluate(() => { saveInfo(); shAuto(100); }); await p.waitForTimeout(2500); await T.idle(f); d = await dirs();
  R.chk(d.length === 3 && d.includes(shown(all[0])) && d.includes(shown(all[1])) && !d.some(n => n.startsWith(OLD)) && await memo(shown(all[0])) === '메모 #1', '8. 열어서 저장하면 폴더 이름도 「분석 전 …」으로 (둘로 늘지 않고 파일 그대로)', d);
  const dd = `${y}-12-20`, tag = `채취 ${y.slice(2)}. 12. 20.`; await T.day(f, dd); d = await wait(x => x.some(n => n.startsWith(tag))); const cur = await f.evaluate(() => RD.cur), other = cur === '#1' ? '#2' : '#1';
  R.chk(d.length === 3 && d.includes(`${tag} ${A} ${cur}`) && !d.includes(`${NEW} ${A} ${cur}`) && d.includes(`${NEW} ${A} ${other}`) && await memo(`${tag} ${A} ${cur}`) === '메모 ' + cur, '9. 채취일이 정해지면 예전 폴더가 「채취 26. 12. 20. …」로 (파일 그대로, 다른 배출구는 그대로)', d);
  await f.evaluate(async o => { await rdUse(o); }, other); await p.waitForTimeout(500);
  const r = await f.evaluate(o => rdSetNo(o, 'MAMO-2026-37'), other); d = await wait(x => x.some(n => /^37\./.test(n)));
  R.chk(d.length === 3 && d.includes(`37. ${A} ${other}`) && !d.some(n => / 전 /.test(n)) && await memo(`37. ${A} ${other}`) === '메모 ' + other, '10. 예전 폴더에 번호를 넣으면 「37. 사업장 배출구」로 (파일 그대로, 옛 폴더는 없어짐)', { d, r });
  await f.evaluate(() => { info.repno = ''; info.repnoAt = noStamp(info.repnoAt); saveInfo(); shAuto(100); }); d = await wait(x => !x.some(n => /^37\./.test(n)));
  R.chk(d.length === 3 && d.includes(`${NEW} ${A} ${other}`) && await memo(`${NEW} ${A} ${other}`) === '메모 ' + other, '11. 번호를 지우면(채취일 없음) 프로그램이 새로 붙이는 앞머리는 「분석 전」', d);
  R.chk(!T.errs.length, '오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); process.exitCode = 1; } R.done(); await T.close(); })();
