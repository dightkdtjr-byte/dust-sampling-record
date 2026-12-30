// 채취일을 아직 안 넣은 새 측정: 화면 글자와 폴더 이름이 「분석 전」 (「채취 전」이 아님) → 채취일 → 번호
//   node word_new.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('word_new'); try {
  const y = String(new Date().getFullYear()), OLD = '채취 전', NEW = '분석 전';
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const dirs = async () => p.evaluate(async y => { const o = []; try { for await (const [n, x] of (await (await navigator.storage.getDirectory()).getDirectoryHandle(y)).entries()) if (x.kind === 'directory' && n !== '허가증') o.push(n); } catch (e) {} return o.sort(); }, y);
  const wait = async (fn, n = 40) => { for (let i = 0; i < n; i++) { if (fn(await dirs())) break; await p.waitForTimeout(500); } await T.idle(f); return dirs(); };
  await T.make(p, f, { repno: {} }); let d = await wait(x => x.length === 2);
  R.chk(d.join('|') === `${NEW} 가람산업(주) #1|${NEW} 가람산업(주) #2`, '1. 번호·채취일이 없는 새 측정 폴더는 「분석 전 사업장 배출구」', d);
  const hd = await f.evaluate(() => (document.querySelector('.rv-hd p') || {}).innerText || ''); R.chk(hd.includes(NEW) && !hd.includes(OLD), '2. 시험기록부 화면 머리의 상태 글자 「분석 전」', hd);
  const here = await p.evaluate(() => (document.querySelector('#crumb .here') || {}).textContent || ''); R.chk(here === NEW, '3. 위 막대의 상태 글자 「분석 전」', here);
  // 첫 화면: 폴더 줄과 미리보기
  await T.go(p, '#home'); await p.evaluate(async y => { FW.path = [y]; FW.dsel = ''; await fwLoad(); }, y); await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row.d .t')].some(e => /(?:\d단계|결과)/.test(e.textContent)), null, { timeout: 15000 }).catch(() => {});
  const rows = await p.evaluate(() => [...document.querySelectorAll('#fwMain .fw-row.d')].map(e => e.innerText.replace(/\s+/g, ' ')));
  R.chk(rows.filter(t => t.startsWith(NEW + ' 가람산업(주) #') && /(?:\d단계|결과)/.test(t)).length === 2, '4. 첫 화면 목록에 「분석 전 …」 폴더가 측정으로(단계와 함께) 나옴', rows);
  await p.locator('#fwMain .fw-row[data-fw-p]').filter({ hasText: / 전 가람산업\(주\) #2/ }).first().click(); await p.waitForTimeout(600);
  const pv = await p.evaluate(() => document.querySelector('#fwPv').innerText.replace(/\s+/g, ' ')); R.chk(/배출구 #2/.test(pv) && pv.includes('채취일 ' + NEW) && !pv.includes(OLD), '5. 미리보기의 채취일 칸 「분석 전」', pv.slice(0, 200));
  const home = await p.evaluate(() => document.body.innerText); R.chk(home.includes(NEW) && !home.includes(OLD), '6. 첫 화면 어디에도 「채취 전」이 없음', (home.match(/.{0,20}채취 전.{0,20}/g) || []).slice(0, 4));
  // 달력: 날짜 칸에 넣지 않는 측정으로 봄
  const L = await p.evaluate(() => calList().map(o => [o.site, o.stack, o.none, o.days.length]));
  R.chk(L.length === 2 && L.every(o => o[2] === true && o[3] === 0), '7. 달력: 「분석 전」 측정은 채취일이 아직 없는 것으로 봄', L);
  // 채취일 → 번호
  await T.go(p, '#work'); const dd = `${y}-12-20`, tag = `채취 ${y.slice(2)}. 12. 20.`;
  await T.day(f, dd); d = await wait(x => x.some(n => n.startsWith(tag))); const cur = await f.evaluate(() => RD.cur), other = cur === '#1' ? '#2' : '#1';
  R.chk(d.length === 2 && d.includes(`${tag} 가람산업(주) ${cur}`) && d.includes(`${NEW} 가람산업(주) ${other}`), '8. 채취일을 넣은 배출구만 「채취 26. 12. 20. …」, 다른 배출구는 「분석 전 …」 그대로', d);
  const here2 = await p.evaluate(() => (document.querySelector('#crumb .here') || {}).textContent || '');
  R.chk(/\d\d\. 12\. 20\..* 측정$/.test(here2) && !here2.includes(NEW) && !here2.includes(OLD), '9. 채취일이 정해지면 위 막대의 상태 글자가 날짜로 바뀜', here2);
  await f.evaluate(async o => { await rdUse(o); }, other); await p.waitForTimeout(500);
  const r = await f.evaluate(o => rdSetNo(o, 'MAMO-2026-37'), other); d = await wait(x => x.some(n => /^37\./.test(n)));
  R.chk(d.length === 2 && d.includes(`37. 가람산업(주) ${other}`) && !d.some(n => n.startsWith(NEW)), '10. 「분석 전 …」 폴더에 번호를 넣으면 「37. 사업장 배출구」 하나로 (둘이 되지 않음)', { d, r });
  await f.evaluate(() => { info.repno = ''; info.repnoAt = noStamp(info.repnoAt); saveInfo(); shAuto(100); }); d = await wait(x => !x.some(n => /^37\./.test(n)));
  R.chk(d.length === 2 && d.includes(`${NEW} 가람산업(주) ${other}`), '11. 번호를 지우면(채취일도 없음) 다시 「분석 전 …」', d);
  R.chk(!T.errs.length, '오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); process.exitCode = 1; } R.done(); await T.close(); })();
