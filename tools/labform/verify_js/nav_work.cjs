// 폴더 화면 ↔ 측정 화면: 측정 화면에서 단계를 옮긴 뒤 브라우저 「뒤로」로 돌아오면 보던 폴더 그대로 (한 칸 더 뒤로 가 버리지 않음) · 그 뒤 뒤로·앞으로 단추
//   node nav_work.cjs <LABVAULT.html>      (진짜 측정을 하나 만들어서 봄 · 60초쯤)
process.argv[2] = require('path').resolve(process.argv[2] || process.env.LV || 'work/LABVAULT.html');
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('nav_work'); try {
  const p = await T.newPage(true); await p.waitForTimeout(1500); await T.go(p, '#work'); const f = await T.lf(p); await T.make(p, f, { stacks: ['#1'] });
  await T.go(p, '#'); await p.waitForSelector('#fw.dock:not([hidden]) .fw-row[data-fw-p]', { timeout: 30000 }); await p.waitForTimeout(1500);
  const Y = String(new Date().getFullYear()), dir = '37. 가람산업(주) #1', A = [Y], B = [Y, dir], C = [Y, dir, '시험기록부'];
  const at = () => p.evaluate(() => (location.hash.replace(/^#$/, '') || '(폴더)') + ' ' + (FW.path.join('/') || '(전체)'));
  const to = async q => { await p.evaluate(q => { FW.path = q; FW.file = null; FW.dsel = null; FW.site = ''; fwLoad(); }, q); await p.waitForFunction(q => { const r = document.querySelector('#fwMain [data-fw-p]'); return !document.querySelector('#fwMain .fw-wait') && r && JSON.parse(r.dataset.fwP).slice(0, -1).join('/') === q; }, q.join('/'), { timeout: 15000 }); };
  await to(A); await to(B); await to(C);
  // 측정 화면으로 가서 단계를 두 번 옮김
  await T.go(p, '#work'); await p.waitForTimeout(1500); await f.evaluate(() => rdSetStep('ck')); await p.waitForTimeout(700); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(700);
  const seen = []; for (let i = 0; i < 6; i++) { await p.evaluate(() => history.back()); await p.waitForTimeout(1300); seen.push(await at()); if (/^\(폴더\)/.test(seen[seen.length - 1])) break; }
  await p.waitForTimeout(1200); const home = await at();
  R.chk(home === '(폴더) ' + C.join('/'), '측정 화면에서 브라우저 뒤로: 보던 폴더로 돌아옴 (한 칸 더 가지 않음)', { seen, home });
  const s1 = await p.evaluate(() => ({ back: !document.querySelector('#fwBack').disabled, title: document.querySelector('#fwTitle').textContent, rows: [...document.querySelectorAll('#fwMain [data-fw-p]')].length }));
  R.chk(s1.back && s1.title === '시험기록부' && s1.rows > 0, '돌아온 폴더가 그려져 있고 뒤로 단추가 켜져 있음', s1);
  await p.click('#fwBack'); await p.waitForTimeout(1200); const b1 = await at(); await p.evaluate(() => history.back()); await p.waitForTimeout(1200); const b2 = await at(); await p.evaluate(() => history.forward()); await p.waitForTimeout(1200); const b3 = await at();
  R.chk(b1 === '(폴더) ' + B.join('/') && b2 === '(폴더) ' + A.join('/') && b3 === '(폴더) ' + B.join('/'), '그 뒤 뒤로 단추 → 브라우저 뒤로 → 브라우저 앞으로: 한 폴더씩', [b1, b2, b3]);
  // 왼쪽 칸의 「폴더」로 돌아온 경우 (새 기록): 뒤로 단추는 전 폴더, 브라우저 뒤로는 측정 화면
  await to(C); await T.go(p, '#work'); await p.waitForTimeout(1200); await p.click('#sideTree [data-nav-home]').catch(() => {}); await p.waitForTimeout(400); await T.go(p, '#'); await p.waitForTimeout(1500);
  const c0 = await at(); await p.click('#fwBack'); await p.waitForTimeout(1200); const c1 = await at(); await p.evaluate(() => history.back()); await p.waitForTimeout(1500); const c2 = await at();
  R.chk(/^\(폴더\)/.test(c0) && /^\(폴더\)/.test(c1) && c1 !== c0 && /^#work/.test(c2), '측정 화면에서 새로 돌아온 뒤: 뒤로 단추 = 전 폴더 · 브라우저 뒤로 = 측정 화면', [c0, c1, c2]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
