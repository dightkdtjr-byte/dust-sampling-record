// 브라우저 뒤로·앞으로 = 전 탭·전 폴더 · 왼쪽 칸 오른쪽 단추 메뉴
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_back'), shot = process.argv[3]; try {
  const p = await T.newPage(true); await p.waitForTimeout(2500); await T.go(p, '#work'); const f = await T.lf(p); await T.make(p, f);
  const st = () => f.evaluate(() => rdStep), bk = async d => { await p.evaluate(d => history.go(d), d); await p.waitForTimeout(1500); return [await p.evaluate(() => location.hash), await st()]; };
  await f.evaluate(() => rdSetStep('ck')); await p.waitForTimeout(600); await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(6000);
  let a = [await bk(-1), await bk(-1), await bk(-1)]; R.chk(a.map(x => x[1]).join() === 'ck,in,info' && a.every(x => x[0] === '#work'), '성적서에서 뒤로: 검증, 시료채취·시험기록부, 기본정보', a);
  a = [await bk(1), await bk(1)]; R.chk(a.map(x => x[1]).join() === 'in,ck', '앞으로: 다시 그 탭', a);
  // 폴더 화면
  await T.go(p, '#'); await p.waitForTimeout(3000); const Y = String(new Date().getFullYear()), dir = '37. 가람산업(주) #1', at = () => p.evaluate(() => FW.path.join('/')), to = async q => { await p.evaluate(async q => { FW.path = q; await fwLoad(); }, q); await p.waitForTimeout(500); };
  await to([Y, dir]); await to([Y, dir, '성적서']); a = []; for (const d of [-1, -1, 1]) { await p.evaluate(d => history.go(d), d); await p.waitForTimeout(1200); a.push(await at()); } R.chk(a.join('|') === `${Y}/${dir}||${Y}/${dir}`, '폴더 화면에서 뒤로·앞으로: 전 폴더', a);
  await to([]);
  // 왼쪽 칸 메뉴
  const menu = async sel => { await p.locator(sel).first().click({ button: 'right' }); await p.waitForTimeout(300); return p.evaluate(() => [...document.querySelectorAll('#fwMenu button')].map(b => b.textContent)); };
  a = await menu('#sideCur .job[data-stack="#2"]'); R.chk(a.join() === '열기,폴더 보기,측정 삭제', '진행 중인 측정의 메뉴', a); if (shot) await p.screenshot({ path: shot + '_menu.png' });
  a = await menu('#sideTree [data-fw-site]'); R.chk(a[1] === '새 측정' && a.length === 4 && a.slice(2).every(x => /#\d \(.*\) 삭제$/.test(x)), '사업장의 메뉴: 측정마다 삭제', a);
  a = await menu('#sideTree [data-fw-go=\'["' + Y + '"]\']'); R.chk(a.join() === '열기,새 폴더', '연도 폴더는 삭제가 없음', a);
  await menu('#sideCur .job[data-stack="#2"]'); await p.click('#fwMenu .d'); await p.waitForTimeout(6000); a = [await T.dirs(p), await f.evaluate(() => RD.stacks.join()), T.dialogs.at(-1)]; R.chk(a[0].length === 1 && a[1] === '#1' && /#2/.test(a[2]), '왼쪽 메뉴에서 #2 만 삭제', a);
  await p.evaluate(async () => { const h = LVShare.raw(await LVShare.ready(false)); await h.getDirectoryHandle('공용 자료', { create: true }); await fwLoad(); }); await p.waitForTimeout(800); a = await menu('#sideTree [data-fw-go=\'["공용 자료"]\']'); await p.click('#fwMenu .d'); await p.waitForTimeout(2500); R.chk(a.join() === '열기,새 폴더,이름 바꾸기,폴더 삭제' && !(await p.locator('#sideTree [data-fw-go=\'["공용 자료"]\']').count()), '직접 만든 폴더는 왼쪽에서 삭제', a);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
