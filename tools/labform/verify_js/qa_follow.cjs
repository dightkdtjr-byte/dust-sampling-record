// QA/QC 실험자가 이 PC 사용자 이름(설정)을 따라감 · 직접 고른 사람은 그대로 · 사업장을 누르면 큰 단추는 「이어서 하기」, 「새 측정」은 작게
//   node verify_js/qa_follow.cjs <LABVAULT.html>
const H = require('./_flow.cjs'), GA = '가람산업(주)';
(async () => { const T = await H.start(), R = H.report('qa_follow'); try {
  const p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); const f = await T.lf(p), me = () => f.evaluate(() => qa.me);
  const add = async n => { await f.evaluate(() => { location.hash = '#qaqc'; }); await f.waitForSelector('#qaNew'); await f.fill('#qaNew', n); await f.click('#qaAddForm button'); await w(700); };
  const name = async n => { await T.go(p, '#set'); await p.fill('#setWho', n); await p.press('#setWho', 'Tab'); await w(1500); };
  await add('김가람'); await add('홍길동'); R.chk(await me() === '김가람', '처음 넣은 사람이 이 PC 실험자', await me());
  await name('홍길동'); R.chk(await me() === '홍길동', '설정에서 이 PC 사용자 이름을 바꾸면 그 사람의 QA/QC로', await me());
  await T.go(p, '#work'); await f.evaluate(() => { location.hash = '#qaqc'; }); await f.waitForSelector('#qaMe'); await f.selectOption('#qaMe', '김가람'); await w(800); await f.evaluate(() => qaPull()); await w(800); R.chk(await me() === '김가람', 'QA/QC에서 직접 고른 사람은 되돌아가지 않음', await me());
  await name('오미자'); R.chk(await me() === '김가람', '없는 이름이면 그대로', await me()); await T.go(p, '#work'); await add('오미자'); R.chk(await me() === '오미자', '나중에 그 이름을 넣으면 그 사람으로', await me());
  await f.evaluate(() => { location.hash = ''; }); await T.make(p, f, { stacks: ['#1', '#2'], sample: '2026-12-22' }); await T.quick(f, '#1', '황화수소', '1.4'); await w(2500); await T.idle(f); R.chk(await f.evaluate(() => entry.job.qa) === '오미자', '새 측정의 담당은 이 PC 실험자', null);
  await T.go(p, '#'); await p.waitForSelector('.side [data-fw-site]', { timeout: 30000 }); await p.click('.side [data-fw-site]'); await p.waitForSelector('#fwPv [data-new-site]', { timeout: 30000 }); await w(1500);
  const s = await p.evaluate(() => { const g = [...document.querySelectorAll('#fwPv .fp-go')].map(b => b.innerText), n = document.querySelector('#fwPv [data-new-site]'); return { g, small: !n.classList.contains('fp-go'), nh: n.offsetHeight, gh: document.querySelector('#fwPv .fp-go').offsetHeight, kind: document.querySelector('#fwPv .fp-kind').innerText, top: document.querySelector('#newDrop').classList.contains('fill') }; });
  R.chk(s.g.length === 1 && /이어서 하기/.test(s.g[0]) && s.small && s.nh < s.gh && s.kind === '사업장 전체' && s.top, '사업장을 누르면 큰 단추는 「이어서 하기」 하나, 「새 측정」은 작게, 맨 위 단추는 그대로', s);
  if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT });
  await p.click('#fwPv .fp-go'); await w(4000); R.chk(/work|labform/.test(await p.evaluate(() => location.hash)) && await f.evaluate(() => !!RD && RD.stacks.length === 2), '누르면 그 측정이 열림', await p.evaluate(() => location.hash));
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '시험이 끝까지 가지 못함', String(e.stack || e).slice(0, 600)); } R.done(); await T.close(); })();
