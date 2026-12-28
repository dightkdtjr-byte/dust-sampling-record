// 편의: 자판만으로 기본정보에서 성적서까지 · 빠르게 이어 친 값 · Esc와 Ctrl+Z · 성적서를 떠날 때 저장 · 발급 확인과 취소 확인
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_conv'), shot = process.argv[3]; try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), K = p.keyboard;
  const act = () => f.evaluate(() => { const a = document.activeElement; return a.id || (a.dataset && (a.dataset.rdQ || a.dataset.rdAna || a.dataset.rdStep)) || a.tagName; });
  const till = async (fn, ms = 20000) => { let v; for (let t = 0; t < ms; t += 300) { v = await fn(); if (v) return v; await p.waitForTimeout(300); } return v; };
  await f.evaluate(P => window.__labTest.setPermit(P), H.PERMIT()); await p.waitForTimeout(500); for (const c of ['#1', '#2']) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(400); }
  await f.click('#rdStepNext'); await p.waitForTimeout(500); if (await f.evaluate(() => RD.cur) !== '#1') { await f.click('.ri-st [data-rd-use="#1"]'); await p.waitForTimeout(1200); }
  R.chk(await act() === 'ip-repno', '기본정보에 오면 번호 칸에 커서', await act()); await K.type('MAMO-2026-37', { delay: 20 }); await K.press('Enter'); await p.waitForTimeout(1500);
  let a = await f.evaluate(() => [RD.cur, document.querySelector('#ip-repno').placeholder]); R.chk(a[0] === '#2' && /-38$/.test(a[1]), 'Enter를 누르면 다음 배출구, 예시는 앞 번호 다음', a);
  await f.click('[data-repno-ex]'); await f.focus('#rdInfoSave'); await K.press('Enter'); const seen = await f.evaluate(async () => { const o = []; for (let i = 0; i < 40; i++) { const b = document.querySelector('#rdInfoSave'); if (!b) break; o.push(b.disabled); await new Promise(r => setTimeout(r, 25)); } return o; }); R.chk(seen.every(x => x), '만드는 동안 단추가 다시 살아나지 않음', seen.length);
  await f.waitForSelector('[data-rd-q]'); await T.idle(f); R.chk(/\|/.test(await act()), '시료채취에 오면 첫 최종값 칸에 커서', await act());
  // 빠르게 이어 침 (배출구가 바뀌는 자리 포함)
  for (const d of [15, 60]) { const n = await f.locator('[data-rd-q]').count(), vals = [...Array(n)].map((_, i) => (i + 1.21 + d / 1000).toFixed(3)); await f.evaluate(() => rdUse('#1')); await T.idle(f); await f.locator('[data-rd-q]').first().click(); await K.press('Control+a'); for (const x of vals) { await K.type(x, { delay: d }); await K.press('Enter'); } await p.waitForTimeout(1500); await T.idle(f);
    const got = await f.evaluate(() => [...document.querySelectorAll('[data-rd-q]')].map(e => { const [c, g, r] = e.dataset.rdQ.split('|'); return [e.value, withJob(c, () => (entry.quick[g + '|' + r] || {}).v)]; })); R.chk(got.length === n && got.every((g, i) => g[0] === vals[i] && g[1] === vals[i]), `${d}ms 간격으로 이어 친 값이 그대로`, [vals, got]); }
  // Esc · Ctrl+Z · Ctrl+S
  const q1 = f.locator('[data-rd-q]').nth(1), v0 = await q1.inputValue(); await q1.click(); await K.press('Control+a'); await K.type('9.9'); await K.press('Escape'); R.chk(await q1.inputValue() === v0, 'Esc는 고치기 전 값');
  await K.type('8.8'); await K.press('Enter'); await p.waitForTimeout(600); await K.press('Control+z'); await p.waitForTimeout(800); R.chk(await q1.inputValue() === v0, 'Ctrl+Z는 바로 앞 값', await q1.inputValue());
  await K.press('Control+a'); await K.type('7.7'); await K.press('Control+s'); await p.waitForTimeout(700); R.chk(await f.evaluate(() => RD.stacks.some(c => withJob(c, () => Object.values(entry.quick || {}).some(x => x.v === '7.7')))), 'Ctrl+S는 치던 값 저장');
  // 검증, 성적서까지 자판으로
  await f.locator('[data-rd-q]').last().click(); await K.press('Enter'); await p.waitForTimeout(800); a = [await act()]; await K.press('Enter'); await p.waitForTimeout(700); a.push(await f.evaluate(() => rdStep)); R.chk((a[0] === 'rdStepNext' || a[0] === 'ck') && a[1] === 'ck', '마지막 값에서 Enter 두 번이면 검증', a);
  await T.idle(f); await f.evaluate(() => document.querySelector('.pmc-ft [data-rd-step="rep"]').click()); const r = await T.rep(p); await r.waitForSelector('#preview .xlpaper', { timeout: 30000 }); R.chk(await till(() => r.evaluate(() => (document.querySelector('#f-stack') || {}).value === '#1')), '성적서는 아직 발급하지 않은 맨 앞 배출구부터');
  // 결과를 고치면 시험기록부 값 표시, 떠나면 저장
  await p.waitForTimeout(2500); await r.fill('#f-requestNo', '견본-77'); const c1 = r.locator('#itemTable [data-ik=result]').nth(1), lab = await c1.inputValue(); await c1.fill('1.777'); await p.waitForTimeout(300); a = await r.evaluate(() => [...document.querySelectorAll('.labv:not([hidden])')].map(e => e.textContent)); R.chk(a.length === 1 && a[0] === '시험기록부 ' + lab, '고친 결과 아래에 시험기록부 값', [lab, a]); if (shot) await p.screenshot({ path: shot + '_c1.png' });
  await f.evaluate(() => rdSetStep('in')); a = await till(() => r.evaluate(() => Object.values(window.__sgsTest.reports()).some(x => x.stackCode === '#1' && x.requestNo === '견본-77'))); R.chk(a, '다른 단계로 가면 저장됨');
  a = await till(() => f.evaluate(() => withJob('#2', () => info.reqno) === '견본-77' && !withJob('#2', () => info.ana1))); R.chk(a, '의뢰문서는 빈 다른 배출구에도, 분석기간은 아님');
  // 발급: 빠진 것 묻기, 두 번 눌러도 취소되지 않음, 취소는 물음
  await f.evaluate(() => rdUse('#1')); await T.idle(f); await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(3500); T.dialogs.length = 0; await r.click('#btnIssue', { clickCount: 2, delay: 20 }); await p.waitForTimeout(3000); const D = JSON.stringify(T.dialogs), txt = await r.evaluate(() => document.querySelector('#btnIssue').textContent);
  R.chk(T.dialogs.length === 1 && /분석기간이 빈 회차/.test(D) && /시험기록부와 다른 항목/.test(D) && /^발급완료 \d\d\. /.test(txt), '빠진 것을 한 번 묻고, 두 번 눌러도 발급완료로 남음', [T.dialogs, txt]);
  a = await f.evaluate(() => [...document.querySelectorAll('.rp-st [data-rd-use]')].map(b => !!b.querySelector('svg'))); R.chk(a[0] && !a[1], '발급한 배출구에만 체크', a); if (shot) await p.screenshot({ path: shot + '_c2.png' });
  T.dialogs.length = 0; await r.click('#btnIssue'); await p.waitForTimeout(1500); R.chk(/취소할까요/.test(JSON.stringify(T.dialogs)), '발급 취소는 물음', T.dialogs);
  // 검색
  await T.go(p, '#'); await p.waitForTimeout(2500); await p.fill('#fwQ', '가람 38'); await p.waitForTimeout(1500); a = await p.evaluate(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].map(x => JSON.parse(x.dataset.fwP).pop())); R.chk(/^38\. /.test(a[0] || ''), '낱말로 찾음', a);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
