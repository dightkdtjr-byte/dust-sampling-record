// 움직임: 단계 전환 · 폴더 만들기 · 폴더 들어가기 · 번호가 바뀐 폴더가 미끄러짐 · 발급완료 도장 · 움직임 줄이기
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_anim'), shot = process.argv[3]; try {
  const p = await T.newPage(true); await p.waitForTimeout(2000);
  const watch = () => p.evaluate(() => { window.__fx = {}; if (window.__fxo) return; const A = Element.prototype.animate; Element.prototype.animate = function (k, o) { const c = String(this.className).split(' ')[0]; (window.__fx[c] = window.__fx[c] || []).push([JSON.stringify(k[0]), o.duration]); return A.call(this, k, o); }; window.__fxo = 1; }); const fx = () => p.evaluate(() => window.__fx);
  await watch(); await T.go(p, '#work'); const f = await T.lf(p); await f.evaluate(() => { window.__fx = []; const A = Element.prototype.animate; Element.prototype.animate = function (k, o) { window.__fx.push([this.className, JSON.stringify(k[0])]); return A.call(this, k, o); }; });
  const mk = T.make(p, f, { repno: { '#1': '' } }); if (shot) { await p.waitForSelector('.fx-go', { timeout: 30000 }).catch(() => {}); await p.waitForTimeout(260); await p.screenshot({ path: shot + '_a1.png' }); } await mk; await p.waitForTimeout(1500);
  let a = await fx(); R.chk((a['fx-go'] || []).length === 2 && !(await p.locator('.fx-go').count()), '배출구 둘의 폴더가 만들어져 들어감, 남는 그림 없음', a);
  a = await f.evaluate(() => window.__fx.filter(x => /translateX\(20px\)/.test(x[1])).length); R.chk(a > 0, '다음 단계는 오른쪽에서', a);
  await f.evaluate(() => { window.__fx = []; rdSetStep('info'); }); a = await f.evaluate(() => window.__fx.filter(x => /translateX\(-20px\)/.test(x[1])).length); R.chk(a > 0, '이전 단계는 왼쪽에서', a); await f.evaluate(() => rdSetStep('in'));
  // 폴더의 시험기록부 값이 들어온 것처럼
  await p.waitForTimeout(4500); await f.evaluate(() => { window.__fx = []; const k = Object.keys(rdSeen.m)[0]; rdSeen.m[k] = '예전'; rdTint(); }); a = await f.evaluate(() => window.__fx.length); R.chk(a === 1, '읽어 온 값이 바뀐 줄만 물듦', a);
  // 폴더 화면
  await T.go(p, '#'); await p.waitForTimeout(3000); const Y = String(new Date().getFullYear()); await watch(); const d2 = await p.evaluate(() => FW.ms.map(m => m.dir)); await p.evaluate(async y => { FW.path = [y]; await fwLoad(); }, Y); await p.waitForTimeout(400); a = await fx(); R.chk((a['fw-list'] || []).some(x => /22px/.test(x[0])), '폴더에 들어가면 오른쪽에서', a);
  await watch(); await p.evaluate(async () => { FW.path = []; await fwLoad(); }); await p.waitForTimeout(600); a = await fx(); R.chk((a['fw-list'] || []).some(x => /-22px/.test(x[0])), '나오면 왼쪽에서', a);
  await watch(); await f.evaluate(() => rdSetNo('#2', 'MAMO-2026-99')); await p.evaluate(() => fwLoad()); await p.waitForTimeout(6000); if (shot) await p.screenshot({ path: shot + '_a2.png' }); a = await fx(); const d3 = await p.evaluate(() => [FW.ms.map(m => m.dir), [...document.querySelectorAll('#fwMain .fw-new')].length]); R.chk(d3[0].some(x => /^99\./.test(x)) && (a['fw-row'] || []).some(x => /translate\(/.test(x[0])) && (a.n || []).length >= 1, '번호가 바뀐 폴더가 새 자리로 미끄러지고 이름이 잠깐 파래짐', [d2, d3, a]);
  // 발급완료
  await T.go(p, '#work'); await f.evaluate(() => rdUse('#1')); await T.quick(f, '#1', '먼지', '1.2'); await f.evaluate(() => rdSetStep('rep')); const r = await T.rep(p); await p.waitForTimeout(6000); await watch(); await r.click('#btnIssue'); await p.waitForSelector('.fx-seal', { timeout: 15000 }); await p.waitForTimeout(500); if (shot) await p.screenshot({ path: shot + '_a3.png' }); await p.waitForTimeout(900); if (shot) await p.screenshot({ path: shot + '_a4.png' }); await p.waitForTimeout(2200);
  a = [await fx(), await p.locator('.fx-seal, .fx-go').count(), await r.evaluate(() => document.querySelector('#btnIssue').textContent)]; R.chk(a[0]['fx-seal'] && a[0]['fx-go'] && !a[1] && /발급완료 취소 \(\d\d\. /.test(a[2]), '발급완료: 도장이 찍히고 성적서가 측정으로 들어감, 남는 그림 없음', a);
  a = await r.evaluate(() => [document.querySelector('#f-issueNo').value, document.querySelector('#editTitle').innerText, [...document.querySelectorAll('.xlpaper')].map(e => e.innerText).join(' ').includes(document.querySelector('#f-issueNo').value)]); R.chk(/^MAMO-\d{4}-\d+$/.test(a[0]) && a[1].includes(a[0]) && a[2], '번호를 비우고 발급하면 정해진 번호가 칸·제목·용지에 모두', a); const no = a[0];
  await p.waitForTimeout(7000); a = [await T.dirs(p), await f.evaluate(() => RD.jobs['#1'].info.repno)]; R.chk(a[0].some(x => x.startsWith(no.split('-').pop().padStart(2, '0') + '. ') && /#1$/.test(x)) && a[1] === no, '기본정보와 측정 폴더도 그 번호', a);
  // 취소에는 도장 없음 · 움직임 줄이기
  await watch(); await r.click('#btnIssue'); await p.waitForTimeout(1500); a = await fx(); R.chk(!a['fx-seal'], '발급 취소에는 도장이 없음', a);
  await p.emulateMedia({ reducedMotion: 'reduce' }); await r.click('#btnIssue'); await p.waitForTimeout(1500); a = [await fx(), await r.evaluate(() => document.querySelector('#btnIssue').textContent)]; R.chk(!a[0]['fx-seal'] && /발급완료 취소 \(\d\d/.test(a[1]), '움직임 줄이기를 켠 PC에서는 도장 없이 발급', a);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
