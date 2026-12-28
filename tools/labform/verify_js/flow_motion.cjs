// 폴더 움직임: 새로 들어온 줄만 물들고, 놓은 파일이 폴더로 들어가고, 삭제한 줄이 접힘 · 측정이 없으면 홈으로
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_motion'), shot = process.argv[3]; try {
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p); await T.make(p, f); await T.go(p, '#'); await p.waitForTimeout(1500);
  await p.reload(); await p.evaluate(() => { window.__nw = 0; new MutationObserver(() => { if (document.querySelector('#fwMain .fw-new')) window.__nw++; }).observe(document.body, { subtree: true, childList: true, attributes: true }); }); await p.waitForTimeout(7000);
  const Y = String(new Date().getFullYear()), dir = '37. 가람산업(주) #1', has = n => p.evaluate(n => [...document.querySelectorAll('#fwMain [data-fw-p]')].filter(r => JSON.parse(r.dataset.fwP).pop() === n).map(r => r.className)[0], n);
  R.chk(await p.evaluate(() => window.__nw === 0 && document.querySelectorAll('#fwMain [data-fw-p]').length > 0), '처음 연 화면에서는 아무 줄도 물들지 않음');
  // 측정 폴더를 펼침: 아랫줄은 내려오기만
  await p.evaluate(([y, d]) => fwToggle([y, d]), [Y, dir]); await p.waitForTimeout(50); const a = await has('채취기록부'); R.chk(/fw-in/.test(a) && !/fw-new/.test(a), '펼친 줄은 물들지 않고 내려옴', a);
  await p.waitForTimeout(3000);
  // 파일을 폴더에 놓음
  await p.evaluate(([y, d]) => { const r = [...document.querySelectorAll('#fwMain [data-fw-p]')].find(r => r.dataset.fwP === JSON.stringify([y, d, '성적서'])), b = r.getBoundingClientRect(), dt = new DataTransfer(); dt.items.add(new File(['a'], '메모.txt', { type: 'text/plain' })); const o = { bubbles: true, cancelable: true, dataTransfer: dt, clientX: b.left + 330, clientY: b.top + 90 }; window.__seen = []; new MutationObserver(() => { for (const c of ['.fw-fly', '.fw-got']) if (document.querySelector(c) && !window.__seen.includes(c)) window.__seen.push(c); }).observe(document.body, { subtree: true, childList: true, attributes: true }); r.dispatchEvent(new DragEvent('dragover', o)); window.__over = r.classList.contains('fw-over'); window.__go = () => r.dispatchEvent(new DragEvent('drop', o)); }, [Y, dir]);
  if (shot) { await p.waitForTimeout(170); await p.screenshot({ path: shot + '_m1.png' }); }
  await p.evaluate(() => window.__go()); if (shot) { await p.waitForTimeout(120); await p.screenshot({ path: shot + '_m2.png' }); }
  await p.waitForTimeout(1500); let s = await p.evaluate(() => [window.__over, window.__seen, !!document.querySelector('.fw-fly')]); R.chk(s[0] && s[1].length === 2 && !s[2], '놓은 파일이 폴더로 들어가고 폴더가 받음, 남는 그림 없음', s);
  // 새 줄
  await p.evaluate(([y, d]) => fwToggle([y, d, '성적서']), [Y, dir]); await p.waitForTimeout(2500);
  await p.evaluate(async ([y, d]) => { const h = LVShare.raw(await LVShare.ready(false)); await LVShare.write(h, [y, d, '성적서'], '새것.txt', new Blob(['b'])); await fwLoad(); }, [Y, dir]); await p.waitForTimeout(200); const n = [await has('새것.txt'), await has('메모.txt')]; if (shot) await p.screenshot({ path: shot + '_m3.png' });
  R.chk(/fw-new/.test(n[0]) && !/fw-new/.test(n[1] || ''), '새로 들어온 파일 한 줄만 물듦', n);
  // 삭제
  await p.evaluate(([y, d]) => { window.confirm = () => true; window.__h = []; setInterval(() => { const r = [...document.querySelectorAll('#fwMain [data-fw-p]')].find(r => /새것/.test(r.dataset.fwP)); if (r) window.__h.push(r.offsetHeight); }, 15); fwDo('del', { path: [y, d, '성적서'], name: '새것.txt', kind: 'file' }); }, [Y, dir]); await p.waitForTimeout(2500);
  s = [await p.evaluate(() => [window.__h[0], Math.min(...window.__h)]), await has('새것.txt')]; R.chk(s[0][1] < s[0][0] / 2 && s[1] === undefined, '삭제한 줄이 접히고 사라짐', s);
  // 움직임 줄이기를 켠 PC
  await p.emulateMedia({ reducedMotion: 'reduce' }); await p.evaluate(async ([y, d]) => { const h = LVShare.raw(await LVShare.ready(false)); await LVShare.write(h, [y, d, '성적서'], '셋째.txt', new Blob(['b'])); await fwLoad(); }, [Y, dir]); await p.waitForTimeout(200); s = await has('셋째.txt'); R.chk(s !== undefined && !/fw-new/.test(s), '움직임 줄이기를 켠 PC에서는 움직이지 않음', s);
  // 측정이 없으면 새 측정 화면이 아니라 홈
  await T.go(p, '#work'); f = await T.lf(p); await p.waitForTimeout(800); await f.evaluate(() => { window.confirm = () => true; const b = document.createElement('button'); b.id = 'rdNewRound'; (document.querySelector('#round') || document.body).appendChild(b); b.click(); }); await p.waitForTimeout(1200);
  s = await p.evaluate(() => [location.hash, !!RD(), !document.querySelector('#fw').hidden]); R.chk(!s[0] && !s[1] && s[2], '측정에서 「새 측정」을 누르면 홈', s);
  await p.evaluate(() => { location.hash = '#work'; }); await p.reload(); await p.waitForTimeout(3000); s = await p.evaluate(() => location.hash); R.chk(s === '', '측정이 없는 채로 측정 화면을 열면 홈', s);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
