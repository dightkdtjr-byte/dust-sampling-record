// 시험기록부 「전체 인쇄」: 배출구의 값 넣은 항목을 인쇄 창 하나로 · 쪽 나눔이 엑셀 계산과 같음 · 줄 단추 차례(입력, 미리보기, 파일 첨부, 받기) · 미리보기에 마우스를 올리면 메모처럼 이름이 뜸
//   node verify_js/print_all.cjs <LABVAULT.html> [스크린샷 앞머리]
const H = require('./_flow.cjs'), fs = require('fs'), os = require('os'), path = require('path');
const PAGES = { 이황화탄소: 2, PAHs: 10, 'SOx, CO, NOx': 3, VOCs: 25, 먼지: 2, 브로민: 4, 비소: 6, 사이안: 9, 수은: 4, 아세트알데하이드: 4, 암모니아: 19, 염화수소: 4, 이황화메틸: 2, 중금속: 18, 총탄화수소: 5, 페놀: 8, 폼알데하이드: 4, 플루오린: 4, 황화수소: 13 };   // page_audit.py(엑셀 쪽 계산)와 견준 쪽 수
(async () => { const T = await H.start(), R = H.report('print_all'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), shot = process.argv[3];
  // ① 19종 전부: 쪽 수, 빈 쪽 없음, 바깥으로 나가는 글자 없음
  const all = await f.evaluate(async () => { const o = {}; for (const n of Object.keys(FILES)) { const B = await pvRead(await buildFile(n)), L = []; for (const s of B.sheets) L.push(...await sdPages(B, s)); o[n.replace(/^시험기록부_|\.xls[xm]$/g, '')] = [L.length, L.filter(x => !/class="sc[" ]/.test(x.html) && !/<svg|<img/.test(x.html)).length]; await breathe(); } return o; });
  R.chk(Object.keys(all).length === 19 && Object.entries(all).every(([n, x]) => { const k = n === 'CS2' ? '이황화탄소' : Object.keys(PAGES).find(k => n.includes(k)); return x[0] === PAGES[k] && x[1] === (n.includes('SOx') ? 1 : 0); }), '19종: 인쇄 쪽 수가 엑셀 쪽 계산과 같음 · 글자 없는 쪽은 SOx 의 빈 로우데이터 시트뿐 (자료가 없으면 안 찍음)', all);
  await T.make(p, f, {}); await T.quick(f, '#1', '황화수소', '1.2'); await T.quick(f, '#1', '염화수소', '0.5');
  // ② 줄 단추 차례
  const ord = await f.evaluate(() => [...document.querySelectorAll('[data-rd-o="#1"] .rv-r:not(.hd) .rv-c5')].map(c => [...c.querySelectorAll('button')].map(b => ({ t: b.dataset.tip || b.innerText.trim(), x: Math.round(b.getBoundingClientRect().left), y: Math.round(b.getBoundingClientRect().top + b.offsetHeight / 2) }))));
  R.chk(ord.length >= 3 && ord.every(r => r.map(b => b.t).join() === '프로그램에서 입력,미리보기,파일 첨부,받기' && r.every((b, i) => !i || b.x > r[i - 1].x) && r.every(b => Math.abs(b.y - r[0].y) <= 2)), '줄 단추: 프로그램에서 입력, 미리보기, 파일 첨부, 받기 차례로 한 줄', ord);
  // ③ 메모 이름표
  const eye = f.locator('[data-rd-o="#1"] .rv-r:not(.hd) .rv-see').first(); await eye.scrollIntoViewIfNeeded(); await eye.hover(); await f.waitForSelector('#memoTip', { timeout: 3000 });
  const tip = await f.evaluate(() => { const m = document.getElementById('memoTip'), s = getComputedStyle(m), r = m.getBoundingClientRect(), b = document.querySelector('[data-rd-o="#1"] .rv-r:not(.hd) .rv-see').getBoundingClientRect(); return { t: m.textContent, bg: s.backgroundColor, rad: s.borderRadius, sh: s.boxShadow, near: Math.abs(r.left + r.width / 2 - b.left - b.width / 2) < 40 && Math.abs(r.bottom - b.top) < 60, in: r.right <= innerWidth && r.top >= 0, title: !!document.querySelector('.rv-see[title]') }; });
  R.chk(tip.t === '미리보기' && tip.bg === 'rgb(255, 255, 225)' && tip.rad === '0px' && tip.sh === 'none' && tip.near && tip.in && !tip.title, '미리보기 단추에 마우스를 올리면 메모처럼 「미리보기」', tip);
  if (shot) await p.screenshot({ path: shot + '_tip.png' }); await p.mouse.move(5, 5); await p.waitForTimeout(300); R.chk(!(await f.locator('#memoTip').count()), '벗어나면 사라짐');
  // ④ 전체 인쇄: 창 한 번, 값 넣은 두 항목만
  await f.evaluate(() => { window.__pr = []; window.__printHold = fr => { window.__pr.push({ t: fr.contentDocument.title, n: fr.contentDocument.querySelectorAll('.pg').length, txt: fr.contentDocument.body.textContent, html: '<!DOCTYPE html>' + fr.contentDocument.documentElement.outerHTML }); }; });
  await f.click('[data-rd-o="#1"] .rv-oh [data-rd-print]'); await f.waitForFunction(() => window.__pr.length && !printing, null, { timeout: 60000 }); const a = await f.evaluate(() => ({ k: window.__pr.length, ...window.__pr[0], btn: document.querySelector('[data-rd-o="#1"] .rv-oh [data-rd-print]').innerText.trim(), dis: document.querySelector('[data-rd-o="#1"] .rv-oh [data-rd-print]').disabled, toast: document.getElementById('toast').textContent, fold: SHV.busy }));
  R.chk(a.k === 1 && a.n >= 2 && /황화수소/.test(a.txt) && /염화수소/.test(a.txt) && !/먼지 시험|SARTORIUS/.test(a.txt) && /1\.2/.test(a.txt) && /가람산업\(주\)/.test(a.txt) && /가람산업/.test(a.t) && a.btn === '전체 인쇄' && !a.dis && /먼지/.test(a.toast), '전체 인쇄: 인쇄 창 한 번, 값 넣은 항목만, 뺀 항목 이름을 알림', { k: a.k, n: a.n, t: a.t, btn: a.btn, dis: a.dis, toast: a.toast });
  { const tmp = path.join(os.tmpdir(), `print_all_${process.pid}.pdf`), q = await T.ctx.newPage(); await q.setContent(a.html); await q.pdf({ path: tmp, preferCSSPageSize: true, printBackground: true }); const pdf = fs.readFileSync(tmp).toString('latin1'), n = (pdf.match(/\/Type\s*\/Page\b(?!s)/g) || []).length; fs.unlinkSync(tmp); if (shot) { await q.setViewportSize({ width: 794, height: 1123 }); await q.screenshot({ path: shot + '_page.png' }); } await q.close(); R.chk(n === a.n, 'PDF 로 찍어도 쪽 수가 같음 (밀려서 생기는 빈 쪽 없음)', [n, a.n]); }
  // ⑤ 모든 배출구 인쇄 → 두 배출구 모두, 끝나면 보던 배출구 그대로
  const cur = await f.evaluate(() => RD.cur); await T.quick(f, '#2', '암모니아', '3'); await f.evaluate(() => { window.__pr = []; }); await f.click('[data-rd-print=""]'); await f.waitForFunction(() => window.__pr.length && !printing, null, { timeout: 90000 });
  const m = await f.evaluate(() => ({ k: window.__pr.length, n: window.__pr[0].n, nh: /암모니아/.test(window.__pr[0].txt), h: /염화수소/.test(window.__pr[0].txt), o1: /#1/.test(window.__pr[0].txt), o2: /#2/.test(window.__pr[0].txt), cur: RD.cur }));
  R.chk(m.k === 1 && m.nh && m.h && m.o1 && m.o2 && m.n > a.n, '모든 배출구 인쇄: 두 배출구가 한 번에', { m, cur });
  // ⑥ 미리보기 패널의 「인쇄」는 그 기록부만
  await f.evaluate(() => { window.__pr = []; }); await f.locator('[data-rd-o="#1"] .rv-r:not(.hd)', { hasText: '염화수소' }).locator('.rv-see').click(); await f.waitForSelector('#rdPv .pv-page .sd', { timeout: 60000 }); await p.waitForTimeout(700); if (shot) await p.screenshot({ path: shot + '_pv.png' });
  await f.click('#rdPv [data-rd-print-one]'); await f.waitForFunction(() => window.__pr.length && !printing, null, { timeout: 60000 }); const o = await f.evaluate(() => ({ n: window.__pr[0].n, a: /염화수소/.test(window.__pr[0].txt), b: /황화수소/.test(window.__pr[0].txt) }));
  R.chk(o.a && !o.b && o.n >= 1, '미리보기의 「인쇄」: 그 기록부만', o);
  // ⑦ 실제 인쇄 명령까지 (창은 막음)
  const real = await f.evaluate(async () => { delete window.__printHold; let n = 0; const ob = new MutationObserver(l => l.forEach(x => x.addedNodes.forEach(e => { if (e.id === 'printFrame') { const go = () => { e.contentWindow.print = () => n++; }; go(); } }))); ob.observe(document.body, { childList: true }); await printRecs([{ code: RD.cur, fs: [Object.keys(FILES).find(x => /염화수소/.test(x))] }], null); ob.disconnect(); return { n, frames: document.querySelectorAll('#printFrame').length }; });
  R.chk(real.n === 1 && real.frames === 1, '인쇄 명령이 한 번 나감', real);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '시험 멈춤', String(e.stack || e).slice(0, 600)); } await T.close(); process.exit(R.done()); })();
