// 달력: 채취일·발급기한이 맞는 날에 나오고, 사업장을 누르면 그 측정 폴더로 감. 성적서가 없는(다른 PC) 측정의 기한은 허가증 항목과 채취일로 계산
//   node verify_js/calendar.cjs <LABVAULT.html>      SHOT=그림.png
const H = require(process.env.HARN || './_flow.cjs');
(async () => { const T = await H.start(), R = H.report('calendar'); try {
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p); await T.make(p, f, { sample: '2026-12-10' }); await p.waitForTimeout(2000);
  // 다른 PC의 측정들: 폴더만 있음
  const D = await p.evaluate(async () => { const R = await navigator.storage.getDirectory(), Y = await R.getDirectoryHandle('2026'), P = await R.getDirectoryHandle('_프로그램용'), C = await P.getDirectoryHandle('회차'); const rd = async (d, n) => (await (await d.getFileHandle(n)).getFile()).text(), wr = async (d, n, t) => { const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(t); await w.close(); };
    const src = []; for await (const [n] of Y.entries()) if (n !== '허가증') src.push(n); const idx = JSON.parse(await rd(P, '측정목록.json')), items = [...idx.items], rid = idx.items[0].rid;
    const list = [['견본산업(주)', '2026-12-10', 0], ['(주)가나다', '2026-12-17', 0], ['견본산업A(주)', '2026-12-17', 0], ['견본산업B(주)', '2026-12-17', 0], ['견본산업C(주)', '2026-12-17', 0], ['견본산업D(주)', '2026-12-17', 0], ['견본산업E(주)', '2026-12-28', 0], ['견본산업F(주)', '2026-12-03', 1], ['견본산업G(주)', '', 0]];
    for (let i = 0; i < list.length; i++) { const [site, day, done] = list[i], fx = t => t.replaceAll('가람산업(주)', site).replaceAll('2026-12-10', day || '2026-12-22').replaceAll('26. 12. 10.', day ? '26. 12. ' + day.slice(8) + '.' : '전').replaceAll('채취 전 ', '채취 전 ').replaceAll(rid, 'R' + i + rid.slice(2)).replaceAll('MAMO-2026-37', 'MAMO-2026-' + (50 + i));
      const cp = async (a, b) => { for await (const [n, x] of a.entries()) { if (x.kind === 'directory') await cp(x, await b.getDirectoryHandle(fx(n), { create: true })); else await wr(b, fx(n), fx(await (await x.getFile()).text())); } };
      const nm = n => /^37\./.test(n) ? (day ? (50 + i) + '. ' : '채취 전 ') + site + ' #1' : fx(n); for (const n of src) { const d = await Y.getDirectoryHandle(nm(n), { create: true }); await cp(await Y.getDirectoryHandle(n), d);
        if (day) { const q = await (await d.getDirectoryHandle('시험기록부')).getDirectoryHandle('_프로그램용'), j = JSON.parse(await rd(q, '측정.json')); j.info.dayHand = '1'; await wr(q, '측정.json', JSON.stringify(j)); }
        if (done) await wr(await d.getDirectoryHandle('성적서', { create: true }), '시험성적서_견본.xlsx', 'x'); }
      for (const it of idx.items) items.push({ ...JSON.parse(fx(JSON.stringify(it))), dir: nm(it.dir), no: it.no && day ? 50 + i : 0 }); const r0 = '가람산업(주) 2026-12-10 회차'; await cp(await C.getDirectoryHandle(r0), await C.getDirectoryHandle(fx(r0), { create: true })); }
    await wr(P, '측정목록.json', JSON.stringify({ v: 1, items })); return items.length; });
  await p.evaluate(() => { localStorage.removeItem('lv-meta-v1'); }); await T.go(p, '#'); await p.reload(); await p.waitForTimeout(4000);
  await p.click('.side [data-cal]'); await p.waitForSelector('.cal', { timeout: 20000 }); await p.evaluate(() => { history.replaceState(null, '', '#cal=2026-12'); calPaint(); calLoad(); });
  await p.waitForFunction(() => Object.keys(CAL.due).length >= 16 && !CAL.busy, null, { timeout: 60000 }).catch(() => {}); await p.waitForTimeout(800);
  const at = d => p.evaluate(d => [...document.querySelectorAll(`[data-cal-day="${d}"] .cal-e, [data-cal-day="${d}"] .cal-m`)].map(x => x.innerText.replace(/\s+/g, ' ')), d);
  const due = await p.evaluate(() => CAL.due), L = await p.evaluate(() => calList()), exp = await p.evaluate(() => { const w = frames.report.contentWindow; return w.__lvDue({ days: ['2026-12-17'], items: ['dust', 'h2s', 'hcl', 'nh3'] }); });
  const d10 = await at('2026-12-10'), d17 = await at('2026-12-17'), g = L.find(o => o.site === '(주)가나다' && o.stack === '#1');
  R.chk(d10.some(t => /^견본산업 #1 #2/.test(t)) && d10.some(t => /^가람산업 #1 #2/.test(t)), '채취일 칸에 사업장과 배출구', d10);
  R.chk(d17.length === 4 && /외 \d건/.test(d17[3]), '많은 날은 세 줄과 「외 n건」', d17);
  R.chk(g && g.due === exp && /^202[67]-/.test(exp), '성적서가 없는 측정의 기한 = 성적서 화면의 계산', [g, exp]);
  const F = L.filter(o => o.site === '견본산업F(주)'); R.chk(F.length === 2 && F.every(o => o.done), '발급완료는 따로 표시', F);
  R.chk(L.filter(o => o.site === '견본산업G(주)').every(o => o.none && !o.due && !o.days.length), '채취 전 측정은 날짜 칸에 넣지 않음', L.filter(o => o.site === '견본산업G(주)'));
  R.chk(await p.evaluate(() => /성탄절/.test(document.querySelector('[data-cal-day="2026-12-25"]').innerText) && document.querySelector('[data-cal-day="2026-12-25"]').classList.contains('off')), '공휴일 이름');
  await p.click('[data-cal-day="2026-12-17"]'); await p.waitForTimeout(300); const side = await p.evaluate(() => document.querySelector('.cal-p').innerText); R.chk(/26\. 12\. 17\. \(목\)/.test(side) && (side.match(/견본산업[A-D]\(주\)/g) || []).length >= 4, '누른 날의 모든 측정이 오른쪽에', side.slice(0, 300));
  R.chk(await p.evaluate(() => { const rid = d => 'R' + new Date(d + 'T10:00:00').getTime().toString(36), M = s => ({ none: true, info: { sample: s } }), m = { dir: '12. 견본산업(주) #1', rid: rid('2026-12-03') }; return calNoDay(m, M('2026-12-03')) && !calNoDay(m, M('2026-12-04')) && !calNoDay(m, { ...M('2026-12-03'), none: false }); }), '번호만 있는 폴더: 만든 날 그대로인 임시 날짜는 채취일로 안 봄');
  if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT });
  await p.click('[data-cal-go="1"]'); await p.waitForTimeout(1500); const jan = await p.evaluate(() => [document.querySelector('.cal-h h1').innerText, [...document.querySelectorAll('.cal-e.d')].map(x => x.innerText.replace(/\s+/g, ' '))]); R.chk(jan[0] === '2027년 1월' && jan[1].length > 0, '다음 달: 기한이 나옴', jan); if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT.replace('.png', '2.png') });
  await p.reload(); await p.waitForSelector('.cal-h h1', { timeout: 20000 }); R.chk(await p.evaluate(() => document.querySelector('.cal-h h1').innerText) === '2027년 1월', '새로고침해도 보던 달');
  await p.focus('[data-cal-day="2027-01-31"]'); await p.keyboard.press('ArrowRight'); await p.waitForTimeout(300); R.chk(await p.evaluate(() => [CAL.day, document.activeElement.dataset.calDay].join()) === '2027-02-01,2027-02-01', '화살표로 다음 달');
  await p.click('[data-cal-go="0"]'); await p.waitForTimeout(1500); await p.evaluate(() => { history.replaceState(null, '', '#cal=2026-12'); calPaint(); }); await p.waitForTimeout(300); await p.click('[data-cal-day="2026-12-17"]'); await p.locator('.cal-p [data-cal-m]', { hasText: '#1' }).first().click(); await p.waitForTimeout(2500);
  R.chk(await p.evaluate(() => where().v === 'home' && /#1$/.test(FW.path[1] || '')), '누르면 그 측정 폴더', await p.evaluate(() => [location.hash, FW.path]));
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('  ✕ 끝까지 돌지 못함', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
