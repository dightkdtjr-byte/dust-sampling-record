// 미리보기: 내려받을 시험기록부를 시트 모양 그대로 화면에 그림 (넣은 값·계산 결과 포함, 인쇄 영역만, 숨긴 시트 제외)
//   node verify_js/preview.cjs <시험기록부.html> <LABVAULT.html> [스크린샷]
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
(async () => { const [h, lv, shot] = process.argv.slice(2); const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  let pass = 0, fail = 0; const ok = (c, l, d) => { c ? pass++ : fail++; if (!c) console.log('  ✕ ' + l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 500))); };
  await p.goto(pathToFileURL(path.resolve(h)).href + '#test'); await p.waitForFunction(() => typeof FILES === 'object' && typeof renderPreview === 'function', null, { timeout: 60000 });
  const fmt = await p.evaluate(() => [pvNum(0.186, '0.00'), pvNum(1234.5, '#,##0.0'), pvNum(0.256, '0.0%'), pvNum(46112, 'yyyy.mm.dd'), pvNum(3, '0"일"'), pvNum(-2.5, '0.0;[Red]-0.0'), pvNum(12, 'General'), pvNum(0.5, '#.##'), pvNum(1.005, '0.00'), pvNum(46112.75, 'yyyy-mm-dd h:mm')]);
  ok(JSON.stringify(fmt) === JSON.stringify(['0.19', '1,234.5', '25.6%', '2026.03.31', '3일', '-2.5', '12', '.5', '1.01', '2026-03-31 18:00']), '표시 형식', fmt);
  const all = await p.evaluate(async () => { const out = []; for (const f of Object.keys(FILES)) { const B = await pvRead(await buildFile(f)); let cells = 0, bad = 0; const dbg = []; for (const S of B.sheets) { const R = await pvSheetHtml(B, S); cells += (R.html.match(/class="sc[" ]/g) || []).length; if (!/raw/i.test(S.name) && (!(R.w > 50 && R.h > 20) || /pv-empty/.test(R.html))) bad++; if (/기준$/.test(S.name)) bad++; if (bad) dbg.push([S.name, R.w, R.h]); } out.push([f, B.sheets.length, cells, bad, dbg]); } return out; });
  ok(all.length === 19 && all.every(x => x[1] >= 1 && x[2] > 100 && x[3] === 0), '19종 모두 그려짐 · 숨긴 「기준」 시트는 안 나옴', all.filter(x => !(x[1] >= 1 && x[2] > 100 && x[3] === 0)));
  const F = '시험기록부_염화수소.xlsx';
  await p.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=pv'; }, F); await p.waitForSelector('.pv-page .sd', { timeout: 60000 });
  const s1 = await p.evaluate(() => ({ tabs: [...document.querySelectorAll('.pv-tab')].map(x => x.textContent), cur: document.querySelector('.ftab[aria-current="page"]').textContent, t: document.querySelector('.pv-page').innerText, fits: document.querySelector('.pv-fit').getBoundingClientRect().right <= document.querySelector('#pvBox').getBoundingClientRect().right }));
  ok(s1.cur === '미리보기' && s1.tabs.join('|') === '시험기록부|rawdata|계산과정', '「미리보기」 탭 · 시트 탭', [s1.cur, s1.tabs]);
  ok(/시\s*험\s*기\s*록\s*부/.test(s1.t) && /염화수소/.test(s1.t) && /ES 01305/.test(s1.t) && s1.fits, '양식 글자가 보임 · 너비에 맞춤', s1.t.slice(0, 80));
  await p.evaluate(f => { info.site = '가람산업(주)'; wbOf(f).on = true; saveInfo && saveInfo(); }, F).catch(() => {});
  await p.click('[data-pv-sheet="2"]'); await p.waitForFunction(() => /데이터 분석/.test(document.querySelector('.pv-page').innerText));
  ok(await p.evaluate(() => /<데이터 분석>/.test(document.querySelector('.pv-page').innerText)), '시트를 바꾸면 그 시트 · 글자 그대로');
  const z0 = await p.evaluate(() => PV.z); await p.click('[data-pvz="in"]'); const z1 = await p.evaluate(() => PV.z); await p.click('[data-pvz="fit"]'); const z2 = await p.evaluate(() => PV.z);
  ok(z1 > z0 && Math.abs(z2 - z0) < 1e-9, '크게 · 맞춤', [z0, z1, z2]);
  // LABVAULT 안
  const q = await ctx.newPage(); q.on('pageerror', e => errs.push(String(e))); await q.goto(pathToFileURL(path.resolve(lv)).href); await q.evaluate(() => { location.hash = '#work'; });
  const fr = q.frameLocator('iframe[data-app="labform"]'); await fr.locator('#app').waitFor({ timeout: 90000 });
  await q.evaluate(f => { document.querySelector('iframe[data-app="labform"]').contentWindow.location.hash = '#f=' + encodeURIComponent(f) + '&t=pv'; }, F);
  await fr.locator('.pv-page .sd').waitFor({ timeout: 60000 });
  ok(await fr.locator('.pv-tab').count() === 3, 'LABVAULT 안에서도 뜸');
  if (shot) { await q.waitForTimeout(500); await q.screenshot({ path: shot }); }
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`preview: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 900)); process.exit(1); });
