// 허가증 읽을 쪽 선택 시험 (v3.0): 여러 쪽 PDF를 넣으면 먼저 「허가증에서 읽을 쪽」 창 (허가배출기준 표 쪽을 찾아 미리 적어 둠)
//   node verify_js/permit_pages.cjs <시험기록부.html> <임시 폴더>      값은 모두 합성 (견본산업(주))
const { chromium } = require('playwright'); const path = require('path'); const fs = require('fs'); const { pathToFileURL } = require('url');
const [html, out] = process.argv.slice(2); if (!html || !out) { console.error('쓰는 법: node verify_js/permit_pages.cjs <시험기록부.html> <임시 폴더>'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 400) : ''); } };
const PG = 'page-break-after:always';
const PDF = `<!doctype html><meta charset="utf-8"><style>body{font-size:11px;margin:30px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #000;padding:4px 6px}</style>
<div style="${PG}"><h2>대기오염물질 배출시설 설치허가 검토 결과서</h2><table><tr><td>상호(사업장)</td><td>견본산업(주)</td><td>대표자</td><td>홍길동</td></tr></table><p>표지와 일반 사항입니다. 이 쪽에는 기준 표가 없습니다.</p></div>
<div style="${PG}"><h3>허가배출기준</h3><table><tr><th>배출구</th><th>방지시설</th><th>오염물질</th><th>단위</th><th>허가배출기준</th></tr>
<tr><td rowspan=2>#C07</td><td rowspan=2>흡착에 의한 시설</td><td>먼지</td><td>mg/Sm³</td><td>8(12)</td></tr><tr><td>벤젠</td><td>ppm</td><td>3</td></tr></table></div>
<div><h3>기타 사항</h3><p>이 쪽에도 기준 표가 없습니다. 운영 관리 일반 사항을 적은 쪽입니다.</p></div>`;
(async () => {
  fs.mkdirSync(out, { recursive: true }); const pdf = path.join(out, 'permit3.pdf');
  const b = await chromium.launch(); const ctx = await b.newContext(); const errs = [];
  const g = await ctx.newPage(); await g.setContent(PDF); await g.pdf({ path: pdf, format: 'A4' }); await g.close();
  const p = await ctx.newPage(); p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForSelector('#rdPermitFile', { state: 'attached', timeout: 120000 });
  await p.setInputFiles('#rdPermitFile', pdf);
  await p.waitForSelector('#modal.open #pmAskIn', { timeout: 60000 });
  const a = await p.evaluate(() => ({ t: document.querySelector('#modalTitle').textContent, v: document.querySelector('#pmAskIn').value, body: document.querySelector('#modalBody').innerText.replace(/\s+/g, ' ') }));
  ok(/읽을 쪽/.test(a.t) && /모두 3쪽/.test(a.body) && a.v === '2', '3쪽 PDF → 읽을 쪽 창 · 허가배출기준 표가 있는 2쪽을 미리 적어 둠', a);
  await p.click('#pmAskNo'); await p.waitForTimeout(500);
  ok(await p.evaluate(() => !pm.permit && pm.state !== 'reading' && !document.querySelector('#modal.open')), '취소 → 읽지 않음');
  await p.setInputFiles('#rdPermitFile', pdf); await p.waitForSelector('#modal.open #pmAskIn', { timeout: 60000 });
  await p.click('#pmAskGo'); await p.waitForFunction(() => pm.permit && pm.state === 'ready', null, { timeout: 120000 });
  const r = await p.evaluate(() => ({ site: pm.permit.site, st: pm.permit.stacks.map(s => s.code + ':' + s.items.map(i => i.name).join('/')) }));
  ok(r.st.length === 1 && /C07/.test(r.st[0]) && /먼지/.test(r.st[0]) && /벤젠/.test(r.st[0]), '「읽기」 → 고른 쪽에서 배출구·물질을 읽음', r);
  await p.waitForFunction(() => document.querySelector('#pmvBox canvas'), null, { timeout: 30000 }).catch(() => {});
  const pmv = await p.evaluate(() => { const e = document.querySelector('.pmc-list'), cv = document.querySelector('#pmvBox canvas'); return { t: e ? e.innerText.replace(/\s+/g, ' ') : '', lim: [...document.querySelectorAll('[data-pm-lim]')].map(x => x.value), cv: cv ? cv.width : 0, lb: (document.querySelector('#pmvLb') || {}).textContent || '', step: (document.querySelector('.rv-stp.on') || {}).innerText || '', rest: !!document.querySelector('#home') && getComputedStyle(document.querySelector('#home')).display !== 'none' }; });
  ok(/허가증 대조/.test(pmv.step) && pmv.lim.includes('8(12)') && /벤젠/.test(pmv.t) && !pmv.rest, '읽은 뒤 「허가증 대조」 단계만 보임 (물질 · 허가배출기준)', pmv);
  ok(pmv.cv > 200 && /PDF 2 \/ 3쪽/.test(pmv.lb), '옆에 허가증 PDF가 그 배출구 쪽으로 보임', pmv);
  await p.fill('[data-pm-lim="#C07|1|0"]', '5'); await p.dispatchEvent('[data-pm-lim="#C07|1|0"]', 'change'); await p.click('[data-pmv="next"]'); await p.waitForTimeout(600);
  const ed = await p.evaluate(() => ({ lim: pm.permit.stacks[0].items[1].limits[0], lb: document.querySelector('#pmvLb').textContent, info: JSON.stringify(window.__labTest.info().permit) }));
  ok(ed.lim === '5' && /"5"/.test(ed.info) && /PDF 3 \/ 3쪽/.test(ed.lb), '허가배출기준을 고치면 기본정보에 반영 · 쪽 넘기기', ed);
  await p.click('#rdStepNext'); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]'); await p.waitForTimeout(500);
  const nx = await p.evaluate(() => ({ o: !!document.querySelector('[data-rd-o="#C07"]'), step: (document.querySelector('.rv-stp.on') || {}).innerText || '', pm: !!document.querySelector('.pmc'), strip: !!document.querySelector('[data-rd-o] .rd-tmsw') }));
  ok(nx.o && /시험기록부/.test(nx.step) && !nx.pm && !nx.strip, '「다음」 → 시료채취·시험기록부 단계 (대조표는 빠짐)', nx);
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`permit_pages: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 700)); process.exit(1); });
