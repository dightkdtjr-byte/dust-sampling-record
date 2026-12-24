// LABVAULT 한 화면 시험 (v3.0): 측정 화면 옆에 성적서가 누르지 않아도 뜸
//   node verify_js/lv_pane.cjs <LABVAULT.html> [그림 파일 앞머리]
// 허가증(합성, 견본산업(주)) → 배출구 #1 → 먼지 값 입력 → 결과가 나오면 성적서가 자동 작성되고 오른쪽 창에 바로 보임
// → 닫으면 다시 뜨지 않음 → 측정 화면 「보기」로 다시 엶 → 홈으로 가면 창이 없어지고 배경은 홈에만
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
const [html, shot] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/lv_pane.cjs <LABVAULT.html>'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 500) : ''); } };
const DUST = '시험기록부_먼지.xlsx';
const P = { site: '견본산업(주)', permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }] }] };
const DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8',
  '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500',
  '계산과정!A12': '0.4620', '계산과정!B12': '0.4735', '계산과정!D12': '0.4577', '계산과정!E12': '0.4578',
  '계산과정!A13': '0.4553', '계산과정!B13': '0.4671', '계산과정!D13': '0.4530', '계산과정!E13': '0.4532' };
(async () => {
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); }); p.on('dialog', d => d.accept());
  await ctx.addInitScript(() => { window.__LABFORM_TEST = true; });
  await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#home');
  const sky0 = await p.evaluate(() => document.body.classList.contains('app'));
  await p.evaluate(() => { location.hash = '#work'; });
  const A = await (await p.waitForSelector('iframe[title="시험기록부"]', { state: 'attached', timeout: 120000 })).contentFrame();
  await A.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 });
  await A.evaluate(P => { location.hash = ''; window.__labTest.setPermit(P); }, P); await A.waitForTimeout(500);
  if (!(await A.evaluate(() => RD && RD.stacks.includes('#1')))) await A.click('[data-rd-stack="#1"]');   // 배출구가 하나면 자동 선택됨
  await A.waitForTimeout(800);
  await A.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' })));
  ok(!(await p.evaluate(() => document.body.classList.contains('rep'))), '결과가 없을 때는 성적서 창이 뜨지 않음');
  await A.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, DUST); await A.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const cells = Object.keys(DUSTV); for (const c of cells) await A.fill(`[data-ec="${c}"]`, DUSTV[c]);
  await A.press(`[data-ec="${cells[cells.length - 1]}"]`, 'Tab');
  await A.waitForFunction(f => window.__labTest.calcOf(f) && !document.querySelector('#entRes .rcol-h .hint'), DUST, { timeout: 60000 });
  await p.waitForFunction(() => document.body.classList.contains('rep'), null, { timeout: 60000 }).catch(() => {});
  await p.waitForTimeout(1200);
  for (let i = 0; i < 20 && !(await p.evaluate(() => document.body.classList.contains('rep'))); i++) { await p.evaluate(() => repAuto(true)).catch(() => {}); await p.waitForTimeout(2000); }
  const st = await p.evaluate(() => { const f = document.querySelector('iframe[title="성적서"]'), l = document.querySelector('iframe[title="시험기록부"]'), d = f && f.contentDocument, r = f && f.getBoundingClientRect(), lr = l.getBoundingClientRect();
    return { rep: document.body.classList.contains('rep'), t: document.querySelector('#repT').textContent, pane: !!d && d.documentElement.classList.contains('lv-pane'), hash: d && f.contentWindow.location.hash, left: r && Math.round(r.left), lw: Math.round(lr.right), top: d && getComputedStyle(d.querySelector('.topbar')).display, back: d && getComputedStyle(d.querySelector('#btnBack')).display, both: f.classList.contains('on') && l.classList.contains('on'), app: document.body.classList.contains('app') }; });
  ok(st.rep && st.both && /#1/.test(st.t), '성적서 단계를 열면 오른쪽에 #1 성적서', st);
  ok(st.pane && /^#edit/.test(st.hash || '') && st.top === 'none' && st.back === 'none', '오른쪽 창은 성적서만 (위 막대·목록 단추 없음)', st);
  ok(st.left >= st.lw - 2 && st.lw > 500, '측정 화면과 성적서가 나란히 (겹치지 않음)', st);
  const val = await p.evaluate(() => { const d = document.querySelector('iframe[title="성적서"]').contentDocument; return [...d.querySelectorAll('#itemTable input.result')].map(i => i.value).join(); });
  ok(/\d/.test(val), '성적서에 먼지 결과가 입력됨', val);
  await p.waitForFunction(() => { const d = document.querySelector('iframe[title="성적서"]').contentDocument; return d.querySelector('#preview').children.length > 0; }, null, { timeout: 20000 }).catch(() => {});
  const pv = await p.evaluate(() => { const d = document.querySelector('iframe[title="성적서"]').contentDocument, pc = d.querySelector('.previewcol'), ed = d.querySelector('.editor > :not(.previewcol)'); return { prev: pc.getBoundingClientRect().width, kids: d.querySelector('#preview').children.length, form: getComputedStyle(ed).display, txt: d.querySelector('#preview').innerText.replace(/\s+/g, ' ').slice(0, 2000) }; });
  ok(pv.prev > 400 && pv.kids > 0 && pv.form === 'none' && /먼지/.test(pv.txt), '오른쪽 창 = 성적서 엑셀 미리보기 (입력 칸 대신 양식 그대로)', { prev: pv.prev, kids: pv.kids, form: pv.form });
  await p.click('#repEd'); const ed1 = await p.evaluate(() => { const d = document.querySelector('iframe[title="성적서"]').contentDocument; return getComputedStyle(d.querySelector('.editor > :not(.previewcol)')).display !== 'none' && getComputedStyle(d.querySelector('.previewcol')).display === 'none'; });
  ok(ed1, '「수정」 → 발급번호·의뢰문서 입력 칸', ed1); await p.click('#repEd');
  const pmx = await A.evaluate(() => { const e = document.querySelector('[data-rd-o="#1"] .rv-pm'); return e ? e.innerText.replace(/\s+/g, ' ') : ''; }).catch(() => '');
  if (shot) await p.screenshot({ path: shot + '_pane.png' });
  await p.click('#repX'); await p.waitForTimeout(600);
  await A.evaluate(() => { location.hash = ''; window.__labTest.render(); }); await p.waitForTimeout(1500);
  ok(!(await p.evaluate(() => document.body.classList.contains('rep'))), '닫으면 저절로 다시 뜨지 않음');
  const btn = await A.$('[data-rd-report]'); ok(!!btn, '측정 화면 성적서 단계에 「보기」');
  if (btn) { await btn.click(); await p.waitForFunction(() => document.body.classList.contains('rep'), null, { timeout: 20000 }).catch(() => {}); }
  ok(await p.evaluate(() => document.body.classList.contains('rep')), '「보기」 → 다시 오른쪽에');
  await p.waitForTimeout(2500);
  const fit = await p.evaluate(() => { const f = document.querySelector('iframe[title="성적서"]'), d = f.contentDocument, x = d.querySelector('#preview .xlpaper'); return x ? { r: Math.round(x.getBoundingClientRect().right), w: f.clientWidth } : null; });
  ok(fit && fit.r <= fit.w + 2, '미리보기가 창 너비에 맞음 (잘리지 않음)', fit);
  if (shot) await p.screenshot({ path: shot + '_pane2.png' });
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(800);
  const hm = await p.evaluate(() => ({ rep: document.body.classList.contains('rep'), app: document.body.classList.contains('app'), bar: getComputedStyle(document.querySelector('#repBar')).display, fr: [...document.querySelectorAll('iframe.frame')].filter(f => f.classList.contains('on') && getComputedStyle(f).display !== 'none').length }));
  ok(!sky0 && st.app && !hm.rep && !hm.app && hm.bar === 'none' && hm.fr === 0, '홈으로 가면 성적서 창이 없어짐 · 배경은 홈에만', hm);
  const real = errs.filter(e => !/ERR_CONNECTION_REFUSED/.test(e));   // 연결 프로그램이 없을 때 자동 연결 시도가 남기는 기록은 뺀다
  ok(!real.length, '화면 오류 없음', real.slice(0, 3));
  console.log(`lv_pane: 시험 통과 ${pass}/${pass + fail}`);
  await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 800)); process.exit(1); });
