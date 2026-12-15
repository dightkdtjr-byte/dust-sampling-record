// 검증 방식 28: 기본정보 넣기. 손으로 넣은 값(A)과 허가증에서 읽은 값(B)으로 기록부를 내려받아 prefill_test.py가 엑셀을 확인한다
//   node prefill.js <시험기록부.html> <결과 폴더>
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path');
const PERMIT = { id: 'pm_test1', site: '(주)가나다', permitNo: '제2026-12호', periods: [{ label: '~26.8', start: null, end: '2026-08' }, { label: '26.8~', start: '2026-08' }],
  stacks: [{ code: '#A1', items: [
    { name: '먼지', unit: 'mg/Sm³', limits: ['10(12)', '8(12)'], masterId: 'dust' },
    { name: '질소산화물(NO2로서)', unit: 'ppm', limits: ['50(12)', '40(12)'], masterId: 'nox', tms: true },
    { name: '황산화물(SO2로서)', unit: 'ppm', limits: ['30(12)', '20 (12 %)'], masterId: 'so2' },
    { name: '크롬화합물(Cr로서)', unit: 'mg/Sm³', limits: ['0.1', '0.1'], masterId: 'cr' },
    { name: '납 및 그 화합물', unit: 'mg/Sm³', limits: ['0.5(12)', '0.4(12)'], masterId: null },
    { name: '벤조(a)피렌', unit: 'mg/Sm³', limits: ['0.05', '0.05'], masterId: 'bap' },
    { name: '벤젠', unit: 'ppm', limits: ['6', '4'], masterId: 'benzene' },
    { name: '염화비닐', unit: 'ppm', limits: ['0.2', '0.1'], masterId: 'vcm' },
    { name: '불소화합물(F로서)', unit: 'ppm', limits: ['2', '2'], masterId: 'f' },
    { name: '암모니아', unit: 'ppm', limits: ['20(12)', '16(12)'], masterId: 'nh3' },
    { name: '수은화합물', unit: 'mg/Sm³', limits: ['0.05(12)', '0.04(12)'], masterId: 'hg' },
    { name: '황화수소', unit: 'ppm', limits: ['', '해당없음'], masterId: 'h2s' },
    { name: '총탄화수소', unit: 'ppm', limits: ['100', '1,000'], masterId: 'thc' },
    { name: '이황화탄소', unit: 'ppb', limits: ['9000', '8000 (12)'], masterId: 'cs2' },
    { name: '악취', unit: '배', limits: ['500', '500'], masterId: null },
  ] }, { code: '#A2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['30', '30'], masterId: 'dust' }] }] };
// 이름에 HTML을 넣은 허가증: 화면에 글자로만 나와야 함
const EVIL = { id: 'pm_evil', site: '<img src=x onerror="window.__xss=1">', permitNo: '1', periods: [], stacks: [{ code: '<b onmouseover=window.__xss=2>#9</b>', items: [{ name: '먼지', unit: 'mg/Sm3<img src=x onerror="window.__xss=3">', limits: ['5'], masterId: 'dust' }] }] };
const PAGE = { id: 'pg_t1', sampleDate: '2026-11-20', receiptDate: '2026.11.21.', analysisStart: '2026-11-23', analysisEnd: '2026-11-27' };
// 시험용 허가증 PDF (가짜 사업장): 표 괘선·글자가 있는 PDF를 브라우저 인쇄로 만듦
const PDF_HTML = `<!doctype html><meta charset="utf-8"><style>body{font-size:11px;margin:30px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #000;padding:4px 6px}</style>
<h2>대기오염물질 배출시설 설치허가 검토 결과서</h2><table><tr><td>상호(사업장)</td><td>라마바산업(주)</td><td>대표자</td><td>홍길동</td></tr><tr><td>소재지</td><td>○○시 ○○로 1</td><td>사업자등록번호</td><td>000-00-00000</td></tr></table>
<h3>허가배출기준</h3><table><tr><th>배출구</th><th>방지시설</th><th>오염물질</th><th>단위</th><th>허가배출기준</th></tr>
<tr><td rowspan=3>#C07</td><td rowspan=3>흡착에 의한 시설</td><td>먼지</td><td>mg/Sm³</td><td>8(12)</td></tr><tr><td>이황화탄소</td><td>ppm</td><td>7(12)</td></tr><tr><td>벤젠</td><td>ppm</td><td>3</td></tr>
<tr><td>#C08</td><td>여과집진시설</td><td>먼지</td><td>mg/Sm³</td><td>10(12)</td></tr></table>`;
(async () => {
  const [file, outDir] = process.argv.slice(2); fs.mkdirSync(outDir, { recursive: true });
  const browser = await chromium.launch(); const ctx = await browser.newContext({ acceptDownloads: true });
  const page = await ctx.newPage(); const errors = []; page.on('pageerror', e => errors.push(String(e))); page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
  page.on('dialog', d => d.accept());
  const dl = async (sel, name) => { const [d] = await Promise.all([page.waitForEvent('download', { timeout: 240000 }), page.click(sel)]); await d.saveAs(path.join(outDir, name)); };
  const go = async f => { await page.evaluate(x => { location.hash = x ? '#f=' + encodeURIComponent(x) : ''; }, f); await page.waitForTimeout(200); };
  const out = { errors };
  const names = () => page.evaluate(() => ({ folder: [ymd6(), safeName(info.site), stackTag(), '시험기록부'].filter(Boolean).join('_'), map: Object.fromEntries(FILE_LIST.map(f => [outName(f), f])) }));
  out.names = {};
  await page.goto('file://' + file); await page.waitForSelector('#infoPanel');
  out.hasParser = await page.evaluate(() => HAS_PARSER() && !!document.querySelector('#pmPick'));
  // E. 허가증 PDF를 직접 읽기 (시험기록부 혼자서, 성적서 자료 없이)
  const pdfPage = await ctx.newPage(); await pdfPage.setContent(PDF_HTML); await pdfPage.pdf({ path: path.join(outDir, 'permit.pdf'), format: 'A4' }); await pdfPage.close();
  await page.setInputFiles('#pmFile', path.join(outDir, 'permit.pdf'));
  await page.waitForFunction(() => pm.state !== 'reading' && !!pm.permit && !!document.querySelector('[data-rd-stack]'), null, { timeout: 240000 });   // v2.7: 읽으면 「측정」의 배출구 칩
  await page.evaluate(() => rdSetStep('in'));   // v2.10: 읽으면 「허가증 대조」 단계 → 입력 단계로
  out.E = await page.evaluate(() => ({ stacks: pm.permit.stacks.map(s => [s.code, s.items.map(i => i.masterId + '=' + i.limits.join('/'))]), stored: !!localStorage.getItem('labform-permit-v1') }));
  await page.reload(); await page.waitForSelector('#infoPanel');
  out.E.reloaded = await page.evaluate(() => pm.permit && pm.permit.stacks.length);
  await page.click('[data-rd-stack="#C07"]'); await page.waitForFunction(() => RD && RD.cur === '#C07' && info.stack === '#C07');
  out.E.info = await page.evaluate(() => JSON.parse(JSON.stringify(info)));
  await page.click('#rdNewRound'); await page.click('#btnInfoClear');   // 「새 측정」: 회차·허가증을 닫음
  out.E.forgot = await page.evaluate(() => !localStorage.getItem('labform-permit-v1') && !document.querySelector('#pmStack') && !RD && !localStorage.getItem('labform-round-v1'));
  // A. 손으로 넣기
  const A = { client: '0123', site: '다라마(주)', stack: '0330', sample: '2026-12-01', hour: '9', analysis: '2026-12-02', tester: '김시험', manager: '박 책 임 (인)' };
  for (const [k, v] of Object.entries(A)) await page.fill(`#infoPanel [data-i="${k}"]`, v);
  const cs2 = await page.evaluate(() => DATA.find(r => r.item === '이황화탄소').file);
  await go(cs2); await page.waitForSelector('[data-b="permit"]');
  await page.fill('[data-b="permit"]', '7 (12)');
  // 먼지: 칸 서식(정수)보다 소수 자리가 많은 기준 → 글자로 써서 그대로 인쇄
  const dust = await page.evaluate(() => DATA.find(r => r.item === '먼지').file);
  await go(dust); await page.waitForSelector('[data-b="permit"]'); await page.fill('[data-b="permit"]', '7.5');
  const metal = await page.evaluate(() => Object.keys(INFO).find(f => INFO[f].tabs && /중금속/.test(f)));
  await go(metal); await page.waitForSelector('.tabsel');
  out.tabsDefault = await page.$$eval('.tabsel [data-tab]', a => a.map(x => x.checked));
  // 납·카드뮴만 고른 뒤, 첫 칸(구리)을 화면에서 눌러 더함 → 구리·납·카드뮴
  // 아연만 빼고 6종 (양식 처음 4종보다 많이: 숨긴 줄을 다시 보이게)
  await page.evaluate(f => { info.sel[f] = INFO[f].tabs.sheets.filter(t => !/구리|아연/.test(t.sheet)).map(t => t.row); saveInfo(); render(); }, metal);
  await page.click('.tabsel [data-tab]'); await page.waitForTimeout(200);   // 첫 칸(구리)을 화면에서 눌러 더함
  out.focusKept = await page.evaluate(() => document.activeElement && document.activeElement.dataset.tab);
  // 틀린 값은 내려받기 전에 막음
  await go(cs2); await page.waitForSelector('[data-b="permit"]'); await page.fill('[data-b="permit"]', '7(12');
  await go(''); await page.waitForSelector('#btnAll');
  const before = await page.evaluate(() => window.__dl = 0);
  page.once('download', () => page.evaluate(() => window.__dl = 1));
  await page.click('#btnAll'); await page.waitForTimeout(800);
  out.blockedBadLimit = await page.evaluate(() => window.__dl === 0 && /허가배출기준/.test(document.querySelector('#toast').textContent));
  await go(cs2); await page.waitForSelector('[data-b="permit"]'); await page.fill('[data-b="permit"]', '7 (12)');
  out.A = await page.evaluate(() => JSON.parse(localStorage.getItem('labform-info-v1')));
  await go(''); await page.waitForSelector('#btnAll');
  out.homeKeeps = await page.evaluate(() => document.querySelector('#infoPanel [data-i="site"]').value);
  out.names.a = await names(); await dl('#btnAll', 'a.zip');
  // B. 허가증에서 읽은 내용 넣기 (인식 결과를 바로 넣어 기준 변환·맞춤을 확인)
  const usePermit = P => page.evaluate(P => { pm.permit = cleanPermit(P); pm.stack = ''; pm.period = -1; pm.state = 'ready'; render(); openPick(); }, P);
  await usePermit(EVIL); await page.waitForSelector('#pmStack'); await page.hover('#pmStack');
  await page.selectOption('#pmStack', { index: 1 }); await page.waitForTimeout(200); await page.hover('#pmApply');
  out.xss = await page.evaluate(() => window.__xss || 0);
  await usePermit(PERMIT);
  out.permitLabel = await page.$eval('#pmDrop', el => el.textContent);
  // C. 허가증만 (기본정보 비운 뒤): 채취일이 없으면 오늘 기준 → 마지막 기간
  await page.click('#modalClose'); await page.click('#btnInfoClear');
  await page.click('#pmChoose'); await page.selectOption('#pmStack', '#A1'); await page.click('#pmApply'); await page.waitForFunction(() => info.site === '(주)가나다');
  out.C = await page.evaluate(() => JSON.parse(JSON.stringify(info)));
  // B. 날짜·의뢰기관을 먼저 넣고 허가증 넣기: 그 칸들은 그대로
  const BI = { client: '시험용 의뢰기관 $1 & <과>', sample: '2026-11-20', receipt: '2026-11-21', hour: '9', analysis: '2026-11-23' };
  for (const [k, v] of Object.entries(BI)) await page.fill(`#infoPanel [data-i="${k}"]`, v);
  await page.click('#pmChoose'); await page.selectOption('#pmPeriod', '0'); await page.click('#pmApply'); await page.waitForTimeout(200);
  out.P0 = await page.evaluate(() => JSON.parse(JSON.stringify(info)));
  await page.click('#pmChoose'); await page.selectOption('#pmPeriod', '-1'); await page.click('#pmApply'); await page.waitForTimeout(200);
  out.B = await page.evaluate(() => JSON.parse(JSON.stringify(info)));
  out.permitFiles = await page.evaluate(() => permitFiles());
  out.dbAfter = await page.evaluate(async () => indexedDB.databases ? (await indexedDB.databases()).map(d => d.name) : []);
  await page.screenshot({ path: path.join(outDir, 'home.png'), fullPage: false });
  out.names.b = await names(); await dl('#btnPermitZip', 'b.zip');
  // 화면: 좁은 폭에서 넘침 없음
  await page.setViewportSize({ width: 375, height: 800 }); await page.waitForTimeout(300);
  out.overflow375 = await page.evaluate(() => document.documentElement.scrollWidth - window.innerWidth);
  // 지우기
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.evaluate(() => { view.flt = 'permit'; render(); });
  await page.click('#btnInfoClear'); out.cleared = await page.evaluate(() => !infoFilled() && JSON.parse(localStorage.getItem('labform-info-v1')).site === '' && view.flt === 'all' && document.querySelectorAll('.card').length === FILE_LIST.length);
  // D. 인수일만 + 13시: 채취일도 같은 날, 시험기한은 기간 그대로
  await page.evaluate(() => { info = cleanInfo({ receipt: '2026-12-04', hour: '13' }); saveInfo(); render(); });
  out.D = await page.evaluate(() => JSON.parse(JSON.stringify(info)));
  out.names.d = await names(); await dl('#btnAll', 'd.zip');
  fs.writeFileSync(path.join(outDir, 'prefill.json'), JSON.stringify(out, null, 1));
  console.log(JSON.stringify({ errors, files: out.permitFiles.length }));
  await browser.close();
})();
