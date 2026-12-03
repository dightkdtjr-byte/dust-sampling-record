// 검증 방식 28: 기본정보 넣기. 손으로 넣은 값(A)과 성적서 저장소에서 가져온 값(B)으로 기록부를 내려받아 prefill_test.py가 엑셀을 확인한다
//   node prefill.js <시험기록부.html> <결과 폴더>
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path');
const PERMIT = { id: 'pm_test1', site: '(주)가나다', permitNo: '2026-12', periods: [{ label: '~26.8', start: null, end: '2026-08' }, { label: '26.8~', start: '2026-08' }],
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
    { name: '이황화탄소', unit: 'ppb', limits: ['9000', '8000'], masterId: 'cs2' },
    { name: '악취', unit: '배', limits: ['500', '500'], masterId: null },
  ] }, { code: '#A2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['30', '30'], masterId: 'dust' }] }] };
const PAGE = { id: 'pg_t1', sampleDate: '2026-11-20', receiptDate: '2026.11.21.', analysisStart: '2026-11-23', analysisEnd: '2026-11-27' };
const REPORT = { id: 'rep_t1', issueNo: 'TEST-2026-1', client: '시험용 의뢰기관 $1 & <과>', permitId: 'pm_test1', stackCode: '#A1', stackName: '(주)가나다 #A1', pages: [PAGE],
  items: PERMIT.stacks[0].items.filter(i => !i.tms).map((i, n) => ({ id: 'it' + n, masterId: i.masterId, name: i.name, unit: i.unit, limits: i.limits, limit: i.limits[1], pageId: 'pg_t1' })) };
(async () => {
  const [file, outDir] = process.argv.slice(2); fs.mkdirSync(outDir, { recursive: true });
  const browser = await chromium.launch(); const ctx = await browser.newContext({ acceptDownloads: true });
  const page = await ctx.newPage(); const errors = []; page.on('pageerror', e => errors.push(String(e))); page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
  page.on('dialog', d => d.accept());
  const dl = async (sel, name) => { const [d] = await Promise.all([page.waitForEvent('download', { timeout: 240000 }), page.click(sel)]); await d.saveAs(path.join(outDir, name)); };
  const go = async f => { await page.evaluate(x => { location.hash = x ? '#f=' + encodeURIComponent(x) : ''; }, f); await page.waitForTimeout(200); };
  const out = { errors };
  await page.goto('file://' + file); await page.waitForSelector('#infoPanel'); await page.waitForFunction(() => rep.state === 'ready');
  // 저장소가 없을 때: 읽기만 하고 빈 저장소를 만들지 않아야 한다
  out.dbBefore = await page.evaluate(async () => indexedDB.databases ? (await indexedDB.databases()).map(d => d.name) : null);
  out.noPermitUi = await page.evaluate(() => !document.querySelector('#ipPermit') && !!document.querySelector('#ipReload'));
  // A. 손으로 넣기
  const A = { client: '손입력 의뢰기관', site: '다라마(주)', stack: '0330', sample: '2026-12-01', hour: '9', analysis: '2026-12-02' };
  for (const [k, v] of Object.entries(A)) await page.fill(`#infoPanel [data-i="${k}"]`, v);
  const cs2 = await page.evaluate(() => DATA.find(r => r.item === '이황화탄소').file);
  await go(cs2); await page.waitForSelector('[data-b="permit"]');
  await page.fill('[data-b="permit"]', '7 (12)');
  const metal = await page.evaluate(() => Object.keys(INFO).find(f => INFO[f].tabs && /중금속/.test(f)));
  await go(metal); await page.waitForSelector('.tabsel');
  out.tabsDefault = await page.$$eval('.tabsel [data-tab]', a => a.map(x => x.checked));
  // 납·카드뮴만 고른 뒤, 첫 칸(구리)을 화면에서 눌러 더함 → 구리·납·카드뮴
  await page.evaluate(f => { info.sel[f] = INFO[f].tabs.sheets.filter(t => /납|카드뮴/.test(t.sheet)).map(t => t.row); saveInfo(); render(); }, metal);
  await page.click('.tabsel [data-tab]'); await page.waitForTimeout(200);
  out.A = await page.evaluate(() => JSON.parse(localStorage.getItem('labform-info-v1')));
  await go(''); await page.waitForSelector('#btnAll');
  out.homeKeeps = await page.evaluate(() => document.querySelector('#infoPanel [data-i="site"]').value);
  await dl('#btnAll', 'a.zip');
  // B. 성적서 저장소에서 가져오기
  await page.evaluate(async ({ PERMIT, REPORT }) => {
    await new Promise((res, rej) => { const q = indexedDB.open('report-store', 1);
      q.onupgradeneeded = () => { for (const c of ['reports', 'permits', 'settings', 'permitImages', 'meta']) q.result.createObjectStore(c); };
      q.onsuccess = () => { const db = q.result, tx = db.transaction(['reports', 'permits'], 'readwrite'); tx.objectStore('permits').put(PERMIT, PERMIT.id); tx.objectStore('reports').put(REPORT, REPORT.id); tx.oncomplete = () => { db.close(); res(); }; tx.onerror = rej; }; q.onerror = rej; });
  }, { PERMIT, REPORT });
  await page.click('#ipReload'); await page.waitForSelector('#ipPermit');
  await page.selectOption('#ipPermit', 'pm_test1'); await page.selectOption('#ipStack', '#A1');
  // C. 허가증만 (성적서 없이): 채취일이 없으면 마지막 기간
  await page.click('#ipApply'); await page.waitForFunction(() => info.site === '(주)가나다');
  out.C = await page.evaluate(() => JSON.parse(JSON.stringify(info)));
  await page.selectOption('#ipPage', 'pg_t1'); await page.click('#ipApply'); await page.waitForFunction(() => info.sample === '2026-11-20');
  out.B = await page.evaluate(() => JSON.parse(JSON.stringify(info)));
  out.permitFiles = await page.evaluate(() => permitFiles());
  out.dbAfter = await page.evaluate(async () => { const q = indexedDB.open('report-store'); return new Promise(r => { q.onsuccess = () => { const n = [...q.result.objectStoreNames]; const v = q.result.version; q.result.close(); r({ n, v }); }; }); });
  await page.screenshot({ path: path.join(outDir, 'home.png'), fullPage: false });
  await dl('#btnPermitZip', 'b.zip');
  // 화면: 좁은 폭에서 넘침 없음
  await page.setViewportSize({ width: 375, height: 800 }); await page.waitForTimeout(300);
  out.overflow375 = await page.evaluate(() => document.documentElement.scrollWidth - window.innerWidth);
  // 지우기
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.click('#btnInfoClear'); out.cleared = await page.evaluate(() => !infoFilled());
  fs.writeFileSync(path.join(outDir, 'prefill.json'), JSON.stringify(out, null, 1));
  console.log(JSON.stringify({ errors, files: out.permitFiles.length }));
  await browser.close();
})();
