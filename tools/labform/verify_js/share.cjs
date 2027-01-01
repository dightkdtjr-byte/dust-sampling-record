// 공유 폴더 시험 (tools/suite/공유폴더.md): 공유 폴더 대신 브라우저 안 폴더(OPFS)를 연결해
//   ① 연결·읽어보기.txt ② 폴더 화면 맨 위에 채취기록부(스택파일럿 엑셀) 끌어 놓기 → 바로 읽음 → 채취값 넣기
//   ③ 자동 저장: 사업장\시험기록부\「채취일 배출구」(완성 엑셀·측정정보.txt·_프로그램용) + 사업장\채취기록부\「채취일 배출구」(원본), 사업장 폴더 4개
//   ④ 값 하나 바꾸면 그 기록부만 다시 씀 ⑤ 배출구를 바꾸면 폴더가 옮겨짐 ⑥ 다른 PC처럼 브라우저 값 지우고 「이어서 하기」 → 같은 값
//   ⑦ 허가증 저장·불러오기 ⑧ 다른 PC가 연 측정도 멈추지 않고 합쳐 저장 ⑨ 폴더 화면 순서·「이어서 하기」 ⑩ 화면 오류 없음
//   node verify_js/share.cjs <시험기록부.html> <스택파일럿 견본 폴더(manifest.json)>
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const http = require('http');
(async () => {
  const [html, spDir] = process.argv.slice(2);
  if (!html || !spDir) { console.log('쓰는 법: node verify_js/share.cjs <시험기록부.html> <견본 폴더>'); process.exit(2); }
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const man = JSON.parse(fs.readFileSync(path.join(spDir, 'manifest.json'), 'utf8'));
  const log = man.files.find(f => /samplinglog-open/.test(f.rel)).rel, merc = man.files.find(f => /^open\/mercury-auto-c2/.test(f.rel)).rel;
  const b64 = rel => fs.readFileSync(path.join(spDir, rel)).toString('base64');
  const b = await chromium.launch(); const ctx = await b.newContext(); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); });
  p.on('dialog', d => d.accept(d.type() === 'prompt' ? '시험자' : undefined));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  await ctx.addInitScript(() => { window.canon = o => JSON.stringify(o, (k, v) => v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.keys(v).sort().map(x => [x, v[x]])) : v); });
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 260)));
  const saved = async (after = 0) => p.waitForFunction(a => SHV.at && SHV.at > a && !SHV.busy && !SHV.pending, after, { timeout: 240000 });
  const tree = () => p.evaluate(async () => {
    const h = await LVShare.getDir(), P = SHV.path, ls = async parts => (await LVShare.list(h, parts)).map(x => x.name);
    return { P, root: await ls([]), site: P && await ls([P[0]]), job: P && await ls(P), ck: P && await ls([P[0], '채취기록부', P[2]]), jobs: P && await ls([P[0], '시험기록부']),
      txt: P && await LVShare.readText(h, P, '측정정보.txt'), js: P && await LVShare.readJSON(h, [...P, LVShare.P], '측정.json'), lock: P && await LVShare.readJSON(h, [...P, LVShare.P], '편집중.json'),
      files: FILE_LIST.filter(isStarted).map(outName) };
  });
  await p.goto(url); await p.waitForFunction(() => !!window.LVShare && !!document.querySelector('#btnShare'));
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  // ① 연결
  await p.click('#btnShare'); await p.waitForSelector('#shConnect'); await p.click('#shConnect');
  await p.waitForFunction(() => document.querySelector('#btnShare').dataset.st === 'ok');
  chk(await p.evaluate(async () => !!(await LVShare.readText(await LVShare.getDir(), [], '읽어보기.txt'))), '읽어보기.txt');
  await p.waitForTimeout(800); await p.evaluate(() => { closeModal(); info.tester = '시험자'; saveInfo(); });
  // ② 폴더 화면 맨 위에 채취기록부 두 개 끌어 놓기 → 바로 읽음
  await p.waitForSelector('#spShared'); await p.click('#spShared'); await p.waitForSelector('#modal.open .lvfs .fs-drop');
  await p.evaluate(([a, an, m, mn]) => { const dt = new DataTransfer(); for (const [n, v] of [[an, a], [mn, m]]) dt.items.add(new File([Uint8Array.from(atob(v), c => c.charCodeAt(0))], n));
    const el = document.querySelector('#modal .lvfs'); el.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, [b64(log), path.basename(log), b64(merc), path.basename(merc)]);
  await p.waitForFunction(() => spState && !spState.busy && spState.m, null, { timeout: 60000 });
  chk(await p.evaluate(async () => (await LVShare.list(await LVShare.getDir(), [])).filter(x => x.kind === 'directory' && !/^[_.]/.test(x.name)).length) === 0, '맨 위에 놓은 채취기록부는 읽기만 (사업장 모를 때 폴더 안 만듦)');
  const applied = await p.evaluate(() => {
    const pk = spState.picks; pk.go = true; pk.rep = pk.rep || {}; pk.src = pk.src || {};
    for (let n = 0; n < 3 && !spState.m.ready; n++) {
      for (const [k, v] of Object.entries(spState.m.picks || {})) if (k.startsWith('rep|')) pk.rep[v.kind] = v.def || v.options[0].key;
      for (const r of spState.m.rows) for (const [k, c] of Object.entries(r.vals || {})) if (c && c.lvl === '크게 다름') pk.src[r.key + '|' + k] = 0;
      renderSP();
    }
    if (!spState.m.ready) return { ready: false };
    spApplyNow(); return { ready: true, started: FILE_LIST.filter(isStarted).length, keep: SP_KEEP.length, site: info.site, stack: info.stack };
  });
  chk(applied.ready && applied.started > 0 && applied.keep === 2 && applied.site, '채취값 넣음', applied);
  // ③ 자동 저장
  await saved(0); const t1 = await tree();
  chk(t1.P && t1.P[0] === applied.site && t1.P[1] === '시험기록부' && /^\d{4}-\d{2}-\d{2} /.test(t1.P[2]), '사업장\\시험기록부\\「채취일 배출구」', t1.P);
  chk(['시험기록부', '채취기록부', '성적서', '허가증'].every(k => t1.site.includes(k)), '사업장 폴더 안 시험기록부·채취기록부·성적서·허가증', t1.site);
  chk(t1.files.length && t1.files.every(n => t1.job.includes(n)) && t1.job.filter(n => /\.xls[xm]$/.test(n)).length === t1.files.length, `완성 엑셀 ${t1.files.length}개 (내려받기와 같은 이름)`, { job: t1.job, files: t1.files });
  chk(t1.ck.length === 2, '채취기록부 원본 2개', t1.ck);
  chk(/사업장/.test(t1.txt) && /저장한 사람\s*: 시험자/.test(t1.txt), '측정정보.txt', t1.txt);
  chk(t1.js && t1.js.id && t1.js.who === '시험자' && Object.keys(t1.js.files).length === t1.files.length + 2, '측정.json (id·파일 지문)', t1.js && { id: t1.js.id, files: Object.keys(t1.js.files) });
  chk(t1.lock && t1.lock.who === '시험자', '편집중.json');
  chk(/공유 폴더에 자동 저장됨/.test(await p.$eval('#shAutoSt', e => e.textContent)), '이번 측정 판에 「자동 저장됨」', await p.$eval('#shAutoSt', e => e.textContent));
  const xl0 = await p.evaluate(async () => { const h = await LVShare.getDir(), d = await LVShare.sub(h, SHV.path, false), n = FILE_LIST.filter(isStarted).map(outName)[0]; const z = await JSZip.loadAsync(await (await (await d.getFileHandle(n)).getFile()).arrayBuffer()); return !!z.file('xl/workbook.xml'); });
  chk(xl0, '저장한 엑셀이 열림');
  // ④ 값 하나 바꾸면 그 기록부만 다시 씀
  const w4 = await p.evaluate(async () => {
    const h = await LVShare.getDir(), mod = async () => { const o = {}; for (const x of await LVShare.list(h, SHV.path)) if (x.kind === 'file') o[x.name] = (await x.handle.getFile()).lastModified; return o; };
    const a = await mod(), f = FILE_LIST.filter(isLive)[0] || FILE_LIST.filter(isStarted)[0], at = SHV.at;
    await new Promise(r => setTimeout(r, 1100));
    const w = wbOf(f); w.vals = w.vals || {}; const fld = (ENTRY[f] && ENTRY[f].fields || []).find(x => x.pol === 'sample' && !/:/.test(x.c)) || null;
    if (fld) w.vals[fld.c] = { v: 7, s: 't' }; else w.at = new Date().toISOString();
    saveEntry(); return { a, at, f: outName(f), fld: !!fld };
  });
  await saved(w4.at);
  const w4b = await p.evaluate(async () => { const h = await LVShare.getDir(), o = {}; for (const x of await LVShare.list(h, SHV.path)) if (x.kind === 'file') o[x.name] = (await x.handle.getFile()).lastModified; return o; });
  const changed = Object.keys(w4.a).filter(n => /\.xls[xm]$/.test(n) && w4.a[n] !== w4b[n]);
  chk(w4.fld ? changed.length === 1 && changed[0] === w4.f : changed.length === 0, '값 바꾼 기록부만 다시 씀', { changed, f: w4.f, fld: w4.fld });
  // ⑤ 배출구를 바꾸면 폴더가 옮겨짐
  const at5 = await p.evaluate(() => { info.stack = info.stack + '-2'; saveInfo(); return SHV.at; });
  await saved(at5); const t5 = await tree();
  chk(t5.P[2].endsWith('-2') && t5.jobs.length === 1 && t5.jobs[0] === t5.P[2] && t5.ck.length === 2, '배출구 바꿈 → 폴더 옮김 (예전 폴더 없음)', { P: t5.P, jobs: t5.jobs, ck: t5.ck });
  chk((await p.evaluate(async P => (await LVShare.list(await LVShare.getDir(), [P[0], '채취기록부'])).map(x => x.name), t5.P)).length === 1, '채취기록부도 옮김');
  const before = await p.evaluate(() => ({ e: canon(entry), site: info.site, stack: info.stack, n: FILE_LIST.filter(isStarted).length }));
  // ⑥ 다른 PC처럼: 브라우저 값 지우고 다시 열어 이어서 하기
  await p.evaluate(() => { for (const k of Object.keys(localStorage)) if (k.startsWith('labform-')) localStorage.removeItem(k); });
  await p.reload(); await p.waitForFunction(() => !!window.LVShare && document.querySelector('#btnShare').dataset.st === 'ok');
  chk(await p.evaluate(() => FILE_LIST.filter(isStarted).length) === 0, '지운 뒤 빈 측정');
  await p.click('#btnShare'); await p.waitForSelector('#shOpen:not([disabled])'); await p.click('#shOpen'); await p.waitForSelector('[data-shopen]');
  chk(await p.$$eval('[data-shopen]', x => x.length) === 1, '저장된 측정 1개 보임');
  await p.click('[data-shopen="0"]'); await p.waitForFunction(() => FILE_LIST.filter(isStarted).length > 0);
  const after = await p.evaluate(() => ({ e: canon(entry), site: info.site, stack: info.stack, n: FILE_LIST.filter(isStarted).length, keep: SP_KEEP.length, path: SHV.path, saved: Object.keys(SHV.saved).length }));
  chk(after.e === before.e && after.site === before.site && after.stack === before.stack && after.n === before.n, '이어서 하기 → 같은 값', { n: [before.n, after.n] });
  chk(after.keep === 2 && after.path.join('/') === t5.P.join('/') && after.saved === t5.files.length + 2, '채취기록부·폴더·파일 지문 이어받음', after);
  await p.waitForTimeout(5000);
  chk(await p.evaluate(() => !SHV.pending && !SHV.busy), '열기만 하면 다시 저장 안 함');
  // ⑦ 허가증 저장 → 불러오기
  const pr = await p.evaluate(async () => {
    const c = cleanPermit({ site: '견본산업(주)', permitNo: '12', fileName: '허가증.pdf', periods: [], stacks: [{ code: '1', items: [{ name: '먼지', unit: 'mg/Sm3', limits: ['20(12)'] }] }] });
    await shPermitSave([new File([new Uint8Array([37, 80, 68, 70])], '허가증.pdf', { type: 'application/pdf' })], c);
    const h = await LVShare.getDir(); return { files: (await LVShare.list(h, ['견본산업(주)', '허가증'])).map(x => x.name), j: !!(await LVShare.readJSON(h, ['견본산업(주)', '허가증', LVShare.P], '허가증.json')) };
  });
  chk(pr.files.includes('허가증.pdf') && pr.j, '허가증: 사업장\\허가증에 원본·읽은 값', pr);
  await p.evaluate(() => { pm.permit = null; savePermit(); render(); });
  await p.click('#pmShared'); await p.waitForSelector('[data-shpermit]'); await p.click('[data-shpermit="0"]');
  chk(await p.evaluate(() => !!pm.permit && pm.permit.site === '견본산업(주)' && pm.stack === '1'), '허가증 불러옴');
  await p.evaluate(() => closeModal());
  // ⑧ 다른 PC가 연 측정: 멈추지 않고, 그 PC가 저장한 값과 합쳐 저장
  const at8 = await p.evaluate(async () => { const h = await LVShare.getDir(), q = [...SHV.path, LVShare.P], j = await LVShare.readJSON(h, q, '측정.json'); await LVShare.write(h, q, '편집중.json', JSON.stringify({ who: '다른사람', dev: 'otherpc', at: new Date().toISOString() })); j.info.reqno = '견본-8'; j.saved = new Date(Date.now() + 5).toISOString(); await LVShare.write(h, q, '측정.json', JSON.stringify(j)); info.analysis = '2026-12-01'; saveInfo(); return SHV.at; });
  await saved(at8);
  chk(await p.evaluate(async () => { const I = (await LVShare.readJSON(await LVShare.getDir(), [...SHV.path, LVShare.P], '측정.json')).info; return I.analysis === '2026-12-01' && I.reqno === '견본-8' && info.reqno === '견본-8' && !SHV.msg; }), '다른 PC가 열어 둔 측정도 멈추지 않고 두 PC의 값이 모두 저장됨');
  // ⑨ 폴더 화면: 맨 위 사업장 → 시험기록부·채취기록부·성적서·허가증 → 측정 「이어서 하기」
  await p.evaluate(() => shFolder([])); await p.waitForSelector('#modal .lvfs [data-fs-i]');
  const r0 = await p.$$eval('#modal .lvfs .fs-name span', x => x.map(e => e.textContent));
  chk(r0.includes(before.site) && !r0.some(n => /^_/.test(n)), '맨 위: 사업장 폴더', r0);
  await p.click(`#modal .lvfs .fs-name:has-text("${before.site}")`); await p.waitForFunction(() => document.querySelectorAll('#modal .lvfs .fs-crumbs button').length === 2);
  const r1 = await p.$$eval('#modal .lvfs .fs-name span', x => x.map(e => e.textContent));
  chk(r1.slice(0, 4).join(',') === '시험기록부,채취기록부,성적서,허가증', '사업장 안 순서', r1);
  await p.click('#modal .lvfs [data-fs-i="0"]'); await p.waitForSelector('#modal .lvfs [data-fs-job="0"]');
  chk(/기록부 \d+종 · 시험자/.test(await p.$eval('#modal .lvfs [data-fs-i="0"]', e => e.textContent)), '측정 줄에 기록부 수·저장한 사람');
  await p.click('#modal .lvfs [data-fs-i="0"]'); await p.waitForSelector('#modal .lvfs [data-fs-act=job]');
  chk(!(await p.$$eval('#modal .lvfs .fs-name span', x => x.map(e => e.textContent))).includes('_프로그램용'), '_프로그램용 숨김');
  await p.click('#modal .lvfs [data-fs-act=up]'); await p.waitForSelector('#modal .lvfs [data-fs-job="0"]');
  await p.click('#modal .lvfs [data-fs-view=big]'); await p.waitForSelector('#modal .lvfs .fs-tiles .fs-tile [data-fs-job="0"]');
  chk(await p.evaluate(() => localStorage.getItem('lvfs-view')) === 'big', '「크게」 보기 (기억)');
  await p.click('#modal .lvfs [data-fs-view=list]'); await p.waitForSelector('#modal .lvfs table');
  await p.click('#modal .lvfs [data-fs-act=up]'); await p.click('#modal .lvfs .fs-name:has-text("채취기록부")');
  await p.waitForSelector('#modal .lvfs [data-fs-i="0"]'); await p.click('#modal .lvfs [data-fs-i="0"]'); await p.waitForSelector('#modal .lvfs [data-fs-read="0"]');
  await p.evaluate(() => { spState = null; }); await p.click('#modal .lvfs [data-fs-read="0"]');
  await p.waitForFunction(() => spState && !spState.busy && spState.parsed && spState.parsed.length === 1, null, { timeout: 60000 });
  chk(!(await p.evaluate(() => document.querySelector('#modal .lvfs') && document.querySelector('#modal').classList.contains('open') && !!document.querySelector('#modal .lvfs'))), '채취기록부 「읽기」 → 바로 읽음');
  // ⑩ 화면 오류
  chk(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(ok.map(x => '✔ ' + x).join('\n')); if (bad.length) console.log(bad.map(x => '✖ ' + x).join('\n'));
  console.log(`share: 시험 통과 ${ok.length}/${ok.length + bad.length}`);
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
