// 공유 폴더 시험 (tools/suite/공유폴더.md): 공유 폴더 대신 브라우저 안 폴더(OPFS)를 연결해
//   ① 연결·읽어보기.txt ② 「스택파일럿」 폴더의 엑셀을 골라 읽기 → 채취값 넣기 ③ 공유 폴더에 저장 (완성 엑셀·원본·측정정보.txt·측정.json·편집중·기록)
//   ④ 다른 PC처럼 브라우저 값을 지우고 「측정 건 열기」 → 같은 값 ⑤ 허가증 저장·불러오기 ⑥ 다른 사람 편집 중 표시 ⑦ 화면 오류 없음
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
  let dialogs = []; p.on('dialog', d => { dialogs.push(d.message()); d.accept(d.type() === 'prompt' ? '시험자' : undefined); });
  await ctx.addInitScript(() => { window.canon = o => JSON.stringify(o, (k, v) => v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.keys(v).sort().map(x => [x, v[x]])) : v); });
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 200)));
  await p.goto(url); await p.waitForFunction(() => !!window.LVShare && !!document.querySelector('#btnShare'));
  // OPFS 비우고 스택파일럿 엑셀 둘을 「스택파일럿」에
  await p.evaluate(async ([a, an, m, mn]) => {
    const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true });
    const u = s => { const t = atob(s), x = new Uint8Array(t.length); for (let i = 0; i < t.length; i++) x[i] = t.charCodeAt(i); return x; };
    const d = await root.getDirectoryHandle('스택파일럿', { create: true });
    for (const [n, v] of [[an, a], [mn, m]]) { const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(u(v)); await w.close(); }
  }, [b64(log), path.basename(log), b64(merc), path.basename(merc)]);
  // ① 연결
  await p.click('#btnShare'); await p.waitForSelector('#shConnect'); await p.fill('#shWhoIn', '시험자'); await p.click('#shConnect');
  await p.waitForFunction(() => document.querySelector('#btnShare').dataset.st === 'ok');
  chk(await p.evaluate(async () => !!(await LVShare.readText(await LVShare.getDir(), [], '읽어보기.txt'))), '읽어보기.txt');
  // ② 폴더 창(맥 Finder 모양): 「스택파일럿」에 두 개 보임 → 하나는 이미 있고, 하나는 끌어 놓기로 넣기 → 둘 다 골라 읽기
  await p.waitForSelector('#shSp:not([disabled])'); await p.click('#shSp'); await p.waitForSelector('#fsOver.open .fs-it');
  chk(await p.$eval('#fsOver .fs-title', e => e.textContent) === '스택파일럿' && await p.$$eval('#fsOver .fs-it', x => x.length) === 2, '폴더 창: 스택파일럿 엑셀 2개');
  chk(/스택파일럿\s*2/.test(await p.$eval('#fsOver .fs-side', e => e.innerText)), '즐겨찾기 스택파일럿 숫자 2');
  await p.click('#fsOver [data-fs-act=list]'); await p.waitForSelector('#fsOver .fs-list'); chk(await p.$$eval('#fsOver .fs-list tbody tr', x => x.length) === 2, '목록 보기');
  await p.click('#fsOver [data-fs-act=grid]'); await p.waitForSelector('#fsOver .fs-grid');
  await p.click('#fsOver [data-fs-go=\'[]\']'); await p.waitForFunction(() => document.querySelector('#fsOver .fs-title').textContent !== '스택파일럿');
  chk((await p.$$eval('#fsOver .fs-it .nm', x => x.map(e => e.textContent))).join(',').startsWith('스택파일럿'), '맨 위: 스택파일럿 먼저', await p.$$eval('#fsOver .fs-it .nm', x => x.map(e => e.textContent)));
  chk(!(await p.$$eval('#fsOver .fs-it .nm', x => x.map(e => e.textContent))).includes('_프로그램용'), '_프로그램용 숨김');
  await p.click('#fsOver [data-fs-act=back]'); await p.waitForFunction(() => document.querySelector('#fsOver .fs-title').textContent === '스택파일럿');
  await p.click('#fsOver [data-fs-i="0"]'); await p.click('#fsOver [data-fs-i="1"]', { modifiers: ['Control'] });
  chk(await p.$eval('#fsOver [data-fs-act=read]', e => e.textContent) === '읽기 (2)', '두 개 골라 「읽기 (2)」');
  await p.click('#fsOver [data-fs-act=read]');
  await p.waitForFunction(() => typeof spState !== 'undefined' && spState && !spState.busy && spState.m, null, { timeout: 60000 });
  const applied = await p.evaluate(() => {
    const pk = spState.picks; pk.go = true; pk.rep = pk.rep || {}; pk.src = pk.src || {};
    for (let n = 0; n < 3 && !spState.m.ready; n++) {
      for (const [k, v] of Object.entries(spState.m.picks || {})) if (k.startsWith('rep|')) pk.rep[v.kind] = v.def || v.options[0].key;
      for (const r of spState.m.rows) for (const [k, c] of Object.entries(r.vals || {})) if (c && c.lvl === '크게 다름') pk.src[r.key + '|' + k] = 0;
      renderSP();
    }
    if (!spState.m.ready) return { ready: false };
    spApplyNow(); return { ready: true, started: FILE_LIST.filter(isStarted).length, keep: SP_KEEP.map(x => x.name), site: info.site, stack: info.stack };
  });
  chk(applied.ready && applied.started > 0, '채취값 넣음', applied); chk(applied.keep && applied.keep.length === 2, '원본 2개 기억', applied.keep);
  // ③ 저장
  await p.waitForSelector('#btnShareSave:not([disabled])'); dialogs = [];
  await p.click('#btnShareSave');
  await p.waitForFunction(() => !!(localStorage.getItem('labform-share-v1')), null, { timeout: 240000 });
  const saved = await p.evaluate(async () => {
    const h = await LVShare.getDir(), P = JSON.parse(localStorage.getItem('labform-share-v1')).path;
    const xs = (await LVShare.list(h, [...P, '시험기록부'])).map(x => x.name), sp = (await LVShare.list(h, [...P, '스택파일럿'])).map(x => x.name);
    const inbox = (await LVShare.list(h, ['스택파일럿'])).map(x => x.name);
    const txt = await LVShare.readText(h, P, '측정정보.txt'), js = await LVShare.readJSON(h, [...P, LVShare.P], '측정.json');
    const lock = await LVShare.readJSON(h, [...P, LVShare.P], '편집중.json'), lg = await LVShare.readJSON(h, [...P, LVShare.P], '기록_시험자.json');
    const x0 = xs[0] && await (await (await (await LVShare.sub(h, [...P, '시험기록부'], false)).getFileHandle(xs[0])).getFile()).arrayBuffer();
    let zipOk = false; try { const z = await JSZip.loadAsync(x0); zipOk = !!z.file('xl/workbook.xml'); } catch (e) {}
    return { P, xs, sp, inbox, txt, head: js && js.head, who: js && js.who, files: FILE_LIST.filter(isStarted).map(outName), lock, lg, zipOk };
  });
  chk(saved.P[0] === '측정' && /^\d{4}$/.test(saved.P[1]) && /^\d{1,2}월$/.test(saved.P[2]) && /^\d{4}-\d{2}-\d{2} /.test(saved.P[3]), '측정\\연도\\월\\「채취일 사업장 배출구」', saved.P);
  chk(saved.xs.length === saved.files.length && saved.files.every(n => saved.xs.includes(n)), `완성 엑셀 ${saved.files.length}개 (내려받기와 같은 이름)`, { xs: saved.xs, files: saved.files });
  chk(saved.zipOk, '엑셀 파일이 열림 (zip·workbook.xml)');
  chk(saved.sp.length === 2, '스택파일럿 원본 2개', saved.sp);
  chk(saved.inbox.length === 0, '받은 「스택파일럿」에서 측정 건으로 옮김', saved.inbox);
  chk(saved.txt && /사업장/.test(saved.txt) && /시험기록부/.test(saved.txt) && /저장한 사람\s*: 시험자/.test(saved.txt), '측정정보.txt', saved.txt);
  chk(saved.head && saved.who === '시험자' && saved.head.files.length === saved.files.length, '측정.json 머리', saved.head);
  chk(saved.lock && saved.lock.who === '시험자' && Array.isArray(saved.lg) && saved.lg.length === 1, '편집중·기록', { lock: saved.lock, lg: saved.lg });
  const before = await p.evaluate(() => ({ e: canon(entry), site: info.site, stack: info.stack, n: FILE_LIST.filter(isStarted).length }));
  // ④ 다른 PC처럼: 브라우저 값 지우고 다시 열어 측정 건 열기
  await p.evaluate(() => { for (const k of Object.keys(localStorage)) if (k.startsWith('labform-')) localStorage.removeItem(k); });
  await p.reload(); await p.waitForFunction(() => !!window.LVShare && document.querySelector('#btnShare').dataset.st === 'ok');
  chk(await p.evaluate(() => FILE_LIST.filter(isStarted).length) === 0, '지운 뒤 빈 측정');
  await p.click('#btnShare'); await p.waitForSelector('#shOpen:not([disabled])'); await p.click('#shOpen'); await p.waitForSelector('[data-shopen]');
  chk(await p.$$eval('[data-shopen]', x => x.length) === 1, '측정 건 1개 보임');
  await p.click('[data-shopen="0"]'); await p.waitForFunction(() => FILE_LIST.filter(isStarted).length > 0);
  const after = await p.evaluate(() => ({ e: canon(entry), site: info.site, stack: info.stack, n: FILE_LIST.filter(isStarted).length, keep: SP_KEEP.length, path: JSON.parse(localStorage.getItem('labform-share-v1') || 'null') }));
  const dif = (() => { try { const a = JSON.parse(before.e), c = JSON.parse(after.e), o = []; for (const k of new Set([...Object.keys(a), ...Object.keys(c)])) if (JSON.stringify(a[k]) !== JSON.stringify(c[k])) { const A = JSON.stringify(a[k]), C = JSON.stringify(c[k]); let i = 0; while (A[i] === C[i]) i++; o.push([k, A.slice(Math.max(0, i - 120), i + 80), C.slice(Math.max(0, i - 120), i + 80)]); } return o.slice(0, 4); } catch (e) { return String(e); } })();
  if (after.e !== before.e) console.log('DIF', JSON.stringify(dif, null, 1));
  chk(after.e === before.e && after.site === before.site && after.stack === before.stack && after.n === before.n, '열어서 같은 값', { n: [before.n, after.n], site: [before.site, after.site], stack: [before.stack, after.stack], dif });
  chk(after.keep === 2 && after.path && after.path.path.join('/') === saved.P.join('/'), '원본·측정 건 기억');
  // ⑤ 허가증 저장 → 불러오기
  const pr = await p.evaluate(async () => {
    const c = cleanPermit({ site: '견본산업(주)', permitNo: '12', fileName: '허가증.pdf', periods: [], stacks: [{ code: '1', items: [{ name: '먼지', unit: 'mg/Sm3', limits: ['20(12)'] }] }] });
    await shPermitSave([new File([new Uint8Array([37, 80, 68, 70])], '허가증.pdf', { type: 'application/pdf' })], c);
    const h = await LVShare.getDir(); return { files: (await LVShare.list(h, ['사업장', '견본산업(주)', '허가증'])).map(x => x.name), j: !!(await LVShare.readJSON(h, ['사업장', '견본산업(주)', LVShare.P], '허가증.json')) };
  });
  chk(pr.files.includes('허가증.pdf') && pr.j, '허가증 원본·읽은 값 저장', pr);
  await p.evaluate(() => { pm.permit = null; savePermit(); render(); });
  await p.click('#pmShared'); await p.waitForSelector('[data-shpermit]'); await p.click('[data-shpermit="0"]');
  chk(await p.evaluate(() => !!pm.permit && pm.permit.site === '견본산업(주)' && pm.stack === '1'), '허가증 불러옴');
  await p.evaluate(() => closeModal());
  // ⑥ 다른 사람이 연 건: 목록에 「편집 중」
  await p.evaluate(async P => { const h = await LVShare.getDir(); await LVShare.write(h, [...P, LVShare.P], '편집중.json', JSON.stringify({ who: '다른사람', at: new Date().toISOString() })); }, saved.P);
  await p.click('#btnShare'); await p.waitForSelector('#shOpen:not([disabled])'); await p.click('#shOpen'); await p.waitForSelector('[data-shopen]');
  chk(/다른사람 편집 중/.test(await p.$eval('#modalBody', e => e.innerText)), '다른 사람 편집 중 표시');
  // ⑦ 폴더 창에 끌어 놓기: 맨 위에 엑셀을 놓으면 「스택파일럿」에 넣고 바로 읽음
  await p.evaluate(() => closeModal());
  await p.evaluate(() => { spState = null; shFolder([]); });
  await p.waitForSelector('#fsOver.open .fs-it');
  await p.evaluate(async b => { const u = Uint8Array.from(atob(b), c => c.charCodeAt(0)); const dt = new DataTransfer(); dt.items.add(new File([u], '끌어놓기_통합.xlsx'));
    const el = document.querySelector('#fsOver .fsbox'); el.dispatchEvent(new DragEvent('dragenter', { dataTransfer: dt, bubbles: true })); el.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, b64(log));
  await p.waitForFunction(() => spState && !spState.busy && spState.parsed && spState.parsed.length === 1, null, { timeout: 60000 });
  const dr = await p.evaluate(async () => ({ inbox: (await LVShare.list(await LVShare.getDir(), ['스택파일럿'])).map(x => x.name), from: spState.raw[0].from, over: document.querySelector('#fsOver').classList.contains('open') }));
  chk(dr.inbox.includes('끌어놓기_통합.xlsx') && dr.from && dr.from.join('/') === '스택파일럿' && !dr.over, '끌어 놓기 → 「스택파일럿」에 넣고 바로 읽음', dr);
  // ⑧ 측정 건 폴더 → 「시험기록부에서 열기」
  await p.evaluate(P => { spState = null; for (const k of Object.keys(localStorage)) if (k.startsWith('labform-')) localStorage.removeItem(k); location.hash = ''; }, saved.P);
  await p.reload(); await p.waitForFunction(() => !!window.LVShare && document.querySelector('#btnShare').dataset.st === 'ok');
  await p.evaluate(P => shFolder(P.slice(0, 3)), saved.P); await p.waitForSelector('#fsOver.open .fs-it');
  await p.click('#fsOver [data-fs-i="0"]'); await p.click('#fsOver [data-fs-act=job]');
  p.removeAllListeners('dialog'); p.on('dialog', d => d.accept());
  await p.waitForFunction(() => FILE_LIST.filter(isStarted).length > 0, null, { timeout: 30000 });
  chk(await p.evaluate(() => canon(entry)) === before.e, '폴더 창에서 측정 건 열기 → 같은 값');
  // ⑨ 화면 오류
  chk(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(ok.map(x => '✔ ' + x).join('\n')); if (bad.length) console.log(bad.map(x => '✖ ' + x).join('\n'));
  console.log(`share: 시험 통과 ${ok.length}/${ok.length + bad.length}`);
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
