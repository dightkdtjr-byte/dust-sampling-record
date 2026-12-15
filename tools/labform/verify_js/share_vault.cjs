// LABVAULT 공유 폴더 화면 시험 (tools/suite/공유폴더.md): 브라우저 안 폴더(OPFS)를 공유 폴더 대신 연결해
//   ① 처음 화면 「공유 폴더」 카드 → 연결 → 맨 위에 스택파일럿·측정·사업장 ② 「스택파일럿」 엑셀 두 번 누르기 → 시험기록부가 열리고 읽음
//   ③ 처음 화면에 엑셀을 끌어 놓기 → 「스택파일럿」에 넣고 시험기록부가 읽음 ④ 측정 건 폴더 → 「시험기록부에서 열기」 ⑤ 화면 오류 없음
//   node verify_js/share_vault.cjs <LABVAULT.html> <스택파일럿 견본 폴더(manifest.json)>
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const http = require('http');
(async () => {
  const [html, spDir] = process.argv.slice(2);
  if (!html || !spDir) { console.log('쓰는 법: node verify_js/share_vault.cjs <LABVAULT.html> <견본 폴더>'); process.exit(2); }
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const man = JSON.parse(fs.readFileSync(path.join(spDir, 'manifest.json'), 'utf8'));
  const log = man.files.find(f => /samplinglog-open/.test(f.rel)).rel, merc = man.files.find(f => /^open\/mercury-auto-c2/.test(f.rel)).rel;
  const b64 = rel => fs.readFileSync(path.join(spDir, rel)).toString('base64');
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1360, height: 860 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); }); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 240)));
  const inLF = async (fn, arg) => { for (let i = 0; i < 100; i++) { const f = p.frames().find(x => x !== p.mainFrame() && x.url() === 'about:srcdoc'); if (f) try { return await f.evaluate(fn, arg); } catch (e) {} await p.waitForTimeout(200); } return null; };
  const waitLF = async (src, ms = 60000) => { const t = Date.now(); while (Date.now() - t < ms) { const v = await inLF(new Function('return (' + src + ')')); if (v) return v; await p.waitForTimeout(300); } return null; };
  await p.goto(url); await p.waitForSelector('#cards');
  await p.evaluate(async ([m, mn, j]) => {
    const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true });
    const u = s => Uint8Array.from(atob(s), c => c.charCodeAt(0)); const put = async (parts, name, data) => { let d = root; for (const x of parts) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle(name, { create: true })).createWritable(); await w.write(data); await w.close(); };
    await put(['스택파일럿'], mn, u(m)); await put(['측정', '2026', '11월', j, '_프로그램용'], '측정.json', JSON.stringify({ app: '시험기록부', who: '다른사람', head: { date: '2026-11-20', site: '견본산업(주)', stack: 'S9', files: [] }, info: { site: '견본산업(주)', stack: 'S9', sampleDate: '2026-11-20' }, entry: {} }));
  }, [b64(merc), path.basename(merc), '2026-11-20 견본산업(주) S9']);
  // ①
  chk(await p.$('.sp-card.fcard') !== null, '처음 화면 「공유 폴더」 카드');
  await p.click('.sp-card.fcard'); await p.waitForSelector('#fsWin [data-fs-act=connect]'); await p.click('#fsWin [data-fs-act=connect]'); await p.waitForSelector('#fsWin .fs-it');
  const top = await p.$$eval('#fsWin .fs-it .nm', x => x.map(e => e.textContent));
  chk(top[0] === '스택파일럿' && top.includes('측정') && top.includes('읽어보기.txt'), '맨 위 폴더', top);
  // ②
  await p.click('#fsWin .fs-si:nth-of-type(2)'); await p.waitForFunction(() => document.querySelector('#fsWin .fs-title').textContent === '스택파일럿');
  await p.dblclick('#fsWin [data-fs-i="0"]');
  const r1 = await waitLF("typeof spState !== 'undefined' && spState && spState.m && !spState.busy && { n: spState.parsed.length, from: spState.raw[0].from }");
  chk(r1 && r1.n === 1 && r1.from && r1.from.join('/') === '스택파일럿' && /#app=labform/.test(p.url()), '두 번 누르기 → 시험기록부가 읽음', r1);
  // ③
  await inLF(() => { spState = null; closeModal(); });
  await p.click('.bar .tab[data-go=""]'); await p.waitForSelector('#home', { state: 'visible' });
  await p.evaluate(b => { const dt = new DataTransfer(); dt.items.add(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], '받은_통합기록부.xlsx')); document.querySelector('#home').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, b64(log));
  const r2 = await waitLF("typeof spState !== 'undefined' && spState && spState.m && !spState.busy && { n: spState.parsed.length, name: spState.raw[0].name, from: spState.raw[0].from }");
  const inbox = await p.evaluate(async () => (await LVShare.list(await LVShare.getDir(), ['스택파일럿'])).map(x => x.name));
  chk(r2 && r2.name === '받은_통합기록부.xlsx' && r2.from.join('/') === '스택파일럿' && inbox.includes('받은_통합기록부.xlsx'), '처음 화면에 끌어 놓기 → 「스택파일럿」에 넣고 읽음', { r2, inbox });
  // ④
  await inLF(() => { spState = null; closeModal(); });
  await p.click('.bar .tab[data-go="folder"]'); await p.waitForSelector('#folderView.on #fsWin .fs-it');
  await p.evaluate(() => FS.go(['측정', '2026', '11월'])); await p.waitForFunction(() => document.querySelector('#fsWin .fs-title').textContent === '11월');
  await p.click('#fsWin [data-fs-i="0"]'); await p.click('#fsWin [data-fs-act=job]');
  const r3 = await waitLF("info.stack === 'S9' && JSON.parse(localStorage.getItem('labform-share-v1') || 'null')");
  chk(r3 && r3.path.join('/') === '측정/2026/11월/2026-11-20 견본산업(주) S9', '측정 건 → 시험기록부에서 열기', r3);
  chk(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(ok.map(x => '✔ ' + x).join('\n')); if (bad.length) console.log(bad.map(x => '✖ ' + x).join('\n'));
  console.log(`share_vault: 시험 통과 ${ok.length}/${ok.length + bad.length}`);
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
