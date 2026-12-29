// 폴더 화면 탐색 시험 공통: LABVAULT.html 을 OPFS 가짜 공유 폴더로 띄우고, 측정 65개(두 해)를 바로 만들어 넣고, 드라이브 지연을 끼움
//   지연은 localStorage 「x-lat」(ms) · 폴더 열기·파일 열기·목록 읽기·파일 읽기마다 그만큼 기다림
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
exports.start = async (LV) => {
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(LV).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } });
  const T = { b, ctx, srv, url, errs: [] };
  await ctx.addInitScript(() => {
    window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true;
    const lat = () => { try { return +(localStorage.getItem('x-lat') || 0); } catch (e) { return 0; } }, wait = () => { const ms = lat(); window.__fsCalls = (window.__fsCalls || 0) + 1; return ms ? new Promise(r => setTimeout(r, ms)) : null; };
    const D = FileSystemDirectoryHandle.prototype, F = FileSystemFileHandle.prototype;
    for (const k of ['getDirectoryHandle', 'getFileHandle']) { const o = D[k]; D[k] = async function (...a) { await wait(); return o.apply(this, a); }; }
    { const o = F.getFile; F.getFile = async function (...a) { await wait(); return o.apply(this, a); }; }
    for (const k of ['entries', 'values']) { const o = D[k]; D[k] = function (...a) { const me = this; return (async function* () { await wait(); yield* o.apply(me, a); })(); }; }
    // 눌림 기록: 문서가 받은 click (시험이 「눌렀는데 아무 일도 없었다」를 가려내려고)
    window.__clicks = []; document.addEventListener('click', e => { window.__clicks.push([e.detail, (e.target.closest && e.target.closest('[data-fw-p]') || {}).dataset ? e.target.closest('[data-fw-p]').dataset.fwP : e.target.id || e.target.className || e.target.tagName]); }, true);
  });
  if (process.env.NAVDBG) await ctx.addInitScript(() => {   // 살피기: #fw 가 문서에서 떼어질 때 누가 했는지 적음
    const log = (el, how) => { try { const f = document.getElementById('fw'); if (f && el !== f && el.contains && el.contains(f)) (window.__lost = window.__lost || []).push(how + ' @' + (el.id || el.tagName) + ' hash=' + location.hash + ' :: ' + new Error().stack.split('\n').slice(3, 9).map(s => s.trim().replace(/https?:\S*?:(\d+):\d+\)?/, 'L$1')).join(' < ')); } catch (e) {} };
    const d = Object.getOwnPropertyDescriptor(Element.prototype, 'innerHTML'); Object.defineProperty(Element.prototype, 'innerHTML', { get: d.get, set(v) { log(this, 'innerHTML'); return d.set.call(this, v); }, configurable: true });
    for (const k of ['remove', 'replaceChildren', 'replaceWith']) { const o = Element.prototype[k]; Element.prototype[k] = function (...a) { log(this, k); return o.apply(this, a); }; }
    const rc = Node.prototype.removeChild; Node.prototype.removeChild = function (c) { if (c && c.nodeType === 1) log(c, 'removeChild'); return rc.call(this, c); };
  });
  T.page = async () => { const p = await ctx.newPage(); p.on('pageerror', e => T.errs.push(String(e))); p.on('dialog', d => d.accept('시험자')); await p.goto(url); await p.waitForSelector('#vault', { timeout: 30000 }); return p; };
  // 측정 n26 + n25 개: 연도\「NN. 사업장 배출구」\{채취기록부·시험기록부(항목 폴더·엑셀)·성적서}
  T.fixture = async (p, n26 = 40, n25 = 25) => { await p.evaluate(async ([n26, n25]) => {
    const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); localStorage.clear(); sessionStorage.clear();
    const dir = async (d, ...ps) => { for (const q of ps) d = await d.getDirectoryHandle(q, { create: true }); return d; }, put = async (d, n, s) => { const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(s); await w.close(); };
    const sites = ['가람산업(주)', '(주)가나다', '견본산업(주)'], items = [];
    for (const [y, n] of [['2026', n26], ['2025', n25]]) for (let i = 1; i <= n; i++) {
      const site = sites[i % 3], stack = '#' + (1 + (i % 4)), mm = String(1 + (i % 12)).padStart(2, '0'), dd = String(1 + (i % 27)).padStart(2, '0'), round = `${y}-${mm}-${dd} 회차`, name = `${String(i).padStart(2, '0')}. ${site} ${stack}`, rid = 'R' + (1700000000000 + i * 1000 + (+y)).toString(36);
      const m = await dir(root, y, name); await put(await dir(m, '_프로그램용'), '폴더.json', JSON.stringify({ site, round, stack, no: i, made: new Date().toISOString(), rid }));
      await dir(m, '채취기록부'); await dir(m, '성적서'); const t = await dir(m, '시험기록부');
      for (const k of ['01. 먼지', '02. 황화수소', '03. 암모니아']) { const d = await dir(t, k); await put(d, `시험기록부_${k.slice(4)}_${stack.slice(1)}.txt`, '값 ' + i); }
      await put(await dir(t, '_프로그램용'), '측정.json', JSON.stringify({ round: rid, info: { sample: `${y}-${mm}-${dd}`, files: [] }, entry: {}, saved: new Date().toISOString(), who: '오설록' }));
      items.push({ y, dir: name, site, round, stack, no: i, rid }); }
    const g = await dir(root, '기타'); await put(g, '메모.txt', '오설록이 남긴 글\n둘째 줄'); await put(await dir(g, '참고', '깊은 폴더'), '안쪽.txt', '안쪽 글');
    await put(await dir(root, '_프로그램용'), '측정목록.json', JSON.stringify({ v: 1, items }));
  }, [n26, n25]); await p.reload(); await p.waitForSelector('#vault'); await p.click('#vault [data-vault]'); await p.waitForSelector('#fw.dock:not([hidden]) .fw-row[data-fw-p]', { timeout: 30000 }); };
  T.lat = (p, ms) => p.evaluate(ms => { localStorage.setItem('x-lat', String(ms)); }, ms);
  T.st = p => p.evaluate(() => ({ path: FW.path.slice(), site: FW.site, hi: FW.hi, hist: FW.hist.map(k => JSON.parse(k)[0].join('/') + (JSON.parse(k)[1] ? '@' + JSON.parse(k)[1] : '')), dsel: FW.dsel, file: FW.file && FW.file.name, title: document.querySelector('#fwTitle').textContent, crumb: [...document.querySelectorAll('#fwFoot .fw-crumb button, #fwFoot .fw-crumb b')].map(x => x.textContent).join('>'), rows: [...document.querySelectorAll('#fwMain [data-fw-p]')].filter(r => !+getComputedStyle(r).getPropertyValue('--d')).length, first: (document.querySelector('#fwMain [data-fw-p]') || { dataset: {} }).dataset.fwP || '', back: !document.querySelector('#fwBack').disabled, fwd: !document.querySelector('#fwFwd').disabled, hash: location.hash, hlen: history.length, hs: history.state, on: (document.querySelector('#fwMain .on[data-fw-p]') || { dataset: {} }).dataset.fwP || '', top: (document.querySelector('#fwMain').firstElementChild || {}).scrollTop || 0 }));
  // 지금 폴더의 목록이 그려질 때까지 (맨 끝 칸의 자리 = FW.path)
  T.shown = p => p.evaluate(() => { const rs = [...document.querySelectorAll('#fwMain [data-fw-p]')].map(r => JSON.parse(r.dataset.fwP)), top = rs.filter(q => q.length === 1).length, f = rs[0]; return document.querySelector('#fwMain .fw-wait') ? '(읽는 중)' : !rs.length ? (document.querySelector('#fwMain .fw-empty') ? '(빈)' + document.querySelector('#fwTitle').textContent : '(없음)') : top ? '' : f.length === 2 && rs.some(q => q.length === 1) ? '' : f.slice(0, -1).join('/'); });
  // 화면의 목록이 그 폴더의 것이 될 때까지 (맨 위 줄이 든 폴더로 가림)
  T.settle = async (p, path, ms = 20000) => { const want = path.join('/'); try { await p.waitForFunction(want => { if (document.querySelector('#fwMain .fw-wait')) return false; const rs = [...document.querySelectorAll('#fwMain [data-fw-p]')].filter(r => !+getComputedStyle(r).getPropertyValue('--d')).map(r => JSON.parse(r.dataset.fwP)); if (!rs.length) return false; return want === '' ? rs.some(q => q.length === 1) : !rs.some(q => q.length === 1) && rs[0].slice(0, -1).join('/') === want; }, want, { timeout: ms, polling: 25 }); return true; } catch (e) { return false; } };
  T.row = (p, path) => p.locator(`#fwMain [data-fw-p='${JSON.stringify(path).replace(/'/g, "\\'")}']`);
  T.box = async (p, path) => p.evaluate(k => { const r = [...document.querySelectorAll('#fwMain [data-fw-p]')].find(x => x.dataset.fwP === k); if (!r) return null; r.scrollIntoView({ block: 'nearest' }); const b = r.querySelector('.n').getBoundingClientRect(); return { x: b.left + 20, y: b.top + b.height / 2 }; }, JSON.stringify(path));
  // 사람처럼 두 번 누름: 누르고 떼는 사이 hold ms, 두 누름 사이 gap ms
  T.dbl = async (p, path, gap = 110, hold = 70) => { const b = await T.box(p, path); if (!b) return false; await p.mouse.move(b.x, b.y); await p.mouse.down({ clickCount: 1 }); await p.waitForTimeout(hold); await p.mouse.up({ clickCount: 1 }); await p.waitForTimeout(gap); await p.mouse.down({ clickCount: 2 }); await p.waitForTimeout(hold); await p.mouse.up({ clickCount: 2 }); return true; };
  T.close = async () => { await b.close(); srv.close(); };
  return T;
};
exports.report = (name) => { const ok = [], bad = []; return { chk: (c, l, d) => { (c ? ok : bad).push(l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 500))); return !!c; }, done: () => { for (const l of ok) console.log('  OK  ' + l); for (const l of bad) console.log('  ✕ ' + l); console.log(`${name}: ${ok.length}/${ok.length + bad.length}`); return bad.length; } }; };
