// 폴더 브라우저 시험 공통: _fwfix.json 을 OPFS 에 풀고(측정 셋 + 깊은 폴더·300개 폴더·긴 이름·빈 폴더), 실제 마우스·키보드로 다룸
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http'); const path = require('path');
const LV = process.argv[2] || path.join(__dirname, '../work/LABVAULT.html');
const FIX = JSON.parse(fs.readFileSync(path.join(__dirname, '_fwfix.json'), 'utf8'));
exports.SHOTS = require('os').tmpdir();
exports.start = async (opt = {}) => {
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(LV).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: opt.w || 1440, height: opt.h || 900 } });
  const T = { b, ctx, srv, url, errs: [], dialogs: [], answer: '시험자' };
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true;
    // 드라이브 지연: 폴더·파일 한 번 부를 때마다 __LAT ms (sessionStorage 에 남겨 새로고침 뒤에도)
    try { window.__LAT = +(sessionStorage.getItem('__lat') || 0); } catch (e) { window.__LAT = 0; } window.__CALLS = 0;
    window.__LOG = []; const wait = (k, t, a) => { window.__CALLS++; if (window.__LOG.length < 5000) window.__LOG.push(k + ' ' + (t && t.name) + (a !== undefined ? '/' + a : '')); return window.__LAT ? new Promise(r => setTimeout(r, window.__LAT)) : null; };
    const D = FileSystemDirectoryHandle.prototype, F = FileSystemFileHandle.prototype;
    for (const k of ['getDirectoryHandle', 'getFileHandle']) { const o = D[k]; D[k] = async function (...a) { await wait(k, this, a[0]); return o.apply(this, a); }; }
    for (const k of ['entries', 'values', 'keys']) { const o = D[k]; D[k] = function (...a) { const it = o.apply(this, a), self = this; let first = true; return { [Symbol.asyncIterator]() { return this; }, async next() { if (first) { first = false; await wait(k, self); } return it.next(); }, async return(v) { return it.return ? it.return(v) : { done: true, value: v }; } }; }; }
    D[Symbol.asyncIterator] = D.entries;
    const g = F.getFile; F.getFile = async function () { await wait('getFile', this); return g.call(this); };
  });
  T.newPage = async (extra = {}) => { const p = await ctx.newPage(); T.p = p; p.on('pageerror', e => T.errs.push(String(e))); p.on('dialog', d => { T.dialogs.push(d.type() + ':' + d.message().slice(0, 200)); (T.onDialog ? T.onDialog(d) : d.accept(T.answer)); });
    await p.goto(url); await p.waitForSelector('#vault');
    await p.evaluate(async ([fix, extra]) => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); localStorage.clear(); sessionStorage.clear();
      const sub = async ps => { let d = root; for (const x of ps) d = await d.getDirectoryHandle(x, { create: true }); return d; };
      const put = async (ps, data) => { const d = await sub(ps.slice(0, -1)); const w = await (await d.getFileHandle(ps[ps.length - 1], { create: true })).createWritable(); await w.write(data); await w.close(); };
      for (const f of fix) { if (f.dir) await sub(f.p); else await put(f.p, Uint8Array.from(atob(f.b), c => c.charCodeAt(0))); }
      // 그 밖의 폴더: 깊은 폴더(5단계) · 300개 · 긴 이름 · 빈 폴더 · 파일 몇 개
      await sub(['기타', '깊은 폴더', '둘째', '셋째', '넷째', '다섯째']); await put(['기타', '깊은 폴더', '둘째', '셋째', '넷째', '다섯째', '맨 아래.txt'], '맨 아래 글');
      await sub(['기타', '빈 폴더']); await sub(['기타', '가 폴더']); await sub(['기타', '나 폴더']); await sub(['기타', '다 폴더', '다-1']); await put(['기타', '다 폴더', '다 글.txt'], '다'); await put(['기타', '가 폴더', '가 글.txt'], '가'); await put(['기타', '나 폴더', '나 글.txt'], '나');
      await put(['기타', '메모.txt'], '오설록이 남긴 글\n둘째 줄'); await put(['기타', '알수없음.bin'], 'x');
      await sub(['기타', '아주 긴 이름의 폴더 ' + '가나다라마바사아자차카타파하 '.repeat(8).trim()]); await put(['기타', '아주 긴 이름의 파일 ' + '가나다라마바사아자차카타파하 '.repeat(8).trim() + '.txt'], '긴');
      if (extra.many) { const d = await sub(['기타', '많은 폴더']); for (let i = 1; i <= extra.many; i++) { if (i % 3 === 0) await d.getDirectoryHandle('폴더 ' + String(i).padStart(3, '0'), { create: true }); else { const w = await (await d.getFileHandle('자료 ' + String(i).padStart(3, '0') + '.txt', { create: true })).createWritable(); await w.write('x' + i); await w.close(); } } }
    }, [FIX, extra]);
    await p.reload(); await p.waitForSelector('#vault'); await p.waitForTimeout(500);
    await p.click('#vault [data-vault]'); await p.waitForSelector('#fw.dock:not([hidden]) .fw-row[data-fw-p]', { timeout: 30000 }); await p.waitForTimeout(1500); return p; };
  T.lat = async ms => { await T.p.evaluate(ms => { window.__LAT = ms; sessionStorage.setItem('__lat', String(ms)); }, ms); };
  T.st = () => T.p.evaluate(() => ({ path: FW.path.join('/'), dsel: FW.dsel, file: FW.file && FW.file.name, at: (FW.at || []).join('/'), site: FW.site, q: FW.q, hits: FW.hits ? FW.hits.length : null, hi: FW.hi, hist: FW.hist.map(k => JSON.parse(k)[0].join('/') + (JSON.parse(k)[1] ? '@' + JSON.parse(k)[1] : '')), title: document.querySelector('#fwTitle').textContent, back: !document.querySelector('#fwBack').disabled, fwd: !document.querySelector('#fwFwd').disabled,
    rows: [...document.querySelectorAll('#fwMain [data-fw-p]')].map(r => JSON.parse(r.dataset.fwP).join('/')), on: [...document.querySelectorAll('#fwMain .on[data-fw-p]')].map(r => JSON.parse(r.dataset.fwP).join('/')), view: FW.view, top: (document.querySelector('#fwMain').firstElementChild || {}).scrollTop || 0, busy: fwTick.busy, crumbs: [...document.querySelectorAll('#fwFoot .fw-crumb button, #fwFoot .fw-crumb b')].map(b => b.textContent), side: (document.querySelector('#sideTree [aria-current="page"]') || {}).textContent || '', act: document.activeElement ? document.activeElement.tagName + '#' + document.activeElement.id + '.' + String(document.activeElement.className).slice(0, 30) : '' }));
  // 줄의 자리 (이름·아이콘·빈 곳)
  T.box = (pth, part = 'n') => T.p.evaluate(([pth, part]) => { const k = JSON.stringify(pth.split('/')), r = [...document.querySelectorAll('#fwMain [data-fw-p]')].find(r => r.dataset.fwP === k); if (!r) return null; r.scrollIntoView({ block: 'center' }); const b = r.getBoundingClientRect();
    if (part === 'row') return { x: b.right - 40, y: b.top + b.height / 2 }; const e = part === 'ico' ? r.querySelector('svg.fo, svg.fi') : r.querySelector('.n') || r.querySelector('span'); const c = e.getBoundingClientRect(); return { x: part === 'ico' ? c.left + c.width / 2 : c.left + Math.min(30, c.width / 2), y: c.top + c.height / 2 }; }, [pth, part]);
  T.click = async (pth, part) => { const c = await T.box(pth, part); if (!c) throw new Error('줄 없음 ' + pth); await T.p.mouse.move(c.x, c.y); await T.p.mouse.down(); await T.p.waitForTimeout(60); await T.p.mouse.up(); return c; };
  // 사람처럼 두 번 누름: 누름 70 ms · 사이 gap ms (기본 120)
  T.dbl = async (pth, part, gap = 120) => { const c = await T.box(pth, part); if (!c) throw new Error('줄 없음 ' + pth); const m = T.p.mouse; await m.move(c.x, c.y); await m.down({ clickCount: 1 }); await T.p.waitForTimeout(70); await m.up({ clickCount: 1 }); await T.p.waitForTimeout(gap); await m.down({ clickCount: 2 }); await T.p.waitForTimeout(70); await m.up({ clickCount: 2 }); return c; };
  T.waitPath = async (want, ms = 8000) => { const t0 = Date.now(); for (;;) { const s = await T.st(); const shown = s.title; if (s.path === want && s.hist[s.hi] !== undefined && s.hist[s.hi].split('@')[0] === want) return Date.now() - t0; if (Date.now() - t0 > ms) return -1; await T.p.waitForTimeout(40); } };
  T.goto = async pth => { await T.p.evaluate(async q => { FW.path = q ? q.split('/') : []; FW.site = ''; FW.dsel = null; FW.file = null; await fwLoad(); }, pth); await T.p.waitForTimeout(250); };
  T.shot = n => T.p.screenshot({ path: path.join(exports.SHOTS, n + '.png') });
  T.close = async () => { await b.close(); srv.close(); };
  return T;
};
exports.report = (name) => { const rows = []; return { rows, chk: (c, l, d) => { rows.push([c ? 'PASS' : 'FAIL', l, d]); console.log((c ? '  OK  ' : '  ✕ ') + l + ' · ' + JSON.stringify(d === undefined ? '' : d).slice(0, 900)); }, note: (l, d) => console.log('  --  ' + l + ' · ' + JSON.stringify(d === undefined ? '' : d).slice(0, 900)), done: () => { const ok = rows.filter(r => r[0] === 'PASS').length; console.log(`${name}: ${ok}/${rows.length}`); } }; };
