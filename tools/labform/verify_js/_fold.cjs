// 공통 준비: 가짜 공유 폴더(OPFS) + 허가증(#1 먼지·황화수소, #2 황화수소)
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
exports.start = async (html, opt = {}) => {
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1900, height: 900 } }); const p = await ctx.newPage();
  const errs = [], toasts = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept(d.type() === 'prompt' ? '오설록' : undefined));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  const url = `http://localhost:${srv.address().port}/`;
  const boot = async (wipe) => {
    await p.goto(url); await p.waitForFunction(() => !!window.LVShare && !!document.querySelector('#btnShare') && window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
    if (wipe) await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
    await p.evaluate(() => { window.__toasts = []; const o = window.toast; window.toast = function (m) { window.__toasts.push(String(m)); return o.apply(this, arguments); }; });
  };
  const connect = async () => { await p.click('#btnShare'); await p.waitForSelector('#shConnect'); await p.click('#shConnect'); await p.waitForFunction(() => document.querySelector('#btnShare').dataset.st === 'ok'); await p.evaluate(() => closeModal()); };
  await boot(true); await connect();
  const P = opt.permit || { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }, { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
  await p.waitForTimeout(1500); await p.evaluate(P => { closeModal(); window.__labTest.setInfo && window.__labTest.setInfo({ tester: '오설록', client: '견본기관', sample: '2027-01-11', receipt: '2027-01-11', analysis: '2027-01-12' }); window.__labTest.setPermit(P); }, P); await p.waitForTimeout(300); await p.evaluate(() => closeModal());
  for (const c of (opt.stacks || ['#1'])) { await p.click(`[data-rd-stack="${c}"]`); await p.waitForTimeout(500); }
  if ((opt.stacks || ['#1']).length === 1) { await p.click('#rdStepNext').catch(() => {}); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]').catch(() => {}); await p.waitForTimeout(400); }
  const idle = async () => { await p.evaluate(() => document.activeElement && document.activeElement.blur()); await p.waitForFunction(() => !SHV.busy && !SHV.pending && !fsBusy, null, { timeout: 200000 }); };
  const scan = async () => { await idle(); return p.evaluate(() => window.__labTest.folderScan()); };
  const toastsOf = () => p.evaluate(() => { const t = window.__toasts.slice(); window.__toasts.length = 0; return t; });
  const stop = async () => { await b.close(); srv.close(); };
  return { p, ctx, errs, boot, connect, idle, scan, toastsOf, stop, url };
};
// 페이지 안에서 쓰는 도우미들 (문자열로 넣음)
exports.inpage = () => {
  window.H = {
    f: re => FILE_LIST.find(x => re.test(x)),
    // 지금 값은 그대로 두고, vals 로 채운 기록부 바이트를 만듦
    async build(f, vals) { const keepE = JSON.stringify(entry), keepC = JSON.stringify(CALC); for (const [c, v] of Object.entries(vals)) entSet(f, c, v); const bytes = await buildFile(f); entry = cleanEntry(JSON.parse(keepE)); saveEntry(); for (const k in CALC) delete CALC[k]; Object.assign(CALC, JSON.parse(keepC)); render(); return bytes; },
    sample(f) { const o = {}; let i = 0; for (const u of unitsOf(f)) { if (u.fld.g === 'name' || u.fld.pol !== 'sample') continue; o[u.c] = String(Number((1.5 + (i++ % 40) * 0.37).toFixed(2))); } return o; },
    path(code) { return rdFoldPath(code || RD.cur); },
    async put(parts, name, bytes) { const h = await LVShare.getDir(); await LVShare.write(h, parts, name, bytes); },
    async ls(parts) { try { return (await LVShare.list(await LVShare.getDir(), parts)).map(x => x.name + (x.kind === 'directory' ? '/' : '')).sort(); } catch (e) { return null; } },
    async get(parts, name) { const h = await LVShare.getDir(), d = await LVShare.sub(h, parts, false); return new Uint8Array(await (await (await d.getFileHandle(name)).getFile()).arrayBuffer()); },
    // 엑셀 셀 고치기: edits = { '시트!A1': {v: 값(숫자|문자|null=지움), keepF: 수식 남김, noV: 캐시값 없앰} }
    async edit(bytes, edits) { const zip = await JSZip.loadAsync(bytes), wb = await zip.file('xl/workbook.xml').async('string'), rl = await zip.file('xl/_rels/workbook.xml.rels').async('string'); const log = {};
      const by = {}; for (const [ref, e] of Object.entries(edits)) { const i = ref.lastIndexOf('!'); (by[ref.slice(0, i)] = by[ref.slice(0, i)] || []).push([ref.slice(i + 1), e]); }
      for (const [sh, list] of Object.entries(by)) { const m = [...wb.matchAll(/<sheet\b[^>]*>/g)].map(x => x[0]).find(x => x.includes(`name="${sh.replace(/&/g, '&amp;')}"`)); if (!m) { log[sh] = 'no sheet'; continue; } const rid = /r:id="([^"]+)"/.exec(m)[1]; const tg = new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*>`).exec(rl)[0]; let path = /Target="([^"]+)"/.exec(tg)[1]; path = path.startsWith('/') ? path.slice(1) : 'xl/' + path;
        let x = await zip.file(path).async('string');
        for (const [a, e] of list) { const re = new RegExp(`<c r="${a}"([^>]*?)(/>|>([\\s\\S]*?)</c>)`); const mm = re.exec(x); const st = mm ? (/\ss="\d+"/.exec(mm[1]) || [''])[0] : ''; const fml = mm && mm[3] ? (/<f\b[\s\S]*?(<\/f>|\/>)/.exec(mm[3]) || [''])[0] : ''; log[sh + '!' + a] = mm ? mm[0].slice(0, 200) : 'absent';
          let cell; if (e.noV) cell = `<c r="${a}"${st}>${fml}</c>`; else if (e.v === null) cell = `<c r="${a}"${st}/>`; else if (typeof e.v === 'number') cell = `<c r="${a}"${st}>${e.keepF ? fml : ''}<v>${e.v}</v></c>`; else if (e.keepF) cell = `<c r="${a}"${st} t="str">${fml}<v>${e.v}</v></c>`; else cell = `<c r="${a}"${st} t="inlineStr"><is><t>${e.v}</t></is></c>`;
          if (mm) x = x.replace(re, () => cell); else { const row = /\d+$/.exec(a)[0], rr = new RegExp(`(<row\\b[^>]*\\sr="${row}"[^>]*>)([\\s\\S]*?)(</row>)`), rm = rr.exec(x); if (rm) { // 열 순서 맞춰 끼움
              const col = s => { let n = 0; for (const ch of s.replace(/\d+/g, '')) n = n * 26 + ch.charCodeAt(0) - 64; return n; }; const cs = [...rm[2].matchAll(/<c r="([A-Z]+)\d+"/g)]; const nxt = cs.find(q => col(q[1]) > col(a)); const body = nxt ? rm[2].slice(0, nxt.index) + cell + rm[2].slice(nxt.index) : rm[2] + cell; x = x.replace(rr, () => rm[1] + body + rm[3]); } else log[sh + '!' + a] += ' (row absent, not written)'; } }
        zip.file(path, x); }
      return { bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), log }; },
    async cell(bytes, ref) { const B = await readBook(bytes), i = ref.lastIndexOf('!'); return B.sheets[ref.slice(0, i)].get(ref.slice(i + 1)); },
    state(f, code) { return withJob(code || RD.cur, () => { const w = entry.wb[f] || {}; return { on: !!w.on, deep: isDeep(f), src: w.src && w.src.name, date: w.date, nvals: Object.keys(w.vals || {}).length, vals: Object.fromEntries(Object.entries(w.vals || {}).map(([k, v]) => [k, v.v])) }; }); },
    res(code) { return rdState(code || RD.cur).items.filter(x => !x.none).map(x => ({ f: x.f, done: x.done, res: x.res.map(r => r.st + ':' + r.text) })); },
    seen() { return Object.fromEntries(Object.entries(FSEEN).map(([k, v]) => [k.split('/').slice(-2).join('/'), String(v).replace(/^\d+:\d+/, 'T')])); },
  };
};
