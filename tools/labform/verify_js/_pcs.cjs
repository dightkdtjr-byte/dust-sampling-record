// 시험 도우미: PC 여러 대(브라우저 컨텍스트)가 공유 폴더 하나(실제 임시 폴더)를 같이 씀 · 이름은 모두 지어낸 것
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const http = require('http');
const HTML = process.env.LV || path.join(__dirname, '..', 'work', 'LABVAULT.html');
function startServer(root) {
  fs.mkdirSync(root, { recursive: true }); fs.writeFileSync(path.join(root, '읽어보기.txt'), 'x');
  const KEY = 'k'.repeat(8) + Date.now();
  const srv = http.createServer((q, r) => { const u = new URL(q.url, 'http://x');
    if (!u.pathname.startsWith('/__lv/')) { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(HTML).pipe(r); return; }
    const op = u.pathname.slice(6); if (op === 'hello') { r.writeHead(200); r.end('{"app":"X"}'); return; }
    if (q.headers['x-lv-key'] !== KEY) { r.writeHead(403); r.end(); return; }
    const rel = (u.searchParams.get('p') || '').split('/').filter(Boolean); if (rel.some(s => s === '..')) { r.writeHead(400); r.end(); return; }
    const fp = path.join(root, ...rel); const J = o => { r.writeHead(200, { 'content-type': 'application/json' }); r.end(JSON.stringify(o)); };
    try {
      if (op === 'ping') return J({ ok: true });
      if (op === 'stat') { if (!fs.existsSync(fp)) { r.writeHead(404); return r.end(); } const s = fs.statSync(fp); return J(s.isDirectory() ? { kind: 'directory' } : { kind: 'file', mod: Math.floor(s.mtimeMs), size: s.size }); }
      if (op === 'list') { if (!fs.existsSync(fp)) { r.writeHead(404); return r.end(); } return J(fs.readdirSync(fp).map(n => { const s = fs.statSync(path.join(fp, n)); return s.isDirectory() ? { name: n, kind: 'directory' } : u.searchParams.get('i') === '1' ? { name: n, kind: 'file', mod: Math.floor(s.mtimeMs), size: s.size } : { name: n, kind: 'file' }; })); }
      if (op === 'mkdir') { fs.mkdirSync(fp, { recursive: true }); return J({ ok: true }); }
      if (op === 'mv') { const to = path.join(path.dirname(fp), u.searchParams.get('t')); if (!fs.existsSync(fp)) { r.writeHead(404); return r.end(); } if (fs.existsSync(to)) { r.writeHead(409); return r.end(); } fs.renameSync(fp, to); return J({ ok: true }); }
      if (op === 'rm') { if (fs.existsSync(fp)) fs.rmSync(fp, { recursive: true }); return J({ ok: true }); }
      if (op === 'file' && q.method === 'GET') { if (!fs.existsSync(fp) || fs.statSync(fp).isDirectory()) { r.writeHead(404); return r.end(); } const st = fs.statSync(fp); r.writeHead(200, { 'X-LV-Mtime': String(Math.floor(st.mtimeMs)) }); return r.end(fs.readFileSync(fp)); }
      if (op === 'file' && q.method === 'PUT') { const ch = []; q.on('data', d => ch.push(d)); q.on('end', () => { fs.mkdirSync(path.dirname(fp), { recursive: true }); fs.writeFileSync(fp, Buffer.concat(ch)); J({ ok: true }); }); return; }
      if (op === 'open') return J({ ok: true });
      r.writeHead(400); r.end();
    } catch (e) { r.writeHead(500); r.end(String(e)); }
  }).listen(0);
  return { srv, url: () => `http://localhost:${srv.address().port}/?k=${KEY}`, plain: () => `http://localhost:${srv.address().port}/`, root, qdir: path.join(root, '_공통', 'QAQC') };
}
async function pc(b, S, { share = true, name = 'PC' } = {}) {
  const ctx = await b.newContext({ viewport: { width: 1440, height: 900 }, acceptDownloads: true }); await ctx.addInitScript(() => { setInterval(() => { if (typeof sideToggle === 'function' && document.body && document.body.classList.contains('sideoff')) sideToggle(); }, 80); });
  const o = { ctx, errs: [], name };
  o.open = async () => { if (o.p) await o.p.close(); const p = o.p = await ctx.newPage(); p.on('pageerror', e => o.errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
    await p.goto(share ? S.url() : S.plain()); await p.waitForSelector('#newDrop', { timeout: 60000 }); return p; };
  o.frame = async () => { let F = null; for (let i = 0; i < 180 && !F; i++) { for (const f of o.p.frames()) { try { if (await f.evaluate(() => typeof qaWrites === 'function' && typeof FILE_LIST !== 'undefined')) { F = f; break; } } catch (e) {} } if (!F) await o.p.waitForTimeout(500); } if (!F) throw new Error(name + ': 시험기록부 틀 없음'); o.F = F; return F; };
  o.qaOpen = async () => { await o.p.click('[data-qa-open]'); const F = await o.frame(); await F.waitForSelector('.qapage', { timeout: 90000 }); return F; };
  o.add = async n => { await o.F.fill('#qaNew', n); await o.F.click('#qaAddForm button'); await o.F.waitForSelector(`.qa-p[aria-pressed="true"]:text-is("${n}")`); };
  o.pick = async n => { await o.F.click(`.qa-p:text-is("${n}")`); await o.F.waitForSelector(`.qa-p[aria-pressed="true"]:text-is("${n}")`); };
  o.set = async (key, v) => { await o.F.fill(`input[data-qa="${key}"]`, v); await o.F.dispatchEvent(`input[data-qa="${key}"]`, 'change'); };
  o.qa = async () => o.F.evaluate(() => JSON.parse(JSON.stringify(qa)));
  o.st = async () => o.F.evaluate(() => SHV.st);
  return o;
}
const readShare = S => { const o = {}; try { for (const n of fs.readdirSync(S.qdir)) o[n] = JSON.parse(fs.readFileSync(path.join(S.qdir, n), 'utf8')); } catch (e) {} return o; };
const sleep = ms => new Promise(r => setTimeout(r, ms));
function T(tag) { process.on('exit', c => { if (!c && T.fail) process.exitCode = 1; }); let pass = 0, fail = 0; const ok = (c, l, d) => { c ? pass++ : (fail++, T.fail = 1); console.log((c ? '  ✓ ' : '  ✕ ') + l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 700))); return c; }; ok.done = () => console.log(`${tag}: 시험 통과 ${pass}/${pass + fail}`); return ok; }
const F1 = '시험기록부_염화수소.xlsx', A1 = '시험기록부_암모니아.xlsx';
module.exports = { chromium, fs, path, startServer, pc, readShare, sleep, T, F1, A1 };
