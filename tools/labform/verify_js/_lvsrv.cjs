// 시험용 도우미(labvault_server.ps1 과 같은 주소·응답)를 node 로: 실제 임시 폴더를 두 브라우저(=두 PC)가 같이 씀
const http = require('http'), fs = require('fs'), path = require('path');
module.exports = function start(html, root, opt = {}) {
  fs.mkdirSync(root, { recursive: true });
  const key = 'a'.repeat(64); const log = [];
  const ci = !!opt.caseInsensitive;   // 윈도처럼 대소문자를 가리지 않는 폴더 흉내
  const real = (full) => { if (!ci) return full; const rel = path.relative(root, full).split(path.sep).filter(Boolean); let cur = root; for (const q of rel) { let hit = q; try { const m = fs.readdirSync(cur).find(n => n.toLowerCase() === q.toLowerCase()); if (m) hit = m; } catch (e) {} cur = path.join(cur, hit); } return cur; };
  const pathOf = p => { const parts = String(p || '').split('/').filter(x => x !== ''); for (const x of parts) if (x === '.' || x === '..' || /[\\:*?"<>|]/.test(x)) return null; return real(path.join(root, ...parts)); };
  const srv = http.createServer((q, r) => {
    const u = new URL(q.url, 'http://localhost'); const send = (code, body, type) => { r.writeHead(code, Object.assign({ 'Cache-Control': 'no-store' }, type ? { 'content-type': type } : {}, r.__h || {})); r.end(body || ''); };
    const json = o => send(200, JSON.stringify(o), 'application/json; charset=utf-8');
    if (u.pathname === '/' || u.pathname === '/LABVAULT.html') { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); return; }
    if (!u.pathname.startsWith('/__lv/')) return send(404);
    if (u.pathname === '/__lv/hello') return json({ app: 'LABVAULT' });
    if (u.pathname === '/__lv/pair') return json({ key });
    if (q.headers['x-lv-key'] !== key) return send(403);
    const op = u.pathname.slice(6), f = pathOf(u.searchParams.get('p')); if (f == null) return send(400);
    if (opt.down && opt.down()) return send(500);
    if (opt.lost && opt.lost(u.searchParams.get('p') || '')) return send(500);
    log.push(q.method + ' ' + op + ' ' + (u.searchParams.get('p') || ''));
    try {
      if (op === 'ping') return json(opt.noTree ? { ok: true, name: 'LABVAULT' } : { ok: true, name: 'LABVAULT', tree: 1 });   // noTree: 예전 실행 파일의 도우미 (tree 를 모름)
      if (op === 'tree' && !opt.noTree) { if (!fs.existsSync(f) || !fs.statSync(f).isDirectory()) return send(404); const dep = Math.max(0, Math.min(3, +u.searchParams.get('d') || 0));
        const walk = (dir, lv) => fs.readdirSync(dir, { withFileTypes: true }).map(e => { const o = { name: e.name, kind: e.isDirectory() ? 'directory' : 'file' }, q = path.join(dir, e.name); if (o.kind === 'file') { const s = fs.statSync(q); o.mod = Math.floor(s.mtimeMs); o.size = s.size; } else if (lv < dep) o.kids = walk(q, lv + 1); return o; });
        return json(walk(f, 0)); }
      if (op === 'stat') { if (!fs.existsSync(f)) return send(404); const s = fs.statSync(f); return json(s.isDirectory() ? { kind: 'directory' } : { kind: 'file', mod: Math.floor(s.mtimeMs), size: s.size }); }
      if (op === 'list') { if (!fs.existsSync(f) || !fs.statSync(f).isDirectory()) return send(404); return json(fs.readdirSync(f, { withFileTypes: true }).map(e => { const o = { name: e.name, kind: e.isDirectory() ? 'directory' : 'file' }; if (u.searchParams.get('i') === '1' && o.kind === 'file') { const s = fs.statSync(path.join(f, e.name)); o.mod = Math.floor(s.mtimeMs); o.size = s.size; } return o; })); }
      const miss = () => u.searchParams.get('n') === '1' && !fs.existsSync(path.dirname(f));   // 위 폴더가 없으면 만들지 않음 (실행 파일과 같게)
      if (op === 'mkdir' && q.method === 'POST') { if (miss()) return send(404); fs.mkdirSync(f, { recursive: true }); return json({ ok: true }); }
      if (op === 'file' && q.method === 'GET') { if (!fs.existsSync(f) || !fs.statSync(f).isFile()) return send(404); r.__h = { 'X-LV-Mtime': String(Math.floor(fs.statSync(f).mtimeMs)) }; return send(200, fs.readFileSync(f), 'application/octet-stream'); }
      if (op === 'file' && q.method === 'PUT') { if (opt.locked && opt.locked(u.searchParams.get('p') || '')) { q.resume(); return send(500, 'locked'); } const ch = []; q.on('data', d => ch.push(d)); q.on('end', () => { try { if (miss()) return send(404); fs.mkdirSync(path.dirname(f), { recursive: true }); fs.writeFileSync(f, Buffer.concat(ch)); json({ ok: true }); } catch (e) { send(500, String(e)); } }); return; }
      if (op === 'open' && q.method === 'POST') { if (opt.noOpen) return send(500); log.push('OPEN ' + f); return json({ ok: true }); }
      if (op === 'mv' && q.method === 'POST' && !opt.noMv) { const to = path.join(path.dirname(f), u.searchParams.get('t')); if (!fs.existsSync(f)) return send(404); if (opt.mvFail) return send(500, 'EBUSY'); if (fs.existsSync(to)) return send(409); fs.renameSync(f, to); return json({ ok: true }); }
      if (op === 'rm' && q.method === 'DELETE') { if (fs.existsSync(f)) { if (u.searchParams.get('r') === '1') fs.rmSync(f, { recursive: true, force: true }); else if (fs.statSync(f).isDirectory()) fs.rmdirSync(f); else fs.unlinkSync(f); } return json({ ok: true }); }
      return send(404);
    } catch (e) { return send(500, String(e)); }
  }).listen(0);
  const port = srv.address().port;
  return { srv, port, key, url: `http://localhost:${port}/?k=${key}`, log, root, close: () => srv.close() };
};
// 폴더 나무를 글로 (시험 출력용)
module.exports.tree = function tree(dir, pre = '') { const out = []; for (const e of fs.readdirSync(dir, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) { out.push(pre + e.name + (e.isDirectory() ? '/' : '')); if (e.isDirectory()) out.push(...tree(path.join(dir, e.name), pre + '  ')); } return out; };
