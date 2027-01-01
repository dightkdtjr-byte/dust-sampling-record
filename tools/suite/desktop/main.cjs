// LABVAULT.exe: LABVAULT.html 을 창 하나로 열고, 공유 폴더(K:\협업 문서함\LABVAULT)를 직접 읽고 씀.
//   폴더를 고르는 창이 없음. 설정과 작업 중인 값은 %APPDATA%\LABVAULT 에 남아 exe 를 새 파일로 바꿔도 그대로임.
//   PC의 포트를 열지 않고(http://localhost 요청을 프로그램 안에서 받음) 인터넷으로는 아무것도 보내지 않음.
const { app, BrowserWindow, Menu, protocol, session, shell, ipcMain, dialog, Notification } = require('electron');
const path = require('node:path'), fs = require('node:fs'), crypto = require('node:crypto');
const PAGE = path.join(__dirname, 'LABVAULT.html'), HOME = 'http://localhost/', KEY = crypto.randomBytes(32).toString('hex');
const SHARE = path.join('협업 문서함', 'LABVAULT'), TEST = process.env.LV_TEST_ROOT || '';
const NO_OPEN = /\.(exe|bat|cmd|com|ps1|psm1|vbs|vbe|js|jse|wsf|wsh|msi|msp|scr|lnk|hta|cpl|reg|jar|pif|url|dll|sys)$/i;
app.setName('LABVAULT'); if (process.env.LV_TEST_DATA) app.setPath('userData', process.env.LV_TEST_DATA);
if (!app.requestSingleInstanceLock()) app.quit();

// ── 공유 폴더 찾기: K: 먼저, 없으면 다른 드라이브 글자. 찾은 곳은 기억하지 않아도 됨(매번 바로 찾음)
const isDir = async p => { try { return (await fs.promises.stat(p)).isDirectory(); } catch (e) { return false; } };
const drives = () => (TEST ? [TEST] : ['K', ...'DEFGHIJLMNOPQRSTUVWXYZ'].map(c => c + ':\\'));
let root = '', rootAt = 0;   // rootAt: 마지막으로 폴더가 보인 때
async function findRoot() {
  if (root && await isDir(root)) { rootAt = Date.now(); return root; }
  root = ''; for (const d of drives()) { const p = path.join(d, SHARE); if (await isDir(p)) { root = p; rootAt = Date.now(); break; } }
  return root;
}
const pathOf = p => {   // 공유 폴더 밖으로는 못 나감
  const parts = String(p || '').split('/').filter(Boolean);
  return parts.some(x => x === '.' || x === '..' || /[\\:*?"<>|]/.test(x)) ? null : path.join(root, ...parts);
};
const res = (code, body, type, more) => new Response(body ?? null, { status: code, headers: { 'Cache-Control': 'no-store', ...(type ? { 'Content-Type': type } : {}), ...more } });
const json = o => res(200, JSON.stringify(o), 'application/json; charset=utf-8');
// 화면 파일에 들어 있는 두 프로그램(58 MB)은 따로 내어 줌: 창이 파일을 통째로 읽느라 늦게 뜨지 않게
let pageP = null; const page = () => pageP = pageP || fs.promises.readFile(PAGE).then(b => {
  const apps = {}, out = [], tag = Buffer.from('<script type="application/octet-stream" id="app-'); let at = 0;
  for (let i; (i = b.indexOf(tag, at)) >= 0;) { const q = b.indexOf('">', i + tag.length), z = b.indexOf('</script>', q), id = b.toString('utf8', i + tag.length, q); if (q < 0 || z < 0 || !/^[a-z]+$/.test(id)) break;
    apps[id] = Buffer.from(b.toString('latin1', q + 2, z), 'base64'); out.push(b.subarray(at, q + 1), Buffer.from(` data-src="/app/${id}">`)); at = z; }
  out.push(b.subarray(at)); return { html: Buffer.concat(out), apps };
}).catch(e => { pageP = null; throw e; });
async function answer(q) {
  const u = new URL(q.url), fp = fs.promises; if (u.host !== 'localhost') return res(403);
  if (u.pathname === '/' || u.pathname === '/LABVAULT.html') return res(200, (await page()).html, 'text/html; charset=utf-8');
  if (u.pathname.startsWith('/app/')) { const a = (await page()).apps[u.pathname.slice(5)]; return a ? res(200, a, 'application/octet-stream') : res(404); }
  if (!u.pathname.startsWith('/__lv/')) return res(404);
  if (q.headers.get('x-lv-key') !== KEY) return res(403);
  const op = u.pathname.slice(6), m = q.method; if (op === 'ping') return json({ ok: true, name: 'LABVAULT', tree: 1 });
  // 읽기는 3초 안에 보인 폴더면 다시 확인하지 않음 (한 번 읽을 때마다 드라이브를 두 번 부르지 않게). 못 찾았다고 답하기 전과 쓰기 전에는 꼭 확인함
  const read = m === 'GET', near = read && !!root && Date.now() - rootAt < 3000, off = () => res(op === 'stat' || op === 'list' ? 500 : 503, '공유 폴더가 보이지 않습니다');
  if (!near && !(await findRoot())) return off();   // 드라이브 로그인 전: 아무것도 만들지 않음
  const f = pathOf(u.searchParams.get('p')); if (f === null) return res(400);
  try {
    const st = await fp.stat(f).catch(e => { if (e.code === 'ENOENT' || e.code === 'ENOTDIR') return null; throw e; });
    if (!st && near && !(await findRoot())) return off();
    if (op === 'stat') return st ? json(st.isDirectory() ? { kind: 'directory' } : { kind: 'file', mod: Math.floor(st.mtimeMs), size: st.size }) : res(404);
    if (op === 'list') { if (!st || !st.isDirectory()) return res(404); const xs = (await fp.readdir(f, { withFileTypes: true })).map(e => ({ name: e.name, kind: e.isDirectory() ? 'directory' : 'file' }));
      if (u.searchParams.get('i') === '1') { const q = xs.filter(x => x.kind === 'file'); await Promise.all(Array.from({ length: Math.min(16, q.length) }, async () => { for (let x; (x = q.pop());) { try { const s = await fp.stat(path.join(f, x.name)); x.mod = Math.floor(s.mtimeMs); x.size = s.size; } catch (e) {} } })); }   // 날짜·크기: 파일을 열지 않고 알려 줌
      return json(xs); }
    if (op === 'tree') { if (!st || !st.isDirectory()) return res(404); const dep = Math.max(0, Math.min(3, +u.searchParams.get('d') || 0));   // 폴더와 안쪽 폴더의 목록을 한 번에 (창이 폴더마다 따로 묻지 않게). 파일은 날짜·크기, 폴더는 kids
      const walk = async (dir, lv) => { const xs = (await fp.readdir(dir, { withFileTypes: true })).map(e => ({ name: e.name, kind: e.isDirectory() ? 'directory' : 'file' })), q = xs.filter(x => x.kind === 'file');
        await Promise.all(Array.from({ length: Math.min(16, q.length) }, async () => { for (let x; (x = q.pop());) { try { const s = await fp.stat(path.join(dir, x.name)); x.mod = Math.floor(s.mtimeMs); x.size = s.size; } catch (e) {} } }));
        if (lv < dep) for (const x of xs) if (x.kind === 'directory') { try { x.kids = await walk(path.join(dir, x.name), lv + 1); } catch (e) { if (e.code === 'ENOENT' || e.code === 'ENOTDIR') x.gone = 1; } }
        return xs; };
      return json(await walk(f, 0)); }
    const miss = async () => u.searchParams.get('n') === '1' && !(await fp.stat(path.dirname(f)).then(s => s.isDirectory(), () => false));   // n=1: 위 폴더가 없으면 만들지 않음
    if (op === 'mkdir' && m === 'POST') { if (await miss()) return res(404); await fp.mkdir(f, { recursive: true }); return json({ ok: true }); }
    if (op === 'file' && m === 'GET') return st && st.isFile() ? res(200, await fp.readFile(f), 'application/octet-stream', { 'X-LV-Mtime': String(Math.floor(st.mtimeMs)) }) : res(404);
    if (op === 'file' && m === 'PUT') { const b = Buffer.from(await q.arrayBuffer()); if (u.searchParams.get('n') !== '1') await fp.mkdir(path.dirname(f), { recursive: true }); else if (await miss()) return res(404); await fp.writeFile(f, b); return json({ ok: true }); }
    if (op === 'open' && m === 'POST') { if (!st) return res(404); if (NO_OPEN.test(f)) return res(403); const bad = TEST ? '' : await shell.openPath(f); return bad ? res(500, bad) : json({ ok: true }); }
    if (op === 'mv' && m === 'POST') { const t = u.searchParams.get('t') || ''; if (!t || /[\\/:*?"<>|]/.test(t) || t === '.' || t === '..' || f === root || path.relative(root, f) === '') return res(400); if (!st) return res(404); const to = path.join(path.dirname(f), t);   // 같은 자리에서 이름만 바꿈
      if (await fp.stat(to).then(() => true, e => e.code !== 'ENOENT')) return res(409); try { await fp.rename(f, to); } catch (e) { if (e.code === 'ENOENT') return res(404); throw e; } return json({ ok: true }); }
    if (op === 'rm' && m === 'DELETE') { if (f === root || path.relative(root, f) === '') return res(400); if (st) { if (!st.isDirectory()) await fp.unlink(f); else if (u.searchParams.get('r') === '1') await fp.rm(f, { recursive: true, force: true }); else await fp.rmdir(f); } return json({ ok: true }); }
    return res(404);
  } catch (e) { return res(500, String(e && e.message)); }
}

// ── 이름을 묻는 작은 창 (exe 에는 prompt() 가 없음)
ipcMain.on('lv-prompt', (ev, text, value) => {
  const own = BrowserWindow.fromWebContents(ev.sender); let out = null;
  const w = new BrowserWindow({ parent: own || undefined, modal: true, width: 420, height: 190, useContentSize: true, resizable: false, minimizable: false, maximizable: false, autoHideMenuBar: true, title: 'LABVAULT', show: false, webPreferences: { preload: path.join(__dirname, 'ask.cjs'), sandbox: true, contextIsolation: true } });
  const got = (e, v) => { if (e.sender === w.webContents) { out = v; w.close(); } };
  ipcMain.on('lv-answer', got);
  w.webContents.on('did-finish-load', () => { w.webContents.send('lv-ask', String(text ?? ''), String(value ?? '')); w.show(); });
  w.on('closed', () => { ipcMain.removeListener('lv-answer', got); ev.returnValue = out; if (own && !own.isDestroyed()) own.focus(); });
  w.loadFile(path.join(__dirname, 'ask.html'));
});

let win = null;
const prefs = { preload: path.join(__dirname, 'preload.cjs'), nodeIntegrationInSubFrames: true, contextIsolation: true, nodeIntegration: false, sandbox: true, plugins: true, spellcheck: false, backgroundThrottling: false };
function wire(w) {
  w.webContents.setWindowOpenHandler(({ url }) => {
    if (/^(blob:http:\/\/localhost\/|about:blank)/.test(url)) return { action: 'allow', overrideBrowserWindowOptions: { width: 1000, height: 900, autoHideMenuBar: true, title: 'LABVAULT', webPreferences: prefs } };
    if (/^https:\/\//.test(url)) shell.openExternal(url); return { action: 'deny' };
  });
  w.webContents.on('did-create-window', c => wire(c));
  w.webContents.on('will-navigate', (e, url) => { if (!url.startsWith(HOME) && !/^(blob:|about:)/.test(url)) e.preventDefault(); });
  w.webContents.on('will-prevent-unload', e => { if (dialog.showMessageBoxSync(w, { type: 'question', title: 'LABVAULT', message: '저장하지 않은 내용이 있습니다.', buttons: ['나가기', '취소'], defaultId: 1, cancelId: 1, noLink: true }) === 0) e.preventDefault(); });
  w.on('app-command', (e, c) => { const h = w.webContents.navigationHistory; if (c === 'browser-backward' && h.canGoBack()) h.goBack(); if (c === 'browser-forward' && h.canGoForward()) h.goForward(); });
}
async function offerFolder() {   // 「협업 문서함」은 있는데 LABVAULT 폴더만 아직 없을 때(맨 처음 쓰는 회사): 물어보고 만듦
  if (await findRoot()) return; const at = path.join(drives()[0], '협업 문서함'); if (!(await isDir(at))) return;
  const r = await dialog.showMessageBox(win, { type: 'question', title: 'LABVAULT', message: '공유 폴더에 LABVAULT 폴더가 없습니다. 만들까요?', detail: path.join(at, 'LABVAULT'), buttons: ['만들기', '취소'], defaultId: 1, cancelId: 1, noLink: true });
  if (r.response === 0) { try { await fs.promises.mkdir(path.join(at, 'LABVAULT')); win.reload(); } catch (e) { dialog.showErrorBox('LABVAULT', '폴더를 만들지 못했습니다.\n' + e.message); } }
}
function waitFolder() {   // 드라이브 로그인 전에 켰으면: 폴더가 보이는 대로 저절로 연결
  const t = setInterval(async () => { if (!win || win.isDestroyed()) return clearInterval(t); if (await findRoot()) { clearInterval(t); win.webContents.executeJavaScript('window.dispatchEvent(new Event("lv-folder"))').catch(() => {}); } }, 3000);
}
app.on('second-instance', () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
app.on('window-all-closed', () => app.quit());
app.whenReady().then(async () => {
  const ses = session.defaultSession; protocol.handle('http', answer);
  ses.webRequest.onBeforeRequest({ urls: ['https://*/*', 'ws://*/*', 'wss://*/*', 'ftp://*/*'] }, (d, cb) => { console.log('막음', d.url); cb({ cancel: true }); });
  ses.setPermissionRequestHandler((wc, p, cb) => cb(/^(clipboard-|fullscreen)/.test(p)));
  ses.on('will-download', (e, it) => {   // 「받기」: 묻지 않고 다운로드 폴더에. 같은 이름이 있으면 (1), (2)
    const dir = process.env.LV_TEST_DL || app.getPath('downloads'), n = path.parse(it.getFilename()); let to = path.join(dir, n.base); for (let i = 1; fs.existsSync(to); i++) to = path.join(dir, `${n.name} (${i})${n.ext}`);
    it.setSavePath(to); it.once('done', (x, s) => { if (!Notification.isSupported()) return; const t = new Notification({ title: s === 'completed' ? '다운로드 폴더에 받았습니다' : '받지 못했습니다', body: path.basename(to), silent: true }); if (s === 'completed') t.on('click', () => shell.showItemInFolder(to)); t.show(); });
  });
  Menu.setApplicationMenu(Menu.buildFromTemplate([{ label: '보기', submenu: [{ role: 'reload', label: '새로고침', accelerator: 'F5' }, { role: 'reload', label: '새로고침 (Ctrl+R)', accelerator: 'CmdOrCtrl+R' }, { role: 'zoomIn', label: '크게', accelerator: 'CmdOrCtrl+=' }, { role: 'zoomOut', label: '작게' }, { role: 'resetZoom', label: '원래 크기' }, { role: 'togglefullscreen', label: '전체 화면' }] }, { label: '편집', role: 'editMenu' }]));
  win = new BrowserWindow({ width: 1500, height: 940, minWidth: 900, minHeight: 600, title: 'LABVAULT', icon: path.join(__dirname, 'icon.png'), autoHideMenuBar: true, backgroundColor: '#ffffff', show: false, webPreferences: prefs });
  let left = false; win.on('close', e => {   // 닫기: 막 넣은 값을 폴더에 다 쓴 뒤 닫음 (길어도 8초)
    if (left || !win || win.webContents.isCrashed()) return; e.preventDefault(); left = true; const w = win;
    Promise.race([w.webContents.executeJavaScript('window.lvFlush ? lvFlush() : true').catch(() => {}), new Promise(r => setTimeout(r, 8000))]).then(() => { if (!w.isDestroyed()) w.close(); setTimeout(() => { left = false; }, 1500); });
  });
  wire(win); win.once('ready-to-show', () => { if (!TEST) win.maximize(); win.show(); }); win.on('closed', () => { win = null; });
  const there = await findRoot(); await win.loadURL(HOME + '?k=' + KEY); if (!there) { await offerFolder(); if (win && !(await findRoot())) waitFolder(); }
});
