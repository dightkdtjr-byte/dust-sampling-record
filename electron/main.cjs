const { app, BrowserWindow, Menu, protocol, net, shell, ipcMain, session, dialog, screen } = require('electron');
const path = require('node:path');
const fs = require('node:fs');
const { pathToFileURL } = require('node:url');
const os = require('node:os');
const { spawn, execFile } = require('node:child_process');

const APP_SCHEME = 'app';
const DIST_DIR = path.join(__dirname, '..', 'dist');
const DEV_SERVER_URL = process.env.VITE_DEV_SERVER_URL;

// Serve the built site over a custom "app://" origin instead of file://.
// This keeps fetch() (used for the Excel template) and localStorage working.
protocol.registerSchemesAsPrivileged([
  {
    scheme: APP_SCHEME,
    privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true },
  },
]);

function registerAppProtocol() {
  protocol.handle(APP_SCHEME, (request) => {
    const url = new URL(request.url);
    let pathname = decodeURIComponent(url.pathname);
    if (!pathname || pathname === '/') pathname = '/index.html';
    const target = path.normalize(path.join(DIST_DIR, pathname));
    if (!target.startsWith(DIST_DIR)) {
      return new Response('Forbidden', { status: 403 });
    }
    if (!fs.existsSync(target)) {
      return new Response('Not Found', { status: 404 });
    }
    return net.fetch(pathToFileURL(target).toString());
  });
}

const WEB_PREFERENCES = {
  preload: path.join(__dirname, 'preload.cjs'),
  contextIsolation: true,
  nodeIntegration: false,
  sandbox: true,
};

const isAppUrl = (url) => (
  url.startsWith(`${APP_SCHEME}://`) || (DEV_SERVER_URL && url.startsWith(DEV_SERVER_URL))
);

let mainWindow = null;
// 기록부 창 장부: 기록부 종류 → 떠 있는 창들 (마지막에 쓰던 창이 맨 뒤).
// 창 이름은 'stackpilot-<기록부 종류>'(메뉴로 연 창) 또는 'stackpilot-<기록부 종류>~<번호>'(저장본을 불러온 창).
//  - 메뉴를 또 누르면: 그 기록부의 창이 떠 있으면 새로 열지 않고 마지막에 쓰던 창을 앞으로 가져온다 (내용은 건드리지 않는다)
//  - 저장본 불러오기: 언제나 새 창 (떠 있는 창에 적던 내용을 덮어쓰지 않는다)
const sheetWindows = new Map();
const sheetIdOfName = (name) => String(name || '').replace(/^stackpilot-/, '').split('~')[0];
const isLoadWindowName = (name) => String(name || '').includes('~');
const liveSheetWindow = (name) => {
  const id = sheetIdOfName(name);
  const list = (sheetWindows.get(id) || []).filter((win) => win && !win.isDestroyed());
  sheetWindows.set(id, list);
  return list.length > 0 ? list[list.length - 1] : null;
};
const rememberSheetWindow = (name, win) => {
  const id = sheetIdOfName(name);
  const touch = () => { sheetWindows.set(id, [...(sheetWindows.get(id) || []).filter((item) => item !== win && !item.isDestroyed()), win]); };
  touch();
  win.on('focus', touch);
  win.on('closed', () => { sheetWindows.set(id, (sheetWindows.get(id) || []).filter((item) => item !== win)); });
};
const showWindow = (win) => {
  if (!win || win.isDestroyed()) return;
  if (win.isMinimized()) win.restore();
  win.show();
  win.focus();
};
// 떠 있는 기록부 창을 앞으로 가져온다 (창의 내용은 건드리지 않는다). 불러오기 창 이름이면 언제나 새 창이므로 false
const focusSheetWindow = (name) => {
  if (isLoadWindowName(name)) return false;
  const win = liveSheetWindow(name);
  if (!win) return false;
  showWindow(win);
  return true;
};
function createWindow() {
  const win = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 900,
    minHeight: 600,
    title: 'StackPilot',
    icon: path.join(__dirname, '..', 'build', 'icon.png'),
    autoHideMenuBar: true,
    webPreferences: WEB_PREFERENCES,
  });
  attachWindowBehaviors(win);
  mainWindow = win;
  win.on('closed', () => { if (mainWindow === win) mainWindow = null; });

  if (DEV_SERVER_URL) {
    win.loadURL(DEV_SERVER_URL);
  } else {
    win.loadURL(`${APP_SCHEME}://bundle/index.html`);
  }
}

// 기록부 창이 열릴 때: 창 크기를 바꾸며 키우면 화면이 지직거리므로, 제 크기로 띄우고 투명에서 서서히 나타나게 한다.
// (누른 자리에서 펼쳐지는 움직임은 창 안에서 그린다: src/App.jsx spSplash)
const SHEET_WINDOW_SIZE = { width: 1280, height: 900, minWidth: 800, minHeight: 500 };
function sheetWindowStartBounds() {
  try {
    const area = screen.getDisplayNearestPoint(screen.getCursorScreenPoint()).workArea;
    const width = Math.min(SHEET_WINDOW_SIZE.width, area.width);
    const height = Math.min(SHEET_WINDOW_SIZE.height, area.height);
    return {
      x: Math.round(area.x + (area.width - width) / 2),
      y: Math.round(area.y + (area.height - height) / 2),
      width,
      height,
      minWidth: Math.min(SHEET_WINDOW_SIZE.minWidth, width),
      minHeight: Math.min(SHEET_WINDOW_SIZE.minHeight, height),
      opacity: 0,
    };
  } catch (error) {
    return { ...SHEET_WINDOW_SIZE };
  }
}
function growSheetWindow(win) {
  let started = false;
  const fadeIn = () => {
    if (started || win.isDestroyed()) return;
    started = true;
    const DURATION = 260;
    const startedAt = Date.now();
    const step = () => {
      if (win.isDestroyed()) return;
      const t = Math.min(1, (Date.now() - startedAt) / DURATION);
      try { win.setOpacity(1 - Math.pow(1 - t, 2)); } catch (error) { return; }
      if (t < 1) setTimeout(step, 15);
    };
    step();
  };
  // 첫 그림이 준비되면 나타난다. 신호가 안 와도 창이 투명한 채 남지 않게 한다
  win.webContents.once('dom-ready', fadeIn);
  setTimeout(fadeIn, 600);
}

// 모든 창(메인 창, 통합 시료채취기록부 별도 창)에 공통으로 적용되는 동작
function attachWindowBehaviors(win) {
  // 닫기 전에 저장하지 않은 입력이 있으면 저장 여부를 묻는다 (X 버튼, 창 닫기 버튼, 앱 종료 모두)
  let closeConfirmed = false;
  let closePrompting = false;
  win.on('close', (event) => {
    if (closeConfirmed || win.webContents.isDestroyed()) return;
    event.preventDefault();
    if (closePrompting) return;
    closePrompting = true;
    // 닫기로 정해지면: 창 안에서 닫히는 움직임을 보여 주고, 창을 서서히 투명하게 한 뒤 닫는다
    const finishClose = async () => {
      closeConfirmed = true;
      closePrompting = false;
      if (win.isDestroyed()) return;
      const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
      let played = null;
      try {
        played = await Promise.race([
          win.webContents.executeJavaScript('window.__stackpilotPlayClose ? window.__stackpilotPlayClose() : null', true),
          wait(800),
        ]);
      } catch (error) { /* 움직임 없이 닫는다 */ }
      // 설정에서 움직임을 껐으면('off') 흐려지는 효과 없이 바로 닫는다
      for (let i = 1; played !== 'off' && i <= 8 && !win.isDestroyed(); i += 1) {
        try { win.setOpacity(1 - i / 8); } catch (error) { break; }
        await wait(15);
      }
      if (!win.isDestroyed()) win.close();
    };
    win.webContents
      .executeJavaScript('Boolean(window.__stackpilotHasUnsaved && window.__stackpilotHasUnsaved())', true)
      .catch(() => false)
      .then(async (hasUnsaved) => {
        if (!hasUnsaved) { finishClose(); return; }
        const { response } = await dialog.showMessageBox(win, {
          type: 'question',
          title: 'StackPilot',
          message: '저장하지 않은 내용이 있습니다.',
          detail: '닫기 전에 저장할까요?',
          buttons: ['저장', '저장 안 함', '취소'],
          defaultId: 0,
          cancelId: 2,
          noLink: true,
        });
        if (response === 2) { closePrompting = false; return; }
        if (response === 0) {
          const saved = await win.webContents
            .executeJavaScript('window.__stackpilotSaveBeforeClose ? window.__stackpilotSaveBeforeClose() : false', true)
            .catch(() => false);
          if (!saved) { closePrompting = false; return; }
        }
        finishClose();
      });
  });

  // 앱 내부 주소(window.open)는 새 창으로, 외부 링크는 시스템 브라우저로.
  win.webContents.setWindowOpenHandler(({ url, frameName }) => {
    if (isAppUrl(url)) {
      // 같은 기록부 창이 이미 떠 있으면 새 창을 만들지 않는다
      if (frameName && focusSheetWindow(frameName)) return { action: 'deny' };
      return {
        action: 'allow',
        // 기록부 창 안에서 연 다른 기록부 창이, 연 창을 닫을 때 같이 (저장 확인도 없이) 닫히지 않게 한다
        outlivesOpener: true,
        overrideBrowserWindowOptions: {
          // 누른 자리에서 작게 떠서 제 크기로 커진다 (growSheetWindow). 자리를 못 구하면 처음부터 제 크기
          ...sheetWindowStartBounds(),
          title: 'StackPilot',
          icon: path.join(__dirname, '..', 'build', 'icon.png'),
          autoHideMenuBar: true,
          webPreferences: WEB_PREFERENCES,
        },
      };
    }
    if (/^https?:/i.test(url)) shell.openExternal(url);
    return { action: 'deny' };
  });
  win.webContents.on('did-create-window', (childWindow, details) => {
    attachWindowBehaviors(childWindow);
    growSheetWindow(childWindow);
    const name = details && details.frameName;
    if (name) rememberSheetWindow(name, childWindow);
  });

  // Wrap native dialogs so the window regains keyboard focus after they close.
  win.webContents.on('dom-ready', () => {
    win.webContents.executeJavaScript(`(() => {
      if (window.__stackpilotDialogsWrapped) return;
      window.__stackpilotDialogsWrapped = true;
      const refocus = () => {
        try { window.stackpilotDesktop && window.stackpilotDesktop.refocus(); } catch (e) {}
        try { const el = document.activeElement; if (el && el.blur) { el.blur(); setTimeout(() => el.focus(), 0); } } catch (e) {}
      };
      for (const name of ['alert', 'confirm']) {
        const original = window[name].bind(window);
        window[name] = (...args) => { const result = original(...args); refocus(); return result; };
      }
      const originalClick = HTMLAnchorElement.prototype.click;
      HTMLAnchorElement.prototype.click = function (...args) {
        try { if (this.download && window.stackpilotDesktop) window.stackpilotDesktop.noteDownloadName(this.download); } catch (e) {}
        return originalClick.apply(this, args);
      };
    })();`).catch(() => {});
  });
}

// 내려받을 파일의 이름과 묶음 폴더를 차례대로 기억해 둔다.
// 한 칸에만 기억하면, 체크한 리포트 여러 건을 연달아 추출할 때 앞 파일의 저장 창이 떠 있는 동안
// 뒤 파일들의 이름이 서로 덮어써져 저장 창에 이름이 비거나 엉뚱한 이름이 들어갔다
const pendingDownloads = [];
const DOWNLOAD_NOTE_MAX_AGE = 10 * 60 * 1000;
// 엑셀 저장 시 파일을 넣을 묶음 폴더 이름(날짜_사업장명_#배출구). 화면에서 내려받기 직전에 알려 준다
let nextDownloadFolder = '';
ipcMain.on('desktop:download-folder', (event, name) => {
  nextDownloadFolder = String(name || '').replace(/[\\/:*?"<>|]/g, '_').replace(/[. ]+$/, '').trim();
});
// 내려받기 링크를 누르는 순간 파일 이름을 알려 준다 (폴더 이름은 그 바로 앞에 온다)
ipcMain.on('desktop:download-name', (event, name) => {
  const now = Date.now();
  while (pendingDownloads.length > 0 && now - pendingDownloads[0].at > DOWNLOAD_NOTE_MAX_AGE) pendingDownloads.shift();
  pendingDownloads.push({ name: String(name || '').replace(/[\\/:*?"<>|]/g, '_'), folder: nextDownloadFolder, at: now });
  nextDownloadFolder = '';
});
// 이번 내려받기에 맞는 기억을 꺼낸다: 이름이 그대로 전해졌으면 같은 이름의 것, 아니면 가장 먼저 기억한 것
const takeDownloadNote = (reported) => {
  const valid = Boolean(reported) && reported !== 'download' && reported.includes('.');
  let index = valid ? pendingDownloads.findIndex((entry) => entry.name === reported) : 0;
  if (index < 0) index = 0;
  const [entry] = pendingDownloads.splice(index, 1);
  return { fileName: valid ? reported : ((entry && entry.name) || reported), folderName: (entry && entry.folder) || '' };
};
// 묶음 폴더를 만들 상위 위치: 설정 창에서 고른 폴더, 고르지 않았으면 문서\StackPilot\시료채취기록부 (없으면 만든다)
const exportBaseFile = () => path.join(app.getPath('userData'), 'export-base.json');
const defaultExportBase = () => {
  try {
    const dir = path.join(app.getPath('documents'), 'StackPilot', '시료채취기록부');
    fs.mkdirSync(dir, { recursive: true });
    return dir;
  } catch (error) {
    console.error('default export folder failed', error);
    return app.getPath('downloads');
  }
};
const readExportBase = () => {
  try {
    const dir = JSON.parse(fs.readFileSync(exportBaseFile(), 'utf8')).dir;
    if (dir && fs.existsSync(dir) && fs.statSync(dir).isDirectory()) return dir;
  } catch (error) { /* 처음 실행이거나 폴더가 없어졌으면 기본값 */ }
  return defaultExportBase();
};
const writeExportBase = (dir) => {
  try { fs.writeFileSync(exportBaseFile(), JSON.stringify({ dir })); } catch (error) { console.error('export base save failed', error); }
};

// 엑셀 저장 위치(묶음 폴더를 만들 상위 폴더): 설정 창에서 보고, 고르고, 기본값(다운로드)으로 되돌린다
ipcMain.handle('desktop:get-export-base', () => readExportBase());
ipcMain.handle('desktop:choose-export-base', async (event) => {
  const win = BrowserWindow.fromWebContents(event.sender);
  const result = await dialog.showOpenDialog(win || undefined, {
    title: '엑셀 저장 위치 선택',
    defaultPath: readExportBase(),
    properties: ['openDirectory', 'createDirectory'],
  });
  if (result.canceled || !result.filePaths || !result.filePaths[0]) return readExportBase();
  writeExportBase(result.filePaths[0]);
  return readExportBase();
});
ipcMain.handle('desktop:reset-export-base', () => {
  try { fs.unlinkSync(exportBaseFile()); } catch (error) { /* 이미 기본값 */ }
  return readExportBase();
});

// 여러 건을 한 번에 추출할 때: 저장할 폴더를 한 번만 묻고, 그 뒤의 파일들은 저장 창 없이 그 폴더(의 묶음 폴더) 안에 넣는다.
// count 건을 다 받으면 그 폴더를 열어 보여 주고 끝낸다. 중간에 실패해 건수가 모자라면 화면이 끝났다고 알린 뒤 잠시 후 끝낸다
let exportBatch = null;
const finishExportBatch = () => {
  const batch = exportBatch;
  exportBatch = null;
  if (!batch) return;
  clearTimeout(batch.timer);
  if (batch.saved > 0) shell.openPath(batch.dir).catch((error) => console.error('open folder failed', error));
};
ipcMain.handle('desktop:begin-export-batch', async (event, count) => {
  const win = BrowserWindow.fromWebContents(event.sender);
  const total = Math.max(1, Math.floor(Number(count) || 1));
  const result = await dialog.showOpenDialog(win || undefined, {
    title: `${total}건을 저장할 폴더 선택`,
    defaultPath: readExportBase(),
    buttonLabel: '이 폴더에 저장',
    properties: ['openDirectory', 'createDirectory'],
  });
  if (result.canceled || !result.filePaths || !result.filePaths[0]) return '';
  if (exportBatch) clearTimeout(exportBatch.timer);
  exportBatch = { dir: result.filePaths[0], total, started: 0, saved: 0, done: 0, timer: setTimeout(finishExportBatch, 15 * 60 * 1000) };
  return exportBatch.dir;
});
ipcMain.on('desktop:end-export-batch', () => {
  if (!exportBatch) return;
  clearTimeout(exportBatch.timer);
  // 마지막 파일의 내려받기가 아직 시작되지 않았을 수 있어 잠깐 기다린다
  exportBatch.timer = setTimeout(finishExportBatch, 8000);
});
// 같은 이름의 파일이 있으면 덮어쓰지 않고 이름 뒤에 (2), (3)… 을 붙인다
const uniqueFilePath = (dir, fileName) => {
  const ext = path.extname(fileName); const base = path.basename(fileName, ext);
  let candidate = path.join(dir, fileName);
  for (let i = 2; fs.existsSync(candidate); i += 1) candidate = path.join(dir, `${base} (${i})${ext}`);
  return candidate;
};

// 기상청 날씨누리 도시별관측 자료 가져오기 (인증키 없이 볼 수 있는 공식 페이지). 화면에서는 CORS로 막히므로 여기서 받는다
ipcMain.handle('desktop:fetch-weather', async (event, tm) => {
  const text = String(tm || '');
  if (!/^\d{4}\.\d{2}\.\d{2}\.\d{2}:00$/.test(text)) throw new Error('시각 형식이 올바르지 않습니다.');
  const { fetchCityObservations } = await import(pathToFileURL(path.join(__dirname, 'weather.mjs')).href);
  return fetchCityObservations(text, (url, options) => net.fetch(url, options));
});

// 기상청 장소 검색(동·주소·지명)과 그 동네의 현재 날씨
ipcMain.handle('desktop:search-places', async (event, query) => {
  const { searchPlaces } = await import(pathToFileURL(path.join(__dirname, 'weather.mjs')).href);
  return searchPlaces(String(query || '').slice(0, 60), (url, options) => net.fetch(url, options));
});
ipcMain.handle('desktop:fetch-local-weather', async (event, dongCode) => {
  const { fetchLocalWeather } = await import(pathToFileURL(path.join(__dirname, 'weather.mjs')).href);
  return fetchLocalWeather(String(dongCode || ''), (url, options) => net.fetch(url, options));
});

// 화면 안의 "창 닫기" 버튼: 창의 close 이벤트를 거치게 해서 저장 확인이 뜨도록 한다
// ── 업데이트 창의 "지금 업데이트": 새 exe를 직접 받아 지금 exe와 바꾸고 다시 켠다 (윈도우 휴대용 exe에서만) ──
const UPDATE_SOURCES = [
  'https://github.com/dightkdtjr-byte/dust-sampling-record/releases/download/',
  'https://api.github.com/repos/dightkdtjr-byte/dust-sampling-record/actions/artifacts/',
];
// 주소에서 파일로 받는다. 다른 서버로 넘겨질 때는(깃허브가 실제 파일 서버로 넘긴다) 토큰을 보내지 않는다
function downloadTo(url, dest, { headers = {}, onProgress } = {}, hops = 0) {
  return new Promise((resolve, reject) => {
    let redirected = false;
    const request = net.request({ url, redirect: 'manual' });
    Object.entries(headers).forEach(([name, value]) => request.setHeader(name, value));
    request.on('redirect', (statusCode, method, redirectUrl) => {
      redirected = true;
      request.abort();
      if (hops > 5) { reject(new Error('주소가 너무 여러 번 바뀝니다')); return; }
      const sameHost = new URL(redirectUrl).host === new URL(url).host;
      downloadTo(redirectUrl, dest, { headers: sameHost ? headers : {}, onProgress }, hops + 1).then(resolve, reject);
    });
    request.on('response', (response) => {
      if (response.statusCode !== 200) {
        reject(Object.assign(new Error(`HTTP ${response.statusCode}`), { status: response.statusCode }));
        return;
      }
      const total = Number(response.headers['content-length']) || 0;
      let got = 0;
      const file = fs.createWriteStream(dest);
      file.on('error', reject);
      response.on('data', (chunk) => { got += chunk.length; file.write(chunk); if (onProgress) onProgress(got, total); });
      response.on('end', () => file.end(() => resolve(got)));
      response.on('error', reject);
    });
    request.on('error', (error) => { if (!redirected) reject(error); });
    request.end();
  });
}
// 프로그램이 꺼진 뒤 exe를 바꾸고 다시 켜는 스크립트. 경로는 환경 변수로 넘긴다 (한글 경로가 깨지지 않게).
// 바꾸지 못하면 예전 exe를 그대로 다시 켠다. 예전 exe는 "….old"로 하나 남겨 둔다
const UPDATE_SWAP_SCRIPT = [
  '@echo off',
  'set /a n=0',
  ':waitpid',
  'set /a n+=1',
  'if %n% gtr 30 goto swap',
  'tasklist /fi "PID eq %SP_PID%" 2>nul | find " %SP_PID% " >nul',
  'if not errorlevel 1 ( ping -n 2 127.0.0.1 >nul & goto waitpid )',
  'set /a n=0',
  ':swap',
  'set /a n+=1',
  'if %n% gtr 40 goto launch',
  'ping -n 2 127.0.0.1 >nul',
  'move /y "%SP_EXE%" "%SP_OLD%" >nul 2>&1',
  'if errorlevel 1 goto swap',
  'move /y "%SP_NEW%" "%SP_EXE%" >nul 2>&1',
  'if errorlevel 1 move /y "%SP_OLD%" "%SP_EXE%" >nul 2>&1',
  ':launch',
  'start "" "%SP_EXE%"',
  '',
].join('\r\n');
const isWindowsExe = (file) => {
  try {
    const fd = fs.openSync(file, 'r');
    const head = Buffer.alloc(2);
    fs.readSync(fd, head, 0, 2, 0);
    fs.closeSync(fd);
    return head.toString('latin1') === 'MZ' && fs.statSync(file).size > 30 * 1024 * 1024;
  } catch (error) { return false; }
};
const selfUpdateTarget = () => (process.platform === 'win32' ? (process.env.PORTABLE_EXECUTABLE_FILE || '') : '');
let selfUpdateBusy = false;
ipcMain.handle('desktop:can-self-update', () => Boolean(selfUpdateTarget()));
ipcMain.handle('desktop:self-update', async (event, options) => {
  const exe = selfUpdateTarget();
  if (!exe) return { ok: false, reason: 'unsupported' };
  if (selfUpdateBusy) return { ok: false, reason: 'busy' };
  const url = String((options && options.url) || '');
  if (!UPDATE_SOURCES.some((prefix) => url.startsWith(prefix))) return { ok: false, reason: 'failed', message: '받는 주소가 올바르지 않습니다' };
  // 적고 있는 기록부가 날아가지 않게, 다른 창이 열려 있으면 하지 않는다
  const sender = BrowserWindow.fromWebContents(event.sender);
  if (BrowserWindow.getAllWindows().some((win) => !win.isDestroyed() && win !== sender)) return { ok: false, reason: 'windows-open' };
  selfUpdateBusy = true;
  const fresh = `${exe}.new`;
  let work = '';
  try {
    fs.accessSync(path.dirname(exe), fs.constants.W_OK);
    work = fs.mkdtempSync(path.join(os.tmpdir(), 'stackpilot-update-'));
    let lastSent = 0;
    const onProgress = (got, total) => {
      if (Date.now() - lastSent < 200 || event.sender.isDestroyed()) return;
      lastSent = Date.now();
      event.sender.send('desktop:self-update-progress', { got, total });
    };
    const token = String((options && options.token) || '').trim();
    if (options && options.zip) {
      // 개인용: 깃허브에 로그인해야 받을 수 있는 묶음(zip) → 토큰으로 받아 푼 뒤 안의 exe를 꺼낸다
      const zip = path.join(work, 'update.zip');
      const out = path.join(work, 'out');
      await downloadTo(url, zip, { headers: { Authorization: `Bearer ${token}`, Accept: 'application/vnd.github+json', 'User-Agent': 'StackPilot' }, onProgress });
      await new Promise((resolve, reject) => {
        execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', 'Expand-Archive -LiteralPath $env:SP_ZIP -DestinationPath $env:SP_OUT -Force'],
          { env: { ...process.env, SP_ZIP: zip, SP_OUT: out }, windowsHide: true }, (error) => (error ? reject(error) : resolve()));
      });
      const found = fs.readdirSync(out).find((name) => /\.exe$/i.test(name));
      if (!found) throw new Error('받은 묶음 안에 exe가 없습니다');
      fs.copyFileSync(path.join(out, found), fresh);
    } else {
      await downloadTo(url, fresh, { headers: { 'User-Agent': 'StackPilot' }, onProgress });
    }
    if (!isWindowsExe(fresh)) throw new Error('받은 파일이 올바른 프로그램 파일이 아닙니다');
    const script = path.join(work, 'swap.cmd');
    fs.writeFileSync(script, UPDATE_SWAP_SCRIPT, 'ascii');
    const child = spawn('cmd.exe', ['/c', script], {
      detached: true, stdio: 'ignore', windowsHide: true,
      env: { ...process.env, SP_PID: String(process.pid), SP_EXE: exe, SP_NEW: fresh, SP_OLD: `${exe}.old` },
    });
    child.unref();
    try { await session.defaultSession.flushStorageData(); } catch (error) { /* 무시 */ }
    setTimeout(() => app.exit(0), 300);
    return { ok: true };
  } catch (error) {
    try { fs.rmSync(fresh, { force: true }); } catch (cleanupError) { /* 무시 */ }
    const status = error && error.status;
    if (status === 401 || status === 403 || status === 404) return { ok: false, reason: 'auth', message: `HTTP ${status}` };
    return { ok: false, reason: 'failed', message: String((error && error.message) || error) };
  } finally {
    selfUpdateBusy = false;
  }
});

ipcMain.on('desktop:close-window', (event) => {
  const win = BrowserWindow.fromWebContents(event.sender);
  if (win && !win.isDestroyed()) win.close();
});

// 화면에서 기록부 창을 열기 전에 묻는다: 같은 기록부 창이 떠 있으면 앞으로 가져오고 true
ipcMain.on('desktop:focus-sheet-window', (event, name) => {
  try { event.returnValue = focusSheetWindow(String(name || '')); } catch (error) { console.error(error); event.returnValue = false; }
});

ipcMain.on('desktop:refocus', (event) => {
  const win = BrowserWindow.fromWebContents(event.sender);
  if (!win || win.isDestroyed()) return;
  win.blur();
  win.focus();
  event.sender.focus();
});

// 프로그램이 켜져 있을 때 또 실행하면 새로 켜지 않고, 이미 떠 있는 창을 앞으로 가져온다
const gotSingleInstanceLock = app.requestSingleInstanceLock();
if (!gotSingleInstanceLock) app.quit();
app.on('second-instance', () => {
  const windows = BrowserWindow.getAllWindows().filter((win) => !win.isDestroyed());
  if (windows.length === 0) { if (app.isReady()) createWindow(); return; }
  // 떠 있는 창을 모두 앞으로 가져오고(내용은 건드리지 않는다), 메뉴 창이 있으면 맨 앞에 둔다
  windows.filter((win) => win !== mainWindow).forEach(showWindow);
  if (mainWindow && !mainWindow.isDestroyed()) showWindow(mainWindow);
  // 메뉴 창을 닫아 기록부 창만 남아 있었으면 메뉴 창을 다시 띄운다 (기록부 창은 그대로)
  else if (app.isReady()) createWindow();
});

app.whenReady().then(() => {
  if (!gotSingleInstanceLock) return;
  Menu.setApplicationMenu(null);
  registerAppProtocol();

  // 엑셀 추출 등 다운로드: 파일 이름을 채운 "다른 이름으로 저장" 창을 띄움
  session.defaultSession.on('will-download', (event, item) => {
    try {
      const reported = item.getFilename();
      const { fileName, folderName } = takeDownloadNote(reported);
      // 여러 건 한 번에 추출: 처음에 고른 폴더 안에 저장 창 없이 넣는다
      if (exportBatch && exportBatch.started < exportBatch.total) {
        const batch = exportBatch;
        batch.started += 1;
        let dir = batch.dir;
        if (folderName) {
          try { const sub = path.join(dir, folderName); fs.mkdirSync(sub, { recursive: true }); dir = sub; } catch (error) { console.error('export folder create failed', error); }
        }
        item.setSavePath(uniqueFilePath(dir, fileName || 'download.xlsx'));
        item.once('done', (_event, state) => {
          if (state === 'completed') batch.saved += 1;
          batch.done += 1;
          if (exportBatch === batch && batch.done >= batch.total) finishExportBatch();
        });
        return;
      }
      // 묶음 폴더(날짜_사업장명_#배출구)를 미리 만들어 저장 창이 그 안에서 열리게 한다
      let targetDir = readExportBase();
      let createdDir = '';
      if (folderName) {
        const dir = path.join(targetDir, folderName);
        try {
          if (!fs.existsSync(dir)) { fs.mkdirSync(dir, { recursive: true }); createdDir = dir; }
          targetDir = dir;
        } catch (error) {
          console.error('export folder create failed', error);
        }
      }
      item.setSaveDialogOptions({
        title: '파일 저장',
        defaultPath: path.join(targetDir, fileName),
      });
      // 저장이 끝나면 저장된 파일이 있는 폴더를 열어 파일을 선택해 보여줌
      item.once('done', (_event, state) => {
        try {
          const savedPath = state === 'completed' ? item.getSavePath() : '';
          // 저장을 취소했거나 다른 곳에 저장했으면, 방금 만든 빈 폴더는 지운다
          if (createdDir && (!savedPath || path.dirname(savedPath) !== createdDir)) {
            try { if (fs.readdirSync(createdDir).length === 0) fs.rmdirSync(createdDir); } catch (error) { /* 비어 있지 않으면 둔다 */ }
          }
          if (!savedPath) return;
          shell.showItemInFolder(savedPath);
        } catch (error) {
          console.error('open folder failed', error);
        }
      });
    } catch (error) {
      console.error('download dialog setup failed', error);
    }
  });

  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
