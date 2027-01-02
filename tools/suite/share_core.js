// LABVAULT 서버(K:\협업 문서함\LABVAULT) 공통 코드 (tools/suite/공유폴더.md). LABVAULT 처음 화면·시험기록부(·성적서)가 같이 씀 → window.LVShare
// 폴더 연결(FileSystemDirectoryHandle)은 IndexedDB 'suite-share' / 'h' / 'dir' 에 기억 (통합 화면 틀 안 프로그램도 같은 출처라 같이 봄)
(function () {
  // 파일 고르는 창이 떠 있는 동안 뒤 화면이 새로 그려지면, 고른 파일은 이미 화면에서 빠진 칸으로 들어가 아무도 받지 못함 → 같은 칸을 잠깐 붙여 다시 알림
  const keepFiles = w => { const d = w.document; if (d.__lvFiles) return; d.__lvFiles = true;
    d.addEventListener('click', e => { const i = e.target; if (!i || i.tagName !== 'INPUT' || i.type !== 'file' || i.__lvKeep) return; i.__lvKeep = true;
      i.addEventListener('change', () => { if (i.isConnected || !i.files.length) return; const c = i.cloneNode(false); { const t = new w.DataTransfer(); for (const x of i.files) t.items.add(x); c.files = t.files; } c.hidden = true; c.style.display = 'none'; d.body.appendChild(c); c.dispatchEvent(new w.Event('change', { bubbles: true })); c.remove(); }); }, true); };
  keepFiles(window);
  if (window.LVShare) return;
  window.lvKeepFiles = keepFiles;
  const DBN = 'suite-share', WHO = 'suite-share-who', P = '_프로그램용';
  const db = () => new Promise((ok, no) => { const r = indexedDB.open(DBN, 1); r.onupgradeneeded = () => r.result.createObjectStore('h'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
  // ── 실행 파일(LABVAULT 실행.bat)로 열었을 때: 이 PC의 작은 도우미(localhost)가 K:\협업 문서함\LABVAULT 를 대신 읽고 씀 → 폴더를 고를 필요가 없음
  //    브라우저 폴더 연결(FileSystemDirectoryHandle)과 같은 모양의 물건을 만들어, 나머지 코드는 그대로 씀
  //    두 가지 길: ① 「LABVAULT 실행.bat」으로 열면 주소에 열쇠가 붙어 옴 ② LABVAULT.html 을 그냥 열었으면 「서버 연결」을 누를 때 이 PC의 도우미를 찾아 짝을 맺고(윈도 확인 창 한 번) 열쇠를 기억
  const NETK = 'lv-net-v1', NET_PORTS = [47810, 47811, 47812, 47813, 47814];
  let NET = (() => { try { const T = window.top || window, web = /^https?:$/.test(T.location.protocol); let k = web ? new URLSearchParams(T.location.search).get('k') : null; if (k) { sessionStorage.setItem('lv-net-key', k); try { T.history.replaceState(null, '', T.location.pathname + T.location.hash); } catch (e) {} } k = web ? sessionStorage.getItem('lv-net-key') : null; if (k) return { key: k, base: T.location.origin + '/__lv/' };
    const j = JSON.parse(localStorage.getItem(NETK) || 'null'); return j && j.key && /^http:\/\/localhost:\d+\/__lv\/$/.test(j.base || '') ? { key: j.key, base: j.base } : null; } catch (e) { return null; } })();
  async function auto() { if (window.__lvTestDir || (await netDir())) return false; try { return !!(await pairNet()); } catch (e) { return false; } }   // 켜질 때: 도우미가 있으면 누르지 않아도 연결 (처음 한 번만 윈도 확인 창)
  async function pairNet() {   // 단추를 누른 뒤에만. 도우미가 없으면 null
    const hit = async port => { const c = new AbortController(), t = setTimeout(() => c.abort(), 900); try { const r = await fetch(`http://localhost:${port}/__lv/hello`, { signal: c.signal, cache: 'no-store' }); const j = r.ok ? await r.json() : null; return j && j.app === 'LABVAULT' ? port : 0; } catch (e) { return 0; } finally { clearTimeout(t); } };
    const port = (await Promise.all(NET_PORTS.map(hit))).find(Boolean); if (!port) return null;
    const r = await fetch(`http://localhost:${port}/__lv/pair`, { method: 'POST', cache: 'no-store' }).catch(() => null); const j = r && r.ok ? await r.json().catch(() => null) : null; if (!j || !j.key) { const e = new Error('연결이 허용되지 않았습니다'); e.name = 'PairDenied'; throw e; }
    NET = { key: j.key, base: `http://localhost:${port}/__lv/` }; netOk = null; netRoot = null; try { localStorage.setItem(NETK, JSON.stringify(NET)); } catch (e) {}
    return netDir();
  }
  const nerr = (name, msg) => { const e = new Error(msg || name); e.name = name; return e; };
  async function ncall(op, path, opt) { const r = await fetch(NET.base + op + '?p=' + encodeURIComponent(path.join('/')) + ((opt && opt.q) || ''), { method: (opt && opt.method) || 'GET', body: opt && opt.body, headers: { 'X-LV-Key': NET.key }, cache: 'no-store' }); if (r.status === 404) throw nerr('NotFoundError'); if (!r.ok) throw nerr('NotAllowedError', '도우미 응답 ' + r.status); return r; }
  class NetFile { constructor(path) { this.kind = 'file'; this.path = path; this.name = path[path.length - 1]; }
    async getFile() { const r = await ncall('file', this.path); return new File([await r.blob()], this.name, { lastModified: Number(r.headers.get('X-LV-Mtime')) || Date.now() }); }
    async createWritable() { const parts = [], path = this.path; return { write: async d => { parts.push(d); }, close: async () => { await ncall('file', path, { method: 'PUT', q: '&n=1', body: await new Blob(parts).arrayBuffer() }); } }; }   // n=1: 폴더가 없으면(다른 PC가 그 사이 이름을 바꿈) 만들지 않고 NotFoundError
    async isSameEntry(o) { return !!o && o.kind === 'file' && o.path && o.path.join('/') === this.path.join('/'); }
    async queryPermission() { return 'granted'; } async requestPermission() { return 'granted'; } }
  class NetDir { constructor(path, name) { this.kind = 'directory'; this.path = path; this.name = name || path[path.length - 1] || HOME_NAME; }
    async _stat(name) { try { return (await (await ncall('stat', [...this.path, name])).json()).kind; } catch (e) { if (e.name === 'NotFoundError') return ''; throw e; } }
    async at(parts) { if (!parts.length) return this; const q = [...this.path, ...parts], k = (await (await ncall('stat', q)).json()).kind; if (k !== 'directory') throw nerr('TypeMismatchError'); return new NetDir(q); }   // 깊은 폴더도 한 번에
    async getDirectoryHandle(name, o) { const k = await this._stat(name); if (k === 'file') throw nerr('TypeMismatchError'); if (!k) { if (!(o && o.create)) throw nerr('NotFoundError'); await ncall('mkdir', [...this.path, name], { method: 'POST', q: this.path.length ? '&n=1' : '' }); } return new NetDir([...this.path, name]); }
    async getFileHandle(name, o) { const k = await this._stat(name); if (k === 'directory') throw nerr('TypeMismatchError'); if (!k) { if (!(o && o.create)) throw nerr('NotFoundError'); await ncall('file', [...this.path, name], { method: 'PUT', q: '&n=1', body: new Uint8Array(0) }); } return new NetFile([...this.path, name]); }
    async rename(name, to) { await ncall('mv', [...this.path, name], { method: 'POST', q: '&t=' + encodeURIComponent(to) }); }   // 이름만 바꿈 (복사하지 않음). 새 이름이 이미 있으면 던짐
    async removeEntry(name, o) { await ncall('rm', [...this.path, name], { method: 'DELETE', q: o && o.recursive ? '&r=1' : '' }); }
    async * entries() { const xs = await (await ncall('list', this.path)).json(); for (const x of xs) yield [x.name, x.kind === 'directory' ? new NetDir([...this.path, x.name]) : new NetFile([...this.path, x.name])]; }
    async * infos() { const xs = await (await ncall('list', this.path, { q: '&i=1' })).json(); for (const x of xs) { const p = [...this.path, x.name], h = x.kind === 'directory' ? new NetDir(p) : new NetFile(p); if (x.mod) { h.mod = x.mod; h.size = x.size; } yield [x.name, h]; } }   // 날짜·크기도 함께 (파일을 받아 오지 않고 목록을 그림)
    async * values() { for await (const [, h] of this.entries()) yield h; }
    async * keys() { for await (const [n] of this.entries()) yield n; }
    async isSameEntry(o) { return !!o && o.kind === 'directory' && o.path && o.path.join('/') === this.path.join('/'); }
    async queryPermission() { return 'granted'; } async requestPermission() { return 'granted'; } }
  let netRoot = null, netOk = null; const NETCAP = { tree: false };   // 도우미가 할 줄 아는 것 (예전 실행 파일의 도우미는 tree 를 모름 → 폴더마다 따로 물음)
  async function netDir() { if (!NET) return null; if (netOk === null) netOk = ncall('ping', []).then(async r => { if (!r.ok) return false; try { const j = await r.json(); NETCAP.tree = !!(j && j.tree); } catch (e) {} return true; }, () => false); if (!(await netOk)) return null; return netRoot || (netRoot = new NetDir([], HOME_NAME)); }
  async function getDir0() { const n = await netDir(); if (n) return n; try { const d = await db(); return await new Promise(ok => { const q = d.transaction('h').objectStore('h').get('dir'); q.onsuccess = () => ok(q.result || null); q.onerror = () => ok(null); }); } catch (e) { return null; } }
  async function putDir(h) { try { const d = await db(); await new Promise(ok => { const tx = d.transaction('h', 'readwrite'); tx.objectStore('h').put(h, 'dir'); tx.oncomplete = ok; tx.onerror = ok; }); } catch (e) {} }
  const supported = () => !!NET || location.protocol === 'file:' || !!(window.indexedDB && (window.showDirectoryPicker || window.__lvTestDir));
  async function perm(h, ask) {   // 'granted' | 'prompt' | 'denied'
    if (!h) return 'denied';
    if (typeof h.queryPermission !== 'function') return 'granted';   // 시험용 폴더(OPFS)
    try { let p = await h.queryPermission({ mode: 'readwrite' }); if (p !== 'granted' && ask) p = await h.requestPermission({ mode: 'readwrite' }); return p; } catch (e) { return 'denied'; }
  }
  // 저장 위치는 하나로 정해져 있음: K:\협업 문서함\LABVAULT (브라우저 규칙상 처음 한 번 그 폴더를 골라 허락해야 함). 다른 이름의 폴더는 받지 않음
  const HOME_NAME = 'LABVAULT', HOME_PATH = 'K:\\협업 문서함\\LABVAULT';
  const homeOk = h => !!h && (!!window.__lvTestDir || h instanceof NetDir || h.name === HOME_NAME);
  const SEEN = 'suite-share-seen';   // 이 PC가 서버 내용을 본 적 있음 (그 뒤로 텅 비어 보이면 로그인이 풀린 것)
  async function state0() {   // none · ok · prompt · bad · nosupport  (wrong: 예전에 다른 폴더를 골라 둠 → none)
    if (!supported()) return { st: 'nosupport', dir: null };
    const h = await getDir0(); if (!h) return { st: 'none', dir: null };
    if (!homeOk(h)) return { st: 'none', dir: null, wrong: h.name };
    const p = await perm(h, false); if (p !== 'granted') return { st: p === 'prompt' ? 'prompt' : 'bad', dir: h };
    // 정말 서버가 보이는지: Brity Drive에 로그인하지 않으면 폴더가 비어 보이거나 못 읽음 → 연결됨으로 치지 않고, 아무것도 쓰지 않음
    try { let n = 0, mark = false; for await (const [name] of h.entries()) { n++; if (name === '읽어보기.txt' || name === P || /^\d{4}$/.test(name)) { mark = true; break; } if (n > 200) break; }
      if (mark) { try { localStorage.setItem(SEEN, '1'); } catch (e) {} }
      else if (!n && !window.__lvTestDir) { let seen = false; try { seen = localStorage.getItem(SEEN) === '1'; } catch (e) {} if (seen) return { st: 'login', dir: null }; }
    } catch (e) { return { st: 'bad', dir: h }; }
    return { st: 'ok', dir: h };
  }
  function copyHome() {   // 폴더 고르는 창에 바로 붙여 넣도록 경로를 복사해 둠 (브라우저가 창에 경로를 미리 넣는 것은 막음)
    let ok = false; const D = document, was = D.activeElement, t = D.createElement('textarea'); t.value = HOME_PATH; t.style.cssText = 'position:fixed;left:-99px;top:0;width:1px;height:1px'; D.body.appendChild(t);
    try { t.select(); ok = D.execCommand('copy'); } catch (e) {} t.remove(); try { if (was && was.focus) was.focus({ preventScroll: true }); } catch (e) {}
    if (!ok) try { navigator.clipboard.writeText(HOME_PATH).catch(() => {}); } catch (e) {} }
  async function pick0() {   // 단추 누를 때만 (브라우저 규칙)
    try { localStorage.removeItem(SEEN); } catch (e) {}   // 사람이 직접 「연결」을 누르면 지금 보이는 폴더를 그대로 씀
    if (!NET) copyHome(); let n = await netDir(); if (!n && !window.__lvTestDir) n = await pairNet(); if (n) { await readme(n); return n; }
    let h = window.__lvTestDir ? await window.__lvTestDir() : await window.showDirectoryPicker({ id: 'labvault-share', mode: 'readwrite', startIn: (await getDir0()) || 'documents' });
    if (!homeOk(h)) {   // K: 드라이브나 「협업 문서함」을 골라도 그 안의 LABVAULT 를 찾아 씀
      for (const path of [[HOME_NAME], ['협업 문서함', HOME_NAME]]) { try { let d = h; for (const n of path) d = await d.getDirectoryHandle(n); h = d; break; } catch (e) {} }
    }
    if (!homeOk(h)) { const e = new Error(`「${h.name}」 폴더를 골랐습니다. ${HOME_PATH} 폴더를 고르세요`); e.name = 'WrongDir'; throw e; }
    await putDir(h); await readme(h); return h;
  }
  async function ready0(ask) {   // 쓸 수 있는 폴더 또는 null. ask: 허락 창을 띄워도 됨 (단추 누른 뒤)
    const h = await getDir0(); if (!homeOk(h)) return null;
    return (await perm(h, ask)) === 'granted' ? keep(h) : null;
  }

  // ── 서버의 실제 폴더 배치 ↔ 프로그램이 쓰는 경로 (v3.0) ──
  //   프로그램 경로(그대로):  사업장\「채취일 회차」\종류\배출구\…        사업장\허가증\…
  //   서버의 실제 폴더:       연도\「번호. 사업장 배출구」\{채취기록부·시험기록부·성적서}\…     허가증\연도\사업장\…
  //   배출구 하나 = 측정 폴더 하나. 번호는 기본정보의 성적서 번호 끝 숫자. 번호가 없으면 「채취 26. 12. 28. 사업장 배출구」, 채취일도 없으면 「분석 전 사업장 배출구」(예전에 만든 「채취 전 …」 폴더도 같은 것으로 봄). 폴더 이름은 사람이 바꿔도 됨(안의 _프로그램용\폴더.json 으로 알아봄)
  //   회차에 딸린 프로그램 자료(회차.json·성적서 값)는 _프로그램용\회차\「사업장 회차」\ 에 둠. 그 밖의 사업장 자료는 기타\사업장\
  const IDX = '측정목록.json', MF = '폴더.json', MKINDS = ['채취기록부', '시험기록부', '성적서'];
  const dayTag = d => { const m = String(d || '').match(/^\d{2}(\d{2})-(\d{2})-(\d{2})/); return m ? `채취 ${m[1]}. ${m[2]}. ${m[3]}.` : '분석 전'; }, DAYRE = /^(?:분석 전|채취 (?:전|\d{2}\. \d{2}\. \d{2}\.)) /, NODAY = /^(?:분석|채취) 전 /, NORE = /^\d+\. /;   // 번호가 없는 측정 폴더의 앞머리
  const PK = k => k === '로우데이터' ? ['시험기록부', '로우데이터'] : [k];
  const VR = new WeakMap();
  let R1 = null; const keep = async h => { if (!h || h instanceof NetDir || h === R1) return h; try { if (R1 && await R1.isSameEntry(h)) return R1; } catch (e) {} return R1 = h; };
  const V = h => { if (!h || h.__lv) return h; let v = VR.get(h); if (!v) VR.set(h, v = vroot(h)); return v; };
  const raw = h => (h && h.__raw) || h;
  // 이 PC의 기본 프로그램으로 열기 (도우미가 있을 때만 됨). parts = 실제 경로
  async function osOpen(h, parts) { if (!NET || !(raw(h) instanceof NetDir)) return false; try { await ncall('open', parts, { method: 'POST' }); return true; } catch (e) { return false; } }
  // 폴더 이름 목록은 잠깐(KEEP) 기억함: 공유 드라이브는 한 번 읽는 데도 오래 걸림. 프로그램이 폴더를 만들거나 지우면 모든 화면이 바로 새로 읽음(FSG 를 바꿈)
  const FSG = 'lv-fs-gen', KEEP = 10000; let fsMem = '0';
  const fsGen = () => { try { return localStorage.getItem(FSG) || '0'; } catch (e) { return fsMem; } };
  const fsTouch = () => { const g = Date.now().toString(36) + Math.random().toString(36).slice(2, 6); fsMem = g; try { localStorage.setItem(FSG, g); } catch (e) {} MADE.clear(); return g; };
  const MADE = new Set();   // 이미 있는 것을 아는 폴더 (저장할 때마다 목록을 버리지 않게)
  const made = parts => { const k = parts.join('/'); if (MADE.has(k)) return; fsTouch(); if (MADE.size > 2000) MADE.clear(); MADE.add(k); };
  // 폴더 손잡이를 기억함 (브라우저의 폴더 연결): 깊은 폴더를 찾을 때마다 맨 위부터 한 칸씩 다시 묻지 않음. 위 폴더들의 손잡이만 기억하고 마지막 칸은 늘 드라이브에 물음 → 있나 없나는 전과 똑같이 앎
  //   손잡이는 길(이름)로 찾는 것이라 폴더를 지웠다 다시 만들어도 맞음. 「없음」이 아닌 답(드라이브가 끊김 등)이 오면 기억을 버리고 전처럼 맨 위부터 다시 걸음
  const HC = new WeakMap();
  async function deep(R, parts, one) {   // one(d, 이름) → 그 아래 폴더 손잡이
    const n = parts.length, full = async m => { let d = R; for (let k = 0; k < n; k++) { d = await one(d, parts[k]); if (m && k < n - 1) m.set(parts.slice(0, k + 1).join('/'), d); } return d; };
    if (n < 2 || !R || typeof R !== 'object') return full(null);
    let m = HC.get(R); if (!m) HC.set(R, m = new Map()); if (m.size > 6000) m.clear();
    let i = n - 1, d = null; for (; i > 0; i--) if ((d = m.get(parts.slice(0, i).join('/')))) break;
    if (!d) return full(m);
    try { for (let k = i; k < n; k++) { d = await one(d, parts[k]); if (k < n - 1) m.set(parts.slice(0, k + 1).join('/'), d); } return d; }
    catch (e) { if (e && e.name === 'NotFoundError') throw e; const pre = parts.slice(0, i).join('/'); for (const k of [...m.keys()]) if (k === pre || k.startsWith(pre + '/')) m.delete(k); return full(m); }
  }
  const pool = async (xs, n, fn) => { const out = new Array(xs.length); let i = 0; await Promise.all(Array.from({ length: Math.min(n, xs.length) }, async () => { while (i < xs.length) { const k = i++; out[k] = await fn(xs[k], k); } })); return out; };
  function vroot(R) {
    const X = { items: null, at: 0, g: '', p: null }, NM = new Map();
    const nf = () => nerr('NotFoundError'), C = o => !!(o && o.create);
    const rsub = async (parts, create) => { if (R instanceof NetDir && !create) return R.at(parts); if (create && parts.length) { try { return await rsub(parts, false); } catch (e) { if (!e || e.name !== 'NotFoundError') throw e; } } if (!create) return deep(R, parts, (d, q) => d.getDirectoryHandle(q)); let d = R; for (const q of parts) d = await d.getDirectoryHandle(q, { create: true }); made(parts); return d; };
    const rjson = async (parts, name) => { try { if (R instanceof NetDir) return JSON.parse(await (await new NetFile([...R.path, ...parts, name]).getFile()).text());   // 실행 파일: 폴더와 파일이 있는지 따로 묻지 않고 한 번에
      return JSON.parse(await (await (await (await rsub(parts, false)).getFileHandle(name)).getFile()).text()); } catch (e) { return null; } };
    const wjson = async (parts, name, v) => { const w = await (await (await rsub(parts, true)).getFileHandle(name, { create: true })).createWritable(); await w.write(JSON.stringify(v, null, 1)); await w.close(); };
    const there = async parts => { try { await rsub(parts, false); return true; } catch (e) { if (e && /^(NotFoundError|TypeMismatchError)$/.test(e.name)) return false; throw e; } };   // 있나 · 없나. 드라이브가 대답하지 않으면 던짐 (모르는 것을 없다고 하지 않음)
    const has = async parts => { try { await rsub(parts, false); return true; } catch (e) { return false; } };
    const names = async (parts, fresh) => { const k = parts.join('/'), g = fsGen(), o = NM.get(k); if (!fresh && o && o.g === g && Date.now() - o.t < KEEP) return (await o.p).slice();
      const me = { g, t: Date.now(), p: (async () => { const xs = []; try { for await (const [n, x] of (await rsub(parts, false)).entries()) if (x.kind === 'directory') xs.push(n); } catch (e) { if (!e || e.name !== 'NotFoundError') NM.delete(k); } return xs; })() }; NM.set(k, me); return (await me.p).slice(); };
    const inDir = async (parts, n) => (await names(parts)).includes(n);
    const saveIdx = async () => { const s = JSON.stringify(X.items || []); if (s !== X.sig) { X.sig = s; fsTouch(); } X.g = fsGen(); try { await wjson([P], IDX, { v: 1, items: X.items || [] }); } catch (e) {} };
    async function scan() {   // 연도 폴더를 훑어 목록을 다시 만듦
      const items = []; NM.clear();
      for (const y of (await names([], true)).filter(n => /^\d{4}$/.test(n))) { const ds = await names([y], true), ms = await pool(ds, 6, dir => rjson([y, dir, P], MF)); for (let i = 0; i < ds.length; i++) { const dir = ds[i], m = ms[i]; if (m && m.site) items.push(Object.assign({ y, dir, site: m.site, round: m.round, stack: m.stack, no: +m.no || +((dir.match(/^(\d+)\. /) || [])[1] || 0) }, m.rid ? { rid: m.rid } : {})); } }
      X.items = items; X.at = X.full = Date.now(); await saveIdx(); return items;
    }
    async function items(fresh) {   // fresh: 기억해 둔 목록을 쓰지 않고 파일(측정목록.json)을 다시 읽음 (켜 두는 동안 다른 PC가 바꾼 것을 보는 확인)
      const g = fsGen(); if (!fresh && X.items && X.g === g && Date.now() - X.at < KEEP) return X.items;
      if (X.p && X.pg === g) return X.p; X.pg = g;
      const p = X.p = (async () => { const j = await rjson([P], IDX); if (j && Array.isArray(j.items)) { X.items = j.items; X.sig = JSON.stringify(j.items); X.at = Date.now(); X.g = g; return X.items; } return scan(); })();
      try { return await p; } finally { if (X.p === p) X.p = null; }
    }
    // 같은 측정인지: 「㈜」와 「(주)」, 전각·반각, 띄어쓰기 차이는 같은 이름으로 봄 (이름 표기만 달라 폴더가 둘 생기던 것을 막음)
    const nk = s => String(s ?? '').normalize('NFKC').replace(/\s+/g, '').toLowerCase();
    const same = (site, round, stack) => { const a = nk(site), c = nk(stack); return i => i.round === round && nk(i.site) === a && nk(i.stack) === c; };
    const wkey = (site, round, stack) => nk(site) + '|' + round + '|' + nk(stack);
    // 만들기는 한 번에 하나씩 (자동 저장·폴더 읽기·다른 창이 같은 측정 폴더를 동시에 만들어 둘이 되지 않게)
    let mkq = Promise.resolve();
    const one = fn => { if (typeof navigator !== 'undefined' && navigator.locks && navigator.locks.request) return navigator.locks.request('labvault-mk', fn); const r = mkq.then(fn, fn); mkq = r.catch(() => {}); return r; };
    const HOLD = new Set();   // 이미 있던 측정에 저장하는 중: 그 사이 다른 PC가 폴더를 옮기거나 지웠으면 옛 이름으로 새로 만들지 않음
    async function find(site, round, stack, create) { const it = await find0(site, round, stack, false, create); if (!it && create && HOLD.has(wkey(site, round, stack))) throw Object.assign(nf(), { moved: true }); return it || !create ? it : one(() => find0(site, round, stack, true)); }
    const WANT = new Map(), DAY = new Map(), TAG = new Map();
    async function find0(site, round, stack, create, sure) {   // 측정 폴더 {y, dir, …} 또는 null
      let it = (await items()).find(same(site, round, stack));
      const used = () => { if (create || sure) { const k = wkey(site, round, stack); WANT.delete(k); DAY.delete(k); } };   // 이미 있는 폴더: 만들 때 쓰려던 번호·채취일은 버림 (지운 뒤 다시 만든 측정이 옛 번호를 받지 않게)
      if (it && await (create || sure ? has([it.y, it.dir]) : inDir([it.y], it.dir))) { used(); return it; }   // 쓸 때는 폴더가 정말 있는지 꼭 봄
      if (!it && !create) { if (Date.now() - (X.full || 0) < 15000) return null; return (await scan()).find(same(site, round, stack)) || null; }   // 다른 PC가 방금 만든 측정: 목록에 없으면 가끔 폴더를 다시 훑음
      it = (await scan()).find(same(site, round, stack));     // 이름이 바뀌었거나 다른 PC가 방금 만든 경우
      if (it || !create) { if (it) used(); return it || null; }
      const y = round.slice(0, 4), wk = wkey(site, round, stack), want = WANT.get(wk), tag = TAG.get(wk), no = want || 0, head = no ? `${String(no).padStart(2, '0')}.` : dayTag(DAY.has(wk) ? DAY.get(wk) : round); WANT.delete(wk); DAY.delete(wk);   // 기본정보에 넣은 성적서 번호(끝 숫자)가 있으면 그 번호, 없으면 채취일
      const mkdir = async () => { let dir = safe(`${head} ${site} ${stack}`); for (let k = 2; await has([y, dir]); k++) dir = safe(`${head} ${site} ${stack} (${k})`);
        for (const k of MKINDS) await rsub([y, dir, k], true);
        const made = new Date().toISOString(); await wjson([y, dir, P], MF, Object.assign({ site, round, stack, no, made }, tag ? { rid: tag } : {})); return { dir, made }; };
      if (tag && !(X.items || []).some(i => nk(i.site) === nk(site) && i.round === round)) { try { const b = base(site, round), j = await rjson([...b, P], '회차.json'); let none = !j || (!!j.id && j.id !== tag);   // 탐색기에서 지운 측정의 회차 자료(허가증 사본·성적서 초안)가 같은 사업장·채취일의 새 측정에 딸려 오지 않게: 다른 측정이 남긴 것이고 그 측정 폴더가 정말 하나도 없을 때만 지움
          if (none && await has(b)) { let d = null; try { d = await rsub([y], false); } catch (e) { if (!e || e.name !== 'NotFoundError') none = false; } if (d && none) for await (const [n, x] of d.entries()) { if (x.kind !== 'directory') continue; const m = await rjson([y, n, P], MF); if (m && nk(m.site) === nk(site) && m.round === round) { none = false; break; } }
            if (none) await (await rsub(b.slice(0, -1), false)).removeEntry(b[b.length - 1], { recursive: true }); } } catch (e) {} }
      const cur = await mkdir();
      // 다른 PC가 같은 순간에 만들었는지 다시 확인: 같은 측정이면 먼저 만든 폴더를 씀
      const later = async o => { const m = (await rjson([o.y, o.dir, P], MF)) || {}, a = String(m.made || ''); return a === cur.made ? String(o.dir) > cur.dir : a > cur.made; };
      const drop = async () => { try { await (await rsub([y], false)).removeEntry(cur.dir, { recursive: true }); } catch (e) {} };
      const all = await scan();
      for (const o of all.filter(i => i.dir !== cur.dir && same(site, round, stack)(i))) { if (!(await later(o))) { await drop(); await scan(); return (X.items || []).find(i => i.y === o.y && i.dir === o.dir) || o; } }
      return (X.items || []).find(i => i.y === y && i.dir === cur.dir) || { y, dir: cur.dir, site, round, stack, no };
    }
    const base = (site, round) => [P, '회차', safe(site + ' ' + round)];
    async function permit(site, create) {   // 허가증\연도\사업장
      const ys = (await names([])).filter(n => /^\d{4}$/.test(n)).sort().reverse();   // 연도\허가증\사업장 (가장 최근 연도 것)
      for (const y of ys) if (await (create ? has([y, '허가증', site]) : inDir([y, '허가증'], site))) return [y, '허가증', site];
      return create ? [String(new Date().getFullYear()), '허가증', site] : null;
    }
    const mk = (name, o) => { if (o.removeEntry) { const rm = o.removeEntry; o.removeEntry = async function (n, q) { try { return await rm.call(this, n, q); } finally { fsTouch(); } }; } return mk0(name, o); };
    const mk0 = (name, o) => Object.assign({ kind: 'directory', name, __lv: true, __raw: null,
      async queryPermission(a) { return R.queryPermission ? R.queryPermission(a) : 'granted'; }, async requestPermission(a) { return R.requestPermission ? R.requestPermission(a) : 'granted'; },
      async isSameEntry(o2) { return o2 === this; }, async * values() { for await (const [, h] of this.entries()) yield h; }, async * keys() { for await (const [n] of this.entries()) yield n; } }, o);
    const kindDir = (site, round, kind) => mk(kind, {
      async getDirectoryHandle(n, o) {
        if (/^_/.test(n)) return (await rsub([...base(site, round), kind], C(o))).getDirectoryHandle(n, o);
        const it = await find(site, round, n, C(o)); if (!it) throw nf(); const pk = PK(kind);
        try { return await rsub([it.y, it.dir, ...pk], false); } catch (e) { if (!C(o) || !e || e.name !== 'NotFoundError') throw e; }
        let d = await rsub([it.y, it.dir], false); for (const q of pk) d = await d.getDirectoryHandle(q, { create: true }); made([it.y, it.dir, ...pk]); return d; },   // 측정 폴더가 그 사이 옮겨졌으면 옛 이름으로 다시 만들지 않음
      async getFileHandle(n, o) { return (await rsub([...base(site, round), kind], C(o))).getFileHandle(n, o); },
      async removeEntry(n, o) {
        const it = /^_/.test(n) ? null : await find(site, round, n, false);
        if (!it) return (await rsub([...base(site, round), kind], false)).removeEntry(n, o);
        const pk = PK(kind); await (await rsub([it.y, it.dir, ...pk.slice(0, -1)], false)).removeEntry(pk[pk.length - 1], o);
        let left = false; for (const k of MKINDS) { try { for await (const e of (await rsub([it.y, it.dir, k], false)).entries()) { left = true; break; } } catch (e) {} }
        if (!left) { await (await rsub([it.y], false)).removeEntry(it.dir, { recursive: true }); X.items = (X.items || []).filter(i => i !== it); await saveIdx(); } },
      async * entries() {
        for (const i of (await items()).filter(i => nk(i.site) === nk(site) && i.round === round)) { let d = null; try { d = await rsub([i.y, i.dir, ...PK(kind)], false); } catch (e) {} if (d) yield [i.stack, d]; }
        let d = null; try { d = await rsub([...base(site, round), kind], false); } catch (e) {} if (d) yield * d.entries(); } });
    const roundDir = (site, round) => mk(round, {
      async getDirectoryHandle(n, o) { if (RKINDS.includes(n)) return kindDir(site, round, n); return (await rsub(base(site, round), C(o))).getDirectoryHandle(n, o); },
      async getFileHandle(n, o) { return (await rsub(base(site, round), C(o))).getFileHandle(n, o); },
      async removeEntry(n, o) {
        if (RKINDS.includes(n)) { const k = kindDir(site, round, n); for (const i of (await items()).filter(i => nk(i.site) === nk(site) && i.round === round)) { try { await k.removeEntry(i.stack, { recursive: true }); } catch (e) {} } }
        try { await (await rsub(base(site, round), false)).removeEntry(n, o); } catch (e) { if (!RKINDS.includes(n)) throw e; } },
      async * entries() { for (const k of RKINDS) yield [k, kindDir(site, round, k)];
        let d = null; try { d = await rsub(base(site, round), false); } catch (e) {} if (d) for await (const e of d.entries()) if (!RKINDS.includes(e[0])) yield e; } });
    const rounds = async site => { const pre = safe(site) + ' '; return [...new Set([...(await items()).filter(i => nk(i.site) === nk(site)).map(i => i.round), ...(await names([P, '회차'])).filter(n => n.startsWith(pre) && /^\d{4}-\d{2}-\d{2}/.test(n.slice(pre.length))).map(n => n.slice(pre.length))])].sort(); };
    const siteDir = site => mk(site, {
      async getDirectoryHandle(n, o) {
        if (n === '허가증') { const q = await permit(site, C(o)); if (!q) throw nf(); return rsub(q, C(o)); }
        if (/^\d{4}-\d{2}-\d{2}/.test(n)) { if (!C(o) && !(await rounds(site)).includes(n)) throw nf(); return roundDir(site, n); }
        return (await rsub(['기타', site], C(o))).getDirectoryHandle(n, o); },
      async getFileHandle(n, o) { return (await rsub(['기타', site], C(o))).getFileHandle(n, o); },
      async removeEntry(n, o) {
        if (n === '허가증') { const q = await permit(site, false); if (q) await (await rsub(q.slice(0, -1), false)).removeEntry(site, o); return; }
        if (/^\d{4}-\d{2}-\d{2}/.test(n)) { const r = roundDir(site, n); for (const k of RKINDS) { try { await r.removeEntry(k, { recursive: true }); } catch (e) {} } try { await (await rsub([P, '회차'], false)).removeEntry(safe(site + ' ' + n), { recursive: true }); } catch (e) {} return; }
        return (await rsub(['기타', site], false)).removeEntry(n, o); },
      async * entries() { for (const r of await rounds(site)) yield [r, roundDir(site, r)];
        const q = await permit(site, false); if (q) yield ['허가증', await rsub(q, false)];
        let d = null; try { d = await rsub(['기타', site], false); } catch (e) {} if (d) yield * d.entries(); } });
    const sites = async () => { const st = new Set((await items()).map(i => i.site));
      for (const n of await names([P, '회차'])) { const m = n.match(/^(.*) \d{4}-\d{2}-\d{2}/); if (m) st.add(m[1]); }
      for (const y of (await names([])).filter(n => /^\d{4}$/.test(n))) for (const n of await names([y, '허가증'])) st.add(n);
      for (const n of await names(['기타'])) st.add(n); return [...st].sort((a, b) => a.localeCompare(b, 'ko')); };
    const root = mk(R.name, {
      async getDirectoryHandle(n, o) { if (/^[_.]/.test(n)) return R.getDirectoryHandle(n, o); if (!C(o) && !(await sites()).includes(n)) throw nf(); return siteDir(n); },
      async getFileHandle(n, o) { return R.getFileHandle(n, o); },
      async removeEntry(n, o) {
        if (/^[_.]/.test(n) || !(await sites()).includes(n)) return R.removeEntry(n, o);
        const sd = siteDir(n); for (const r of await rounds(n)) await sd.removeEntry(r, { recursive: true }); try { await sd.removeEntry('허가증', { recursive: true }); } catch (e) {} try { await (await rsub(['기타'], false)).removeEntry(n, { recursive: true }); } catch (e) {} },
      async * entries() { for await (const [n, x] of R.entries()) if (x.kind === 'file' || /^[_.]/.test(n)) yield [n, x]; for (const st of await sites()) yield [st, siteDir(st)]; } });
    root.__raw = R;
    root.phys = async parts => {   // 프로그램 경로 → 서버의 실제 경로 (없으면 null)
      const q = (parts || []).map(safe); if (!q.length) return [];
      if (/^[_.]/.test(q[0])) return q;
      if (q[1] === '허가증') { const a = await permit(q[0], false); return a ? [...a, ...q.slice(2)] : null; }
      if (q.length >= 2 && /^\d{4}-\d{2}-\d{2}/.test(q[1])) {
        if (q.length >= 4 && RKINDS.includes(q[2]) && !/^_/.test(q[3])) { const it = await find(q[0], q[1], q[3], false); return it ? [it.y, it.dir, ...PK(q[2]), ...q.slice(4)] : null; }
        return [...base(q[0], q[1]), ...q.slice(2)]; }
      return q.length >= 2 ? ['기타', ...q] : null; };
    root.measures = async fresh => (await items(fresh)).slice();   // [{y, dir, site, round, stack, no}]
    root.rescan = scan;
    // 측정 폴더 번호 바꿈 (기본정보의 성적서 번호): 새 이름 폴더로 옮김 = 복사 → 원래 것 지움
    const cpTree = async (src, dst, no) => { for await (const [name, x] of src.entries()) { if (x.kind === 'directory') await cpTree(x, await dst.getDirectoryHandle(name, { create: true }), no === 1 && name === P ? 2 : 0); else { if (no === 2 && (name === MF || name === MV)) continue; const w = await (await dst.getFileHandle(name, { create: true })).createWritable(); await w.write(await x.getFile()); await w.close(); } } };
    // 옛 폴더를 비움: 새 폴더에 같은 크기로 있는 파일만 지움. 옮기는 사이에 사람이 넣거나 고친 파일은 먼저 새 폴더로 복사
    const sweep = async (src, dst, top) => { for (let k = 0; k < 5; k++) { const es = []; for await (const e of src.entries()) es.push(e); if (!es.length) return;
      for (const [name, x] of es) { if (x.kind === 'directory') { await sweep(x, await dst.getDirectoryHandle(name, { create: true }), top && name === P ? 'P' : false); await src.removeEntry(name); continue; }
        if (!(top === 'P' && (name === MF || name === MV))) { const a = await x.getFile(); let b = null; try { b = await (await dst.getFileHandle(name)).getFile(); } catch (e) {}
          if (!b || b.size !== a.size || a.lastModified > b.lastModified) { const w = await (await dst.getFileHandle(name, { create: true })).createWritable(); await w.write(a); await w.close(); } }
        await src.removeEntry(name); } } };
    const MV = '옮기는중.json', rmf = async (parts, name) => { try { await (await rsub(parts, false)).removeEntry(name); } catch (e) { if (!e || e.name !== 'NotFoundError') throw e; } };
    root.setNo = (site, round, stack, n) => one(async () => { n = Math.floor(+n); if (!(n > 0 && n < 100000)) return null;
      const it = (await scan()).find(same(site, round, stack)); if (!it) return null; const n2 = String(n).padStart(2, '0'), cur = (String(it.dir).match(/^(\d+)\. /) || [])[1];
      if (+it.no === n && (cur === undefined || +cur === n)) return it;
      const m0 = (await rjson([it.y, it.dir, P], MF)) || {}, m1 = Object.assign({}, m0, { site, round, stack, no: n, made: m0.made || new Date().toISOString() });
      return moveDir(it, `${n2}.`, m0, m1); });
    // 폴더 앞머리(번호·채취일)만 바꿈. 사람이 바꾼 뒷이름은 남김
    const moveDir = async (it, head, m0, m1) => { const { site, round, stack } = it, old = [it.y, it.dir], id = wkey(site, round, stack);
      const part = async d => { const v = await rjson([it.y, d, P], MV); if (!v || v.id !== id || await rjson([it.y, d, P], MF)) return false; if (v.dev && v.dev !== dev() && Date.now() - (v.at || 0) < 30 * 60e3) throw nerr('Busy'); return true; };   // 앞서 옮기다 끊긴 이 측정의 폴더면 이어서 씀 (다른 PC가 지금 옮기고 있으면 손대지 않음)
      const bn = `${site} ${stack}`, rest = [NORE, DAYRE].some(r => r.test(it.dir)) ? String(it.dir).replace(NORE, '').replace(DAYRE, '') : bn; let dir = safe(`${head} ${rest.startsWith(bn) && /^ \(\d+\)$/.test(rest.slice(bn.length)) ? bn : rest}`); const d0 = dir; const at = d => there([it.y, d]).catch(() => { throw nerr('Busy'); }); for (let k = 2; dir !== it.dir && await at(dir) && !(await part(dir)); k++) dir = `${d0} (${k})`;
      if (dir === it.dir) { await wjson([...old, P], MF, m1); await scan(); return (X.items || []).find(same(site, round, stack)) || null; }
      // 먼저 이름만 바꿔 봄: 복사하지 않으므로 빠르고, 두 PC가 같이 해도 폴더가 없어지지 않음. 안 되면(엑셀로 열어 둠 · 브라우저로 고른 폴더) 아래의 복사로
      if (R instanceof NetDir && !(await at(dir))) { let ok = false; try { await (await rsub([it.y], false)).rename(it.dir, dir); ok = true; } catch (e) { let there = true; try { await rsub(old, false); } catch (x) { there = false; } if (!there) { await scan(); throw nerr('Busy'); } }
        if (ok) { for (let k = 0; ; k++) { try { await wjson([it.y, dir, P], MF, m1); break; } catch (e) { if (k === 2) { await scan(); throw nerr('Busy'); } await new Promise(r => setTimeout(r, 300)); } } await scan(); return (X.items || []).find(i => i.y === it.y && i.dir === dir) || null; } }
      // 파일을 모두 복사 → 새 폴더에 표식(폴더.json) → 옛 표식을 지움 → 옛 폴더를 지움. 어디서 끊겨도 표식이 있는 폴더는 온전함
      if (await at(dir) && !(await part(dir))) throw nerr('Busy');   // 그 사이에 다른 측정이 그 이름을 씀: 덮어쓰지 않음
      const to = [it.y, dir], tok = Math.random().toString(36).slice(2) + Date.now().toString(36), ours = async () => { const v = await rjson([...to, P], MV); return !!v && v.tok === tok; }; let full = false;
      try { await wjson([...to, P], MV, { id, dev: dev(), tok, at: Date.now() }); await cpTree(await rsub(old, false), await rsub(to, true), 1); if (!(await ours())) throw nerr('Busy'); full = true; await wjson([...to, P], MF, m1); await rmf([...old, P], MF); await sweep(await rsub(old, false), await rsub(to, true), true); await (await rsub([it.y], false)).removeEntry(it.dir); }
      catch (e) {   // 엑셀로 열어 둔 파일이 있어 옛 폴더를 못 지움: 이미 지워진 파일은 되돌려 놓고 새 폴더를 거둠 (폴더가 둘이 되지 않게)
        try { if (!(await ours()) || !full && !(await rjson([...old, P], MF))) throw e;   // 다른 PC가 옮기고 있거나 옛 폴더가 온전한지 모르면 아무것도 지우지 않음
          if (full) { await cpNew(await rsub(to, false), await rsub(old, true)); await wjson([...old, P], MF, m0); await rmf([...old, P], MV).catch(() => {}); } await rmf([...to, P], MF); await (await rsub([it.y], false)).removeEntry(dir, { recursive: true }); } catch (e2) {}
        await scan(); throw nerr('Busy'); }
      await rmf([...to, P], MV).catch(() => {}); await scan(); return (X.items || []).find(same(site, round, stack)) || null; };
    // 번호가 없는 측정 폴더: 앞머리를 채취일로 맞춤 (clear = 기본정보에서 번호를 지움: 번호 폴더도 채취일로). 다른 PC가 연 측정은 그대로 둠
    root.nameDay = (site, round, stack, day, clear) => one(async () => { const it = (await items()).find(same(site, round, stack)); if (!it) return null; const head = dayTag(day);
      if (NORE.test(it.dir) ? !clear : !DAYRE.test(it.dir) || String(it.dir).startsWith(head + ' ') && !(clear && +it.no)) return it;
      if (!(await has([it.y, it.dir])) || lockedBy(await rjson([it.y, it.dir, '시험기록부', P], '편집중.json'))) return null;
      const m0 = (await rjson([it.y, it.dir, P], MF)) || {}; return moveDir(it, head, m0, Object.assign({}, m0, { site: it.site, round, stack: it.stack, no: 0, made: m0.made || new Date().toISOString() })); });
    // 예전 판이 만든 「채취 전 …」 폴더를 「분석 전 …」으로 (한 번에 열 개까지). 복사하지 않고 이름만 바꿈: 두 PC가 같이 해도 한쪽만 되고 파일은 그대로. 다른 PC가 연 측정과 엑셀로 열어 둔 폴더는 다음에. skip = 지금 하고 있는 측정의 표식
    root.oldName = async (skip, later) => { if (!(R instanceof NetDir)) return null; let left = 0, from = '', to = '';   // 이름만 바꾸는 길이 없으면(폴더를 직접 고른 브라우저) 하지 않음: 측정을 저장할 때 바뀜
      return one(async () => { const xs = (await items()).filter(i => /^채취 전 /.test(i.dir) && !(skip && i.rid === skip) && !later.has(i.y + '/' + i.dir)); if (!xs.length) return null; left = Math.max(0, xs.length - 10);
        for (const i of xs.slice(0, 10)) { const n = safe(dayTag('') + ' ' + i.dir.replace(/^채취 전 /, '')); try { const v = await rjson([i.y, i.dir, P], MF); if (!v || !v.site || lockedBy(await rjson([i.y, i.dir, '시험기록부', P], '편집중.json')) || await has([i.y, n])) { later.add(i.y + '/' + i.dir); continue; } await (await rsub([i.y], false)).rename(i.dir, n); from = i.dir; to = n; } catch (e) { later.add(i.y + '/' + i.dir); } }
        if (to) await scan(); return { from, to, left }; }); };
    root.wantDay = (site, round, stack, day) => { const k = wkey(site, round, stack); WANT.delete(k); DAY.set(k, day || ''); };   // 번호 없이 만듦: 전에 바라던 번호는 버림
    root.sameNo = async it => it && +it.no ? (await items()).filter(i => i.y === it.y && i.dir !== it.dir && +i.no === +it.no).map(i => i.dir) : [];   // 번호가 같은 다른 측정 폴더
    // 성적서 번호를 나중에 정하거나 바꿈: 열지 않은 측정의 기본정보·성적서(발급 전)·폴더 번호를 함께. 다른 PC가 열어 둔 측정·발급완료한 성적서는 그대로 둠
    root.putNo = async (site, round, stack, no, o) => { o = o || {}; no = String(no || '').trim().slice(0, 60); const it = await find(site, round, stack, false); if (!it || !no) return null;
      const mp = [it.y, it.dir, '시험기록부', P];
      for (let k = 0; ; k++) { const lk = await rjson(mp, '편집중.json'); if (!savingBy(lk)) break; if (k === 20) return { lock: lk }; await new Promise(r => setTimeout(r, 700)); }   // 다른 PC가 쓰는 중이면 끝나기를 기다림
      const j = await rjson(mp, '측정.json'); if (!j || !j.info || (o.id && j.id !== o.id)) return null;
      const ck = v => nk(String(v || '').replace(/^#+/, '')), rp = [...base(site, round), '성적서', P], reps = [];
      const later = t => new Date(Math.max(Date.now(), (Date.parse(t || '') || 0) + 1)).toISOString(), prev = j.saved || '', has0 = String(j.info.repno || '').trim();
      if (o.at && has0 && has0 !== no && String(j.info.repnoAt || '') > o.at) return { stale: true, no: has0, at: j.info.repnoAt };   // 공유 폴더에 더 나중에 고친 번호가 있음
      if (o.reps) { try { for await (const [n, x] of (await rsub(rp, false)).entries()) { if (x.kind === 'directory' || !/^성적서_.*\.json$/.test(n)) continue; const q = await rjson(rp, n); let r = q && q.report; { const L = r && (o.mine || []).find(x => x.id === r.id); if (L && String(L.updatedAt || '') > String(r.updatedAt || '')) r = q.report = L; }   // 이 PC에서 고치고 아직 올리지 않은 성적서가 더 새것이면 그것으로
        if (r && ck(r.stackCode) === ck(stack) && (!j.round || r.labRound === j.round)) reps.push([n, q]); } } catch (e) {}
        if (reps.some(([, q]) => q.report.issued)) return { issued: true }; }
      const at = o.at || later([j.info.repnoAt, ...reps.map(([, q]) => q.report.lvAt)].filter(Boolean).sort().pop());
      if (has0 !== no) { j.info = Object.assign({}, j.info, { repno: no, repnoAt: at }); j.saved = later(prev); await wjson(mp, '측정.json', j); }   // 이미 그 번호면 다시 쓰지 않음 (다른 PC에 「나중에 저장한 값」으로 보이지 않게)
      for (const [n, q] of reps) { const r = q.report; if (r.splitBase && r.splitPart) { r.splitBase = no; r.issueNo = no + '-' + r.splitPart; } else r.issueNo = no; r.lvIssue = no; r.lvAt = at; delete r.sugNo; r.updatedAt = later(r.updatedAt); q.saved = r.updatedAt; await wjson(rp, n, q); }
      const n = +((no.match(/(\d+)$/) || [])[1] || 0); let now = it, busy = false; if (n) { try { now = (await root.setNo(site, round, stack, n)) || it; } catch (e) { busy = true; } }
      return { it: now, prev, saved: j.saved, busy, reports: reps.map(([, q]) => q), same: await root.sameNo(now) }; };
    root.putKind = async (site, round, stack, kind, o) => { const it = await find(site, round, stack, false); if (!it) return null; const mp = [it.y, it.dir, '시험기록부', P];   // 검사 구분만 바꿈 (성적서와 상관없어 발급완료한 측정도 됨)
      for (let k = 0; ; k++) { const lk = await rjson(mp, '편집중.json'); if (!savingBy(lk)) break; if (k === 20) return { lock: lk }; await new Promise(r => setTimeout(r, 700)); }
      const j = await rjson(mp, '측정.json'); if (!j || !j.info || (o && o.rid && j.round && j.round !== o.rid) || (o && o.id && j.id !== o.id)) return null; if ((j.info.kind || '') === kind) return { it }; const prev = j.saved || '';
      j.info = Object.assign({}, j.info); if (kind) j.info.kind = kind; else delete j.info.kind; j.saved = new Date(Math.max(Date.now(), (Date.parse(j.saved || '') || 0) + 1)).toISOString(); await wjson(mp, '측정.json', j); return { it, prev, saved: j.saved }; };
    root.dropRound = (site, round) => one(async () => {   // 측정 하나(사업장·회차)를 서버에서 지움: 배출구별 측정 폴더 + 프로그램 자료. 지운 폴더 수
      let n = 0; for (const it of (await scan()).filter(i => nk(i.site) === nk(site) && i.round === round)) { try { await (await rsub([it.y], false)).removeEntry(it.dir, { recursive: true }); n++; } catch (e) {} }
      try { const b = base(site, round); await (await rsub(b.slice(0, -1), false)).removeEntry(b[b.length - 1], { recursive: true }); } catch (e) {}
      await scan(); return n; });
    // 측정 삭제: 그 측정이 만든 폴더만 지움. 폴더.json 의 측정 표식(rid)이 같거나, 시험기록부\_프로그램용\측정.json 의 id 가 이 측정 것일 때만 (같은 날 다른 측정·다른 PC의 측정은 그대로)
    root.dropMine = (rid, ids, at) => one(async () => { ids = Array.isArray(ids) ? ids.filter(Boolean) : []; if (!rid && !ids.length) return 0;
      let all = at ? await items(true) : null; if (!all || !all.some(i => i.y === at.y && i.dir === at.dir)) all = await scan();   // 고른 폴더 하나면 적어 둔 목록으로 (모두 다시 읽지 않음)
      else { all = all.slice(); for (const y of (await names([], true)).filter(n => /^\d{4}$/.test(n))) { const ds = (await names([y], true)).filter(d => !all.some(i => i.y === y && i.dir === d)), ms = await pool(ds, 8, d => rjson([y, d, P], MF));   // 목록에 아직 없는 측정(다른 PC가 방금 만든 것)은 그 폴더만 읽어 더함: 같은 회차의 다른 배출구가 있는데 함께 쓰는 폴더를 지우지 않게
        ds.forEach((dir, i) => { const m = ms[i]; if (m && m.site) all.push(Object.assign({ y, dir, site: m.site, round: m.round, stack: m.stack, no: +m.no || +((dir.match(/^(\d+)\. /) || [])[1] || 0) }, m.rid ? { rid: m.rid } : {})); }); } }
      const r0 = rid || (at && (all.find(i => i.y === at.y && i.dir === at.dir) || {}).rid) || '';
      const gone = [], marks = [], twin = [];
      const near = at ? all.filter(i => (i.y === at.y && i.dir === at.dir) || !i.rid || i.rid === r0) : all, read = await pool(near, 8, async it => [(await rjson([it.y, it.dir, P], MF)) || {}, await rjson([it.y, it.dir, '시험기록부', P], '측정.json')]);   // 고른 폴더를 지울 때는 그 측정의 폴더만 읽음 (측정이 수백 개여도 빠르게)
      for (let k = 0; k < near.length; k++) { const it = near[k], [m, j] = read[k];
        const mine = j && j.id ? ids.includes(j.id) || (!!rid && j.round === rid && m.rid === rid) : !!rid && m.rid === rid; if (!mine) continue; if (at && (it.y !== at.y || it.dir !== at.dir)) { twin.push(j && j.id); continue; }   // at: 고른 폴더 하나만 (같은 측정의 옛 폴더·복사본은 둠)
        try { await (await rsub([it.y], false)).removeEntry(it.dir, { recursive: true }); gone.push(it); if (j && j.id) marks.push([j.id, it, j.round || m.rid || rid || '']); } catch (e) {} }
      if (gone.length) { if (rid) marks.push([rid, null, rid]);   // 삭제 표식: 그 측정을 열어 둔 다른 PC가 폴더를 되살리지 않게 (시험기록부가 봄)
        for (const [id, it, rd] of marks) { if (twin.includes(id)) continue; try { await wjson([P, '삭제'], safe(id) + '.json', Object.assign({ at: new Date().toISOString(), who: who() }, it ? { no: it.no, stack: it.stack } : {}, rd ? { rid: rd } : {})); } catch (e) {} } }
      for (const g of gone) { if (all.some(i => !gone.includes(i) && nk(i.site) === nk(g.site) && i.round === g.round)) { const c = v => nk(String(v || '').replace(/^#+/, '')), rp = [...base(g.site, g.round), '성적서', P]; if (!all.some(i => !gone.includes(i) && nk(i.site) === nk(g.site) && i.round === g.round && c(i.stack) === c(g.stack))) try { const d = await rsub(rp, false), xs = []; for await (const [n, x] of d.entries()) if (x.kind !== 'directory' && /^성적서_.*\.json$/.test(n)) { const q = await rjson(rp, n), r = q && q.report; if (r && c(r.stackCode) === c(g.stack)) xs.push(n); } for (const n of xs) await d.removeEntry(n); } catch (e) {} continue; }   // 그 회차에 다른 측정이 남아 있으면 회차 자료는 둠
        try { const b = base(g.site, g.round); await (await rsub(b.slice(0, -1), false)).removeEntry(b[b.length - 1], { recursive: true }); } catch (e) {} }
      if (at && gone.length) { X.items = all.filter(i => !gone.includes(i)); X.at = Date.now(); NM.clear(); await saveIdx(); } else await scan();
      return gone.length; });
    // 전체 삭제에서 씀: 못 읽은 것을 「없음」으로 보지 않음 (드라이브가 끊기면 던짐)
    const look = async parts => { const o = []; for await (const [n, x] of (await rsub(parts, false)).entries()) o.push([n, x]); return o; };
    root.alive = async () => { if (!(await look([])).some(([n]) => n === P)) throw nerr('NotAllowedError', '공유 폴더가 보이지 않음'); return true; };
    const absent = async (y, dir) => { await root.alive(); if (!(await look([])).some(([n]) => n === y)) return true; return !(await look([y])).some(([n]) => n === dir); };
    // 전체 삭제: 물어볼 때 센 측정(list)만 지움. 그 뒤에 다른 PC가 만든 측정은 둠 (폴더 이름이 같아도 측정 표식이 다르면 다른 측정) → { gone, bad, off } · off = 도중에 드라이브가 끊김
    //   측정 폴더의 「_프로그램용」(폴더.json)은 맨 나중에: 엑셀이 열려 있어 일부가 남아도 다시 누르면 찾아서 지움
    root.dropAll = (list, step = () => {}) => one(async () => { await root.alive(); const k = i => i.y + '/' + i.dir, now = await scan(), all = [], gone = [], bad = []; let off = false; await root.alive();
      for (const L of list) { const hit = now.filter(i => L.rid && i.rid ? L.rid === i.rid && nk(L.stack) === nk(i.stack) : k(L) === k(i)); if (hit.length) { for (const i of hit) if (!all.includes(i)) all.push(i); continue; }
        if (!now.some(i => k(i) === k(L)) && !(await absent(L.y, L.dir))) bad.push(L); }   // 폴더는 있는데 표식을 못 읽음
      for (const it of all) { if (off) { bad.push(it); continue; } step(gone.length + bad.length, all.length + 1, it.dir); const at = [it.y, it.dir], j = await rjson([...at, '시험기록부', P], '측정.json').catch(() => null), rd = it.rid || (j && j.round) || ''; let cut = 0, err = false;
        try { for (const [n] of (await look(at)).sort((a, b) => (a[0] === P) - (b[0] === P))) { if (n === P && err) break; try { await (await rsub(at, false)).removeEntry(n, { recursive: true }); cut++; } catch (e) { err = true; } }
          if (!err) await (await rsub([it.y], false)).removeEntry(it.dir, { recursive: true }); } catch (e) { err = true; }
        try { if (err) { if (await absent(it.y, it.dir)) err = false; } else if (!(await absent(it.y, it.dir))) err = true; } catch (e) { err = off = true; }
        if ((cut || !err) && j && j.id) try { await wjson([P, '삭제'], safe(j.id) + '.json', Object.assign({ at: new Date().toISOString(), who: who(), no: it.no, stack: it.stack }, rd ? { rid: rd } : {})); } catch (e) {}   // 삭제 표식: 다른 PC가 되살리지 않게
        (err ? bad : gone).push(it); }
      if (!off) try { await root.alive(); const left = await scan(); await root.alive(); for (const rd of new Set(gone.map(i => i.rid).filter(Boolean))) if (!left.some(i => i.rid === rd)) try { await wjson([P, '삭제'], safe(rd) + '.json', { at: new Date().toISOString(), who: who(), rid: rd }); } catch (e) {} } catch (e) { off = true; }
      return { gone, bad, off }; });
    // 허가증 폴더가 있는 사업장 → [{ y, n, files }] · files = 물어볼 때 있던 파일과 날짜·크기
    const pmFiles = async (parts, pre = '') => { const o = {}; for (const [n, x] of await look(parts)) { if (/^[_.~]/.test(n)) continue; if (x.kind === 'directory') Object.assign(o, await pmFiles([...parts, n], pre + n + '/')); else { const f = await x.getFile(); o[pre + n] = f.lastModified + ':' + f.size; } } return o; };
    root.permitSites = async () => { await root.alive(); const o = []; for (const [y] of (await look([])).filter(([n]) => /^\d{4}$/.test(n))) { if (!(await look([y])).some(([n]) => n === '허가증')) continue; for (const [n, x] of await look([y, '허가증'])) if (x.kind === 'directory' && !/^[_.]/.test(n)) o.push({ y, n, files: await pmFiles([y, '허가증', n]) }); } return o; };
    root.permitDrop = async q => { const d = (await look([q.y, '허가증']).catch(async () => { await root.alive(); return []; })).some(([n]) => n === q.n); if (!d) return true; const f = await pmFiles([q.y, '허가증', q.n]); if (Object.keys(f).some(n => f[n] !== q.files[n])) return false;   // 물어본 뒤에 새로 넣은 허가증이 있으면 둠
      await (await rsub([q.y, '허가증'], false)).removeEntry(q.n, { recursive: true }); return true; };
    // 측정을 지운 뒤 남은 빈 자리: 그 회차에 측정이 없으면 회차 자료, 사업장에 측정이 없으면 비어 있는 기타·허가증 폴더 (파일이 하나라도 있으면 둠)
    root.wipe = (site, round) => one(async () => { const all = await scan(), none = async d => { for await (const [, x] of d.entries()) if (x.kind === 'file' || !(await none(x))) return false; return true; };
      const rm = async (parts, bare) => { try { if (bare && !(await none(await rsub(parts, false)))) return; await (await rsub(parts.slice(0, -1), false)).removeEntry(parts[parts.length - 1], { recursive: true }); } catch (e) {} };
      if (round && !all.some(i => nk(i.site) === nk(site) && i.round === round)) await rm(base(site, round));
      if (!all.some(i => nk(i.site) === nk(site))) { await rm(['기타', safe(site)], true); const q = await permit(site, false).catch(() => null); if (q) await rm(q, true); } });
    // 다른 PC가 채취일을 바꿔 옮긴 사이 이 PC가 옛 이름으로 되살린 껍데기 폴더: 이 측정 것이고 사람 파일·측정값이 하나도 없고 옮긴 폴더가 따로 있을 때만 지움
    root.dropShell = (site, round, stack, rid) => one(async () => { const all = await scan(), me = i => i.rid === rid && nk(i.stack) === nk(stack), t = all.find(i => me(i) && nk(i.site) === nk(site) && i.round === round); if (!rid || !t || !all.some(i => i !== t && me(i))) return false;
      const own = async (d, p) => { for await (const [n, x] of d.entries()) { if (x.kind === 'file' ? !(p && (n === MF || n === '편집중.json' || /^기록_.*\.json$/.test(n))) : !(await own(x, n === P))) return false; } return true; };
      if (!(await own(await rsub([t.y, t.dir], false), false))) return false; await (await rsub([t.y], false)).removeEntry(t.dir, { recursive: true }); await scan(); return true; });
    // 측정 폴더에 「이 측정이 만든 폴더」 표식을 남김 (이미 다른 측정 것이면 그대로 둠)
    root.own = (site, round, stack, rid) => { if (!rid) return null; TAG.set(wkey(site, round, stack), rid);
      return one(async () => { const it = (await items()).find(same(site, round, stack)); if (!it || it.rid) return it || null; const m = await rjson([it.y, it.dir, P], MF); if (!m || m.rid) return it;
        const j = await rjson([it.y, it.dir, '시험기록부', P], '측정.json'); if (j && j.round && j.round !== rid) return it;   // 다른 측정이 쓰던 폴더
        await wjson([it.y, it.dir, P], MF, Object.assign({}, m, { rid })); it.rid = rid; await saveIdx(); return it; }); };
    // 채취일이 바뀜: 측정 폴더는 그대로 두고(번호·이름 유지) 폴더.json 의 회차만 바꿈. 새 회차 자리에 미리 만든 빈 폴더가 있으면 지움. 예전 회차에 측정이 더 없으면 회차 자료도 옮김
    const bare = async d => { for await (const [n, x] of d.entries()) { if (x.kind === 'file') { if (n !== MF) return false; } else if (!(await bare(x))) return false; } return true; };
    const cpNew = async (src, dst) => { for await (const [name, x] of src.entries()) { if (x.kind === 'directory') await cpNew(x, await dst.getDirectoryHandle(name, { create: true })); else { let had = true; try { await dst.getFileHandle(name); } catch (e) { had = false; } if (had) continue; const w = await (await dst.getFileHandle(name, { create: true })).createWritable(); await w.write(await x.getFile()); await w.close(); } } };
    root.moveRound = (site, from, to, stack) => one(async () => { if (from === to) return null;
      const xs = await scan(), it = xs.find(same(site, from, stack)), t = xs.find(same(site, to, stack));
      if (!it || it.y !== String(to).slice(0, 4)) return null;   // 해가 바뀌면 옮기지 않음 (새 연도 폴더에 새로 만듦)
      if (t) { let ok = false; try { ok = await bare(await rsub([t.y, t.dir], false)); } catch (e) {} if (!ok) return null; await (await rsub([t.y], false)).removeEntry(t.dir, { recursive: true }); }
      const m = (await rjson([it.y, it.dir, P], MF)) || {}; await wjson([it.y, it.dir, P], MF, Object.assign({}, m, { site: it.site, round: to, stack: it.stack, no: it.no }));
      if (!xs.some(i => i !== it && i !== t && nk(i.site) === nk(site) && i.round === from)) { try { const a = base(site, from), b = base(site, to); await cpNew(await rsub(a, false), await rsub(b, true)); await (await rsub(a.slice(0, -1), false)).removeEntry(a[a.length - 1], { recursive: true }); } catch (e) {} }
      await scan(); return (X.items || []).find(i => i.y === it.y && i.dir === it.dir) || it; });
    // 삭제 표식(_프로그램용\\삭제): 다른 PC가 삭제한 측정의 기록을 그 측정을 가진 PC도 버리게 함. 사업장 이름은 적지 않음 (허가증 표식은 이름을 숫자로 바꾼 것)
    const pmTag = site => { const t = nk(site); let x = 2166136261; for (let i = 0; i < t.length; i++) { x ^= t.charCodeAt(i); x = Math.imul(x, 16777619); } return '허가증_' + (x >>> 0).toString(16) + '_' + t.length; };
    root.marks = async () => { const o = []; try { for await (const [n, x] of (await rsub([P, '삭제'], false)).entries()) if (x.kind === 'file' && /\.json$/.test(n)) o.push(n.slice(0, -5)); } catch (e) {} return o.sort(); };
    root.markOf = id => rjson([P, '삭제'], safe(id) + '.json');
    root.permitMark = async (site, on) => { if (on) { try { await wjson([P, '삭제'], pmTag(site) + '.json', { at: new Date().toISOString(), who: who() }); } catch (e) {} return true; } return rjson([P, '삭제'], pmTag(site) + '.json'); };
    root.permitHas = async site => !!(await permit(safe(site), false).catch(() => true));
    root.hold = (site, round, stack, on) => { const k = wkey(site, round, stack); if (on) HOLD.add(k); else HOLD.delete(k); };
    root.wantNo = (site, round, stack, n) => { n = Math.floor(+n); if (n > 0 && n < 100000) WANT.set(wkey(site, round, stack), n); };
    return root;
  }
  const getDir = async () => V(await getDir0());
  // 예전 폴더 모양(사업장\회차\종류\배출구 · 허가증\연도\사업장)을 새 모양으로 한 번 옮김.
  // 새 자리로 복사 → 원래 것은 _프로그램용\예전 폴더 에 보관 복사 → 둘 다 끝난 뒤에만 원래 폴더를 지움 (중간에 실패하면 그대로 둠)
  const MIG = new WeakMap();
  async function migrate(R) {
    const v = V(R), out = { sites: 0, files: 0 };
    const dirs = async d => { const o = []; for await (const [n, x] of d.entries()) if (x.kind === 'directory') o.push([n, x]); return o; };
    const copy = async (src, dst) => { let n = 0; for await (const [name, x] of src.entries()) { if (x.kind === 'directory') n += await copy(x, await dst.getDirectoryHandle(name, { create: true })); else { const f = await x.getFile(), w = await (await dst.getFileHandle(name, { create: true })).createWritable(); await w.write(f); await w.close(); n++; } } return n; };
    const count = async d => { let n = 0; for await (const [, x] of d.entries()) n += x.kind === 'directory' ? await count(x) : 1; return n; };
    const sub = async (d, parts) => { for (const q of parts) d = await d.getDirectoryHandle(q, { create: true }); return d; };
    for (const [site, sd] of await dirs(R)) {
      if (/^\d{4}$/.test(site) || /^[_.]/.test(site) || site === '기타') continue;
      try {
        if (site === '허가증') {   // 허가증\연도\사업장 → 연도\허가증\사업장
          let all = true;
          for (const [y, yd] of await dirs(sd)) { if (!/^\d{4}$/.test(y)) { all = false; continue; } for (const [nm, pd] of await dirs(yd)) { const dst = await sub(R, [y, '허가증', nm]); out.files += await copy(pd, dst); if (await count(dst) >= await count(pd)) await yd.removeEntry(nm, { recursive: true }); else all = false; } if (!(await dirs(yd)).length && !(await count(yd))) await sd.removeEntry(y, { recursive: true }); else all = false; }
          if (all && !(await count(sd))) await R.removeEntry('허가증', { recursive: true });
          continue;
        }
        const ch = (await dirs(sd)).map(x => x[0]);
        if (!ch.some(n => /^\d{4}-\d{2}-\d{2} 회차$/.test(n) || KINDS.includes(n))) continue;   // 예전 사업장 폴더가 아니면 그대로
        const want = await count(sd);
        const got = await copy(sd, await v.getDirectoryHandle(site, { create: true }));   // 새 자리 (경로 바꿈은 화면용 손잡이가 함)
        const keep = await sub(R, [P, '예전 폴더', site]); const kept = await copy(sd, keep);
        if (got >= want && kept >= want && await count(keep) >= want) { await R.removeEntry(site, { recursive: true }); out.sites++; out.files += got; }
      } catch (e) {}
    }
    if (out.sites && v.rescan) await v.rescan();
    return out;
  }
  const migrated = R => { if (!R) return Promise.resolve(null); let p = MIG.get(R); if (!p) MIG.set(R, p = migrate(R).catch(() => null)); return p; };
  // 기본 폴더: 연결하면 프로그램이 만들어 둠 (올해\허가증 · 기타 · _공통) — 사람이 만들 필요 없음
  const BASED = new WeakSet();
  const baseDirs = async R => { if (BASED.has(R)) return; BASED.add(R); const y = String(new Date().getFullYear());
    try { for (const q of [[y, '허가증'], ['기타'], ['_공통']]) { let d = R; for (const n of q) d = await d.getDirectoryHandle(n, { create: true }); } } catch (e) { BASED.delete(R); } };
  const state = async () => { const st = await state0(); if (st.st === 'ok' && st.dir) { await migrated(st.dir); await baseDirs(st.dir); } return { ...st, dir: V(st.dir) }; };
  const pick = async () => V(await pick0());
  const ready = async ask => V(await ready0(ask));
  const phys = async (h, parts) => (h && h.phys ? h.phys(parts) : (parts || []).map(safe));
  const who = () => { try { return (localStorage.getItem(WHO) || '').trim(); } catch (e) { return ''; } };
  const setWho = n => { try { localStorage.setItem(WHO, String(n || '').trim()); } catch (e) {} };
  // 윈도 파일 이름: 못 쓰는 글자 → _, 끝의 점·띄어쓰기 지움, 너무 길면 자름
  const safe = s => { let t = String(s ?? '').replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '');
    if (t.length > 80) { const e = (t.match(/\.[A-Za-z0-9]{1,5}$/) || [''])[0]; t = t.slice(0, 80 - e.length).replace(/[. ]+$/, '') + e; }   // 길면 자르되 확장자는 남김
    return t || '_'; };
  // 있는 폴더를 찾을 때는 적힌 이름 그대로 먼저 찾음: 탐색기에서 만든 이름(빈칸 둘 · 80자가 넘음 · 끝이 점)도 열리게
  const gone = e => !!e && /^(NotFoundError|TypeMismatchError|TypeError)$/.test(e.name);
  async function sub(h, parts, create = true) { if (create && parts.length && !(h && h.__lv) && parts.every(p => safe(p) === p)) { try { return await sub(h, parts, false); } catch (e) { if (!e || e.name !== 'NotFoundError') throw e; } }
    if (h && h.__lv && !create) { const d = await quick(h, parts); if (d) return d; } if (h instanceof NetDir && !create) { const q = parts.map(safe); if (q.join('/') !== parts.join('/')) { try { return await h.at(parts); } catch (e) { if (!gone(e)) throw e; } } return h.at(q); }
    if (!create && h && !h.__lv && !(h instanceof NetDir)) return deep(h, parts, async (d, p) => { const q = safe(p); if (q !== p) { try { return await d.getDirectoryHandle(p); } catch (e) { if (!gone(e)) throw e; } } return d.getDirectoryHandle(q, { create: false }); });
    let d = h; for (const p of parts) { const q = safe(p); if (q !== p && (!create || !(h && h.__lv) && !/[\\/:*?"<>|\u0000-\u001f]/.test(p) && p !== '.' && p !== '..')) { try { d = await d.getDirectoryHandle(p); continue; } catch (e) { if (!gone(e)) throw e; } } d = await d.getDirectoryHandle(q, { create }); } if (create && !(h && h.__lv) && parts.length) made(parts.map(safe)); return d; }
  const RP = p => p.length >= 4 && /^\d{4}-\d{2}-\d{2}/.test(p[1]) && RKINDS.includes(p[2]) && !/^_/.test(p[3]) && !/^[_.]/.test(p[0]) || p.length > 0 && /^[_.]/.test(p[0]);   // 실제 경로를 바로 알 수 있는 길
  async function quick(h, parts) { if (!(h.__raw instanceof NetDir) || !parts.length) return null; const q = parts.map(safe); if (!RP(q) || q.join('/') !== parts.join('/')) return null; const a = await h.phys(q); if (!a) throw nerr('NotFoundError'); return h.__raw.at(a); }
  async function qpath(h, parts) { const v = h && h.__lv, r = v ? h.__raw : h; if (!(r instanceof NetDir)) return null; const q = parts.map(safe); if (q.join('/') !== parts.join('/') || v && !RP(q)) return null; if (!v) return [...r.path, ...q]; const a = await h.phys(q); if (!a) throw nerr('NotFoundError'); return [...r.path, ...a]; }   // 도우미: 폴더가 있는지 묻지 않고 바로 읽을 실제 길
  async function write(h, parts, name, data) {   // data: string | Blob | Uint8Array
    const d = await sub(h, parts, true), f = await d.getFileHandle(safe(name), { create: true }), w = await f.createWritable();
    await w.write(data instanceof Blob || typeof data === 'string' ? data : new Blob([data])); await w.close();
  }
  async function readText(h, parts, name) { try { const a = await qpath(h, parts); if (a) return await (await new NetFile([...a, safe(name)]).getFile()).text(); const d = await sub(h, parts, false); return await (await (await d.getFileHandle(safe(name))).getFile()).text(); } catch (e) { return null; } }
  async function readJSON(h, parts, name) { const t = await readText(h, parts, name); if (t == null) return null; try { return JSON.parse(t); } catch (e) { return null; } }
  // 파일의 날짜·크기만 (내용은 받지 않음): { name, lastModified, size }. 내용이 있어야 하면 whole 로 받음
  async function peek(x) { if (x instanceof NetFile) { if (!x.mod) { const j = await (await ncall('stat', x.path)).json(); if (j.mod) { x.mod = j.mod; x.size = j.size; } } if (x.mod) return { name: x.name, lastModified: x.mod, size: x.size, peek: x }; } return x.getFile(); }
  const whole = async f => (f && f.peek ? f.peek.getFile() : f);
  async function list(h, parts, strict) {   // [{name, kind, handle}] (없으면 []). strict: 폴더가 없을 때만 [], 읽지 못하면 던짐 (덮거나 지우기 전에 볼 때. 못 읽은 것을 빈 폴더로 보지 않게). 'must': 없어도 던짐 (방금 본 폴더)
    const out = []; try { const a = await qpath(h, parts), d = a ? new NetDir(a) : await sub(h, parts, false); for await (const [name, x] of d.infos ? d.infos() : d.entries()) out.push(x.mod ? { name, kind: x.kind, handle: x, mod: x.mod, size: x.size } : { name, kind: x.kind, handle: x }); } catch (e) { if (strict && (strict === 'must' || !gone(e) || e.name === 'TypeError')) throw e; }   // TypeError = 도우미에 닿지 못함
    return out.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  }
  // 폴더와 그 안쪽 폴더(depth 단계, pick 이 고른 것만)의 목록을 한꺼번에 → Map(안쪽 길 → list 와 같은 줄들). 맨 위가 '' · 폴더가 없으면 .missing · 못 읽으면 던짐 · 안쪽 폴더 하나를 못 읽으면 그 자리에 Error
  //   드라이브를 덜 부름: 새 도우미는 한 번(tree), 브라우저 폴더 연결은 폴더마다 한 번 (맨 위부터 길을 다시 찾지 않고 목록에서 받은 손잡이로 바로 읽음)
  async function tree(h, parts, depth = 1, pick) {
    const out = new Map(), srt = L => L.sort((a, b) => a.name.localeCompare(b.name, 'ko')), row = (name, x) => x.mod ? { name, kind: x.kind, handle: x, mod: x.mod, size: x.size } : { name, kind: x.kind, handle: x }, lost = e => gone(e) && e.name !== 'TypeError', none = () => { out.clear(); out.missing = true; out.set('', []); return out; };
    let d; try { const a = await qpath(h, parts); d = a ? new NetDir(a) : await sub(h, parts, false); } catch (e) { if (!lost(e)) throw e; return none(); }
    if (d instanceof NetDir && NETCAP.tree) { let j; try { j = await (await ncall('tree', d.path, { q: '&d=' + depth })).json(); } catch (e) { if (!lost(e)) throw e; return none(); }
      const put = (xs, at, rel, lv) => { out.set(rel, srt(xs.map(x => { const q = [...at, x.name], g = x.kind === 'directory' ? new NetDir(q) : new NetFile(q); if (x.mod) { g.mod = x.mod; g.size = x.size; } return row(x.name, g); })));
        if (lv < depth) for (const x of xs) if (x.kind === 'directory' && (!pick || pick(x.name, lv))) { const k = rel ? rel + '/' + x.name : x.name; if (Array.isArray(x.kids)) put(x.kids, [...at, x.name], k, lv + 1); else out.set(k, x.gone ? [] : nerr('NotAllowedError', '폴더를 읽지 못함')); } };
      put(j, d.path, '', 0); return out; }
    const walk = async (dir, rel, lv) => { const L = []; for await (const [name, x] of dir.infos ? dir.infos() : dir.entries()) L.push(row(name, x)); out.set(rel, srt(L));
      if (lv < depth) for (const x of L) if (x.kind === 'directory' && (!pick || pick(x.name, lv))) { const k = rel ? rel + '/' + x.name : x.name; try { await walk(x.handle, k, lv + 1); } catch (e) { out.set(k, lost(e) ? [] : e); } } };
    try { await walk(d, '', 0); } catch (e) { if (!lost(e)) throw e; return none(); }
    return out;
  }
  const treeOk = h => { const r = h && h.__lv ? h.__raw : h; return !!r && (!(r instanceof NetDir) || NETCAP.tree); };   // tree 가 폴더마다 따로 묻는 것보다 덜 부르는가 (예전 도우미에서는 아님)
  // 파일의 날짜·크기만 → { name, lastModified, size } (내용은 받지 않음. 도우미로 읽을 때 엑셀을 통째로 내려받지 않게). 없으면 NotFoundError
  async function stat(h, parts, name) { const a = await qpath(h, parts), d = a ? null : await sub(h, parts, false);
    if (a || d instanceof NetDir) { const j = await (await ncall('stat', [...(a || d.path), safe(name)])).json(); if (j.kind !== 'file') throw nerr('TypeMismatchError'); return { name: safe(name), lastModified: j.mod, size: j.size }; }
    return (await d.getFileHandle(safe(name))).getFile(); }   // 브라우저 폴더 연결: 파일 손잡이 (내용은 읽을 때 받음)
  // 이름만 바꿈 → true · 그 길이 없음 → false (부르는 쪽이 복사로). 엑셀로 열려 있거나 옛 이름이 이미 없으면 던짐 (복사하다 만 폴더가 둘 남지 않게)
  async function rename(h, parts, name, to) { const d = await sub(h, parts, false); if (!(d instanceof NetDir)) return false; try { await d.rename(name, to); fsTouch(); return true; } catch (e) { if (e.name === 'NotFoundError' && await d._stat(name)) return false; throw e; } }
  const low = s => safe(s).normalize('NFC').toLowerCase();   // 이름 견주기: 실제로 써질 이름으로, 윈도처럼 대소문자를 가리지 않고
  async function there(h, parts, name) {   // 그 파일이나 폴더가 있나: true · false · 알 수 없음(연결이 끊김) null
    try { const d = await sub(h, parts, false), look = async n => { try { await d.getFileHandle(n); return true; } catch (e) { if (e && e.name === 'TypeMismatchError') return true; if (!gone(e) || (e.name === 'TypeError' && n === safe(n))) throw e; return false; } }; return await look(name) || (safe(name) !== name && await look(safe(name))); } catch (e) { return gone(e) && e.name !== 'TypeError' ? false : null; } }
  // 끌어 옮기기: 복사하고 크기를 확인한 뒤 앞의 것을 지움 → { name } · 같은 이름이 있어 그만둠 → { stop } · 못 옮김 → null (파일은 앞의 것이 그대로 남음)
  //   memo(Map): 여러 개를 한꺼번에 옮길 때 넘김. 받는 폴더의 목록을 파일마다 다시 읽지 않고 한 번만 읽어 함께 씀 (옮기기로 한 이름은 바로 적어 둠 → 같은 이름 둘이 서로 덮지 않음)
  async function move(h, from, name, isDir, to, ask, memo) { let same, L = null, mark = null; const plan = [], mk = to.join('/'), unmark = () => { const i = mark && L ? L.indexOf(mark) : -1; if (i >= 0) L.splice(i, 1); mark = null; };
    const walk = async (a, b) => { const L = await list(h, a, 'must'); if (new Set(L.map(x => low(x.name))).size !== L.length) throw nerr('TwinError', '줄인 이름이 겹침'); plan.push({ b }); for (const x of L) x.kind === 'directory' ? await walk([...a, x.name], [...b, x.name]) : plan.push({ a, b, n: x.name }); };   // 복사하기 전에 안의 파일을 모두 셈
    const count = async a => { let n = 1; for (const x of await list(h, a, 'must')) n += x.kind === 'directory' ? await count([...a, x.name]) : 1; return n; };
    try { if (memo) { let q = memo.get(mk); if (!q) { memo.set(mk, q = list(h, to, true)); q.catch(() => { if (memo.get(mk) === q) memo.delete(mk); }); } L = await q; } else L = await list(h, to, true);
      same = L.find(y => low(y.name) === low(name)); if (memo && !same) L.push(mark = { name, kind: isDir ? 'directory' : 'file' }); if (isDir && !same) await walk([...from, name], [...to, name]); } catch (e) { console.warn(e); unmark(); return e && e.name === 'TwinError' ? { stop: 'twin' } : null; }
    if (same && (isDir || same.kind === 'directory')) return { stop: 'dup' }; if (same && !(await ask(name))) return { stop: 'no' };
    // 쓴 파일의 크기는 쓴 손잡이로 바로 물음 (받는 폴더를 맨 위부터 다시 찾지 않음)
    const one = async (a, b, n) => { const f = await (await (await sub(h, a, false)).getFileHandle(n)).getFile(), d = await sub(h, b, true), fh = await d.getFileHandle(safe(n), { create: true }), w = await fh.createWritable(); await w.write(f); await w.close(); const g = await (d instanceof NetDir ? await d.getFileHandle(safe(n)) : fh).getFile(); if (g.size !== f.size) throw new Error('크기가 다름'); };
    try { if (isDir) for (const q of plan) q.n ? await one(q.a, q.b, q.n) : await sub(h, q.b, true); else await one(from, to, name); if (isDir && await count([...from, name]) !== plan.length) throw new Error('옮기는 사이에 파일이 늘거나 줄어듦'); } catch (e) { console.warn(e); if (!same) await remove(h, to, name, isDir); unmark(); return null; }
    if (!(await remove(h, from, name, isDir))) { const w = await there(h, from, name); if (w !== false) { if (w && !isDir && !same) { await remove(h, to, name); unmark(); } return null; } }   // 지우지 못함: 앞의 것이 정말 남아 있을 때만 사본을 치움 (다른 PC가 먼저 옮겼으면 사본이 하나 남은 파일)
    return { name: safe(name) }; }
  async function remove(h, parts, name, recursive) { try { const d = await sub(h, parts, false), o = recursive ? { recursive: true } : undefined; if (safe(name) !== name) { try { await d.removeEntry(name, o); return true; } catch (e) { if (!gone(e)) throw e; } } await d.removeEntry(safe(name), o); return true; } catch (e) { return false; } }
  // 사업장 폴더 하나에 그 사업장 자료 전부. 측정 회차(v2.7, 2~3일 한 번 나감) = 사업장 안 「첫 채취일 회차」 폴더 하나
  //   사업장\2026-12-14 회차\시험기록부\#1\(완성 엑셀·측정정보.txt·_프로그램용)  …\채취기록부\#1\(스택파일럿 원본)  …\로우데이터\#1\(기기 자료 CSV)  …\성적서\
  //   사업장\허가증\ (허가증 원본)   예전(v2.6) 측정: 사업장\시험기록부\「채취일 배출구」 도 그대로 읽음
  const KINDS = ['시험기록부', '채취기록부', '성적서', '허가증'];   // 사업장 바로 아래 (예전 측정·허가증)
  const RKINDS = ['시험기록부', '채취기록부', '로우데이터', '성적서'];   // 회차 폴더 안
  const ROUND = d => `${d} 회차`;
  // 경로에서 종류(시험기록부·채취기록부…) 자리: 사업장\종류\… → 1 · 사업장\회차\종류\… → 2 · 아니면 -1
  const kindAt = p => !p || p.length < 2 ? -1 : KINDS.includes(p[1]) ? 1 : p.length >= 3 && RKINDS.includes(p[2]) ? 2 : -1;
  const kindPath = (p, kind) => { const k = kindAt(p); if (k < 0) return null; const q = p.slice(); q[k] = kind; return q; };   // 같은 측정의 다른 종류 폴더
  const jobOf = p => { const k = kindAt(p); return k >= 0 && p[k] === '시험기록부' && p.length >= k + 2 ? p.slice(0, k + 2) : null; };
  const jobList = p => { const k = kindAt(p); return k >= 0 && p[k] === '시험기록부' && p.length === k + 1; };   // 측정 폴더들이 보이는 곳
  const today = () => new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
  function jobPath(date, site, stack, kind = '시험기록부', round) {   // 사업장명이 없으면 null (저장 못 함). round(첫 채취일)가 있으면 회차 폴더 안 배출구
    if (!String(site || '').trim()) return null;
    const d = /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) ? date : today();
    if (round) { const r = /^\d{4}-\d{2}-\d{2}$/.test(String(round)) ? round : d; return [safe(site), safe(ROUND(r)), kind, safe(String(stack || '').trim() || '배출구 없음')]; }
    return [safe(site), kind, safe([d, stack].filter(x => String(x || '').trim()).join(' '))];
  }
  async function siteDirs(h, site, round) {
    if (round) { await sub(h, [safe(site), '허가증'], true); for (const k of RKINDS) await sub(h, [safe(site), safe(ROUND(round)), k], true); return; }
    for (const k of KINDS) await sub(h, [safe(site), k], true);
  }
  async function jobs(h) {   // 측정 건 목록: [{path, name, site, meta(측정.json 머리), lock}]
    const out = [];
    const take = async (path, name, site) => {
      const meta = await readJSON(h, [...path, P], '측정.json'); if (!meta) return;
      out.push({ path, name, site, round: path.length === 4 ? path[1] : '', meta: { saved: meta.saved, who: meta.who, version: meta.version, app: meta.app, head: meta.head || {}, round: meta.round || '' }, lock: await readJSON(h, [...path, P], '편집중.json') });
    };
    for (const s of (await list(h, [])).filter(x => x.kind === 'directory' && !/^[_.]/.test(x.name)))
      for (const c of (await list(h, [s.name])).filter(x => x.kind === 'directory' && !/^[_.]/.test(x.name))) {
        if (c.name === '시험기록부') { for (const j of (await list(h, [s.name, c.name])).filter(x => x.kind === 'directory')) await take([s.name, c.name, j.name], j.name, s.name); }
        else if (!KINDS.includes(c.name)) for (const j of (await list(h, [s.name, c.name, '시험기록부'])).filter(x => x.kind === 'directory')) await take([s.name, c.name, '시험기록부', j.name], `${c.name} ${j.name}`, s.name);
      }
    return out.sort((a, b) => String(b.meta.head.date || b.name).localeCompare(String(a.meta.head.date || a.name)) || String(b.meta.saved).localeCompare(String(a.meta.saved)));
  }
  const LOCK_MS = 8 * 3600e3;
  // 이 PC(브라우저) 표시: 이름을 따로 받지 않고, 「편집 중」은 PC로 가름 (보이는 이름은 시험기록부 담당 칸)
  const DEV = 'suite-share-dev';
  const dev = () => { try { let d = localStorage.getItem(DEV); if (!d) { d = Math.random().toString(36).slice(2, 10); localStorage.setItem(DEV, d); } return d; } catch (e) { return 'x'; } };
  const LIVE_MS = 15 * 60e3;   // 뒤에서 읽는 창은 15분 안에 새로 쓴 표시만 「편집 중」으로 봄 (연 PC는 일하는 동안 몇 분마다 다시 씀). 그 창이 남긴 표시(work)도 15분까지만
  const lockedBy = (lock, ms) => { if (!lock || !lock.at) return null; if (lock.dev ? lock.dev === dev() : (!lock.who || lock.who === who())) return null; const t = Date.parse(lock.at); return Number.isFinite(t) && Date.now() - t < (lock.work || window.__lvWorker ? LIVE_MS : ms || LOCK_MS) ? lock : null; };
  const lockOf = (name, w) => JSON.stringify({ who: name || '담당 없음', dev: dev(), at: new Date().toISOString(), work: window.__lvWorkId || undefined, w: w || undefined }, null, 1);
  const savingBy = lock => !!(lock && lock.dev && lock.dev !== dev() && lock.w && Math.abs(Date.now() - Date.parse(lock.at)) < 45e3);   // 다른 PC가 지금 이 측정을 쓰는 중
  async function mark(h, path, what, name) {   // 편집 중 + 이 PC 기록 (PC마다 파일 하나라 동기화 충돌 없음)
    const at = new Date().toISOString(), f = `기록_${dev()}.json`;
    if (!savingBy(await readJSON(h, [...path, P], '편집중.json'))) await write(h, [...path, P], '편집중.json', lockOf(name));
    const log = (await readJSON(h, [...path, P], f)) || [];
    log.push({ at, who: name || '', what }); await write(h, [...path, P], f, JSON.stringify(log.slice(-200), null, 1));
  }
  async function mkdir(h, parts, say = () => {}, name) {   // 새 폴더: 이름을 묻고(이름이 없으면) 만듦 → 만든 이름 또는 null
    if (!h) { say('먼저 공유 폴더를 연결하세요'); return null; }
    const raw = name != null ? name : window.prompt('새 폴더 이름', ''); if (raw == null || !String(raw).trim()) return null;
    const n = safe(raw); if (/^[_.]/.test(n)) { say('_ 나 . 으로 시작하는 이름은 쓸 수 없습니다'); return null; }
    const there = await list(h, parts); if (there.some(x => x.name.toLowerCase() === n.toLowerCase())) { say(`「${n}」 폴더가 이미 있습니다`); return null; }
    await sub(h, [...parts, n], true); return n;
  }
  async function readme(h) {
    if (await readText(h, [], '읽어보기.txt')) return;
    await write(h, [], '읽어보기.txt', '﻿' + [
      'LABVAULT 공유 폴더 (K:\\협업 문서함\\LABVAULT)', '', '폴더는 프로그램이 자동으로 만듭니다.', '',
      '  「연도」\\「번호. 사업장 배출구」\\   측정 하나 = 폴더 하나 (번호 = 시험성적서 번호 끝 숫자. 번호가 없으면 「채취 26. 12. 28. 사업장 배출구」)',
      '      채취기록부\\   스택파일럿 시료채취기록부 엑셀',
      '      시험기록부\\   시험기록부 엑셀 (「받기」로 받아 넣는 곳), 로우데이터\\항목별 폴더 (기기 화면 그림, PDF, 표)',
      '      성적서\\       발급한 성적서',
      '  「연도」\\허가증\\「사업장」\\   허가증 원본',
      '',
      '시료채취기록부와 시험기록부 엑셀을 그 폴더에 넣으면 프로그램이 자동으로 읽습니다.',
      '측정 폴더 이름은 바꿔도 되지만, 그 안의 채취기록부, 시험기록부, 성적서 폴더 이름은 바꾸지 마세요.',
      '_프로그램용 폴더는 측정을 다시 열 때 쓰므로 지우거나 고치지 마세요.',
      '같은 측정을 두 사람이 동시에 고치면 나중에 저장한 것만 남습니다. 「편집 중」 표시를 확인하세요.'].join('\r\n'));
  }
  // ── 폴더 화면 (LABVAULT 모양 목록): LVShare.browse(el, { start, onRead(files), onJob(path), toast })
  //   맨 위 = 사업장 폴더들, 사업장 안 = 시험기록부·채취기록부·성적서·허가증, 그 안 = 「채취일 배출구」
  //   채취기록부(스택파일럿 엑셀)를 맨 위·채취기록부 폴더에 끌어 놓으면 onRead → 시험기록부가 읽고 사업장 폴더에 자동 저장
  const HIDE = n => n === P || /^_/.test(n) || /^~\$|^\./.test(n) || /^(desktop\.ini|thumbs\.db)$/i.test(n);
  const ext = n => ((String(n).match(/\.([^.]+)$/) || [])[1] || '').toLowerCase();
  const isXL = n => /^(xlsx|xlsm)$/.test(ext(n));
  const E = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const VIEWABLE = n => /^(pdf|txt|png|jpe?g|gif|webp)$/.test(ext(n));
  const VIEW = 'lvfs-view';   // 간략히(list) · 크게(big), 이 브라우저에 기억
  const IC_DIR = '<svg class="ic" width="18" height="18" viewBox="0 0 18 18" aria-hidden="true"><path d="M1.8 4.2c0-.7.5-1.2 1.2-1.2h3.8l1.6 1.7h6.6c.7 0 1.2.5 1.2 1.2v7.9c0 .7-.5 1.2-1.2 1.2H3c-.7 0-1.2-.5-1.2-1.2z" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/></svg>';
  const IC_FILE = '<svg class="ic" width="18" height="18" viewBox="0 0 18 18" aria-hidden="true"><path d="M4 1.8h6.2L14 5.6v10.6H4z M10 1.8v4h4" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/></svg>';
  const tagOf = n => { const x = ext(n); return isXL(n) || x === 'xls' ? ['엑셀', '#1f5f43'] : x === 'pdf' ? ['PDF', '#b3261e'] : x === 'txt' ? ['글', '#66747c'] : /^(png|jpe?g|gif|webp|heic)$/.test(x) ? ['사진', '#6b4fa0'] : [x.toUpperCase() || '파일', '#66747c']; };
  const CSS = `
.lvfs{--f-ink:var(--ink,#2a3944);--f-soft:var(--soft,#66747c);--f-line:var(--line,rgba(42,57,68,.16));--f-line2:var(--line-2,rgba(42,57,68,.28));--f-paper:var(--paper,#fff);--f-paper2:var(--paper-2,#f4f5f4);
  background:var(--f-paper);color:var(--f-ink);border:1px solid var(--f-line);border-radius:16px;box-shadow:var(--shadow,0 10px 24px -16px rgba(20,28,34,.5));
  font-family:var(--font,inherit);font-size:14px;line-height:1.5;padding:18px 20px 14px;position:relative;text-align:left}
.lvfs *{box-sizing:border-box}
.lvfs button{font:inherit;color:inherit;cursor:pointer}
.lvfs .fs-head{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:12px}
.lvfs .fs-crumbs{display:flex;align-items:center;gap:2px;flex-wrap:wrap;flex:1;min-width:0;font-weight:700;font-size:15px}
.lvfs .fs-crumbs button{border:0;background:none;padding:4px 6px;border-radius:8px;font-weight:700}
.lvfs .fs-crumbs button:hover{background:var(--f-paper2)}
.lvfs .fs-crumbs button[aria-current="true"]{cursor:default}
.lvfs .fs-crumbs .sep{color:var(--f-soft);font-weight:400}
.lvfs .fs-b{border:1px solid var(--f-line2);background:var(--f-paper);border-radius:6px;padding:6px 13px;font-size:13px;font-weight:700;white-space:nowrap;min-height:34px;display:inline-flex;align-items:center;gap:6px}
.lvfs .fs-b:hover{background:var(--f-paper2)}
.lvfs .fs-b.fill{background:var(--f-ink);border-color:var(--f-ink);color:#fff}
.lvfs .fs-b.fill:hover{opacity:.9}
.lvfs .fs-b.sm{padding:3px 11px;min-height:30px;font-size:12.5px}
.lvfs .fs-b:disabled{opacity:.45;cursor:default}
.lvfs .fs-b:focus-visible,.lvfs .fs-name:focus-visible,.lvfs .fs-crumbs button:focus-visible{outline:3px solid var(--sp-accent,#c4523a);outline-offset:2px}
.lvfs .fs-drop{border:0;border-radius:8px;padding:14px 16px;margin-bottom:12px;color:var(--f-soft);font-size:13px;background:var(--f-paper2)}
.lvfs .fs-drop b{color:var(--f-ink)}
.lvfs table{width:100%;border-collapse:collapse}
.lvfs th{font-size:12px;color:var(--f-soft);font-weight:600;text-align:left;padding:6px 8px;border-bottom:1px solid var(--f-line);white-space:nowrap}
.lvfs td{padding:4px 8px;border-bottom:1px solid var(--f-line);vertical-align:middle}
.lvfs td.s{color:var(--f-soft);font-size:12.5px;white-space:nowrap}
.lvfs td.a{text-align:right;white-space:nowrap}
.lvfs tr:hover td{background:var(--f-paper2)}
.lvfs .fs-name{border:0;background:none;display:flex;align-items:center;gap:9px;padding:6px 2px;text-align:left;width:100%;min-height:36px;border-radius:6px}
.lvfs .fs-name svg{flex:none;color:var(--f-soft)}
.lvfs .fs-name.dir svg{color:var(--f-ink)}
.lvfs .fs-name span{overflow-wrap:anywhere}
.lvfs .fs-name.dir span{font-weight:600}
.lvfs .fs-tag{font-size:11px;font-weight:700;border-radius:4px;padding:1px 7px;color:#fff;flex:none}
.lvfs .fs-note{font-size:12px;color:var(--f-soft);font-weight:400}
.lvfs .fs-empty{padding:28px 8px;text-align:center;color:var(--f-soft)}
.lvfs .fs-foot{display:flex;gap:10px;flex-wrap:wrap;justify-content:space-between;font-size:12px;color:var(--f-soft);margin-top:10px}
.lvfs .fs-seg{display:inline-flex;border:1px solid var(--f-line2);border-radius:6px;overflow:hidden;min-height:34px}
.lvfs .fs-seg button{border:0;background:var(--f-paper);padding:5px 12px;font-size:13px;font-weight:700}
.lvfs .fs-seg button+button{border-left:1px solid var(--f-line2)}
.lvfs .fs-seg button[aria-pressed="true"]{background:var(--f-ink);color:#fff}
.lvfs .fs-seg button:focus-visible{outline:3px solid var(--sp-accent,#c4523a);outline-offset:-3px}
.lvfs .fs-tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:12px}
.lvfs .fs-tile{border:1px solid var(--f-line);border-radius:14px;padding:14px 14px 12px;display:flex;flex-direction:column;gap:10px;background:var(--f-paper)}
.lvfs .fs-tile:hover{border-color:var(--f-line2);background:var(--f-paper2)}
.lvfs .fs-tile .fs-name{flex-direction:column;align-items:flex-start;gap:8px;padding:0;min-height:0}
.lvfs .fs-tile .fs-name .ic{width:40px;height:40px}
.lvfs .fs-tile .fs-name span{font-size:15px}
.lvfs .fs-tile .fs-note{display:block;margin-top:-4px}
.lvfs .fs-tile .fs-b{align-self:flex-start}
.lvfs.flat{border:0;box-shadow:none;padding:0;border-radius:0}
.lvfs.drag{outline:3px dashed var(--f-ink);outline-offset:-6px}
.lvfs .fs-busy{position:absolute;right:16px;bottom:12px;background:var(--f-ink);color:#fff;border-radius:6px;padding:6px 14px;font-size:12.5px}
@media (max-width:640px){.lvfs{padding:14px 12px 10px}.lvfs .c-m,.lvfs .c-z{display:none}.lvfs .fs-head{gap:6px}.lvfs .fs-crumbs{flex-basis:100%}.lvfs .fs-note{display:block}.lvfs .fs-name{flex-wrap:wrap}}`;
  function browse(el, opt = {}) {
    if (el.__lvfs) { const S = el.__lvfs; S.opt = opt; S.path = opt.start || S.path; draw(S); return S.api; }
    if (!document.getElementById('lvfs-css')) { const st = document.createElement('style'); st.id = 'lvfs-css'; st.textContent = CSS; document.head.appendChild(st); }
    let view = 'list'; try { view = localStorage.getItem(VIEW) === 'big' ? 'big' : 'list'; } catch (e) {}
    const S = { el, opt, path: opt.start || [], items: [], h: null, st: 'none', view };
    el.__lvfs = S; el.classList.add('lvfs'); el.classList.toggle('flat', !!opt.flat);
    const say = m => (S.opt.toast || (t => console.log(t)))(m); S.say = say;
    S.go = p => { S.path = p; S.items = []; return draw(S); };
    el.addEventListener('click', e => onClick(S, e));
    el.addEventListener('keydown', e => { if (e.key === 'Backspace' && !e.target.matches('input,textarea') && S.path.length) { e.preventDefault(); S.go(S.path.slice(0, -1)); } });
    el.addEventListener('change', e => { if (e.target.matches('.fs-up')) { const fs = [...e.target.files]; e.target.value = ''; drop(S, fs); } });
    let dn = 0; const isF = e => [...(e.dataTransfer?.types || [])].includes('Files');
    el.addEventListener('dragenter', e => { if (!isF(e)) return; e.preventDefault(); dn++; el.classList.add('drag'); });
    el.addEventListener('dragover', e => { if (!isF(e)) return; e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; });
    el.addEventListener('dragleave', () => { if (--dn <= 0) { dn = 0; el.classList.remove('drag'); } });
    el.addEventListener('drop', e => { if (!isF(e)) return; e.preventDefault(); dn = 0; el.classList.remove('drag'); const fs = [...(e.dataTransfer?.files || [])]; if (fs.length) drop(S, fs); });
    S.api = { go: p => S.go(p), refresh: () => draw(S), drop: fs => drop(S, fs), state: () => ({ path: S.path.slice(), items: S.items.map(x => x.name) }) };
    draw(S); return S.api;
  }
  const inCK = p => { const k = kindAt(p); return k >= 0 && p[k] === '채취기록부'; };   // …\채취기록부\…
  const isRound = n => !KINDS.includes(n) && /^\d{4}-\d{2}-\d{2}/.test(n);
  const ord = (S, a, b) => {
    if (a.kind !== b.kind) return a.kind === 'directory' ? -1 : 1;
    if (S.path.length === 1) {   // 사업장 안: 회차(최근 먼저) → 시험기록부·채취기록부·성적서·허가증
      const ra = isRound(a.name), rb = isRound(b.name); if (ra !== rb) return ra ? -1 : 1; if (ra) return b.name.localeCompare(a.name, 'ko', { numeric: true });
      const k = n => { const i = KINDS.indexOf(n); return i < 0 ? 9 : i; }; if (k(a.name) !== k(b.name)) return k(a.name) - k(b.name); }
    if (S.path.length === 2 && !KINDS.includes(S.path[1])) { const k = n => { const i = RKINDS.indexOf(n); return i < 0 ? 9 : i; }; if (k(a.name) !== k(b.name)) return k(a.name) - k(b.name); }
    if (S.path.length === 2 && a.kind === 'directory') return b.name.localeCompare(a.name, 'ko', { numeric: true });   // 최근 측정 먼저
    return a.name.localeCompare(b.name, 'ko', { numeric: true });
  };
  const when = t => { if (!t) return ''; const d = new Date(t), z = n => String(n).padStart(2, '0'); return `${String(d.getFullYear()).slice(2)}. ${z(d.getMonth() + 1)}. ${z(d.getDate())}. ${z(d.getHours())}:${z(d.getMinutes())}`; };
  const size = n => n == null ? '' : n < 1024 ? n + ' B' : n < 1048576 ? Math.max(1, Math.round(n / 1024)) + ' KB' : (n / 1048576).toFixed(1) + ' MB';
  async function draw(S) {
    const my = S.seq = (S.seq || 0) + 1;
    const st = await state(), h = st.st === 'ok' ? st.dir : null;
    let items = [];
    if (h) {
      let raw = []; try { raw = await list(h, S.path); } catch (e) {}
      items = raw.filter(x => !HIDE(x.name) && (x.kind === 'directory' || x.kind === 'file'));
      await Promise.all(items.map(async it => { if (it.kind === 'file') try { const f = await peek(it.handle); it.size = f.size; it.mod = f.lastModified; } catch (e) {} }));
      if (jobList(S.path)) await Promise.all(items.map(async it => { if (it.kind === 'directory') { const m = await readJSON(h, [...S.path, it.name, P], '측정.json'); it.meta = m; it.lock = lockedBy(await readJSON(h, [...S.path, it.name, P], '편집중.json')); } }));
      items.sort((a, b) => ord(S, a, b));
    }
    if (my !== S.seq) return;
    Object.assign(S, { st: st.st, h, items }); paint(S);
  }
  function paint(S) {
    const el = S.el, h = S.h;
    if (!h) {
      const msg = { none: [`${HOME_PATH} 폴더를 고르세요. 처음 한 번만 합니다.`, '폴더 연결'], prompt: ['폴더를 다시 연결하세요 (브라우저를 새로 열 때마다 한 번).', '다시 연결'], bad: ['폴더를 읽지 못했습니다. Brity Drive 로그인과 폴더 위치를 확인하세요.', '다른 폴더 고르기'], login: ['공유 폴더 내용이 보이지 않습니다. Brity Drive에 로그인한 뒤 다시 연결하세요.', '다시 연결'], nosupport: ['폴더 연결은 Edge나 Chrome에서만 됩니다.', ''] }[S.st] || ['', ''];
      el.innerHTML = `<div class="fs-head"><div class="fs-crumbs">LABVAULT 공유 폴더</div></div><div class="fs-empty"><p>${E(msg[0])}</p>${msg[1] ? `<button type="button" class="fs-b fill" data-fs-act="${S.st === 'prompt' ? 'again' : 'connect'}">${E(msg[1])}</button>` : ''}</div>`;
      return;
    }
    const items = S.items, job = jobOf(S.path), ck = inCK(S.path), root = !S.path.length;
    const crumbs = [[[], h.name || 'LABVAULT'], ...S.path.map((n, i) => [S.path.slice(0, i + 1), n])]
      .map(([p, n], i, a) => `${i ? '<span class="sep">›</span>' : ''}<button type="button" data-fs-go="${E(JSON.stringify(p))}"${i === a.length - 1 ? ' aria-current="true"' : ''}>${E(n)}</button>`).join('');
    const acts = [];
    if (S.path.length) acts.push(`<button type="button" class="fs-b" data-fs-act="up">위로</button>`);
    if (job && S.path.length === job.length && S.opt.onJob) acts.push(`<button type="button" class="fs-b fill" data-fs-act="job">시험기록부에서 이어서 하기</button>`);
    if (ck && S.opt.onRead && items.some(x => x.kind === 'file' && isXL(x.name))) acts.push(`<button type="button" class="fs-b" data-fs-act="readall">시료채취기록부 모두 읽기</button>`);
    acts.push(`<label class="fs-b" tabindex="0">${root ? '시료채취기록부 넣기' : '파일 넣기'}<input type="file" class="fs-up" multiple hidden></label>`);
    acts.push(`<button type="button" class="fs-b" data-fs-act="mkdir">새 폴더</button>`);
    acts.push(`<button type="button" class="fs-b" data-fs-act="refresh">새로 고침</button>`);
    acts.push(`<div class="fs-seg" role="group" aria-label="보기"><button type="button" data-fs-view="list" aria-pressed="${S.view === 'list'}">간략히</button><button type="button" data-fs-view="big" aria-pressed="${S.view === 'big'}">크게</button></div>`);
    const drop = root ? '시료채취기록부(스택파일럿 엑셀) 끌어 놓기' : ck ? '시료채취기록부 끌어 놓기' : '';
    const note = it => {
      if (it.kind !== 'directory') return '';
      if (S.path.length === 0) return '';
      if (jobList(S.path)) { const H = (it.meta && it.meta.head) || {}; return `<span class="fs-note">${H.files ? `기록부 ${H.files.length}종` : ''}${it.meta && it.meta.who ? ` ${E(it.meta.who)}` : ''}${it.lock ? `, ${E(it.lock.who)} 편집 중` : ''}</span>`; }
      return '';
    };
    const rowAct = (it, i) => {
      if (it.kind === 'directory') return jobList(S.path) && S.opt.onJob ? `<button type="button" class="fs-b sm fill" data-fs-job="${i}">이어서 하기</button>` : '';
      if (ck && isXL(it.name) && S.opt.onRead) return `<button type="button" class="fs-b sm fill" data-fs-read="${i}">읽기</button>`;
      return `<button type="button" class="fs-b sm" data-fs-open="${i}">${VIEWABLE(it.name) ? '열기' : '내려받기'}</button>`;
    };
    const rows = items.map((it, i) => { const t = it.kind === 'file' ? tagOf(it.name) : null;
      return `<tr><td><button type="button" class="fs-name${it.kind === 'directory' ? ' dir' : ''}" data-fs-i="${i}">${it.kind === 'directory' ? IC_DIR : IC_FILE}<span>${E(it.name)}</span>${t ? `<em class="fs-tag" style="background:${t[1]}">${t[0]}</em>` : ''}${note(it)}</button></td>
        <td class="s c-m">${E(when(it.mod))}</td><td class="s c-z">${it.kind === 'file' ? size(it.size) : ''}</td><td class="a">${rowAct(it, i)}</td></tr>`; }).join('');
    const tiles = S.view !== 'big' ? '' : items.map((it, i) => { const t = it.kind === 'file' ? tagOf(it.name) : null, a = rowAct(it, i), sub = it.kind === 'file' ? [when(it.mod), size(it.size)].filter(Boolean).join(', ') : '';
      return `<div class="fs-tile"><button type="button" class="fs-name${it.kind === 'directory' ? ' dir' : ''}" data-fs-i="${i}">${it.kind === 'directory' ? IC_DIR : IC_FILE}<span>${E(it.name)}</span>${t ? `<em class="fs-tag" style="background:${t[1]}">${t[0]}</em>` : ''}${note(it)}${sub ? `<span class="fs-note">${E(sub)}</span>` : ''}</button>${a}</div>`; }).join('');
    const empty = root ? '사업장 폴더 없음' : '비어 있음';
    el.innerHTML = `<div class="fs-head"><nav class="fs-crumbs" aria-label="폴더 위치">${crumbs}</nav>${acts.join('')}</div>
      ${drop ? `<div class="fs-drop">${drop}</div>` : ''}
      ${!items.length ? `<div class="fs-empty">${E(empty)}</div>` : S.view === 'big' ? `<div class="fs-tiles">${tiles}</div>` : `<table><thead><tr><th>이름</th><th class="c-m">바뀐 때</th><th class="c-z">크기</th><th></th></tr></thead><tbody>${rows}</tbody></table>`}
      <div class="fs-foot"><span>${items.length}개</span><span>${E(h.name || '')}</span></div>
      ${S.busy ? `<div class="fs-busy" role="status">${E(S.busy)}</div>` : ''}`;
  }
  async function onClick(S, e) {
    const t = e.target.closest('[data-fs-go],[data-fs-i],[data-fs-act],[data-fs-job],[data-fs-read],[data-fs-open],[data-fs-view]'); if (!t) return;
    const d = t.dataset, it = i => S.items[+i];
    try {
      if (d.fsView) { S.view = d.fsView === 'big' ? 'big' : 'list'; try { localStorage.setItem(VIEW, S.view); } catch (x) {} paint(S); const b = S.el.querySelector(`[data-fs-view="${S.view}"]`); if (b) b.focus(); }
      else if (d.fsGo) { if (t.getAttribute('aria-current') !== 'true') S.go(JSON.parse(d.fsGo)); }
      else if (d.fsI != null) { const x = it(d.fsI); if (!x) return; if (x.kind === 'directory') S.go([...S.path, x.name]); else if (inCK(S.path) && isXL(x.name) && S.opt.onRead) readItems(S, [x]); else openItem(x); }
      else if (d.fsJob != null) { const x = it(d.fsJob); if (x && S.opt.onJob) S.opt.onJob([...S.path, x.name]); }
      else if (d.fsRead != null) { const x = it(d.fsRead); if (x) readItems(S, [x]); }
      else if (d.fsOpen != null) { const x = it(d.fsOpen); if (x) openItem(x); }
      else if (d.fsAct === 'up') S.go(S.path.slice(0, -1));
      else if (d.fsAct === 'refresh') draw(S);
      else if (d.fsAct === 'mkdir') { const n = await mkdir(S.h || await ready(true), S.path, S.say); if (n) { await draw(S); S.say(`「${n}」 폴더를 만들었습니다`); } }
      else if (d.fsAct === 'job') { const p = jobOf(S.path); if (p && S.opt.onJob) S.opt.onJob(p); }
      else if (d.fsAct === 'readall') readItems(S, S.items.filter(x => x.kind === 'file' && isXL(x.name)));
      else if (d.fsAct === 'connect') { try { await pick(); } catch (x) { if (x && x.name === 'WrongDir') S.say(x.message); } draw(S); }
      else if (d.fsAct === 'again') { await ready(true); draw(S); }
    } catch (x) { if (!(x && x.name === 'AbortError')) S.say('폴더를 열지 못했습니다'); }
  }
  async function readItems(S, its) {
    if (!its.length || !S.opt.onRead) return;
    const files = []; for (const it of its) try { const f = await it.handle.getFile(); f.__lvFrom = S.path.slice(); files.push(f); } catch (x) { S.say('읽지 못했습니다: ' + it.name); }
    if (files.length) S.opt.onRead(files);
  }
  async function openItem(it) {
    const f = await it.handle.getFile(), u = URL.createObjectURL(f);
    if (VIEWABLE(it.name)) window.open(u, '_blank');
    else { const a = document.createElement('a'); a.href = u; a.download = it.name; document.body.appendChild(a); a.click(); a.remove(); }
    setTimeout(() => URL.revokeObjectURL(u), 60000);
  }
  async function drop(S, files) {
    const real = []; for (const f of files) { try { await f.slice(0, 1).arrayBuffer(); real.push(f); } catch (x) { S.say('폴더는 넣을 수 없습니다: ' + f.name); } }
    if (!real.length) return;
    const xl = real.filter(f => isXL(f.name)), root = !S.path.length;
    if (root) {   // 맨 위: 채취기록부는 읽기만 (사업장·채취일은 읽은 뒤 알게 되므로 시험기록부가 자동 저장할 때 사업장 폴더에 넣음)
      if (xl.length && S.opt.onRead) S.opt.onRead(xl);
      if (real.length > xl.length) S.say('맨 위에는 시료채취기록부 엑셀만 넣습니다. 다른 파일은 사업장 폴더에 넣으세요.');
      if (!xl.length && !S.opt.onRead) S.say('사업장 폴더 안에 넣으세요.');
      return;
    }
    const h = S.h || await ready(true); if (!h) { S.say('먼저 공유 폴더를 연결하세요'); return; }
    const ok = [];
    for (const [i, f] of real.entries()) {
      S.busy = `넣는 중 ${i + 1}/${real.length}`; paint(S);
      try { await write(h, S.path, f.name, f); f.__lvFrom = S.path.slice(); ok.push(f); } catch (x) { S.say('넣지 못했습니다: ' + f.name); }
    }
    S.busy = null; await draw(S);
    if (ok.length) S.say(`「${S.path[S.path.length - 1]}」 폴더에 ${ok.length}개를 넣었습니다`);
    const rd = ok.filter(f => isXL(f.name));
    if (inCK(S.path) && rd.length && S.opt.onRead) S.opt.onRead(rd);
  }
  window.LVShare = { auto, LIVE_MS, P, HOME_NAME, HOME_PATH, mkdir, getDir, state, pick, ready, who, setWho, safe, sub, write, readText, readJSON, list, tree, treeOk, stat, there, low, peek, whole, rename, remove, move, touch: fsTouch, pool, jobPath, jobs, siteDirs, KINDS, RKINDS, ROUND, kindAt, kindPath, jobOf, dev, lockedBy, savingBy, lockOf, mark, readme, browse, raw, phys, view: V, osOpen };
})();
// ── LABVAULT 글자 로고 (소문자 labvault. lab 은 초록, vault 는 먹). 진행 창·프로그램 읽는 화면·왼쪽 위 제목이 모두 이것을 씀
//   LVShare.lockup(너비, 움직이는가, 문서) = 글자 로고 SVG 글. 움직이면 글자가 왼쪽부터 하나씩 들썩임(1.4초마다) · LVShare.markIcon() = 창 아이콘 주소 (흰 둥근 네모에 글자 로고 그대로. 틀 파일 머리의 창 아이콘과 같은 글). 넘긴 문서에 꾸밈 규칙(#lvMarkCss)을 한 번 넣음
//   글자는 글꼴이 아니라 윤곽선(path)임: 어느 PC 에서나 같은 모양. 켤 때 화면(suite_template.html 의 #lvSplash)은 스크립트보다 먼저 보여야 해서 같은 그림을 틀 파일에 한 벌 더 둠 (verify_js/logo_load.cjs 가 둘이 같은지 봄)
(() => {
  const L = window.LVShare, INK = '#1b1d22', GRN = '#1f6b3a', VW = 3297;
  const WORD = ['M0 53L92 0L92 564C92 601.2 116.8 626 154 626L227 626L227 700L149.4 700C59.8 700 0 640.2 0 550.6Z', 'M693.4 700L693.4 370C693.4 268 625.4 200 523.4 200L421 200C352 200 306 246 306 315L306 350L393.4 350L393.4 301.6C393.4 285 404.4 274 421 274L516 274C567.3 274 601.4 308.1 601.4 359.4L601.4 378L429 378C334.8 378 272 440.8 272 535L272 543C272 637.2 334.8 700 429 700L476.4 700C524.4 700 574.4 668.8 601.4 622L601.4 700L693.4 700ZM364 541L364 537C364 486 398 452 449 452L533.1 452C574.1 452 601.4 479.3 601.4 520.3L601.4 557.7C601.4 598.7 574.1 626 533.1 626L449 626C398 626 364 592 364 541Z', 'M823.4 700L823.4 53L915.4 0L915.4 200L915.4 278C942.4 231.2 992.4 200 1040.4 200L1082.8 200C1184.8 200 1252.8 268 1252.8 370L1252.8 530C1252.8 632 1184.8 700 1082.8 700L915.4 700L823.4 700ZM915.4 557.7L915.4 342.3C915.4 301.3 942.7 274 983.7 274L1075.4 274C1126.7 274 1160.8 308.1 1160.8 359.4L1160.8 540.6C1160.8 591.9 1126.7 626 1075.4 626L983.7 626C942.7 626 915.4 598.7 915.4 557.7Z', 'M1302.8 200L1382.8 200L1517.6 563.9L1652.3 200L1732.3 200L1547.1 700L1488 700Z', 'M2153.6 700L2153.6 370C2153.6 268 2085.6 200 1983.6 200L1916.3 200C1847.3 200 1801.3 246 1801.3 315L1801.3 350L1871.6 350L1871.6 308.3C1871.6 281.5 1889.5 263.6 1916.3 263.6L1977.7 263.6C2038.8 263.6 2079.6 304.4 2079.6 365.5L2079.6 404.1L1911.3 404.1C1824.9 404.1 1767.3 461.7 1767.3 548.1L1767.3 556.1C1767.3 642.4 1824.9 700 1911.3 700L1954.6 700C2002.6 700 2052.6 674.4 2079.6 636L2079.6 700L2153.6 700ZM1841.3 554.1L1841.3 550.1C1841.3 500.6 1874.2 467.7 1923.7 467.7L1998.1 467.7C2047 467.7 2079.6 500.3 2079.6 549.2L2079.6 554.9C2079.6 603.8 2047 636.4 1998.1 636.4L1923.7 636.4C1874.2 636.4 1841.3 603.5 1841.3 554.1Z', 'M2283.6 200L2357.6 200L2357.6 534.5C2357.6 595.6 2398.4 636.4 2459.5 636.4L2522.4 636.4C2571.3 636.4 2603.9 603.8 2603.9 554.9L2603.9 200L2677.9 200L2677.9 700L2603.9 700L2603.9 636C2576.9 674.4 2526.9 700 2478.9 700L2453.6 700C2351.6 700 2283.6 632 2283.6 530Z', 'M2797.9 43L2871.9 0L2871.9 574.4C2871.9 611.6 2896.7 636.4 2933.9 636.4L2989.9 636.4L2989.9 700L2930.2 700C2850.8 700 2797.9 647.1 2797.9 567.7Z', 'M3082.9 88L3156.9 45L3156.9 200L3296.9 200L3296.9 263.6L3156.9 263.6L3156.9 574.4C3156.9 611.6 3181.7 636.4 3218.9 636.4L3296.9 636.4L3296.9 700L3215.2 700C3135.8 700 3082.9 647.1 3082.9 567.7L3082.9 263.6L2990.9 263.6L2990.9 200L3082.9 200Z'];
  const css = '.lv-lock{display:block;overflow:visible}.lv-lock.run .c{animation:lvHop 1.4s ease-in-out infinite}' + WORD.map((d, i) => `.lv-lock.run .c${i + 1}{animation-delay:${i * 80}ms}`).join('') + '@keyframes lvHop{0%,36%,to{transform:none}14%{transform:translateY(-130px)}26%{transform:translateY(24px)}}@media (prefers-reduced-motion:reduce){.lv-lock.run .c{animation:none}}';
  const put = doc => { const d = doc || document; try { if (!d.getElementById('lvMarkCss')) { const s = d.createElement('style'); s.id = 'lvMarkCss'; s.textContent = css; d.head.appendChild(s); } } catch (e) {} };
  L.lockup = (w, run, doc) => { put(doc); const n = w || 240; return `<svg class="lv-lock${run ? ' run' : ''}" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${VW} 700" width="${n}" height="${Math.round(n * 70000 / VW) / 100}" aria-hidden="true" focusable="false">${WORD.map((d, i) => `<path class="c c${i + 1}" fill="${i < 3 ? GRN : INK}" fill-rule="evenodd" d="${d}"/>`).join('')}</svg>`; };
  L.markIcon = () => 'data:image/svg+xml,' + encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 3900 3900"><rect width="3900" height="3900" rx="860" fill="#fff"/><g fill-rule="evenodd" transform="translate(301.5 1600)"><path fill="${GRN}" d="${WORD.slice(0, 3).join('')}"/><path fill="${INK}" d="${WORD.slice(3).join('')}"/></g></svg>`);
})();
// ── 처리하는 동안(삭제·옮기기·복사·넣기·만들기) 진행 창(%)을 띄우고 다른 일을 막음. 틀 안에서 불러도 맨 바깥 창이 띄움
//   LVShare.busy('파일 삭제', async step => { step(done, total, 글); … })  돌려주는 값과 오류는 그대로 · 끝나면(오류여도) 반드시 닫힘
//   step.part(a, b) = 전체의 a~b(0~1)만 쓰는 step · 하는 중에 또 부르면 같은 창을 이어서 씀
(() => {
  const L = window.LVShare; let B = null; const HIDE = 160, STUCK = 60000;   // HIDE: 금방 끝나는 일은 창을 보이지 않음 (누르는 것은 바로 막힘)
  const up = () => { try { const p = window.parent; if (p !== window && p.LVShare && p.LVShare.busy) return p.LVShare; } catch (e) {} return null; };
  const css = `#lvBusy{box-sizing:border-box;width:280px;padding:30px 30px 24px;border:1px solid #d8d8d8;border-radius:8px;background:#fff;color:#1f1f1f;font-family:inherit;text-align:center;cursor:progress;outline:none}#lvBusy::backdrop{background:rgba(0,0,0,.28);cursor:progress}#lvBusy.q{opacity:0}#lvBusy.q::backdrop{background:none}
#lvBusy .bh .lv-lock{margin:0 auto 18px}#lvBusy .bh span{display:block;font-size:15px;line-height:20px;font-weight:600;font-variant-numeric:tabular-nums}#lvBusy .bar{height:6px;margin-top:12px;border-radius:3px;overflow:hidden;background:#e6e6e6}#lvBusy .bar i{display:block;width:0;height:100%;border-radius:3px;background:#1f6b3a;transition:width .12s linear}#lvBusy .bh b,#lvBusy p{position:absolute;left:0;top:0;width:1px;height:1px;margin:0;overflow:hidden;clip-path:inset(50%);white-space:nowrap}#lvBusy .bx{margin-top:14px}#lvBusy .bx[hidden]{display:none}#lvBusy .bx button{padding:7px 14px;border:1px solid #d8d8d8;border-radius:6px;background:#fff;font:inherit;font-size:13.5px;cursor:pointer}`;
  const paint = () => { if (!B) return; const t = Date.now(), dt = (t - B.at) / 1000, v = Math.min(.995, B.p + (B.nx - B.p) * .9 * (1 - Math.exp(-dt / 4)));   // 한 단계가 길면 그 단계 안에서 조금씩 (다음 단계는 넘지 않음)
    B.v = Math.max(B.v, B.p >= 1 ? 1 : v); const n = Math.floor(B.v * 100), d = B.el; d.querySelector('.bh b').textContent = B.title; d.querySelector('.bh span').textContent = n + '%'; d.querySelector('.bar i').style.width = (B.v * 100).toFixed(1) + '%'; d.querySelector('p').textContent = B.text; d.setAttribute('aria-valuenow', n);
    if (d.classList.contains('q') && t - B.t0 > HIDE) d.classList.remove('q'); d.querySelector('.bx').hidden = t - B.at < STUCK; };
  const open = title => { const d = document.createElement('dialog'); d.id = 'lvBusy'; d.className = 'q'; d.tabIndex = -1; d.setAttribute('role', 'progressbar'); d.setAttribute('aria-label', title); d.setAttribute('aria-valuemin', 0); d.setAttribute('aria-valuemax', 100);
    d.innerHTML = '<div class="bh">' + L.lockup(190, true) + '<b></b><span></span><div class="bar"><i></i></div></div><p></p><div class="bx" hidden><button type="button">기다리지 않고 닫기</button></div>'; if (!document.getElementById('lvBusyCss')) { const s = document.createElement('style'); s.id = 'lvBusyCss'; s.textContent = css; document.head.appendChild(s); }
    B = { el: d, title, text: '', p: 0, nx: .5, v: 0, t0: Date.now(), at: Date.now(), n: 0 }; const b = B; d.addEventListener('cancel', e => e.preventDefault()); d.addEventListener('close', () => { if (B === b) d.showModal(); }); d.querySelector('.bx button').onclick = () => { if (B === b) shut(); };
    document.body.appendChild(d); d.showModal(); d.focus(); paint(); b.tm = setInterval(paint, 90); };
  const shut = () => { const b = B; if (!b) return; B = null; clearInterval(b.tm); b.el.close(); b.el.remove(); };
  const mk = (b, lo, hi) => { const s = (k, n, text) => { if (B !== b) return; const f = x => lo + (hi - lo) * Math.max(0, Math.min(1, x)); n = Math.max(1, n || 1); const p = f(k / n); if (text !== undefined) b.text = String(text || ''); b.nx = Math.max(p, f((k + 1) / n)); if (p > b.p || !b.moved) { b.p = Math.max(b.p, p); } b.moved = true; b.at = Date.now(); paint(); };
    s.part = (a, z) => mk(b, lo + (hi - lo) * a, lo + (hi - lo) * z); s.title = t => { if (B === b) { b.title = t; paint(); } }; return s; };
  const mute = () => { const s = () => {}; s.part = () => s; s.title = s; return s; };   // 뒤에서 읽는 창(사람이 보지 않음)에서는 창을 띄우지 않음
  L.busy = async (title, fn) => { if (window.__lvWorker) return fn(mute()); const q = up(); if (q) { const a = document.activeElement; try { return await q.busy(title, fn); } finally { try { window.focus(); if (a && a.isConnected && a !== document.body) a.focus({ preventScroll: true }); } catch (e) {} } } const top = !B; if (top) open(title); const b = B; b.n++; const st = top ? mk(b, 0, 1) : mk(b, b.p, b.nx); try { return await fn(st); } finally { if (!--b.n && B === b) shut(); } };
  L.busyOn = () => { if (window.__lvWorker) return false; const q = up(); return q ? q.busyOn() : !!B; };
  // 처리하는 동안 글쇠·놓기·붙여넣기도 막음 (맨 바깥 창에 듣는 글쇠 기능이 돌지 않게, 놓은 파일로 화면이 넘어가지 않게)
  const stop = e => { if (!L.busyOn() || e.target.closest && e.target.closest(e.type.startsWith('key') ? '#lvBusy .bx, dialog[open]:not(#lvBusy)' : 'dialog[open]:not(#lvBusy)')) return; e.preventDefault(); e.stopImmediatePropagation(); if (e.dataTransfer && e.type === 'dragover') e.dataTransfer.dropEffect = 'none'; };
  for (const k of ['keydown', 'keypress', 'keyup', 'dragenter', 'dragover', 'drop', 'paste', 'copy', 'cut', 'contextmenu']) window.addEventListener(k, stop, true);
  window.addEventListener('beforeunload', e => { if (B && !B.el.classList.contains('q')) { e.preventDefault(); e.returnValue = ''; } });
  // ── 끌어서 여러 개 고르기 (탐색기처럼): 줄의 이름이 아닌 자리나 빈 곳을 누르고 끌면 네모에 닿은 것을 고름. Ctrl·Shift 를 누르고 끌면 고른 것에 더함
  //   o = { box: 스크롤 상자, row: 고를 줄, free(e, 상자): 여기서 시작해도 되나, start(), pick(닿은 줄들, 더하기), end() }
  L.rubber = o => { let d = null, at = 0;
    const calc = () => { const { b } = d, r = b.getBoundingClientRect(), L0 = r.left + b.clientLeft, T0 = r.top + b.clientTop, x1 = d.x - L0 + d.sx, y1 = d.y - T0 + d.sy, x2 = Math.max(L0, Math.min(L0 + b.clientWidth, d.cx)) - L0 + b.scrollLeft, y2 = Math.max(T0, Math.min(T0 + b.clientHeight, d.cy)) - T0 + b.scrollTop;
      const l = Math.min(x1, x2), t = Math.min(y1, y2), w = Math.abs(x2 - x1), h = Math.abs(y2 - y1), sl = l - b.scrollLeft + L0, st = t - b.scrollTop + T0, cl = Math.max(sl, L0), ct = Math.max(st, T0); Object.assign(d.el.style, { left: cl + 'px', top: ct + 'px', width: Math.max(0, Math.min(sl + w, L0 + b.clientWidth) - cl) + 'px', height: Math.max(0, Math.min(st + h, T0 + b.clientHeight) - ct) + 'px' });
      const hit = [...b.querySelectorAll(o.row)].filter(x => { const q = x.getBoundingClientRect(), ql = q.left - L0 + b.scrollLeft, qt = q.top - T0 + b.scrollTop; return ql < l + w && ql + q.width > l && qt < t + h && qt + q.height > t; }); o.pick(hit, d.add); };
    const tick = () => { if (!d || !d.on) return; const r = d.b.getBoundingClientRect(), g = 26, v = d.cy > r.bottom - g ? (d.cy - r.bottom + g) / 2 : d.cy < r.top + g ? (d.cy - r.top - g) / 2 : 0; if (v) d.b.scrollTop += Math.max(-22, Math.min(22, v)); calc(); d.raf = requestAnimationFrame(tick); };
    const off = ok => { const q = d; d = null; if (!q || !q.on) return; cancelAnimationFrame(q.raf); q.el.remove(); document.documentElement.classList.remove('lv-rub'); if (ok) at = Date.now(); o.end(ok); };
    if (!document.getElementById('lvRubCss')) { const s = document.createElement('style'); s.id = 'lvRubCss'; s.textContent = '.lv-rubber{position:fixed;z-index:8000;border:1px solid #1f6b3a;background:rgba(31,107,58,.1);pointer-events:none}.lv-rub,.lv-rub *{user-select:none!important;cursor:default!important}'; document.head.appendChild(s); }
    document.addEventListener('mousedown', e => { off(false); if (e.button !== 0 || !e.target.closest || L.busyOn()) return; const b = e.target.closest(o.box); if (!b) return; const r = b.getBoundingClientRect(); if (e.clientX >= r.left + b.clientLeft + b.clientWidth || e.clientY >= r.top + b.clientTop + b.clientHeight || !o.free(e, b)) return;   // 스크롤 막대는 뺌
      d = { b, x: e.clientX, y: e.clientY, cx: e.clientX, cy: e.clientY, sx: b.scrollLeft, sy: b.scrollTop, add: e.ctrlKey || e.metaKey || e.shiftKey, on: false }; });
    document.addEventListener('mousemove', e => { if (!d) return; if (!(e.buttons & 1)) { off(true); return; } d.cx = e.clientX; d.cy = e.clientY; if (d.on || Math.abs(d.cx - d.x) + Math.abs(d.cy - d.y) < 6) return;
      d.on = true; d.el = document.createElement('div'); d.el.className = 'lv-rubber'; document.body.appendChild(d.el); document.documentElement.classList.add('lv-rub'); try { getSelection().removeAllRanges(); } catch (x) {} o.start(d.add); tick(); });
    document.addEventListener('mouseup', () => { if (d && d.on) calc(); off(true); }, true); window.addEventListener('blur', () => off(true));
    window.addEventListener('click', e => { if (at && Date.now() - at < 60) { e.preventDefault(); e.stopImmediatePropagation(); } at = 0; }, true); };   // 끌고 난 뒤의 누름은 누름으로 치지 않음
})();
