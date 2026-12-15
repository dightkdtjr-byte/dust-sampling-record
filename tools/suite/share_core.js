// LABVAULT 공유 폴더 공통 코드 (tools/suite/공유폴더.md). LABVAULT 처음 화면·시험기록부(·성적서)가 같이 씀 → window.LVShare
// 폴더 연결(FileSystemDirectoryHandle)은 IndexedDB 'suite-share' / 'h' / 'dir' 에 기억 (통합 화면 틀 안 프로그램도 같은 출처라 같이 봄)
(function () {
  if (window.LVShare) return;
  const DBN = 'suite-share', WHO = 'suite-share-who', P = '_프로그램용';
  const db = () => new Promise((ok, no) => { const r = indexedDB.open(DBN, 1); r.onupgradeneeded = () => r.result.createObjectStore('h'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
  async function getDir() { try { const d = await db(); return await new Promise(ok => { const q = d.transaction('h').objectStore('h').get('dir'); q.onsuccess = () => ok(q.result || null); q.onerror = () => ok(null); }); } catch (e) { return null; } }
  async function putDir(h) { try { const d = await db(); await new Promise(ok => { const tx = d.transaction('h', 'readwrite'); tx.objectStore('h').put(h, 'dir'); tx.oncomplete = ok; tx.onerror = ok; }); } catch (e) {} }
  const supported = () => !!(window.indexedDB && (window.showDirectoryPicker || window.__lvTestDir));
  async function perm(h, ask) {   // 'granted' | 'prompt' | 'denied'
    if (!h) return 'denied';
    if (typeof h.queryPermission !== 'function') return 'granted';   // 시험용 폴더(OPFS)
    try { let p = await h.queryPermission({ mode: 'readwrite' }); if (p !== 'granted' && ask) p = await h.requestPermission({ mode: 'readwrite' }); return p; } catch (e) { return 'denied'; }
  }
  async function state() {   // none · ok · prompt · bad · nosupport
    if (!supported()) return { st: 'nosupport', dir: null };
    const h = await getDir(); if (!h) return { st: 'none', dir: null };
    const p = await perm(h, false); return { st: p === 'granted' ? 'ok' : p === 'prompt' ? 'prompt' : 'bad', dir: h };
  }
  async function pick() {   // 단추 누를 때만 (브라우저 규칙)
    const h = window.__lvTestDir ? await window.__lvTestDir() : await window.showDirectoryPicker({ id: 'labvault-share', mode: 'readwrite' });
    await putDir(h); await readme(h); return h;
  }
  async function ready(ask) {   // 쓸 수 있는 폴더 또는 null. ask: 허락 창을 띄워도 됨 (단추 누른 뒤)
    const h = await getDir(); if (!h) return null;
    return (await perm(h, ask)) === 'granted' ? h : null;
  }
  const who = () => { try { return (localStorage.getItem(WHO) || '').trim(); } catch (e) { return ''; } };
  const setWho = n => { try { localStorage.setItem(WHO, String(n || '').trim()); } catch (e) {} };
  // 윈도 파일 이름: 못 쓰는 글자 → _, 끝의 점·띄어쓰기 지움, 너무 길면 자름
  const safe = s => String(s ?? '').replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '').slice(0, 80) || '_';
  async function sub(h, parts, create = true) { let d = h; for (const p of parts) d = await d.getDirectoryHandle(safe(p), { create }); return d; }
  async function write(h, parts, name, data) {   // data: string | Blob | Uint8Array
    const d = await sub(h, parts, true), f = await d.getFileHandle(safe(name), { create: true }), w = await f.createWritable();
    await w.write(data instanceof Blob || typeof data === 'string' ? data : new Blob([data])); await w.close();
  }
  async function readText(h, parts, name) { try { const d = await sub(h, parts, false); return await (await (await d.getFileHandle(safe(name))).getFile()).text(); } catch (e) { return null; } }
  async function readJSON(h, parts, name) { const t = await readText(h, parts, name); if (t == null) return null; try { return JSON.parse(t); } catch (e) { return null; } }
  async function list(h, parts) {   // [{name, kind, handle}] (없으면 [])
    const out = []; try { const d = await sub(h, parts, false); for await (const [name, x] of d.entries()) out.push({ name, kind: x.kind, handle: x }); } catch (e) {}
    return out.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  }
  async function remove(h, parts, name) { try { const d = await sub(h, parts, false); await d.removeEntry(safe(name)); return true; } catch (e) { return false; } }
  // 측정 건 폴더: 측정\2026\12월\2026-12-14 사업장 배출구
  function jobPath(date, site, stack) {
    const d = /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) ? date : new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
    return ['측정', d.slice(0, 4), Number(d.slice(5, 7)) + '월', safe([d, site, stack].filter(x => String(x || '').trim()).join(' '))];
  }
  async function jobs(h) {   // 측정 건 목록: [{path, name, meta(측정.json 머리), lock}]
    const out = [];
    for (const y of (await list(h, ['측정'])).filter(x => x.kind === 'directory' && /^\d{4}$/.test(x.name)))
      for (const m of (await list(h, ['측정', y.name])).filter(x => x.kind === 'directory'))
        for (const j of (await list(h, ['측정', y.name, m.name])).filter(x => x.kind === 'directory')) {
          const path = ['측정', y.name, m.name, j.name];
          const meta = await readJSON(h, [...path, P], '측정.json'); if (!meta) continue;
          out.push({ path, name: j.name, meta: { saved: meta.saved, who: meta.who, version: meta.version, app: meta.app, head: meta.head || {} }, lock: await readJSON(h, [...path, P], '편집중.json') });
        }
    return out.sort((a, b) => String(b.meta.head.date || b.name).localeCompare(String(a.meta.head.date || a.name)) || String(b.meta.saved).localeCompare(String(a.meta.saved)));
  }
  const LOCK_MS = 8 * 3600e3;
  const lockedBy = lock => { const me = who(); if (!lock || !lock.who || lock.who === me) return null; const t = Date.parse(lock.at); return Number.isFinite(t) && Date.now() - t < LOCK_MS ? lock : null; };
  async function mark(h, path, what) {   // 편집 중 + 내 기록 (사람마다 파일 하나)
    const me = who() || '이름 없음', at = new Date().toISOString();
    await write(h, [...path, P], '편집중.json', JSON.stringify({ who: me, at }, null, 1));
    const log = (await readJSON(h, [...path, P], `기록_${safe(me)}.json`)) || [];
    log.push({ at, what }); await write(h, [...path, P], `기록_${safe(me)}.json`, JSON.stringify(log.slice(-200), null, 1));
  }
  async function readme(h) {
    try { await sub(h, ['스택파일럿'], true); } catch (e) {}
    if (await readText(h, [], '읽어보기.txt')) return;
    await write(h, [], '읽어보기.txt', '﻿' + [
      'LABVAULT 공유 폴더', '',
      '스택파일럿\\   스택파일럿에서 뽑은 엑셀을 두는 곳. LABVAULT 「공유 폴더」 창에 끌어 놓으면 여기에 넣고 시험기록부가 바로 읽습니다.', '',
      '측정\\연도\\월\\「채취일 사업장 배출구」 폴더가 측정 건 하나입니다.',
      '  측정정보.txt   사업장·배출구·날짜·담당·저장한 사람·기록부 목록',
      '  시험기록부\\    완성된 시험기록부 엑셀 (그대로 열림)',
      '  스택파일럿\\    넣은 스택파일럿 엑셀 원본',
      '  성적서\\        발행한 성적서',
      '사업장\\「사업장명」\\허가증\\   허가증 원본', '',
      '_프로그램용 폴더는 프로그램이 다시 열 때 쓰는 값입니다. 지우거나 고치지 마세요.',
      '같은 측정 건을 두 사람이 동시에 저장하면 나중에 저장한 것이 남습니다. 프로그램의 「편집 중」 표시를 보세요.'].join('\r\n'));
  }

  // ── 폴더 창 (맥 Finder 모양): LVShare.browse(el, { start, onRead(files), onJob(path), onClose, toast })
  //   왼쪽 즐겨찾기·최근 측정, 아이콘/목록 보기, 두 번 눌러 열기, 끌어 놓으면 이 폴더에 넣음
  //   「스택파일럿」 폴더(또는 맨 위)에 엑셀을 놓으면 「스택파일럿」에 넣고 바로 onRead → 시험기록부가 읽음
  const HIDE = n => n === P || n === '_연결시험' || /^~\$|^\./.test(n) || /^(desktop\.ini|thumbs\.db)$/i.test(n);
  const ext = n => ((String(n).match(/\.([^.]+)$/) || [])[1] || '').toLowerCase();
  const isXL = n => /^(xlsx|xlsm)$/.test(ext(n));
  const E = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const VIEW = 'lvfs-view';
  function icon(it, big) {
    const s = big ? 56 : 18;
    if (it.kind === 'directory') {
      const sp = it.name === '스택파일럿' && it.top, ms = it.name === '측정' && it.top, sa = it.name === '사업장' && it.top;
      const g = sp ? '<path d="M24 31v10m-5-5 5 5 5-5M17 45h14" stroke="#2f6fb8" stroke-width="2.6" fill="none" stroke-linecap="round" stroke-linejoin="round"/>'
        : ms ? '<path d="M18 44h12M18 38h12M18 32h7" stroke="#2f6fb8" stroke-width="2.6" stroke-linecap="round"/>'
        : sa ? '<path d="M17 45V34l7-5 7 5v11M22 45v-6h4v6" stroke="#2f6fb8" stroke-width="2.4" fill="none" stroke-linejoin="round"/>' : '';
      return `<svg class="ic" width="${s}" height="${s}" viewBox="0 0 48 48" aria-hidden="true"><path d="M3 11a3 3 0 0 1 3-3h12l4 4h20a3 3 0 0 1 3 3v3H3z" fill="#5fa6ea"/><path d="M3 16h42v23a3 3 0 0 1-3 3H6a3 3 0 0 1-3-3z" fill="#8ec6f7"/><path d="M3 16h42v2H3z" fill="#7ab9f2"/>${g}</svg>`;
    }
    const x = ext(it.name), lab = isXL(it.name) || x === 'xls' ? ['XLSX', '#1e7b46'] : x === 'pdf' ? ['PDF', '#d4453a'] : x === 'txt' ? ['TXT', '#7d7d84'] : /^(png|jpe?g|gif|webp|heic)$/.test(x) ? ['IMG', '#8a5cc7'] : [(x || '?').slice(0, 4).toUpperCase(), '#7d7d84'];
    return `<svg class="ic" width="${s}" height="${s}" viewBox="0 0 48 48" aria-hidden="true"><path d="M10 3h19l11 11v29a2 2 0 0 1-2 2H10a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z" fill="#fff" stroke="#c9c9cf"/><path d="M29 3v9a2 2 0 0 0 2 2h9" fill="#ececf0" stroke="#c9c9cf"/>${x === 'txt' ? '<path d="M14 22h20M14 27h20M14 32h14" stroke="#b8b8bf" stroke-width="2"/>' : ''}<rect x="5" y="34" width="${lab[0].length > 3 ? 30 : 25}" height="10" rx="2" fill="${lab[1]}"/><text x="${lab[0].length > 3 ? 20 : 17.5}" y="41.6" text-anchor="middle" font-size="7.4" font-weight="700" fill="#fff" font-family="-apple-system,Segoe UI,sans-serif">${lab[0]}</text></svg>`;
  }
  const SIDE_IC = { root: '<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><path d="M2 7.5 8 2.5l6 5V14H10v-4H6v4H2z" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/></svg>',
    tray: '<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><path d="M2 9.5h3.5l1 2h3l1-2H14V14H2zM8 2v6.5M5.5 6 8 8.5 10.5 6" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round" stroke-linecap="round"/></svg>',
    doc: '<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><path d="M3.5 1.5h6l3 3v10h-9zM5.5 8h5M5.5 11h5" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/></svg>',
    bld: '<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><path d="M2.5 14.5V3.5h7v11M9.5 7.5h4v7M1.5 14.5h13M5 6h2M5 9h2M5 12h2M11.5 10h0.01" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round" stroke-linecap="round"/></svg>',
    clock: '<svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><circle cx="8" cy="8" r="6.2" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M8 4.5V8l2.4 1.6" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg>' };
  const CSS = `
.lvfs{--fs-bg:#fff;--fs-side:rgba(236,236,241,.92);--fs-bar:#f6f6f8;--fs-line:#e1e1e6;--fs-ink:#1d1d1f;--fs-soft:#86868b;--fs-acc:#0a66d8;--fs-sel:#dcdce1;
  font:13px/1.35 -apple-system,BlinkMacSystemFont,"Apple SD Gothic Neo","Pretendard","Malgun Gothic","Segoe UI",sans-serif;color:var(--fs-ink);background:var(--fs-bg);
  border-radius:12px;box-shadow:0 0 0 .5px rgba(0,0,0,.22),0 24px 70px rgba(0,0,0,.30);overflow:hidden;position:relative;text-align:left;
  display:grid;grid-template-columns:200px minmax(0,1fr);grid-template-rows:52px minmax(0,1fr) 30px;grid-template-areas:"side top" "side main" "side path";height:min(76vh,640px);min-height:380px}
.lvfs *{box-sizing:border-box}
.lvfs button{font:inherit;color:inherit;cursor:pointer}
.lvfs .fs-side{grid-area:side;background:var(--fs-side);border-right:1px solid var(--fs-line);padding:14px 10px;overflow:auto;-webkit-backdrop-filter:blur(20px);backdrop-filter:blur(20px)}
.lvfs .fs-lights{display:flex;gap:8px;padding:2px 6px 16px}
.lvfs .fs-lights i,.lvfs .fs-lights button{width:12px;height:12px;border-radius:50%;border:0;padding:0;display:block;box-shadow:inset 0 0 0 .5px rgba(0,0,0,.18)}
.lvfs .fs-lights .r{background:#ff5f57}.lvfs .fs-lights .y{background:#febc2e}.lvfs .fs-lights .g{background:#28c840}
.lvfs .fs-lights button.r:hover,.lvfs .fs-lights button.r:focus-visible{outline:2px solid rgba(255,95,87,.35);outline-offset:1px}
.lvfs .fs-sh{font-size:11px;font-weight:600;color:var(--fs-soft);padding:12px 8px 4px}
.lvfs .fs-si{display:flex;align-items:center;gap:8px;width:100%;border:0;background:none;padding:5px 8px;border-radius:6px;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.lvfs .fs-si svg{flex:none;color:var(--fs-acc)}
.lvfs .fs-si span{overflow:hidden;text-overflow:ellipsis;flex:1}
.lvfs .fs-si:hover{background:rgba(0,0,0,.05)}
.lvfs .fs-si[aria-current="true"]{background:rgba(0,0,0,.09);font-weight:600}
.lvfs .fs-si b{flex:none;font-size:11px;background:var(--fs-acc);color:#fff;border-radius:9px;padding:0 6px;line-height:17px;font-weight:600}
.lvfs .fs-top{grid-area:top;display:flex;align-items:center;gap:6px;padding:0 12px;background:var(--fs-bar);border-bottom:1px solid var(--fs-line);min-width:0}
.lvfs .fs-nav{width:28px;height:28px;border:0;background:none;border-radius:6px;display:grid;place-items:center;color:#55555b}
.lvfs .fs-nav:hover:not(:disabled){background:rgba(0,0,0,.06)}.lvfs .fs-nav:disabled{opacity:.3;cursor:default}
.lvfs .fs-title{font-weight:700;font-size:14px;margin-left:4px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0;flex:1}
.lvfs .fs-tb{border:1px solid #d2d2d7;background:#fff;border-radius:7px;padding:4px 11px;font-size:12.5px;white-space:nowrap;box-shadow:0 .5px 1px rgba(0,0,0,.06)}
.lvfs .fs-tb:hover{background:#f2f2f4}.lvfs .fs-tb.pri{background:var(--fs-acc);border-color:var(--fs-acc);color:#fff;font-weight:600}.lvfs .fs-tb.pri:hover{background:#0858bd}
.lvfs .fs-tb:disabled{opacity:.45;cursor:default}
.lvfs .fs-seg{display:flex;border:1px solid #d2d2d7;border-radius:7px;overflow:hidden;background:#fff;flex:none}
.lvfs .fs-seg button{border:0;background:none;width:30px;height:24px;display:grid;place-items:center;color:#55555b}
.lvfs .fs-seg button[aria-pressed="true"]{background:#e3e3e8;color:#1d1d1f}
.lvfs .fs-main{grid-area:main;overflow:auto;position:relative;outline:none}
.lvfs .fs-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(104px,1fr));gap:4px 6px;padding:16px;align-content:start}
.lvfs .fs-it{border:0;background:none;display:flex;flex-direction:column;align-items:center;gap:4px;padding:6px 2px;border-radius:8px;min-width:0}
.lvfs .fs-it .ic{padding:3px;border-radius:7px}
.lvfs .fs-it .nm{font-size:12px;line-height:1.3;text-align:center;padding:1px 5px;border-radius:4px;max-width:100%;overflow-wrap:anywhere;word-break:normal;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.lvfs .fs-it[aria-pressed="true"] .ic{background:var(--fs-sel)}.lvfs .fs-it[aria-pressed="true"] .nm{background:var(--fs-acc);color:#fff}
.lvfs .fs-it:focus-visible{outline:2px solid var(--fs-acc);outline-offset:-2px}
.lvfs .fs-it .tag{font-size:10.5px;color:#b26b00;font-weight:600}
.lvfs .fs-list{width:100%;border-collapse:collapse;font-size:12.5px}
.lvfs .fs-list th{position:sticky;top:0;background:var(--fs-bg);text-align:left;font-weight:500;color:var(--fs-soft);font-size:11.5px;padding:6px 10px;border-bottom:1px solid var(--fs-line)}
.lvfs .fs-list td{padding:3px 10px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:0}
.lvfs .fs-list tbody tr:nth-child(even){background:#f5f5f7}
.lvfs .fs-list .fs-it{flex-direction:row;padding:0;gap:7px;width:100%;justify-content:flex-start;border-radius:0}
.lvfs .fs-list .fs-it .nm{text-align:left;-webkit-line-clamp:1;padding:0;background:none!important;color:inherit!important}
.lvfs .fs-list .fs-it .ic{padding:0;background:none!important}
.lvfs .fs-list tr.sel,.lvfs .fs-list tr.sel:nth-child(even){background:var(--fs-acc);color:#fff}.lvfs .fs-list tr.sel td{color:#fff}
.lvfs .fs-list td.s{color:var(--fs-soft)}
.lvfs .fs-empty{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;color:var(--fs-soft);text-align:center;padding:20px}
.lvfs .fs-empty b{color:var(--fs-ink);font-size:14px}
.lvfs .fs-hint{margin:0 16px 14px;padding:9px 12px;border:1px dashed #b9c7da;border-radius:9px;color:#4a5b70;background:#f5f8fc;font-size:12px}
.lvfs .fs-path{grid-area:path;display:flex;align-items:center;gap:2px;padding:0 10px;border-top:1px solid var(--fs-line);background:var(--fs-bar);font-size:11.5px;color:#55555b;min-width:0;overflow:hidden;white-space:nowrap}
.lvfs .fs-path button{border:0;background:none;padding:2px 4px;border-radius:4px;display:flex;align-items:center;gap:4px}
.lvfs .fs-path button:hover{background:rgba(0,0,0,.06)}
.lvfs .fs-path .sep{color:#b0b0b5}.lvfs .fs-path .cnt{margin-left:auto;padding-left:10px;color:var(--fs-soft)}
.lvfs.drag .fs-main::after{content:attr(data-drop);position:absolute;inset:8px;border:3px solid var(--fs-acc);border-radius:10px;background:rgba(10,102,216,.07);display:flex;align-items:center;justify-content:center;font-weight:700;color:var(--fs-acc);font-size:14px;text-align:center;padding:20px;pointer-events:none}
.lvfs .fs-busy{position:absolute;right:12px;bottom:8px;background:rgba(29,29,31,.86);color:#fff;border-radius:8px;padding:7px 12px;font-size:12px}
@media (max-width:700px){.lvfs{grid-template-columns:minmax(0,1fr);grid-template-rows:auto auto minmax(0,1fr) 30px;grid-template-areas:"top" "side" "main" "path";height:min(82vh,720px)}
  .lvfs .fs-side{display:flex;gap:4px;padding:6px 8px;overflow-x:auto;border-right:0;border-bottom:1px solid var(--fs-line)}
  .lvfs .fs-side .fs-lights,.lvfs .fs-side .fs-sh{display:none}.lvfs .fs-si{width:auto;flex:none}
  .lvfs .fs-top{flex-wrap:wrap;padding:8px 10px;gap:6px}.lvfs .fs-title{flex-basis:calc(100% - 80px)}
  .lvfs .fs-grid{grid-template-columns:repeat(auto-fill,minmax(88px,1fr));padding:12px}}`;
  function browse(el, opt = {}) {
    if (el.__lvfs) { const S = el.__lvfs; S.opt = opt; S.path = opt.start || S.path; S.sel.clear(); S.items = []; draw(S); return S.api; }
    if (!document.getElementById('lvfs-css')) { const st = document.createElement('style'); st.id = 'lvfs-css'; st.textContent = CSS; document.head.appendChild(st); }
    let view = 'grid'; try { view = localStorage.getItem(VIEW) === 'list' ? 'list' : 'grid'; } catch (e) {}
    const S = { el, opt, path: opt.start || [], back: [], fwd: [], sel: new Set(), items: [], view, last: -1, recent: null, st: 'none', h: null, inbox: 0 };
    el.__lvfs = S; el.classList.add('lvfs'); el.setAttribute('role', 'region'); el.setAttribute('aria-label', '공유 폴더');
    const say = m => (S.opt.toast || (t => console.log(t)))(m);
    S.go = (p, push = true) => { if (push) { S.back.push(S.path); S.fwd = []; } S.path = p; S.sel.clear(); S.items = []; S.last = -1; return draw(S); };
    S.say = say;
    el.addEventListener('click', e => onClick(S, e));
    el.addEventListener('dblclick', e => { const t = e.target.closest('[data-fs-i]'); if (t) openItems(S, [S.items[+t.dataset.fsI]]); });
    el.addEventListener('keydown', e => onKey(S, e));
    el.addEventListener('change', e => { if (e.target.matches('.fs-up')) { const fs = [...e.target.files]; e.target.value = ''; drop(S, fs); } });
    let dn = 0;
    el.addEventListener('dragenter', e => { if (![...(e.dataTransfer?.types || [])].includes('Files')) return; e.preventDefault(); dn++; el.classList.add('drag'); });
    el.addEventListener('dragover', e => { if (![...(e.dataTransfer?.types || [])].includes('Files')) return; e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; });
    el.addEventListener('dragleave', () => { if (--dn <= 0) { dn = 0; el.classList.remove('drag'); } });
    el.addEventListener('drop', e => { e.preventDefault(); dn = 0; el.classList.remove('drag'); const fs = [...(e.dataTransfer?.files || [])]; if (fs.length) drop(S, fs); });
    S.api = { go: p => S.go(p), refresh: () => { S.recent = null; return draw(S); }, drop: fs => drop(S, fs), state: () => ({ path: S.path.slice(), sel: [...S.sel], view: S.view, items: S.items.map(x => x.name) }) };
    draw(S); return S.api;
  }
  const inSP = p => p[p.length - 1] === '스택파일럿';
  const inJob = p => p[0] === '측정' && p.length >= 4 ? p.slice(0, 4) : null;
  const ord = (S, a, b) => {
    if (a.kind !== b.kind) return a.kind === 'directory' ? -1 : 1;
    if (!S.path.length) { const k = n => ['스택파일럿', '측정', '사업장'].indexOf(n); const x = k(a.name), y = k(b.name); if (x !== y) return (x < 0 ? 9 : x) - (y < 0 ? 9 : y); }
    if (S.path[0] === '측정' && a.kind === 'directory') return b.name.localeCompare(a.name, 'ko', { numeric: true });
    return a.name.localeCompare(b.name, 'ko', { numeric: true });
  };
  async function recentJobs(h) {
    const out = [];
    for (const y of (await list(h, ['측정'])).filter(x => x.kind === 'directory').sort((a, b) => b.name.localeCompare(a.name, 'ko', { numeric: true })))
      for (const m of (await list(h, ['측정', y.name])).filter(x => x.kind === 'directory').sort((a, b) => b.name.localeCompare(a.name, 'ko', { numeric: true }))) {
        for (const j of (await list(h, ['측정', y.name, m.name])).filter(x => x.kind === 'directory').sort((a, b) => b.name.localeCompare(a.name, 'ko', { numeric: true }))) { out.push(['측정', y.name, m.name, j.name]); if (out.length >= 6) return out; }
      }
    return out;
  }
  const when = t => { if (!t) return ''; const d = new Date(t), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}. ${d.getMonth() + 1}. ${d.getDate()}. ${z(d.getHours())}:${z(d.getMinutes())}`; };
  const size = n => n == null ? '--' : n < 1024 ? n + ' B' : n < 1048576 ? (n / 1024).toFixed(n < 10240 ? 1 : 0) + ' KB' : (n / 1048576).toFixed(1) + ' MB';
  const kindName = it => it.kind === 'directory' ? '폴더' : isXL(it.name) ? 'Excel 통합 문서' : ext(it.name) === 'pdf' ? 'PDF 문서' : ext(it.name) === 'txt' ? '텍스트' : (ext(it.name).toUpperCase() || '파일');
  async function draw(S) {   // 폴더를 다시 읽고 그림 (늦게 끝난 앞 읽기는 버림)
    const my = S.seq = (S.seq || 0) + 1;
    const st = await state(), h = st.st === 'ok' ? st.dir : null;
    let items = [], inbox = 0, recent = S.recent;
    if (h) {
      let raw = []; try { raw = await list(h, S.path); } catch (e) {}
      items = raw.filter(x => !HIDE(x.name) && (x.kind === 'directory' || x.kind === 'file')).map(x => ({ ...x, top: !S.path.length }));
      await Promise.all(items.map(async it => { if (it.kind === 'file') try { const f = await it.handle.getFile(); it.size = f.size; it.mod = f.lastModified; } catch (e) {} }));
      items.sort((a, b) => ord(S, a, b));
      inbox = (await list(h, ['스택파일럿'])).filter(x => x.kind === 'file' && isXL(x.name) && !HIDE(x.name)).length;
      if (!recent) try { recent = await recentJobs(h); } catch (e) { recent = []; }
    }
    if (my !== S.seq) return;
    const keep = S.items.map((x, i) => S.sel.has(i) ? x.name : null).filter(Boolean);
    Object.assign(S, { st: st.st, h, items, inbox, recent: h ? recent : null });
    S.sel = new Set(items.map((x, i) => keep.includes(x.name) ? i : -1).filter(i => i >= 0));
    paint(S);
  }
  function paint(S, selOnly) {   // 읽어 둔 값으로 그리기만. selOnly: 고르기만 바뀜 → 칸은 그대로 두고 표시만 (두 번 누르기가 끊기지 않게)
    const el = S.el, h = S.h, st = { st: S.st };
    const lights = `<div class="fs-lights">${S.opt.onClose ? '<button type="button" class="r" data-fs-act="close" aria-label="닫기" title="닫기"></button>' : '<i class="r" aria-hidden="true"></i>'}<i class="y" aria-hidden="true"></i><i class="g" aria-hidden="true"></i></div>`;
    if (!h) {
      const msg = { none: ['공유 폴더를 아직 연결하지 않았습니다', '공유 폴더 연결'], prompt: ['브라우저를 새로 열어 다시 연결이 필요합니다', '다시 연결'], bad: ['폴더를 읽을 수 없습니다 (브리티 로그인·폴더 위치 확인)', '다른 폴더 고르기'], nosupport: ['이 브라우저는 폴더 연결을 못 합니다. Edge나 Chrome으로 여세요', ''] }[st.st] || ['', ''];
      el.innerHTML = `<nav class="fs-side">${lights}</nav><div class="fs-top"><span class="fs-title">공유 폴더</span></div><div class="fs-main"><div class="fs-empty">${icon({ kind: 'directory', name: '' }, true)}<b>${E(msg[0])}</b>${msg[1] ? `<button type="button" class="fs-tb pri" data-fs-act="${st.st === 'prompt' ? 'again' : 'connect'}">${E(msg[1])}</button>` : ''}</div></div><div class="fs-path"></div>`;
      return;
    }
    const items = S.items, inbox = S.inbox;
    const cur = S.path.join('/'), job = inJob(S.path), sp = inSP(S.path);
    const si = (p, ic, label, badge) => `<button type="button" class="fs-si" data-fs-go="${E(JSON.stringify(p))}" aria-current="${p.join('/') === cur}" title="${E(label)}">${SIDE_IC[ic]}<span>${E(label)}</span>${badge ? `<b>${badge}</b>` : ''}</button>`;
    const side = `${lights}<div class="fs-sh">즐겨찾기</div>${si([], 'root', h.name || 'LABVAULT')}${si(['스택파일럿'], 'tray', '스택파일럿', inbox)}${si(['측정'], 'doc', '측정')}${si(['사업장'], 'bld', '사업장')}
      ${S.recent.length ? `<div class="fs-sh">최근 측정</div>${S.recent.map(p => si(p, 'clock', p[3])).join('')}` : ''}`;
    const selIt = [...S.sel].map(i => items[i]).filter(Boolean), selXL = selIt.filter(x => x.kind === 'file' && isXL(x.name));
    const jobSel = S.path[0] === '측정' && S.path.length === 3 && selIt.length === 1 && selIt[0].kind === 'directory' ? [...S.path, selIt[0].name] : null;
    const acts = [];
    if (sp && S.opt.onRead) acts.push(selXL.length ? `<button type="button" class="fs-tb pri" data-fs-act="read">읽기 (${selXL.length})</button>` : items.some(x => x.kind === 'file' && isXL(x.name)) ? `<button type="button" class="fs-tb pri" data-fs-act="readall">엑셀 모두 읽기</button>` : '');
    if ((job || jobSel) && S.opt.onJob) acts.push(`<button type="button" class="fs-tb${sp ? '' : ' pri'}" data-fs-act="job">시험기록부에서 열기</button>`);
    if (selIt.length === 1 && selIt[0].kind === 'file') acts.push(`<button type="button" class="fs-tb" data-fs-act="open">${/^(pdf|txt|png|jpe?g|gif|webp)$/.test(ext(selIt[0].name)) ? '열기' : '내려받기'}</button>`);
    acts.push(`<label class="fs-tb" style="cursor:pointer">파일 넣기<input type="file" class="fs-up" multiple hidden></label>`);
    const title = S.path.length ? S.path[S.path.length - 1] : (h.name || 'LABVAULT');
    const top = `<button type="button" class="fs-nav" data-fs-act="back" aria-label="뒤로" ${S.back.length ? '' : 'disabled'}><svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true"><path d="M9 2 4 7l5 5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg></button><button type="button" class="fs-nav" data-fs-act="fwd" aria-label="앞으로" ${S.fwd.length ? '' : 'disabled'}><svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true"><path d="m5 2 5 5-5 5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg></button>
      <span class="fs-title">${E(title)}</span>${acts.join('')}
      <div class="fs-seg" role="group" aria-label="보기"><button type="button" data-fs-act="grid" aria-pressed="${S.view === 'grid'}" aria-label="아이콘으로 보기"><svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true"><path d="M1.5 1.5h4v4h-4zM8.5 1.5h4v4h-4zM1.5 8.5h4v4h-4zM8.5 8.5h4v4h-4z" fill="none" stroke="currentColor" stroke-width="1.3"/></svg></button><button type="button" data-fs-act="list" aria-pressed="${S.view === 'list'}" aria-label="목록으로 보기"><svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true"><path d="M1.5 3h11M1.5 7h11M1.5 11h11" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg></button></div>
      <button type="button" class="fs-nav" data-fs-act="refresh" aria-label="새로 고침" title="새로 고침"><svg width="15" height="15" viewBox="0 0 16 16" aria-hidden="true"><path d="M13.5 8A5.5 5.5 0 1 1 11.6 3.9M13.5 2.5v3.6H9.9" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg></button>`;
    const lock = it => it.kind === 'directory' && S.path[0] === '측정' && S.path.length === 3;
    const cell = (it, i) => `<button type="button" class="fs-it" data-fs-i="${i}" aria-pressed="${S.sel.has(i)}" title="${E(it.name)}">${icon(it, S.view === 'grid')}<span class="nm">${E(it.name).replace(/([-_ ])/g, '$1<wbr>').replace(/\.(?=[^.]+$)/, '<wbr>.')}</span></button>`;
    const hint = sp ? (S.opt.onRead ? '스택파일럿에서 뽑은 엑셀을 이 창에 끌어 놓으면 이 폴더에 넣고 바로 시험기록부가 읽습니다. 두 번 누르면 그 파일을 읽습니다.' : '')
      : !S.path.length ? '엑셀을 끌어 놓으면 「스택파일럿」에 넣고 바로 읽습니다. 다른 파일은 이 폴더에 넣습니다.'
      : job && S.path.length === 4 ? '이 측정 건 폴더입니다. 「시험기록부에서 열기」로 이어서 작업합니다.' : '';
    const body = !items.length ? `<div class="fs-empty">${icon({ kind: 'directory', name: '' }, true)}<b>비어 있음</b><span>${E(sp ? '스택파일럿 엑셀을 여기로 끌어 놓으세요' : '파일을 여기로 끌어 놓으면 이 폴더에 넣습니다')}</span></div>`
      : S.view === 'grid' ? `<div class="fs-grid" role="list">${items.map(cell).join('')}</div>${hint ? `<p class="fs-hint">${E(hint)}</p>` : ''}`
      : `<table class="fs-list"><thead><tr><th style="width:52%">이름</th><th style="width:22%">수정일</th><th style="width:10%">크기</th><th>종류</th></tr></thead><tbody>${items.map((it, i) => `<tr${S.sel.has(i) ? ' class="sel"' : ''}><td>${cell(it, i)}</td><td class="s">${E(when(it.mod))}</td><td class="s">${it.kind === 'file' ? size(it.size) : '--'}</td><td class="s">${kindName(it)}</td></tr>`).join('')}</tbody></table>${hint ? `<p class="fs-hint" style="margin-top:12px">${E(hint)}</p>` : ''}`;
    const crumbs = [[[], h.name || 'LABVAULT'], ...S.path.map((n, i) => [S.path.slice(0, i + 1), n])].map(([p, n], i) => `${i ? '<span class="sep">›</span>' : ''}<button type="button" data-fs-go="${E(JSON.stringify(p))}">${i === 0 ? SIDE_IC.root : ''}${E(n)}</button>`).join('');
    const dropMsg = sp || !S.path.length ? '여기에 놓으면 「스택파일럿」에 넣고 바로 읽습니다' : `여기에 놓으면 「${title}」에 넣습니다`;
    const keepFocus = el.contains(document.activeElement) ? (document.activeElement.dataset.fsI != null ? '[data-fs-i="' + document.activeElement.dataset.fsI + '"]' : '.fs-main') : null;
    const cnt = `<span class="cnt">${items.length}개 항목${S.sel.size ? ` · ${S.sel.size}개 선택` : ''}</span>`;
    if (selOnly && el.querySelector('.fs-main')) {
      el.querySelector('.fs-top').innerHTML = top; el.querySelector('.fs-path').innerHTML = crumbs + cnt;
      el.querySelectorAll('[data-fs-i]').forEach(b => { const on = S.sel.has(+b.dataset.fsI); b.setAttribute('aria-pressed', on); const tr = b.closest('tr'); if (tr) tr.classList.toggle('sel', on); });
      return;
    }
    el.innerHTML = `<nav class="fs-side" aria-label="즐겨찾기">${side}</nav><div class="fs-top">${top}</div><div class="fs-main" tabindex="-1" data-drop="${E(dropMsg)}">${body}</div><div class="fs-path">${crumbs}${cnt}</div>${S.busy ? `<div class="fs-busy" role="status">${E(S.busy)}</div>` : ''}`;
    if (keepFocus) { const f = el.querySelector(keepFocus); if (f) f.focus({ preventScroll: true }); }
  }
  async function onClick(S, e) {
    const a = e.target.closest('[data-fs-act]'), g = e.target.closest('[data-fs-go]'), it = e.target.closest('[data-fs-i]');
    if (g) { S.go(JSON.parse(g.dataset.fsGo)); return; }
    if (it) {
      const i = +it.dataset.fsI;
      if (e.shiftKey && S.last >= 0) { const [x, y] = [Math.min(S.last, i), Math.max(S.last, i)]; if (!(e.metaKey || e.ctrlKey)) S.sel.clear(); for (let k = x; k <= y; k++) S.sel.add(k); }
      else if (e.metaKey || e.ctrlKey) { S.sel.has(i) ? S.sel.delete(i) : S.sel.add(i); S.last = i; }
      else { S.sel.clear(); S.sel.add(i); S.last = i; }
      paint(S, true); return;
    }
    if (e.target.closest('.fs-main') && !a) { if (S.sel.size) { S.sel.clear(); paint(S, true); } return; }
    if (!a) return;
    const k = a.dataset.fsAct;
    try {
      if (k === 'close') S.opt.onClose && S.opt.onClose();
      else if (k === 'connect') { await pick(); S.recent = null; draw(S); }
      else if (k === 'again') { await ready(true); S.recent = null; draw(S); }
      else if (k === 'back' && S.back.length) { S.fwd.push(S.path); S.go(S.back.pop(), false); }
      else if (k === 'fwd' && S.fwd.length) { S.back.push(S.path); S.go(S.fwd.pop(), false); }
      else if (k === 'grid' || k === 'list') { S.view = k; try { localStorage.setItem(VIEW, k); } catch (x) {} paint(S); }
      else if (k === 'refresh') { S.recent = null; draw(S); }
      else if (k === 'read') readItems(S, [...S.sel].map(i => S.items[i]).filter(x => x && x.kind === 'file' && isXL(x.name)));
      else if (k === 'readall') readItems(S, S.items.filter(x => x.kind === 'file' && isXL(x.name)));
      else if (k === 'open') openItems(S, [...S.sel].map(i => S.items[i]).filter(Boolean));
      else if (k === 'job') { const sel = [...S.sel].map(i => S.items[i]).filter(Boolean); const p = inJob(S.path) || (sel.length === 1 && sel[0].kind === 'directory' ? [...S.path, sel[0].name] : null); if (p && S.opt.onJob) S.opt.onJob(p); }
    } catch (x) { if (!(x && x.name === 'AbortError')) S.say('폴더를 열지 못함'); }
  }
  function onKey(S, e) {
    if (e.target.matches('input,textarea,select')) return;
    const n = S.items.length;
    if (e.key === 'Enter' && S.sel.size && !e.target.closest('[data-fs-act],[data-fs-go]')) { e.preventDefault(); openItems(S, [...S.sel].map(i => S.items[i]).filter(Boolean)); }
    else if ((e.key === 'Backspace' || (e.altKey && e.key === 'ArrowLeft') || (e.metaKey && e.key === 'ArrowUp')) && S.path.length) { e.preventDefault(); S.go(S.path.slice(0, -1)); }
    else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'a' && n) { e.preventDefault(); S.sel = new Set(S.items.map((_, i) => i)); paint(S, true); }
    else if (/^Arrow(Left|Right|Up|Down)$/.test(e.key) && n && e.target.closest('.fs-main')) {
      e.preventDefault(); const cols = S.view === 'grid' ? Math.max(1, Math.round((S.el.querySelector('.fs-grid')?.clientWidth || 110) / 110)) : 1;
      const d = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -cols, ArrowDown: cols }[e.key]; const i = Math.min(n - 1, Math.max(0, (S.last < 0 ? -d : S.last) + d));
      S.sel = new Set([i]); S.last = i; paint(S, true); const f = S.el.querySelector(`[data-fs-i="${i}"]`); if (f) f.focus();
    }
  }
  async function readItems(S, its) {
    if (!its.length) return; if (!S.opt.onRead) return;
    const files = []; for (const it of its) try { const f = await it.handle.getFile(); f.__lvFrom = S.path.slice(); files.push(f); } catch (x) { S.say('읽지 못함: ' + it.name); }
    if (files.length) S.opt.onRead(files);
  }
  async function openItems(S, its) {
    if (!its.length) return;
    const dirs = its.filter(x => x.kind === 'directory');
    if (dirs.length) { S.go([...S.path, dirs[0].name]); return; }
    const xl = its.filter(x => isXL(x.name));
    if (inSP(S.path) && S.opt.onRead && xl.length === its.length) { readItems(S, xl); return; }
    for (const it of its.slice(0, 5)) {
      const f = await it.handle.getFile(), u = URL.createObjectURL(f);
      if (/^(pdf|txt|png|jpe?g|gif|webp)$/.test(ext(it.name))) window.open(u, '_blank');
      else { const a = document.createElement('a'); a.href = u; a.download = it.name; document.body.appendChild(a); a.click(); a.remove(); }
      setTimeout(() => URL.revokeObjectURL(u), 60000);
    }
  }
  async function drop(S, files) {
    const h = S.h || await ready(true); if (!h) { S.say('먼저 공유 폴더를 연결하세요'); return; }
    const root = !S.path.length, toSP = f => isXL(f.name) && (root || inSP(S.path)), spDir = root ? ['스택파일럿'] : S.path;
    const ok = [], read = [];
    S.busy = `넣는 중 0/${files.length}`; paint(S);
    for (const [i, f] of files.entries()) {
      S.busy = `넣는 중 ${i + 1}/${files.length}`; paint(S);
      try { await f.slice(0, 1).arrayBuffer(); } catch (x) { S.say('폴더는 넣을 수 없음: ' + f.name); continue; }
      const dest = toSP(f) ? spDir : S.path;
      try { await write(h, dest, f.name, f); ok.push(f.name); if (toSP(f)) { f.__lvFrom = dest.slice(); read.push(f); } } catch (x) { S.say('넣지 못함: ' + f.name); }
    }
    S.busy = null;
    if (root && read.length) { S.back.push(S.path); S.fwd = []; S.path = spDir; }
    S.sel.clear(); S.items = []; S.recent = null; await draw(S);
    if (ok.length) S.say(`「${(read.length ? spDir : S.path).slice(-1)[0] || h.name}」에 ${ok.length}개 넣음${read.length && S.opt.onRead ? ' · 시험기록부가 읽습니다' : ''}`);
    if (read.length && S.opt.onRead) S.opt.onRead(read);
  }
  window.LVShare = { P, getDir, state, pick, ready, who, setWho, safe, sub, write, readText, readJSON, list, remove, jobPath, jobs, lockedBy, mark, readme, browse };
})();
