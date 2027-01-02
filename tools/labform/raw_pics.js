// ── 로우데이터 그림·PDF: 기기 화면 그림, 기기에서 뽑은 PDF, 표를 항목마다 넣음 → 엑셀의 로우데이터 시트와 인쇄에 같이 나옴
//    표시는 entry.wb[f].pics = [{ id, ext, name, w, h, k(내용 지문), from, at }] · 그림은 rawDb(`작업 id|기록부|그림:id`) · 공유 폴더에는 측정의 「로우데이터」 안 항목 폴더에 그림 파일로
//    들어갈 시트: 양식의 rawdata 시트(예시 그림 자리를 비우고 씀), 없으면 「로우데이터 그림」 시트를 맨 끝에 만듦
//    program_template.html 에 들어감 (rawSlots·rawKey·rawDb·sheetPath·pvRels·xattr·xmlEsc·fnv 를 씀)
const PIC_SHEET = '로우데이터 그림', PIC_W = 668, PIC_H = 950, PIC_PAGE = 985, PIC_FILE = /\.(png|jpe?g|gif|bmp|webp|pdf)$/i, RAWP = new Map();
const isPicSheet = (f, n) => n === PIC_SHEET || (/^raw[ _]?data/i.test(n) && !rawSlots(f).some(R => R.sheet === n));
const picsOf = f => (entry.wb[f] || {}).pics || [], picTag = f => { const l = picsOf(f); return l.length ? 'p' + fnvs(l.map(p => p.k).join()).slice(0, 8) : ''; };
const rawTables = f => rawSlots(f).filter(R => ((entry.wb[f] || {}).raw || {})[R.slot]).length, hasRaw = f => !!(picsOf(f).length || rawTables(f));
const picName = (f, p) => LVShare.safe(`${plain(title(f))}_그림 ${p.id}.${p.ext}`), picKey = (f, p) => rawKey(f, '그림:' + p.id);
// ── 공유 폴더의 자리: 로우데이터\「02. 황화수소」\ (시험기록부의 항목 폴더와 같은 이름. 번호가 바뀌면 따라감). SHV.saved 의 이름표는 「로우:02. 황화수소/파일」, 예전 판은 폴더 없이 「로우:파일」
const rawNoNum = d => String(d).replace(/^[\d.~,]+\s+/, ''), rawDirOf = f => outDir(f) || LVShare_safe(safeName(title(f))), rawCsvName = (f, slot) => LVShare_safe(`${title(f)}_${slot}.csv`);
function picFile(f, p) {   // 폴더에 둘 파일 이름: 넣은 이름 그대로 (「검정곡선 화면.png」), 같은 이름이 있으면 (2)
  if (!p.fn) { const l = picsOf(f), s = safeName(String(p.name || '').replace(/\((\d+)\/(\d+)\)/g, '($1-$2)')) || `그림 ${l.indexOf(p) + 1}`; p.fn = fsFree(l.filter(x => x !== p && x.fn).map(x => x.fn), LVShare_safe(`${s}.${p.ext}`)); } return p.fn; }
function rawAt(f, n, old) {   // 이 항목의 이 파일이 저장된 이름표 (번호가 바뀌기 전 폴더, 폴더로 나누기 전 자리도 찾음)
  const S = SHV.saved || {}, d = rawDirOf(f), k0 = `로우:${d}/${n}`; if (S[k0] !== undefined) return k0; const b = rawNoNum(d);
  return Object.keys(S).find(k => { if (!k.startsWith('로우:')) return false; const q = k.slice(3).split('/'); return q.length === 2 ? q[1] === n && rawNoNum(q[0]) === b : q[0] === (old || n); }) || ''; }
const rawSpot = (rp, k) => { const q = k.slice(3).split('/'), n = q.pop(); return [[...rp, ...q], n]; };
async function rawMark(h, dir, n, u8) { const k = [...dir, LVShare.safe(n)].join('/'); FSIG[k] = fsSig(u8) + '|read'; try { FSEEN[k] = fsStamp(await fsFile(h, dir, n)) + '|read'; } catch (e) { delete FSEEN[k]; } }   // 프로그램이 둔 파일: 폴더 읽기가 새 파일로 보지 않게
async function rawKeep(f, file) {   // 항목 줄에 놓은 기기 자료 원본도 로우데이터\항목 폴더에 둠
  if (!RD || !RD.cur || !SHV.path || SHV.path.length !== 4) return; try { const h = await LVShare.ready(false), at = [...LVShare.kindPath(SHV.path, '로우데이터'), rawDirOf(f)], u8 = new Uint8Array(await file.arrayBuffer()), had = (await LVShare.list(h, at, true)).filter(x => x.kind === 'file'); let n = LVShare.safe(file.name); const y = had.find(x => LVShare.low(x.name) === LVShare.low(n));   // 윈도 폴더는 대소문자를 가리지 않음
    if (y) { if (fsSig(new Uint8Array(await (await y.handle.getFile()).arrayBuffer())) === fsSig(u8)) return; n = fsFree(had.map(x => x.name), n); } await LVShare.write(h, at, n, u8); await rawMark(h, at, n, u8); FB.at = null; fbLoad(); } catch (e) { console.warn(e); } }
const RAWTIDY = {};
async function rawTidy(h, rp, fs) {   // 항목 폴더를 만들고, 섞여 있던 파일과 번호가 바뀐 폴더의 파일(사람이 넣은 것도)을 제자리로 옮김
  const S = SHV.saved, dirs = [...new Set(fs.map(rawDirOf))].filter(Boolean), key = rp.join('/'), tag = dirs.join('|'), flat = Object.keys(S).some(k => k.startsWith('로우:') && !k.includes('/')); if (RAWTIDY[key] === tag && !flat) return;
  const to = new Map(dirs.map(d => [rawNoNum(d), d])), own = new Map(), have = await LVShare.list(h, rp, true); let left = 0;
  for (const f of fs) { for (const s of Object.keys((entry.wb[f] || {}).raw || {})) own.set(rawCsvName(f, s), [rawDirOf(f), rawCsvName(f, s)]); for (const p of picsOf(f)) own.set(picName(f, p), [rawDirOf(f), picFile(f, p)]); }
  const move = async (from, x, dir, name, k0) => { try { const u8 = new Uint8Array(await (await LVShare.whole(await LVShare.peek(x.handle))).arrayBuffer()), sg = fsSig(u8), at = [...rp, dir], had = (await LVShare.list(h, at, true)).filter(y => y.kind === 'file'); let n = name, same = false;
      const y = had.find(y => LVShare.low(y.name) === LVShare.low(n)); if (y) { const g = new Uint8Array(await (await LVShare.whole(await LVShare.peek(y.handle))).arrayBuffer()); same = fsSig(g) === sg; if (!same) n = fsFree(had.map(z => z.name), n); }
      if (!same) await LVShare.write(h, at, n, u8); if (!(await LVShare.remove(h, from, x.name))) { const w = await LVShare.there(h, from, x.name); if (w !== false) { left++; if (w && !same) await LVShare.remove(h, at, n); return; } }   // 옛 파일이 정말 남아 있을 때만 새 사본을 치움 (다른 PC가 먼저 옮긴 것이면 사본이 하나 남은 파일)
      const a = [...from, x.name].join('/'), b = [...at, LVShare.safe(n)].join('/'), st = String(FSEEN[a] || '').split('|')[1]; if (FSIG[a]) FSIG[b] = FSIG[a]; if (st) try { FSEEN[b] = fsStamp(await fsFile(h, at, n)) + '|' + st; } catch (e) {} fsForget(a);
      if (S[k0] !== undefined) { if (n === name) S[`로우:${dir}/${n}`] = S[k0]; delete S[k0]; } } catch (e) { console.warn(e); left++; } };
  for (const e of have) { if (e.kind !== 'directory') { const o = own.get(e.name); if (o) await move(rp, e, o[0], o[1], '로우:' + e.name); continue; }
    if (dirs.includes(e.name) || /^[_.]/.test(e.name)) continue; const d = to.get(rawNoNum(e.name)), at = [...rp, e.name];
    if (d) for (const x of await LVShare.list(h, at, true)) { if (x.kind !== 'file' || /^~\$/.test(x.name)) left++; else await move(at, x, d, x.name, `로우:${e.name}/${x.name}`); }
    if ((d || FILE_LIST.some(f => LVShare_safe(safeName(title(f))) === rawNoNum(e.name))) && !(await LVShare.list(h, at, true)).length) await LVShare.remove(h, rp, e.name); }   // 비어 있는 옛 항목 폴더만 지움
  for (const d of dirs) if (!have.some(e => e.name === d)) await LVShare.sub(h, [...rp, d], true);
  if (left) delete RAWTIDY[key]; else RAWTIDY[key] = tag;
}
async function rawSaveAll(h, rp, list) {   // 넣은 표(CSV)와 그림을 항목 폴더에
  const S = SHV.saved, keep = new Set(), out = Object.keys(entry.wb).filter(f => rdLeftOut(f) && hasRaw(f)), fs = [...new Set([...list, ...out])];   // out: 제외해 둔 항목의 것도 남김 (다시 포함할 때 씀)
  try { await rawTidy(h, rp, fs); } catch (e) { console.warn(e); delete RAWTIDY[rp.join('/')]; }   // 폴더를 읽지 못함: 이번에는 정리하지 않고 저장만. 다음 저장 때 다시
  for (const f of fs) { const d = rawDirOf(f), at = [...rp, d];
    for (const [slot, m] of Object.entries((entry.wb[f] || {}).raw || {})) { const n = rawCsvName(f, slot), k = `로우:${d}/${n}`, was = rawAt(f, n); if (S[k] === m.h) { keep.add(k); continue; }
      const g = await rawGet(f, slot); if (!g) { if (was) keep.add(was); continue; }
      const t = '\ufeff' + g.grid.map(r => r.map(v => { const s = String(v ?? ''); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }).join(',')).join('\r\n'); await LVShare.write(h, at, n, t); S[k] = m.h; keep.add(k); }
    for (const p of picsOf(f)) { const old = picName(f, p); let n = picFile(f, p), k = `로우:${d}/${n}`; const was = rawAt(f, n, old); if (String(S[k] || '').split('~')[0] === p.k) { keep.add(k); continue; }
      const u = await picGet(f, p); if (!u) { if (was) keep.add(was); continue; } let there = null; try { there = new Uint8Array(await (await fsFile(h, at, n)).arrayBuffer()); } catch (e) { if (e && e.name !== 'NotFoundError') throw e; }
      if (there && fnv(there) !== p.k) { n = p.fn = fsFree([...(await LVShare.list(h, at, true)).map(x => x.name), ...picsOf(f).map(x => x.fn || '')], n); k = `로우:${d}/${n}`; there = null; }   // 같은 이름의 다른 파일: 덮지 않음
      if (!there) await LVShare.write(h, at, n, u); S[k] = p.k + (there ? '~u' : ''); await rawMark(h, at, n, u); keep.add(k); } }   // ~u: 이미 그 폴더에 있던 파일(사람이 넣은 원본). 화면에서 지워도 파일은 둠
  for (const k of Object.keys(S)) if (k.startsWith('로우:') && !keep.has(k)) { if (!/~u$/.test(S[k])) { const [dir, n] = rawSpot(rp, k); await LVShare.remove(h, dir, n); fsForget([...dir, LVShare.safe(n)].join('/')); } delete S[k]; }
}
const u8b64 = u => { let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); return btoa(s); };
const canvasPic = async (cv, name) => { const get = (t, q) => new Promise(r => cv.toBlob(r, t, q)); let b = await get('image/png'), ext = 'png'; if (!b) throw new Error('그림을 만들지 못함'); if (b.size > 1.5e6) { const j = await get('image/jpeg', .9); if (j && j.size < b.size) { b = j; ext = 'jpg'; } } const u8 = new Uint8Array(await b.arrayBuffer()); return { u8, ext, name, w: cv.width, h: cv.height, k: fnv(u8) }; };
async function picImage(blob, name) {   // 그림 파일 → 엑셀에 넣을 수 있는 PNG·JPG. 큰 사진과 눕혀 찍은 사진은 다시 그림
  const u8 = new Uint8Array(await blob.arrayBuffer()), png = u8[0] === 0x89 && u8[1] === 0x50, jpg = u8[0] === 0xFF && u8[1] === 0xD8; let bm; try { bm = await createImageBitmap(new Blob([u8])); } catch (e) { throw new Error('읽지 못하는 그림 형식'); }
  const turned = jpg && /Exif\0/.test(String.fromCharCode.apply(null, u8.subarray(0, 4096))); if ((png || jpg) && !turned && u8.length < 2.5e6 && Math.max(bm.width, bm.height) <= 3200) return { u8, ext: png ? 'png' : 'jpg', name, w: bm.width, h: bm.height, k: fnv(u8) };
  const k = Math.min(1, 2400 / Math.max(bm.width, bm.height)), cv = document.createElement('canvas'); cv.width = Math.max(1, Math.round(bm.width * k)); cv.height = Math.max(1, Math.round(bm.height * k)); const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height); c.drawImage(bm, 0, 0, cv.width, cv.height); return canvasPic(cv, name);
}
async function picPdf(file, name) {   // PDF: 한 쪽이 그림 한 장
  if (typeof pdfjsLib === 'undefined') throw new Error('이 프로그램에서는 PDF를 읽지 못합니다'); const doc = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise, out = []; if (doc.numPages > PIC_MAX) throw new Error(`${doc.numPages}쪽입니다. ${PIC_MAX}쪽까지 넣을 수 있습니다`);
  for (let i = 1; i <= doc.numPages; i++) { const pg = await doc.getPage(i), v1 = pg.getViewport({ scale: 1 }), v = pg.getViewport({ scale: 1500 / Math.max(1, Math.min(v1.width, v1.height)) }), cv = document.createElement('canvas'); cv.width = Math.round(v.width); cv.height = Math.round(v.height); const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height); await pg.render({ canvasContext: c, viewport: v }).promise; out.push(await canvasPic(cv, doc.numPages > 1 ? `${name} (${i}/${doc.numPages})` : name)); await breathe(); }
  return out;
}
async function picTable(grid, name) {   // 표를 넣으면 표 모양 그대로 그림으로 (한 장 46줄)
  const T = grid.map(r => r.map(v => typeof v === 'number' ? fmtV(v) : String(v ?? '').slice(0, 60))), n = Math.max(0, ...T.map(r => r.length)), out = [], K = 2, RH = 20; if (!T.length || !n) return out; if (T.length > 46 * 40) throw new Error('표가 너무 깁니다');
  const c0 = document.createElement('canvas').getContext('2d'), font = `12px ${SD_FONT('')}`; c0.font = font; const W = Array.from({ length: n }, (_, j) => Math.min(260, Math.max(36, ...T.map(r => r[j] ? c0.measureText(r[j]).width + 12 : 0)))), tw = W.reduce((s, x) => s + x, 0) + 1;
  for (let a = 0; a < T.length; a += 46) { const L = T.slice(a, a + 46), cv = document.createElement('canvas'); cv.width = Math.ceil(tw * K); cv.height = Math.ceil((L.length * RH + 1) * K); const c = cv.getContext('2d'); c.scale(K, K); c.fillStyle = '#fff'; c.fillRect(0, 0, tw, L.length * RH + 1); c.font = font; c.textBaseline = 'middle'; c.strokeStyle = '#b8b8b8'; c.lineWidth = .5;
    L.forEach((r, i) => { let x = 0; W.forEach((w, j) => { c.strokeRect(x + .25, i * RH + .25, w, RH); const t = r[j] || ''; if (t) { c.save(); c.beginPath(); c.rect(x + 2, i * RH, w - 4, RH); c.clip(); c.fillStyle = '#000'; const num = /^[+-]?\d[\d.,]*([eE][+-]?\d+)?$/.test(t); c.textAlign = num ? 'right' : 'left'; c.fillText(t, num ? x + w - 5 : x + 5, i * RH + RH / 2 + 1); c.restore(); } x += w; }); });
    out.push(await canvasPic(cv, T.length > 46 ? `${name} (${a / 46 + 1}/${Math.ceil(T.length / 46)})` : name)); }
  return out;
}
async function picRead(file) {   // 파일 하나 → 그림들
  const name = String(file.name || '').replace(/\.[^.]+$/, ''); if (/\.pdf$/i.test(file.name || '') || file.type === 'application/pdf') return picPdf(file, name);
  if (/\.(xlsx|xlsm|csv|txt)$/i.test(file.name || '')) { const r = await rawFromFile(file, ''); return picTable(r.grid, name); } return [await picImage(file, name)];
}
async function picPut(f, list, from) {   // 읽은 그림을 이 항목에 더함 (같은 그림은 한 번만) → 더한 수
  ensureJob(); const w = wbOf(f), l = w.pics = w.pics || []; let n = 0, mem = false;
  for (const g of list) { if (l.some(p => p.k === g.k)) continue; if (l.length >= PIC_MAX) { toast(`로우데이터 그림은 항목마다 ${PIC_MAX}장까지 넣을 수 있습니다`); break; }
    const p = { id: fnvs(g.k + '|' + Date.now() + '|' + l.length + '|' + Math.random()).slice(0, 8), ext: g.ext, name: String(g.name || '').slice(0, 120), w: g.w, h: g.h, k: g.k, from: from || 'add', at: new Date().toISOString() }; if (g.fn && !l.some(x => x.fn === g.fn)) p.fn = g.fn; const key = picKey(f, p); RAWP.set(key, g.u8); l.push(p); n++; if (await rawDb.put({ key, b: u8b64(g.u8), ext: g.ext }) === 'mem') mem = true; }
  if (!l.length) delete w.pics; if (n) { saveEntry(); if (typeof rdTouch === 'function') rdTouch(); } if (mem) toast('로우데이터 그림을 브라우저에 저장하지 못했습니다. 창을 닫으면 없어집니다. 공유 폴더에는 저장됩니다.'); return n;
}
async function picAdd(f, files) {
  const E0 = entry, c0 = RD ? RD.cur : '', got = [], bad = [], L = Array.from(files || []).filter(Boolean); if (!L.length) return 0; if (L.some(x => /\.pdf$/i.test(x.name || ''))) toast('PDF를 읽는 중');
  for (const x of L) try { const r = await picRead(x); if (!r.length) throw new Error('내용이 없음'); got.push(...r); } catch (e) { console.warn(e); bad.push(`${x.name || '그림'}: ${e && e.message || e}`); }
  if (entry !== E0) { if (RD && c0 && RD.cur !== c0 && RD.jobs[c0]) await rdUse(c0); else if (!RD || RD.cur !== c0) return 0; }
  const n = await picPut(f, got); picDraw(f); toast([n ? `${plain(title(f))}: 로우데이터 그림 ${n}장을 넣었습니다` : got.length ? '이미 넣은 그림입니다' : '', ...bad].filter(Boolean).join(' / ')); return n;
}
async function picDel(f, id) { const w = entry.wb[f], p = picsOf(f).find(x => x.id === id); if (!p) return; w.pics = w.pics.filter(x => x !== p); if (!w.pics.length) delete w.pics; RAWP.delete(picKey(f, p)); await rawDb.del(picKey(f, p)); saveEntry(); if (typeof rdTouch === 'function') rdTouch(); picDraw(f); toast('로우데이터 그림을 지웠습니다'); }
function picDrop(f) { const J = entry.job; for (const p of picsOf(f)) { if (J) rawDb.del(picKey(f, p)); RAWP.delete(picKey(f, p)); } }
function picDraw(f) { const b = document.getElementById('picBox'); if (b && b.dataset.picF === f) b.outerHTML = picHtml(f); if (!route()) render(); }
const picF = t => { const b = t && t.closest && t.closest('#picBox'); return (b && b.dataset.picF) || route(); };
function picOpen(f) {   // 측정값 화면의 「로우데이터 넣기」: 창 하나에서 붙여넣기, 파일, 지우기
  $('#modalTitle').textContent = `${plain(title(f))} 로우데이터`; $('#modalBody').innerHTML = picHtml(f) + (rawSlots(f).length ? '<p class="hint">기기에서 내보낸 표로 결과까지 계산하려면 「프로그램에서 입력」의 로우데이터 칸에 넣으세요.</p>' : ''); $('#modal').classList.add('open'); const t = document.querySelector('#picBox [data-pic-paste]'); if (t) t.focus();
}
document.addEventListener('click', e => { const t = e.target.closest && e.target.closest('[data-rd-raw]'); if (!t) return; const i = t.dataset.rdRaw.indexOf('|'), c = t.dataset.rdRaw.slice(0, i), f = t.dataset.rdRaw.slice(i + 1); rdUse(c).then(() => picOpen(f)); });
async function picGet(f, p) {   // 이 창 → 이 PC → 공유 폴더. 없으면 null
  const key = picKey(f, p); if (RAWP.has(key)) return RAWP.get(key); let u8 = null; const r = await rawDb.get(key); if (r && typeof r.b === 'string') { try { u8 = b64u8(r.b); } catch (e) {} } if (u8 && fnv(u8) !== p.k) u8 = null;
  if (!u8 && window.LVShare && SHV.path && SHV.path.length === 4 && key === picKey(f, p)) { try { const old = picName(f, p), n = p.fn || old, rp = LVShare.kindPath(SHV.path, '로우데이터'), at = rawAt(f, n, old), [dir, nm] = at ? rawSpot(rp, at) : [[...rp, rawDirOf(f)], n], h = await LVShare.ready(false), x = new Uint8Array(await (await fsFile(h, dir, nm)).arrayBuffer()); if (fnv(x) === p.k) { u8 = x; if (key === picKey(f, p)) await rawDb.put({ key, b: u8b64(u8), ext: p.ext }); } } catch (e) {} }
  if (u8) { if (RAWP.size > 120) RAWP.delete(RAWP.keys().next().value); RAWP.set(key, u8); } return u8;
}
// ── 화면: 「프로그램에서 입력」의 로우데이터 칸
function picHtml(f) {
  const L = picsOf(f); if (L.length) setTimeout(() => picPaint(f), 0); return `<div class="rawbox" id="picBox" data-pic-f="${esc(f)}"><div class="rawbox-h"><b>그림, PDF</b><span class="hint">${L.length ? `${L.length}장. ` : ''}엑셀의 로우데이터 시트와 인쇄에 같이 나옵니다</span></div>
    <div class="rawpaste" tabindex="0" role="textbox" aria-label="로우데이터 그림 붙여넣기" data-pic-paste>기기 화면 그림이나 표 붙여넣기 (<b>Ctrl+V</b>), 그림이나 PDF 파일 넣기</div>
    <div class="rawacts"><label class="btn sm tall">파일 고르기<input type="file" data-pic-file accept=".png,.jpg,.jpeg,.gif,.bmp,.webp,.pdf,.xlsx,.xlsm,.csv" multiple hidden></label></div>
    ${L.length ? `<div class="rawpics">${L.map((p, i) => `<figure><div class="rawpic-i"><img data-pic="${esc(p.id)}" alt="${esc(p.name || `그림 ${i + 1}`)}"></div><figcaption><span title="${esc(p.name)}">${esc(p.name || `그림 ${i + 1}`)}</span><button type="button" class="linkbtn" data-pic-del="${esc(p.id)}" aria-label="${esc(p.name || `그림 ${i + 1}`)} 지우기">지우기</button></figcaption></figure>`).join('')}</div>` : ''}</div>`;
}
function picPaint(f) { for (const m of document.querySelectorAll('#picBox img[data-pic]:not([src])')) { const p = picsOf(f).find(x => x.id === m.dataset.pic); if (p) picGet(f, p).then(u => { if (!m.isConnected) return; if (!u) { m.replaceWith(Object.assign(document.createElement('span'), { className: 'hint', textContent: '이 PC와 공유 폴더에 그림이 없습니다' })); return; } const q = URL.createObjectURL(new Blob([u], { type: p.ext === 'png' ? 'image/png' : 'image/jpeg' })); m.onload = () => URL.revokeObjectURL(q); m.src = q; }); } }
document.addEventListener('paste', e => {   // 표 자리에 그림만 붙여넣어도 그림으로 받음
  const t = e.target.closest && e.target.closest('[data-pic-paste], [data-raw-paste]'); if (!t || !e.clipboardData) return; const f = picF(t); if (!f) return; const cd = e.clipboardData, im = Array.from(cd.items || []).filter(i => i.kind === 'file').map(i => i.getAsFile()).filter(Boolean), tx = cd.getData('text/plain');
  if (t.dataset.rawPaste !== undefined && (tx.trim() || !im.length)) return; e.preventDefault(); e.stopImmediatePropagation();
  if (im.length) { picAdd(f, im.map((x, i) => PIC_FILE.test(x.name || '') && !/^image\.\w+$/.test(x.name) ? x : new File([x], '', { type: x.type }))); return; }
  const g = rawFromText(tx); if (!g.length) { toast('붙여넣은 내용에 그림이나 표가 없습니다'); return; } picTable(g, '').then(l => picPut(f, l)).then(n => { picDraw(f); toast(n ? '붙여넣은 표를 로우데이터에 넣었습니다' : '이미 넣은 표입니다'); }, x => toast('넣지 못했습니다: ' + (x && x.message || x)));
}, true);
document.addEventListener('change', e => { const t = e.target; if (!t.dataset || t.dataset.picFile === undefined) return; const f = picF(t), L = Array.from(t.files || []); t.value = ''; if (f) picAdd(f, L); });
document.addEventListener('click', e => { const t = e.target.closest && e.target.closest('[data-pic-del]'); if (!t) return; const f = picF(t); if (f && confirm('이 로우데이터 그림을 지울까요?')) picDel(f, t.dataset.picDel); });
// ── 엑셀에 넣기
const partRels = p => p.replace(/([^/]+)$/, '_rels/$1.rels');
async function setPrintArea(zip, name, areas) {   // 인쇄 영역을 다시 적음 (여럿이면 영역마다 새 쪽)
  let wb = await zip.file('xl/workbook.xml').async('string'); const i = [...wb.matchAll(/<sheet\b[^>]*\/?>/g)].findIndex(m => xmlText(xattr(m[0], 'name') || '') === name); if (i < 0) return; const q = xmlEsc(`'${name.replace(/'/g, "''")}'!`), d = `<definedName name="_xlnm.Print_Area" localSheetId="${i}">${areas.map(a => q + a.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')).join(',')}</definedName>`;
  wb = wb.replace(new RegExp(`<definedName\\b(?=[^>]*name="_xlnm\\.Print_Area")(?=[^>]*localSheetId="${i}")[^>]*>[^<]*</definedName>`), ''); wb = /<definedNames\s*>/.test(wb) ? wb.replace(/<definedNames\s*>/, m => m + d) : wb.replace(/<definedNames\s*\/>/, '').replace(/<\/externalReferences>|<\/sheets>(?![\s\S]*<\/externalReferences>)/, m => `${m}<definedNames>${d}</definedNames>`); zip.file('xl/workbook.xml', wb);
}
async function printAreaOf(zip, name) { const wb = await zip.file('xl/workbook.xml').async('string'), i = [...wb.matchAll(/<sheet\b[^>]*\/?>/g)].findIndex(m => xmlText(xattr(m[0], 'name') || '') === name), m = new RegExp(`<definedName\\b(?=[^>]*name="_xlnm\\.Print_Area")(?=[^>]*localSheetId="${i}")[^>]*>([^<]*)</definedName>`).exec(wb); return m ? xmlText(m[1]).split(/,(?=(?:[^']*'[^']*')*[^']*$)/).map(q => q.slice(q.lastIndexOf('!') + 1).replace(/\$/g, '')) : []; }
function fitWidth(x, land) {   // 너비를 한 쪽에 맞추고 길이는 이어지는 쪽으로
  x = x.replace(/<rowBreaks\b[\s\S]*?<\/rowBreaks>|<colBreaks\b[\s\S]*?<\/colBreaks>/g, ''); x = /<pageSetUpPr\b/.test(x) ? x.replace(/<pageSetUpPr\b[^>]*\/>/, '<pageSetUpPr fitToPage="1"/>') : /<sheetPr\b[^>]*\/>/.test(x) ? x.replace(/<sheetPr\b([^>]*)\/>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/></sheetPr>') : /<\/sheetPr>/.test(x) ? x.replace('</sheetPr>', '<pageSetUpPr fitToPage="1"/></sheetPr>') : x.replace(/(<worksheet\b[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  const o = land ? 'landscape' : 'portrait', set = a => `<pageSetup${a.replace(/\s(scale|fitToWidth|fitToHeight|orientation|paperSize)="[^"]*"/g, '')} paperSize="9" fitToWidth="1" fitToHeight="0" orientation="${o}"/>`; return /<pageSetup\b/.test(x) ? x.replace(/<pageSetup\b([^>]*?)\/?>(?:<\/pageSetup>)?/, (m, a) => set(a)) : /<pageMargins\b/.test(x) ? x.replace(/<pageMargins\b[^>]*\/>/, m => m + set('')) : x;
}
async function rawAreas(zip, f) {   // 넣은 표가 인쇄에 다 나오게: 결과표 옆 자리는 새 쪽으로, 로우데이터 시트는 자료 끝까지
  const meta = (entry.wb[f] || {}).raw || {};
  for (const R of rawSlots(f)) { if (!meta[R.slot]) continue; const d = await rawGet(f, R.slot); if (!d || !d.grid.length) continue; const n = d.grid.length, m = Math.max(1, ...d.grid.map(r => r.length)), A = await printAreaOf(zip, R.sheet), c0 = colNo(R.anchor), r0 = +R.anchor.match(/\d+$/)[0], end = colName(c0 + m - 1) + (r0 + n - 1);
    if (R.mode !== 'sheet') { if (A.length) await setPrintArea(zip, R.sheet, [...A, `${R.anchor}:${end}`]); continue; }
    const a = A.map(q => q.split(':').map(splitRef)), cover = a.length ? a.some(q => q[0][0] <= 1 && q[0][1] <= 1 && q[1] && q[1][0] >= n && q[1][1] >= m) : false; if (cover) continue; const p = await sheetPath(zip, R.sheet); if (!p) continue;
    if (a.length) await setPrintArea(zip, R.sheet, [`A1:${end}`]); let x = await zip.file(p).async('string'); const w = {}; for (const c of x.matchAll(/<col\b[^>]*>/g)) for (let i = +xattr(c[0], 'min'), z = Math.min(+xattr(c[0], 'max'), m); i <= z; i++) w[i] = /hidden="(1|true)"/.test(c[0]) ? 0 : +xattr(c[0], 'width'); let W = 0; for (let i = 1; i <= m; i++) W += (w[i] ?? 8.43) * 8 + 5; zip.file(p, fitWidth(x, W > 1000)); }
}
async function dropSample(zip, f) {   // 넣은 그림이 없는 측정: 로우데이터 시트에 있던 양식의 예시 기기 그림(다른 측정의 자료)을 뺌. 시트의 글은 그대로
  const wb = await zip.file('xl/workbook.xml').async('string'), names = [...wb.matchAll(/<sheet\b[^>]*\/?>/g)].map(m => xmlText(xattr(m[0], 'name') || '')); let ct = await zip.file('[Content_Types].xml').async('string'), n = 0;
  for (const sh of names.filter(x => isPicSheet(f, x))) { const path = await sheetPath(zip, sh), rp = path && partRels(path); if (!path || !zip.file(rp)) continue; let x = await zip.file(path).async('string'), rx = await zip.file(rp).async('string'); const d = /<drawing\b[^>]*r:id="([^"]+)"[^>]*\/>/.exec(x); if (!d) continue;
    const dp = pvRels(rx, path.replace(/[^/]+$/, ''))[d[1]], gone = [dp]; if (!dp) continue; if (zip.file(partRels(dp))) gone.push(partRels(dp), ...Object.values(pvRels(await zip.file(partRels(dp)).async('string'), dp.replace(/[^/]+$/, ''))));
    zip.file(path, x.replace(d[0], '')); rx = rx.replace(new RegExp(`<Relationship\\b(?=[^>]*\\bId="${d[1]}")[^>]*/>`), ''); zip.file(rp, rx);
    const used = new Set(); for (const q of Object.keys(zip.files).filter(q => /\.rels$/.test(q) && !gone.includes(q))) for (const t of Object.values(pvRels(await zip.file(q).async('string'), q.replace(/_rels\/[^/]+$/, '')))) used.add(t);
    for (const g of new Set(gone)) if (zip.file(g) && !used.has(g)) { zip.remove(g); ct = ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${g.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`), ''); n++; } }
  if (n) zip.file('[Content_Types].xml', ct);
}
async function putPics(zip, f) {   // 넣은 그림을 로우데이터 시트에 위에서 아래로, 쪽에 걸치지 않게
  const L = []; let lost = 0; for (const p of picsOf(f)) { const u8 = await picGet(f, p); if (u8) L.push({ p, u8 }); else lost++; } if (lost) toast(`${plain(title(f))}: 이 PC와 공유 폴더에 없는 로우데이터 그림 ${lost}장은 빠졌습니다`); if (!L.length) { if (RD) await dropSample(zip, f); return; }
  let wb = await zip.file('xl/workbook.xml').async('string'), wr = await zip.file('xl/_rels/workbook.xml.rels').async('string'), ct = await zip.file('[Content_Types].xml').async('string'); const names = [...wb.matchAll(/<sheet\b[^>]*\/?>/g)].map(m => xmlText(xattr(m[0], 'name') || '')), num = re => Math.max(0, ...Object.keys(zip.files).map(k => +((re.exec(k) || [])[1] || 0))) + 1, ovr = (p, t) => { if (!ct.includes(`PartName="/${p}"`)) ct = ct.replace('</Types>', `<Override PartName="/${p}" ContentType="${t}"/></Types>`); }, CT = 'application/vnd.openxmlformats-officedocument.';
  let sh = names.find(n => isPicSheet(f, n)), path = sh && await sheetPath(zip, sh);
  if (path) {   // 양식의 예시 그림(다른 측정의 기기 자료)은 파일에서도 뺌
    const rp = partRels(path), rx = zip.file(rp) ? await zip.file(rp).async('string') : '', gone = [], kids = Object.values(pvRels(rx, path.replace(/[^/]+$/, '')));
    for (const k of kids) { gone.push(k); if (/drawings\/drawing/.test(k) && zip.file(partRels(k))) { gone.push(partRels(k)); for (const q of Object.values(pvRels(await zip.file(partRels(k)).async('string'), k.replace(/[^/]+$/, '')))) gone.push(q); } }
    const used = new Set(); for (const q of Object.keys(zip.files).filter(q => /\.rels$/.test(q) && q !== rp && !gone.includes(q))) { const base = q.replace(/_rels\/[^/]+$/, ''); for (const t of Object.values(pvRels(await zip.file(q).async('string'), base))) used.add(t); }
    for (const g of new Set(gone)) if (zip.file(g) && !used.has(g)) { zip.remove(g); ct = ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${g.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`), ''); }
  } else { sh = PIC_SHEET; path = `xl/worksheets/sheet${num(/^xl\/worksheets\/sheet(\d+)\.xml$/)}.xml`; const id = Math.max(0, ...[...wb.matchAll(/\bsheetId="(\d+)"/g)].map(m => +m[1])) + 1; wb = wb.replace('</sheets>', `<sheet name="${PIC_SHEET}" sheetId="${id}" r:id="rIdRawPic"/></sheets>`); wr = wr.replace('</Relationships>', `<Relationship Id="rIdRawPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/${path.split('/').pop()}"/></Relationships>`); zip.file('xl/workbook.xml', wb); zip.file('xl/_rels/workbook.xml.rels', wr); ovr(path, CT + 'spreadsheetml.worksheet+xml'); }
  const rows = [], brk = [], row = (px, cell) => rows.push(`<row r="${rows.length + 1}" ht="${(px * .75).toFixed(2)}" customHeight="1"${cell ? `>${cell(rows.length + 1)}</row>` : '/>'}`), anc = [], rel = [], media = new Map(); let used = 0, m0 = num(/^xl\/media\/image(\d+)\.\w+$/);
  L.forEach(({ p, u8 }, i) => { const k = Math.min(PIC_W / p.w, PIC_H / p.h, 1.6), w = Math.round(p.w * k), h = Math.max(1, Math.round(p.h * k)); if (used && used + 24 + h > PIC_PAGE) { brk.push(rows.length); used = 0; }
    row(24, r => `<c r="A${r}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(`${i + 1}. ${p.name || '로우데이터'}`)}</t></is></c>`); const at = rows.length; for (let y = h; y > 0; y -= 500) row(Math.min(500, y)); row(12); used += 24 + h + 12;
    const n = `image${m0++}.${p.ext === 'jpg' ? 'jpeg' : 'png'}`; media.set(n, u8); rel.push(`<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${n}"/>`);
    anc.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>${2 * 9525}</xdr:colOff><xdr:row>${at}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${w * 9525}" cy="${h * 9525}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="로우데이터 ${i + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${i + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`); });
  const dp = `xl/drawings/drawing${num(/^xl\/drawings\/drawing(\d+)\.xml$/)}.xml`, X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', RN = 'http://schemas.openxmlformats.org/package/2006/relationships', ON = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  zip.file(path, `${X}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${ON}"><dimension ref="A1:A${rows.length}"/><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="84.625" customWidth="1"/></cols><sheetData>${rows.join('')}</sheetData><printOptions horizontalCentered="1"/><pageMargins left="0.45" right="0.45" top="0.55" bottom="0.55" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait"/>${brk.length ? `<rowBreaks count="${brk.length}" manualBreakCount="${brk.length}">${brk.map(b => `<brk id="${b}" max="16383" man="1"/>`).join('')}</rowBreaks>` : ''}<drawing r:id="rId1"/></worksheet>`);
  zip.file(partRels(path), `${X}<Relationships xmlns="${RN}"><Relationship Id="rId1" Type="${ON}/drawing" Target="../drawings/${dp.split('/').pop()}"/></Relationships>`);
  zip.file(dp, `${X}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${ON}">${anc.join('')}</xdr:wsDr>`); zip.file(partRels(dp), `${X}<Relationships xmlns="${RN}">${rel.join('')}</Relationships>`); for (const [n, u] of media) zip.file('xl/media/' + n, u);
  ovr(dp, CT + 'drawing+xml'); for (const [e, t] of [['png', 'image/png'], ['jpeg', 'image/jpeg']]) if (!new RegExp(`<Default\\b[^>]*Extension="${e}"`, 'i').test(ct)) ct = ct.replace(/(<Types\b[^>]*>)/, `$1<Default Extension="${e}" ContentType="${t}"/>`); zip.file('[Content_Types].xml', ct); await setPrintArea(zip, sh, [`A1:A${rows.length}`]);
}
// ── 채운 엑셀의 로우데이터 시트에 붙인 그림과 표 (양식에 원래 있던 것은 뺌)
async function bookPics(buf, f, B, T) {
  const out = { pics: [], bad: 0 }, zip = await JSZip.loadAsync(buf), base = await JSZip.loadAsync(b64u8(FILES[f])), own = new Set(), rd = async p => { const x = zip.file(p); return x ? x.async('string') : ''; }; for (const k of Object.keys(base.files)) if (/^xl\/media\/./.test(k)) own.add(fnv(await base.file(k).async('uint8array')));
  const wb = await rd('xl/workbook.xml'), rels = pvRels(await rd('xl/_rels/workbook.xml.rels'), 'xl/'), slots = rawSlots(f), seen = new Set();
  for (const m of wb.matchAll(/<sheet\b[^>]*\/?>/g)) { const name = xmlText(xattr(m[0], 'name') || ''), p = rels[xattr(m[0], 'r:id')], known = !!(T && T.sheets[name]), pic = isPicSheet(f, name), slot = slots.filter(R => R.sheet === name); if (!p || (known && !pic && !slot.length)) continue; const from = pic || !known || slot.some(R => R.mode === 'sheet') ? 0 : Math.min(...slot.map(R => colNo(R.anchor))) - 1;
    const x = await rd(p), dr = /<drawing\b[^>]*r:id="([^"]+)"/.exec(x), dp = dr && pvRels(await rd(partRels(p)), p.replace(/[^/]+$/, ''))[dr[1]], L = [];
    if (dp) { const dx = await rd(dp), dl = pvRels(await rd(partRels(dp)), dp.replace(/[^/]+$/, '')); for (const a of dx.matchAll(/<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[^>]*>([\s\S]*?)<\/xdr:\1>/g)) { const g = n => +((new RegExp(`<xdr:from>[\\s\\S]*?<xdr:${n}>(\\d+)<`).exec(a[2]) || [])[1] || 0); if (g('col') < from) continue; for (const q of a[2].matchAll(/<a:blip\b[^>]*r:embed="([^"]+)"/g)) if (dl[q[1]] && zip.file(dl[q[1]])) L.push({ r: g('row'), c: g('col'), p: dl[q[1]] }); } }
    L.sort((a, b) => a.r - b.r || a.c - b.c); const cap = r => { const o = B.sheets[name] && B.sheets[name].get('A' + r); return o && typeof o.v === 'string' && /^\d+\. /.test(o.v) ? o.v.replace(/^\d+\. /, '').replace(/^로우데이터$/, '') : ''; };
    for (const q of L) { const u8 = await zip.file(q.p).async('uint8array'), k = fnv(u8); if (own.has(k) || seen.has(k)) continue; seen.add(k); try { out.pics.push(await picImage(new Blob([u8]), pic ? cap(q.r) : '')); } catch (e) { out.bad++; } }
    if (pic && known && B.sheets[name]) { const g = [], t = T.sheets[name]; let n = 0; for (const [r, mm] of B.sheets[name].rows()) for (const [c, o] of mm) { if (o.t === 'e' || o.v === null || o.v === '' || o.v === undefined) continue; const y = t.get(colName(c) + r); if (y && formTxt(y.v) === formTxt(o.v)) continue; if (L.length && c === 1 && /^\d+\. /.test(String(o.v))) continue; (g[r - 1] = g[r - 1] || [])[c - 1] = rawCell(o.v); n++; }   // 붙인 표: 표 모양 그대로 그림으로
      if (n > 3) { let G = rawTrim(Array.from(g, r => Array.from(r || [], v => v ?? ''))); while (G.length && G.every(r => (r[0] ?? '') === '')) G = G.map(r => r.slice(1)); G = G.filter(r => r.some(v => v !== '')); try { out.pics.push(...await picTable(G, '')); } catch (e) { out.bad++; } } } }
  return out;
}
const picsNew = R => (R.pics || []).some(g => !picsOf(R.f).some(p => p.k === g.k)), picsOnly = R => !!(R.pics && R.pics.length) && !(R.raws || []).length && !(R.vals || []).some(v => v[1] !== '');
async function picsFrom(f, R) {   // 엑셀에서 온 그림: 전에 엑셀에서 온 것은 갈고, 화면에서 넣은 것은 둠
  if (!R.pics || !R.pics.length) return 0; const w = wbOf(f), ks = new Set(R.pics.map(g => g.k)); for (const p of (w.pics || []).filter(p => p.from === 'file' && !ks.has(p.k))) { w.pics = w.pics.filter(x => x !== p); RAWP.delete(picKey(f, p)); await rawDb.del(picKey(f, p)); } return picPut(f, R.pics, 'file');
}
