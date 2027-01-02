// 폴더 화면(첫 화면 파일 브라우저)이 느린 드라이브에서도 버티는지: 측정 폴더 260개(올해 150 · 지난해 110) + 읽기 한 번에 40 ms 걸리는 드라이브
//   ① 목록이 뜬 뒤 보이는 줄의 상태가 곧 채워지고, 모든 측정의 상태를 읽는 데 오래 걸리지 않음 (보이는 줄부터 · 여러 개를 함께)
//   ② 상태를 읽는 동안 목록을 통째로 다시 만들지 않음 (줄이 그대로 → 스크롤·가리킨 줄·누름이 살아 있음) · 읽은 것은 다 읽기 전에도 이 PC에 남음
//   ③ 바뀐 것이 없으면 다시 그려도 줄을 새로 만들지 않음 · 누르는 사이에 다시 그려져도 누름이 빗나가지 않음
//   ④ 줄을 고르면(미리보기 + 펼침) 그 줄과 새로 나온 줄만 바뀜 · 저절로 다시 읽기(fwTick)는 보이는 폴더만 적게 읽음
//   ⑤ 들어갔다 바로 뒤로 가면 드라이브를 다시 읽지 않음 ⑥ 검색: 폴더를 여럿 함께 읽고, 글자를 더 쳐도 다시 훑지 않음
//   node verify_js/fw_perf.cjs <LABVAULT.html>        (지연 ms 를 바꾸려면 FW_LAT=40)
require('./_at.cjs');
const fs = require('fs'); const F = require('./_flow.cjs');
const LAT = +(process.env.FW_LAT || 40);
// 시험용 공유 폴더: 측정 폴더 하나 = 폴더.json · 시험기록부(항목 폴더 4 · 엑셀 2 · 측정.json) · 채취기록부(엑셀 1) · 성적서(발급한 것은 엑셀 1)
const FIX = async (o) => {
  const root = await navigator.storage.getDirectory(), enc = new TextEncoder();
  const fnv8 = u8 => { let h = 0x811c9dc5; for (let i = 0; i < u8.length; i++) { h ^= u8[i]; h = Math.imul(h, 0x01000193); } return (h >>> 0).toString(16).padStart(8, '0') + ':' + u8.length; };
  const sub = async parts => { let d = root; for (const q of parts) d = await d.getDirectoryHandle(q, { create: true }); return d; };
  const put = async (parts, name, data) => { const w = await (await (await sub(parts)).getFileHandle(name, { create: true })).createWritable(); await w.write(data); await w.close(); };
  const SITES = ['가람산업(주)', '(주)가나다', '견본산업(주)'], ITEMS = ['먼지', '황화수소', '염화수소', '암모니아'], P = '_프로그램용';
  const now = new Date(), Y = now.getFullYear(), iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`, items = [], pad = 'x'.repeat(9000);
  const one = async (y, i, n) => {
    const site = SITES[i % 3], stack = '#' + (1 + Math.floor(i / 3) % 40), first = new Date(y, 0, 4).getTime(), last = y === Y ? now.getTime() - 864e5 : new Date(y, 11, 27).getTime();
    const day = iso(new Date(first + (last - first) * (i / Math.max(1, n - 1)))), round = day + ' 회차', rid = 'R' + (Date.parse(day) + i * 1000).toString(36), fresh = y === Y && i >= n - 6, none = y === Y && i >= n - 2, no = fresh ? 0 : i + 1;
    const dir = no ? `${String(no).padStart(2, '0')}. ${site} ${stack}` : none ? `분석 전 ${site} ${stack}` : `채취 ${day.slice(2, 4)}. ${day.slice(5, 7)}. ${day.slice(8)}. ${site} ${stack}`;
    const base = [String(y), dir], issued = !fresh && (y !== Y || i < n - 25), done = !fresh && i < n - 12, tpl = ITEMS.map(t => `시험기록부_${t}.xlsx`), seen = {}, wb = {};
    await put([...base, P], '폴더.json', JSON.stringify({ site, round, stack, no, made: day + 'T01:00:00.000Z', rid }));
    for (let k = 0; k < ITEMS.length; k++) { const d = [...base, '시험기록부', `${String(k + 1).padStart(2, '0')}. ${ITEMS[k]}`]; await sub(d);
      if (k < 2) { const nm = `${day.slice(2).replace(/-/g, '')}_${ITEMS[k]}_${site}_${stack}_시험기록부.xlsx`, u8 = enc.encode('PK' + y + '/' + i + '/' + k + ' '.repeat(1500)); await put(d, nm, u8); seen[[site, round, '시험기록부', stack, d[3], nm].join('/')] = fnv8(u8) + '|own'; }
      if (done || (!none && k < 2)) wb[tpl[k]] = { on: true, date: day, days: [day] }; }
    if (!none) { const nm = `${day}_${site}_${stack}_시료채취기록부.xlsx`, u8 = enc.encode('PK sp ' + y + '/' + i + ' '.repeat(1500)); await put([...base, '채취기록부'], nm, u8); seen[[site, round, '채취기록부', stack, nm].join('/')] = fnv8(u8) + '|own'; } else await sub([...base, '채취기록부']);
    if (issued) await put([...base, '성적서'], `시험성적서_MAMO-${y}-${String(no).padStart(2, '0')}.xlsx`, enc.encode('PK rep ' + i + ' '.repeat(1500))); else await sub([...base, '성적서']);
    const info = { client: '수도권대기환경청 대기총량과', site, stack, sample: none ? '' : day, receipt: day, tester: '오설록', manager: '오설록', repno: no ? `MAMO-${y}-${String(no).padStart(2, '0')}` : '', permit: Object.fromEntries(tpl.map(f => [f + '|2', '10'])), sel: {}, files: tpl, notes: [], ord: Object.fromEntries(tpl.map((f, k) => [f, [k + 1]])) };
    const entry = { v: 1, lay: 1, job: { id: 'J' + i, at: day + 'T01:00:00.000Z', site, stack, files: none ? [] : [{ name: 'sp.xlsx', day, idays: [] }], std: {}, hol: '' }, samp: {}, sug: {}, wb, xl: { pad } };
    await put([...base, '시험기록부', P], '측정.json', JSON.stringify({ app: '시험기록부', version: '3.0.0', id: 'M' + y + i, round: rid, saved: new Date(Date.parse(day) + 9 * 36e5).toISOString(), who: '오설록', head: { date: day, site, stack, round: day, files: [] }, info, entry, files: {}, seen }, null, 1));
    items.push({ y: String(y), dir, site, round, stack, no, rid });
  };
  for (let i = 0; i < o.nLast; i++) await one(Y - 1, i, o.nLast);
  for (let i = 0; i < o.nThis; i++) await one(Y, i, o.nThis);
  for (const y of [Y - 1, Y]) for (const s of SITES) await put([String(y), '허가증', s], '허가증.pdf', '%PDF-1.4\n%%EOF');
  await put([P], '측정목록.json', JSON.stringify({ v: 1, items }, null, 1)); await put(['기타'], '메모.txt', '오설록이 남긴 글'); await put([], '읽어보기.txt', 'LABVAULT 공유 폴더');
  return { n: items.length, y: String(Y), y0: String(Y - 1) };
};
// 드라이브 지연: 폴더 열기 · 파일 찾기 · 목록 읽기 · 파일 정보 읽기마다 한 번씩 (모든 틀에) + 맨 위 창에서 센 읽기 횟수 · 목록 안에 새로 만들어진 줄 수
const INIT = () => {
  if (typeof FileSystemDirectoryHandle === 'undefined') return; let T = window; try { if (window.top.document) T = window.top; } catch (e) {}
  let lat0 = 0; try { lat0 = +(localStorage.getItem('__lat') || 0); } catch (e) {}
  const S = T.__fs || (T.__fs = { lat: lat0, n: 0, rows: 0 }), wait = () => { if (window === T) S.n++; return S.lat ? new Promise(r => setTimeout(r, S.lat)) : null; };
  const D = FileSystemDirectoryHandle.prototype, G = FileSystemFileHandle.prototype;
  const gd = D.getDirectoryHandle; D.getDirectoryHandle = async function (...a) { const w = wait(); if (w) await w; return gd.apply(this, a); };
  const gf = D.getFileHandle; D.getFileHandle = async function (...a) { const w = wait(); if (w) await w; return gf.apply(this, a); };
  for (const m of ['entries', 'values', 'keys']) { const o = D[m]; D[m] = function (...a) { const it = o.apply(this, a); let first = true; return { next: async () => { if (first) { first = false; const w = wait(); if (w) await w; } return it.next(); }, return: v => (it.return ? it.return(v) : Promise.resolve({ done: true, value: v })), [Symbol.asyncIterator]() { return this; } }; }; }
  const g = G.getFile; G.getFile = async function () { const w = wait(); if (w) await w; return g.call(this); };
  if (window !== T) return;
  document.addEventListener('DOMContentLoaded', () => { const mo = new MutationObserver(rs => { for (const r of rs) for (const n of r.addedNodes) if (n.nodeType === 1) S.rows += n.matches('[data-fw-p]') ? 1 : n.querySelectorAll('[data-fw-p]').length; }); const go = () => { const m = document.getElementById('fwMain'); if (m) mo.observe(m, { childList: true, subtree: true }); else setTimeout(go, 30); }; go(); });
};
(async () => {
  const R = F.report('fw_perf'); const T = await F.start(); await T.ctx.addInitScript(INIT);
  try {
    const p = await T.newPage(true);
    const fx = await p.evaluate(FIX, { nThis: 150, nLast: 110 }); await p.evaluate(lat => { localStorage.removeItem('lv-meta-v1'); localStorage.setItem('__lat', String(lat)); }, LAT);
    const N = () => p.evaluate(() => ({ n: window.__fs.n, rows: window.__fs.rows }));
    const until = async (fn, arg, ms) => { const t = Date.now(); try { await p.waitForFunction(fn, arg, { timeout: ms, polling: 50 }); return Date.now() - t; } catch (e) { return null; } };
    const calm = () => p.evaluate(() => { NEWS.off = Date.now() + 9e8; AUTO.next = AUTO.per = Date.now() + 9e8; });   // 뒤에서 도는 새 파일 확인·허가증 확인은 세지 않음
    // ① 찬 시작 (이 PC에 읽어 둔 상태 없음)
    await p.reload(); const t0 = Date.now(); await p.waitForSelector('#fwMain .fw-row[data-fw-p]', { timeout: 30000 }); const tRows = Date.now() - t0;
    await p.evaluate(() => { const r = document.querySelectorAll('#fwMain .fw-row.d[data-fw-p]')[3]; r.__keep = 1; window.__keepP = r.dataset.fwP; });
    const tVis = await until(() => { const box = document.querySelector('#fwMain .fw-list'); if (!box) return false; const b = box.getBoundingClientRect(), rs = [...box.querySelectorAll('.fw-row.d[data-fw-p]')].filter(x => { const q = x.getBoundingClientRect(); return q.bottom > b.top && q.top < b.bottom && JSON.parse(x.dataset.fwP).length === 2 && /^\d{4}$/.test(JSON.parse(x.dataset.fwP)[0]) && JSON.parse(x.dataset.fwP)[1] !== '허가증'; }); return rs.length > 5 && rs.every(x => x.children[3].textContent.trim()); }, null, 15000);
    R.chk(tRows < 8000, `① 목록이 뜸 (${LAT} ms 드라이브)`, { ms: tRows });
    R.chk(tVis !== null && tRows + tVis < 7000, '① 보이는 줄의 상태가 7초 안에 채워짐', { ms: tVis === null ? null : tRows + tVis });
    await p.waitForTimeout(Math.max(0, 6500 - (Date.now() - t0)));
    const kept = await p.evaluate(() => { try { return Object.keys(JSON.parse(localStorage.getItem('lv-meta-v1') || '{}')).length; } catch (e) { return -1; } });
    R.chk(kept >= 20, '② 다 읽기 전에도 읽은 상태가 이 PC에 남음 (6.5초 뒤)', { kept });
    const tAll = await until(() => { const y = fwYears()[0], ms = (FW.ms || []).filter(m => m.y === y); return ms.length > 5 && ms.every(m => FW.meta[m.y + '/' + m.dir]); }, null, Math.max(1000, 26000 - (Date.now() - t0)));
    const c1 = await N(), st1 = await p.evaluate(() => { const r = [...document.querySelectorAll('#fwMain .fw-row.d[data-fw-p]')].find(x => x.dataset.fwP === window.__keepP); return { same: !!r && r.__keep === 1, rows: document.querySelectorAll('#fwMain [data-fw-p]').length, meta: Object.keys(FW.meta).length }; });
    R.chk(tAll !== null, '① 올해 측정 150개의 상태를 26초 안에 모두 읽음', { ms: tAll === null ? null : Date.now() - t0, meta: st1.meta });
    R.chk(c1.rows <= st1.rows * 3, '② 상태를 읽는 동안 목록을 통째로 다시 만들지 않음 (새로 만든 줄 수)', { made: c1.rows, rows: st1.rows });
    R.chk(st1.same, '② 처음 그린 줄이 그대로 남아 있음 (같은 요소)', st1);
    // ③ 바뀐 것이 없을 때 · 누르는 사이에 다시 그릴 때
    await until(() => { const y = fwYears()[0], ms = (FW.ms || []).filter(m => m.y === y); return ms.every(m => FW.meta[m.y + '/' + m.dir]); }, null, 60000); await p.waitForTimeout(1500); await calm();
    await p.evaluate(() => { document.querySelector('#fwMain .fw-list').scrollTop = 900; }); const a3 = await N();
    const s3 = await p.evaluate(async () => { await fwLoad(); await new Promise(r => setTimeout(r, 300)); return { top: document.querySelector('#fwMain .fw-list').scrollTop }; }); const b3 = await N();
    R.chk(b3.rows - a3.rows === 0 && s3.top === 900, '③ 바뀐 것 없이 다시 읽으면 줄을 새로 만들지 않고 스크롤도 그대로', { made: b3.rows - a3.rows, top: s3.top });
    const pos = async i => p.evaluate(i => { const box = document.querySelector('#fwMain .fw-list'), b = box.getBoundingClientRect(), r = [...box.querySelectorAll('.fw-row.d:not(.on)[data-fw-p]')].filter(x => { const q = x.getBoundingClientRect(), k = JSON.parse(x.dataset.fwP); return q.top > b.top + 60 && q.bottom < b.bottom - 60 && k.length === 2 && k[1] !== '허가증'; }).slice(i)[0] || [...box.querySelectorAll('.fw-row.d.on[data-fw-p]')][0], q = r.querySelector('.n').getBoundingClientRect(); r.__keep = 2; return { x: q.left + 30, y: q.top + q.height / 2, p: r.dataset.fwP, name: JSON.parse(r.dataset.fwP)[1] }; }, i);
    const r1 = await pos(2); await p.mouse.move(r1.x, r1.y); await p.mouse.down();
    await p.evaluate(() => { const k = Object.keys(FW.meta).find(k => /^\d{4}\/0?7\. /.test(k)) || Object.keys(FW.meta)[5]; FW.meta[k] = Object.assign({}, FW.meta[k], { saved: new Date().toISOString() }); fwPaint(); });   // 누르고 있는 사이에 다른 줄이 바뀌어 다시 그려짐
    await p.mouse.up(); await p.waitForTimeout(200);
    const s4 = await p.evaluate(() => ({ dsel: FW.dsel })); await until(q => { const o = [...document.querySelectorAll('#fwMain .fw-row.op')].find(x => x.dataset.fwP === q); return !!o && !!o.nextElementSibling && /--d:\s*1/.test(o.nextElementSibling.getAttribute('style') || ''); }, r1.p, 5000); await p.waitForTimeout(300);
    R.chk(s4.dsel === r1.name, '③ 누르는 사이에 목록이 다시 그려져도 누른 줄이 골라짐', { want: r1.name, got: s4.dsel });
    // ④ 고르기 = 미리보기 + 그 측정 펼침: 그 줄은 그대로, 새로 나온 줄만 만들어짐
    const a5 = await N(), r2 = await pos(5); await p.mouse.click(r2.x, r2.y);
    const tK = await until(q => { const o = [...document.querySelectorAll('#fwMain .fw-row.op')].find(x => x.dataset.fwP === q); return !!o && !!o.nextElementSibling && /--d:\s*1/.test(o.nextElementSibling.getAttribute('style') || ''); }, r2.p, 8000); await p.waitForTimeout(300);
    const b5 = await N(), s5 = await p.evaluate(q => { const o = [...document.querySelectorAll('#fwMain .fw-row[data-fw-p]')].find(x => x.dataset.fwP === q); return { same: !!o && o.__keep === 2, on: !!o && o.classList.contains('on'), pv: !!document.querySelector('#fwPv .fp-sum h3') }; }, r2.p);
    R.chk(tK !== null && s5.on && s5.pv, '④ 줄을 고르면 미리보기가 뜨고 그 측정이 펼쳐짐', { ms: tK, s5 });
    R.chk(s5.same && b5.rows - a5.rows <= 12, '④ 고른 줄은 그대로이고 새로 나온 줄만 만들어짐', { same: s5.same, made: b5.rows - a5.rows });
    // 저절로 다시 읽기: 펼친 폴더까지 보이는 폴더만, 손잡이를 기억해 적게 읽음 · 바뀐 것이 없으면 그리지 않음
    await p.evaluate(async q => { const m = JSON.parse(q); await fwToggle([...m, '시험기록부']); const it = (FW.kids[JSON.stringify([...m, '시험기록부'])] || []).find(x => x.kind === 'directory'); if (it) await fwToggle([...m, '시험기록부', it.name]); }, r2.p); await p.waitForTimeout(600); await calm();
    const tick = async () => { await p.evaluate(async () => { for (let i = 0; i < 200 && fwTick.busy; i++) await new Promise(r => setTimeout(r, 50)); }); const a = await N(); await p.evaluate(async () => { fwTick.at = 0; await fwTick(); }); return [a, await N()]; };   // 돌고 있던 것이 끝난 뒤에 잼
    let [a6, b6] = await tick(); { const [a, b] = await tick(); if (b.n - a.n > 0 && (b.n - a.n < b6.n - a6.n || b6.n === a6.n)) { a6 = a; b6 = b; } }   // 두 번 재서 적은 쪽 (연결 상태 확인이 겹치면 몇 번 더 읽힘)
    R.chk(b6.n - a6.n > 0 && b6.n - a6.n <= 11 && b6.rows === a6.rows, '④ 저절로 다시 읽기 한 번: 읽기 11번 이하 · 다시 그리지 않음 (맨 위 · 올해 · 펼친 측정 · 시험기록부 · 항목 폴더)', { reads: b6.n - a6.n, made: b6.rows - a6.rows });
    // ⑤ 폴더에 들어갔다 바로 뒤로: 방금 읽은 목록을 씀
    const r3 = await pos(8); await p.mouse.dblclick(r3.x, r3.y); const tIn = await until(q => JSON.stringify(FW.path) === q && !!document.querySelector('#fwMain [data-fw-p]') && JSON.parse(document.querySelector('#fwMain [data-fw-p]').dataset.fwP).length === 3, r3.p, 10000);
    await p.waitForTimeout(700); const a7 = await N(); await p.click('#fwBack'); const tBack = await until(() => !FW.path.length && document.querySelectorAll('#fwMain .fw-row[data-fw-p]').length > 20, null, 10000); await p.waitForTimeout(300); const b7 = await N();
    R.chk(tIn !== null && tIn < 2500, '⑤ 두 번 눌러 측정 폴더에 들어감', { ms: tIn });
    R.chk(tBack !== null && tBack < 700 && b7.n - a7.n <= 20, '⑤ 바로 뒤로 가면 폴더 목록을 다시 읽지 않고 곧 뜸 (읽기 = 측정 목록 + 고른 측정의 상태뿐)', { ms: tBack, reads: b7.n - a7.n });
    // ⑥ 검색 (지난해 폴더 안, 측정 110개): 여럿 함께 읽음 · 글자를 더 쳐도 다시 훑지 않음
    await p.evaluate(y => { FW.path = [y]; FW.site = ''; FW.dsel = null; FW.file = null; return fwLoad(); }, fx.y0); await p.waitForTimeout(300); await calm();
    const a8 = await N(); await p.click('#fwQ'); await p.keyboard.type('가람'); const tHit = await until(() => !!FW.hits && FW.part !== 'day' && FW.hits.length > 0 && !!document.querySelector('#fwMain .fw-row.hit'), null, 22000); const b8 = await N();
    R.chk(tHit !== null, '⑥ 「가람」 검색 결과가 22초 안에 나옴', { ms: tHit, reads: b8.n - a8.n });
    if (tHit !== null) { await p.keyboard.type(' #12'); const tMore = await until(() => !!FW.hits && FW.part !== 'day' && FW.q === '가람 #12' && FW.hits.length > 0 && FW.hits.every(x => /가람/.test(x.name) && /#12/.test(x.name)), null, 6000); const c8 = await N(); const hs = await p.evaluate(() => ({ n: FW.hits.length, file: FW.hits.filter(x => x.kind === 'file').every(x => x.mod > 0 && x.size > 0), rows: document.querySelectorAll('#fwMain .fw-row.hit').length }));
      R.chk(tMore !== null && tMore < 3000 && c8.n - b8.n <= 60, '⑥ 글자를 더 치면 다시 훑지 않고 곧 걸러짐', { ms: tMore, reads: c8.n - b8.n });
      R.chk(hs.n > 0 && hs.n === hs.rows && hs.file, '⑥ 찾은 것이 목록에 나오고 파일의 날짜·크기가 채워짐', hs); }
    else { R.chk(false, '⑥ 글자를 더 치면 다시 훑지 않고 곧 걸러짐', 'skip'); R.chk(false, '⑥ 찾은 것이 목록에 나오고 파일의 날짜·크기가 채워짐', 'skip'); }
    R.chk(!T.errs.length, '오류 없음', T.errs.slice(0, 3));
  } catch (e) { console.log('ERR ' + (e && e.stack || e)); R.chk(false, '끝까지 돎', String(e).slice(0, 300)); }
  finally { R.done(); await T.close(); }
})();
