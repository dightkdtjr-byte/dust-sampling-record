// 홈·폴더 화면이 느린 공유 폴더(네트워크 드라이브)에서 폴더·파일을 쓸데없이 다시 읽지 않는지 — 시간이 아니라 「읽은 횟수」로 봄 (횟수가 늘면 실패)
//   ① 깊은 폴더를 다시 읽을 때 맨 위부터 한 칸씩 다시 묻지 않음 (폴더 손잡이 기억)
//   ② 측정 목록 다시 훑기(측정 폴더마다 폴더.json 읽기)는 측정 폴더 자리(맨 위·연도)의 폴더가 늘거나 줄 때만: 기타 폴더에 파일·폴더가 생긴 것, 새 폴더, 파일 넣기·옮기기·삭제로는 훑지 않음
//      그래도 다른 PC가 넣은 파일·만든 측정 폴더·지운 측정 폴더는 저절로 보임
//   ③ 보이는 폴더의 파일 날짜·크기는 이름이 그대로면 20초에 한 번만 다시 물음. 바뀐 크기는 그 안에 보임
//   ④ 여러 개 옮기기: 받는 폴더 목록은 한 번만 읽고, 파일마다 찾는 횟수가 줄어듦. 같은 이름 둘을 함께 옮겨도 서로 덮지 않음
//   ⑤ 측정.json 은 날짜·크기가 그대로면 내용을 받지 않음 (상태 다시 읽기 · 새 파일 확인). 바뀐 것은 받음
//   ⑥ 손을 대지 않고 3분 넘게 두면 저절로 다시 읽기가 드물어지고, 다시 손을 대면 바로 읽음
//   node verify_js/lag_shell.cjs <LABVAULT.html>
const F = require('./_flow.cjs');
const FIX = async () => {
  const root = await navigator.storage.getDirectory(), enc = new TextEncoder(), P = '_프로그램용';
  const fnv8 = u8 => { let h = 0x811c9dc5; for (let i = 0; i < u8.length; i++) { h ^= u8[i]; h = Math.imul(h, 0x01000193); } return (h >>> 0).toString(16).padStart(8, '0') + ':' + u8.length; };
  const sub = async parts => { let d = root; for (const q of parts) d = await d.getDirectoryHandle(q, { create: true }); return d; };
  const put = async (parts, name, data) => { const w = await (await (await sub(parts)).getFileHandle(name, { create: true })).createWritable(); await w.write(data); await w.close(); };
  const SITES = ['가람산업(주)', '(주)가나다', '견본산업(주)'], ITEMS = ['먼지', '황화수소', '염화수소'], now = new Date(), Y = now.getFullYear(), iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`, items = [];
  for (let i = 0; i < 12; i++) { const site = SITES[i % 3], stack = '#' + (1 + Math.floor(i / 3)), day = iso(new Date(now.getTime() - (14 - i) * 864e5)), round = day + ' 회차', rid = 'R' + i, no = i + 1, dir = `${String(no).padStart(2, '0')}. ${site} ${stack}`, base = [String(Y), dir], tpl = ITEMS.map(t => `시험기록부_${t}.xlsx`), seen = {}, wb = {};
    await put([...base, P], '폴더.json', JSON.stringify({ site, round, stack, no, made: day + 'T01:00:00.000Z', rid }));
    for (let k = 0; k < ITEMS.length; k++) { const d = [...base, '시험기록부', `${String(k + 1).padStart(2, '0')}. ${ITEMS[k]}`], nm = `${day.slice(2).replace(/-/g, '')}_${ITEMS[k]}_${site}_${stack}_시험기록부.xlsx`, u8 = enc.encode('PK' + i + '/' + k + ' '.repeat(600)); await put(d, nm, u8); seen[[site, round, '시험기록부', stack, d[3], nm].join('/')] = fnv8(u8) + '|own'; wb[tpl[k]] = { on: true, date: day, days: [day] }; }
    { const nm = `${day}_${site}_${stack}_시료채취기록부.xlsx`, u8 = enc.encode('PK sp ' + i + ' '.repeat(600)); await put([...base, '채취기록부'], nm, u8); seen[[site, round, '채취기록부', stack, nm].join('/')] = fnv8(u8) + '|own'; }
    await sub([...base, '성적서']);
    const info = { client: '수도권대기환경청 대기총량과', site, stack, sample: day, receipt: day, tester: '오설록', manager: '오설록', repno: `MAMO-${Y}-${String(no).padStart(3, '0')}`, permit: {}, sel: {}, files: tpl, notes: [], ord: Object.fromEntries(tpl.map((f, k) => [f, [k + 1]])) };
    const entry = { v: 1, lay: 1, job: { id: 'J' + i, at: day + 'T01:00:00.000Z', site, stack, files: [{ name: 'sp.xlsx', day, idays: [] }], std: {}, hol: '' }, samp: {}, sug: {}, wb };
    await put([...base, '시험기록부', P], '측정.json', JSON.stringify({ app: '시험기록부', version: '3.0.0', id: 'M' + i, round: rid, saved: new Date(Date.parse(day) + 9 * 36e5).toISOString(), who: '오설록', head: { date: day, site, stack, round: day, files: [] }, info, entry, files: {}, seen }, null, 1));
    items.push({ y: String(Y), dir, site, round, stack, no, rid }); }
  await put([P], '측정목록.json', JSON.stringify({ v: 1, items }, null, 1)); await put([], '읽어보기.txt', 'LABVAULT 공유 폴더');
  for (let i = 0; i < 12; i++) await put(['기타', '자료'], `자료 ${String(i + 1).padStart(2, '0')}.txt`, '글 ' + i); await sub(['기타', '옮길곳']);
  await put(['기타', '가'], '같음.txt', '가의 글'); await put(['기타', '나'], '같음.txt', '나의 글 더 김');
  return { y: String(Y), n: items.length, first: items[0], last: items[11] };
};
// 읽은 횟수 세기 (맨 위 창): n 모두 · dir 폴더 찾기 · ls 목록 · fh 파일 찾기 · file 파일 정보 · mf 폴더.json 찾기 · names 파일 이름마다 찾은 횟수
const INIT = () => {
  if (typeof FileSystemDirectoryHandle === 'undefined' || window !== window.top) return;
  const S = window.__c = { on: true, n: 0, dir: 0, ls: 0, fh: 0, file: 0, mf: 0, names: {}, lsOf: {} }, D = FileSystemDirectoryHandle.prototype, G = FileSystemFileHandle.prototype, cr = a => !!(a[1] && a[1].create);
  const gd = D.getDirectoryHandle; D.getDirectoryHandle = function (...a) { if (S.on && !cr(a)) { S.n++; S.dir++; } return gd.apply(this, a); };
  const gf = D.getFileHandle; D.getFileHandle = function (...a) { if (S.on) { S.names[a[0]] = (S.names[a[0]] || 0) + 1; if (!cr(a)) { S.n++; S.fh++; if (a[0] === '폴더.json') S.mf++; } } return gf.apply(this, a); };
  for (const m of ['entries', 'values', 'keys']) { const o = D[m]; D[m] = function (...a) { if (S.on) { S.n++; S.ls++; S.lsOf[this.name] = (S.lsOf[this.name] || 0) + 1; } return o.apply(this, a); }; }
  D[Symbol.asyncIterator] = D.entries;
  const g = G.getFile; G.getFile = function () { if (S.on) { S.n++; S.file++; S.names['@' + this.name] = (S.names['@' + this.name] || 0) + 1; } return g.call(this); };
};
(async () => {
  const R = F.report('lag_shell'); const T = await F.start(); await T.ctx.addInitScript(INIT);
  try {
    const p = await T.newPage(true); const fx = await p.evaluate(FIX); await p.evaluate(() => localStorage.removeItem('lv-meta-v1')); const Y = fx.y;
    const C = () => p.evaluate(() => JSON.parse(JSON.stringify(window.__c)));
    const ext = (fn, arg) => p.evaluate(async ([src, arg]) => { const S = window.__c; S.on = false; try { const root = await navigator.storage.getDirectory(), sub = async (parts, create = true) => { let d = root; for (const q of parts) d = await d.getDirectoryHandle(q, { create }); return d; }, put = async (parts, name, data) => { const w = await (await (await sub(parts)).getFileHandle(name, { create: true })).createWritable(); await w.write(data); await w.close(); }; return await (0, eval)('(' + src + ')')({ root, sub, put }, arg); } finally { S.on = true; } }, [fn.toString(), arg]);   // 다른 PC·탐색기가 한 일 (세지 않음)
    const until = async (fn, arg, ms = 15000) => { const t = Date.now(); try { await p.waitForFunction(fn, arg, { timeout: ms, polling: 50 }); return Date.now() - t; } catch (e) { return null; } };
    const calm = () => p.evaluate(() => { NEWS.off = Date.now() + 9e8; AUTO.next = AUTO.per = Date.now() + 9e8; });
    const settle = async (q = 1200) => { let last = -1, at = Date.now(); for (const t0 = Date.now(); Date.now() - t0 < 20000;) { const n = (await C()).n; if (n !== last) { last = n; at = Date.now(); } if (Date.now() - at >= q) return; await p.waitForTimeout(100); } };
    const rows = () => p.evaluate(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].map(r => JSON.parse(r.dataset.fwP).join('/')));
    const goto = async path => { await p.evaluate(q => { FW.path = q; FW.dsel = null; FW.file = null; FW.many = new Map(); return fwLoad(); }, path); await until(q => JSON.stringify(FW.path) === q && !fwWait() && document.querySelector('#fwMain').__path === q, JSON.stringify(path)); };
    const rowAt = (path) => p.evaluate(k => { const r = [...document.querySelectorAll('#fwMain [data-fw-p]')].find(x => x.dataset.fwP === k); if (!r) return null; r.scrollIntoView({ block: 'center' }); const b = (r.querySelector('.n') || r).getBoundingClientRect(); return { x: b.left + 20, y: b.top + b.height / 2 }; }, JSON.stringify(path));
    const pick = async (dir, a, b) => { const r1 = await rowAt([...dir, a]); await p.mouse.click(r1.x, r1.y); const r2 = await rowAt([...dir, b]); await p.keyboard.down('Shift'); await p.mouse.click(r2.x, r2.y); await p.keyboard.up('Shift'); };
    await p.reload(); await until(() => typeof FW !== 'undefined' && FW.open && !fwWait() && document.querySelectorAll('#fwMain .fw-row[data-fw-p]').length >= 12, null, 60000);
    await until(() => (FW.ms || []).length === 12 && FW.ms.every(m => (FW.meta[m.y + '/' + m.dir] || {}).saved), null, 60000); await calm(); await settle();
    R.chk((await p.evaluate(() => FW.ms.length)) === 12, '측정 12개가 목록에 뜸', await p.evaluate(() => FW.ms.length));

    // ① 깊은 폴더: 두 번째부터는 마지막 칸만 물음
    { const deepP = [Y, fx.first.dir, '시험기록부', '01. 먼지']; const a = await C(); const n1 = await p.evaluate(async q => (await LVShare.list(LVShare.raw(await LVShare.ready(false)), q)).length, deepP); const b = await C(); const n2 = await p.evaluate(async q => (await LVShare.list(LVShare.raw(await LVShare.ready(false)), q)).length, deepP); const c = await C();
      R.chk(n1 === 1 && n2 === 1 && c.dir - b.dir === 1 && b.dir - a.dir <= 4, '깊은 폴더를 다시 읽을 때 폴더 찾기 1번 (맨 위부터 다시 걷지 않음)', [b.dir - a.dir, c.dir - b.dir]);
      const gone = await p.evaluate(async q => { try { await LVShare.sub(LVShare.raw(await LVShare.ready(false)), q, false); return 'has'; } catch (e) { return e.name; } }, [Y, fx.first.dir, '시험기록부', '없는 폴더']);
      R.chk(gone === 'NotFoundError', '없는 폴더는 전과 같이 「없음」', gone);
      await ext(async ({ root }, [y, d]) => { const a = await (await root.getDirectoryHandle(y)).getDirectoryHandle(d), s = await a.getDirectoryHandle('시험기록부'); await s.removeEntry('01. 먼지', { recursive: true }); const n = await s.getDirectoryHandle('01. 먼지', { create: true }); const w = await (await n.getFileHandle('새로.txt', { create: true })).createWritable(); await w.write('x'); await w.close(); }, [Y, fx.first.dir]);
      const again = await p.evaluate(async q => (await LVShare.list(LVShare.raw(await LVShare.ready(false)), q)).map(x => x.name).join(), deepP);
      R.chk(again === '새로.txt', '지웠다 다시 만든 폴더도 새 내용으로 읽음', again); }

    // ② 기타 폴더에 다른 PC가 파일·폴더를 넣음 → 저절로 보이고, 측정 목록은 다시 훑지 않음
    await goto(['기타']); await settle(); let a = await C();
    await ext(async ({ put }) => { for (let i = 0; i < 6; i++) await put(['기타'], `다른 PC ${i + 1}.txt`, '글'); });
    let ms = await until(() => document.querySelectorAll('#fwMain [data-fw-p]').length && [...document.querySelectorAll('#fwMain [data-fw-p]')].filter(r => /다른 PC/.test(r.dataset.fwP)).length === 6); await settle(); let b = await C();
    R.chk(ms !== null, '기타 폴더에 다른 PC가 넣은 파일 6개가 저절로 보임', ms); R.chk(b.mf - a.mf === 0, '그때 측정 목록을 다시 훑지 않음 (폴더.json 읽기 0)', b.mf - a.mf);
    a = await C(); await ext(async ({ sub }) => { await sub(['기타', '손으로 만든 폴더']); });
    ms = await until(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].some(r => /손으로 만든 폴더/.test(r.dataset.fwP))); await settle(); b = await C();
    R.chk(ms !== null && b.mf - a.mf === 0, '기타 안에 생긴 폴더도 저절로 보이고 측정 목록은 훑지 않음', [ms, b.mf - a.mf]);
    // 연도 폴더에 측정 폴더가 생김(다른 PC가 목록 파일 없이 폴더만 복사) → 훑어서 측정으로 뜸 · 지우면 사라짐
    await goto([]); await settle(); a = await C(); const t1 = await p.evaluate(() => fwTick.n || 0);
    await ext(async ({ put }, y) => { await put([y, '13. 가람산업(주) #9', '_프로그램용'], '폴더.json', JSON.stringify({ site: '가람산업(주)', round: '2026-12-01 회차', stack: '#9', no: 13, made: '2026-12-01T01:00:00.000Z', rid: 'R99' })); }, Y);
    ms = await until(() => (FW.ms || []).some(m => m.stack === '#9') && [...document.querySelectorAll('#fwMain [data-fw-p]')].some(r => /13\. 가람산업/.test(r.dataset.fwP)), null, 20000); await settle(); b = await C();
    R.chk(ms !== null && b.mf - a.mf >= 13 && (await p.evaluate(() => fwTick.n || 0)) === t1 + 1, '연도 폴더에 측정 폴더가 생기면 한 번 훑어 목록에 뜸', [ms, b.mf - a.mf]);
    await ext(async ({ root }, y) => { await (await root.getDirectoryHandle(y)).removeEntry('13. 가람산업(주) #9', { recursive: true }); }, Y);
    ms = await until(() => (FW.ms || []).length === 12 && ![...document.querySelectorAll('#fwMain [data-fw-p]')].some(r => /13\. 가람산업/.test(r.dataset.fwP)), null, 20000);
    R.chk(ms !== null, '측정 폴더를 지우면 목록에서 사라짐', ms); await settle();
    // 맨 위에 파일만 생김 → 보이되 훑지 않음
    a = await C(); await ext(async ({ put }) => { await put([], '맨 위 글.txt', '글'); }); ms = await until(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].some(r => /맨 위 글/.test(r.dataset.fwP))); await settle(); b = await C();
    R.chk(ms !== null && b.mf - a.mf === 0, '맨 위에 파일만 생긴 것으로는 측정 목록을 훑지 않음', [ms, b.mf - a.mf]);

    // ③ 파일 12개가 보이는 폴더: 가만히 두면 파일 정보는 20초에 한 번만
    await goto(['기타', '자료']); await settle(); await p.waitForTimeout(500); a = await C(); const k0 = await p.evaluate(() => fwTick.mods || 0); await p.waitForTimeout(11000); b = await C();
    R.chk(b.file - a.file <= 14 && b.ls - a.ls >= 4, '11초 동안 목록은 여러 번 읽되 파일 정보 읽기는 14번 이하 (전에는 볼 때마다 파일 수만큼)', { file: b.file - a.file, ls: b.ls - a.ls, mods: (await p.evaluate(() => fwTick.mods || 0)) - k0 });
    await ext(async ({ put }) => { await put(['기타', '자료'], '자료 03.txt', '다른 PC가 길게 고쳐 쓴 글 '.repeat(40)); });
    ms = await until(() => { const x = (FW.cols[FW.cols.length - 1] || { items: [] }); const it = (x.items || x.xs || []).find(i => i.name === '자료 03.txt'); return !!it && it.size > 500; }, null, 32000);
    R.chk(ms !== null, '다른 PC가 고친 파일의 크기는 30초 안에 저절로 바뀜', ms);

    // ④ 5개 옮기기: 측정 목록 훑지 않음 · 받는 폴더 목록 한 번 · 파일마다 찾기 2번
    await settle(); await pick(['기타', '자료'], '자료 05.txt', '자료 09.txt'); await p.keyboard.press('Control+x'); await goto(['기타', '옮길곳']); await settle(); a = await C(); const m0 = await p.evaluate(() => fwMoveTo.n || 0);
    await p.keyboard.press('Control+v'); ms = await until(() => document.querySelectorAll('#fwMain [data-fw-k="file"]').length === 5 && !LVShare.busyOn(), null, 30000); b = await C(); await settle(); const b2 = await C();
    const fhN = [5, 6, 7, 8, 9].reduce((s, i) => s + (b.names[`자료 0${i}.txt`] || 0) - (a.names[`자료 0${i}.txt`] || 0), 0);
    R.chk(ms !== null && (await p.evaluate(() => fwMoveTo.n || 0)) === m0 + 1, '붙여넣기로 5개가 옮겨짐', ms);
    R.chk(fhN <= 10, '옮기는 파일마다 파일 찾기 2번 (전에는 3번)', fhN); R.chk(b2.mf - a.mf === 0, '옮긴 뒤 측정 목록을 훑지 않음', b2.mf - a.mf);
    R.chk((b.lsOf['옮길곳'] || 0) - (a.lsOf['옮길곳'] || 0) <= 4, '받는 폴더 목록 읽기 4번 이하 (전에는 파일마다 한 번 더)', (b.lsOf['옮길곳'] || 0) - (a.lsOf['옮길곳'] || 0));
    const left = await ext(async ({ sub }) => { const names = async q => { const o = []; for await (const [n] of (await sub(q, false)).entries()) o.push(n); return o.sort(); }; const f = await (await (await sub(['기타', '옮길곳'], false)).getFileHandle('자료 07.txt')).getFile(); return { from: await names(['기타', '자료']), to: await names(['기타', '옮길곳']), text: await f.text() }; });
    R.chk(left.to.length === 5 && left.from.length === 7 && !left.from.includes('자료 07.txt') && left.text === '글 6', '옮긴 파일은 받는 폴더에만 있고 내용이 그대로', [left.from.length, left.to.length, left.text]);
    // 같은 이름 둘을 함께 옮김: 하나만 가고, 다른 하나는 제자리에 남음
    const twin = await p.evaluate(async () => { const h = LVShare.raw(await LVShare.ready(false)), memo = new Map(), to = ['기타', '옮길곳']; const r = await Promise.all([LVShare.move(h, ['기타', '가'], '같음.txt', false, to, () => false, memo), LVShare.move(h, ['기타', '나'], '같음.txt', false, to, () => false, memo)]); const has = async q => (await LVShare.list(h, q)).some(x => x.name === '같음.txt'); return { r: r.map(x => x && (x.stop || x.name)), a: await has(['기타', '가']), b: await has(['기타', '나']), to: await LVShare.readText(h, to, '같음.txt') }; });
    R.chk(twin.r.join() === '같음.txt,no' && !twin.a && twin.b && twin.to === '가의 글', '같은 이름 둘을 함께 옮기면 먼저 것만 가고 나중 것은 묻고 제자리에 남음', twin);

    // 새 폴더 · 파일 넣기 · 삭제: 측정 목록 훑지 않음
    await p.evaluate(() => fwLoad()); await settle(); a = await C(); T.dialogs.length = 0; await p.click('#fwBar [data-fw-do="new"]'); ms = await until(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].some(r => /시험자/.test(r.dataset.fwP)) && !LVShare.busyOn()); await settle(); b = await C();
    R.chk(ms !== null && b.mf - a.mf === 0, '새 폴더: 만들어지고 측정 목록을 훑지 않음', [ms, b.mf - a.mf, b.n - a.n]);
    a = await C(); const d0 = await p.evaluate(() => fwDrop.n || 0);
    await p.evaluate(() => { const dt = new DataTransfer(); for (let i = 0; i < 8; i++) dt.items.add(new File(['넣은 글 ' + i], `넣음-${i + 1}.txt`, { type: 'text/plain' })); const el = document.querySelector('#fwMain'); for (const t of ['dragenter', 'dragover', 'drop']) el.dispatchEvent(new DragEvent(t, { dataTransfer: dt, bubbles: true, cancelable: true })); });
    ms = await until(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].filter(r => /넣음-/.test(r.dataset.fwP)).length === 8 && !LVShare.busyOn(), null, 30000); await settle(); b = await C();
    R.chk(ms !== null && b.mf - a.mf === 0 && (await p.evaluate(() => fwDrop.n || 0)) > d0, '파일 8개 끌어 넣기: 모두 보이고 측정 목록을 훑지 않음', [ms, b.mf - a.mf, b.n - a.n]);
    await pick(['기타', '옮길곳'], '넣음-1.txt', '넣음-3.txt'); a = await C(); await p.keyboard.press('Delete'); ms = await until(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].filter(r => /넣음-/.test(r.dataset.fwP)).length === 5 && !LVShare.busyOn(), null, 30000); await settle(); b = await C();
    R.chk(ms !== null && b.mf - a.mf === 0, '파일 3개 삭제: 사라지고 측정 목록을 훑지 않음', [ms, b.mf - a.mf, b.n - a.n]);

    // ⑤ 측정.json: 그대로면 내용을 받지 않음
    await goto([]); await settle();
    const mr = await p.evaluate(async () => { const R = LVShare.raw(await LVShare.ready(false)), n0 = fwMetaRead.n || 0, j0 = fwMetaRead.j || 0, out = []; for (const m of FW.ms) out.push(await fwMetaRead(R, m)); return { n: (fwMetaRead.n || 0) - n0, j: (fwMetaRead.j || 0) - j0, ch: out.filter(Boolean).length }; });
    R.chk(mr.n === 12 && mr.j === 0 && mr.ch === 0, '상태 다시 읽기 12건: 측정.json 내용은 한 번도 받지 않음', mr);
    await ext(async ({ sub }, [y, d]) => { const dd = await sub([y, d, '시험기록부', '_프로그램용'], false), fh = await dd.getFileHandle('측정.json'), j = JSON.parse(await (await fh.getFile()).text()); j.saved = new Date().toISOString(); j.who = '김가람'; const w = await fh.createWritable(); await w.write(JSON.stringify(j, null, 1)); await w.close(); }, [Y, fx.last.dir]);
    const mr2 = await p.evaluate(async ([y, d]) => { const R = LVShare.raw(await LVShare.ready(false)), j0 = fwMetaRead.j || 0, out = []; for (const m of FW.ms) out.push(await fwMetaRead(R, m)); return { j: (fwMetaRead.j || 0) - j0, ch: out.filter(Boolean).length, who: FW.meta[y + '/' + d].who }; }, [Y, fx.last.dir]);
    R.chk(mr2.j === 1 && mr2.ch === 1 && mr2.who === '김가람', '다른 PC가 저장한 측정 하나만 내용을 받아 상태가 바뀜', mr2);
    const nw = await p.evaluate(async () => { const h = await LVShare.ready(false), run = async () => { const n0 = newsOf.n || 0, j0 = newsOf.j || 0; let outs = 0; for (const m of FW.ms.slice(0, 6)) { const r = await newsOf(LVShare.raw(h), m).catch(() => null); outs += r && r.out ? r.out.length : 0; } return { n: (newsOf.n || 0) - n0, j: (newsOf.j || 0) - j0, outs }; }; const first = await run(), second = await run(); return { first, second }; });
    R.chk(nw.second.n === 6 && nw.second.j === 0 && nw.second.outs === 0, '새 파일 확인 6건: 이미 본 파일뿐이면 측정.json 을 읽지 않음', nw);

    // ⑥ 손을 대지 않고 둔 지 4분: 10초 동안 거의 읽지 않음 → 손을 대면 바로 다시 읽음
    await settle(); await p.evaluate(() => { lvAct = Date.now() - 240000; fwTick.at = Date.now(); }); await p.waitForTimeout(1500); a = await C(); await p.waitForTimeout(10000); b = await C();
    R.chk(b.n - a.n <= 8, '4분 동안 손을 대지 않은 뒤 10초 동안 읽기 8번 이하', b.n - a.n);
    await ext(async ({ put }) => { await put([], '쉬는 동안 생긴 글.txt', '글'); }); await p.mouse.move(400, 300); await p.mouse.move(420, 320);
    ms = await until(() => [...document.querySelectorAll('#fwMain [data-fw-p]')].some(r => /쉬는 동안 생긴 글/.test(r.dataset.fwP)), null, 6000);
    R.chk(ms !== null, '다시 손을 대면 6초 안에 바뀐 것이 보임', ms);
    R.chk(!T.errs.length, '오류 없음', T.errs.slice(0, 3));
  } catch (e) { console.log('ERR', e.stack || e); }
  await T.close(); process.exit(R.done());
})();
