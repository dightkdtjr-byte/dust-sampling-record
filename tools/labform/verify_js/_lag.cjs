// 렉 시험 공통: 드라이브(공유 폴더)를 부른 횟수·localStorage 쓰기 횟수를 부른 곳별로 셈 + 배출구 3개 측정 만들기 + 끌어 넣기
//   횟수 기준이라 기계가 느려도 흔들리지 않음. 부른 곳은 호출 스택에 든 함수 이름으로 가름 (TAGS)
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs');
const TAGS = ['rdFolderScan', 'shAutoRun', 'formApply', 'formStore', 'entSet', 'repSync', 'fbLoad'];
const INIT = `(${(TAGS) => {
  let T = window; try { if (window.top.document) T = window.top; } catch (e) {}
  const S = T.__lc || (T.__lc = { c: {} }); try { Error.stackTraceLimit = 80; } catch (e) {}
  const hit = k => { const st = new Error().stack || ''; S.c[k] = (S.c[k] || 0) + 1; for (const t of TAGS) if (st.includes(t)) S.c[k + '@' + t] = (S.c[k + '@' + t] || 0) + 1; };
  if (typeof FileSystemDirectoryHandle !== 'undefined' && !FileSystemDirectoryHandle.prototype.__lc) {
    const D = FileSystemDirectoryHandle.prototype, G = FileSystemFileHandle.prototype; D.__lc = 1;
    for (const m of ['getDirectoryHandle', 'getFileHandle', 'removeEntry']) { const o = D[m]; D[m] = function (...a) { hit('fs'); return o.apply(this, a); }; }
    for (const m of ['entries', 'values', 'keys']) { const o = D[m]; D[m] = function (...a) { hit('fs'); return o.apply(this, a); }; }
    for (const m of ['getFile', 'createWritable']) { const o = G[m]; G[m] = function (...a) { hit('fs'); return o.apply(this, a); }; }
    const ab = Blob.prototype.arrayBuffer; Blob.prototype.arrayBuffer = function () { if (this instanceof File && /\.xlsx$/i.test(this.name)) hit('xlsx'); return ab.call(this); };
  }
  try { const si = Storage.prototype.setItem; Storage.prototype.setItem = function (k, v) { if (this === window.localStorage) hit('ls:' + k); return si.call(this, k, v); }; } catch (e) {}
}})(${JSON.stringify(TAGS)})`;
const it = (id, name, unit = 'ppm', l = '10') => ({ name, unit, limits: [l], masterId: id });
const ITEMS = [it('dust', '먼지', 'mg/Sm³', '30'), it('so2', '황산화물'), it('nox', '질소산화물'), it('co', '일산화탄소'), it('pb', '납화합물', 'mg/Sm³', '0.2'), it('zn', '아연화합물', 'mg/Sm³', '4'), it('cr', '크로뮴화합물', 'mg/Sm³', '0.2'), it('cu', '구리화합물', 'mg/Sm³', '4'), it('ni', '니켈화합물', 'mg/Sm³', '2'), it('cd', '카드뮴화합물', 'mg/Sm³', '0.02'),
  it('benzene', '벤젠', 'ppm', '6'), it('dcm', '다이클로로메테인', 'ppm', '50'), it('tce', '트라이클로로에틸렌', 'ppm', '50'), it('styrene', '스타이렌', 'ppm', '23'), it('hcl', '염화수소', 'ppm', '3'), it('nh3', '암모니아', 'ppm', '20'), it('h2s', '황화수소', 'ppm', '5'), it('hg', '수은화합물', 'mg/Sm³', '0.1'), it('hcho', '폼알데하이드', 'ppm', '8')];
exports.H = H; exports.SP = SP; exports.INIT = INIT;
exports.PERMIT = { id: 'pf', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: ITEMS }, { code: '#2', items: ITEMS.slice(0, 16) }, { code: '#3', items: ITEMS.slice(3) }] };
exports.setup = async T => { const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { P: exports.PERMIT, stacks: ['#1', '#2', '#3'], repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38', '#3': 'MAMO-2026-39' }, sample: '2026-12-10' }); await T.idle(f);
  if (await f.evaluate(() => RD.cur) !== '#1') { await f.evaluate(() => rdUse('#1')); await T.idle(f); }
  await f.evaluate(() => { window.t_drop = (sel, list) => { const dt = new DataTransfer(); for (const [n, b] of list) dt.items.add(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], n)); return document.querySelector(sel).dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }; });
  return { p, f }; };
// 저장·폴더 읽기가 모두 끝날 때까지
exports.quiet = async (p, f, ms = 120000) => { const t0 = Date.now(); let q = 0; while (Date.now() - t0 < ms && q < 6) { await p.waitForTimeout(150); const a = await f.evaluate(() => !!(SHV.busy || SHV.pending || fsBusy || (typeof shAllBusy !== 'undefined' && shAllBusy))).catch(() => true), b = await p.evaluate(() => !!(window.LVShare && LVShare.busyOn && LVShare.busyOn())).catch(() => false); q = a || b ? 0 : q + 1; } return q >= 6; };
exports.reset = p => p.evaluate(() => { window.top.__lc.c = {}; });
exports.read = p => p.evaluate(() => ({ ...window.top.__lc.c }));
// 채운 기록부 엑셀(지어낸 값)의 이름·base64: 이름에 frag 가 든 기록부
exports.filled = async (f, frag) => { const x = await f.evaluate(k => rdFilesSafe().find(x => x.includes(k)), frag); if (!x) return null; return [x, await SP.form(f, '#1', '^' + x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '$')]; };
// 창에 끌어 넣고 「넣기」까지
exports.drop = async (p, f, name, b64, x) => { await f.evaluate(([n, b]) => t_drop('body', [[n, b]]), [name, b64]);
  for (let i = 0; i < 100; i++) { const s = await f.evaluate(() => { const g = document.querySelector('#modal.open #formGo'); if (g && !g.disabled) { g.click(); return 'go'; } return ''; }); if (s === 'go') break; await p.waitForTimeout(100); }
  await f.waitForFunction(x => isStarted(x) && !!(entry.wb[x] || {}).src, x, { timeout: 120000, polling: 50 }); };
