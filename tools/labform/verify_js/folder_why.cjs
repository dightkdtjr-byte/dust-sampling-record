// 폴더에 넣은 채취기록부: 먼저 쓴 값이 있어도 들어가고(쓴 값은 그대로 두고 알림), 넣지 않은 파일은 첫 화면에 그 파일의 까닭만 보임
//   node verify_js/folder_why.cjs <LABVAULT.html> [그림 앞이름]
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs');
(async () => { const T = await H.start(), R = H.report('folder_why'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p); await T.make(p, f, {}); await T.idle(f);
  const day = await f.evaluate(() => isoDate(info.sample)), b64 = SP.make(day), y = (await T.tree(p, 0)).find(x => /^\d{4}\/$/.test(x)).slice(0, 4), D = async c => (await T.dirs(p)).find(x => x.endsWith('가람산업(주) ' + c));
  const put = (dir, n, b) => p.evaluate(async ([dir, n, b]) => { let d = await navigator.storage.getDirectory(); for (const x of dir) d = await d.getDirectoryHandle(x); const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(Uint8Array.from(atob(b), c => c.charCodeAt(0))); await w.close(); }, [dir, n, b]);
  // ① 사람이 황화수소 채취 온도를 먼저 씀 → 채취기록부를 폴더에 넣음
  const cell = await f.evaluate(async () => { if (RD.cur !== '#1') await rdUse('#1'); const F = FILE_LIST.find(x => /황화수소/.test(x)), u = unitsOf(F).find(u => u.fld.g === 'samp' && K2SAMP[u.fld.k] === 'temp'); wbOf(F).on = true; entSet(F, u.c, '33', 't'); saveEntry(); window.__say = []; const o = toast; toast = (t, ...a) => { window.__say.push(String(t)); return o(t, ...a); }; return [F, u.c]; }); await T.idle(f);
  await put([y, await D('#1'), '채취기록부'], '통합_1번.xlsx', b64('d.xlsx')); for (let i = 0; i < 40; i++) { await f.evaluate(() => rdFolderScan()); if (await f.evaluate(() => (entry.job || { files: [] }).files.length)) break; await p.waitForTimeout(700); }
  const a = await f.evaluate(([F, c]) => ({ n: (entry.job || { files: [] }).files.length, temp: unitVal(F, unitAt(F, c)).v, vol: unitsOf(F).filter(u => u.fld.g === 'samp' && K2SAMP[u.fld.k] === 'volL').map(u => String(unitVal(F, u).v)), say: window.__say.filter(t => /읽었습니다/.test(t)) }), cell);
  R.chk(a.n === 1 && a.temp === '33' && a.vol.some(v => v === '18'), '값을 먼저 써 두어도 채취기록부가 들어가고, 쓴 값은 그대로', a); R.chk(a.say.some(t => /먼저 쓴 값이 파일과 달라 그대로 두었습니다: 황화수소 온도\. 파일 값을 쓰려면 그 칸을 지우세요/.test(t)), '그대로 둔 칸을 알림', a.say);
  // ② 다른 배출구의 파일 → 첫 화면에 까닭
  await T.idle(f); await put([y, await D('#1'), '채취기록부'], '통합_2번.xlsx', b64('a.xlsx')); await T.go(p, ''); const d1 = await D('#1');
  await p.waitForFunction(d => (NEWS.files[d] || []).length > 0 && !NEWS.busy, y + '/' + d1, { timeout: 90000 }).catch(() => {}); const row = p.locator('#fwMain .fw-row[data-fw-p]').filter({ has: p.locator('.n', { hasText: /#1$/ }) }).first(); await row.click(); await p.waitForTimeout(1200);
  const t = await p.evaluate(() => document.body.innerText); if (process.argv[3]) await p.screenshot({ path: process.argv[3] + 'why.png' });
  R.chk(/넣지 않은 파일/.test(t) && /통합_2번\.xlsx\s*파일의 배출구가 이 배출구와 다름 \(#2\)/.test(t), '첫 화면: 파일 이름과 그 까닭', (t.match(/넣지 않은 파일[\s\S]{0,120}/) || [])[0]); R.chk(!/고를 값이 있음/.test(t), '까닭을 뭉쳐 쓴 문장은 없음');
  // ③ 까닭 글 (파일 안의 두 값이 다름)
  const w = await f.evaluate(() => spWhy({ go: false, banner: [], rows: [{ label: '먼지', vals: { volL: { lvl: '크게 다름', win: null, list: [{ v: 1000 }, { v: 1200 }] } } }] })); R.chk(w === '파일 안에서 같은 값이 서로 다름: 먼지 채취량 1000와 1200' || /먼지 채취량 1000/.test(w), '파일 안의 값이 서로 다를 때', w);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
