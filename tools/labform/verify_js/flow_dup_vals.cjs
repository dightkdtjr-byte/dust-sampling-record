// 값 바로 넣기로 넣은 값이 있으면 같은 자리의 공유 폴더 측정을 저절로 열지 않음 (값이 묻지 않고 사라지던 것)
//   node verify_js/flow_dup_vals.cjs <LABVAULT.html>
// 공유 폴더에 연결하지 않은 채 새 측정을 만들어 값(값 바로 넣기)을 넣은 뒤 연결하면: 같은 자리에 다른 PC의 측정이 있을 때 내 값이 남는가
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_dup_vals'); try {
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1'], repno: {} }); await T.quick(f, '#1', '황화수소', '1.2'); await p.waitForTimeout(5500); await T.idle(f);
  const idA = await f.evaluate(() => RD.id);
  // 편집 중 표시를 9시간 전으로 (다음 날)
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [y, yd] of root.entries()) { if (!/^\d{4}$/.test(y)) continue; for await (const [n, d] of yd.entries()) { try { const pd = await (await d.getDirectoryHandle('시험기록부')).getDirectoryHandle('_프로그램용'), fh = await pd.getFileHandle('편집중.json'), L = JSON.parse(await (await fh.getFile()).text()); L.at = new Date(Date.now() - 9 * 3600e3).toISOString(); const w = await fh.createWritable(); await w.write(JSON.stringify(L)); await w.close(); } catch (e) {} } } });
  await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => r(); }); }); await p.close();
  // 다른 PC: 연결하지 않고 시작
  p = await T.ctx.newPage(); p.on('dialog', d => { T.dialogs.push(d.message().slice(0, 160)); (T.onDialog ? T.onDialog(d) : d.accept('시험자')); }); await p.goto(T.url); await p.waitForLoadState('load'); await p.waitForTimeout(2500);
  await T.go(p, '#work'); f = await T.lf(p); await p.waitForTimeout(1000);
  console.log('연결 상태', await f.evaluate(() => SHV.st));
  await T.make(p, f, { stacks: ['#1'], repno: {} }); await p.waitForTimeout(1000);
  await T.quick(f, '#1', '암모니아', '7.7'); await T.quick(f, '#1', '염화수소', '0.9'); await p.waitForTimeout(1500);
  const s1 = await f.evaluate(() => ({ st: SHV.st, rid: RD.id, q: entry.quick, path: SHV.path })); console.log('연결 전', JSON.stringify(s1));
  // 연결
  await T.go(p, '#'); await p.waitForTimeout(800); console.log('vault 단추', await p.locator('#vault [data-vault]').count(), await p.locator('[data-vault]').count()); await p.evaluate(() => { const b = [...document.querySelectorAll('[data-vault]')]; b[b.length - 1].click(); }); await p.waitForTimeout(2500); await T.go(p, '#work'); f = await T.lf(p); await p.waitForTimeout(1500); console.log('연결 상태', await f.evaluate(() => SHV.st)); 
  let toast = ''; for (let i = 0; i < 24; i++) { await p.waitForTimeout(500); const t = await f.evaluate(() => { const e = document.querySelector('#toast'); return e && e.style.display !== 'none' ? e.innerText : ''; }); if (t) toast = t; }
  await T.idle(f);
  const s2 = await f.evaluate(() => ({ st: SHV.st, rid: RD.id, q: entry.quick, path: SHV.path, msg: SHV.msg })); console.log('연결 뒤', JSON.stringify(s2), 'toast:', toast, 'dialogs', T.dialogs);
  R.chk(s1.st !== 'ok' && JSON.stringify(s1.q).includes('7.7'), '0. 연결 전: 내 값 두 개가 화면에 있음', s1);
  R.chk(JSON.stringify(s2.q || {}).includes('7.7') && JSON.stringify(s2.q || {}).includes('0.9'), '1. 연결한 뒤에도 내가 넣은 값(암모니아 7.7 · 염화수소 0.9)이 남음', [s2.rid === idA ? '다른 PC 측정으로 바뀜' : '내 측정', s2.q]);
  R.chk(T.dialogs.length > 0 || s2.rid !== idA, '2. 값을 버리기 전에 물음(또는 버리지 않음)', T.dialogs);
  // 멈춘 까닭과 단추가 보이고, 단추를 누르면 묻는다. [취소]면 내 값 그대로, [확인]이면 공유 폴더의 측정을 엶
  const st = await f.evaluate(() => { const el = document.querySelector('#shAutoSt:not([hidden]), #shStop:not([hidden])'); return { text: el ? el.innerText : '', btn: !!document.querySelector('#shDupOpen') }; });
  R.chk(/사업장, 채취일, 배출구가 같은 측정이 공유 폴더에 있어/.test(st.text) && st.btn, '3. 멈춘 까닭과 「공유 폴더의 측정 이어서 하기」 단추가 보임', st);
  let n0 = T.dialogs.length; T.onDialog = d => d.dismiss(); await f.evaluate(() => document.querySelector('#shDupOpen').click()); await p.waitForTimeout(4000);
  const s3 = await f.evaluate(() => ({ rid: RD.id, q: entry.quick }));
  R.chk(T.dialogs.slice(n0).some(d => /저장하지 못한 값이 있습니다/.test(d)) && s3.rid !== idA && JSON.stringify(s3.q || {}).includes('7.7'), '4. 단추를 누르면 묻고, [취소]면 내 측정·내 값 그대로', [T.dialogs.slice(n0), s3]);
  T.onDialog = null; await f.evaluate(() => document.querySelector('#shDupOpen').click());
  let s4 = null; for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); s4 = await f.evaluate(() => ({ rid: RD && RD.id, q: entry.quick })).catch(() => null); if (s4 && s4.rid === idA) break; }
  R.chk(s4 && s4.rid === idA && JSON.stringify(s4.q || {}).includes('1.2'), '5. [확인]이면 공유 폴더의 측정(황화수소 1.2)을 이어서 엶', s4);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
