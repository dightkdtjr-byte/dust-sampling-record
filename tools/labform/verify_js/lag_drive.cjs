// 렉: 공유 폴더(네트워크 드라이브)를 부르는 횟수가 다시 늘지 않는가 (배출구 3개·항목 19개 측정)
//   node verify_js/lag_drive.cjs <LABVAULT.html>
//   ① 바뀐 것 없는 폴더 읽기 한 번 ② 최종값 하나 넣고 저장 ③ 채운 엑셀(중금속) 끌어 넣기: 드라이브 호출 수 · 칸마다 localStorage 에 쓰지 않음 ④ 폴더 읽기가 엑셀 내용을 다시 받지 않음
//   한도는 고친 뒤 잰 값의 1.3~1.5배 (고치기 전: ① 400 안팎 ② 115~180 ③ 150 안팎·칸마다 저장 13번)
const L = require('./_lag.cjs'), { H } = L; const LIM = { scan: 190, save: 75, drop: 85 };
(async () => { const T = await H.start(); await T.ctx.addInitScript(L.INIT); const R = H.report('lag_drive'); try {
  const { p, f } = await L.setup(T); const metal = await L.filled(f, '금속'); await T.idle(f);
  await p.waitForTimeout(6000); await L.quiet(p, f);
  // ① 폴더 읽기 한 번 (바뀐 것 없음)
  await L.reset(p); await f.evaluate(() => rdFolderScan()); await L.quiet(p, f); let c = await L.read(p);
  R.chk(c['fs@rdFolderScan'] > 0 && c['fs@rdFolderScan'] <= LIM.scan, `① 바뀐 것 없는 폴더 읽기 한 번에 드라이브 ${LIM.scan}번 이하`, c['fs@rdFolderScan']);
  R.chk(!c['xlsx@rdFolderScan'], '④ 바뀌지 않은 엑셀의 내용을 다시 받지 않음', c['xlsx@rdFolderScan'] || 0);
  // ② 최종값 하나 넣고 저장
  await L.reset(p); await T.quick(f, '#1', '황화수소', '1.2'); await L.quiet(p, f); c = await L.read(p);
  R.chk(c['fs@shAutoRun'] > 0 && c['fs@shAutoRun'] <= LIM.save, `② 최종값 하나 넣고 저장에 드라이브 ${LIM.save}번 이하`, c['fs@shAutoRun']);
  const v = await f.evaluate(async () => { const h = await LVShare.ready(false), m = await LVShare.readJSON(h, [...SHV.path, LVShare.P], '측정.json'); return (JSON.stringify(m.entry.quick || {}).match(/1\.2/g) || []).length; });
  R.chk(v >= 1, '② 넣은 값이 측정.json 에 저장됨', v);
  // ③ 채운 엑셀 끌어 넣기
  R.chk(!!metal, '③ 중금속 기록부가 있음', metal && metal[0].length);
  if (metal) { await L.quiet(p, f); await L.reset(p); await L.drop(p, f, '채운 중금속.xlsx', metal[1], metal[0]); await L.quiet(p, f); c = await L.read(p);
    const fs = (c['fs@formStore'] || 0), sv = Object.keys(c).filter(k => /^ls:labform-entry-v1@entSet$/.test(k)).reduce((a, k) => a + c[k], 0), n = await f.evaluate(x => Object.keys(entry.wb[x].vals).length, metal[0]);
    R.chk(fs > 0 && fs <= LIM.drop, `③ 엑셀 넣기(저장까지)에 드라이브 ${LIM.drop}번 이하`, fs);
    R.chk(n >= 5 && sv === 0 && (c['ls:labform-entry-v1@formApply'] || 0) >= 1 && (c['ls:labform-entry-v1@formApply'] || 0) <= 6, '③ 칸마다 저장하지 않고 한 번에 (넣은 칸 수, 칸마다 저장 수, 넣는 동안 저장 수)', [n, sv, c['ls:labform-entry-v1@formApply'] || 0]);
    const ok = await f.evaluate(async x => { const h = await LVShare.ready(false), m = await LVShare.readJSON(h, [...SHV.path, LVShare.P], '측정.json'), a = m.entry.wb[x], b = entry.wb[x], ls = JSON.parse(localStorage.getItem(ENSTORE)).wb[x]; return [JSON.stringify(a.vals) === JSON.stringify(b.vals), JSON.stringify(ls.vals) === JSON.stringify(b.vals), (a.src || {}).name]; }, metal[0]);
    R.chk(ok[0] && ok[1] && ok[2] === '채운 중금속.xlsx', '③ 넣은 값이 측정.json·localStorage 에 화면과 같게 저장됨', ok); }
  console.log('센 값', JSON.stringify(Object.fromEntries(Object.entries(c).filter(([k]) => /^fs/.test(k)))), 'errs', T.errs.slice(0, 3));
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
