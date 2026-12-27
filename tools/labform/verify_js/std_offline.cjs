// 표준물질: 연결이 끊긴 채 고치고 프로그램을 닫음 → 그 사이 다른 PC가 같은 줄의 다른 칸을 고침 → 다시 연결해 열면 둘 다 남고, 이미 만든 기록부(배출구 둘)가 손대지 않아도 새 값으로 바뀌는가
const { chromium, fs, path, startServer, sleep, T, F1, PM, boot, home, make, typeH3, snap, setStd, force, waitFor } = require('./_pcx.cjs');
(async () => { const ok = T('std_offline'); const S = startServer(process.argv[2]); const b = await chromium.launch();
  const stdJ = () => { try { return JSON.parse(fs.readFileSync(path.join(S.root, '_공통', '표준물질.json'), 'utf8')).v; } catch (e) { return null; } };
  const P1 = await boot(b, S, 'PC1'); console.log('  만든 수', await make(P1, PM('가람산업(주)'))); await P1.F.evaluate(() => rdUse('#2')); await typeH3(P1, '20.5'); await P1.F.evaluate(() => rdUse('#1')); await typeH3(P1, '21.7'); await sleep(22000);
  let s = await snap(P1.F, S, '처음'); const k1 = Object.keys(s).find(k => /#1/.test(k)), k2 = Object.keys(s).find(k => /#2/.test(k));
  ok(k1 && k2 && s[k1][3] === 'IC-MAN-04-1' && s[k2][3] === 'IC-MAN-04-1', '처음: 두 배출구 파일 lot 양식 값', s);
  const jp = await P1.F.evaluate(() => SHV.path);
  // PC1 연결 끊김
  await P1.ctx.route('**/__lv/**', r => r.abort()); await sleep(500);
  await setStd(P1, 'lot', 'LOT-OFF-1'); await sleep(6000);
  const off = await P1.F.evaluate(() => ({ dirty: stdDirty, ch: Object.keys(stdCh), hint: (document.querySelector('.stdpage .qa-ft .hint') || {}).textContent, st: SHV.st }));
  console.log('  끊긴 채 고친 뒤 PC1', JSON.stringify(off), '공유 폴더 표준물질', JSON.stringify(stdJ()));
  ok(off.dirty && /이 PC에 저장/.test(off.hint || ''), '끊긴 동안: 못 올린 값으로 기억하고 화면 글이 바뀜', off);
  console.log('  닫기 직전 PC1', JSON.stringify(await P1.F.evaluate(() => ({ cur: RD.cur, saved1: Object.keys(SHV.saved || {}).length, saved2: Object.keys(((RD.jobs['#2'] || {}).sh || {}).saved || {}).length, err: SHV.err })))); await P1.p.close();   // 끊긴 채 닫음
  // PC2 가 같은 줄의 농도를 고침
  const P2 = await boot(b, S, 'PC2'); await setStd(P2, 'conc', '200 mg/L'); await sleep(5000); console.log('  PC2 고친 뒤 공유 폴더 표준물질', JSON.stringify(stdJ()));
  await P1.ctx.unroute('**/__lv/**');
  await P1.boot(); const t0 = Date.now();
  const both = v => v && Object.values(v).some(r => r.lot === 'LOT-OFF-1' && r.conc === '200 mg/L');
  const j = await waitFor(async () => both(stdJ()) && stdJ(), 70000); console.log('  PC1 다시 연 뒤', Math.round((Date.now() - t0) / 1000) + '초: 공유 폴더 표준물질', JSON.stringify(stdJ()));
  ok(!!j, 'PC1 을 다시 열면 끊긴 동안 고친 lot 이 올라가고 PC2 의 농도도 남음', stdJ());
  console.log('  PC1 다시 연 뒤 측정', JSON.stringify(await P1.F.evaluate(() => ({ rd: !!RD, cur: RD && RD.cur, msg: SHV.msg, std: std.v, saved1: Object.keys(SHV.saved || {}).length, saved2: Object.keys(((RD.jobs['#2'] || {}).sh || {}).saved || {}).length, jobstd2: ((RD.jobs['#2'].entry || {}).job || {}).std, stale2: shStale('#2', false), stale2all: shStale('#2', true) }))));
  await force(P1, 2);
  const fin = await waitFor(async () => { const s = await snap(P1.F, S, '기다리는 중'); return [k1, k2].every(k => s[k][3] === 'LOT-OFF-1' && s[k][4] === '200 mg/L') && s; }, 80000, 10000);
  s = fin || await snap(P1.F, S, '끝');
  ok(s[k1][3] === 'LOT-OFF-1' && s[k1][4] === '200 mg/L', '#1 파일(값 넣은 기록부): 손대지 않아도 lot·농도 새 값', s[k1]);
  ok(s[k2][3] === 'LOT-OFF-1' && s[k2][4] === '200 mg/L', '#2 파일(보고 있지 않은 배출구): lot·농도 새 값', s[k2]);
  ok(s[k1][2] === 21.7, '#1 채취량 21.7 그대로', s[k1]);
  // PC2 도 30초마다 받음: 두 값이 모두 들어옴
  const p2 = await waitFor(async () => both(await P2.F.evaluate(() => std.v)), 50000, 3000); ok(!!p2, 'PC2 도 lot·농도 새 값을 받음', await P2.F.evaluate(() => std.v));
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
