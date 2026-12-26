// (가) 측정을 만든 PC1 에는 이 PC 실험자가 없음(담당 빈칸). 실험자가 있는 PC2 가 그 측정을 열기만 해도, 또는 다른 배출구 값만 넣어도 PC1 이 값을 넣은 기록부의 담당·QA 가 PC2 실험자 것으로 바뀌는가
const { chromium, startServer, sleep, T, F1, PM, KC, boot, qaPage, home, make, typeH3, snap } = require('./_pcx.cjs');
(async () => { const ok = T('qa_noexp'); const S = startServer(process.argv[2]); const b = await chromium.launch();
  const P1 = await boot(b, S, 'PC1'); console.log('  만든 수', await make(P1, PM())); await typeH3(P1, '21.7'); await sleep(22000);
  let s = await snap(P1.F, S, 'PC1(실험자 없음)이 #1 에 값 넣고 올림'); const k1 = Object.keys(s).find(k => /#1/.test(k)), k2 = Object.keys(s).find(k => /#2/.test(k));
  ok(s[k1] && s[k1][0] === '' && s[k1][2] === 21.7, 'PC1: #1 담당 빈칸 · 채취량 21.7', s[k1]);
  const jp = await P1.F.evaluate(() => SHV.path); await P1.p.close();
  const P2 = await boot(b, S, 'PC2'); await qaPage(P2); await P2.add('이두리'); await P2.set(KC('acc'), '101.5'); await sleep(2500); await home(P2);
  await P2.F.evaluate(p => shOpenPath(p), jp); await sleep(6000); console.log('  PC2 저장 상태', JSON.stringify(await P2.F.evaluate(() => SHV.msg))); await P2.F.evaluate(() => { if (SHV.msg && SHV.msg.lock) shForce(); }); await sleep(34000);
  s = await snap(P2.F, S, 'PC2(이두리)가 열고 40초 (아무것도 안 고침)');
  console.log('  PC2 entry', JSON.stringify(await P2.F.evaluate(f => ({ cur: RD.cur, pick: (entry.wb[f] || {}).pick, job: entry.job && entry.job.qa, who: qaWho(f) }), F1)));
  ok(s[k1][0] === '' , '열기만 했을 때: PC1 이 값을 넣은 #1 기록부의 담당이 그대로(빈칸)', s[k1]);
  // PC2 가 #2 에만 값을 넣음
  await P2.F.evaluate(async () => { await rdUse('#2'); }); await sleep(4000); console.log('  PC2 #2 저장 상태', JSON.stringify(await P2.F.evaluate(() => SHV.msg))); await P2.F.evaluate(() => { if (SHV.msg && SHV.msg.lock) shForce(); }); await typeH3(P2, '19.9'); for (let i = 0; i < 4; i++) { await sleep(5000); const m = await P2.F.evaluate(() => { const m = SHV.msg; if (m && m.lock) shForce(); return m; }); if (m) console.log('  멈춤 → 그래도 저장', JSON.stringify(m).slice(0, 120)); } await sleep(8000);
  // #1 로 돌아가 봄 (값은 안 고침)
  await P2.F.evaluate(async () => { await rdUse('#1'); }); for (let i = 0; i < 4; i++) { await sleep(5000); const m = await P2.F.evaluate(() => { const m = SHV.msg; if (m && m.lock) shForce(); return m; }); if (m) console.log('  멈춤 → 그래도 저장', JSON.stringify(m).slice(0, 120)); } await sleep(10000);
  s = await snap(P2.F, S, 'PC2 가 #2 에만 값 넣고 40초');
  ok(s[k2][0] === '이두리' && s[k2][2] === 19.9, '#2: PC2 가 값을 넣었으니 이두리', s[k2]);
  ok(s[k1][0] === '' && s[k1][1] !== 101.5, '#1: PC2 는 손대지 않았으니 담당·QA 가 이두리 것으로 바뀌지 않음', s[k1]);
  console.log('  PC2 #1 entry', JSON.stringify(await P2.F.evaluate(f => withJob('#1', () => ({ pick: (entry.wb[f] || {}).pick, job: entry.job && entry.job.qa, who: qaWho(f) })), F1)));
  // PC2 가 자기 QA 값을 고침 → 모든 배출구 기록부를 다시 씀
  await qaPage(P2); await P2.pick('이두리'); await P2.set(KC('acc'), '102.2'); await home(P2);
  for (let i = 0; i < 8; i++) { await sleep(5000); const m = await P2.F.evaluate(() => { const m = SHV.msg; if (m && m.lock) shForce(); return m; }); if (m) console.log('  멈춤 → 그래도 저장', JSON.stringify(m).slice(0, 120)); }
  s = await snap(P2.F, S, 'PC2 가 이두리 정확도를 102.2 로 고치고 40초');
  ok(s[k2][1] === 102.2, '#2 (이두리가 넣음): 새 QA 값 102.2', s[k2]);
  ok(s[k1][0] === '' && s[k1][1] === 100, '#1 (PC1 이 넣음, 담당 없음): 이두리 것으로 바뀌지 않음', s[k1]);
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
