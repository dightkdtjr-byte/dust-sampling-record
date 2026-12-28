// QA/QC: 실험자 지우기 — 다른 PC에 알림, 지우고 바로 닫아도 되살아나지 않음, 같은 이름을 다시 추가
//   node verify_js/qa_delete.cjs <빈 임시 폴더>   (work/LABVAULT.html 을 씀)
const { chromium, fs, path, startServer, pc, readShare, sleep, T, F1 } = require('./_pcs.cjs');
(async () => { const ok = T('qa_delete'); const S = startServer(process.argv[2]); const b = await chromium.launch();
  const K = k => `${F1}|시험기록부|0|${k}`;
  const P1 = await pc(b, S, { name: 'PC1' }), P2 = await pc(b, S, { name: 'PC2' });
  await P1.open(); await P1.qaOpen(); await P1.F.waitForFunction(() => SHV.st === 'ok');
  await P1.add('오설록'); await P1.set(K('acc'), '98.7'); await P1.add('김하나'); await P1.set(K('acc'), '101.5'); await P1.add('이두리'); await P1.set(K('acc'), '99.1'); await sleep(3000);
  await P2.open(); await P2.qaOpen(); await P2.F.waitForFunction(() => SHV.st === 'ok'); for (let i = 0; i < 20 && Object.keys((await P2.qa()).people).length < 3; i++) await sleep(500);
  await P2.F.selectOption('#qaMe', '김하나'); let q2 = await P2.qa(); ok(q2.me === '김하나' && Object.keys(q2.people).length === 3, 'PC2: 세 사람을 받고 이 PC 실험자 = 김하나', [q2.me, Object.keys(q2.people)]);
  // (가) PC1 이 김하나(PC2 의 실험자)를 지움
  await P1.pick('김하나'); await P1.F.click('#qaDel'); await sleep(3000);
  let sh = readShare(S); ok(sh['김하나.json'] && sh['김하나.json'].gone === true, '서버에 「지움」 표시가 남음', sh['김하나.json']);
  await P2.F.evaluate(() => qaPull()); q2 = await P2.qa();
  const t2 = await P2.F.evaluate(async f => { const B = await readBook(await buildFile(f)); let who; for (const [s, c] of Object.entries((INFO[f] || {}).sheets || {})) if (c && c.tester && !c.tester.formula) { const x = B.sheets[s].get(c.tester.cell); who = x ? x.v : null; break; } return { who: String(who == null ? '' : who).replace(/\s*\(인\)$/, '').replace(/ /g, ''), D16: B.sheets['시험기록부'].get('D16').v }; }, F1);
  console.log('  PC2 (실험자가 다른 PC에서 지워진 뒤):', JSON.stringify({ me: q2.me, people: Object.keys(q2.people), 기록부: t2 }), ' 알림:', JSON.stringify(await P2.p.evaluate(() => [...document.querySelectorAll('.toast,[role=alert],[role=status]')].map(e => e.innerText).filter(Boolean))), JSON.stringify(await P2.F.evaluate(() => [...document.querySelectorAll('.toast,#toast,[role=alert],[role=status]')].map(e => e.innerText).filter(Boolean))));
  ok(!q2.people['김하나'], 'PC2 에서도 김하나가 사라짐', Object.keys(q2.people));
  ok(/다른 PC에서 지워졌습니다/.test(JSON.stringify(await P2.F.evaluate(() => [...document.querySelectorAll('.toast,[role=alert],[role=status],#toast')].map(e => e.innerText)))), 'PC2: 이 PC 실험자가 지워졌다는 알림이 뜸', { me: q2.me, t2 });
  // (나) 지운 직후(1.5초 안에) 프로그램을 닫음 → 다시 열면?
  await P1.pick('이두리'); await P1.F.click('#qaDel'); await sleep(200);
  let q1 = await P1.qa(); ok(!q1.people['이두리'], 'PC1: 이두리 지움', Object.keys(q1.people));
  await P1.open(); await P1.qaOpen(); await P1.F.waitForFunction(() => SHV.st === 'ok'); await sleep(4000); await P1.F.evaluate(() => qaPull()); await sleep(500);
  q1 = await P1.qa(); sh = readShare(S);
  ok(!q1.people['이두리'], '지우고 바로 닫았다 다시 열어도 지운 사람이 되살아나지 않음', { people: Object.keys(q1.people), server: sh['이두리.json'] && { gone: !!sh['이두리.json'].gone } });
  // (다) 지웠다가 같은 이름으로 다시 추가 → 옛 값이 딸려 오지 않고, PC2 도 새 것으로
  await P1.add('김하나'); await P1.set(K('prec'), '3.3'); await sleep(3000); await P2.F.evaluate(() => qaPull()); q2 = await P2.qa(); q1 = await P1.qa();
  ok(q1.people['김하나'] && q1.people['김하나'].v[K('acc')] === undefined && q1.people['김하나'].v[K('prec')] === 3.3, 'PC1: 다시 추가한 김하나에 옛 값(101.5)이 없음', q1.people['김하나']);
  ok(q2.people['김하나'] && q2.people['김하나'].v[K('acc')] === undefined && q2.people['김하나'].v[K('prec')] === 3.3, 'PC2: 다시 추가한 김하나를 새 값으로 받음', q2.people['김하나']);
  console.log('  PC2 me (다시 추가된 뒤):', q2.me);
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs, P2.errs]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
