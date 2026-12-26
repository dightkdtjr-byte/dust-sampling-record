// QA/QC: PC1 이 닫은 동안 PC2 가 오설록의 QA 값을 고침 → PC1 을 다시 열면 이미 만든 기록부(배출구 둘)가 손대지 않아도 새 값으로 · 이 PC 실험자를 바꾸면 빈 기록부만 따라감 · 값을 넣은 사람을 지우면
const { chromium, startServer, sleep, T, F1, PM, KC, boot, qaPage, home, make, typeH3, snap, force, waitFor } = require('./_pcx.cjs');
(async () => { const ok = T('qa_reopen'); const S = startServer(process.argv[2]); const b = await chromium.launch();
  const P1 = await boot(b, S, 'PC1'); await qaPage(P1); await P1.add('오설록'); await P1.set(KC('acc'), '98.7'); await home(P1);
  console.log('  만든 수', await make(P1, PM('견본산업(주)'))); await typeH3(P1, '21.7'); await sleep(22000);
  let s = await snap(P1.F, S, '처음'); const k1 = Object.keys(s).find(k => /#1/.test(k)), k2 = Object.keys(s).find(k => /#2/.test(k));
  ok(k1 && k2 && [k1, k2].every(k => s[k][0] === '오설록' && s[k][1] === 98.7), '처음: 두 배출구 오설록·98.7', s);
  const jp = await P1.F.evaluate(() => SHV.path); await P1.p.close();
  const P2 = await boot(b, S, 'PC2'); await qaPage(P2); await P2.F.waitForSelector('.qa-p:text-is("오설록")', { timeout: 40000 }); await P2.pick('오설록'); await P2.set(KC('acc'), '97.3'); await sleep(4000);
  console.log('  PC2 qa.me', JSON.stringify(await P2.F.evaluate(() => qa.me)));
  await P1.boot(); await force(P1, 1);
  let fin = await waitFor(async () => { const s = await snap(P1.F, S, 'PC1 다시 연 뒤 기다림'); return [k1, k2].every(k => s[k][1] === 97.3) && s; }, 70000, 10000); s = fin || await snap(P1.F, S, 'PC1 다시 연 뒤 끝');
  ok(s[k1][1] === 97.3 && s[k1][0] === '오설록', '#1 (오설록이 값 넣음): PC2 가 고친 97.3 이 들어감', s[k1]);
  ok(s[k2][1] === 97.3 && s[k2][0] === '오설록', '#2 (빈 기록부, 보고 있지 않은 배출구): 97.3', s[k2]);
  // PC1: 김하나 추가하고 이 PC 실험자를 김하나로
  await qaPage(P1); await P1.add('김하나'); await P1.set(KC('acc'), '101.5'); await P1.F.selectOption('#qaMe', '김하나'); await home(P1);
  fin = await waitFor(async () => { const s = await snap(P1.F, S, '실험자 → 김하나 기다림'); return s[k2][0] === '김하나' && s; }, 60000, 10000); s = fin || await snap(P1.F, S, '실험자 → 김하나 끝');
  ok(s[k2][0] === '김하나' && s[k2][1] === 101.5, '#2 (빈 기록부): 김하나·101.5 로', s[k2]);
  ok(s[k1][0] === '오설록' && s[k1][1] === 97.3, '#1 (오설록이 값 넣음): 오설록·97.3 그대로', s[k1]);
  // 미리보기·받는 엑셀
  const view = P => P.F.evaluate(async f => { const o = {}; for (const c of RD.stacks) o[c] = await withJob(c, async () => { const B = await readBook(await buildFile(f)); return [qaWho(f), B.sheets['시험기록부'].get('D16').v]; }); return o; }, F1);
  console.log('  PC1 이 받는 엑셀 [담당, 정확도]', JSON.stringify(await view(P1)));
  // 오설록(값을 넣은 사람)을 지움
  await qaPage(P1); await P1.pick('오설록'); await P1.F.click('#qaDel'); await sleep(1500); await home(P1); await sleep(40000);
  s = await snap(P1.F, S, 'PC1 이 오설록을 지우고 40초'); const v1 = await view(P1); console.log('  PC1 이 받는 엑셀', JSON.stringify(v1));
  await home(P2); await sleep(1000); await P2.F.evaluate(p => shOpenPath(p), jp); await sleep(8000); const v2 = await view(P2).catch(e => String(e)); console.log('  PC2(이 PC 실험자 없음)가 그 측정을 열어 받는 엑셀', JSON.stringify(v2), 'PC2 qa', JSON.stringify(await P2.F.evaluate(() => [qa.me, Object.keys(qa.people)])));
  ok(JSON.stringify(v1['#1']) === JSON.stringify(v2['#1']), '값을 넣은 사람을 지운 뒤: #1 기록부의 담당·QA 가 어느 PC에서 열어도 같음', [v1['#1'], v2['#1']]);
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
