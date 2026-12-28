// QA/QC: 값을 치는 중에 다른 PC의 QA 변경을 받아도 커서가 그대로 (칸을 벗어난 뒤에 다시 그림)
//   node verify_js/qa_typing.cjs <빈 임시 폴더>   (work/LABVAULT.html 을 씀)
const { chromium, fs, path, startServer, pc, readShare, sleep, T, F1 } = require('./_pcs.cjs');
(async () => { const ok = T('qa_typing'); const S = startServer(process.argv[2]); const b = await chromium.launch();
  const K = k => `${F1}|시험기록부|0|${k}`;
  const P1 = await pc(b, S, { name: 'PC1' }), P2 = await pc(b, S, { name: 'PC2' });
  await P1.open(); await P1.qaOpen(); await P1.F.waitForFunction(() => SHV.st === 'ok'); await P1.add('오설록'); await P1.set(K('acc'), '98.7'); await sleep(2500);
  await P2.open(); await P2.qaOpen(); await P2.F.waitForFunction(() => SHV.st === 'ok'); for (let i = 0; i < 20 && !(await P2.qa()).people['오설록']; i++) await sleep(500);
  const B = P2.F; await B.evaluate(f => { openEntry(f); }, F1); await B.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const sel = '[data-ec="계산과정!H3"]'; await B.click(sel); await B.fill(sel, ''); await B.type(sel, '23.4');   // 아직 Tab/Enter 안 누름
  const st0 = await B.evaluate(s => ({ v: document.querySelector(s).value, focus: document.activeElement === document.querySelector(s) }), sel);
  await P1.set(K('acc'), '97.3'); await sleep(2500);   // PC1 이 고침 → 서버
  await B.evaluate(() => qaPull());   // PC2 의 30초 주기 받기
  await sleep(500);
  const st1 = await B.evaluate(([s, f]) => { const e = document.querySelector(s); return { v: e && e.value, focus: !!e && document.activeElement === e, saved: ((entry.wb[f] || {}).vals || {})['계산과정!H3'] || null, acc: qa.people['오설록'].v[`${f}|시험기록부|0|acc`] }; }, [sel, F1]);
  console.log('  받기 전', JSON.stringify(st0), '받은 뒤', JSON.stringify(st1));
  ok(st1.acc === 97.3, 'PC2 가 새 QA 값을 받음', st1.acc);
  ok(st1.v === '23.4' && st1.focus, '치던 칸의 글자와 커서가 그대로', st1);
  await P2.p.keyboard.type('5'); await P2.p.keyboard.press('Tab'); await sleep(300);
  const st2 = await B.evaluate(f => ((entry.wb[f] || {}).vals || {})['계산과정!H3'] || null, F1); ok(st2 && st2.v === '23.45', '이어서 친 값이 저장됨 (23.45)', st2);
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs, P2.errs]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
