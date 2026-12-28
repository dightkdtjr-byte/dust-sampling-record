// QA/QC: 값을 넣지 않은 기록부를 다른 PC가 열어도 빈 채로 남음 (QA 값·양식 예시 값이 「넣은 값」이 되지 않음)
//   node verify_js/qa_blank.cjs <빈 임시 폴더>   (work/LABVAULT.html 을 씀)
const { chromium, fs, path, startServer, pc, sleep, T, F1 } = require('./_pcs.cjs');
const PM = { site: '견본산업(주)', permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: [{ name: '염화수소', unit: 'ppm', masterId: 'hcl', limits: ['5'] }] }] };
(async () => { const ok = T('qa_blank'); const S = startServer(process.argv[2]); const me2 = process.argv[3] || '없음'; const b = await chromium.launch();
  const K = k => `${F1}|시험기록부|0|${k}`;
  const boot = async name => { const P = await pc(b, S, { name }); await P.ctx.addInitScript(() => { window.__LABFORM_TEST = true; }); const p = await P.open(); await p.evaluate(() => { location.hash = '#work'; }); const A = await P.frame(); await A.waitForFunction(() => window.__labTest && SHV.st === 'ok', null, { timeout: 60000 }); return P; };
  const P1 = await boot('PC1'), A = P1.F;
  await A.evaluate(() => { location.hash = '#qaqc'; }); await A.waitForSelector('.qapage'); await P1.add('오설록'); await P1.set(K('acc'), '98.7');
  await A.evaluate(P => { location.hash = ''; window.__labTest.setPermit(P); }, PM); await sleep(500);
  if (!(await A.evaluate(() => RD && RD.stacks.includes('#1')))) await A.click('[data-rd-stack="#1"]'); await sleep(500);
  await A.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' })));
  await A.evaluate(() => rdMakeFolders());   // 「만들기」를 눌러야 공유 폴더에 폴더·빈 기록부가 생김 (v3.0.x)
  await sleep(22000);
  const st1 = await A.evaluate(f => ({ on: !!(entry.wb[f] || {}).on, path: SHV.path, saved: Object.keys(SHV.saved || {}) }), F1); console.log('  PC1', JSON.stringify(st1));
  ok(!st1.on && st1.saved.length > 0, 'PC1: 값 안 넣은 기록부가 서버에 올라감', st1);
  const jp = st1.path; await P1.p.close();
  const P2 = await boot('PC2'), B = P2.F;
  if (me2 !== '없음') { await B.evaluate(() => { location.hash = '#qaqc'; }); await B.waitForSelector('.qapage'); await P2.add(me2); await P2.set(K('acc'), '101.5'); await sleep(2500); await B.evaluate(() => { location.hash = ''; }); }
  await sleep(3000); console.log('  PC2 qa', JSON.stringify(await B.evaluate(() => ({ me: qa.me, people: Object.keys(qa.people) }))));
  await B.evaluate(p => shOpenPath(p), jp); await sleep(3000);
  const view = async tag => { const o = await B.evaluate(f => { const w = entry.wb[f] || {}; return { cur: RD && RD.cur, on: !!w.on, typed: Object.fromEntries(Object.entries(w.vals || {}).map(([c, v]) => [c, v.v])), src: w.src && w.src.name, started: FILE_LIST.filter(isStarted).length }; }, F1); console.log('  [' + tag + ']', JSON.stringify(o)); return o; };
  let v = await view('연 직후'); ok(!v.on && !Object.keys(v.typed).length, 'PC2 연 직후: 빈 기록부', v);
  await sleep(35000); v = await view('35초 뒤');
  ok(!v.on && !Object.keys(v.typed).length, 'PC2: 아무도 값을 넣지 않은 기록부가 빈 채로 남음 (양식 예시 값이 넣은 값이 되지 않음)', v);
  const toasts = await B.evaluate(() => Array.from(document.querySelectorAll('.toast, #toast')).map(x => x.textContent).join(' | ')); console.log('  toast:', toasts.slice(0, 300));
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
