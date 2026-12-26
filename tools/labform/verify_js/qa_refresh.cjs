// QA/QC: QA 값·이 PC 실험자를 바꾸면 미리 만들어 둔 빈 기록부(모든 배출구)의 공유 폴더 엑셀도 다시 써짐
//   node verify_js/qa_refresh.cjs <빈 임시 폴더>   (work/LABVAULT.html 을 씀)
const { chromium, fs, path, startServer, pc, sleep, T, F1 } = require('./_pcs.cjs');
const IT = [{ name: '염화수소', unit: 'ppm', masterId: 'hcl', limits: ['5'] }];
const PM = { site: '(주)가나다', permitNo: '제2026-3호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: IT }, { code: '#2', items: IT }] };
const walk = (d, o = []) => { for (const n of fs.readdirSync(d)) { const p = path.join(d, n); if (fs.statSync(p).isDirectory()) walk(p, o); else o.push(p); } return o; };
(async () => { const ok = T('qa_refresh'); const S = startServer(process.argv[2]); const b = await chromium.launch(); const P1 = await pc(b, S, { name: 'PC1' });
  await P1.ctx.addInitScript(() => { window.__LABFORM_TEST = true; });
  const p = await P1.open(); await p.evaluate(() => { location.hash = '#work'; }); const A = await P1.frame();
  await A.waitForFunction(() => window.__labTest && SHV.st === 'ok', null, { timeout: 60000 });
  const KC = k => `${F1}|시험기록부|0|${k}`;
  await A.evaluate(() => { location.hash = '#qaqc'; }); await A.waitForSelector('.qapage'); await P1.add('오설록'); await P1.set(KC('acc'), '98.7'); await P1.add('김하나'); await P1.set(KC('acc'), '101.5');
  await A.evaluate(P => { location.hash = ''; window.__labTest.setPermit(P); }, PM); await sleep(500);
  for (const c of ['#1', '#2']) if (!(await A.evaluate(c => RD && RD.stacks.includes(c), c))) await A.click(`[data-rd-stack="${c}"]`); await sleep(500);
  for (const c of ['#2', '#1']) { await A.evaluate(async c => { await rdUse(c); }, c); await sleep(300); await A.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' }))); await sleep(300); }
  console.log('  만든 수', await A.evaluate(() => rdMakeFolders()), JSON.stringify(await A.evaluate(() => ({ cur: RD.cur, me: qa.me }))));
  const cellsOf = async file => A.evaluate(async ([b64, f]) => { const bin = atob(b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); const B = await readBook(u); const g = (s, r) => { const x = B.sheets[s] && B.sheets[s].get(r); return x ? x.v : null; };
    let who; for (const [s, c] of Object.entries((INFO[f] || {}).sheets || {})) if (c && c.tester && !c.tester.formula) { who = g(s, c.tester.cell); break; } return [who, g('시험기록부', 'D16')]; }, [fs.readFileSync(file).toString('base64'), F1]);
  const snap = async tag => { const o = {}; for (const f of walk(S.root).filter(f => /261120_[^\\/]*시험기록부\.xlsx$/.test(f)).sort()) { const r = path.relative(S.root, f).split(path.sep); o[r[1]] = await cellsOf(f); } console.log('  [' + tag + '] 서버 파일 [담당, 정확도]:', JSON.stringify(o)); return o; };
  await sleep(20000); let s = await snap('처음(20초 뒤)');
  ok(Object.keys(s).length === 2 && Object.values(s).every(x => x[0] === '오설록' && x[1] === 98.7), '처음: 배출구 둘의 빈 기록부에 오설록·98.7', s);
  await A.evaluate(() => { location.hash = '#qaqc'; }); await A.waitForSelector('.qapage'); await P1.pick('오설록'); await P1.set(KC('acc'), '97.3');
  await A.evaluate(() => { location.hash = ''; }); await sleep(35000); s = await snap('정확도 97.3 으로 고치고 목록에서 35초');
  for (const [k, x] of Object.entries(s)) ok(x[1] === 97.3, 'QA 고친 값이 서버 파일에: ' + k, x);
  await A.evaluate(() => { location.hash = '#qaqc'; }); await A.waitForSelector('#qaMe'); await A.selectOption('#qaMe', '김하나'); await A.evaluate(() => { location.hash = ''; }); await sleep(35000); s = await snap('이 PC 실험자 → 김하나, 목록에서 35초');
  for (const [k, x] of Object.entries(s)) ok(x[0] === '김하나' && x[1] === 101.5, '실험자 바꾼 것이 서버 파일에: ' + k, x);
  await A.evaluate(async () => { await rdUse('#2'); }); await sleep(25000); s = await snap('배출구 #2 로 바꾸고 25초');
  const k2 = Object.keys(s).find(k => /#2/.test(k)); ok(s[k2][0] === '김하나' && s[k2][1] === 101.5, '배출구를 바꿔 열면 그 배출구 파일이 새 값으로: ' + k2, s[k2]);
  console.log('  PC 화면이 만드는 엑셀:', JSON.stringify(await A.evaluate(async f => { const B = await readBook(await buildFile(f)); return [qaWho(f), B.sheets['시험기록부'].get('D16').v, Object.keys((entry.wb[f] || {}).vals || {})]; }, F1)));
  ok(!P1.errs.length, '화면 오류 없음', P1.errs.slice(0, 3));
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
