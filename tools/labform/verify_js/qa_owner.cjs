// QA/QC: 다른 PC가 측정을 이어서 열어도 기록부의 담당·QA 값은 값을 넣은 사람 것으로 남음. 폴더 읽기가 QA 칸을 「넣은 값」으로 굳히지 않음
//   node verify_js/qa_owner.cjs <빈 임시 폴더>   (work/LABVAULT.html 을 씀) [PC2 실험자 | 없음]
const { chromium, fs, path, startServer, pc, sleep, T, F1 } = require('./_pcs.cjs');
const PM = { site: '견본산업(주)', permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: [{ name: '염화수소', unit: 'ppm', masterId: 'hcl', limits: ['5'] }] }] };
const walk = (d, o = []) => { for (const n of fs.readdirSync(d)) { const p = path.join(d, n); if (fs.statSync(p).isDirectory()) walk(p, o); else o.push(p); } return o; };
(async () => { const ok = T('qa_owner'); const S = startServer(process.argv[2]); const me2 = process.argv[3] || '김하나'; const b = await chromium.launch();
  const K = k => `${F1}|시험기록부|0|${k}`;
  const boot = async name => { const P = await pc(b, S, { name }); await P.ctx.addInitScript(() => { window.__LABFORM_TEST = true; }); const p = await P.open(); await p.evaluate(() => { location.hash = '#work'; }); const A = await P.frame(); await A.waitForFunction(() => window.__labTest && SHV.st === 'ok', null, { timeout: 60000 }); return P; };
  const P1 = await boot('PC1'), A = P1.F;
  await A.evaluate(() => { location.hash = '#qaqc'; }); await A.waitForSelector('.qapage'); await P1.add('오설록'); await P1.set(K('acc'), '98.7'); await P1.set(K('mdl'), '0.031');
  await A.evaluate(P => { location.hash = ''; window.__labTest.setPermit(P); }, PM); await sleep(500);
  if (!(await A.evaluate(() => RD && RD.stacks.includes('#1')))) await A.click('[data-rd-stack="#1"]'); await sleep(500);
  await A.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' })));
  // PC1: 채취량 하나를 직접 넣음 (시작한 기록부)
  await A.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, F1); await A.waitForSelector('.entry [data-ec]', { timeout: 60000 }); await A.fill('[data-ec="계산과정!H3"]', '21.7'); await A.press('[data-ec="계산과정!H3"]', 'Tab'); await sleep(1000);
  await A.evaluate(() => { location.hash = ''; });
  const cellsOf = async (F, file) => F.evaluate(async b64 => { const bin = atob(b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); const B = await readBook(u); const g = (s, r) => { const x = B.sheets[s] && B.sheets[s].get(r); return x ? x.v : null; };
    let who; for (const [s, c] of Object.entries((INFO['시험기록부_염화수소.xlsx'] || {}).sheets || {})) if (c && c.tester && !c.tester.formula) { who = g(s, c.tester.cell); break; }
    return { D16: g('시험기록부', 'D16'), I16: g('시험기록부', 'I16'), who, H3: g('계산과정', 'H3') }; }, fs.readFileSync(file).toString('base64'));
  const hcl = () => walk(S.root).filter(f => /염화수소.*\.xlsx$/.test(f));
  await sleep(22000); let s0 = await cellsOf(A, hcl()[0]); console.log('  [PC1 이 올린 파일]', JSON.stringify(s0));
  ok(String(s0.who).replace(' (인)', '').replace(/ /g, '') === '오설록' && s0.D16 === 98.7 && s0.H3 === 21.7, 'PC1 파일: 담당 오설록 · 정확도 98.7 · 채취량 21.7', s0);
  const jp = await A.evaluate(() => SHV.path); await P1.p.close();   // PC1 은 닫음 (퇴근)
  // PC2
  const P2 = await boot('PC2'), B = P2.F;
  await B.evaluate(() => { location.hash = '#qaqc'; }); await B.waitForSelector('.qapage');
  if (me2 !== '없음') { await P2.add(me2); await P2.set(K('acc'), '101.5'); await sleep(2500); }
  console.log('  PC2 qa', JSON.stringify(await B.evaluate(() => ({ me: qa.me, people: Object.keys(qa.people) }))));
  await B.evaluate(() => { location.hash = ''; }); await B.evaluate(p => shOpenPath(p), jp); await sleep(3000);
  const view = async tag => { const o = await B.evaluate(async f => { const Bk = await readBook(await buildFile(f)); const w = entry.wb[f] || {}; let who; for (const [s, c] of Object.entries((INFO[f] || {}).sheets || {})) if (c && c.tester && !c.tester.formula) { const x = Bk.sheets[s].get(c.tester.cell); who = x ? x.v : null; break; }
      return { cur: RD && RD.cur, me: qa.me, who: String(who == null ? '' : who).replace(/\s*\(인\)$/, '').replace(/ /g, ''), D16: Bk.sheets['시험기록부'].get('D16').v, I16: Bk.sheets['시험기록부'].get('I16').v, typed: Object.fromEntries(Object.entries(w.vals || {}).map(([c, v]) => [c, v.v])), src: w.src && w.src.name }; }, F1); console.log('  [' + tag + '] PC2 화면', JSON.stringify(o)); return o; };
  let v = await view('연 직후');
  ok(v.typed['계산과정!H3'] === '21.7' && Object.keys(v.typed).length === 1, 'PC2 가 측정을 엶: PC1 이 넣은 값 하나만 넣은 값으로', v.typed);
  await sleep(25000); v = await view('25초 뒤(폴더 읽기 한 번 지남)');
  const s1 = await cellsOf(B, hcl()[0]); console.log('  [서버 파일]', JSON.stringify(s1));
  ok(!('시험기록부!D16' in v.typed), 'PC2: QA 칸(정확도)이 「직접 넣은 값」으로 굳지 않음', v.typed);
  ok(Object.keys(v.typed).length === 1, 'PC2: 사람이 넣지 않은 값(양식 예시 값)이 넣은 값으로 바뀌지 않음', v.typed);
  const exp = me2 === '없음' ? null : me2;
  ok((v.who || null) === exp ? (exp ? v.D16 === 101.5 : true) : (v.who === '오설록' && v.D16 === 98.7), '담당 이름과 QA 값의 주인이 같음 (담당=' + v.who + ', 정확도=' + v.D16 + ', MDL=' + v.I16 + ')', v);
  ok(s1.who === s0.who && s1.D16 === s0.D16 || (s1.who === me2 && s1.D16 === 101.5), '서버 파일: 담당·QA 값이 같은 사람 것', s1);
  // PC2 에서 QA 값을 고쳐 봄 → 이 기록부에 들어가나
  if (me2 !== '없음') { await B.evaluate(() => { location.hash = '#qaqc'; }); await B.waitForSelector('.qapage'); await P2.pick(me2); await P2.set(K('acc'), '102.2'); await B.evaluate(() => { location.hash = ''; }); await sleep(1000); v = await view('PC2 가 자기 정확도를 102.2 로 고친 뒤');
    ok(v.D16 === 98.7 && v.who === '오설록', '오설록이 값을 넣은 기록부는 PC2 실험자가 자기 QA 값을 고쳐도 오설록 것으로 남음', v); }
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
