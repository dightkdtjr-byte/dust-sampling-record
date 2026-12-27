// 폴더의 엑셀을 사람이 고침(프로그램은 모두 닫혀 있음) → 다른 PC(B, 브라우저 기억 없음)가 그 측정을 열면 읽는가: 연 배출구(#1)·다른 배출구(#2) · 읽기 전에 B 가 같은 기록부에 값을 넣으면
//   편집 중 표시(8시간)가 남은 다른 배출구도 읽고, 화면에서 한 칸 고쳐 저장해도 엑셀에서 고친 값이 덮이지 않음
//   node verify_js/open_other_stack.cjs work/rounds/final/시험기록부.html <빈 임시 폴더>
const { chromium, fs, path, start, pc, saved, idle, typeIn, newRound, SITE } = require('./_pc2.cjs');
const HH = require('./_fold.cjs');
const IT = [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }];
const PERMIT = { site: SITE, permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: IT }, { code: '#2', items: IT }] };
const H2S = '시험기록부_황화수소.xlsx', V = { '계산과정!K3': '20.5', '계산과정!B6': '0.42', '계산과정!B7': '0.44', '계산과정!B8': '0.43' };
const walk = (d, o = []) => { for (const n of fs.readdirSync(d)) { const p = path.join(d, n); if (fs.statSync(p).isDirectory()) walk(p, o); else o.push(p); } return o; };
(async () => { const [html, tmp, mode] = process.argv.slice(2); const root = path.join(tmp, 'LABVAULT'); const S = start(html, root); const b = await chromium.launch(); let pass = 0, fail = 0;
  const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  ✓ ' : '  ✕ ') + m + (x === undefined ? '' : ' · ' + JSON.stringify(x).slice(0, 700))); };
  const A = await pc(b, S, 'A'); await newRound(A, '오설록', ['#1', '#2'], PERMIT); await A.evaluate(async () => { await rdUse('#1'); await rdMakeFolders(); }); await A.waitForTimeout(3000); await idle(A);
  let t0 = await A.evaluate(() => SHV.at || 0); await typeIn(A, H2S, V); await A.evaluate(() => shAuto(50)); await saved(A, t0); await A.waitForTimeout(20000); await idle(A); await require('./_sp_make.cjs').blank(A); await A.evaluate(() => shAuto(50)); await A.waitForTimeout(2500); await idle(A);
  const files = () => walk(root).filter(f => /황화수소.*시험기록부\.xlsx$/.test(f)).sort(); console.log('  공유 폴더 기록부', files().map(f => path.relative(root, f)));
  const st = (p, code) => p.evaluate(([f, c]) => withJob(c, () => { const w = entry.wb[f] || {}; return { B6: w.vals && w.vals['계산과정!B6'] && w.vals['계산과정!B6'].v, K3: w.vals && w.vals['계산과정!K3'] && w.vals['계산과정!K3'].v, src: w.src && w.src.name }; }), [H2S, code]);
  console.log('  A 화면 #1', JSON.stringify(await st(A, '#1'))); await A.context().close();   // A 는 닫음
  const B = await pc(b, S, 'B'); await B.evaluate(HH.inpage); await B.evaluate(() => { window.__toasts = []; const o = window.toast; window.toast = function (m) { window.__toasts.push(String(m)); return o.apply(this, arguments); }; });
  // 사람이 엑셀에서 고쳐 저장: #1 은 B6 0.42 → 0.91, #2 는 빈 기록부에 값을 채움
  const edit = async (file, edits) => { const out = await B.evaluate(async ([b64, e]) => { const bin = atob(b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); const r = await H.edit(u, e); let s = ''; for (let i = 0; i < r.bytes.length; i += 8192) s += String.fromCharCode.apply(null, r.bytes.subarray(i, i + 8192)); return btoa(s); }, [fs.readFileSync(file).toString('base64'), edits]); fs.writeFileSync(file, Buffer.from(out, 'base64')); };
  const f1 = files().find(f => /#1/.test(f)), f2 = files().find(f => /#2/.test(f));
  await edit(f1, { '계산과정!B6': { v: 0.91 } }); await edit(f2, { '계산과정!K3': { v: 20.5 }, '계산과정!B6': { v: 0.61 }, '계산과정!B7': { v: 0.62 }, '계산과정!B8': { v: 0.63 } });
  if (mode === 'old') for (const lf of walk(root).filter(f => /편집중\.json$/.test(f))) { const L = JSON.parse(fs.readFileSync(lf, 'utf8')); L.at = new Date(Date.now() - 9 * 3600e3).toISOString(); fs.writeFileSync(lf, JSON.stringify(L)); }   // 다음 날(편집 중 표시 8시간 지남)
  await B.evaluate(p => shOpenPath(p), [SITE, '2026-11-20 회차', '시험기록부', '#1']).catch(e => console.log('open', String(e).slice(0, 200)));
  await B.waitForFunction(() => window.__labTest.rd() && window.__labTest.rd().cur, null, { timeout: 30000 }); console.log('  B 가 연 직후', JSON.stringify({ cur: await B.evaluate(() => RD.cur), dlg: B.__dlg, s1: await st(B, '#1'), s2: await st(B, '#2') }));
  await B.waitForTimeout(40000); await idle(B);
  const s1 = await st(B, '#1'), s2 = await st(B, '#2'); console.log('  B 40초 뒤 #1', JSON.stringify(s1), '#2', JSON.stringify(s2), '알림', JSON.stringify(await B.evaluate(() => window.__toasts)), '상태', JSON.stringify(await B.evaluate(() => SHV.msg)));
  ok(s1.B6 === '0.91', 'B: 연 배출구(#1)의 엑셀에서 고친 값(0.91)을 읽음', s1);
  ok(s2.B6 === '0.61', 'B: 다른 배출구(#2)의 엑셀에 사람이 넣은 값(0.61)을 읽음', s2);
  // B 가 #2 의 다른 칸(K3)만 화면에서 고침 → 사람이 엑셀에 넣은 B6 는 화면에도 폴더 파일에도 남음
  await B.evaluate(async () => { await rdUse('#2'); }); await B.waitForTimeout(1500); await typeIn(B, H2S, { '계산과정!K3': '19.9' });
  let disk = null; for (let i = 0; i < 12; i++) { await B.waitForTimeout(5000); await idle(B); disk = await B.evaluate(async b64 => { const bin = atob(b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return [(await H.cell(u, '계산과정!B6')), (await H.cell(u, '계산과정!K3'))]; }, fs.readFileSync(f2).toString('base64')); if (disk[1] && disk[1].v === 19.9) break; }
  const s2c = await st(B, '#2'), m2 = await B.evaluate(() => SHV.msg);
  ok(s2c.B6 === '0.61' && disk[0] && disk[0].v === 0.61 && disk[1] && disk[1].v === 19.9, 'B 가 #2 에서 다른 칸을 고쳐 저장해도 사람이 넣은 0.61 이 남음 (화면·폴더 파일)', { 화면: s2c, 파일: disk });
  ok(!(m2 && m2.lock), '열기 확인에 답한 측정은 다른 배출구에서도 저장이 멈추지 않음', m2);
  ok(!B.__errs.length, '화면 오류 없음', B.__errs.slice(0, 2));
  console.log(`open_other_stack: 시험 통과 ${pass}/${pass + fail}`); await b.close(); S.close(); process.exit(fail ? 1 : 0); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
