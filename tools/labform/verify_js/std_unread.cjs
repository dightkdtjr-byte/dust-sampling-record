// 사람이 폴더에서 고쳐 저장했고 프로그램이 아직 읽지 않은 엑셀은, 표준물질·QA 변경으로 기록부를 다시 쓸 때 덮지 않고 먼저 읽음
//   (값 넣기 화면에 머무는 동안은 폴더 읽기가 쉼 → 그 사이 들어온 변경이 고친 값을 지우던 것)
//   node verify_js/std_unread.cjs work/rounds/final/시험기록부.html
const H = require('./_fold.cjs');
async function one(mode) {
  const permit = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '염화수소', unit: 'ppm', limits: ['5'], masterId: 'hcl' }] }, { code: '#2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }] }] };
  const t = await H.start(process.argv[2], { permit }); const p = t.p; await p.evaluate(H.inpage); const out = { mode };
  await t.idle(); for (let i = 0; i < 90; i++) { const l = await p.evaluate(() => H.ls(H.path())); if (l && l.filter(x => /^\d\d\./.test(x)).length >= 2) break; await p.waitForTimeout(1000); }
  await require('./_sp_make.cjs').blank(p, false);   // 사람이 받아서 폴더에 넣음 (프로그램은 모르는 파일)
  out.dirs = await p.evaluate(() => H.ls(H.path())); out.scan0 = await t.scan();
  const info = await p.evaluate(() => { const f = H.f(/염화수소/), d = H.f(/먼지/); const g = STD_G.find(g => g.use.some(u => u.f === f)); return { f, d, gid: g && g.id, dir: [...H.path(), outDir(f)], lotCell: g && g.use.find(u => u.f === f).sheet + '!' + g.use.find(u => u.f === f).c.lot }; });
  out.info = info;
  // 사용자는 먼지 값 넣기 화면에 머무름 (이 동안 폴더 읽기는 쉼)
  await p.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, info.d); await p.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  // 동료가 폴더의 염화수소 엑셀을 열어 채취량을 넣고 저장
  out.edit = await p.evaluate(async dir => { const n = (await H.ls(dir)).find(x => /\.xlsx$/.test(x)); const e = await H.edit(await H.get(dir, n), { '계산과정!H3': { v: 21.7 } }); await H.put(dir, n, e.bytes); return [n, e.log]; }, info.dir);
  out.scanWhileIn = await p.evaluate(() => window.__labTest.folderScan());
  if (mode === 'std') { // 다른 PC가 표준물질 lot 을 고침 → 이 PC가 받음 (30초마다 도는 stdPull 을 바로 부름)
    await p.evaluate(async gid => { const h = await LVShare.getDir(); await LVShare.write(h, STD_DIR, STD_FILE, JSON.stringify({ app: '시험기록부', saved: new Date(Date.now() + 1000).toISOString(), who: '오설록', v: { [gid]: { lot: 'NEW-LOT-77' } } })); await stdPull(); }, info.gid); }
  if (mode === 'qa') { await p.evaluate(async f => { const h = await LVShare.getDir(); await LVShare.write(h, QA_DIR, '오설록.json', JSON.stringify({ app: '시험기록부', name: '오설록', saved: new Date(Date.now() + 1000).toISOString(), v: { [`${f}|시험기록부|0|acc`]: 98.7 } })); await qaPull(); qa.me = '오설록'; qaTouch('오설록'); }, info.f); }
  await p.waitForTimeout(16000); await p.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 120000 });   // 값 넣기 화면에 16초 더 머무름 (그 사이 저장이 여러 번 돌아도 덮지 않아야 함)
  out.mid = await p.evaluate(async dir => { const n = (await H.ls(dir)).find(x => /\.xlsx$/.test(x)); return H.cell(await H.get(dir, n), '계산과정!H3'); }, info.dir);
  out.stdNow = await p.evaluate(() => JSON.stringify(std.v).slice(0, 200));
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(500);
  out.scan1 = await t.scan(); await p.waitForTimeout(1500); out.scan2 = await t.scan();
  out.st = await p.evaluate(f => H.state(f), info.f);
  out.file = await p.evaluate(async ([dir, lc]) => { const n = (await H.ls(dir)).find(x => /\.xlsx$/.test(x)); const b = await H.get(dir, n); return { H3: await H.cell(b, '계산과정!H3'), lot: lc ? await H.cell(b, lc) : null }; }, [info.dir, info.lotCell]);
  out.toasts = await t.toastsOf(); out.errs = t.errs;
  const kept = out.st.vals['계산과정!H3'] === '21.7' || (out.file.H3 && out.file.H3.v === 21.7);
  const lab = mode === 'std' ? '표준물질' : 'QA';
  ok(out.mid && out.mid.v === 21.7, `[${lab} 변경] 값 넣기 화면에 머무는 동안 폴더의 엑셀(21.7)을 덮지 않음`, out.mid);
  ok(kept, `[${lab} 변경] 사람이 엑셀에 넣은 21.7 이 사라지지 않음`, { 화면: out.st.vals, 파일: out.file.H3 });
  ok(out.st.vals['계산과정!H3'] === '21.7' && out.file.H3 && out.file.H3.v === 21.7, `[${lab} 변경] 읽은 뒤 화면·폴더 파일 모두 21.7`, { 화면: out.st.vals, 파일: out.file.H3 });
  if (mode === 'std') ok(out.file.lot && out.file.lot.v === 'NEW-LOT-77', '[표준물질 변경] 읽은 뒤 다시 쓴 파일에 새 lot 도 들어감', out.file.lot);
  ok(!out.errs.length, `[${lab} 변경] 화면 오류 없음`, out.errs.slice(0, 2));
  await t.stop(); }
let pass = 0, fail = 0; const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  ✓ ' : '  ✕ ') + m + (c || x === undefined ? '' : ' · ' + JSON.stringify(x).slice(0, 600))); };
(async () => { for (const m of ['std', 'qa']) await one(m); console.log(`std_unread: 시험 통과 ${pass}/${pass + fail}`); process.exit(fail ? 1 : 0); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
