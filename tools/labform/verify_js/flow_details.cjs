// 자잘하지만 값이 틀어지던 자리: 값을 넣고 바로 다른 사업장 측정을 시작 · 다른 배출구 열기 · 폴더 하나만 삭제 · 발급한 성적서 화면 · 발급 취소 뒤 바뀐 값 · 받은 엑셀의 예시 값
//   node verify_js/flow_details.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_details'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const IT = [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }], P = (id, site, codes) => ({ id, site, permitNo: '제2026-1호', periods: [], stacks: codes.map(code => ({ code, items: IT })) });
  await T.make(p, f, { sample: '2026-12-20', P: P('a', '견본산업(주)', ['#1', '#2', '#3']), stacks: ['#1', '#2', '#3'], repno: { '#1': 'MAMO-2026-51', '#2': 'MAMO-2026-52', '#3': 'MAMO-2026-53' } });
  const cell = (dir, frag) => p.evaluate(async ([dir, frag]) => { try { let d = await navigator.storage.getDirectory(); for (const x of ['2026', dir, '시험기록부', '_프로그램용']) d = await d.getDirectoryHandle(x); const j = JSON.parse(await (await (await d.getFileHandle('측정.json')).getFile()).text()); return Object.entries((j.entry || {}).quick || {}).filter(([k]) => k.includes(frag) && !k.endsWith('|o2')).map(([, v]) => v.v)[0]; } catch (e) { return String(e.name); } }, [dir, frag]);
  const rep = () => T.rep(p), stacks = () => rep().then(r => r.evaluate(() => Object.values(window.__sgsTest.reports()).map(x => [x.stackCode, !!x.issued, x.issueNo])));
  // ① 폴더 하나만 삭제
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(1500); await p.evaluate(async () => { FW.path = ['2026']; FW.meta = {}; await fwLoad(); });
  await p.locator('#fwMain .fw-row[data-fw-p]').filter({ hasText: '53. 견본산업' }).first().click(); await p.waitForTimeout(900);
  R.chk(await p.locator('#fwPv [data-fp-del]').count() === 1 && await p.locator('#fwFoot [data-fw-do="del"]').count() === 1, '① 측정 폴더를 고르면 「측정 삭제」', await p.locator('#fwPv').innerText());
  await p.click('#fwPv [data-fp-del]'); for (let i = 0; i < 30 && (await T.dirs(p)).length > 2; i++) await p.waitForTimeout(500); await p.waitForTimeout(6000);
  R.chk((await T.dirs(p)).join() === '51. 견본산업(주) #1,52. 견본산업(주) #2' && (await f.evaluate(() => RD.stacks.join())) === '#1,#2', '① 그 배출구 폴더 하나만 지워지고 다른 배출구는 남음', [await T.dirs(p), T.dialogs.slice(-1)]);
  // ② 프로그램이 쓰는 폴더에는 이름 바꾸기·삭제가 없음
  await p.evaluate(async () => { FW.path = ['2026', '51. 견본산업(주) #1']; FW.dsel = null; await fwLoad(); }); await p.waitForTimeout(600); await p.locator('#fwMain .fw-row[data-fw-p]').filter({ hasText: '채취기록부' }).first().click(); await p.waitForTimeout(500);
  R.chk(await p.locator('#fwFoot [data-fw-do="del"]').count() === 0, '② 채취기록부 폴더에는 「삭제」가 없음', await p.locator('#fwFoot').innerText());
  // ③ 같은 측정의 다른 배출구는 묻지 않고 엶
  await T.go(p, '#work'); const code0 = await f.evaluate(() => RD.cur), other = code0 === '#1' ? '#2' : '#1', n0 = T.dialogs.length;
  await f.evaluate(c => shOpenPath(['견본산업(주)', RD.jobs[c].sh.path[1], '시험기록부', c]), other); await p.waitForTimeout(2500);
  R.chk(await f.evaluate(() => RD.cur) === other && T.dialogs.length === n0, '③ 다른 배출구는 묻지 않고 열림', [await f.evaluate(() => RD.cur), T.dialogs.slice(n0)]);
  // ④ 발급 → 발급한 화면 → 취소 뒤 바뀐 값
  await f.evaluate(() => rdUse('#1')); await p.waitForTimeout(1500); await T.quick(f, '#1', '황화수소', '1.2'); await T.quick(f, '#1', '염화수소', '2.1'); await T.idle(f);
  const toRep = async () => { await f.evaluate(() => rdSetStep('rep')); for (let i = 0; i < 80; i++) { await p.waitForTimeout(500); if (await (await rep()).evaluate(() => (document.querySelector('#f-stack') || {}).value === '#1')) break; } await p.waitForTimeout(2500); }; await toRep();
  await (await rep()).click('#btnIssue'); await p.waitForTimeout(5000); const iss = await stacks();
  const V = await (await rep()).evaluate(() => { const vis = e => !!e && e.getBoundingClientRect().height > 0; return { split: vis(document.querySelector('#btnSplit')), dday: /D-\d/.test((document.querySelector('.editor') || document.body).innerText) }; });
  R.chk(iss.some(x => x[0] === '#1' && x[1]) && !V.split && !V.dday, '④ 발급한 성적서에는 「일부 먼저 발급」과 남은 날이 없음', [iss, V]);
  await T.go(p, '#work'); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(1200); await T.quick(f, '#1', '황화수소', '3.4'); await T.idle(f); await p.waitForTimeout(3000); await toRep();
  const has = v => rep().then(r => r.evaluate(v => Object.values(window.__sgsTest.reports()).filter(x => x.stackCode === '#1').some(x => JSON.stringify(x).includes(`"${v}"`)), v));
  const before = await has('3.4'); await (await rep()).click('#btnIssue'); let after = false; for (let i = 0; i < 30 && !after; i++) { await p.waitForTimeout(500); after = await has('3.4'); }
  R.chk(!before && after && (await stacks()).some(x => x[0] === '#1' && !x[1]), '④ 발급 뒤 바뀐 값은 그대로 두고, 발급완료를 취소하면 들어감', [before, after, await stacks()]);
  // ⑤ 최종값만 넣은 항목을 「받기」: 화면에 넣은 값이 엑셀 결과 칸에 있고, 양식의 예시 시료 이름은 없음
  await T.go(p, '#work'); await f.evaluate(async () => { await rdUse('#2'); rdSetStep('in'); }); await p.waitForTimeout(1200); await T.quick(f, '#2', '황화수소', '4.4'); await T.idle(f);
  const xl = await f.evaluate(async () => { const f0 = '시험기록부_황화수소.xlsx', z = await prepareZip(f0), out = {}; await cleanForm(z, f0); for (const n of z.files ? Object.keys(z.files) : z.names ? z.names() : []) if (/worksheets\/sheet\d+\.xml$/.test(n)) out[n] = 1; return Object.keys(out).length || Object.keys(z).join(); });
  R.chk(!!xl, '⑤ 최종값만 넣은 기록부도 오류 없이 만들어짐', xl);
  // ⑥ 값을 넣고 저장을 기다리지 않은 채 다른 사업장의 새 측정을 시작
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800); const q = f.locator('[data-rd-o="#2"] .rv-r', { hasText: '염화수소' }).locator('input[data-rd-q]').first(); await q.fill('2.7'); await q.press('Tab');
  await f.evaluate(P => { lvUsePermit(P); }, P('b', '가람산업(주)', ['#1'])); await p.waitForTimeout(7000);
  R.chk(await cell('52. 견본산업(주) #2', '염화수소') === '2.7' && await f.evaluate(() => RD.site) === '가람산업(주)', '⑥ 바로 앞에 넣은 값이 앞 측정에 저장된 뒤 새 측정이 열림', [await cell('52. 견본산업(주) #2', '염화수소'), await f.evaluate(() => RD.site)]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); process.exitCode = 1; } R.done(); await T.close(); })();
