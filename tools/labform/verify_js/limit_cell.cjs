// 허가배출기준 한 칸 (limit_cell.py): 중금속 물질 장 J17:K17 · 첫 장 요약표 G:H · 비소 J18:K18 이 합쳐졌고, 옆 칸(K17·K18·H12~)은 비었으며,
//   표준산소 숫자는 인쇄 안 되는 칸(AE32 · Y27)에서 읽어 산소 보정·초과 판정이 그대로 되는지 (프로그램 안 계산 엔진으로)
//   node verify_js/limit_cell.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('limit_cell'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const run = (n, sets, want) => f.evaluate(async ({ n, sets, want }) => { const name = Object.keys(FILES).find(x => x.includes(n)), z = await JSZip.loadAsync(Uint8Array.from(atob(FILES[name]), c => c.charCodeAt(0)));
    for (const [sh, c, v, text] of sets) { const q = await sheetPath(z, sh); z.file(q, setCell(await z.file(q).async('string'), c, v, text)); }
    await LabRecalc.recalcWorkbookCaches(z, { compat: 'excel', write: true, today: new Date() }); const B = await readBook(await z.generateAsync({ type: 'uint8array' })), o = {};
    for (const k of want) { const i = k.lastIndexOf('!'), s = B.sheets[k.slice(0, i)], t = s && s.get(k.slice(i + 1)); o[k] = t ? t.v : null;
      if (/!(K17|K18|H1[2-8])$/.test(k)) { const x = await z.file(await sheetPath(z, k.slice(0, i))).async('string'), m = new RegExp('<c r="' + k.slice(i + 1) + '"[^>]*?(/>|>(.*?)</c>)', 's').exec(x); o[k] = m && /<[vf]\b|<is>/.test(m[2] || '') ? 'FILLED' : null; } }   // 합친 칸의 오른쪽 칸: 읽기 도구는 왼쪽 칸 값을 돌려주므로 파일 글에서 빈칸인지 봄
    const mg = {}; for (const sh of new Set(want.map(k => k.slice(0, k.lastIndexOf('!'))))) mg[sh] = ((await z.file(await sheetPath(z, sh)).async('string')).match(/<mergeCell ref="[^"]+"/g) || []).map(x => x.slice(16, -1)); return { o, mg }; }, { n, sets, want });
  const blank = v => v === null || v === undefined || v === '';
  // 중금속: 시료 0.5·0.52·0.51, 바탕 0.01·0.012·0.011 (기기 자료 대신 바로)
  const M = ['구리화합물', '납화합물', '아연화합물', '크로뮴화합물', '니켈화합물', '카드뮴화합물', '베릴륨화합물'], V = { 구리화합물: 'V3', 아연화합물: 'V4', 크로뮴화합물: 'V5', 니켈화합물: 'V6', 납화합물: 'V7', 카드뮴화합물: 'V8', 베릴륨화합물: 'V9' }, S0 = '시험기록부-금속화합물';
  const data = [...'CDEFGHI'].flatMap(c => [[11, 0.5], [12, 0.52], [13, 0.51], [6, 0.01], [7, 0.012], [8, 0.011]].map(([r, v]) => ['계산과정', c + r, v]));
  const want = [...M.flatMap(m => ['J17', 'K17', 'AE32', 'J22', 'L22', 'D17'].map(c => m + '!' + c)), ...[12, 13, 14, 15, 16, 17, 18].flatMap(r => ['A', 'G', 'H', 'I'].map(c => S0 + '!' + c + r)), ...[...'CDEFGHI'].map(c => '계산과정!' + c + 22)];
  const lim = (cu, rest, o2) => [...data, ...M.map(m => [S0, V[m], m === '구리화합물' ? cu : rest, true]), ['계산과정', 'C23', o2]];
  let r = await run('중금속', lim('', '', 9.5), want);
  R.chk(M.every(m => r.mg[m].includes('J17:K17')) && [12, 13, 14, 15, 16, 17, 18].every(k => r.mg[S0].includes(`G${k}:H${k}`)), '① 합쳐짐: 물질 장 J17:K17 (7장) · 요약표 G12:H12 ~ G18:H18', r.mg[S0]);
  R.chk(M.every(m => blank(r.o[m + '!K17']) && blank(r.o[m + '!AE32']) && blank(r.o[m + '!L22']) && r.o[m + '!D17'] === '0.050'), '② 기준 없음: 보정 안 함 (결과 0.050, 표준산소 적용 칸 빈칸)', M.map(m => r.o[m + '!D17']));
  r = await run('중금속', lim('10', '1.0', 9.5), want);
  R.chk(r.o['구리화합물!J17'] == '10' && r.o['아연화합물!J17'] === '1.0' && M.every(m => blank(r.o[m + '!AE32']) && blank(r.o[m + '!K17']) && r.o[m + '!D17'] === '0.050'), '③ 기준 10 · 1.0: 적힌 그대로 한 칸, 보정 안 함', [r.o['구리화합물!J17'], r.o['아연화합물!J17'], M.map(m => [r.o[m + '!AE32'], r.o[m + '!K17'], r.o[m + '!D17']])]);
  r = await run('중금속', lim('0.15(12)', '0.01\n(12)', 9.5), want); const cor = 0.0498 * (21 - 12) / (21 - 9.5);
  R.chk(r.o['구리화합물!J17'] === '0.15(12)' && blank(r.o['구리화합물!K17']) && r.o['구리화합물!AE32'] === 12 && Math.abs(r.o['구리화합물!L22'] - cor) < 0.0005 && r.o['구리화합물!D17'] === '0.039', '④ 기준 0.15(12) · 실측산소 9.5: 한 칸에 0.15(12), 결과 = 0.0498×9/11.5 = 0.039', [r.o['구리화합물!J17'], r.o['구리화합물!K17'], r.o['구리화합물!AE32'], r.o['구리화합물!J22'], r.o['구리화합물!L22'], r.o['구리화합물!D17']]);
  R.chk(r.o['아연화합물!D17'] === '0.039 (초과)' && r.o['아연화합물!AE32'] === 12, '⑤ 줄 바꿈이 든 기준 「0.01↵(12)」: 보정하고 초과 표시', r.o['아연화합물!D17']);
  const row = [12, 13, 14, 15, 16, 17, 18].find(k => r.o[S0 + '!A' + k] === '구리화합물');
  R.chk(r.o[S0 + '!G' + row] === '0.15(12)' && [12, 13, 14, 15, 16, 17, 18].every(k => blank(r.o[S0 + '!H' + k])) && r.o[S0 + '!I' + row] === '0.039', '⑥ 요약표: 기준 한 칸에 0.15(12), 옆 칸은 빔, 결과 0.039', [row, r.o[S0 + '!G' + row], r.o[S0 + '!I' + row], [12, 13, 14, 15, 16, 17, 18].map(k => r.o[S0 + '!H' + k])]);
  R.chk([...'CDEFGHI'].every(c => r.o['계산과정!' + c + 22] === 12), '⑦ 계산과정 표준산소 줄(22행) = 12 (7물질)', [...'CDEFGHI'].map(c => r.o['계산과정!' + c + 22]));
  r = await run('중금속', lim('0.15(12)', '0.15(12)', ''), want);
  R.chk(M.every(m => r.o[m + '!D17'] === '실측산소 입력'), '⑧ 표준산소가 있는데 실측산소가 비면 「실측산소 입력」', r.o['구리화합물!D17']);
  // 비소
  const A = '시험기록부(As)', C = '계산과정(As)', wa = [A + '!J18', A + '!K18', A + '!Y27', A + '!J23', A + '!L23', A + '!D18', C + '!E21', C + '!F27'];
  let a = await run('비소', [[A, 'J18', '', true]], wa), base = a.o[A + '!J23'];
  R.chk(a.mg[A].includes('J18:K18') && blank(a.o[A + '!K18']) && blank(a.o[A + '!Y27']) && blank(a.o[A + '!L23']) && typeof base === 'number' && base > 0, '⑨ 비소 J18:K18 합쳐짐 · 기준 없음: 보정 안 함', [a.o[A + '!J23'], a.o[A + '!D18']]);
  const d0 = a.o[A + '!D18'];
  a = await run('비소', [[A, 'J18', '10', true], [C, 'E22', 9.5]], wa); R.chk(blank(a.o[A + '!Y27']) && a.o[A + '!D18'] === d0, '⑩ 비소 기준 10: 보정 안 함', a.o[A + '!D18']);
  a = await run('비소', [[A, 'J18', '0.15(12)', true], [C, 'E22', 9.5]], wa); const ca = a.o[C + '!F27'];
  R.chk(a.o[A + '!J18'] === '0.15(12)' && a.o[A + '!Y27'] === 12 && a.o[C + '!E21'] === 12 && Math.abs(a.o[A + '!L23'] - ca) < 0.0005 && Math.abs(ca - base * 9 / 11.5) < 0.0005 && a.o[A + '!D18'] !== d0, '⑪ 비소 기준 0.15(12) · 실측산소 9.5: 보정값이 결과', [a.o[A + '!J23'], a.o[A + '!L23'], a.o[A + '!D18']]);
  a = await run('비소', [[A, 'J18', '0.25(12)', true], [A, 'Y27', '-', true], [C, 'E22', 15]], wa);
  R.chk(blank(a.o[A + '!L23']) && a.o[A + '!D18'] === d0 && blank(a.o[C + '!E21']), '⑫ 비소: 표준산소 칸(Y27)에 "-" 를 적으면 예전 K18 처럼 보정 안 함', [a.o[A + '!L23'], a.o[A + '!D18']]);
  // 프로그램이 만든 파일: 허가증의 0.10(12) 이 물질 장 한 칸에 그대로
  const it = (name, unit, l, masterId) => ({ name, unit, limits: [l], masterId });
  await T.make(p, f, { stacks: ['#1'], P: { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [it('구리', 'mg/Sm³', '1.0', 'cu'), it('아연', 'mg/Sm³', '5', 'zn'), it('니켈', 'mg/Sm³', '0.10(12)', 'ni'), it('황화수소', 'ppm', '5', 'h2s')] }, { code: '#2', items: [it('암모니아', 'ppm', '20', 'nh3')] }] } });
  const got = await f.evaluate(async () => { const o = {}; for (const x of rdFilesSafe()) { if (!/중금속/.test(x)) continue; const u = await buildFile(x), z = await JSZip.loadAsync(u); await LabRecalc.recalcWorkbookCaches(z, { compat: 'excel', write: true, today: new Date() }); const B = await readBook(await z.generateAsync({ type: 'uint8array' })); const at = (sh, c) => { const t = B.sheets[sh] && B.sheets[sh].get(c); return t ? t.v : null; };
    const k = await z.file(await sheetPath(z, '니켈화합물')).async('string'); o.metal = [at('구리화합물', 'J17'), at('니켈화합물', 'J17'), at('니켈화합물', 'AE32'), /<c r="K17"[^>]*\/>/.test(k), k.includes('<mergeCell ref="J17:K17"/>')]; } return o; });
  R.chk(got.metal && got.metal[0] === '1.0' && got.metal[1] === '0.10(12)' && got.metal[2] === 12 && got.metal[3] && got.metal[4], '⑬ 만든 중금속 기록부: 구리 1.0 · 니켈 0.10(12) 한 칸(J17:K17), 표준산소 12 는 인쇄 안 되는 칸', got.metal);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
