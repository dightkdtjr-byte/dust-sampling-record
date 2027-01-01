// 폴더의 시험기록부 읽기 지킴이 (가짜 공유 폴더 = OPFS, 이름은 모두 지어낸 것)
//   node verify_js/folder_guard.cjs work/rounds/final/시험기록부.html
//   ① 다른 배출구용 파일은 넣지 않고 알림 ② 배출구를 알 수 없는 파일(회차 폴더)은 지금 연 배출구에 넣지 않음 ③ 채취일이 다른 파일은 넣지 않고 회차 날짜도 그대로
//   ④ 읽지 못한 파일(시트 이름 바뀜·끊긴 파일)을 알림 ⑤ 같은 항목 파일이 둘이면 나중에 저장한 것 ⑥ 항목 폴더 안에서도 읽음 표시
//   ⑦ 엑셀에서 지운 칸·0 으로 고친 칸도 읽음 ⑧ 프로그램이 쓴 직후 사람이 고쳐 저장한 파일도 읽음 ⑨ 다른 PC에서 열어도 이미 읽은 옛 파일이 화면에서 고친 값을 되돌리지 않음
const H = require('./_fold.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 500))); };
(async () => {
  const t = await H.start(process.argv[2], { stacks: ['#1', '#2'] }); const p = t.p; await p.evaluate(H.inpage);
  await p.click('#rdStepNext').catch(() => {}); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]').catch(() => {}); await p.waitForTimeout(400);   // 입력 단계(폴더 칸이 보이는 화면)
  // 두 배출구 모두 항목 폴더가 생기면 받은 엑셀을 넣어 둠
  for (let i = 0; i < 60; i++) { await t.idle(); if (await p.evaluate(async () => { for (const c of ['#1', '#2']) if (!((await H.ls(H.path(c))) || []).some(x => /^\d\d\./.test(x))) return false; return true; })) break; await p.waitForTimeout(700); }
  await require('./_sp_make.cjs').blank(p, false);
  for (const c of ['#1', '#2']) { await t.idle(); await p.evaluate(c => window.__labTest.rdUse(c), c); await p.waitForTimeout(600);
    for (let i = 0; i < 90; i++) { if (await p.evaluate(async c => { const d = (await H.ls(H.path(c)) || []).find(x => /황화수소\/$/.test(x)); return !!d && RD.cur === c && !!SHV.path && ((await H.ls([...H.path(c), d.replace('/', '')])) || []).length > 0; }, c)) break; await p.waitForTimeout(700); } await t.idle(); }
  await p.evaluate(() => window.__labTest.rdUse('#1')); await p.waitForTimeout(500); await t.scan();
  await p.evaluate(async () => { const F0 = H.f(/황화수소/); await loadTpl(F0); const samp = Object.fromEntries(['J3', 'H3', 'G3', 'B3', 'B4', 'B5'].map(c => ['계산과정!' + c, { v: tplVal(F0, '계산과정!' + c) }]));   // 채취 값이 있어야 결과가 나옴
 for (const c of ['#1', '#2']) { const d = (await H.ls(H.path(c))).find(x => /황화수소\/$/.test(x)).replace('/', ''), dir = [...H.path(c), d], n = (await H.ls(dir))[0];
    window['__d' + c] = dir; window['__n' + c] = n; window['__b' + c] = (await H.edit(await H.get(dir, n), { '계산과정!B6': { v: 0.42 }, '계산과정!B7': { v: 0.44 }, '계산과정!B8': { v: 0.43 }, '계산과정!K3': { v: 20.5 }, ...samp })).bytes; } });
  const B6 = c => p.evaluate(c => H.state(H.f(/황화수소/), c).vals['계산과정!B6'], c);
  const res = c => p.evaluate(c => H.res(c).find(x => /황화/.test(x.f)).res.join(), c);
  const scan = async () => { const g = await t.scan(); await p.waitForTimeout(1500); await t.idle(); return g; };

  // ① #2 용 파일(대상 칸에 #2)을 #1 폴더에
  await p.evaluate(async () => { await H.put(H.path('#1'), '황화수소 2번 것.xlsx', window['__b#2']); });
  let g = await scan(), ts = await t.toastsOf();
  ok(g === 0 && (await B6('#1')) === undefined && (await B6('#2')) === undefined, '① 다른 배출구용 파일은 넣지 않음', { g, b1: await B6('#1') });
  ok(ts.some(x => /배출구가 달라 넣지 않았습니다/.test(x) && /2번 것/.test(x)), '① 넣지 않은 까닭을 알림', ts);
  // ② 대상이 이번 측정에 없는 배출구(#9)인 파일을 회차 폴더에 (지금 연 배출구에 넣던 것)
  await p.evaluate(async () => { const b = (await H.edit(window['__b#1'], { '시험기록부!D5': { v: '가람산업(주) #9' } })).bytes; await H.put(H.path('#1').slice(0, 2), '황화수소 9번.xlsx', b); });
  g = await scan(); ts = await t.toastsOf();
  ok(g === 0 && (await B6('#1')) === undefined && (await B6('#2')) === undefined && ts.some(x => /배출구가 달라 넣지 않았습니다/.test(x) && /9번/.test(x)), '② 배출구를 알 수 없는 파일은 지금 연 배출구에 넣지 않고 알림', ts);
  // ③ 채취일이 다른 파일
  const round0 = await p.evaluate(() => rdRoundDate());
  await p.evaluate(async () => { const b = (await H.edit(window['__b#1'], { '시험기록부!J6': { v: '2026-12-01' } })).bytes; await H.put(H.path('#1'), '황화수소 지난달.xlsx', b); });
  g = await scan(); ts = await t.toastsOf();
  ok(g === 0 && (await p.evaluate(() => rdRoundDate())) === round0 && ts.some(x => /채취일이 달라 넣지 않았습니다/.test(x)), '③ 채취일이 다른 파일은 넣지 않고 회차 날짜도 그대로', { g, ts });
  // ④ 읽지 못한 파일
  await p.evaluate(async () => { const zip = await JSZip.loadAsync(window['__b#1']); let wb = await zip.file('xl/workbook.xml').async('string'); wb = wb.replace('name="계산과정"', 'name="계산과정 (2)"'); zip.file('xl/workbook.xml', wb);
    await H.put(H.path('#1'), '황화수소 시트이름바뀜.xlsx', await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })); await H.put(H.path('#1'), '황화수소 끊긴파일.xlsx', window['__b#1'].slice(0, Math.floor(window['__b#1'].length * 0.6)));
    await H.put(H.path('#1'), '그냥 표.xlsx', await (async () => { const z = new JSZip(); z.file('a.txt', 'x'); return z.generateAsync({ type: 'uint8array' }); })()); });
  g = await scan(); ts = await t.toastsOf();
  ok(g === 0 && ts.some(x => /읽지 못한 파일/.test(x) && /시트이름바뀜/.test(x) && /끊긴파일/.test(x)), '④ 읽지 못한 파일을 까닭과 함께 알림', ts);
  g = await scan(); ts = await t.toastsOf(); ok(g === 0 && !ts.length, '④ 같은 파일은 다시 알리지 않음', ts);
  // ⑤ 같은 항목 파일이 둘: 나중에 저장한 것  ⑥ 항목 폴더 안의 읽음 표시
  await p.evaluate(async () => { const mk = async v => (await H.edit(window['__b#1'], { '계산과정!B6': { v }, '계산과정!B7': { v }, '계산과정!B8': { v } })).bytes;
    const x = await mk(0.2), y = await mk(0.9); fsBusy = true;   // 두 파일을 넣는 사이에 15초마다 도는 폴더 읽기가 끼지 않게
    await H.put(window['__d#1'], '황화수소 최종.xlsx', x); await new Promise(r => setTimeout(r, 1200)); await H.put(window['__d#1'], '황화수소 (1).xlsx', y); fsBusy = false; });
  g = await scan(); ts = await t.toastsOf();
  ok(g === 1 && String(await B6('#1')) === '0.9', '⑤ 같은 항목 파일이 둘이면 나중에 저장한 파일 값이 남음', { g, b: await B6('#1') });
  ok(ts.some(x => /마지막에 저장한 것을 넣었습니다: 황화수소 \(1\)\.xlsx/.test(x)), '⑤ 어느 파일을 넣었는지 알림', ts);
  const tree = await p.evaluate(async () => { await fbGoJob('#1'); fbGo([...FB.path, window['__d#1'][window['__d#1'].length - 1]]); await fbLoad(); return document.querySelector('#rdTree').innerText.replace(/\s+/g, ' '); });
  ok(/황화수소 \(1\)\.xlsx 읽음/.test(tree) && /황화수소 최종\.xlsx 옛 파일/.test(tree), '⑥ 항목 폴더 안에서도 읽음·옛 파일 표시가 보임', tree.slice(0, 300));
  // ⑦ 엑셀에서 지운 칸 · 0 으로 고친 칸 (넣는 동안에는 15초마다 도는 읽기를 멈춤)
  await p.evaluate(async () => { fsBusy = true; const b = (await H.edit(await H.get(window['__d#1'], '황화수소 (1).xlsx'), { '계산과정!B6': { v: null } })).bytes; await H.put(window['__d#1'], '황화수소 (1).xlsx', b); fsBusy = false; });
  g = await scan(); await t.toastsOf();
  ok(g === 1 && !(await B6('#1')), '⑦ 엑셀에서 지운 칸은 화면에서도 지워짐', { g, b: await B6('#1'), r: await res('#1') });
  await p.evaluate(async () => { fsBusy = true; const b = (await H.edit(await H.get(window['__d#1'], '황화수소 (1).xlsx'), { '계산과정!B6': { v: 0 }, '계산과정!B7': { v: 0 }, '계산과정!B8': { v: 0 } })).bytes; await H.put(window['__d#1'], '황화수소 (1).xlsx', b); fsBusy = false; });
  g = await scan(); await t.toastsOf();
  ok(g === 1 && String(await B6('#1')) === '0' && /불검출/.test(await res('#1')), '⑦ 0 으로 고친 값도 읽음 (불검출)', { g, b: await B6('#1'), r: await res('#1') });
  g = await scan(); ok(g === 0, '⑦ 고치지 않은 파일은 다시 읽지 않음', g);
  // ⑧ 프로그램이 파일을 다시 쓴 직후(다음 훑기 전) 사람이 그 파일을 고쳐 저장
  const t0 = await p.evaluate(() => SHV.at || 0);
  await p.evaluate(() => { const f = H.f(/황화수소/); for (const k of ['B6', 'B7', 'B8']) entSet(f, '계산과정!' + k, '0.30'); delete CALC[f]; rdTouch(); render(); boardIdle(); shAuto(50); });
  const win = await p.evaluate(async t0 => { for (let i = 0; i < 2000 && !(SHV.at && SHV.at > t0 && !SHV.busy && !SHV.pending); i++) await new Promise(r => setTimeout(r, 50));
    const key = [...window['__d#1'], window['__n#1']].join('/'), was = FSEEN[key]; const b = (await H.edit(await H.get(window['__d#1'], window['__n#1']), { '계산과정!B6': { v: 0.42 }, '계산과정!B7': { v: 0.44 }, '계산과정!B8': { v: 0.43 } })).bytes; await H.put(window['__d#1'], window['__n#1'], b); return was; }, t0);
  g = await scan(); await t.toastsOf();
  ok(g === 1 && String(await B6('#1')) === '0.42' && /3\.1/.test(await res('#1')), `⑧ 프로그램이 쓴 직후 사람이 고쳐 저장한 파일도 읽음 (고치기 전 표시: ${win})`, { g, b: await B6('#1'), r: await res('#1') });
  // ⑨ 화면에서 값을 고친 뒤 다른 PC(브라우저 기억 없음)에서 엶: 폴더에 남은 옛 파일(이미 읽은 것)이 값을 되돌리지 않음
  const t1 = await p.evaluate(() => SHV.at || 0);
  await p.evaluate(() => { const f = H.f(/황화수소/); entSet(f, '계산과정!B6', '0.60'); entSet(f, '계산과정!B7', '0.62'); entSet(f, '계산과정!B8', '0.61'); delete CALC[f]; rdTouch(); render(); boardIdle(); shAuto(50); });
  await p.waitForFunction(a => SHV.at && SHV.at > a && !SHV.busy && !SHV.pending, t1, { timeout: 100000 }); await p.waitForTimeout(1500); await t.idle();
  const path = await p.evaluate(() => H.path('#1'));
  await p.evaluate(() => { for (const k of Object.keys(localStorage)) if (/^labform-/.test(k)) localStorage.removeItem(k); });
  await t.boot(false); await p.evaluate(H.inpage); await p.evaluate(() => shDir(true)); await p.evaluate(path => shOpenPath(path), path);
  await p.waitForFunction(() => window.__labTest.rd() && window.__labTest.rd().cur, null, { timeout: 30000 }); await p.waitForTimeout(1200);
  await p.evaluate(async path => { const h = await LVShare.getDir(); for (const c of RD.stacks) { const q = rdFoldPath(c), l = await LVShare.readJSON(h, [...q, LVShare.P], '편집중.json'); if (l) { l.at = new Date(Date.now() - 9 * 3600e3).toISOString(); await LVShare.write(h, [...q, LVShare.P], '편집중.json', JSON.stringify(l)); } } }, path);   // 다음 날: 편집 중 표시가 풀림
  g = await scan(); ts = await t.toastsOf();
  ok(g === 0 && String(await B6('#1')) === '0.60' && /4\.4/.test(await res('#1')), '⑨ 다른 PC에서 열어도 옛 파일이 화면에서 고친 값을 되돌리지 않음', { g, b: await B6('#1'), r: await res('#1'), ts });
  await p.waitForTimeout(6000); await t.idle();
  const sv = await p.evaluate(async path => { const m = await LVShare.readJSON(await LVShare.getDir(), [...path, LVShare.P], '측정.json'); return { b: m.entry.wb[H.f(/황화수소/)].vals['계산과정!B6'].v, seen: Object.keys(m.seen || {}).length }; }, path);
  ok(sv.b === '0.60' && sv.seen > 0, '⑨ 공유 폴더의 측정.json 도 고친 값 그대로 · 파일 지문이 같이 저장됨', sv);
  // 그 PC에서 사람이 파일을 고쳐 저장하면 읽음
  await p.evaluate(async () => { const d = [...rdFoldPath('#1'), (await H.ls(rdFoldPath('#1'))).find(x => /황화수소\/$/.test(x)).replace('/', '')]; const b = (await H.edit(await H.get(d, '황화수소 (1).xlsx'), { '계산과정!B6': { v: 0.5 }, '계산과정!B7': { v: 0.5 }, '계산과정!B8': { v: 0.5 } })).bytes; await H.put(d, '황화수소 (1).xlsx', b); });
  g = await scan();
  ok(g === 1 && String(await B6('#1')) === '0.5', '⑨ 그 PC에서 사람이 고쳐 저장한 파일은 읽음', { g, b: await B6('#1') });
  ok(!t.errs.length, '화면 오류 없음', t.errs.slice(0, 3));
  console.log(`폴더 읽기 지킴이: ${pass}/${pass + fail}`); await t.stop(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error('✖ ' + String(e && e.stack || e).slice(0, 1500)); process.exit(1); });
