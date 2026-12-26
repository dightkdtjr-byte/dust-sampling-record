// 자동 저장 다시 하기 (공유 폴더 = 실제 임시 폴더 · 이름은 모두 지어낸 것)
//   node verify_js/save_retry.cjs work/rounds/final/시험기록부.html <빈 임시 폴더>
//   ① 기록부 엑셀 하나가 엑셀로 열려 있어(쓰기 막힘) 못 써도 나머지 기록부와 측정.json 은 저장됨 → 닫으면 저절로 다시 저장
//   ② 측정 폴더가 공유 폴더에서 지워지면 값을 고치지 않아도 기록부와 측정.json 을 다시 올림
const { chromium, fs, path, start, tree, pc, saved, idle, typeIn, newRound, J, DUST, SOX, DUSTV, PERMIT } = require('./_pc2.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 500))); };
(async () => {
  const [html, tmp] = process.argv.slice(2); const root = path.join(tmp, 'LABVAULT'); fs.rmSync(root, { recursive: true, force: true }); let lock = false; const S = start(html, root, { locked: p => lock && /먼지.*\.xlsx$/.test(p) });
  const b = await chromium.launch();
  try {
    const P = JSON.parse(JSON.stringify(PERMIT)); P.stacks = [{ code: '#1', items: [...PERMIT.stacks[0].items, ...PERMIT.stacks[1].items] }];
    const A = await pc(b, S, 'A'); await newRound(A, '오설록', [], P); await A.waitForTimeout(1500); let t0 = await A.evaluate(() => SHV.at || 0);
    await typeIn(A, DUST, DUSTV); await typeIn(A, SOX, { '계산과정!D5': '42.1', '계산과정!D6': '43.0', '계산과정!D7': '41.6', '계산과정!G5': '10.2' }); await A.evaluate(() => shAuto(50)); await saved(A, t0); await A.evaluate(() => rdSetStep('in'));
    const md = () => path.join(root, '2026', fs.readdirSync(path.join(root, '2026')).find(n => /가람/.test(n)));
    const g = () => { const m = J(md(), '시험기록부', '_프로그램용', '측정.json'); return m ? { M3: m.entry.wb[DUST].vals['계산과정!M3'].v, D5: m.entry.wb[SOX].vals['계산과정!D5'].v } : null; };
    const xl = re => { const d = path.join(md(), '시험기록부'); for (const n of fs.existsSync(d) ? fs.readdirSync(d) : []) if (/^\d\d\./.test(n)) for (const f of fs.readdirSync(path.join(d, n))) if (re.test(f)) return fs.statSync(path.join(d, n, f)).mtimeMs; return 0; };
    const st = () => A.evaluate(() => (document.querySelector('#shAutoSt') || {}).innerText || '');
    ok(g() && g().M3 === '9.8' && g().D5 === '42.1', '처음 저장', g());
    // ① 먼지 기록부를 엑셀로 열어 둠
    const d0 = xl(/먼지/), s0 = xl(/황산화물/); lock = true;
    await typeIn(A, DUST, { '계산과정!M3': '5.5' }); await typeIn(A, SOX, { '계산과정!D5': '55.5' }); await A.evaluate(() => shAuto(50));
    await A.waitForFunction(() => !SHV.busy && !SHV.pending && SHV.held, null, { timeout: 60000 }); await A.evaluate(() => rdSetStep('in')); await A.waitForTimeout(400);
    ok(g().M3 === '5.5' && g().D5 === '55.5', '① 막힌 기록부가 있어도 측정.json 에는 고친 값이 모두 올라감', g());
    ok(xl(/황산화물/) > s0 && xl(/먼지/) === d0, '① 막히지 않은 기록부 엑셀은 다시 저장됨', [xl(/황산화물/) > s0, xl(/먼지/) === d0]);
    const t1 = await st(); ok(/저장하지 못한 기록부: 먼지/.test(t1) && /닫으면 다시 저장합니다/.test(t1), '① 어느 기록부를 못 썼는지 보임', t1);
    await A.waitForTimeout(6000); await A.waitForFunction(() => !SHV.busy && !SHV.pending && SHV.held, null, { timeout: 60000 });   // 다른 일로 생기는 저장이 가라앉은 뒤에
    await A.evaluate(() => { window.__n = 0; const o = shAuto; shAuto = function () { window.__n++; return o.apply(this, arguments); }; });
    lock = false;   // 엑셀을 닫음 (아무것도 누르지 않음)
    await A.waitForFunction(() => !SHV.busy && !SHV.pending && !SHV.held && !SHV.err, null, { timeout: 60000 }); await A.waitForTimeout(400);
    ok(xl(/먼지/) > d0 && /자동 저장됨/.test(await st()), `① 닫으면 저절로 다시 저장됨 (그 사이 값이 바뀌어 생긴 저장 ${await A.evaluate(() => window.__n)}번)`, [xl(/먼지/) > d0, await st()]);
    // ② 측정 폴더를 지움 (값은 고치지 않음)
    await idle(A); fs.rmSync(md(), { recursive: true });
    await A.evaluate(() => { document.activeElement && document.activeElement.blur(); return window.__labTest.folderScan(); });
    let back = false; for (let i = 0; i < 80 && !back; i++) { await A.waitForTimeout(500); try { back = !!g() && xl(/먼지/) > 0 && xl(/황산화물/) > 0; } catch (e) {} }
    ok(back, '② 지워진 측정 폴더에 기록부와 측정.json 을 다시 올림', (() => { try { return tree(md()); } catch (e) { return String(e); } })());
    ok(!A.__errs.length, '화면 오류 없음', A.__errs.slice(0, 3));
  } catch (e) { fail++; console.log('✖ 시험 중 예외 ' + String(e && e.stack || e).slice(0, 900)); }
  console.log(`자동 저장 다시 하기: ${pass}/${pass + fail}`); await b.close(); S.close(); process.exit(fail ? 1 : 0);
})();
