// 자동 저장 지킴이 (PC 두 대가 공유 폴더 하나를 같이 씀 · 이름은 모두 지어낸 것)
//   node verify_js/save_guard.cjs work/rounds/final/시험기록부.html <빈 임시 폴더>
//   ① 다른 PC가 같은 측정을 열어 자동 저장이 멈추면 값 넣는 화면·검증·기본정보 단계에서도 보임 (알림 + 「그래도 저장」)
//   ② 낡은 화면에서 값을 고쳐도 다른 PC가 나중에 저장한 값을 되돌리지 않음 → 「저장된 값 불러오기」 로 받아 이어서 함
const { chromium, fs, path, start, pc, saved, idle, typeIn, newRound, J, SITE, RND, DUST, DUSTV } = require('./_pc2.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 500))); };
(async () => {
  const [html, tmp] = process.argv.slice(2); const root = path.join(tmp, 'LABVAULT'); fs.rmSync(root, { recursive: true, force: true }); const S = start(html, root);
  const b = await chromium.launch();
  try {
    const A = await pc(b, S, 'A'); await newRound(A, '오설록'); let t0 = await A.evaluate(() => SHV.at || 0);
    await A.evaluate(() => { window.__toasts = []; const o = window.toast; window.toast = function (m) { window.__toasts.push(String(m)); return o.apply(this, arguments); }; });
    await typeIn(A, DUST, DUSTV); await A.evaluate(() => shAuto(50)); await saved(A, t0);
    const md = path.join(root, '2026', fs.readdirSync(path.join(root, '2026')).find(n => /가람/.test(n)));
    const g = () => { const m = J(md, '시험기록부', '_프로그램용', '측정.json'), v = m.entry.wb[DUST].vals; return { M3: v['계산과정!M3'].v, H3: v['계산과정!H3'].v, who: m.who }; };
    // B 가 같은 측정을 엶 (담당 이름은 측정에 적힌 「오설록」 그대로)
    const B = await pc(b, S, 'B'); await B.evaluate(p => shOpenPath(p), [SITE, RND, '시험기록부', '#1']); await B.waitForFunction(() => window.__labTest.rd() && window.__labTest.rd().cur, null, { timeout: 30000 });
    // ① A 는 값 넣는 화면에 머문 채 값을 고침
    await A.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, DUST); await A.waitForSelector('.entry [data-ec]');
    await A.fill('[data-ec="계산과정!H3"]', '19.9'); await A.press('[data-ec="계산과정!H3"]', 'Tab');
    await A.waitForFunction(() => SHV.msg && SHV.msg.lock && !SHV.busy, null, { timeout: 30000 });
    const see = () => A.evaluate(() => { const el = document.querySelector('#shStop, #shAutoSt:not([hidden])'); return { text: el && !el.hidden ? el.innerText : '', btn: !!document.querySelector('#shForce'), toasts: window.__toasts.slice() }; });
    let s = await see();
    ok(/자동 저장이 멈췄습니다/.test(s.text) && s.btn, '① 값 넣는 화면에 멈춤 글과 「그래도 저장」 이 보임', s);
    ok(s.toasts.some(x => /자동 저장이 멈췄습니다/.test(x)), '① 멈춘 때 알림이 뜸', s.toasts);
    ok(!/오설록님이/.test(s.text + s.toasts.join()) && /다른 PC에서/.test(s.text), '① 내 이름으로 「○○님이 열어」 라고 나오지 않음', s);
    for (const st of ['ck', 'info']) { await A.evaluate(st => { location.hash = ''; rdSetStep(st); }, st); await A.waitForTimeout(600); s = await see(); ok(/자동 저장이 멈췄습니다/.test(s.text) && s.btn, `① ${st === 'ck' ? '검증' : '기본정보'} 단계에도 보임`, s); }
    ok(g().H3 === '18.4', '① 멈춘 동안 공유 폴더 값은 그대로', g());
    // ② B 가 값을 고쳐 저장하고 나감 → 다음 날(편집 중 표시 8시간 지남) A 의 낡은 화면에서 다른 칸을 고침
    await B.evaluate(() => { info.tester = '오미자'; saveInfo(); });
    t0 = await B.evaluate(() => SHV.at || 0); await typeIn(B, DUST, { '계산과정!M3': '7.7' }); await B.evaluate(() => shAuto(50)); await saved(B, t0); await B.context().close();
    ok(g().M3 === '7.7' && g().who === '오미자', '② B 가 저장함', g());
    const lf = path.join(md, '시험기록부', '_프로그램용', '편집중.json'); const L = JSON.parse(fs.readFileSync(lf, 'utf8')); L.at = new Date(Date.now() - 9 * 3600e3).toISOString(); fs.writeFileSync(lf, JSON.stringify(L));
    await A.evaluate(f => { window.__toasts.length = 0; location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, DUST); await A.waitForSelector('.entry [data-ec]');
    await A.fill('[data-ec="계산과정!H3"]', '20.1'); await A.press('[data-ec="계산과정!H3"]', 'Tab');
    await A.waitForFunction(() => SHV.msg && SHV.msg.newer && !SHV.busy, null, { timeout: 30000 });
    s = await A.evaluate(() => { const el = document.querySelector('#shStop'); return { text: el && !el.hidden ? el.innerText : '', toasts: window.__toasts.slice() }; });
    ok(g().M3 === '7.7' && g().who === '오미자', '② 낡은 화면이 B 가 저장한 값을 되돌리지 않음', g());
    ok(/오미자님이 .*저장한 값이 있어 자동 저장이 멈췄습니다/.test(s.text) && /저장된 값 불러오기/.test(s.text) && /내 값으로 저장/.test(s.text), '② 값 넣는 화면에 까닭과 두 단추가 보임', s);
    await A.click('#shPull'); await A.waitForFunction(f => { const w = window.__labTest.entry().wb[f]; return w && w.vals['계산과정!M3'] && w.vals['계산과정!M3'].v === '7.7' && !(SHV.msg && SHV.msg.newer); }, DUST, { timeout: 30000 });
    ok(true, '② 「저장된 값 불러오기」 로 B 값(7.7)을 받음');
    await A.waitForTimeout(800); t0 = await A.evaluate(() => SHV.at || 0); await typeIn(A, DUST, { '계산과정!H3': '19.9' }); await A.evaluate(() => shAuto(50)); await saved(A, t0);
    ok(g().M3 === '7.7' && g().H3 === '19.9', '② 그 뒤 고친 값은 평소대로 저장됨 (B 값도 남음)', g());
    ok(!A.__errs.length, '화면 오류 없음', A.__errs.slice(0, 3));
  } catch (e) { fail++; console.log('✖ 시험 중 예외 ' + String(e && e.stack || e).slice(0, 900)); }
  console.log(`자동 저장 지킴이: ${pass}/${pass + fail}`); await b.close(); S.close(); process.exit(fail ? 1 : 0);
})();
