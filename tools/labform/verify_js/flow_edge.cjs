// 경계: 모르는 물질 · 배출구의 물질을 모두 제외 · 성적서 단계에서 손으로 고친 값과 배출구 전환
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_edge'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const P = H.PERMIT(); P.stacks[0].items.push({ name: '특수물질X', unit: 'ppm', limits: ['7'] });
  await T.make(p, f, { P, repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } });
  const rows = async c => f.evaluate(c => [...document.querySelectorAll(`[data-rd-o="${c}"] .rv-r:not(.hd)`)].map(x => x.innerText.replace(/\s+/g, ' ').slice(0, 60)), c);
  console.log('#1 줄', await rows('#1'));
  await T.quick(f, '#1', '황화수소', '1.2'); await T.quick(f, '#2', '황화수소', '2.5'); await T.quick(f, '#2', '암모니아', '3.1');
  const reps = async () => (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => ({ st: x.stackCode, no: x.issueNo, items: (x.items || []).map(i => [i.name, String(i.result ?? '')]), sk: (x.labSkipped || []).map(i => i.name) })));
  const toRep = async code => { await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(1200); if (code) await f.click(`.rp-st [data-rd-use="${code}"]`).catch(() => {}); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } await p.waitForTimeout(6000); };
  await toRep('#1'); let r = await reps(); console.log('성적서', JSON.stringify(r));
  const r1 = r.find(x => /1/.test(x.st)); R.chk(r1 && r1.items.some(i => /특수물질X/.test(i[0])), 'a. 프로그램이 모르는 허가 물질(특수물질X)도 성적서 #1 항목에 있음', r1 && r1.items);
  // c. 성적서 #1 에서 손으로 값 고침 → #2 로 → 다시 #1
  const rf = await T.rep(p);
  const edited = await rf.evaluate(() => { const ins = [...document.querySelectorAll('input, textarea')].filter(e => e.value === '1.2' && e.offsetParent); if (!ins.length) return 'no-input'; const el = ins[0]; el.focus(); el.value = '1.9'; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); el.blur(); return ins.length; });
  await p.waitForTimeout(800); await f.click('.rp-st [data-rd-use="#2"]'); await p.waitForTimeout(6000); const st2 = await rf.evaluate(() => (document.querySelector('#f-stack') || {}).value);
  await f.click('.rp-st [data-rd-use="#1"]'); await p.waitForTimeout(7000); r = await reps(); const v1 = (r.find(x => /1/.test(x.st)).items.find(i => /황화수소/.test(i[0])) || [])[1];
  console.log('손으로 고침', edited, '#2 화면', st2, '돌아온 뒤 #1 황화수소', v1);
  R.chk(edited !== 'no-input' && /2/.test(st2) && v1 === '1.9', 'c. 성적서에서 손으로 고친 값(1.9)이 배출구를 바꿨다 와도 남음', { edited, st2, v1 });
  // 그 뒤 시험기록부에서 같은 항목 값을 1.3 으로 고치면? (손으로 고친 칸은 그대로 · 확인 필요로 알림)
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(900); await T.quick(f, '#1', '황화수소', '1.3'); await toRep('#1'); r = await reps();
  const v2 = (r.find(x => /1/.test(x.st)).items.find(i => /황화수소/.test(i[0])) || [])[1]; const msg = await rf.evaluate(() => (window.__inboxAuto || []).map(x => x.msg).slice(-2)); const ban = await rf.evaluate(() => { const e = [...document.querySelectorAll('*')].filter(e => e.children.length < 6 && /확인 필요/.test(e.innerText || '') && e.offsetParent).map(e => e.innerText.replace(/\s+/g, ' ').slice(0, 120)); return e.slice(0, 2); });
  console.log('시험기록부 1.3 뒤 성적서 값', v2, msg, ban);
  R.chk(v2 === '1.9' && (/확인 필요/.test(JSON.stringify(msg)) || ban.length > 0), 'c2. 손으로 고친 칸은 덮어쓰지 않고 「확인 필요」로 알림', { v2, msg, ban });
  // b. #2 물질을 모두 제외
  await f.evaluate(() => rdSetStep('pm')); await p.waitForTimeout(600);
  await f.evaluate(() => { const S = pm.permit.stacks.find(s => s.code === '#2'); S.items.forEach((it, k) => { if (!it.skip) document.querySelector(`[data-rd-skip="#2|${k}"]`).click(); }); }); await p.waitForTimeout(1200);
  const n2 = await f.evaluate(() => pm.permit.stacks.find(s => s.code === '#2').items.filter(i => !i.skip).length);
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(900); console.log('#2 모두 제외 뒤 남은 물질', n2, '줄', await rows('#2'));
  await f.evaluate(() => rdSetStep('ck')); await p.waitForTimeout(700); const ck = await f.evaluate(() => [...document.querySelectorAll('.ck-s')].map(x => x.innerText.replace(/\s+/g, ' ').slice(0, 160))); console.log('검증', ck);
  R.chk(ck.some(x => /^#1/.test(x) && /특수물질X: 시험기록부 없음/.test(x)), 'd. 검증 단계가 시험기록부 없는 허가 물질(특수물질X)을 짚음', ck);
  await toRep('#2'); r = await reps(); const sh = await p.evaluate(() => ({ rept: document.body.classList.contains('rept'), toast: (document.querySelector('.toast') || {}).innerText || '' })); console.log('모두 제외 뒤 성적서 #2', JSON.stringify(r.find(x => /2/.test(x.st))), JSON.stringify(sh));
  const r2 = r.find(x => /2/.test(x.st)); R.chk(r2 && r2.items.length === 0, 'b. #2 물질을 모두 제외하면 성적서 #2 항목도 비움(값 넣은 것 포함)', r2 && r2.items);
  console.log('dialogs', T.dialogs.map(x => x.slice(0, 80)), 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
