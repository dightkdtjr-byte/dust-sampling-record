// 허가증 대조에서 제외한 항목이 뒤 단계·성적서에 안 나오는지 (값 넣기 전 제외 / 값 넣은 뒤 제외)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_skip'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { repno: { '#1': 'MAMO-2026-37' } });
  const repOf = async (code) => { const r = await T.rep(p); return r.evaluate((code) => { const k = s => String(s || '').replace(/[#\s]/g, ''); const xs = Object.values(window.__sgsTest.reports()).filter(x => k(x.stackCode) === k(code)); return xs.map(x => ({ no: x.issueNo, lv: x.lvIssue, fo: x.folderNo, items: (x.items || []).map(i => [i.name, String(i.result ?? ''), String(i.limit ?? i.standard ?? '')]), skipped: (x.labSkipped || []).map(i => i.name) })); }, code); };
  const toRep = async (code) => { await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(1500); if (code) { await f.click(`.rp-st [data-rd-use="${code}"]`).catch(() => {}); } for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); const ok = await p.evaluate(() => document.body.classList.contains('rept')); if (ok) break; } await p.waitForTimeout(2500); };
  const rowsIn = async code => f.evaluate(code => [...document.querySelectorAll(`[data-rd-o="${code}"] .rv-r:not(.hd) .rv-c1`)].map(x => x.innerText.trim()), code);
  // 1) 값 넣기 전 제외: #1 암모니아
  await f.click('[data-rd-step="pm"]'); await p.waitForTimeout(500);
  await f.evaluate(() => { const S = pm.permit.stacks.find(s => s.code === '#1'); const k = S.items.findIndex(i => i.name === '암모니아'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(800);
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  let rows = await rowsIn('#1'); R.chk(!rows.some(x => /암모니아/.test(x)) && rows.length === 3, '1. 값 넣기 전 제외한 암모니아: 입력 단계 줄에 없음', rows);
  await T.idle(f); await f.evaluate(() => shAuto(100)); await p.waitForTimeout(1000); await T.idle(f);
  let tr = (await T.tree(p, 3)).filter(x => /37\. .*시험기록부\/./.test(x)); R.chk(!tr.some(x => /암모니아/.test(x)), '1. 서버 시험기록부 폴더에서 암모니아 기록부가 빠짐', tr);
  // 값 넣기
  await T.quick(f, '#1', '황화수소', '1.2'); await T.quick(f, '#1', '염화수소', '0.5'); await T.quick(f, '#1', '먼지', '4.2', 0); await T.quick(f, '#1', '먼지', '11.5', 1);
  await T.quick(f, '#2', '황화수소', '2.5'); await T.quick(f, '#2', '암모니아', '3.1');
  await f.evaluate(() => rdSetStep('ck')); await p.waitForTimeout(600);
  const ck = await f.evaluate(() => [...document.querySelectorAll('.ck-s')].map(x => x.innerText.replace(/\s+/g, ' ')));
  R.chk(!/암모니아/.test(ck[0]) && /암모니아/.test(ck[1]), '1. 검증 단계: #1 에 암모니아 없음 · #2 에는 있음', ck);
  await toRep('#1'); let r1 = await repOf('#1'); console.log('성적서 #1 (처음)', JSON.stringify(r1));
  R.chk(r1.length === 1 && !r1[0].items.some(i => /암모니아/.test(i[0])), '1. 성적서 #1 에 암모니아 없음', r1);
  R.chk(r1.length === 1 && r1[0].no === 'MAMO-2026-37', '성적서 #1 발급번호 = 기본정보 번호', r1.map(x => [x.no, x.lv, x.fo]));
  R.chk(r1[0] && ['먼지', '황화수소', '염화수소'].every(n => (r1[0].items.find(i => i[0].includes(n)) || [0, ''])[1] !== ''), '성적서 #1 세 항목 결과 들어감', r1[0] && r1[0].items);
  await toRep('#2'); let r2 = await repOf('#2'); console.log('성적서 #2', JSON.stringify(r2), await T.dirs(p));
  // 2) 값 넣은 뒤 제외: #1 염화수소
  await f.evaluate(() => rdSetStep('pm')); await p.waitForTimeout(600);
  await f.evaluate(() => { const S = pm.permit.stacks.find(s => s.code === '#1'); const k = S.items.findIndex(i => i.name === '염화수소'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(800);
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  rows = await rowsIn('#1'); R.chk(!rows.some(x => /염화수소/.test(x)), '2. 값 넣은 뒤 제외한 염화수소: 입력 단계 줄에 없음', rows);
  await f.evaluate(() => rdSetStep('ck')); await p.waitForTimeout(600);
  const ck2 = await f.evaluate(() => [...document.querySelectorAll('.ck-s')].map(x => x.innerText.replace(/\s+/g, ' ')));
  R.chk(!/염화수소/.test(ck2[0]), '2. 검증 단계 #1 에 염화수소 없음', ck2[0]);
  const ob = await f.evaluate(() => { const o = JSON.parse(localStorage.getItem('suite-results-v2') || '{}'); return (o.batches || []).filter(b => b.stack === '#1').map(b => ({ items: b.items.map(i => i.item), skips: (b.skips || []).map(s => s.name) })); });
  console.log('보낸 묶음 #1 (제외 직후)', JSON.stringify(ob));
  R.chk(ob.length === 1 && !ob[0].items.some(n => /염화수소/.test(n)) && ob[0].skips.includes('염화수소'), '2. 제외 직후 성적서로 가는 묶음에서 염화수소가 빠짐', ob);
  await toRep('#1'); await p.waitForTimeout(3000); r1 = await repOf('#1'); console.log('성적서 #1 (염화수소 제외 뒤)', JSON.stringify(r1));
  R.chk(r1.length === 1 && !r1[0].items.some(i => /염화수소/.test(i[0])), '2. 값 넣은 뒤 제외한 염화수소가 성적서 #1 에서 빠짐', r1[0] && r1[0].items);
  tr = (await T.tree(p, 3)).filter(x => /37\. .*시험기록부\/./.test(x)); console.log('서버', tr);
  console.log('dialogs', T.dialogs, 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
