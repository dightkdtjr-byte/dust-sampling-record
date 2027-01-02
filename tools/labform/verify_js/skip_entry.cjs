// 허가증 대조에서 제외한 항목은 시료채취기록부를 넣어도 되살아나지 않음 · 「프로그램에서 입력」에서 돌아가기 · 최종값 칸으로 되돌리기 · 금속은 물질마다 허가배출기준
//   node verify_js/skip_entry.cjs <LABVAULT.html> [화면 앞글자]
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs'), shot = process.argv[3];
(async () => { const T = await H.start(), R = H.report('skip_entry'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), P = H.PERMIT();
  P.stacks[0].items.push({ name: '구리', unit: 'mg/Sm³', limits: ['4'], masterId: 'cu' }, { name: '아연', unit: 'mg/Sm³', limits: ['8'], masterId: 'zn' });
  await f.evaluate(P => window.__labTest.setPermit(P), P); await p.waitForTimeout(400);
  await f.evaluate(() => { const k = pm.permit.stacks[0].items.findIndex(i => i.name === '암모니아'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(500);
  await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(300); await f.click('#rdStepNext'); await p.waitForTimeout(400); await f.click('#rdInfoSave'); await f.waitForSelector('.rv-spd', { timeout: 60000 }); await T.idle(f);
  const names = () => f.evaluate(() => [...document.querySelectorAll('[data-rd-o="#1"] .rv-r:not(.hd) .rv-c1')].map(x => x.innerText.trim())), day = await f.evaluate(() => isoDate(info.sample)), b64 = SP.make(day)('d.xlsx');
  const n0 = await names(); R.chk(n0.some(x => /황화수소/.test(x)) && !n0.some(x => /암모니아/.test(x)), '① 제외한 암모니아는 처음부터 없음', n0);
  const lim = await f.evaluate(() => [...document.querySelectorAll('.rv-r.multi .rv-q')].map(e => e.innerText.replace(/\s+/g, ' '))); R.chk(lim.some(x => /기준 4 mg/.test(x)) && lim.some(x => /기준 8 mg/.test(x)), '② 금속: 물질마다 허가배출기준과 단위', lim); if (shot) { await f.evaluate(() => document.querySelector('.rv-r.multi').scrollIntoView({ block: 'center' })); await p.waitForTimeout(300); await p.screenshot({ path: shot + 'metal.png' }); }
  await f.evaluate(b => { const dt = new DataTransfer(); dt.items.add(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], 'd.xlsx')); const el = document.querySelector('[data-rd-file="#1"]'); el.files = dt.files; el.dispatchEvent(new Event('change', { bubbles: true })); }, b64);
  await f.waitForSelector('#spApply:not([disabled])', { timeout: 40000 }).catch(() => {}); const pre = await f.evaluate(() => (document.querySelector('#modal') || {}).innerText || ''); if (!(await f.locator('#spApply:not([disabled])').count())) { await p.screenshot({ path: '/tmp/claude-0/s/081608642424/scratchpad/se_pre.png' }); throw new Error('넣기 못 누름: ' + pre.slice(0, 900)); } await f.click('#spApply'); R.chk(/제외한 항목/.test(pre), '③ 넣기 전 확인 창에 「허가증 대조에서 제외한 항목」 표시', pre.slice(0, 400));
  await f.waitForFunction(() => ((entry.job || {}).files || []).length > 0, null, { timeout: 60000 }); await p.waitForTimeout(2500); const n1 = await names();
  R.chk(n1.join() === n0.join() && await f.evaluate(() => !!Object.keys(entry.samp).find(x => /암모니아/.test(x))), '③ 암모니아가 적힌 시료채취기록부를 넣어도 되살아나지 않음 (채취 값은 보관)', [n0, n1]);
  R.chk(!(await f.evaluate(() => sendRows().some(x => /암모니아/.test(x.item || '')))), '③ 성적서로 보내는 값에도 없음');
  await f.click('[data-rd-step="pm"]'); await p.waitForTimeout(400); await f.evaluate(() => { const k = pm.permit.stacks[0].items.findIndex(i => i.name === '암모니아'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(400); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  R.chk((await names()).some(x => /암모니아/.test(x)), '④ 「다시 포함」하면 나옴', await names());
  const row = f.locator('[data-rd-o="#1"] .rv-r').filter({ hasText: '황화수소' }), openIt = async () => { await row.locator('[data-rd-entry]').click(); await f.waitForSelector('[data-ent], .ent-back', { timeout: 20000 }); await p.waitForTimeout(1200); };
  await T.quick(f, '#1', '황화수소', '1.2'); R.chk(!/프로그램에서/.test(await row.innerText()) && await row.locator('button.rv-in svg').isVisible(), '⑤ 연필만 있고 「프로그램에서 입력」 글자는 없음', await row.innerText()); await openIt(); if (shot) await p.screenshot({ path: shot + 'entry.png' });
  await f.evaluate(() => { const n = route(), u = unitsOf(n).find(u => u.fld.g === 'ana'), w = wbOf(n); w.vals[u.c] = '0.5'; w.on = true; saveEntry(); render(); }); await p.waitForTimeout(800);
  await f.click('.ent-back'); await p.waitForTimeout(1000); R.chk(await f.evaluate(() => /시험기록부/.test((document.querySelector('.rv-stp.on') || {}).innerText || '')) && !(await row.locator('input[data-rd-q]').count()), '⑥ 「측정값 화면으로 돌아가기」'); if (shot) await p.screenshot({ path: shot + 'back.png' });
  await row.locator('[data-rd-toq]').click(); await p.waitForTimeout(1200); R.chk(await row.locator('input[data-rd-q]').first().inputValue() === '1.2' && /지우고 최종값만/.test(T.dialogs.at(-1)), '⑦ 「최종값만 입력」: 최종값 칸과 전에 넣은 1.2 가 돌아옴', await row.innerText());
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
