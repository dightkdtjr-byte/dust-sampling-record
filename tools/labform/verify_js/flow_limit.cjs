// 값 넣은 뒤 허가증 대조에서 허가배출기준을 고치면 성적서까지 가는가
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_limit'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1'], repno: { '#1': 'MAMO-2026-37' } });
  await T.quick(f, '#1', '황화수소', '1.2');
  const lim = async v => { await f.evaluate(() => rdSetStep('pm')); await p.waitForTimeout(600); const sel = await f.evaluate(() => { const S = pm.permit.stacks.find(s => s.code === '#1'); const k = S.items.findIndex(i => i.name === '황화수소'); return `[data-pm-lim^="#1|${k}|"]`; }); await f.fill(sel, v); await f.dispatchEvent(sel, 'change'); await p.waitForTimeout(600); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(900); };
  const batch = () => f.evaluate(() => { const o = JSON.parse(localStorage.getItem('suite-results-v2') || '{}'); return (o.batches || []).filter(b => b.stack === '#1').map(b => ({ h2s: b.items.filter(i => /황화수소/.test(i.item)).map(i => [i.text, i.limit, i.over])[0], plim: ((b.permit.stacks[0] || {}).items.find(i => i.name === '황화수소') || {}).limits })); });
  const rep = async () => { await f.evaluate(() => rdSetStep('rep')); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } await p.waitForTimeout(7000); const rf = await T.rep(p);
    return rf.evaluate(() => { const x = Object.values(window.__sgsTest.reports())[0]; const it = (x.items || []).find(i => /황화수소/.test(i.name)) || {}; const rowTxt = [...document.querySelectorAll('tr, .item-row, .it-row')].map(e => e.innerText.replace(/\s+/g, ' ')).filter(t => /황화수소/.test(t)).slice(0, 2); const pv = [...document.querySelectorAll('.previewcol *')].filter(e => e.children.length === 0 && /초과/.test(e.textContent)).length; return { result: it.result, keys: Object.keys(it).filter(k => /lim|std|stand|exceed|over/i.test(k)).map(k => [k, JSON.stringify(it[k])]), rowTxt, pvOver: pv }; }); };
  // (가) 성적서를 열기 전에 기준을 5 → 1
  await lim('1'); const row = (await f.locator('[data-rd-o="#1"] .rv-r', { hasText: '황화수소' }).innerText()).replace(/\s+/g, ' ');
  const b1 = await batch(); console.log('(가) 입력 단계 줄:', row, '| 묶음', JSON.stringify(b1));
  R.chk(/초과/.test(row), '가. 입력 단계는 1.2 를 기준 1 초과로 봄', row);
  R.chk(b1[0] && b1[0].h2s[1] === '1' && b1[0].h2s[2] === true, '가. 기준을 고친 직후 성적서로 가는 묶음도 기준 1 · 초과', b1);
  const r1 = await rep(); console.log('(가) 성적서', JSON.stringify(r1));
  R.chk(JSON.stringify(r1.keys).includes('\\"1\\"') && !JSON.stringify(r1.keys).includes('\\"5\\"'), '가. 성적서 황화수소 허가배출기준 = 1', r1);
  // (나) 성적서가 생긴 뒤 기준을 1 → 0.5 로 고치고 값도 1.3 으로 고침
  await lim('0.5'); await T.quick(f, '#1', '황화수소', '1.3'); const b2 = await batch(); console.log('(나) 묶음', JSON.stringify(b2));
  R.chk(b2[0] && b2[0].h2s[1] === '0.5' && b2[0].h2s[2] === true, '나. 값을 다시 넣으면 묶음 기준 0.5 · 초과', b2);
  const r2 = await rep(); console.log('(나) 성적서', JSON.stringify(r2));
  R.chk(String(r2.result).startsWith('1.3') && JSON.stringify(r2.keys).includes('0.5'), '나. 성적서 값 1.3 · 기준 0.5', r2);
  console.log('dialogs', T.dialogs.map(x => x.slice(0, 80)), 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
