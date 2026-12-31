// 진행 창이 허가증 읽기 · 전체 받기 · 인쇄 준비 · 측정 열기에도 뜨는가: 제목·글이 맞고, 끝나면 닫히고, 묻는 창(읽을 쪽·확인)은 가리지 않는가
//   node verify_js/busy_more.cjs <LABVAULT.html>      (사업장·값 모두 지어낸 것)
const H = require('./_flow.cjs');
const page = (t, rows) => `<h3>${t}</h3><table><tr><th>배출구</th><th>오염물질</th><th>허가배출기준</th><th>단위</th></tr>${rows.map((r, i) => `<tr>${i ? '' : `<td rowspan="${rows.length}">#1</td>`}${r.map(x => `<td>${x}</td>`).join('')}</tr>`).join('')}</table>`;
const html = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%}th,td{border:1px solid #000;padding:5px}div{page-break-after:always}</style><div><h2>배출시설등 설치·운영 허가 검토 결과서</h2>사업장명 가람산업(주)</div><div>' + page('3. 허가배출기준', [['먼지', '10(12)', 'mg/Sm³'], ['황화수소', '1.0', 'ppm']]) + '</div><p>끝</p>';
(async () => { const T = await H.start(), R = H.report('busy_more'); try { const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), w = ms => p.waitForTimeout(ms);
  const till = async (g, n = 80) => { for (let i = 0; i < n; i++) { if (await g().catch(() => false)) return true; await w(250); } return false; };
  // 뜬 진행 창을 모두 적음 (제목 · 보인 글 · 닫힘)
  await p.evaluate(() => { window.__B = []; let c = null; const see = () => { const d = document.querySelector('#lvBusy'); if (!d) { if (c) { c.end = true; c = null; } return; } const t = d.querySelector('.bh b').textContent; if (!c || c.t !== t) { if (c) c.end = true; c = { t, tx: [], end: false }; window.__B.push(c); } const x = d.querySelector('p').textContent; if (x && !c.tx.includes(x)) c.tx.push(x); }; new MutationObserver(see).observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true }); });
  const took = () => p.evaluate(() => window.__B.splice(0)), off = () => till(() => p.evaluate(() => !LVShare.busyOn() && !document.querySelector('#lvBusy')));
  // ① 허가증
  const q = await T.ctx.newPage(); await q.setContent(html); const pdf = { name: '허가증.pdf', mimeType: 'application/pdf', buffer: await q.pdf({ format: 'A4' }) }; await q.close();
  await f.locator('#rdPermitFile').first().setInputFiles(pdf); const ask = await till(() => f.evaluate(() => !!document.querySelector('#modal.open #pmAskAll'))), mid = await p.evaluate(() => LVShare.busyOn());
  R.chk(ask && !mid, '읽을 쪽을 묻는 동안에는 진행 창이 없음', [ask, mid]); await f.click('#pmAskAll'); const rd = await till(() => f.evaluate(() => pm.state === 'ready')); await off(); const b1 = await took();
  R.chk(rd && b1.some(b => b.t === '허가증 읽는 중' && b.tx.some(x => /^\d+쪽/.test(x))) && b1.every(b => b.end), '허가증을 읽는 동안 진행 창 (몇 쪽인지), 끝나면 닫힘', b1);
} catch (e) { R.chk(false, 'ERR 멈춤 (허가증)', String(e.stack || e).slice(0, 700)); }
await T.close(); const T2 = await H.start(); try { const p = await T2.newPage(true); await T2.go(p, '#work'); const f = await T2.lf(p), w = ms => p.waitForTimeout(ms);
  const till = async (g, n = 160) => { for (let i = 0; i < n; i++) { if (await g().catch(() => false)) return true; await w(250); } return false; };
  await p.evaluate(() => { window.__B = []; let c = null; const see = () => { const d = document.querySelector('#lvBusy'); if (!d) { if (c) { c.end = true; c = null; } return; } const t = d.querySelector('.bh b').textContent; if (!c || c.t !== t) { if (c) c.end = true; c = { t, tx: [], end: false }; window.__B.push(c); } const x = d.querySelector('p').textContent; if (x && !c.tx.includes(x)) c.tx.push(x); }; new MutationObserver(see).observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true }); });
  const took = () => p.evaluate(() => window.__B.splice(0)), off = () => till(() => p.evaluate(() => !LVShare.busyOn() && !document.querySelector('#lvBusy')));
  await T2.make(p, f, { stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); await T2.quick(f, '#1', '황화수소', '1.2'); await w(3000); await T2.idle(f); await off(); await took();
  // ② 전체 받기
  await f.evaluate(() => { window.confirm = () => true; window.__dl = []; window.download = n => window.__dl.push(n); }); const list = await f.evaluate(() => quickFiles().concat(permitFiles()).filter((x, i, a) => a.indexOf(x) === i).slice(0, 2));
  await f.evaluate(async l => { const b = document.createElement('button'); document.body.appendChild(b); await downloadAll(b, l); b.remove(); }, list); await off(); const b2 = await took(), dl = await f.evaluate(() => window.__dl);
  R.chk(dl.length === 1 && b2.length === 1 && b2[0].t === '시험기록부 받는 중' && b2[0].tx.length >= 2 && b2[0].end, '전체 받기: 진행 창에 기록부 이름, 끝나면 닫힘', [b2, dl.length]);
  // ③ 인쇄 준비: 인쇄 창이 뜰 때는 진행 창이 이미 닫혀 있음
  await f.evaluate(() => { window.__pr = null; window.__printHold = () => { window.__pr = [parent.LVShare.busyOn(), document.documentElement.inert]; }; printStacks(['#1'], null); }); const pr = await till(() => f.evaluate(() => !!window.__pr && !printing)); await off(); const b3 = await took(), at = await f.evaluate(() => window.__pr);
  R.chk(pr && at && at[0] === false && b3.some(b => b.t === '인쇄할 시험기록부 만드는 중' && b.tx.some(x => /황화수소/.test(x))) && b3.every(b => b.end), '인쇄 준비: 진행 창에 기록부 이름, 인쇄 창이 뜨기 전에 닫힘', [b3, at]);
  const c0 = await f.evaluate(async () => { window.__pr = null; window.confirm = () => false; dlWarn = () => '시험'; await printRecs([{ code: '#1', fs: quickFiles().slice(0, 1), left: [] }], null); const r = [window.__pr, printing, parent.LVShare.busyOn(), document.documentElement.inert]; return r; });
  R.chk(JSON.stringify(c0) === '[null,false,false,false]', '「인쇄할까요」에 아니오: 인쇄하지 않고 진행 창과 잠금이 풀림', c0); await took();
  // ④ 측정 열기 (다른 배출구의 측정을 지금 것 없이 엶)
  const path = await f.evaluate(() => { rdStash(); return RD.jobs['#1'].sh.path; }); await f.evaluate(() => { window.confirm = () => true; RD = null; SHV.path = null; SHV.seen = null; });
  await f.evaluate(x => shOpenPath(x), path); await off(); const b4 = await took(), r4 = await f.evaluate(() => RD && [RD.cur, RD.stacks.length]);
  R.chk(r4 && r4[0] === '#1' && r4[1] === 2 && b4.length === 1 && b4[0].t === '측정 여는 중' && b4[0].end, '측정 열기: 진행 창이 뜨고 열린 뒤 닫힘', [b4, r4]);
  const e4 = await f.evaluate(async () => { const o = LVShare.readJSON; LVShare.readJSON = async () => { throw new Error('끊김'); }; let r = ''; try { await shOpenPath(['가람산업(주)', '없음', '시험기록부', '#9']); } catch (e) { r = e.message; } LVShare.readJSON = o; return [r, parent.LVShare.busyOn()]; });
  R.chk(e4[1] === false, '여는 중에 폴더가 끊겨도 진행 창이 닫힘', e4);
  R.chk(!T2.errs.length, '화면 오류 없음', T2.errs.slice(0, 3));
} catch (e) { R.chk(false, 'ERR 멈춤', String(e.stack || e).slice(0, 700)); } R.done(); await T2.close(); process.exit(0); })();
