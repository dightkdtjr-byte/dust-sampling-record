// 측정 회차 → 성적서 자동 완성 시험 (v2.7)
//   node verify_js/round_report.cjs <시험기록부.html> <성적서발급시스템.html> [그림 폴더]
// 한 브라우저(같은 저장소)에 시험기록부·성적서 두 창
//   허가증(합성, 견본산업(주) #1·#2) → 배출구 #1·#2 → #1 먼지 값 넣기 → 결과가 나오면 자동으로 suite-results-v2 에 둠
//   → 성적서 창이 스스로: 검토 결과서·#1 성적서를 만들고 먼지 결과·채취일·실측산소를 넣고 저장 → 시험기록부 판 「성적서에 들어감」
//   → #2 SOx 값 넣기 → 같은 검토 결과서로 #2 성적서 (검토 결과서는 하나)
//   → #1 값을 바꾸면 같은 #1 성적서를 고침 (새로 만들지 않음) · 성적서에서 손으로 고친 칸은 그대로 두고 위 알림으로 (확인 필요)
// 값은 모두 합성 값 (견본산업(주)).
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
const [html, recv, shots] = process.argv.slice(2);
if (!html || !recv) { console.error('쓰는 법: node verify_js/round_report.cjs <시험기록부.html> <성적서발급시스템.html> [그림 폴더]'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 500) : ''); } };
const LURL = pathToFileURL(path.resolve(html)).href, RURL = pathToFileURL(path.resolve(recv)).href;
const DUST = '시험기록부_먼지.xlsx', SOX = '시험기록부_SOx, CO, NOx.xlsx';
const P = { site: '견본산업(주)', permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [
  { code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }] },
  { code: '#2', items: [{ name: '황산화물', unit: 'ppm', masterId: 'so2', limits: ['100'] }, { name: '질소산화물', unit: 'ppm', masterId: 'nox', limits: ['200'] }, { name: '일산화탄소', unit: 'ppm', masterId: 'co', limits: ['300'] }] }] };
const DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8',
  '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500',
  '계산과정!A12': '0.4620', '계산과정!B12': '0.4735', '계산과정!D12': '0.4577', '계산과정!E12': '0.4578',
  '계산과정!A13': '0.4553', '계산과정!B13': '0.4671', '계산과정!D13': '0.4530', '계산과정!E13': '0.4532' };
const SOXV = { '계산과정!D5': '42.1', '계산과정!D6': '43.0', '계산과정!D7': '41.6', '계산과정!D8': '61.2', '계산과정!D9': '60.4', '계산과정!D10': '62.0',
  '계산과정!D11': '12.5', '계산과정!D12': '13.1', '계산과정!D13': '12.8', '계산과정!G5': '10.2', '계산과정!G6': '10.2', '계산과정!G7': '10.2' };
async function typeEntry(q, f, vals) {
  await q.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, f);
  await q.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const cells = Object.keys(vals); for (const c of cells) await q.fill(`[data-ec="${c}"]`, vals[c]);
  await q.press(`[data-ec="${cells[cells.length - 1]}"]`, 'Tab');
  await q.waitForFunction(f => window.__labTest.calcOf(f) && !document.querySelector('#entRes .rcol-h .hint'), f, { timeout: 60000 });
  return q.evaluate(f => window.__labTest.calcOf(f).rows, f);
}
const reports = B => B.evaluate(() => window.__inboxState().reports);   // 성적서 저장소 (IndexedDB) 를 성적서 화면이 읽은 그대로
const permits = B => B.evaluate(() => window.__inboxState().permits);
(async () => {
  const br = await chromium.launch(); const ctx = await br.newContext({ viewport: { width: 1280, height: 900 }, deviceScaleFactor: shots ? 2 : 1 });
  const errs = []; ctx.on('page', p => { p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); }); p.on('dialog', d => d.accept()); });
  const A = await ctx.newPage(); await A.goto(LURL + '#test'); await A.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 });
  const B = await ctx.newPage(); await B.goto(RURL + '#reports'); await B.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent); }, null, { timeout: 60000 });
  await B.waitForTimeout(500);
  ok(Object.keys(await reports(B)).length === 0, '처음: 성적서 없음');
  // ① 허가증 → ② 배출구 #1·#2
  await A.bringToFront(); await A.evaluate(P => { location.hash = ''; window.__labTest.setPermit(P); }, P); await A.waitForTimeout(500);
  await A.click('[data-rd-stack="#1"]'); await A.waitForTimeout(800); await A.click('[data-rd-stack="#2"]'); await A.waitForTimeout(800);
  await A.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' })));
  // 스택파일럿 기록지에서 읽은 건조 배출가스 유량 (v2.9.0): 성적서 유량 칸으로 감
  await A.evaluate(() => { ensureJob(); entry.job.files.push({ name: 'dust.xlsm', fmt: 'tpl-report', kind: 'dust', hash: 'abc123', at: '', flow: 24796.78, o2: 9.9, o2s: [9.9, 10, 10.1], day: '2026-11-20' }); entry.job.files.push({ name: 'dust2.xlsm', fmt: 'tpl-report', kind: 'dust', hash: 'abc124', at: '', o2s: [10.2, 10.3, 10.4], day: '2026-11-21' }); saveEntry(); });
  // ④ #1 먼지
  const r1 = await typeEntry(A, DUST, DUSTV); ok(r1.length === 1 && ['ok', 'over'].includes(r1[0].st), '#1 먼지 결과', r1);
  await A.waitForFunction(() => { const o = window.__labTest.outbox2(); return o.batches.some(b => b.stack === '#1'); }, null, { timeout: 15000 }).catch(() => {});
  let ob = await A.evaluate(() => window.__labTest.outbox2());
  const b1 = ob.batches.find(b => b.stack === '#1');
  ok(b1 && b1.v === 1 && b1.from === 'labform' && b1.round && b1.items.length === 1 && b1.items[0].item === '먼지' && /^\d/.test(b1.items[0].value) && b1.permit && b1.permit.stacks.length === 1 && b1.permit.stacks[0].code === '#1', '결과가 나오면 #1 묶음을 자동으로 둠 (허가증 배출구 포함)', b1 && Object.assign({}, b1, { permit: b1.permit && b1.permit.stacks.map(s => s.code) }));
  ok(ob.batches.length === 1, '#2는 결과 전이라 묶음 없음', ob.batches.map(b => b.stack));
  // ⑤ 성적서 창이 스스로 넣음
  await B.bringToFront(); await B.evaluate(() => window.dispatchEvent(new Event('focus')));
  await B.waitForFunction(() => (window.__inboxAuto || []).length >= 1, null, { timeout: 20000 }).catch(() => {});
  let R = await reports(B), PM = await permits(B); let rs = Object.values(R);
  const rep1 = rs.find(r => r.stackCode === '#1');
  ok(rs.length === 1 && rep1 && rep1.labRound === b1.round, '#1 성적서 새로 만듦 (회차 표시)', rs.map(r => [r.stackCode, r.labRound]));
  const it1 = rep1 && rep1.items.find(i => i.masterId === 'dust');
  ok(it1 && it1.result === b1.items[0].value, '먼지 결과 = 시험기록부 값', [it1 && it1.result, b1.items[0].value]);
  ok(rep1 && rep1.pages[0].sampleDate === '2026-11-20', '채취일 넣음', rep1 && rep1.pages[0].sampleDate);
  ok(b1 && b1.flows && b1.flows.length === 1 && b1.flows[0].kind === '먼지' && b1.flows[0].hr === 24796.78, '묶음에 배출가스 유량 (Sm³/hr)', b1 && b1.flows);
  { const fl = rep1 && rep1.pages[0].flow; ok(fl && fl.before === '413.3' && fl.after !== '' && Number(fl.after) > 0 && fl.days[0].runs[0].kind === '먼지', '성적서: 배출가스 유량 산소보정 전·후가 나옴', fl && { b: fl.before, a: fl.after, o2: fl.o2, std: fl.stdO2, runs: fl.days[0].runs.slice(0, 2), o2s: fl.days[0].o2s }); }
  ok(rep1 && it1 && /30\s*\(12\)/.test(it1.limit), '허가배출기준 30(12)', it1 && it1.limit);
  const o2s = rep1 && rep1.pages[0].flow && rep1.pages[0].flow.days && rep1.pages[0].flow.days[0].o2s;
  ok(o2s && String(o2s[0]) === '9.9', '실측산소 넣음 (가스분석기 값이 먼저)', [o2s, b1.items[0].o2]);
  ok(b1 && b1.o2days && b1.o2days.length === 2 && b1.o2days[1].date === '2026-11-21' && b1.o2days[1].o2s.length === 3, '묶음에 가스분석기 실측산소: 날짜마다 3회 (이틀 = 두 묶음)', b1 && b1.o2days);
  { const ds = rep1 && rep1.pages[0].flow && rep1.pages[0].flow.days; ok(ds && ds.length === 2 && ds[0].o2s.map(String).join() === '9.9,10,10.1' && ds[1].o2s.map(String).join() === '10.2,10.3,10.4' && ds[1].date === '2026-11-21', '성적서: 실측산소 1·2·3회가 날짜마다 들어감', ds && ds.map(d => [d.date, d.o2s])); }
  ok(Object.values(PM).length === 1 && Object.values(PM)[0].site === '견본산업(주)' && Object.values(PM)[0].fromLab, '검토 결과서 하나 (시험기록부 허가증으로)', Object.values(PM).map(p => [p.site, (p.stacks || []).map(s => s.code)]));
  const done = await B.evaluate(() => JSON.parse(localStorage.getItem('report-inbox-done-v1') || '[]'));
  ok(done.includes(b1.id), '넣은 것으로 표시');
  ok(await B.evaluate(() => { const t = document.querySelector('.toast'); return !!t && !t.hidden && /자동 반영/.test(t.textContent) && /#1/.test(t.textContent); }), '성적서 알림: 자동 반영 #1');
  ok(await B.evaluate(() => document.querySelector('#inboxBar').hidden), '손으로 넣을 막대 없음');
  if (shots) await B.screenshot({ path: path.join(shots, 'auto-1-report.png') });
  // 시험기록부 판: 성적서에 들어감
  await A.bringToFront(); await A.evaluate(() => { location.hash = ''; }); await A.waitForTimeout(800);
  await A.evaluate(() => { window.__labTest.step('in'); window.__labTest.render(); }); await A.waitForTimeout(300);
  ok(/준비 완료|입력 후 발급 가능/.test(await A.$eval('#round [data-rd-o="#1"] .rv-stg:last-child', e => e.innerText)), '측정 화면: #1 성적서 단계에 반영됨');
  // #2 SOx
  await A.evaluate(() => window.__labTest.rdUse('#2')); await A.waitForTimeout(800);
  const r2 = await typeEntry(A, SOX, SOXV); ok(r2.length === 3 && r2.every(r => ['ok', 'over', 'nd'].includes(r.st)), '#2 SOx 결과 3', r2.map(r => r.st));
  await A.waitForFunction(() => window.__labTest.outbox2().batches.some(b => b.stack === '#2'), null, { timeout: 15000 }).catch(() => {});
  await B.bringToFront(); await B.evaluate(() => window.dispatchEvent(new Event('focus')));
  await B.waitForFunction(() => (window.__inboxAuto || []).length >= 2, null, { timeout: 20000 }).catch(() => {});
  R = await reports(B); PM = await permits(B); rs = Object.values(R);
  const rep2 = rs.find(r => r.stackCode === '#2');
  ok(rs.length === 2 && rep2 && rep2.permitId === rep1.permitId, '#2 성적서 · 같은 검토 결과서', rs.map(r => [r.stackCode, r.permitId]));
  ok(rep2 && ['so2', 'nox', 'co'].every(m => { const i = rep2.items.find(x => x.masterId === m); return i && /^\d/.test(String(i.result)); }), '#2 SOx·NOx·CO 결과 넣음', rep2 && rep2.items.map(i => [i.masterId, i.result]));
  ok(Object.values(PM).length === 1, '검토 결과서는 하나', Object.values(PM).length);
  // #1 값 바꿈 → 같은 성적서 고침 · 손으로 고친 칸은 그대로
  // 성적서에서 #2 일산화탄소를 손으로 고침 (화면에서 쳐 넣고 저장)
  const coId = rep2.items.find(i => i.masterId === 'co').id;
  await B.evaluate(() => { location.hash = '#reports'; }); await B.waitForSelector(`#reportTable tbody tr[data-id="${rep2.id}"]`, { timeout: 20000 });
  await B.click(`#reportTable tbody tr[data-id="${rep2.id}"]`); await B.waitForSelector(`#itemTable tbody tr[data-iid="${coId}"] input.result`, { timeout: 20000 });
  await B.fill(`#itemTable tbody tr[data-iid="${coId}"] input.result`, '7.7'); await B.press(`#itemTable tbody tr[data-iid="${coId}"] input.result`, 'Tab');
  await B.click('#btnSave'); await B.waitForTimeout(800);
  ok((await reports(B))[rep2.id].items.find(i => i.id === coId).result === '7.7', '성적서: #2 CO 손으로 7.7');
  await B.evaluate(() => { location.hash = '#reports'; }); await B.waitForTimeout(500);
  await A.bringToFront();
  const old1 = it1.result;
  await A.evaluate(() => window.__labTest.rdUse('#1')); await A.waitForTimeout(800);
  const r1b = await typeEntry(A, DUST, { '계산과정!D3': '0.7012' }); ok(r1b[0].st === 'ok' || r1b[0].st === 'over', '#1 먼지 다시 계산');
  await A.waitForFunction(id => window.__labTest.outbox2().batches.some(b => b.stack === '#1' && b.id !== id), b1.id, { timeout: 15000 }).catch(() => {});
  await A.evaluate(() => window.__labTest.rdUse('#2')); await A.waitForTimeout(500);
  const b2id = (await A.evaluate(() => window.__labTest.outbox2())).batches.find(b => b.stack === '#2').id;
  const r2b = await typeEntry(A, SOX, { '계산과정!D11': '20.5' }); ok(r2b.length === 3, '#2 CO 다시 계산');
  await A.waitForFunction(id => window.__labTest.outbox2().batches.some(b => b.stack === '#2' && b.id !== id), b2id, { timeout: 20000 }).catch(() => {});
  ob = await A.evaluate(() => window.__labTest.outbox2());
  ok(ob.batches.length === 2 && ob.batches.filter(b => b.stack === '#1').length === 1, '같은 회차·배출구는 한 묶음 (바꿔 둠)', ob.batches.map(b => b.stack));
  await B.bringToFront(); await B.evaluate(() => window.dispatchEvent(new Event('focus')));
  await B.waitForFunction(() => (window.__inboxAuto || []).length >= 2, null, { timeout: 25000 }).catch(() => {});
  await B.waitForTimeout(500);
  R = await reports(B); rs = Object.values(R);
  const rep1b = rs.find(r => r.stackCode === '#1'), rep2b = rs.find(r => r.stackCode === '#2');
  const b1b = ob.batches.find(b => b.stack === '#1');
  ok(rs.length === 2 && rep1b.id === rep1.id, '#1 같은 성적서를 고침 (새로 안 만듦)', rs.map(r => r.id));
  ok(rep1b.items.find(i => i.masterId === 'dust').result === b1b.items[0].value && b1b.items[0].value !== old1, '#1 먼지 새 값', [old1, b1b.items[0].value, rep1b.items.find(i => i.masterId === 'dust').result]);
  ok(rep2b.items.find(i => i.masterId === 'co').result === '7.7', '#2 손으로 고친 CO는 그대로', rep2b.items.find(i => i.masterId === 'co').result);
  const bar = await B.evaluate(() => { const x = document.querySelector('#inboxBar'); return { shown: !x.hidden, text: x.innerText.replace(/\s+/g, ' ') }; });
  ok(bar.shown && /#2/.test(bar.text), '#2 확인 필요 → 위 알림으로 (손으로)', bar);
  if (process.env.RR_DEBUG) console.log(JSON.stringify(await B.evaluate(() => [window.__inboxAuto, window.__inboxState().held, window.__inboxState().done])), JSON.stringify(ob.batches.map(b => [b.stack, b.id, b.items.map(i => i.item + '=' + i.value)])));
  ok(await B.evaluate(() => /확인 필요/.test((window.__inboxAuto || []).map(m => m.msg).join(' '))), '알림: 확인 필요');
  if (shots) await B.screenshot({ path: path.join(shots, 'auto-2-hold.png') });
  ok(errs.length === 0, '콘솔 오류 없음', errs.slice(0, 5));
  console.log(`회차→성적서 자동: ${pass}/${pass + fail}`);
  await br.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
