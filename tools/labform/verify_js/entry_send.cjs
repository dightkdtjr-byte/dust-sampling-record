// 성적서로 보내기·화면 시험 (v2.5 S1 시험 7·8)
//   node verify_js/entry_send.cjs <시험기록부.html> <성적서발급시스템.html> [LABVAULT.html] [그림 폴더] [스택파일럿 견본 폴더]
// 7 보내기
//   단독: 한 브라우저(같은 저장소)에 시험기록부·성적서 두 창. 먼지·SOx 값 넣기 → 보내기 → 같은 측정 다시 보내면 합침 → 성적서 「넣기」
//         · 표시 꼴 (불검출·초과·표준산소 다름·단위 다름) · 다른 측정이 안 넣은 채 있으면 물어봄 (취소 · 바꿔 보내기) · 성적서가 넣은 뒤면 묻지 않음
//         · 브라우저 저장 막힘 → 「보내지 못함」 + .json 내려받기 · 보낸 자료 꼴 = inboxParse 규칙 · 스냅숏 (verify_js/snap/entry_payload.json)
//   LABVAULT (셋째 인자): srcdoc 틀 안에서 먼지 보내기 → 성적서 틀 「넣기」
// 8 화면: 다시 열어도 값·결과 그대로 · 새 측정 · 백업 저장 → 불러오기 · 375 px 가로 넘침 없음 · Enter = 다음 칸 · 단추 44 px 이상
// 값은 모두 합성 값 (견본산업(주)). 그림 폴더를 주면 그림 5장 (deviceScaleFactor 2).
const { chromium } = require('playwright'); const path = require('path'); const fs = require('fs'); const os = require('os'); const { pathToFileURL } = require('url');
const [html, recv, vault, shots, spDir] = process.argv.slice(2);
if (!html || !recv) { console.error('쓰는 법: node verify_js/entry_send.cjs <시험기록부.html> <성적서발급시스템.html> [LABVAULT.html] [그림 폴더] [견본 폴더]'); process.exit(2); }
const results = []; let section = '';
const ok = (cond, label, detail) => { results.push({ section, label, pass: !!cond }); if (!cond) console.log(`  ✕ ${section} ${label}${detail !== undefined ? ' · ' + String(JSON.stringify(detail)).slice(0, 400) : ''}`); };
const LURL = pathToFileURL(path.resolve(html)).href, RURL = pathToFileURL(path.resolve(recv)).href;
const DUST = '시험기록부_먼지.xlsx', SOX = '시험기록부_SOx, CO, NOx.xlsx';
const INFO = { client: '견본기관', site: '견본산업(주)', stack: '#A-1', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21', tester: '', manager: '' };
// 합성 입력 (먼지: 채취량·온도·대기압·차압·산소 + 여지 무게 · SOx: 3회 × SO₂·NOx·CO·O₂)
const DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8',
  '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500',
  '계산과정!A12': '0.4620', '계산과정!B12': '0.4735', '계산과정!D12': '0.4577', '계산과정!E12': '0.4578',
  '계산과정!A13': '0.4553', '계산과정!B13': '0.4671', '계산과정!D13': '0.4530', '계산과정!E13': '0.4532' };
const SOXV = { '계산과정!D5': '42.1', '계산과정!D6': '43.0', '계산과정!D7': '41.6', '계산과정!D8': '61.2', '계산과정!D9': '60.4', '계산과정!D10': '62.0',
  '계산과정!D11': '12.5', '계산과정!D12': '13.1', '계산과정!D13': '12.8', '계산과정!G5': '10.2', '계산과정!G6': '10.2', '계산과정!G7': '10.2' };
const NUM = /^-?\d+(\.\d+)?$/;
const item = (id, masterId, name, unit, dl, digits, limit) => ({ id, masterId, name, unit, dl, dlNote: '', method: 'm', instrument: 'x', digits, limits: [], limit, limitAuto: false, pageId: 'pg_1', result: '' });
const report = (id, stack, items) => ({ id, issueNo: 'T-' + id, requestNo: '', requestDate: '', requestDoc: '', client: '견본기관', permitId: '', stackCode: '', stackName: '견본산업(주) ' + stack, memo: '',
  pages: [{ id: 'pg_1', sampleDate: '2026-11-20', analysisStart: '', analysisEnd: '', analysisPeriod: '', flow: { before: '', after: '', o2: '', stdO2: '' } }], items, createdAt: '2026-11-20T00:00:00.000Z', updatedAt: '2026-11-21T00:00:00.000Z' });

async function typeEntry(p, f, vals, frame) {   // 값 넣기 화면을 열고 칸마다 쳐 넣음 → 결과가 나올 때까지
  const q = frame || p;
  await q.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, f);
  await q.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const cells = Object.keys(vals); for (const c of cells) await q.fill(`[data-ec="${c}"]`, vals[c]);
  await q.press(`[data-ec="${cells[cells.length - 1]}"]`, 'Tab');
  await q.waitForFunction(f => window.__labTest.calcOf(f) && !document.querySelector('#entRes .rcol-h .hint'), f, { timeout: 60000 });
  return q.evaluate(f => window.__labTest.calcOf(f).rows, f);
}
const outbox = q => q.evaluate(() => { try { return JSON.parse(localStorage.getItem('suite-results-v1')); } catch (e) { return null; } });
async function sendUI(q, expectAsk) {   // 결과 칸의 「성적서로 보내기」 → 창 → 보내기
  await q.click('#entRes [data-send]'); await q.waitForSelector('#sendGo:not([disabled])', { timeout: 60000 });
  const rows = await q.$$eval('#modalBody .sptab tbody tr', t => t.map(tr => ({ off: tr.classList.contains('off'), cells: [...tr.cells].map(c => c.innerText.replace(/\s+/g, ' ').trim()) })));
  await q.click('#sendGo');
  if (expectAsk) { await q.waitForSelector('#sendForce', { timeout: 10000 }); return { rows, ask: await q.$eval('.sp-ban', e => e.innerText.replace(/\s+/g, ' ').trim()) }; }
  await q.waitForFunction(() => !document.querySelector('#modal.open'), null, { timeout: 10000 });
  return { rows, toast: await q.$eval('#toast', e => e.textContent) };
}
function payloadShape(o) {   // inboxParse 규칙 (성적서발급시스템.html) 과 같은 검사
  const why = [];
  if (!o || typeof o !== 'object' || o.v !== 1 || o.from !== 'labform' || !Array.isArray(o.items)) why.push('머리');
  if (typeof o.id !== 'string' || !o.id || o.id.length > 120) why.push('id');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.sampleDate || '')) why.push('sampleDate');
  for (const x of (o.items || [])) {
    if (!(x.item || x.masterId)) why.push('item');
    if (x.value !== '' && !NUM.test(x.value)) why.push('value ' + x.value);
    if (typeof x.text !== 'string' || typeof x.nd !== 'boolean' || typeof x.unit !== 'string') why.push('text/nd/unit');
    if (x.o2 !== null && (typeof x.o2 !== 'object' || (x.o2.std !== '' && !NUM.test(x.o2.std)) || (x.o2.meas !== '' && !NUM.test(x.o2.meas)))) why.push('o2');
  }
  if (JSON.stringify(o).length > 400000) why.push('크기');
  return why;
}
const h44 = (q, sel, min = 44) => q.$$eval(sel, (els, min) => els.filter(e => e.offsetParent && getComputedStyle(e).visibility !== 'hidden').map(e => { const r = e.getBoundingClientRect(); return [e.id || e.textContent.trim().slice(0, 20), Math.round(r.height), Math.round(r.width)]; }).filter(x => x[1] < min || x[2] < min), min);
const overflow = q => q.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);

(async () => {
  const b = await chromium.launch(); const errs = [];
  const watch = (p, tag) => { p.on('pageerror', e => errs.push(tag + ' ' + String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(tag + ' ' + m.text()); }); p.on('dialog', d => d.accept()); };

  // ── 7 단독: 한 브라우저 (지속 문맥) ──
  section = '7 단독';
  const udir = fs.mkdtempSync(path.join(os.tmpdir(), 'labsend-'));
  const ctx = await chromium.launchPersistentContext(udir, { viewport: { width: 1280, height: 900 }, deviceScaleFactor: shots ? 2 : 1, acceptDownloads: true });
  await ctx.addInitScript(() => { window.__LABFORM_TEST = true; });   // 주소 #이 바뀌어도 시험 도구
  const A = ctx.pages()[0] || await ctx.newPage(); watch(A, 'A');
  await A.goto(LURL + '#test'); await A.waitForFunction(() => window.__labTest && window.__labTest.buildPayload, null, { timeout: 120000 });
  const MID = await A.evaluate(() => window.__labTest.MID), mid = name => Object.keys(MID).find(k => MID[k] === name) || '';
  await A.evaluate(info => { const T = window.__labTest; T.setEdits({}); T.setInfo(Object.assign({}, info, { permit: { '시험기록부_먼지.xlsx|2': '30(12)' } })); T.setEntry({ v: 1, job: null, samp: {}, sug: {}, wb: {} }); }, INFO);
  const repOk = report('rep_ok', '#A-1', [item('r1', mid('먼지'), '먼지', 'mg/Sm³', '-', 1, '30(12)'), item('r2', mid('황산화물'), '황산화물', 'ppm', '-', 1, '100'), item('r3', mid('질소산화물'), '질소산화물', 'ppm', '-', 1, '200'), item('r4', mid('일산화탄소'), '일산화탄소', 'ppm', '-', 1, '300')]);
  const repFlag = report('rep_flag', '#B-2', [item('f1', mid('먼지'), '먼지', 'ppm', '-', 1, '30(12)'), item('f2', mid('황산화물'), '황산화물', 'ppm', '-', 1, '50(6)'), item('f3', mid('질소산화물'), '질소산화물', 'ppm', '-', 1, '200'), item('f4', mid('일산화탄소'), '일산화탄소', 'ppm', '-', 1, '1')]);
  const B = await ctx.newPage(); watch(B, 'B');
  await B.addInitScript(reps => { if (!/%EC%84%B1%EC%A0%81%EC%84%9C|성적서/.test(location.pathname)) return; try { if (!localStorage.getItem('t-seeded')) { localStorage.setItem('report-reports', JSON.stringify(reps)); localStorage.setItem('t-seeded', '1'); } } catch (e) {} }, { rep_ok: repOk, rep_flag: repFlag });
  await B.goto(RURL + '#reports'); await B.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent); }, null, { timeout: 60000 });
  await B.waitForSelector('#reportTable tbody tr[data-id="rep_ok"]', { timeout: 60000 });
  const barB = () => B.evaluate(() => { const x = document.querySelector('#inboxBar'); return { shown: !!x && !x.hidden, text: x ? x.innerText.replace(/\s+/g, ' ').trim() : '', raw: (localStorage.getItem('suite-results-v1') || '').length, done: localStorage.getItem('report-inbox-done-v1'), hash: location.hash, keys: Object.keys(localStorage).sort().join(','), href: location.href.slice(0, 40) }; });

  // 먼지 → 보내기
  const dRows = await typeEntry(A, DUST, DUSTV);
  ok(dRows.length === 1 && dRows[0].st === 'ok' && NUM.test(dRows[0].d), '먼지 결과', dRows.map(r => [r.st]));
  if (shots) { await A.evaluate(() => { document.activeElement && document.activeElement.blur(); window.scrollTo(0, 0); }); await A.waitForTimeout(200); await A.screenshot({ path: path.join(shots, '3-entry-dust.png'), fullPage: false }); }
  await A.click('#entRes [data-send]'); await A.waitForSelector('#sendGo:not([disabled])');
  if (shots) await A.screenshot({ path: path.join(shots, '4-send-dialog.png') });
  await A.click('#sendGo'); await A.waitForFunction(() => !document.querySelector('#modal.open'));
  ok(/성적서로 1건을 보냈습니다/.test(await A.$eval('#toast', e => e.textContent)), '알림: 1건 보냄');
  let ob = await outbox(A);
  ok(ob && ob.items.length === 1 && !payloadShape(ob).length, '보낸 자료 1건 · inboxParse 꼴', payloadShape(ob || {}));
  const di = ob.items[0], dCalc = dRows[0].calcO2 ?? dRows[0].calc;
  ok(di.masterId === mid('먼지') && di.item === '먼지' && di.unit && di.text === dRows[0].d.trim() && di.nd === false && di.over === false, '먼지 항목', { ...di, value: undefined, text: undefined });
  ok(Math.abs(Number(di.value) - dCalc) < 1e-9 * Math.max(1, Math.abs(dCalc)) + 0.5 * Math.pow(10, -6), '보낼 값 = 계산값 (계산 자릿수)', [typeof di.value]);
  ok(di.o2 && di.o2.std === '12' && di.o2.meas === '9.8' && di.limit === '30(12)', '산소 (표준 12 · 실측 9.8) · 허가배출기준', di.o2);
  ok(ob.site === INFO.site && ob.stack === INFO.stack && ob.sampleDate === INFO.sample && ob.client === INFO.client, '머리 (사업장·배출구·채취일)');
  await B.waitForFunction(() => !document.querySelector('#inboxBar').hidden, null, { timeout: 10000 }).catch(() => {});
  let bb = await barB(); if (bb.shown || bb.raw) ok(bb.shown && /시험기록부 결과 1건/.test(bb.text), '성적서 창: 막대 1건 (다른 창에서 바로)', bb);
  if (!bb.shown && !bb.raw) {   // 헤드리스 크롬이 가끔 두 file:// 창에 저장소를 따로 줌 (시험 도구 문제): 성적서 창을 다시 열어 한 번 더 봄
    console.log('   참고: 성적서 창이 다른 창 저장소를 못 봄 → 다시 열기', await A.evaluate(() => Object.keys(localStorage).length), bb.keys);
    await B.reload(); await B.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent); }, null, { timeout: 60000 });
    await B.waitForFunction(() => !document.querySelector('#inboxBar').hidden, null, { timeout: 10000 }).catch(() => {}); bb = await barB();
    ok(bb.shown && /시험기록부 결과 1건/.test(bb.text), '성적서 창 다시 열면 막대 1건', bb);
  }
  const id1 = ob.id;

  // SOx (같은 측정) → 합침
  await A.evaluate(() => { const T = window.__labTest, i = T.info(); i.permit['시험기록부_SOx, CO, NOx.xlsx|2'] = '100'; i.permit['시험기록부_SOx, CO, NOx.xlsx|3'] = '200'; i.permit['시험기록부_SOx, CO, NOx.xlsx|4'] = '300'; T.setInfo(i); });
  const sRows = await typeEntry(A, SOX, SOXV);
  ok(sRows.length === 3 && sRows.every(r => r.st === 'ok'), 'SOx 결과 3줄', sRows.map(r => r.st));
  const s1 = await sendUI(A);
  ok(s1.rows.length === 4 && s1.rows.every(r => !r.off), '창: 이번 측정 4줄 모두 보낼 수 있음', s1.rows.map(r => r.cells.slice(1, 4)));
  ob = await outbox(A);
  ok(ob.items.length === 4 && ob.id !== id1 && ob.id.split('-').slice(0, 3).join('-') === id1.split('-').slice(0, 3).join('-'), '같은 측정: 합침 (4건 · 새 id · 같은 측정 id)', [ob.items.length]);
  ok(!payloadShape(ob).length && ob.items.filter(x => x.o2).length === 1, '합친 자료 꼴 · SOx 산소 없음 (허가배출기준에 괄호 없음)', payloadShape(ob));
  const snap = JSON.parse(JSON.stringify(ob)); delete snap.id; delete snap.at; for (const x of snap.items) delete x.hash;
  const snapPath = path.join(__dirname, 'snap', 'entry_payload.json');
  if (fs.existsSync(snapPath)) ok(JSON.stringify(JSON.parse(fs.readFileSync(snapPath, 'utf8'))) === JSON.stringify(snap), '스냅숏 = verify_js/snap/entry_payload.json', snap);
  else { fs.mkdirSync(path.dirname(snapPath), { recursive: true }); fs.writeFileSync(snapPath, JSON.stringify(snap, null, 1) + '\n'); console.log('  스냅숏 새로 만듦: ' + snapPath); ok(true, '스냅숏 만듦'); }
  await B.waitForFunction(() => /4건/.test(document.querySelector('#inboxBar').textContent), null, { timeout: 10000 }).catch(() => {});
  bb = await barB(); ok(bb.shown && /시험기록부 결과 4건/.test(bb.text) && /견본산업\(주\)/.test(bb.text), '성적서 막대 4건', bb);
  // 보낸 뒤 판: 보냄 시각
  await A.evaluate(() => { location.hash = ''; }); await A.waitForSelector('#board');
  ok(/보냄 \d\d:\d\d/.test(await A.$eval('#board', e => e.innerText)), '판: 보냄 시각');
  if (shots) { await A.waitForTimeout(300); const bx = await A.$('#board'); await bx.screenshot({ path: path.join(shots, '1-home-board.png') }); }

  // 성적서: 넣기 (rep_ok)
  await B.click('#reportTable tbody tr[data-id="rep_ok"]'); await B.waitForSelector('#itemTable tbody tr[data-iid="r1"]');
  await B.click('#inboxBar [data-inbox=open]'); await B.waitForSelector('#inboxDlg');
  await B.waitForTimeout(300);
  const dlg = await B.evaluate(() => { const d = document.querySelector('#inboxDlg'); return { rep: d.querySelector('[data-rep]').value, rows: [...d.querySelectorAll('tbody tr')].map(tr => ({ name: tr.cells[1].innerText.replace(/\s+/g, ' ').trim(), box: tr.querySelector('input[type=checkbox]') ? tr.querySelector('input[type=checkbox]').checked : null, tags: [...tr.querySelectorAll('.badge')].map(x => x.textContent) })), go: d.querySelector('[data-go]').textContent }; });
  const hard = ['단위 다름', '불검출 확인', '표준산소 다름', '산소보정 확인'];
  ok(dlg.rep === 'rep_ok' && ['먼지', '황산화물', '질소산화물', '일산화탄소'].every(n => dlg.rows.some(r => r.name.startsWith(n) && r.box === true && !r.tags.some(t => hard.includes(t) || t === '표시 다름'))), '성적서 창: 4줄 모두 고름 · 꼴 문제 없음', dlg);
  if (shots) await B.screenshot({ path: path.join(shots, '5-report-inbox.png') });
  await B.click('#inboxDlg [data-go]'); await B.waitForFunction(() => !document.querySelector('#inboxDlg'));
  const vals = await B.$$eval('#itemTable tbody tr', t => Object.fromEntries(t.map(tr => [tr.dataset.iid, tr.querySelector('input.result').value])));
  const want = Object.fromEntries(ob.items.map(x => [{ 먼지: 'r1', 황산화물: 'r2', 질소산화물: 'r3', 일산화탄소: 'r4' }[x.item], x.value]));
  ok(Object.keys(want).length === 4 && Object.keys(want).every(k => vals[k] === want[k]), '넣은 값 = 보낸 값', [vals, want]);
  const disp = await B.$$eval('#itemTable tbody tr', t => Object.fromEntries(t.map(tr => [tr.dataset.iid, tr.querySelector('.disp').textContent.trim()])));
  ok(ob.items.every(x => { const iid = { 먼지: 'r1', 황산화물: 'r2', 질소산화물: 'r3', 일산화탄소: 'r4' }[x.item]; return disp[iid].replace(/\(\d+(\.\d+)?\)/g, '').replace(/\s/g, '') === x.text.replace(/\s/g, ''); }), '성적서 표시 = 기록부 표시 (성적서는 표준산소를 붙임)', [disp, ob.items.map(x => x.text)]);

  // 다른 측정: 성적서가 넣은 뒤면 묻지 않음 → 다음 측정이 안 넣은 채면 물어봄
  await A.evaluate(() => { location.hash = ''; }); await A.waitForSelector('#btnNewJob'); await A.click('#btnNewJob'); await A.waitForSelector('#njGo');
  ok(await A.$eval('#njInfo', e => e.checked), '새 측정: 배출구·날짜 비우기 기본 체크'); await A.click('#njGo');
  const afterNew = await A.evaluate(() => { const T = window.__labTest; return { e: T.entry(), i: T.info() }; });
  ok(!Object.keys(afterNew.e.wb).length && !afterNew.e.job && afterNew.i.stack === '' && afterNew.i.sample === '' && afterNew.i.site === INFO.site && afterNew.i.permit['시험기록부_먼지.xlsx|2'] === '30(12)' && !(await A.$('#board')), '새 측정: 값·배출구·날짜 지움, 사업장·허가배출기준은 그대로, 판 없음', afterNew.i.stack);
  await A.evaluate(info => { const T = window.__labTest, i = T.info(); i.stack = '#B-2'; i.sample = info.sample; T.setInfo(i); }, INFO);
  await typeEntry(A, DUST, Object.assign({}, DUSTV, { '계산과정!M3': '11.0' }));
  const s2 = await sendUI(A); ok(/1건을 보냈습니다/.test(s2.toast || ''), '성적서가 넣은 뒤: 묻지 않고 보냄', s2);
  const id2 = (await outbox(A)).id;
  await A.evaluate(() => { location.hash = ''; }); await A.waitForSelector('#btnNewJob'); await A.click('#btnNewJob'); await A.waitForSelector('#njGo'); await A.uncheck('#njInfo'); await A.click('#njGo');
  ok((await A.evaluate(() => window.__labTest.info().stack)) === '#B-2', '새 측정 (체크 끔): 배출구 그대로');
  await typeEntry(A, DUST, DUSTV);
  const s3 = await sendUI(A, true);
  ok(/성적서에 아직 넣지 않은 결과가 있습니다/.test(s3.ask) && /#B-2/.test(s3.ask) && /1건/.test(s3.ask), '다른 측정이 안 넣은 채: 물어봄', s3.ask);
  await A.click('#sendBack'); ok((await outbox(A)).id === id2, '취소: 그대로');
  await A.click('#sendGo'); await A.waitForSelector('#sendForce'); await A.click('#sendForce'); await A.waitForFunction(() => !document.querySelector('#modal.open'));
  ob = await outbox(A); ok(ob.id !== id2 && ob.items.length === 1 && ob.id.split('-').slice(1, 3).join('-') !== id2.split('-').slice(1, 3).join('-'), '바꿔 보내기: 새 측정 자료 1건');

  // 표시 꼴: 불검출 · 초과 · 표준산소 다름 · 단위 다름 (rep_flag)
  await A.evaluate(() => { const T = window.__labTest, i = T.info(); i.permit['시험기록부_SOx, CO, NOx.xlsx|2'] = '50(4)'; i.permit['시험기록부_SOx, CO, NOx.xlsx|4'] = '1'; T.setInfo(i); T.setEdits({ '시험기록부_SOx, CO, NOx.xlsx|3': { mdl: '1000' } }); });
  const fRows = await typeEntry(A, SOX, SOXV);
  ok(fRows.find(r => r.row === 3).st === 'nd' && fRows.find(r => r.row === 4).st === 'over', '기록부: 질소산화물 불검출 · 일산화탄소 초과', fRows.map(r => r.st));
  await sendUI(A); ob = await outbox(A);
  ok(ob.items.length === 4 && ob.items.find(x => x.item === '질소산화물').nd === true && NUM.test(ob.items.find(x => x.item === '질소산화물').value) && ob.items.find(x => x.item === '일산화탄소').over === true && ob.items.find(x => x.item === '황산화물').o2.std === '4', '보낸 자료: 불검출도 값 · 초과 · 표준산소 4');
  await B.evaluate(() => { location.hash = '#reports'; }); await B.waitForSelector('#reportTable tbody tr[data-id="rep_flag"]');
  await B.click('#reportTable tbody tr[data-id="rep_flag"]'); await B.waitForSelector('#itemTable tbody tr[data-iid="f1"]');
  await B.waitForFunction(() => !document.querySelector('#inboxBar').hidden, null, { timeout: 10000 }).catch(() => {});
  await B.click('#inboxBar [data-inbox=open]'); await B.waitForSelector('#inboxDlg'); await B.waitForTimeout(300);
  const fd = await B.evaluate(() => [...document.querySelectorAll('#inboxDlg tbody tr')].map(tr => ({ name: tr.cells[1].innerText.replace(/\s+/g, ' ').trim().split(' ')[0], box: tr.querySelector('input[type=checkbox]') ? tr.querySelector('input[type=checkbox]').checked : null, tags: [...tr.querySelectorAll('.badge')].map(x => x.textContent) })));
  const fr = n => fd.find(r => r.name.startsWith(n)) || { tags: [] };
  ok(fr('먼지').tags.includes('단위 다름') && fr('먼지').box === false, '단위 다름 → 안 고름', fr('먼지'));
  ok(fr('황산화물').tags.includes('표준산소 다름') && fr('황산화물').box === false, '표준산소 다름 → 안 고름', fr('황산화물'));
  ok(fr('질소산화물').tags.includes('불검출 확인') && fr('질소산화물').box === false, '불검출 확인 (성적서 검출한계 없음) → 안 고름', fr('질소산화물'));
  ok(fr('일산화탄소').tags.includes('초과') && fr('일산화탄소').box === true, '초과 표시 · 고름', fr('일산화탄소'));
  await B.keyboard.press('Escape');

  // 8 화면 (같은 창 A)
  section = '8 화면';
  await A.reload(); await A.waitForFunction(() => window.__labTest && document.querySelector('.entry [data-ec]'), null, { timeout: 120000 });
  const kept = await A.$$eval('.entry [data-ec]', els => Object.fromEntries(els.map(e => [e.dataset.ec, e.value])));
  ok(Object.entries(SOXV).every(([c, v]) => kept[c] === v), '다시 열어도 값 그대로 (값 넣기 화면으로 열림)');
  await A.waitForFunction(() => window.__labTest.calcOf('시험기록부_SOx, CO, NOx.xlsx') && !document.querySelector('#entRes .rcol-h .hint'));
  const again = await A.evaluate(() => window.__labTest.calcOf('시험기록부_SOx, CO, NOx.xlsx').rows.map(r => r.d));
  ok(JSON.stringify(again) === JSON.stringify(fRows.map(r => r.d)), '다시 열어도 결과 그대로');
  // Enter = 다음 칸
  const order = await A.$$eval('.entry [data-ec]', els => els.filter(e => e.offsetParent).map(e => e.dataset.ec));
  await A.focus(`[data-ec="${order[0]}"]`); await A.keyboard.press('Enter');
  ok(await A.evaluate(c => document.activeElement && document.activeElement.dataset.ec === c, order[1]), 'Enter → 다음 칸', order.slice(0, 2));
  await A.keyboard.press('Enter'); ok(await A.evaluate(c => document.activeElement.dataset.ec === c, order[2]), 'Enter 두 번 → 그다음 칸');
  // 단추 44 px · 375 px
  for (const [w, where] of [[1280, '넓은 화면'], [375, '375 px']]) {
    await A.setViewportSize({ width: w, height: 800 });
    await A.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, SOX); await A.waitForSelector('.entry [data-ec]'); await A.$$eval('.entry details', d => d.forEach(x => { x.open = true; }));
    let s = await h44(A, '#app button, #app a.ftab, #app input.ein, #app input[type=date]', w === 375 ? 44 : 28); ok(!s.length, where + ' 값 넣기: 단추·칸 ' + (w === 375 ? 44 : 28) + ' px 이상 (좁은 화면·터치 44, 마우스 화면 28)', s);
    if (w === 375) ok(await overflow(A) <= 0, '375 px 값 넣기: 가로 넘침 없음', await overflow(A));
    await A.click('#entRes [data-send]'); await A.waitForSelector('#sendGo');
    s = await h44(A, '#modal button, #modal .sp-tick', w === 375 ? 44 : 28); ok(!s.length, where + ' 보내기 창: 단추 44 px 이상', s);
    if (w === 375) ok(await overflow(A) <= 0 && await A.evaluate(() => [...document.querySelectorAll('#modal .sendv *')].every(e => !e.offsetParent || e.getBoundingClientRect().right <= window.innerWidth + 1)), '375 px 보내기 창: 가로 넘침 없음');
    await A.click('#sendCancel');
    await A.evaluate(() => { location.hash = ''; }); await A.waitForSelector('#board');
    s = await h44(A, '#board button, #cards .card .foot button', w === 375 ? 44 : 28); ok(!s.length, where + ' 처음 화면 판·카드: 단추 44 px 이상', s);
    if (w === 375) ok(await overflow(A) <= 0, '375 px 처음 화면: 가로 넘침 없음', await overflow(A));
  }
  await A.setViewportSize({ width: 1280, height: 900 });
  // 카드: 값 넣은 기록부는 값 넣기로
  await A.click(`#cards article.card[data-file="${SOX}"] .name`); await A.waitForSelector('.entry [data-ec]'); ok(/&t=in$/.test(await A.evaluate(() => location.hash)), '카드 누르면 값 넣기로');
  await A.click('.ftab:not([aria-current])'); await A.waitForSelector('.fhead'); ok(!/&t=in$/.test(await A.evaluate(() => location.hash)) && !!(await A.$('.ftabs')), '「기준」 탭');
  // 백업 저장 → 새 측정 → 불러오기
  await A.evaluate(() => { location.hash = ''; }); await A.waitForSelector('#board');
  const before = await A.evaluate(() => JSON.stringify(window.__labTest.entry().wb));
  const [bk] = await Promise.all([A.waitForEvent('download'), A.click('#btnExport')]);
  const bkPath = path.join(udir, 'backup.json'); await bk.saveAs(bkPath);
  const bj = JSON.parse(fs.readFileSync(bkPath, 'utf8')); ok(bj.entry && bj.entry.wb && bj.entry.wb[SOX], '백업에 이번 측정 값');
  await A.click('#btnNewJob'); await A.waitForSelector('#njGo'); await A.click('#njGo');
  ok(!(await A.evaluate(() => Object.keys(window.__labTest.entry().wb).length)), '새 측정: 비움');
  await A.setInputFiles('#fileImport', bkPath); await A.waitForSelector('#board', { timeout: 20000 });
  ok((await A.evaluate(() => JSON.stringify(window.__labTest.entry().wb))) === before, '백업 불러오기: 값 그대로 (기준 수정 없어도)');
  ok(/측정값 \d종/.test(await A.$eval('#toast', e => e.textContent)), '불러오기 알림', await A.$eval('#toast', e => e.textContent));
  // 내려받기: 빈칸 확인 → 내려받은 뒤 바뀜 표시
  let asked = ''; const onDlg = d => { asked = d.message(); }; A.on('dialog', onDlg);
  await A.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, DUST); await A.waitForSelector('.entry [data-ec]');
  await A.fill('[data-ec="계산과정!F3"]', ''); await A.press('[data-ec="계산과정!F3"]', 'Tab');
  const [dl1] = await Promise.all([A.waitForEvent('download'), A.click('.fhead [data-dl]')]); await dl1.path();
  ok(/빈칸 1곳\(가스미터 온도\)/.test(asked), '내려받기 전 빈칸 이름 확인', asked); A.off('dialog', onDlg);
  await A.fill('[data-ec="계산과정!F3"]', '25.0'); await A.press('[data-ec="계산과정!F3"]', 'Tab');
  await A.evaluate(() => { location.hash = ''; }); await A.waitForSelector('#board');
  ok(/내려받은 뒤 바뀜/.test(await A.$eval('#board', e => e.innerText)), '판: 내려받은 뒤 바뀜');
  await ctx.close();

  // 저장 막힘: 보내지 못함 → .json 내려받기
  section = '7 저장 막힘';
  { const c2 = await b.newContext({ acceptDownloads: true });
    await c2.addInitScript(() => { Storage.prototype.setItem = function () { throw new DOMException('막힘', 'SecurityError'); }; });
    const p = await c2.newPage(); watch(p, 'C');
    await p.goto(LURL + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.buildPayload, null, { timeout: 120000 });
    await p.evaluate(info => { const T = window.__labTest; T.setInfo(Object.assign({}, info, { permit: { '시험기록부_먼지.xlsx|2': '30(12)' } })); }, INFO);
    await typeEntry(p, DUST, DUSTV);
    await p.click('#entRes [data-send]'); await p.waitForSelector('#sendGo:not([disabled])'); await p.click('#sendGo');
    await p.waitForFunction(() => /보내지 못했습니다/.test(document.querySelector('#toast').textContent));
    const [dj] = await Promise.all([p.waitForEvent('download'), p.click('#toast button')]);
    const jp = path.join(udir, 'fallback.json'); await dj.saveAs(jp); const j = JSON.parse(fs.readFileSync(jp, 'utf8'));
    ok(/\.json$|^download$/.test(dj.suggestedFilename()) && !payloadShape(j).length && j.items.length === 1 && j.items[0].item === '먼지', '보내지 못함 → 결과 파일 (.json) = 보낼 자료 꼴', [dj.suggestedFilename(), payloadShape(j), j.items.length, j.items.map(x => x.item)]);
    await c2.close(); }

  // 스택파일럿 미리보기 그림 (견본 폴더를 주면)
  if (shots && spDir) {
    const c3 = await b.newContext({ viewport: { width: 1280, height: 900 }, deviceScaleFactor: 2 }); const p = await c3.newPage(); watch(p, 'S');
    await p.goto(LURL + '#test'); await p.waitForFunction(() => window.__labTest, null, { timeout: 120000 });
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'spshot-')), fa = path.join(tmp, 'samplinglog-template-pick.xlsx'), fb = path.join(tmp, 'dust-auto-c2.xlsm');
    fs.copyFileSync(path.join(spDir, 'template/samplinglog-template-pick.xlsx'), fa); fs.copyFileSync(path.join(spDir, 'template/dust-auto-c2.xlsm'), fb);
    await p.setInputFiles('#spFile', [fa, fb]); await p.waitForFunction(() => document.querySelector('#modal.open .spv'), null, { timeout: 60000 });
    await p.screenshot({ path: path.join(shots, '2-import-preview.png') });
    await c3.close();
  }

  // ── 7 LABVAULT ──
  if (vault) {
    section = '7 LABVAULT';
    const c4 = await b.newContext({ viewport: { width: 1280, height: 900 } });
    await c4.addInitScript(rep => { window.__LABFORM_TEST = true; if (window.top !== window) return; try { if (!localStorage.getItem('t-seeded')) { localStorage.setItem('report-reports', JSON.stringify({ [rep.id]: rep })); localStorage.setItem('t-seeded', '1'); } } catch (e) {} }, repOk);
    const p = await c4.newPage(); watch(p, 'V');
    await p.goto(pathToFileURL(path.resolve(vault)).href, { timeout: 180000 });
    const frameOf = async title => { const h = await p.waitForSelector(`iframe[title="${title}"]`, { state: 'attached', timeout: 120000 }); const f = await h.contentFrame(); await f.waitForLoadState('load', { timeout: 120000 }); return f; };
    await p.evaluate(() => { location.hash = '#rep=reports'; }); const rf = await frameOf('성적서');
    await rf.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent); }, null, { timeout: 120000 });
    await rf.evaluate(() => { location.hash = '#reports'; }); await rf.waitForSelector('#reportTable tbody tr[data-id="rep_ok"]', { timeout: 60000 });
    await p.evaluate(() => { location.hash = '#work'; }); const lf = await frameOf('시험기록부');
    await lf.waitForFunction(() => window.__labTest && window.__labTest.buildPayload, null, { timeout: 120000 });
    await lf.evaluate(info => { const T = window.__labTest; T.setInfo(Object.assign({}, info, { permit: { '시험기록부_먼지.xlsx|2': '30(12)' } })); T.setEntry({ v: 1, job: null, samp: {}, sug: {}, wb: {} }); }, INFO);
    const r = await typeEntry(p, DUST, DUSTV, lf);
    ok(r[0].st === 'ok', '틀 안 먼지 결과');
    const sv = await sendUI(lf); ok(/1건을 보냈습니다/.test(sv.toast || ''), '틀 안 보내기');
    await p.evaluate(() => { location.hash = '#rep=reports'; }); await rf.waitForSelector('#inboxBar:not([hidden])', { state: 'visible', timeout: 10000 }).catch(() => {});
    const t = await rf.evaluate(() => { const x = document.querySelector('#inboxBar'); return x && !x.hidden ? x.innerText.replace(/\s+/g, ' ') : ''; });
    ok(/시험기록부 결과 1건/.test(t), '성적서 틀 막대', t);
    await rf.click('#reportTable tbody tr[data-id="rep_ok"]'); await rf.waitForSelector('#itemTable tbody tr[data-iid="r1"]');
    await rf.click('#inboxBar [data-inbox=open]'); await rf.waitForSelector('#inboxDlg'); await rf.click('#inboxDlg [data-go]'); await rf.waitForFunction(() => !document.querySelector('#inboxDlg'));
    const v = await rf.$eval('#itemTable tbody tr[data-iid="r1"] input.result', e => e.value), sent = await lf.evaluate(() => JSON.parse(localStorage.getItem('suite-results-v1')).items[0].value);
    ok(v === sent && NUM.test(v), '틀 안 넣기: 넣은 값 = 보낸 값');
    await c4.close();
  }

  await b.close();
  const by = {}; for (const r of results) { by[r.section] = by[r.section] || [0, 0]; by[r.section][r.pass ? 0 : 1]++; }
  for (const [s, [a, f]] of Object.entries(by)) console.log(`${s}: 통과 ${a} · 실패 ${f}`);
  const fail = results.filter(r => !r.pass).length;
  for (let i = errs.length - 1; i >= 0; i--) if (/ERR_CONNECTION_REFUSED/.test(errs[i])) errs.splice(i, 1);   // 연결 프로그램이 없을 때 자동 연결 시도가 남기는 기록은 뺀다
  console.log(errs.length ? `콘솔 오류 ${errs.length}: ${[...new Set(errs)].slice(0, 6).join(' | ')}` : '콘솔 오류 없음');
  console.log(`entry_send: 시험 ${fail || errs.length ? '실패' : '통과'} ${results.length - fail}/${results.length}`);
  process.exit(fail || errs.length ? 1 : 0);
})().catch(e => { console.error('시험 중단:', e); process.exit(2); });
