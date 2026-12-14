// v2.5.0 독립 점검에서 나온 결함 다시 생기지 않는지 (가져오기·값 넣기·보내기)
//   node verify_js/s1_fixes.cjs <시험기록부.html> <스택파일럿 견본 폴더 (template/ · open/)>
// 1 같은 날 같은 종류 기록지 여럿: 파일 순서와 상관없이 같은 결과 · 크게 다르면 미리 고르지 않고 넣기 막음 · 같은 채취(작성용+공개용)는 하나로
// 2 허가배출기준이 틀린 꼴(전각 괄호)이면 보내기도 막음
// 3 SOx·CO·NOx: 실측산소는 그 줄 허가에 (n) 이 있을 때만 필요
// 4 여지 무게: 반복 한 회만 있어도 됨 · 현장바탕이 다 비면 「현장바탕 필요」
// 5 말이 안 되는 숫자(40자 넘음·1e12 이상·−273 ℃ 이하)는 빨강, 칸에 안 씀, 보내기 막음
// 6 내려받기 확인 창: 틀린 값은 「빈칸」이라 하지 않음
// 7 화면: 375 px 표 제목 한 줄 · 미리보기 체크 칸 44 px · 값 넣기 화면 「스택파일럿 파일 넣기」 (그 기록부만) · 알림 「값 넣기 열기」
// 8 스택파일럿 표준산소 ≠ 허가 (n) → 「표준산소 다름」
// 9 읽는 중 취소해도 오류 없음 · 닫는 태그 없는 시트도 빨리 거절 · 20 MB 넘는 파일 거절
// 10 백업 불러오기: 옛 가져오기 되돌리기 지움 · __proto__ 열쇠로 Object.prototype 안 바뀜
// 값은 합성 값 (견본산업(주)) 과 견본 파일 이름만 출력한다.
const { chromium } = require('playwright'); const path = require('path'); const fs = require('fs'); const { pathToFileURL } = require('url');
const [html, dir] = process.argv.slice(2);
if (!html || !dir) { console.error('쓰는 법: node verify_js/s1_fixes.cjs <시험기록부.html> <견본 폴더>'); process.exit(2); }
const results = []; let section = '';
const ok = (cond, label, detail) => { results.push({ section, label, pass: !!cond }); if (!cond) console.log(`  ✕ ${section} ${label}${detail !== undefined ? ' · ' + String(JSON.stringify(detail)).slice(0, 300) : ''}`); };
const DUST = '시험기록부_먼지.xlsx', SOX = '시험기록부_SOx, CO, NOx.xlsx';
const INFO = { client: '견본기관', site: '견본산업(주)', stack: '#A-1', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' };
const DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8',
  '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500' };
const mk = v => Object.fromEntries(Object.entries(v).map(([c, x]) => [c, { v: x, s: 't' }]));
const b64 = rel => fs.readFileSync(path.join(dir, rel)).toString('base64');

(async () => {
  const br = await chromium.launch(), errs = [];
  const ctx = await br.newContext({ viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  const p = await ctx.newPage(); p.on('pageerror', e => errs.push(String(e)));
  const dialogs = []; p.on('dialog', d => { dialogs.push(d.message()); d.dismiss(); });
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForFunction(() => window.__labTest && document.querySelector('#spDrop'), null, { timeout: 120000 });
  const reset = (info) => p.evaluate(info => { const T = window.__labTest; T.setInfo(info || {}); T.setEntry({ v: 1, job: null, samp: {}, sug: {}, wb: {} }); for (const k of ['labform-sp-v1', 'labform-calc-v1', 'suite-results-v1']) localStorage.removeItem(k); location.hash = '#test'; T.render(); }, info);
  const parsed = {};
  const parse = async rel => parsed[rel] || (parsed[rel] = await p.evaluate(([n, b]) => window.__labTest.parseB64(n, b), [path.basename(rel), b64(rel)]));

  // 1 기록지 고르기
  section = '1 기록지';
  const sets = { 'open 먼지 둘': ['open/dust-auto-c2.xlsx', 'open/dust-imp2-c5.xlsx'], '작성용·공개용 다른 먼지': ['template/dust-auto-c2.xlsm', 'open/dust-imp2-c5.xlsx'],
    '작성용 먼지 둘': ['template/dust-auto-c2.xlsm', 'template/dust-imp2-c5.xlsm'],
    'PAHs 여섯': ['template/flow-auto-c2.xlsm', 'open/pahs-auto-rect.xlsx', 'template/dust-impinger-rect.xlsm', 'template/pahs-auto-rect.xlsm', 'template/pahs-imp2-c2.xlsm', 'open/flow-auto-c2.xlsx'] };
  await reset();
  for (const [nm, list] of Object.entries(sets)) {
    for (const r of list) await parse(r);
    const views = [];
    for (const order of [list, [...list].reverse(), [list[1], ...list.filter((x, i) => i !== 1)]]) {
      views.push(await p.evaluate(ps => { const m = window.__labTest.mergeSP(ps); const pk = Object.entries(m.picks).filter(([k]) => k.startsWith('rep|'));
        return { ready: m.ready, picks: pk.map(([k, v]) => [k, v.value, v.options.map(o => o.key).sort()]), rows: m.rows.map(r => [r.key, r.state.slice().sort(), r.vals.volL && r.vals.volL.win ? r.vals.volL.win.v : null]) }; }, order.map(r => parsed[r])));
    }
    ok(views.every(v => JSON.stringify(v) === JSON.stringify(views[0])), `${nm}: 파일 순서와 상관없음`, views.map(v => v.ready));
    const v = views[0], pk = v.picks.find(x => x[2].length > 1);
    ok(pk && pk[1] === '' && !v.ready, `${nm}: 같은 날 다른 기록지 → 미리 안 고름 · 넣기 막음`, v.picks);
    if (pk) {
      const after = await p.evaluate(([ps, kind, key]) => { const m = window.__labTest.mergeSP(ps, undefined, { rep: { [kind]: key } }); return { ready: m.ready, unchosen: m.rows.some(r => r.state.includes('크게 다름')) }; }, [list.map(r => parsed[r]), pk[0].slice(4), pk[2][0]]);
      ok(after.ready || after.unchosen === false, `${nm}: 고르면 넣기 가능`, after);
    }
  }
  {
    const a = await parse('template/dust-auto-c2.xlsm'), b = await parse('open/dust-auto-c2.xlsx');
    const v = await p.evaluate(ps => { const m = window.__labTest.mergeSP(ps); return { ready: m.ready, picks: Object.keys(m.picks), lvl: m.rows.find(r => r.f === '시험기록부_먼지.xlsx').vals.volL.lvl }; }, [b, a]);
    ok(v.ready && !v.picks.length && v.lvl === '', '같은 채취의 작성용·공개용 → 하나로 (고르기 없음)', v);
  }
  // 미리보기 화면: 고르기 칸의 첫 항목 「고르기」, 안내 글
  await p.setInputFiles('#spFile', sets['open 먼지 둘'].map(r => path.join(dir, r)));
  await p.waitForSelector('#modal.open .spv');
  const pv = await p.evaluate(() => ({ dis: document.querySelector('#spApply').disabled, sel: [...document.querySelectorAll('select[data-sp-pick]')].map(s => s.options[s.selectedIndex].text), hint: document.querySelector('.sp-acts .hint')?.textContent || '',
    tick: [...document.querySelectorAll('#modalBody .sp-tick')].filter(e => e.offsetParent).map(e => { const r = e.getBoundingClientRect(); return [Math.round(r.width), Math.round(r.height)]; }) }));
  ok(pv.dis && pv.sel[0] === '고르기' && /어느 기록지/.test(pv.hint), '미리보기: 「고르기」 · 넣기 막음 · 안내', pv);
  section = '7 화면';
  ok(pv.tick.length && pv.tick.every(([w, h]) => w >= 44 && h >= 44), '미리보기 체크 칸 44 px 이상', pv.tick);
  await p.click('#spCancel');

  // 2·3·4·5 값 넣기·보내기
  section = '2 허가 꼴';
  await reset(Object.assign({}, INFO, { permit: { [DUST + '|2']: '30（12）' } }));
  let r = await p.evaluate(async ([f, vals]) => { const T = window.__labTest; T.setEntry({ v: 1, job: { id: 'J20261120-a1b2', at: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, vals, gone: {} } } }); await T.calcNow(f); return T.sendRows().find(x => x.f === f); }, [DUST, mk(DUSTV)]);
  ok(r && !r.ok && /허가배출기준/.test(r.why), '전각 괄호 허가 → 보내기 막음', r && r.why);

  section = '3 SOx 산소';
  await reset(Object.assign({}, INFO, { permit: { [SOX + '|2']: '100(4)', [SOX + '|3']: '200', [SOX + '|4']: '300' } }));
  r = await p.evaluate(async f => { const T = window.__labTest;
    const v = { '계산과정!D5': '42.1', '계산과정!D6': '43.0', '계산과정!D7': '41.6', '계산과정!D8': '61.2', '계산과정!D9': '60.4', '계산과정!D10': '62.0', '계산과정!D11': '12.5', '계산과정!D12': '13.1', '계산과정!D13': '12.8' };
    T.setEntry({ v: 1, job: { id: 'J20261120-a1b3', at: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, vals: Object.fromEntries(Object.entries(v).map(([c, x]) => [c, { v: x, s: 't' }])), gone: {} } } });
    const c = await T.calcNow(f); return { rows: c.rows.map(x => [x.row, x.st]), send: T.sendRows().filter(x => x.f === f).map(x => [x.row, x.ok]) }; }, SOX);
  ok(['need', 'o2'].includes(r.rows[0][1]) && JSON.stringify(r.rows.slice(1)) === JSON.stringify([[3, 'ok'], [4, 'ok']]), '(n) 없는 줄은 산소 없이 계산 끝', r.rows);
  ok(JSON.stringify(r.send) === JSON.stringify([[2, false], [3, true], [4, true]]), '보내기: (n) 있는 줄만 막음', r.send);

  section = '4 여지 무게';
  await reset(Object.assign({}, INFO, { permit: { [DUST + '|2']: '30(12)' } }));
  r = await p.evaluate(async ([f, vals]) => { const T = window.__labTest; T.setEntry({ v: 1, job: { id: 'J20261120-a1b4', at: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, vals, gone: {} } } }); const c = await T.calcNow(f); const s = T.sendRows().find(x => x.f === f); return { st: c.rows[0].st, d: c.rows[0].d, ok: s.ok }; }, [DUST, mk(DUSTV)]);
  ok(['ok', 'over', 'nd'].includes(r.st) && r.ok && r.d !== '', '반복 1회만 있어도 결과·보내기', r);
  const noFB = Object.fromEntries(Object.entries(DUSTV).filter(([c]) => !/!(D|E)1\d$/.test(c)));
  r = await p.evaluate(async ([f, vals]) => { const T = window.__labTest; T.setEntry({ v: 1, job: { id: 'J20261120-a1b5', at: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, vals, gone: {} } } }); const c = await T.calcNow(f); return c.rows[0]; }, [DUST, mk(noFB)]);
  ok(r.st === 'need' && r.why === '현장바탕 필요', '현장바탕이 다 비면 「현장바탕 필요」', [r.st, r.why]);
  const noB = Object.fromEntries(Object.entries(DUSTV).filter(([c]) => c !== '계산과정!B11'));
  r = await p.evaluate(async ([f, vals]) => { const T = window.__labTest; T.setEntry({ v: 1, job: { id: 'J20261120-a1b6', at: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, vals, gone: {} } } }); const c = await T.calcNow(f); return c.rows[0]; }, [DUST, mk(noB)]);
  ok(r.st === 'need' && r.why !== '현장바탕 필요', '시료 무게가 비면 「현장바탕 필요」 아님', [r.st, r.why]);

  section = '5 큰 숫자';
  for (const [nm, t] of [['400자 9', '9'.repeat(400)], ['1e308', '1e308'], ['1e12', '1000000000000'], ['−300 ℃', '-300']]) {
    r = await p.evaluate(async ([f, vals, t]) => { const T = window.__labTest; T.setEntry({ v: 1, job: { id: 'J20261120-a1b7', at: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, vals, gone: {} } } });
      location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; await new Promise(r => setTimeout(r, 300));
      const el = document.querySelector('[data-ec="계산과정!F3"]'); el.value = t; el.dispatchEvent(new Event('input', { bubbles: true }));
      await T.calcNow(f); const iss = T.issuesOf(f).find(x => x.u.c === '계산과정!F3'), w = T.entryWrites(f).find(x => x[0] === '계산과정' && x[1] === 'F3');
      return { lv: iss.chk.lv, msg: iss.chk.msg, written: w ? w[2] : null, send: T.sendRows().find(x => x.f === f).ok }; }, [DUST, mk(DUSTV), t]);
    if (nm === '−300 ℃') ok(r.lv === 'red' && r.send === false, `${nm}: 빨강 · 보내기 막음`, r);   // 숫자이므로 칸에는 씀 (다른 빨강 값과 같음)
    else ok(r.lv === 'red' && r.written === '' && r.send === false, `${nm}: 빨강 · 칸에 안 씀 · 보내기 막음`, r);
  }

  section = '6 내려받기 확인';
  await reset(INFO);
  await p.evaluate(([f, vals]) => { const T = window.__labTest; T.setEntry({ v: 1, job: { id: 'J20261120-a1b8', at: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, vals, gone: {} } } }); location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, [DUST, mk(Object.assign({}, DUSTV, { '계산과정!F3': '24,5', '계산과정!G3': '' }))]);
  await p.waitForSelector('.fhead [data-dl]'); dialogs.length = 0; await p.click('.fhead [data-dl]'); await p.waitForTimeout(800);
  const dm = dialogs.find(d => /그래도 내려받기/.test(d)) || '';
  ok(/틀린 값 1곳\(가스미터 온도\)/.test(dm) && /빈칸 1곳\(대기압\)/.test(dm) && !/빈칸[^·]*가스미터 온도/.test(dm), '틀린 값과 빈칸을 따로 적음', dm);

  // 7 화면 (375 px)
  section = '7 화면';
  await p.setViewportSize({ width: 375, height: 800 }); await p.waitForTimeout(300);
  const cap = await p.$eval('.etab caption', e => { const r = e.getBoundingClientRect(); return [Math.round(r.width), Math.round(r.height)]; });
  ok(cap[0] > 150 && cap[1] < 30, '표 제목 한 줄 (375 px)', cap);
  const link = await p.$eval('#entSp', e => { const r = e.getBoundingClientRect(); return [e.textContent, Math.round(r.width), Math.round(r.height)]; }).catch(() => null);
  ok(link && link[0] === '스택파일럿 파일 넣기' && link[1] >= 44 && link[2] >= 44, '값 넣기 화면 「스택파일럿 파일 넣기」 44 px', link);
  const over = await p.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 1);
  ok(!over, '375 px 가로 넘침 없음');
  await p.setViewportSize({ width: 1280, height: 900 });
  await reset();
  await p.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, DUST); await p.waitForSelector('#entSp');
  await p.setInputFiles('#entSpFile', ['template/samplinglog-template-pick.xlsx'].map(r => path.join(dir, r)));
  await p.waitForSelector('#modal.open .spv');
  const rowsShown = await p.$$eval('#modalBody .sptab tbody tr:not(.sp-subrow):not(.none)', t => t.map(tr => tr.cells[1].innerText.trim()));
  ok(rowsShown.length === 1 && /먼지/.test(rowsShown[0]), '이 기록부 줄만 보임', rowsShown);
  await p.click('#spApply'); await p.waitForFunction(() => !document.querySelector('#modal.open'));
  const tb = await p.$$eval('#toast button', b => b.map(x => x.textContent));
  ok(tb.includes('값 넣기 열기'), '알림 「값 넣기 열기」', tb);
  await p.evaluate(() => { location.hash = '#test'; }); await p.waitForTimeout(200);
  await p.click('#toast button').catch(() => {}); await p.waitForTimeout(300);
  ok(/&t=in$/.test(await p.evaluate(() => location.hash)), '「값 넣기 열기」 → 값 넣기 화면');

  // 8 표준산소 다름
  section = '8 표준산소';
  await reset();
  await p.setInputFiles('#spFile', [path.join(dir, 'template/dust-auto-c2.xlsm')]); await p.waitForSelector('#modal.open .spv'); await p.click('#spApply'); await p.waitForFunction(() => !document.querySelector('#modal.open'));
  const so = await p.evaluate(f => { const s = window.__labTest.entry().samp[f]; return s && s.main && s.main.stdO2 ? s.main.stdO2.v : null; }, DUST);
  ok(typeof so === 'number', '기록지 표준산소 읽음');
  await p.evaluate(([f, o]) => { const T = window.__labTest, I = T.info(); I.permit = { [f + '|2']: `30(${o})` }; T.setInfo(I); location.hash = '#test'; setTimeout(() => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, 50); }, [DUST, so + 1]);
  await p.waitForSelector('.entry'); await p.waitForTimeout(300);
  let w = await p.$$eval('.ent-warn', e => e.map(x => x.textContent));
  ok(w.length === 1 && /^표준산소 다름: 허가 \S+ · 스택파일럿 \S+$/.test(w[0]), '허가 (n) 과 다르면 알림', w.length);
  await p.evaluate(([f, o]) => { const T = window.__labTest, I = T.info(); I.permit = { [f + '|2']: `30(${o})` }; T.setInfo(I); T.render(); }, [DUST, so]);
  w = await p.$$eval('.ent-warn', e => e.length); ok(w === 0, '같으면 알림 없음', w);

  // 9 읽기
  section = '9 읽기';
  r = await p.evaluate(async b => { const T = window.__labTest, s = atob(b), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i);
    const f = new File([u], 'a.xlsx'); const pr = T.spOpen([f, f, f, f]); await new Promise(r => setTimeout(r, 0)); document.querySelector('#spCancel')?.click(); T.spOpen; await pr; return 'done'; }, b64('template/dust-auto-c2.xlsm')).catch(e => String(e));
  ok(r === 'done', '읽는 중 취소');
  r = await p.evaluate(async () => { const z = new JSZip(); const rows = '<row r="1"><c r="A1"><v>1</v></c>'.repeat(1) + '<row><c><v>1</v></c>'.repeat(120000);
    z.file('[Content_Types].xml', '<Types/>'); z.file('xl/workbook.xml', '<workbook><sheets><sheet name="세부 기록" sheetId="1" r:id="rId1"/></sheets></workbook>');
    z.file('xl/_rels/workbook.xml.rels', '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>');
    z.file('xl/worksheets/sheet1.xml', '<worksheet><sheetData>' + rows + '</sheetData></worksheet>');
    const u = await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
    const t = performance.now(); const o = await window.__labTest.parseB64('x.xlsx', btoa(s)); return { ms: Math.round(performance.now() - t), ok: o.ok, size: u.length }; });
  ok(r.ms < 3000 && !r.ok, `닫는 태그 없는 행 12만 개 → ${r.ms < 3000 ? '3초 안' : r.ms + ' ms'} 거절`, r);
  r = await p.evaluate(async () => { const u = new Uint8Array(21e6); u[0] = 0x50; u[1] = 0x4B; let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); const o = await window.__labTest.parseB64('big.xlsx', btoa(s)); return o.err; });
  ok(r === '파일이 너무 큼', '20 MB 넘는 파일 거절', r);

  // 10 백업 불러오기
  section = '10 백업';
  await reset();
  await p.setInputFiles('#spFile', [path.join(dir, 'template/dust-auto-c2.xlsm')]); await p.waitForSelector('#modal.open .spv'); await p.click('#spApply'); await p.waitForFunction(() => !document.querySelector('#modal.open'));
  ok(await p.$('#spUndo') !== null, '가져온 뒤 되돌리기 있음');
  const bk = { version: 'x', edits: {}, info: Object.assign({}, INFO, { site: '가람산업(주)', permit: {}, sel: {} }), entry: { v: 1, job: { id: 'J20261201-bbbb', at: '', files: [] }, samp: { [DUST]: { main: { volL: { v: 512.3, f: 'tpl-report' } } } }, sug: {}, wb: { [DUST]: { on: true, vals: {}, gone: {} } } } };
  const tmp = path.join(require('os').tmpdir(), 's1fix-backup.json'); fs.writeFileSync(tmp, JSON.stringify(bk));
  await p.setInputFiles('#fileImport', tmp); await p.waitForTimeout(500);
  r = await p.evaluate(() => ({ undo: !!document.querySelector('#spUndo'), snap: localStorage.getItem('labform-sp-v1'), job: window.__labTest.entry().job.id }));
  ok(!r.undo && r.snap === null && r.job === 'J20261201-bbbb', '백업 불러오면 옛 되돌리기 없음', r);
  fs.writeFileSync(tmp, '{"entry":{"v":1,"samp":{"__proto__":{"*":{"o2":{"v":9.9}}}},"sug":{"__proto__":{"*":{"o2":[{"v":9.9,"from":"p"}]}}},"wb":{"__proto__":{"on":true}}}}');
  await p.setInputFiles('#fileImport', tmp); await p.waitForTimeout(500); fs.unlinkSync(tmp);
  r = await p.evaluate(() => ({ own: Object.prototype.hasOwnProperty('*') || Object.prototype.hasOwnProperty('on'), v: ({})['*'] }));
  ok(!r.own && r.v === undefined, '__proto__ 열쇠로 Object.prototype 안 바뀜', r);

  section = '페이지'; ok(!errs.length, '페이지 오류 없음', errs);
  await br.close();
  const secs = [...new Set(results.map(x => x.section))];
  for (const s of secs) { const L = results.filter(x => x.section === s); console.log(`${s}: 통과 ${L.filter(x => x.pass).length} · 실패 ${L.filter(x => !x.pass).length}`); }
  const bad = results.filter(x => !x.pass).length; console.log(bad ? `시험 실패 ${bad}/${results.length}` : `시험 통과 ${results.length}/${results.length}`); process.exit(bad ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
