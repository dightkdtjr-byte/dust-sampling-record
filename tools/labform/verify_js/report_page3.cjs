// 성적서 엑셀 3·4번째 장: 「배출가스 유량 (산소보정 후)」 칸이 나옴 (v2.3.3 · 양식의 3·4번째 장에는 그 칸이 없었음)
//   node verify_js/report_page3.cjs <성적서발급시스템.html>
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
(async () => {
  const b = await chromium.launch(); const p = await b.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#reports'); await p.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent) && window.SGS && window.ExcelJS; }, null, { timeout: 60000 });
  const out = await p.evaluate(async () => {
    const pg = (id, hr, o2) => ({ id, sampleDate: '2026-11-2' + id.slice(-1), analysisPeriod: '', flow: { days: [{ date: '', runs: [{ kind: '먼지', hr: String(hr), after: '' }], o2s: [String(o2), '', ''] }] } });
    const r = { id: 'r1', issueNo: 'T-1', client: '견본기관', stackName: '견본산업(주) #1', requestDoc: '', pages: [pg('p1', 24000, 9.8), pg('p2', 30000, 10.2), pg('p3', 36000, 11), pg('p4', 42000, 8)],
      items: ['p1', 'p2', 'p3', 'p4'].map((id, i) => ({ id: 'i' + i, pageId: id, name: '먼지', unit: 'mg/Sm³', dl: '-', limit: '30(12)', result: '5.1', method: 'ES 01301.1', instrument: '저울', masterId: 'dust' })) };
    const T = window.__sgsTest; r.pages.forEach(x => T.computeFlow(r, x));
    const tpl = await T.getTemplate(); const wb = await SGS.fillTemplateWorkbook(ExcelJS, tpl.slice(0), r, T.master(), T.settings()); const ws = wb.worksheets[0];
    const v = a => { const c = ws.getCell(a).value; return c && typeof c === 'object' ? c.result : c; };
    const hid = []; for (let i = 13; i <= 32; i++) if (ws.getRow(i).hidden) hid.push(i);
    const flat = w => { const o = []; w.eachRow(row => row.eachCell(c => { const x = c.value; o.push(String(x && typeof x === 'object' ? (x.result != null ? x.result : (x.richText || []).map(t => t.text).join('')) : x)); })); return o; };
    const fs1 = flat(wb.worksheets[1]);
    const r2 = { id: 'r2', issueNo: 'T-2', client: '견본기관', stackName: '견본산업(주) #2', requestDoc: '', pages: [pg('p1', 24000, 9.8)], items: [{ id: 'j0', pageId: 'p1', name: '먼지', unit: 'mg/Sm³', dl: '-', limit: '30', result: '5.1', method: 'ES 01301.1', instrument: '저울', masterId: 'dust' }] };
    T.computeFlow(r2, r2.pages[0]); const wb2 = await SGS.fillTemplateWorkbook(ExcelJS, tpl.slice(0), r2, T.master(), T.settings()); const fs2 = flat(wb2.worksheets[1]);
    return { hid, fs1, fs2, land2: wb2.worksheets[1].pageSetup.orientation, p1: [v('C10'), v('E10'), v('G10'), v('I10')], p2: [v('M10'), v('O10'), v('Q10'), v('S10')], p3: [v('W10'), v('Y10'), v('AA10'), v('AB10')], p4: [v('AD10'), v('AF10'), v('AH10'), v('AI10')],
      lab3: [v('W9'), v('Y9'), v('AA9'), v('AB9'), v('X10'), v('Z10')], lab4: [v('AD9'), v('AF9'), v('AH9'), v('AI9')], scr: r.pages.map(x => [x.flow.before, x.flow.after, x.flow.o2, x.flow.stdO2]),
      merged: ['AA9', 'AB9', 'AH9', 'AI9'].map(a => ws.getCell(a).isMerged), req: ['F4', 'P4', 'Z4', 'AG4'].map(v), form: ['J35', 'T35', 'AB35', 'AI35'].map(v),
      font: [['B','C','D','E','F','G','J'],['L','M','N','O','P','Q','T'],['V','W','X','Y','Z','AA','AB'],['AC','AD','AE','AF','AG','AH','AI']].map(cs => { const set = new Set(); for (let r = 13; r <= 32; r++) cs.forEach((c, k) => { const f = ws.getCell(c + r).font || {}; set.add([k < 5 ? 'a' : 'b', f.name, f.size, f.color ? JSON.stringify(f.color) : ''].join('|')); }); return [...set].sort().join(' / '); }) };
  });
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c ? '' : ' · ' + JSON.stringify(d)));
  const num = x => typeof x === 'number' && x > 0;
  chk(out.p1.every(num) && out.p2.every(num), '1·2번째 장: 보정 전·후·실측·표준산소', [out.p1, out.p2]);
  chk(out.p3.every(num) && out.p4.every(num), '3·4번째 장: 보정 전·후·실측·표준산소 모두 나옴', [out.p3, out.p4]);
  chk([0, 1, 2, 3].every(i => String(out['p' + (i + 1)][1]) === String(Number(out.scr[i][1]))), '네 장 모두 엑셀 보정 후 = 화면 값', [out.p1[1], out.p2[1], out.p3[1], out.p4[1], out.scr.map(x => x[1])]);
  chk(/산소보정 전/.test(out.lab3[0]) && /산소보정 후/.test(out.lab3[1]) && /실측산소농도/.test(out.lab3[2]) && /표준산소농도/.test(out.lab3[3]) && out.lab3[4] === 'Sm³/min' && out.lab3[5] === 'Sm³/min', '3번째 장 이름표', out.lab3);
  chk(/산소보정 후/.test(out.lab4[1]) && /표준산소농도/.test(out.lab4[3]), '4번째 장 이름표', out.lab4);
  chk(out.merged.every(x => !x), '실측·표준산소 칸을 나눔', out.merged);
  chk(out.req.every(x => x === out.req[0]) && /의뢰문서/.test(out.req[0]), '네 장 모두 「의뢰문서」 이름표', out.req);
  chk(out.form.every(x => x && x === out.form[0]), '네 장 모두 양식 번호', out.form);
  chk(out.font.every(x => x === out.font[0]) && !/argb|theme/.test(out.font[0]), '네 장 모두 항목 줄 글씨가 같음 (색·글꼴·크기)', out.font);
  chk(out.hid.length === 18 && out.hid[0] === 15 && out.hid[17] === 32, '빈 항목 줄은 숨김 (인쇄 범위에 빈칸 없음 · 「이하여백」 줄까지만)', out.hid);
  chk(out.fs1.some(x => /보정 전/.test(x)) && out.fs1.some(x => /보정 후/.test(x)), '유량 시트: 산소보정 전·후 모두', out.fs1.slice(0, 20));
  { const ds = out.fs1.filter(x => /시료채취일/.test(x)); chk(ds.length > 0 && ds.every(x => /\d{4}\.\d{2}\.\d{2}\.$/.test(x.trim())), '유량 시트: 날짜 끝에 점', ds); }
  chk(out.fs2.some(x => /보정 전/.test(x)) && out.fs2.some(x => /보정 후/.test(x)), '표준산소가 없는 성적서의 유량 시트도 보정 전·후 칸이 있음', out.fs2.slice(0, 20));
  chk(!errs.length, '화면 오류 없음', errs);
  console.log(bad.map(x => '  ✕ ' + x).join('\n')); console.log(`report_page3: 시험 ${bad.length ? '실패' : '통과'} ${ok.length}/${ok.length + bad.length}`);
  await b.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
