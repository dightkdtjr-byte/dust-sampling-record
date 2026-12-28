// 모든 기록부를 분석일자 없이/있이 만들어 봄: 날짜 표시는 26. 10. 21. 꼴, 안 넣은 분석일자는 빈칸(예시 날짜·「00. 01. 00.」 아님)
// 인자 = 시험기록부.html [저장할 폴더]
const { chromium } = require('playwright'); const fs = require('fs'), path = require('path'), { pathToFileURL } = require('url');
(async () => {
  const b = await chromium.launch(), p = await b.newPage(), errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.addInitScript(() => { window.__LABFORM_TEST = true; }); await p.goto(pathToFileURL(path.resolve(process.argv[2])).href); await p.waitForTimeout(2500);
  let ok = 0, bad = 0; const chk = (c, l, d) => { if (c) ok++; else { bad++; console.log('  ✕ ' + l, d); } };
  for (const ana of ['', '2026-10-23']) {
    await p.evaluate(a => { Object.assign(info, { site: '가람산업(주)', stack: '#1', sample: '2026-10-21', receipt: '', hour: '', analysis: a }); saveInfo(); }, ana);
    for (const f of await p.evaluate(() => FILE_LIST.slice())) {
      const r = await p.evaluate(async f => {
        const out = await buildFile(f), u8 = out instanceof Blob ? new Uint8Array(await out.arrayBuffer()) : (out.bytes || out.data || out), wb = await JSZip.loadAsync(u8);
        const st = new DOMParser().parseFromString(await wb.file('xl/styles.xml').async('string'), 'text/xml'), fm = {}; for (const n of st.getElementsByTagName('numFmt')) fm[n.getAttribute('numFmtId')] = n.getAttribute('formatCode');
        const xf = [...st.getElementsByTagName('cellXfs')[0].children].map(x => fm[x.getAttribute('numFmtId')] || ''), cells = [], fmts = [];
        const book = new DOMParser().parseFromString(await wb.file('xl/workbook.xml').async('string'), 'text/xml'), rel = new DOMParser().parseFromString(await wb.file('xl/_rels/workbook.xml.rels').async('string'), 'text/xml'), R = {}; for (const x of rel.getElementsByTagName('Relationship')) R[x.getAttribute('Id')] = x.getAttribute('Target').replace(/^\/?(xl\/)?/, 'xl/');
        for (const s of book.getElementsByTagName('sheet')) { const sh = s.getAttribute('name'); const doc = new DOMParser().parseFromString(await wb.file(R[s.getAttribute('r:id')]).async('string'), 'text/xml');
          for (const c of doc.getElementsByTagName('c')) { const code = xf[+c.getAttribute('s')] || ''; if (!/^yy"\. "mm"\. "dd"\.";;$/.test(code)) { if (/yyyy\\?\.mm/.test(code)) fmts.push(sh + '!' + c.getAttribute('r')); continue; } const v = c.getElementsByTagName('v')[0]; cells.push([sh + '!' + c.getAttribute('r'), c.getAttribute('t') || 'n', v ? v.textContent : '']); } }
        let b64 = ''; for (let i = 0; i < u8.length; i += 32768) b64 += String.fromCharCode(...u8.subarray(i, i + 32768)); return { cells, fmts, b64: btoa(b64) }; }, f).catch(e => ({ err: String(e).slice(0, 200) }));
      if (r.err) { chk(false, f, r.err); continue; }
      if (process.argv[3] && !ana) fs.writeFileSync(path.join(process.argv[3], f), Buffer.from(r.b64, 'base64'));
      const n = r.cells.filter(c => c[1] === 'n' && c[2] !== ''), days = n.map(c => [c[0], Math.floor(+c[2])]);
      chk(!r.fmts.length, `${f}: 예전 날짜 꼴 남음`, r.fmts.slice(0, 5)); chk(!days.some(d => d[1] && d[1] < 30000), `${f}: 이상한 날짜`, days.filter(d => d[1] && d[1] < 30000).slice(0, 5));   // 0(빈칸을 따라가는 칸)은 표시 형식 ;; 로 안 보임
      chk(!days.some(d => [46477, 46478].includes(d[1])), `${f}: 양식의 예시 날짜(27. 03. 31.·27. 04. 01.) 남음`, days.filter(d => [46477, 46478].includes(d[1])).slice(0, 5));
      if (/먼지/.test(f)) chk(!days.some(d => /계산과정!(B8|E8)$/.test(d[0]) && d[1]), `${f}: 칭량 날짜 예시 남음`, days);
      chk(days.some(d => d[1] === 46316), `${f}: 채취일 26. 10. 21.`, days.slice(0, 5)); if (ana && !/SOx|총탄화수소/.test(f)) chk(days.some(d => d[1] === 46318), `${f}: 분석일자 26. 10. 23.`, days.slice(0, 5));
    }
  }
  chk(!errs.length, '오류', errs); console.log(`day_forms 통과 ${ok}, 실패 ${bad}`); await b.close(); process.exit(bad ? 1 : 0);
})();
