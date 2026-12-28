// 시험검사기간의 마지막 날: 모든 기록부가 성적서 발급기한과 같은 셈(인수일부터·13시 전이면 하루 덜·주말과 공휴일 빼고), 물질 시트는 요약 시트와 같음
// 인자 = 시험기록부.html 성적서.html [저장할 폴더]
const { chromium } = require('playwright'); const fs = require('fs'), path = require('path'), { pathToFileURL } = require('url');
(async () => {
  const src = fs.readFileSync(process.argv[3], 'utf8'), list = [...src.slice(src.indexOf('const DEFAULT_HOLIDAY_LIST'), src.indexOf('const DEFAULT_HOLIDAYS =')).matchAll(/\['(\d{4}-\d\d-\d\d)'/g)].map(m => m[1]);
  const b = await chromium.launch(); let ok = 0, bad = 0; const chk = (c, l, d) => { if (c) ok++; else { bad++; console.log('  ✕ ' + l, JSON.stringify(d)); } };
  const ser = d => Math.round((Date.parse(d + 'T00:00:00Z') - Date.UTC(1899, 11, 30)) / 864e5);
  const due = (from, n, hol) => { let d = ser(from); while (n > 0) { d++; const w = d % 7; if (w !== 0 && w !== 1 && !hol.includes(d)) n--; } return d; };
  const cases = [['개천절·한글날', '2026-10-02', '', '', list], ['추석, 인수일 다음 날 오전', '2026-09-21', '2026-09-22', '10', list], ['설정에서 더한 공휴일', '2026-11-02', '2026-11-03', '17', list.concat('2026-11-05')]];
  await Promise.all(cases.map(async ([nm, sample, receipt, hour, hol], ci) => {
    const p = await (await b.newContext()).newPage(); await p.addInitScript(l => { window.__LABFORM_TEST = true; if (l) localStorage.setItem('lv-holidays', JSON.stringify(l)); }, ci === 2 ? hol : null);
    await p.goto(pathToFileURL(path.resolve(process.argv[2])).href); await p.waitForTimeout(2500);
    await p.evaluate(a => { Object.assign(info, { site: '가람산업(주)', stack: '#1', sample: a[0], receipt: a[1], hour: a[2], analysis: '' }); saveInfo(); }, [sample, receipt, hour]);
    for (const f of await p.evaluate(() => FILE_LIST.slice())) {
      const r = await p.evaluate(async f => { const u8 = await buildFile(f), z = await JSZip.loadAsync(u8), P = s => new DOMParser().parseFromString(s, 'text/xml'), T = n => z.file(n).async('string');
        const rel = {}; for (const x of P(await T('xl/_rels/workbook.xml.rels')).getElementsByTagName('Relationship')) rel[x.getAttribute('Id')] = x.getAttribute('Target').replace(/^\/?(xl\/)?/, 'xl/'); const out = [];
        for (const s of P(await T('xl/workbook.xml')).getElementsByTagName('sheet')) { const C = {}; for (const c of P(await T(rel[s.getAttribute('r:id')])).getElementsByTagName('c')) { const a = c.getAttribute('r'); if (/^[A-N][67]$/.test(a)) { const v = c.getElementsByTagName('v')[0], fx = c.getElementsByTagName('f')[0]; C[a] = [v ? +v.textContent : null, fx ? fx.textContent : '']; } } out.push([s.getAttribute('name'), C]); }
        let t = ''; for (let i = 0; i < u8.length; i += 32768) t += String.fromCharCode(...u8.subarray(i, i + 32768)); return { out, b64: btoa(t) }; }, f);
      if (process.argv[4]) fs.writeFileSync(path.join(process.argv[4], ci + '_' + f), Buffer.from(r.b64, 'base64'));
      let main = null;
      for (const [sh, C] of r.out) { const w = Object.entries(C).find(([, v]) => /WORKDAY\(/.test(v[1])); if (!w) { if (/중금속/.test(f) && C.J7 && main !== null && /화합물$/.test(sh)) { chk(C.J7[0] === main && C.I7[0] === 6, `${nm} ${f} ${sh}: 요약 시트와 같음`, [C.I7, C.J7, main]); } continue; }
        const m = /WORKDAY\((\w+),IF\((\w+)<13,\((\w+)-1\)/.exec(w[1][1]), n = C[m[3]][0], h = C[m[2]][0], want = due(receipt || sample, h < 13 ? n - 1 : n, hol.map(ser)); if (main === null) main = w[1][0];
        chk(m[1] === 'D6' && C.D6[0] === ser(receipt || sample) && h === +(hour || 17) && w[1][0] === want, `${nm} ${f} ${sh}`, [m[1], C.D6[0], n, h, w[1][0], want]); }
    } await p.context().close(); }));
  console.log(`due_day 통과 ${ok}, 실패 ${bad}`); await b.close(); process.exit(bad ? 1 : 0);
})();
