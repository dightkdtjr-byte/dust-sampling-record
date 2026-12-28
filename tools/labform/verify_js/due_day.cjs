// 시험검사기간의 마지막 날: 모든 기록부가 성적서 발급기한과 같은 셈(인수일부터·13시 전이면 하루 덜·주말과 공휴일 빼고), 물질 시트는 요약 시트와 같음
// 인자 = 시험기록부.html 성적서.html [저장할 폴더]
const { chromium } = require('playwright'); const fs = require('fs'), path = require('path'), { pathToFileURL } = require('url');
(async () => {
  const src = fs.readFileSync(process.argv[3], 'utf8'), list = [...src.slice(src.indexOf('const DEFAULT_HOLIDAY_LIST'), src.indexOf('const DEFAULT_HOLIDAYS =')).matchAll(/\['(\d{4}-\d\d-\d\d)'/g)].map(m => m[1]);
  const b = await chromium.launch(); let ok = 0, bad = 0; const DAYN = {}; const chk = (c, l, d) => { if (c) ok++; else { bad++; console.log('  ✕ ' + l, JSON.stringify(d)); } };
  const ser = d => Math.round((Date.parse(d + 'T00:00:00Z') - Date.UTC(1899, 11, 30)) / 864e5);
  const due = (from, n, hol, am) => { let d = ser(from) - (am ? 1 : 0); while (n > 0) { d++; const w = d % 7; if (w !== 0 && w !== 1 && !hol.includes(d)) n--; } return d; };
  const cases = [['개천절·한글날', '2026-10-02', '', '', list], ['추석, 인수일 다음 날 오전', '2026-09-21', '2026-09-22', '10', list], ['토요일 오전 인수', '2026-10-16', '2026-10-17', '10', list], ['설정에서 더한 공휴일', '2026-11-02', '2026-11-03', '17', list.concat('2026-11-05')]];
  await Promise.all(cases.map(async ([nm, sample, receipt, hour, hol], ci) => {
    const p = await (await b.newContext()).newPage(); await p.addInitScript(l => { window.__LABFORM_TEST = true; if (l) localStorage.setItem('lv-holidays', JSON.stringify(l)); }, ci === 3 ? hol : null);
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
        const m = /WORKDAY\((\w+)-IF\((\w+)<13,1,0\),(\w+),/.exec(w[1][1]), n = C[m[3]][0], h = C[m[2]][0], want = due(receipt || sample, n, hol.map(ser), h < 13); if (main === null) { main = w[1][0]; DAYN[f.replace(/^시험기록부_|\.xls[xm]$/g, '')] = n; }
        chk(m[1] === 'D6' && C.D6[0] === ser(receipt || sample) && h === +(hour || 17) && w[1][0] === want, `${nm} ${f} ${sh}`, [m[1], C.D6[0], n, h, w[1][0], want]); }
    } await p.context().close(); }));
  // 기록부에 적힌 일수 = 성적서 물질목록의 일수, 쉬는 날 오전 인수는 오후 인수와 같음, 저장돼 있던 이황화메틸 9일은 4일로
  const p = await b.newPage(); await p.goto(pathToFileURL(path.resolve(process.argv[3])).href); await p.waitForTimeout(2000);
  const g = await p.evaluate(() => { const d = {}; for (const m of SGS.DEFAULT_MASTER) d[m.id] = m.testDays; const dl = (s, a) => SGS.computeDeadlines({ pages: [{ id: 'a', sampleDate: s, afternoon: a }], items: [{ pageId: 'a', masterId: 'dmds' }] }, SGS.DEFAULT_MASTER, {}).deadline;
    return { d, sat: [dl('2026-10-17', false), dl('2026-10-17', true)], fri: [dl('2026-10-16', false), dl('2026-10-16', true)], old: SGS.applyFieldMeasure([{ id: 'dmds', testDays: 9, testDaysBasis: '준용(휘발성유기화합물)' }, { id: 'dmds', testDays: 9, testDaysUser: true, testDaysBasis: '준용(휘발성유기화합물)' }]).map(m => m.testDays) }; });
  // 공휴일 목록 = 「관공서의 공휴일에 관한 규정」 제3조로 센 대체공휴일 (2026~2030)
  { const H = await p.evaluate(() => SGS.DEFAULT_HOLIDAY_LIST), own = H.filter(h => h[0] >= '2026-05-01' && !/^대체/.test(h[1])), all = new Set(own.map(h => h[0])), sub = new Set(), wd = s => new Date(s + 'T00:00:00Z').getUTCDay(), nx = s => new Date(Date.parse(s + 'T00:00:00Z') + 864e5).toISOString().slice(0, 10);
    for (const [day, nm] of own) { const w = wd(day), six = /삼일절|제헌절|광복절|개천절|한글날|부처님|노동절|어린이날|성탄절/.test(nm) && !/추석/.test(nm), moon = /설날|추석/.test(nm);
      if ((six && (w === 0 || w === 6)) || (moon && w === 0) || (/·/.test(nm) && w !== 0 && w !== 6)) { let x = nx(day); while (all.has(x) || sub.has(x) || wd(x) === 0 || wd(x) === 6) x = nx(x); sub.add(x); } }
    const have = H.filter(h => h[0] >= '2026-05-01' && /^대체/.test(h[1])).map(h => h[0]); chk([...sub].sort().join() === have.sort().join(), '대체공휴일 목록이 규정과 같음', [[...sub].sort(), have]);
    const o = await p.evaluate(() => { const l = SGS.DEFAULT_HOLIDAY_LIST.map(h => h[0]).filter(d => d !== '2027-05-03' && d !== '2027-07-19' && d < '2029'); window.__n = SGS.effectiveHolidays(l).length === SGS.DEFAULT_HOLIDAY_LIST.length; return [SGS.effectiveHolidays(l.concat('2027-11-11')).filter(d => /2027-(05-03|07-19|11-11)/.test(d)), SGS.effectiveHolidays(['2027-01-01']), window.__n]; });
    chk(o[0].join() === '2027-05-03,2027-07-19,2027-11-11' && o[1].join() === '2027-01-01' && o[2], '저장해 둔 목록에도 빠진 두 날과 2029·2030년을 더함', o); }
  const ID = { CS2: 'cs2', PAHs: 'bap', VOCs: 'benzene', 먼지: 'dust', 브로민화합물: 'br', 비소화합물: 'as', 사이안화수소: 'hcn', 수은화합물: 'hg', 아세트알데하이드: 'acetaldehyde', 암모니아: 'nh3', 염화수소: 'hcl', 이황화메틸: 'dmds', 중금속: 'cd', 페놀화합물: 'phenol', 폼알데하이드: 'hcho', 플루오린화합물: 'f', 황화수소: 'h2s' };
  for (const [k, id] of Object.entries(ID)) chk(DAYN[k] === +g.d[id], `${k}: 기록부 ${DAYN[k]}일 = 성적서 ${g.d[id]}일`, id);
  chk(g.sat.join() === '2026-10-26,2026-10-26' && g.fri.join() === '2026-10-23,2026-10-26', '성적서: 토요일은 오전·오후 인수가 같고, 평일 오전은 하루 빠름', [g.sat, g.fri]); chk(g.old.join() === '4,9', '저장돼 있던 9일 → 4일 (직접 고친 값은 그대로)', g.old);
  console.log(`due_day 통과 ${ok}, 실패 ${bad}`); await b.close(); process.exit(bad ? 1 : 0);
})();
