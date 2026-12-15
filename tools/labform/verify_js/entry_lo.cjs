// 값 넣기 시험 (v2.5 S1 시험 5·6): 값 넣기 화면에 넣고 내려받은 기록부 ↔ 화면 결과 ↔ 리브레오피스 다시 계산
//   node verify_js/entry_lo.cjs <시험기록부.html> <출력 폴더> [세트 수=40] [씨앗=1]
//   → <출력 폴더>/sets.json · <출력 폴더>/c<n>/<기록부>_<번호>.xlsx (내려받은 파일). 견주기는 python3 -I entry_lo.py <출력 폴더> <golden 폴더>
// 값 넣기가 켜진 기록부마다: 무작위 값 n세트(넷째마다 일부 칸만) + 경계 세트(산소 빈칸 30(12) · 산소 20.99 · 같은 무게 · 현장바탕 > 시료 ·
//   온도 빈칸 · 불검출 방법검출한계 = / +1 / −1 · 초과 허가배출기준 = / −1 / +1). 값은 모두 화면 칸에 쳐서 넣음 (page.fill → input 이벤트).
// 허가배출기준·방법검출한계는 기본정보·기준 수정 값 (window.__labTest.setInfo / setEdits). 값은 모두 합성 값.
const { chromium } = require('playwright'); const path = require('path'); const fs = require('fs'); const { pathToFileURL } = require('url');
const [html, out, nArg, seedArg] = process.argv.slice(2);
if (!html || !out) { console.error('쓰는 법: node verify_js/entry_lo.cjs <시험기록부.html> <출력 폴더> [세트 수] [씨앗]'); process.exit(2); }
const N = +(nArg || 40), CHUNK = 14;
let seed = +(seedArg || 1);
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const uni = (a, b, d) => (a + rnd() * (b - a)).toFixed(d);
const pick = a => a[Math.floor(rnd() * a.length)];
const INFO = { client: '견본기관', site: '견본산업(주)', stack: '#A-1', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21', tester: '', manager: '' };

(async () => {
  fs.mkdirSync(out, { recursive: true });
  const b = await chromium.launch(); const ctx = await b.newContext({ acceptDownloads: true, viewport: { width: 1280, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); }); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 });
  const ONLY = (process.env.ENTRY_ONLY || '').split('|').filter(Boolean);   // 일부 기록부만: ENTRY_ONLY='먼지|암모니아'
  const files = (await p.evaluate(() => Object.keys(window.__labTest.ENTRY).filter(f => window.__labTest.ENTRY[f].on))).filter(f => !ONLY.length || ONLY.some(o => f.includes(o)));
  const sets = []; let k = 0;
  for (const f of files) {
    const E = await p.evaluate(f => { const T = window.__labTest, E = T.ENTRY[f]; return { heavy: !!E.heavy, fields: E.fields, record: E.record || [], results: E.results, table: E.table || null,
      units: T.unitsOf(f).map(u => ({ c: u.c, k: u.fld.k, g: u.fld.g, pol: u.fld.pol, rec: u.rec, req: u.fld.req, zero: !!u.fld.zero, i: u.i, fc: u.fld.c })),
      rows: E.results.map(x => { const r = T.DATA.find(d => d.file === f && d.row === x.row); return { row: x.row, key: f + '|' + x.row, calc: r.calc, final: r.final, permit: !!(window.__labTest && r) }; }) }; }, f);
    console.error('기록부', f);
    const tag = f.replace(/^시험기록부_/, '').replace(/\.xls[xm]$/, '').replace(/[^0-9A-Za-z가-힣]+/g, '');
    // 표의 「채취 후」 칸 → 같은 묶음 「채취 전」 칸 (무게 짝)
    const pairOf = {}; if (E.table) E.table.cols.forEach((col, ci) => { const pr = E.table.cols[ci - 1]; if (pr && /후/.test(col.lab) && /전/.test(pr.lab) && pr.grp === col.grp) col.cells.forEach((c, i) => { pairOf[c] = { before: pr.cells[i], blank: /바탕/.test(col.grp || '') }; }); });
    const isBefore = new Set(Object.values(pairOf).map(x => x.before));
    const typable = E.units.filter(u => u.g !== 'name' && u.pol !== 'constant' && u.pol !== 'batch');
    const gen = (o = {}) => {   // 칸 → 친 글자
      const v = {}, sub = o.subset ? 0.6 : 1;
      for (const u of typable) {
        if (pairOf[u.c]) continue;
        if (rnd() > sub) continue;
        switch (u.k) {
          case 'volM3': v[u.c] = uni(0.3, 2, 4); break; case 'volL': v[u.c] = uni(10, 120, 2); break;
          case 'temp': v[u.c] = uni(5, 160, 1); break; case 'baro': v[u.c] = uni(742, 775, 1); break;
          case 'dH': v[u.c] = uni(5, 60, 1); break; case 'gauge': v[u.c] = uni(-20, 20, 1); break;
          case 'o2': v[u.c] = rnd() < 0.15 ? '' : uni(2, 20, 1); break;
          case 'weight': v[u.c] = uni(0.3, 0.7, 4); break;
          case 'x': v[u.c] = rnd() < 0.2 ? uni(0, 2, 2) : uni(0, 300, 1); break;
          default: v[u.c] = uni(0, 100, 2);
        }
      }
      const o2s = typable.filter(u => u.k === 'o2' && !u.rec).map(u => u.c); if (o2s.length > 1 && rnd() < 0.5) for (const c of o2s) v[c] = v[o2s[0]] ?? '';   // 실측산소 모두 같게 (보낼 산소 있음)
      for (const [c, pr] of Object.entries(pairOf)) { if (!(pr.before in v)) continue; if (o.subset && rnd() > sub) continue; const d = pr.blank ? +uni(0, 0.0004, 4) : +uni(0.0005, 0.02, 4); v[c] = (+v[pr.before] + d).toFixed(4); }
      return v;
    };
    const permits = () => Object.fromEntries(E.rows.map(r => [r.key, pick(['', String(Math.round(+uni(5, 300, 0))), `${Math.round(+uni(5, 300, 0))}(${pick([4, 6, 12])})`])]));
    async function run(name, vals, opt = {}) {
      const res = await p.evaluate(async ({ f, info, permit, edits }) => {
        const T = window.__labTest; T.setEdits(edits || {}); T.setInfo(Object.assign({}, info, { permit: permit || {} })); T.setEntry({ v: 1, job: null, samp: {}, sug: {}, wb: {} });
        await T.loadTpl(f); location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; T.render(); return true;
      }, { f, info: INFO, permit: opt.permit, edits: opt.edits });
      await p.waitForSelector('.entry [data-ec]'); await p.$$eval('.entry details', d => d.forEach(x => { x.open = true; }));   // 기록용 칸도 화면에서
      const cells = Object.keys(vals); for (const c of cells) await p.fill(`[data-ec="${c}"]`, String(vals[c]));
      if (cells.length) await p.press(`[data-ec="${cells[cells.length - 1]}"]`, 'Tab');
      if (E.heavy) { await p.waitForTimeout(300); await p.click('#entCalc'); }   // 무거운 기록부: 「결과 계산」 단추로만
      await p.waitForFunction(f => { const T = window.__labTest; return T.calcOf(f) && !document.querySelector('#entRes .rcol-h .hint') && document.querySelectorAll('#entRes .rcard').length; }, f, { timeout: E.heavy ? 240000 : 60000 });
      const scr = await p.evaluate(f => { const T = window.__labTest, c = T.calcOf(f); return { rows: c.rows.map(r => ({ row: r.row, st: r.st, d: r.d, calc: r.calc, calcO2: r.calcO2, final: r.final,
        shown: (document.querySelector(`#entRes .rcard[data-row="${r.row}"] .rc-v`) || {}).textContent || '' })), writes: T.entryWrites(f), info: T.infoWrites(f) }; }, f);
      const dir = 'c' + Math.floor(k / CHUNK), fn = `${tag}_${String(k).padStart(3, '0')}${f.slice(f.lastIndexOf('.'))}`; fs.mkdirSync(path.join(out, dir), { recursive: true });
      const [dl] = await Promise.all([p.waitForEvent('download', { timeout: 120000 }), p.click('.fhead [data-dl]')]);
      await dl.saveAs(path.join(out, dir, fn));
      sets.push({ k, name, file: f, path: path.join(dir, fn), typed: vals, permit: opt.permit || {}, edits: opt.edits || {}, screen: scr.rows, writes: scr.writes, infoCells: Object.entries(scr.info).flatMap(([sh, l]) => l.map(x => sh + '!' + x[0])),
        results: E.results, units: E.units.map(u => ({ c: u.c, g: u.g, pol: u.pol, rec: u.rec })) });
      k++; return scr;
    }
    for (let i = 0; i < N; i++) await run(i % 4 === 3 ? 'random-subset' : 'random', gen({ subset: i % 4 === 3 }), { permit: permits() });
    // 경계 세트
    const base = gen(), o2c = typable.filter(u => u.k === 'o2' && !u.rec).map(u => u.c);
    const p30 = Object.fromEntries(E.rows.map(r => [r.key, '30(12)']));
    if (o2c.length) { const v = { ...base }; for (const c of o2c) v[c] = ''; await run('o2-blank-30(12)', v, { permit: p30 }); }
    if (o2c.length) { const v = { ...base }; for (const c of o2c) v[c] = '20.99'; await run('o2-20.99', v, { permit: p30 }); }
    if (Object.keys(pairOf).length) {
      const v = { ...base }; for (const [c, pr] of Object.entries(pairOf)) if (!pr.blank) v[c] = v[pr.before]; await run('equal-weights', v);
      const w = { ...base }; for (const [c, pr] of Object.entries(pairOf)) w[c] = (+w[pr.before] + (pr.blank ? 0.0150 : 0.0010)).toFixed(4); await run('blank>sample', w);
    } else { const v = { ...base }; const xs = typable.filter(u => u.k === 'x').map(u => u.c); for (const c of xs) v[c] = v[xs[0]]; await run('equal-values', v); }
    { const v = { ...base }; const t = typable.filter(u => u.k === 'temp' || (u.k === 'baro' && u.rec)).map(u => u.c); for (const c of t) v[c] = ''; await run('temp-blank', v); }
    // 불검출·초과 경계: 같은 값으로 한 번 계산해 계산값·최종값을 읽고 그 둘레로
    const ref = await run('ref', base);
    const decs = v => { const s = String(v); return s.includes('.') ? s.split('.')[1].length : 0; };
    const unitOf = d => Math.pow(10, -Number(d));
    const fx = (x, d) => (Math.round(x * Math.pow(10, d)) / Math.pow(10, d)).toFixed(d);
    const J = await p.evaluate(({ f, rows }) => Object.fromEntries(rows.map(s => [s.row, typeof s.calc === 'number' ? window.__labTest.judgeAt(f, s.row, s.calc) : null])), { f, rows: ref.rows });   // 판정 값 (계산 자릿수 버림 → 판정 자릿수 4사5입)
    const ndEdits = dlt => Object.fromEntries(E.rows.map(r => { const j = J[r.row] || { jd: 0, vj: 0 }; return [r.key, { mdl: fx(Math.max(0, j.vj + dlt * unitOf(j.jd)), j.jd) }]; }));   // 방법검출한계 = 판정 값 · +1 · −1 (판정 자릿수 한 단위)
    for (const [nm, dlt] of [['nd-mdl=calc', 0], ['nd-mdl+1', 1], ['nd-mdl-1', -1]]) await run(nm, base, { edits: ndEdits(dlt) });
    const pEdge = dlt => Object.fromEntries(E.rows.map(r => { const s = ref.rows.find(y => y.row === r.row); const F = typeof s.final === 'number' ? s.final : 0; const d = Math.max(Number(r.final), decs(F)); return [r.key, fx(Math.max(0, F + dlt * unitOf(Number(r.final))), d)]; }));
    for (const [nm, dlt] of [['over-limit=final', 0], ['over-limit-1', -1], ['over-limit+1', 1]]) await run(nm, base, { permit: pEdge(dlt) });
  }
  fs.writeFileSync(path.join(out, 'sets.json'), JSON.stringify({ files, sets, errors: errs }, null, 1));
  console.log(`세트 ${sets.length} (기록부 ${files.length}) · 콘솔 오류 ${errs.length}${errs.length ? ': ' + [...new Set(errs)].slice(0, 5).join(' | ') : ''}`);
  await b.close();
  process.exit(errs.length ? 1 : 0);
})().catch(e => { console.error('시험 중단:', e); process.exit(2); });
