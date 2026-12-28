// 기기 자료가 불검출(n.a.·ND·-·빈칸·0·음수·<0.01)이면 결과는 「불검출」, 시료 줄이 없으면 「기기 자료 확인」. 한 물질의 문제로 다른 물질을 막지 않음
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'), path = require('path');
(async () => { const b = await chromium.launch(), p = await b.newPage(); let ok = 0, bad = 0; const chk = (c, m, d) => { if (c) ok++; else { bad++; console.log('  ✕', m, d || ''); } };
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 90000 });
  const files = (await p.evaluate(() => FILE_LIST.filter(f => rawSlots(f).length && !/총탄화수소/.test(f)))).filter(f => !process.argv[3] || new RegExp(process.argv[3]).test(f));
  for (const f of files) {
    const out = await p.evaluate(async f => { const T = window.__labTest, out = []; await T.loadTpl(f);
      const vals = {}, dflt = { temp: '20', baro: '760', dH: '30', gauge: '0', volM3: '1', volL: '20' }, isS = r => r.some(v => typeof v === 'string' && /#[A-Z]?\d|^FB|RON-/.test(v) && !/STD|MBS|QC/i.test(v));
      for (const u of T.unitsOf(f)) { if (u.fld.g !== 'samp' || u.rec) continue; const i = u.c.lastIndexOf('!'), S = T.tplSheet(f, u.c.slice(0, i)), x = S && S.get(u.c.slice(i + 1)); if (x && typeof x.v === 'number') vals[u.c] = String(x.v); }
      const start = () => T.setEntry({ v: 1, job: { id: 'J', at: '', site: '', stack: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, date: null, vals: {}, gone: {}, pick: {}, ok: { batch: null }, sent: null, dl: null, at: '' } } }) || Object.entries(vals).forEach(([c, v]) => entSet(f, c, v, 't'));
      for (const k of Object.keys(vals)) delete vals[k]; start(); for (const m of issuesOf(f).filter(isMiss)) vals[m.u.c] = /산소/.test(m.u.lab) ? '10' : dflt[m.u.fld.k] || '20';
      const grid = R => { const S = T.tplSheet(f, R.sheet), c0 = T.colNo(R.anchor), r0 = +R.anchor.match(/\d+$/)[0], g = []; for (const [r, m] of S.rows()) { if (r < r0 || r >= r0 + R.max[0]) continue; for (const [c, x] of m) { if (c < c0 || c >= c0 + R.max[1]) continue; (g[r - r0] = g[r - r0] || [])[c - c0] = x.t === 'e' ? '' : x.v; } } return Array.from(g, r => Array.from(r || [], v => v ?? '')); };
      const run = async (lab, mut) => { start(); for (const R of rawSlots(f)) { if (R.slot === '검정곡선') continue; const g = mut(grid(R), R); if (g) await rawSet(f, R.slot, { grid: g, name: 't', from: 'file' }); }
        const c = await T.calcNow(f); out.push([lab, c.rows.map(r => [r.st, r.d, r.why])]); };
      // 시료 줄의 결과 값 칸만: 이름 뒤 숫자·n.a. 칸 (내부표준 시트는 그대로)
      const nd = t => (g, R) => /^d12-Benzo\(a\)/.test(R.slot) ? g : /^d1/.test(R.slot) ? null : g.map(r => { if (!isS(r)) return r; const k = r.findIndex(v => typeof v === 'string' && /#[A-Z]?\d|^FB|RON-/.test(v)); return r.map((v, i) => i > k && (typeof v === 'number' || v === 'n.a.') ? t : i > k && /이황화탄소/.test(R.slot) && i === 4 ? t : v); });
      for (const t of ['n.a.', 'ND', 'N.D.', '불검출', '-', '', '<0.01', '<LOD', 0, -0.01]) await run('nd ' + JSON.stringify(t), nd(t));
      await run('none', (g, R) => /^d12-Benzo\(a\)/.test(R.slot) ? g : /^d1/.test(R.slot) ? null : g.map(r => isS(r) ? r.map(() => '') : r));   // 시료·현장바탕 줄이 없음
      if (rawSlots(f).length > 6 && !/PAH/.test(f)) await run('one', (g, R) => R.slot === 'Benzene' ? g.map(r => isS(r) ? r.map(() => '') : r) : nd('ND')(g, R));
      return out; }, f);
    for (const [lab, rows] of out) { const s = rows.map(r => r.join('|')).slice(0, 7);
      if (lab === 'one') chk(rows[0][0] === 'raw' && rows.slice(1).every(r => r[0] === 'nd'), `${f}: 벤젠 자료만 없으면 벤젠만 막음`, s);
      else if (lab === 'none') chk(rows.every(r => r[0] === 'raw' || r[0] === 'empty'), `${f}: 시료 줄이 없으면 불검출로 하지 않음`, s);
      else if (lab === 'nd ""') chk(rows.every(r => r[0] === 'nd' || r[0] === 'empty'), `${f}: 값 칸이 빈칸`, s);
      else chk(rows.every(r => r[0] === 'nd' && r[1] === '불검출'), `${f}: ${lab} → 불검출`, s); }
  }
  console.log(`nd_raw 통과 ${ok}, 실패 ${bad}`); await b.close(); process.exit(bad ? 1 : 0); })();
