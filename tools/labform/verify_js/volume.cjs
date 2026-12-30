// 부피·분취량 칸이 마지막 결과까지 가는지: 「시료 용액의 최종 부피」「분취량」 같은 칸을 2배로 바꾸면 최종 계산값이 달라짐 (이름이 「기록용」인 칸은 빼고)
//   바탕 부피는 따로 넣지 않으면 시료를 따라감 · 희석배수 10배인 값이 성적서로 보내는 값에서도 10배
//   node verify_js/volume.cjs <LABVAULT.html>   (이름은 모두 지어낸 것)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('volume'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const list = await f.evaluate(() => Object.keys(ENTRY).filter(n => unitsOf(n).some(u => !u.rec && u.fld.g === 'ana' && u.fld.k === 'volmL')));
  R.chk(list.length >= 6, '부피·분취량 칸이 있는 기록부', list.length);
  const all = await f.evaluate(async list => { const out = {}, sp = c => { const i = c.lastIndexOf('!'); return [c.slice(0, i), c.slice(i + 1)]; };
    const V = { CS2: ['시험기록부-이황화탄소', { BJ21: '정상', D32: 900, D33: 950, D34: 1000, D35: 3200, D36: 3300, D37: 3400 }], 이황화메틸: ['시험기록부-이황화메틸', { BJ21: '정상', E32: 9, E33: 10, E34: 11, E35: 32, E36: 33, E37: 34 }], 중금속: ['계산과정', Object.fromEntries([...'CDEFGHI'].flatMap(c => [[c + 6, 1], [c + 7, 1.1], [c + 8, 1.2], [c + 11, 3], [c + 12, 4], [c + 13, 5]]))] }, ion = ['계산과정', { C36: 0, C37: 0, C38: 0, B8: 1, B9: 1.1, B10: 1.2, B11: 3, B12: 4, B13: 5 }]; for (const k of ['브로민', '염화수소', '플루오린']) V[k] = ion;
    for (const n of list) { newJob(true); const E = ENTRY[n], key = Object.keys(V).find(k => n.includes(k)), U = unitsOf(n).filter(u => !u.rec && u.fld.g === 'ana' && u.fld.k === 'volmL');
      const z0 = await JSZip.loadAsync(b64u8(FILES[n])), put = async (z, sh, c, v) => { const q = await sheetPath(z, sh); z.file(q, setCell(await z.file(q).async('string'), c, v)); };
      for (const u of unitsOf(n)) if (u.fld.g === 'ana' && !u.rec && ['x', 'blank'].includes(u.fld.k)) await put(z0, ...sp(u.c), /용액의 양/.test(u.lab) ? 5 : u.fld.k === 'blank' || /바탕|공시험/.test(u.lab) ? 1 : 3 + u.i / 4);
      if (key) for (const [c, v] of Object.entries(V[key][1])) await put(z0, V[key][0], c, v); for (const u of U) if (!(parseNum(String(unitVal(n, u).v ?? '')).n > 0)) await put(z0, ...sp(u.c), 50); const bytes = await z0.generateAsync({ type: 'uint8array', compression: 'STORE' });
      const run = async w => { const z = await JSZip.loadAsync(bytes); await applyEntry(z, n, w); const k = E.results.map(q => { const [s, c] = sp(q.calc); return `'${s}'!${c}`; }); return Object.values((await LabRecalc.computeCells(z, { cells: k, compat: 'excel', write: false, today: new Date() })).values); };
      const base = await run([]); out[n] = []; for (const u of U) { const v0 = parseNum(String(unitVal(n, u).v ?? '')).n; const v = v0 > 0 ? v0 * 2 : 100, r = await run([[...sp(u.c), v, false]]), q = r.map((x, i) => typeof x === 'number' && typeof base[i] === 'number' && base[i] ? x / base[i] : null).filter(x => x !== null); out[n].push([u.lab, u.c, v0, v, q.length ? Math.min(...q) : null, q.length ? Math.max(...q) : null, base[0]]); } }
    return out; }, list);
  for (const [n, L] of Object.entries(all)) { const dead = L.filter(x => !/기록용/.test(x[0]) && !(x[4] !== null && (Math.abs(x[4] - 1) > .005 || Math.abs(x[5] - 1) > .005))); R.chk(!dead.length, `${n.replace(/^시험기록부_|\.xls[xm]$/g, '')}: 부피·분취량 ${L.length}칸이 결과를 바꿈`, dead.length ? dead : L.map(x => x[0] + ' ' + (+x[5]).toFixed(3)).join(' | ')); }
  // 희석배수 10배 → 성적서로 보내는 값도 10배
  await T.make(p, f, {}); const nm = await f.evaluate(() => { const n = rdFilesSafe().find(x => /암모니아/.test(x)), SV = { baro: 760, gauge: 10, temp: 20, volL: 20, o2: 10 }; for (const u of unitsOf(n)) { if (u.rec) continue; const v = u.fld.g === 'samp' ? SV[u.fld.k] : u.fld.g === 'ana' && /분취/.test(u.lab) ? 10 : u.fld.k === 'blank' || /바탕/.test(u.lab) && u.fld.k === 'x' ? .1 : u.fld.k === 'x' ? 1 + u.i / 10 : null; if (v !== null && v !== undefined) entSet(n, u.c, String(v)); } wbOf(n).on = true; saveEntry(); render(); return n; });
  const sent = () => f.evaluate(async n => { delete CALC[n]; await calcNow(n); const b = window.__lvBatch(); return { v: ((b && b.items) || []).filter(x => /암모니아/.test(x.item)).map(x => +x.value), why: sendRows().filter(r => r.f === n).map(r => [r.ok, r.why || '']), red: issuesOf(n).filter(x => !x.u.rec && x.chk.lv === 'red').slice(0, 6).map(x => [x.u.c, x.u.lab, x.chk.msg]) }; }, nm);
  const a = await sent(); await f.evaluate(n => { for (const u of unitsOf(n)) if (u.fld.k === 'dil' && !leadOf(u) && !isBl(u)) entSet(n, u.c, '10'); }, nm); const b = await sent();
  R.chk(a.v.length > 0 && a.v.length === b.v.length && a.v.every((x, i) => x > 0 && Math.abs(b.v[i] / x - 10) < .1), '성적서로 보내는 값: 희석배수 10 → 10배', { a, b });
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '시험 멈춤', String(e.stack || e).slice(0, 700)); } await T.close(); process.exit(R.done()); })();
