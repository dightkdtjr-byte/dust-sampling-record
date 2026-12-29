// 희석배수가 마지막 결과까지 가는지: 희석배수 칸이 있는 모든 기록부에서 1 → 2 로 바꾸면 최종 계산값이 달라짐 (엑셀 식 그대로 계산)
//   중금속은 시료와 바탕에 같이 곱함: C = (a − b)×f×100/Vs. 프로그램 입력칸(ENTRY)으로 넣어도 같음 · 비면 1
//   node verify_js/dilution.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('dilution'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const names = await f.evaluate(() => Object.keys(ENTRY).filter(n => ENTRY[n].fields.some(x => x.k === 'dil')));
  R.chk(names.length >= 12 && names.some(n => /중금속/.test(n)), '희석배수 칸이 있는 기록부', names.length);
  for (const n of names) {
    const r = await f.evaluate(async n => { const E = ENTRY[n], cells = c => { const i = c.lastIndexOf('!'), sh = c.slice(0, i), [a, b] = c.slice(i + 1).split(':'), A = /([A-Z]+)(\d+)/.exec(a), B = /([A-Z]+)(\d+)/.exec(b || a), out = [], num = s => [...s].reduce((q, ch) => q * 26 + ch.charCodeAt(0) - 64, 0), col = k => { let s = ''; while (k) { s = String.fromCharCode(65 + (k - 1) % 26) + s; k = Math.floor((k - 1) / 26); } return s; };
        for (let r = +A[2]; r <= +B[2]; r++) for (let c = num(A[1]); c <= num(B[1]); c++) out.push([sh, col(c) + r]); return out; };
      const run = async d => { const z = await JSZip.loadAsync(Uint8Array.from(atob(FILES[n]), c => c.charCodeAt(0))), put = async (sh, c, v) => { const q = await sheetPath(z, sh); z.file(q, setCell(await z.file(q).async('string'), c, v)); };
        // 기기 자료 대신 시료·바탕 농도를 바로 넣음 (기기 자료 상태는 정상으로)
        const V = { CS2: ['시험기록부-이황화탄소', { BJ21: '정상', D32: 0.1, D33: 0.1, D34: 0.1, D35: 3200, D36: 3200, D37: 3200 }], 이황화메틸: ['시험기록부-이황화메틸', { BJ21: '정상', E32: 0.1, E33: 0.1, E34: 0.1, E35: 32, E36: 32, E37: 32 }], 브로민: ['계산과정', { C36: 0, C37: 0, C38: 0, B8: 0.01, B9: 0.01, B10: 0.01, B11: 3, B12: 3, B13: 3 }],
          중금속: ['계산과정', Object.fromEntries([...'CDEFGHI'].flatMap(c => [[c + 6, 0.01], [c + 7, 0.01], [c + 8, 0.01], [c + 11, 3], [c + 12, 3], [c + 13, 3]]))] }, key = Object.keys(V).find(k => n.includes(k));
        if (key) for (const [c, v] of Object.entries(V[key][1])) await put(V[key][0], c, v);
        for (const x of E.fields) if (x.k === 'dil') { const inj = x.inj; for (const [sh, c] of cells(x.c)) await put(sh, c, inj ? 200 / d : d); }
          else if (x.g === 'ana' && x.k === 'x') { const L = cells(x.c); for (let i = 0; i < L.length; i++) await put(L[i][0], L[i][1], /분취|주입/.test(x.lab) ? 20 : /바탕|공시험/.test(x.lab) ? 0.1 : 2 + i / 50); }
        if (/VOCs/.test(n)) for (const s of [...new Set(E.results.map(r => r.tab))]) for (const r of [53, 56, 59]) for (let k = 0; k < 3; k++) await put(s, 'L' + (r + k), 4);
        await LabRecalc.recalcWorkbookCaches(z, { compat: 'excel', write: true, today: new Date() }); const B = await readBook(await z.generateAsync({ type: 'uint8array' })), at = c => { const i = c.lastIndexOf('!'), t = B.sheets[c.slice(0, i)].get(c.slice(i + 1)); return t ? t.v : null; };
        return E.results.map(q => [q.tab, at(q.calc)]); };
      const a = await run(1), b = await run(2); return a.map((x, i) => [x[0], x[1], b[i][1]]); }, n);
    const seen = r.filter(x => typeof x[1] === 'number' && x[1] > 0), t = n.replace(/^시험기록부_|\.xls[xm]$/g, '');
    R.chk(seen.length > 0 && seen.every(x => { const q = x[2] / x[1]; return q > 1.9 && q < 2.4; }), `${t}: 희석배수 2배 → 결과 약 2배`, r);
  }
  // 화면에서 시료 첫 칸에만 10 → 나머지 반복이 따라가 결과 10배 (예전: (10+1+1)/3 = 4배) · 내려받은 엑셀을 다시 올려도 같음
  for (const n of names) { const t = n.replace(/^시험기록부_|\.xls[xm]$/g, '');
    const c = await f.evaluate(n => { newJob(true); info.site = '가람산업(주)'; info.sample = '2026-12-10'; location.hash = '#f=' + encodeURIComponent(n) + '&t=in'; return unitsOf(n).filter(u => u.fld.k === 'dil' && !leadOf(u) && !/바탕/.test(u.lab)).map(u => u.c); }, n);
    await f.waitForFunction(n => { const b = document.querySelector('.entry'); return b && b.dataset.entryF === n && b.querySelector('.ein'); }, n); for (const k of c) await f.locator(`[data-ec="${k}"]`).fill('10');
    const r = await f.evaluate(async n => { const E = ENTRY[n], sp = c => { const i = c.lastIndexOf('!'); return [c.slice(0, i), c.slice(i + 1)]; }, col = k => { let s = ''; while (k) { s = String.fromCharCode(65 + (k - 1) % 26) + s; k = Math.floor((k - 1) / 26); } return s; };
      const V = { CS2: ['시험기록부-이황화탄소', { BJ21: '정상', D32: 900, D33: 950, D34: 1000, D35: 3200, D36: 3300, D37: 3400 }], 이황화메틸: ['시험기록부-이황화메틸', { BJ21: '정상', E32: 9, E33: 10, E34: 11, E35: 32, E36: 33, E37: 34 }], 브로민: ['계산과정', { C36: 0, C37: 0, C38: 0, B8: 1, B9: 1.1, B10: 1.2, B11: 3, B12: 4, B13: 5 }], 염화수소: ['계산과정', { C36: 0, C37: 0, C38: 0, B8: 1, B9: 1.1, B10: 1.2, B11: 3, B12: 4, B13: 5 }], 플루오린: ['계산과정', { C36: 0, C37: 0, C38: 0, B8: 1, B9: 1.1, B10: 1.2, B11: 3, B12: 4, B13: 5 }],
        중금속: ['계산과정', Object.fromEntries([...'CDEFGHI'].flatMap(c => [[c + 6, 1], [c + 7, 1.1], [c + 8, 1.2], [c + 11, 3], [c + 12, 4], [c + 13, 5]]))] }, key = Object.keys(V).find(k => n.includes(k)), W = entryWrites(n).filter(w => unitAt(n, w[0] + '!' + w[1]).fld.k === 'dil');
      const run = async list => { const z = await JSZip.loadAsync(b64u8(FILES[n])), put = async (sh, c, v) => { const q = await sheetPath(z, sh); z.file(q, setCell(await z.file(q).async('string'), c, v)); };
        for (const u of unitsOf(n)) if (u.fld.g === 'ana' && !u.rec && ['x', 'blank'].includes(u.fld.k)) await put(...sp(u.c), /분취|주입|시료용액의 양/.test(u.fld.lab) ? 20 : u.fld.k === 'blank' || /바탕|공시험/.test(u.lab) ? 1 : 3 + u.i / 4);
        if (key) for (const [c, v] of Object.entries(V[key][1])) await put(V[key][0], c, v); if (/VOCs/.test(n)) for (const s of new Set(E.results.map(r => sp(r.calc)[0]))) { await put(s, 'BJ21', '정상'); for (let r = 51; r <= 61; r++) await put(s, 'L' + r, r < 53 ? 1000 : 4000 + r); }
        await applyEntry(z, n, list); const k = E.results.map(q => { const [s, c] = sp(q.calc); return `'${s}'!${c}`; }), v = (await LabRecalc.computeCells(z, { cells: k, compat: 'excel', write: false, today: new Date() })).values; return Object.values(v); };
      const a = await run(W.map(w => [w[0], w[1], isInj(unitAt(n, w[0] + '!' + w[1])) ? 200 : 1, false])), b = await run(W), bytes = await buildFile(n), R = await formRead(n, bytes), was = JSON.stringify(W); newJob(true); if (R.ok) for (const [c, v] of R.vals) entSet(n, c, v, 't'); const back = JSON.stringify(entryWrites(n).filter(w => unitAt(n, w[0] + '!' + w[1]).fld.k === 'dil'));
      return { q: b.map((v, i) => v / a[i]), a, same: was === back, was, back }; }, n);
    R.chk(r.q.length > 0 && r.q.every(q => q > 9.95 && q < 10.08), `${t}: 바탕이 0 이 아니어도 시료 첫 칸에만 10 → 결과 10배`, r); R.chk(r.same, `${t}: 받은 엑셀을 다시 올려도 희석배수가 같음`, r); }
  const v = await f.evaluate(() => { const n = FILE_LIST.find(x => /VOCs/.test(x)), z = FILE_LIST.find(x => /사이안/.test(x)); newJob(true); entSet(n, 'Benzene!M53', '10배'); const a = unitVal(n, unitAt(n, 'Benzene!M59')).v; entSet(z, '계산과정!C6', '10배'); entSet(z, '계산과정!C8', '1'); const am = issuesOf(z).filter(x => /희석배수/.test(x.chk.msg || '')).map(x => x.u.c); const bad = FILE_LIST.filter(f => (ENTRY[f].record || []).some(d => /^(희석배수|주입량)/.test(d.lab))); return { a, c7: unitVal(z, unitAt(z, '계산과정!C7')).v, am, bad }; });
  R.chk(Number(v.a) === 20 && Number(v.c7) === 10, '「10배」로 써도 됨, 나머지 칸이 따라감', v); R.chk(v.am.join() === '계산과정!C8', '반복 시료의 희석배수가 서로 다르면 알림', v); R.chk(!v.bad.length, '결과에 안 이어진 희석배수 칸 없음', v.bad);
  // 중금속: 프로그램 입력칸으로 넣은 희석배수
  const m = await f.evaluate(async () => { const n = Object.keys(ENTRY).find(x => /중금속/.test(x)), F = ENTRY[n].fields.filter(x => x.k === 'dil'); const z = await JSZip.loadAsync(Uint8Array.from(atob(FILES[n]), c => c.charCodeAt(0)));
    await applyEntry(z, n, [['계산과정', 'F17', '5배', true]]); await LabRecalc.recalcWorkbookCaches(z, { compat: 'excel', write: true, today: new Date() }); const B = await readBook(await z.generateAsync({ type: 'uint8array' })), g = (s, c) => { const t = B.sheets[s].get(c); return t ? t.v : null; };
    const a = g('계산과정', 'F14'), b = g('계산과정', 'F9'), vs = g('계산과정', 'C24'); return { n: F.length, rows: F.map(x => x.rows[0]).sort().join(), res: ENTRY[n].results.map(x => x.row).sort().join(), got: g('크로뮴화합물', 'J22'), sum: g('계산과정', 'F25'), want: Math.trunc((a - b) * 5 * 100 / vs * 1e4 + 1e-6) / 1e4, a: g('크로뮴화합물', 'E22'), a5: a * 5, zn: [g('아연화합물', 'E22'), g('계산과정', 'E14')], head: ['H15', 'J15', 'L15'].map(c => g('구리화합물', c)) }; });
  R.chk(m.n === 7 && m.rows === m.res, '중금속: 일곱 금속 모두 프로그램에 희석배수 칸', m); R.chk(m.got === m.want && m.sum === m.want && Math.abs(m.a - m.a5) < 1e-12, '중금속 크로뮴 「5배」: (a − b)×5×100/Vs, 표의 시료 농도도 같음', m);
  R.chk(m.zn[0] === m.zn[1], '다른 금속(빈칸)은 1배 그대로', m.zn); R.chk(m.head.every(t => /^[^\n]+\n\(mg\/Sm³\)$/.test(t)), '중금속 물질 시트: 바탕시료·검출한계·정량한계 단위는 아랫줄', m.head);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
