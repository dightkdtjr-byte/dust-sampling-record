// 시험기록부 겉 테두리·희석배수 칸: 프로그램이 만든 엑셀에서 확인
//   ① 인쇄되는 시트마다 둘레 네 변과 쪽이 나뉘는 줄이 검정 굵은 선(medium)으로 끊김 없음 · 같은 보기 · 펼친 메모가 표 위에 없음
//   ② 희석배수를 넣는 칸마다 하나씩 2로 → 결과가 바뀜 (CS2·이황화메틸의 기기 표 옆 칸은 그 값을 따라감) ③ 인쇄 표의 시료 질량 × 희석배수 = 계산과정 값 ④ 부피 V 칸
//   node verify_js/frame.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('frame'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p); await T.make(p, f, { sample: '2026-12-10' }); await T.idle(f);
  const names = await f.evaluate(() => Object.keys(ENTRY)); let yeo = 0;
  for (const n of names) {
    const r = await f.evaluate(async n => { const z = await JSZip.loadAsync(await buildFile(n)), X = async q => new DOMParser().parseFromString(await z.file(q).async('string'), 'text/xml'), num = s => [...s].reduce((q, c) => q * 26 + c.charCodeAt(0) - 64, 0), bad = [], tags = (d, t) => [...d.getElementsByTagName(t)];
      const wb = await X('xl/workbook.xml'), rel = await X('xl/_rels/workbook.xml.rels'), st = await X('xl/styles.xml'), bs = [...tags(st, 'borders')[0].children], xf = [...tags(st, 'cellXfs')[0].children]; let k = 0, yb = 0, SS = null;
      const to = (rid, d) => tags(d, 'Relationship').find(x => x.getAttribute('Id') === rid).getAttribute('Target').replace(/^\/?(xl\/)?/, 'xl/');
      for (const [i, s] of tags(wb, 'sheet').entries()) { const nm = s.getAttribute('name'), a = tags(wb, 'definedName').find(d => d.getAttribute('name') === '_xlnm.Print_Area' && +d.getAttribute('localSheetId') === i); if (!a || /raw/i.test(nm) || (s.getAttribute('state') || 'visible') !== 'visible') continue;
        const m = /\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(a.textContent.trim()), c1 = num(m[1]), r1 = +m[2], c2 = num(m[3]), r2 = +m[4], q = to(s.getAttribute('r:id'), rel), d = await X(q), C = {}; k++;
        for (const c of tags(d, 'c')) { const g = /([A-Z]+)(\d+)/.exec(c.getAttribute('r')); C[g[2] + ',' + num(g[1])] = +(c.getAttribute('s') || 0); }
        const side = (r, c, t) => { const s = C[r + ',' + c]; if (s === undefined) return false; const e = tags(bs[+xf[s].getAttribute('borderId')], t)[0], co = e && tags(e, 'color')[0]; return !!e && e.getAttribute('style') === 'medium' && !!co && (co.getAttribute('indexed') === '64' || co.getAttribute('auto') === '1'); };
        const miss = (r, c, t) => { if (!side(r, c, t)) bad.push(`${nm} ${r}행 ${c}열 ${t}`); };
        for (let r = r1; r <= r2; r++) { miss(r, c1, 'left'); miss(r, c2, 'right'); } const cuts = tags(d, 'rowBreaks').flatMap(x => tags(x, 'brk')).map(x => +x.getAttribute('id')).filter(x => x >= r1 && x < r2);
        const off = new Set(tags(d, 'row').filter(x => /^(1|true)$/.test(x.getAttribute('hidden') || '')).map(x => +x.getAttribute('r'))), up = r => { while (off.has(r)) r--; return r; }, dn = r => { while (off.has(r)) r++; return r; };
        for (let c = c1; c <= c2; c++) { miss(dn(r1), c, 'top'); miss(up(r2), c, 'bottom'); for (const x of cuts) { miss(up(x), c, 'bottom'); miss(dn(x + 1), c, 'top'); } }
        // 여백 바로 위에 빈 줄이 없음 (문서 번호가 있던 줄)
        const mg = tags(d, 'mergeCell').map(x => { const g = /([A-Z]+)(\d+):([A-Z]+)(\d+)/.exec(x.getAttribute('ref')); return [num(g[1]), +g[2], num(g[3]), +g[4]]; }), sst = SS || (SS = tags(await X('xl/sharedStrings.xml'), 'si').map(x => tags(x, 't').map(t => t.textContent).join(''))), val = {};
        for (const c of tags(d, 'c')) { const v = tags(c, 'v')[0], t = c.getAttribute('t'); val[c.getAttribute('r')] = tags(c, 'f').length ? '=' : t === 's' && v ? sst[+v.textContent] : v ? v.textContent : tags(c, 't').map(x => x.textContent).join(''); }
        const L = k => { let q = ''; while (k) { q = String.fromCharCode(65 + (k - 1) % 26) + q; k = Math.floor((k - 1) / 26); } return q; };
        for (const g of mg) if ((val[L(g[0]) + g[1]] || '').replace(/\s/g, '') === '(여백)') { yb++; const r = up(g[1] - 1); let any = cuts.includes(r); for (let c = c1; c <= c2; c++) any = any || !!val[L(c) + r]; if (!any && !mg.some(m => m[1] <= r && m[3] >= r && val[L(m[0]) + m[1]])) bad.push(nm + ' 여백 위 빈 줄 ' + r); }
        const v = tags(d, 'sheetView')[0]; if (v.getAttribute('view') !== 'pageBreakPreview' || v.getAttribute('zoomScale') !== '85') bad.push(nm + ' 보기');
        const rp = q.replace(/([^/]+)$/, '_rels/$1.rels'), vm = z.file(rp) && /drawings\/vml[^"]+/.exec(await z.file(rp).async('string')); if (vm) for (const sh of (await z.file('xl/' + vm[0]).async('string')).match(/<v:shape\b[\s\S]*?<\/v:shape>/g) || []) { const an = /<x:Anchor>\s*(\d+)/.exec(sh); if (an && /<x:Visible|visibility:visible/.test(sh) && +an[1] < c2) bad.push(nm + ' 메모가 표 위'); } }
      return { k, yb, bad: bad.slice(0, 6), n: bad.length }; }, n); yeo += r.yb;
    R.chk(r.k >= 1 && !r.n, `${n.replace(/^시험기록부_|\.xls[xm]$/g, '')}: 겉 테두리 ${r.k}장 끊김 없음`, r);
  }
  R.chk(yeo >= 32, '여백 칸 바로 위에 문서 번호 자리 빈 줄이 없음', yeo);
  // 여백 칸이 없는 양식의 문서 번호 자리(숨긴 줄) · 시료 이름이 비면 0 이 아니라 빈칸
  const old = await f.evaluate(async () => { const out = [], hid = [['수은', '시험기록부', 24], ['비소', '시험기록부(As)', 67]], nm0 = [['황화수소', '계산과정', 'A4 A5 A7 A8'], ['황화수소', '시험기록부', 'A21'], ['사이안화수소', '시험기록부', 'A21 A22 A23'], ['SOx', '계산과정', 'C8 C9 C10 C11 C12 C13'], ['SOx', null, 'C23 C24 C25 C26 C27 C28 C29 C30 C31']];
    const key = k => Object.keys(ENTRY).find(n => n.startsWith('시험기록부_' + k)), sheet = async (k, sh) => { const z = await JSZip.loadAsync(await buildFile(key(k))), D = async q => new DOMParser().parseFromString(await z.file(q).async('string'), 'text/xml'), wb = [...(await D('xl/workbook.xml')).getElementsByTagName('sheet')], s = sh ? wb.find(x => x.getAttribute('name') === sh) : wb[0], t = [...(await D('xl/_rels/workbook.xml.rels')).getElementsByTagName('Relationship')].find(x => x.getAttribute('Id') === s.getAttribute('r:id')).getAttribute('Target'); return D(t.replace(/^\/?(xl\/)?/, 'xl/')); };
    for (const [k, sh, r] of hid) { const d = await sheet(k, sh), w = [...d.getElementsByTagName('row')].find(x => +x.getAttribute('r') === r); if (!w || !/^(1|true)$/.test(w.getAttribute('hidden') || '')) out.push(k + ' ' + r + '행 보임'); }
    for (const [k, sh, at] of nm0) { const d = await sheet(k, sh), cs = [...d.getElementsByTagName('c')]; for (const a of at.split(' ')) { const q = cs.find(x => x.getAttribute('r') === a), g = q && q.getElementsByTagName('f')[0]; if (!g || !/&""$/.test(g.textContent)) out.push(k + ' ' + a + ' 0 찍힘'); } } return out; });
  R.chk(!old.length, '여백 없는 양식의 문서 번호 줄 숨김 · 빈 시료 이름은 빈칸', old.join(', ') || '두 양식 · 24칸');
  // 첫 쪽은 여백으로 끝나고 표준물질은 다음 쪽 맨 위 · 쪽마다 한 쪽 높이 안
  const sp = await f.evaluate(async () => { const bad = []; let n = 0; for (const f of Object.keys(ENTRY)) { const z = await JSZip.loadAsync(await buildFile(f)), B = await readBook(await buildFile(f));
      for (const nm of B.names) { if (B.hidden.has(nm) || !/^시험기록부|화합물$|^[A-Z0-9][\w,\- ]*[a-z]/.test(nm) || /raw/i.test(nm)) continue; const S = B.sheets[nm]; let hd = 0; for (let r = 15; r < 60 && !hd; r++) if (/^검량선 작성/.test(String((S.get('B' + r) || {}).v || ''))) hd = r; if (!hd) continue; n++;
        const d = new DOMParser().parseFromString(await z.file(await sheetPath(z, nm)).async('string'), 'text/xml'), br = [...d.getElementsByTagName('brk')].map(x => +x.getAttribute('id')), rows = [...d.getElementsByTagName('row')].filter(x => !/^(1|true)$/.test(x.getAttribute('hidden') || '')).map(x => [+x.getAttribute('r'), +(x.getAttribute('ht') || 13.5)]);
        if (!br.includes(hd - 1)) bad.push(f + ' ' + nm + ' 표준물질이 새 쪽에서 시작 안 함'); const h1 = rows.filter(x => x[0] <= br[0]).reduce((s, x) => s + x[1], 0); if (h1 > 1149) bad.push(f + ' ' + nm + ' 첫 쪽 높이 ' + h1); } } return { n, bad }; });
  R.chk(sp.n >= 25 && !sp.bad.length, '표준물질 표가 새 쪽 맨 위에서 시작 · 갈라지지 않음 · 첫 쪽 높이', sp.bad.slice(0, 5).join(', ') || sp.n + '장');
  // 한 줄 내린 두 양식: 예전 배치의 엑셀·예전에 저장한 값도 제자리로
  const lay = await f.evaluate(() => { const out = []; for (const [f, L] of Object.entries(LAY)) { const sh = '시험기록부', m = { D3: L.it, ['B' + L.a]: '검량선 작성 및 관련 데이터', S24: '밖' }; for (let r = 28; r <= L.b; r++) m['I' + r] = r;
      const mk = o => layBook({ sheets: { [sh]: { get: r => r in o ? { v: o[r] } : null, at: (r, c) => { const k = String.fromCharCode(64 + c) + r; return k in o ? { v: o[k] } : null; } } } }).sheets[sh], g = (S, a) => (S.get(a) || {}).v, A = mk(m), nw = { D3: L.it, ['B' + (L.a + 1)]: '검량선 작성 및 관련 데이터', I29: 5 }, B = mk(nw);
      if (g(A, 'I29') !== 28 || g(A, 'I' + (L.b + 1)) !== L.b || g(A, 'A' + L.a) !== undefined || (A.at(29, 9) || {}).v !== 28 || (A.at(L.a + 1, 2) || {}).v !== m['B' + L.a] || (A.at(24, 19) || {}).v !== '밖' || g(A, 'S24') !== '밖' || g(A, 'D3') !== L.it) out.push(L.it + ' 예전 엑셀'); if (g(B, 'I29') !== 5) out.push(L.it + ' 새 엑셀');
      const v = {}; for (let r = 28; r <= L.b; r++) v[`${sh}!I${r}`] = { v: String(r), s: 't' }; const raw = { v: 1, wb: { [f]: { on: true, vals: v } } }, a = cleanEntry(raw).wb[f].vals, b = cleanEntry(raw).wb[f].vals, c = cleanEntry(cleanEntry(raw)).wb[f].vals;
      for (const [q, w] of [[a, '저장 값'], [b, '두 번 읽기'], [c, '다시 저장']]) if (Object.keys(q).length !== L.b - 27 || (q[`${sh}!I29`] || {}).v !== '28') out.push(L.it + ' ' + w); } return out; });
  R.chk(!lay.length, '한 줄 내린 사이안화수소·황화수소: 예전 엑셀과 예전 저장 값이 제자리로', lay.join(', '));
  // 희석배수 칸 하나씩
  const D = await f.evaluate(async () => { const out = [], num = s => [...s].reduce((q, c) => q * 26 + c.charCodeAt(0) - 64, 0), S = { CS2: ['시험기록부-이황화탄소', { BJ21: '정상', D32: 1, D33: 1, D34: 1, D35: 3200, D36: 3200, D37: 3200 }, 'W'], 이황화메틸: ['시험기록부-이황화메틸', { BJ21: '정상', E32: 1, E33: 1, E34: 1, E35: 32, E36: 32, E37: 32 }, 'T'], 염화수소: ['계산과정', { B11: 3, B12: 3, B13: 3 }], 브로민: ['계산과정', { C36: 0, C37: 0, C38: 0, B8: 0.01, B9: 0.01, B10: 0.01, B11: 3, B12: 3, B13: 3 }], 중금속: ['계산과정', Object.fromEntries([...'CDEFGHI'].flatMap(c => [[c + 6, 0.01], [c + 7, 0.01], [c + 8, 0.01], [c + 11, 3], [c + 12, 3], [c + 13, 3]]))] };
    const PR = { 황화수소: [['시험기록부', 21, 23, 'D', 6]], 사이안화수소: [['시험기록부', 21, 23, 'E', 6]], 암모니아: [['시험기록부 (H2O2)', 21, 26, 'E', 10], ['시험기록부 (전체)', 21, 32, 'E', 4]] };
    const cells = c => { const i = c.lastIndexOf('!'), sh = c.slice(0, i), [a, b] = c.slice(i + 1).split(':'), A = /([A-Z]+)(\d+)/.exec(a), B = /([A-Z]+)(\d+)/.exec(b || a), o = []; for (let r = +A[2]; r <= +B[2]; r++) o.push([sh, A[1] + r]); return o; };
    for (const n of Object.keys(ENTRY)) { const E = ENTRY[n], dil = E.fields.filter(x => x.k === 'dil' && !x.inj).flatMap(x => cells(x.c)); if (!dil.length) continue; const z0 = await JSZip.loadAsync(FILES[n], { base64: true }), put = async (z, sh, c, v) => { const q = await sheetPath(z, sh); z.file(q, setCell(await z.file(q).async('string'), c, v)); }, key = Object.keys(S).find(k => n.includes(k)), side = [];
      if (key) for (const [c, v] of Object.entries(S[key][1])) await put(z0, S[key][0], c, v);
      if (key && S[key][2]) for (let r = 16; r <= 21; r++) side.push([S[key][0], S[key][2] + r]);
      for (const x of E.fields) if (x.g === 'ana' && x.k === 'blank') { const L = cells(x.c); for (let i = 0; i < L.length; i++) await put(z0, L[i][0], L[i][1], /분취|주입/.test(x.lab) ? 20 : 0.3 + i / 50); }
        else if (x.g === 'ana' && x.k === 'x') { const L = cells(x.c); for (let i = 0; i < L.length; i++) await put(z0, L[i][0], L[i][1], /분취|주입/.test(x.lab) ? 20 : 2 + i * i / 7); }
      for (const [sh, c] of dil) await put(z0, sh, c, 1);
      const b0 = await z0.generateAsync({ type: 'uint8array' }), W = [...new Set(E.results.map(q => q.calc))], V = E.fields.filter(x => x.lab === '시료 용액의 최종 부피 V').map(x => cells(x.c)[0]), pr = Object.entries(PR).find(([k]) => n.startsWith('시험기록부_' + k)), run = async (set, more = []) => { const z = await JSZip.loadAsync(b0); for (const [sh, c, v] of set) await put(z, sh, c, v); return (await LabRecalc.computeCells(z, { cells: [...W, ...more], compat: 'excel', write: false, today: new Date() })).values; };
      const base = await run([]), J = v => JSON.stringify(W.map(c => v[c])), dead = []; for (const [sh, c] of dil) if (J(await run([[sh, c, 3]])) === J(base)) dead.push(sh + '!' + c);
      const sv = side.length ? await run(dil.map(([s, c], i) => [s, c, i + 2]), side.map(x => x.join('!'))) : null; if (sv) side.forEach((x, i) => { if (sv[x.join('!')] !== i + 2) dead.push(x.join('!')); });
      let mass = null; if (pr) { mass = []; const all = dil.map(([s, c]) => [s, c, 4]); for (const [sh, a, b, col, r0] of pr[1]) { const v = await run(all, Array.from({ length: b - a + 1 }, (_, i) => [`${sh}!D${a + i}`, `계산과정!${col}${r0 + i}`]).flat()); for (let i = 0; i <= b - a; i++) mass.push([v[`${sh}!D${a + i}`] * 4, v[`계산과정!${col}${r0 + i}`]]); } }
      let vol = null; if (V.length) { const [sh, c] = V[0], a = W.map(q => base[q]), b = await run([[sh, c, 200]]); vol = W.map((q, i) => b[q] / a[i]); }
      out.push({ n: n.replace(/^시험기록부_|\.xls[xm]$/g, ''), cells: dil.length + side.length, dead, mass, vol }); } return out; });
  for (const d of D) { R.chk(!d.dead.length, `${d.n}: 희석배수 칸 ${d.cells}개 모두 결과에 들어감`, d.dead);
    if (d.mass) R.chk(d.mass.length > 0 && d.mass.every(([a, b]) => b > 0 && Math.abs(a - b) < 1e-9 * b), `${d.n}: 인쇄 표의 시료 값 × 희석배수 = 계산과정 값`, d.mass.slice(0, 3));
    if (d.vol) R.chk(d.vol.some(x => x > 1.9 && x < 2.1) && d.vol.every(x => !(x < 1.8)), `${d.n}: 부피 V 를 100 → 200 이면 결과 2배`, d.vol); }
  R.chk(D.length >= 11 && D.filter(d => d.vol).length === 4, '희석배수 칸이 있는 기록부', D.map(d => d.n));
  // 엑셀에서 희석배수를 적어 올리면: 읽은 값 → 프로그램 결과 → 다시 받은 엑셀이 모두 같음 (비우면 양식 값)
  for (const [re, cs] of [['중금속', [['계산과정', 'E17', 10], ['계산과정', 'C16', 200]]], ['황화수소', [['계산과정', 'C6', 4], ['계산과정', 'C7', 4], ['계산과정', 'C8', 4]]], ['CS2', [['시험기록부-이황화탄소', 'G35', 5]]]]) {
    const r = await f.evaluate(async ([re, cs]) => { const n = Object.keys(ENTRY).find(x => x.startsWith('시험기록부_' + re)), z = await JSZip.loadAsync(await buildFile(n)); for (const [sh, c, v] of cs) { const q = await sheetPath(z, sh); z.file(q, setCell(await z.file(q).async('string'), c, v)); }
      await LabRecalc.recalcWorkbookCaches(z, { compat: 'excel', write: true, today: new Date() }); const M = await formRead(n, await z.generateAsync({ type: 'uint8array' })); return { ok: M.ok, err: M.err, got: (() => { newJob(true); for (const [c, v] of M.vals || []) entSet(n, c, v, 't'); return cs.map(([sh, c]) => [c, unitVal(n, unitAt(n, sh + '!' + c)).v]); })(), cs }; }, [re, cs]);
    R.chk(r.ok && r.got.every((g, i) => g && +g[1] === r.cs[i][2]), `${re}: 엑셀에 적은 희석배수·부피를 프로그램이 읽음`, r); }
  const Q = await f.evaluate(() => { const n = Object.keys(ENTRY).find(x => /중금속/.test(x)), u = unitsOf(n).find(x => x.c === '계산과정!E17'); return ['0.0486', '10', '', '1:10'].map(v => checkUnit(n, u, v).lv); });
  R.chk(Q.join() === 'red,,,red', '프로그램: 1보다 작은 희석배수·「1:10」은 빨간 표시', Q); R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
