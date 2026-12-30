// 허가배출기준을 따라가는 칸 (limit_blank.py · limit_cell.py): 첫 장 입력 표 → 물질 장의 기준 칸 → 첫 장 요약표의 그 물질 줄이 같은 글로 이어지는지,
//   받은 엑셀에서 물질 장의 기준 칸을 고치면 요약표가 따라가고, 지우면 요약표가 「0」이 아니라 빈칸인지 (프로그램 안 계산 엔진으로. 중금속 7 · VOCs 12)
//   node verify_js/limit_follow.cjs <LABVAULT.html>
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('limit_sum'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const run = (n, sets) => f.evaluate(async ({ n, sets }) => { const name = Object.keys(FILES).find(x => x.includes(n)), t = INFO[name].tabs, z = await JSZip.loadAsync(Uint8Array.from(atob(FILES[name]), c => c.charCodeAt(0)));
    for (const [sh, c, v, text] of sets) { const q = await sheetPath(z, sh); z.file(q, setCell(await z.file(q).async('string'), c, v, text)); }
    await LabRecalc.recalcWorkbookCaches(z, { compat: 'excel', write: true, today: new Date() }); const B = await readBook(await z.generateAsync({ type: 'uint8array' })), S = B.sheets[t.summary], o = {}, lim = /VOCs/.test(name) ? 'I27' : 'J17', val = c => { const v = c ? c.v : null; return v === undefined || v === null ? '' : v; };
    for (let r = t.first; r <= t.last; r++) { const a = String(val(S.get('A' + r))); if (!a) continue; const sh = Object.keys(B.sheets).find(k => k.toLowerCase() === a.toLowerCase()); o[a] = { sum: val(S.get('G' + r)), sheet: sh ? val(B.sheets[sh].get(lim)) : null }; }
    return { o, inp: Object.fromEntries(Object.values(INFO[name].permit).filter(x => x.via).map(x => [x.via.toLowerCase(), x.cell])), first: t.summary }; }, { n, sets });
  const blank = v => v === '' || v === null || v === undefined, same = o => Object.entries(o).filter(([, q]) => !(blank(q.sum) && blank(q.sheet)) && String(q.sum) !== String(q.sheet));
  for (const [n, one, two, lim] of [['중금속', '납화합물', '카드뮴화합물', 'J17'], ['VOCs', 'Benzene', 'Styrene', 'I27']]) {
    let r = await run(n, []); const names = Object.keys(r.o), S0 = r.first, cell = k => r.inp[k.toLowerCase()];
    R.chk(names.length === (n === '중금속' ? 7 : 12) && names.every(k => cell(k)) && !same(r.o).length, `${n} ① 양식 그대로: 요약표 줄마다 그 물질 장의 기준과 같음 (${names.length}줄)`, same(r.o));
    r = await run(n, names.map((k, i) => [S0, cell(k), k === one ? '0.15(12)' : k === two ? '' : String(i + 2) + '.0', true]));
    R.chk(r.o[one].sheet === '0.15(12)' && r.o[one].sum === '0.15(12)' && blank(r.o[two].sheet) && blank(r.o[two].sum) && !same(r.o).length && names.every((k, i) => k === one || k === two || r.o[k].sum === String(i + 2) + '.0'), `${n} ② 입력 표에 넣은 기준: ${one} 0.15(12) 가 물질 장·요약표에 그대로, 비운 ${two} 는 두 곳 다 빈칸, 나머지는 제 값`, r.o);
    r = await run(n, [[one, lim, '', true], [two, lim, '0.25(6)', true]]);
    R.chk(blank(r.o[one].sum) && r.o[one].sum !== 0 && r.o[two].sum === '0.25(6)' && names.filter(k => k !== one && k !== two).every(k => !blank(r.o[k].sum)) && !same(r.o).length, `${n} ③ 물질 장의 기준 칸을 지우면 요약표도 빈칸(0 아님), 고쳐 적으면 요약표가 따라감`, [r.o[one], r.o[two]]);
    r = await run(n, [[one, lim, 0.5], [two, lim, 12]]);
    R.chk(r.o[one].sum === 0.5 && r.o[two].sum === 12, `${n} ④ 숫자로 적은 기준도 그대로`, [r.o[one], r.o[two]]);
  }
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 1500)); } R.done(); await T.close(); })();
