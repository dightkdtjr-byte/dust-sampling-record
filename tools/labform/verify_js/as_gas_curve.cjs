// 비소화합물: 가스상 검정곡선 표의 표준물질 줄이 모두 「기기 자료 확인」이던 것 (v2.9.x)
//   ① 양식 수식: 검정곡선 표를 「시료 표 바로 위 표」가 아니라 성분 cps 머리글·방법 파일로 찾음 (as_curve.py)
//      양식 모양(검정곡선→시료 ×2) · 검정곡선 하나를 두 상이 같이 씀 · 검정곡선끼리 모아 붙임 · 한 표에 두 상 · 가스상 먼저
//   ② 프로그램: 입자상 측정과 가스상 측정을 따로 넣으면 아래에 이어 붙임 (예전: 나중 것이 앞 것을 지움) · 한쪽만 다시 넣으면 그쪽만 바뀜 · 파일 두 개를 함께 놓아도 같음
//   ③ 알림은 정말 없을 때만: 가스상 측정을 안 넣음 · 가스상 시료와 방법 파일이 같은 검정곡선이 없음 · 표준 이름이 다름
//   ④ 받은 엑셀에 저장된 값도 같음 (둘째 인자 폴더를 주면 그 엑셀을 as_gas_*.xlsx 로 남김 → LibreOffice 로 다시 계산해 볼 수 있음)
//   node verify_js/as_gas_curve.cjs <LABVAULT.html> [엑셀을 남길 폴더]
const H = require('./_flow.cjs'); const fs = require('fs'), path = require('path'); const OUT = process.argv[3];
const F = '시험기록부_비소화합물.xlsx', SLOT = 'rawdata(As)', MSG = '기기 자료 확인', STD = [0.02, 0.05, 0.1, 0.15, 0.3];
const HC = [' ', 'Sample Id', 'R', 'Acquisition Time', 'QC Status', 'Dataset File', 'Method File', 'AsO 91\nOxygen DRC\n(cps)', 'Y 89 (IS)\nOxygen DRC\n(cps)', 'As 75\n(cps)', 'Y-1 89 (IS)\n(cps)'];
const HD = [' ', 'Sample Id', 'R', 'Acquisition Time', 'QC Status', 'Dataset File', 'Method File', 'AsO 91\nOxygen DRC\n(ug/mL)', 'Y 89 (IS)\nOxygen DRC', 'As 75\n(mg/L)', 'Y-1 89 (IS)'];
let seq = 0;
const row = (name, run, v) => [++seq, name, '', '12/10/2026 10:00:00 AM', '', `C:\\Data\\${run}\\${name}.${String(seq).padStart(3, '0')}`, `C:\\Method\\${run}.mth`, v, 40000 + seq, v * 3, 500000 + seq];
const cal = (run, k, pre = 'As ') => [HC, row('BK', run, 0.004 * k), ...STD.map(c => row(pre + c, run, c * k))];   // cps = 농도 × k (입자상 1.1 · 가스상 2.2 로 구분)
const smp = (run, ph, k) => [...[1, 2, 3].map(i => row(`261210-GAR-#A1-As-${ph}-FB-1-${i}`, run, 0.01 * k)), ...[1, 2, 3].map(i => row(`261210-GAR-#A1-As-${ph}-1-${i}`, run, 0.05 * k))];
const dat = (run, ph, k) => [HD, row('MBS-1', run, 0.001), row('MBS-2', run, 0.001), ...smp(run, ph, k), row('QC_1', run, 0.1), row('QC_2', run, 0.1)];
const P = (k = 1.1) => [['입자상 비소 화합물'], [], ['검정곡선'], ...cal('261210_GAR_As_P', k), [], [], ['data'], ...dat('261210_GAR_As_P', 'P', 1)];
const G = (k = 2.2) => [['가스상 비소 화합물'], [], ['검정곡선'], ...cal('261210_GAR_As_G', k), [], [], ['data'], ...dat('261210_GAR_As_G', 'G', 2)];
const LAY = {
  '양식 모양 (입자상 검정곡선·시료 → 가스상 검정곡선·시료)': [() => [...P(), [], [], [], ...G()], 1.1, 2.2],
  '검정곡선 하나를 두 상이 같이 씀 (검정곡선 → 입자상 표 → 가스상 표)': [() => [['검정곡선'], ...cal('R1', 1.5), [], ['data'], ...dat('R1', 'P', 1), [], ['data'], ...dat('R1', 'G', 2)], 1.5, 1.5],
  '검정곡선끼리·시료 표끼리 모아 붙임': [() => [...cal('RP', 1.1), [], ...cal('RG', 2.2), [], ...dat('RP', 'P', 1), [], ...dat('RG', 'G', 2)], 1.1, 2.2],
  '검정곡선 하나, 시료 표 하나에 두 상': [() => [...cal('R1', 1.5), [], [HD, row('MBS-1', 'R1', 0.001), ...smp('R1', 'P', 1), ...smp('R1', 'G', 2), row('QC_1', 'R1', 0.1)]].flatMap(x => Array.isArray(x[0]) ? x : [x]), 1.5, 1.5],
  '가스상을 먼저 붙임': [() => [...G(), [], [], ...P()], 1.1, 2.2],
  '빈 줄 없이 이어 붙임': [() => [...cal('RP', 1.1), ...dat('RP', 'P', 1), ...cal('RG', 2.2), ...dat('RG', 'G', 2)], 1.1, 2.2],
  '방법 파일 열이 없는 표': [() => [...P(), [], ...G()].map(r => r.filter((_, j) => j !== 6)), 1.1, 2.2],
  // 알림이 나와야 하는 것
  '가스상 측정을 안 넣음': [() => P(), 1.1, null],
  '가스상 시료와 방법 파일이 같은 검정곡선이 없음 (입자상 검정곡선만)': [() => [...P(), [], ['data'], ...dat('261210_GAR_As_G', 'G', 2)], 1.1, null],
  '가스상 표준 이름이 다름 (STD 0.02 …)': [() => [...P(), [], ...cal('RG', 2.2, 'STD '), [], ...dat('RG', 'G', 2)], 1.1, null],
};
const q = v => { const x = String(v ?? ''); return /[\t\n"]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x; }, tsv = g => g.map(r => r.map(q).join('\t')).join('\n'), csv = g => g.map(r => r.map(v => { const x = String(v ?? ''); return /[,\n"]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x; }).join(',')).join('\r\n');
(async () => { const T = await H.start(), R = H.report('as_gas_curve'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await f.evaluate(n => { newJob(true); info.site = '가람산업(주)'; info.sample = '2026-12-10'; location.hash = '#f=' + encodeURIComponent(n) + '&t=in'; }, F);
  await f.waitForFunction(n => { const b = document.querySelector('.entry'); return b && b.dataset.entryF === n && document.querySelector('[data-raw-paste]'); }, F);
  const paste = async g => { await f.evaluate(({ slot, text }) => { const el = document.querySelector(`[data-raw-paste="${CSS.escape(slot)}"]`), dt = new DataTransfer(); dt.setData('text/plain', text); el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true })); }, { slot: SLOT, text: tsv(g) }); await f.waitForTimeout(700); };
  const clear = async () => { await f.evaluate(async ([n, s]) => { await rawTake(n, s, null); }, [F, SLOT]); await f.waitForTimeout(300); };
  const CELLS = []; for (const r0 of [34, 72]) for (let i = 0; i < 5; i++) CELLS.push(`'시험기록부(As)'!D${r0 + i}`, `'시험기록부(As)'!H${r0 + i}`); CELLS.push(`'시험기록부(As)'!O54`, `'시험기록부(As)'!O92`, `'계산과정(As)'!E5`, `'계산과정(As)'!K5`, `'계산과정(As)'!V41`, `'계산과정(As)'!V42`, `'계산과정(As)'!Q41`, `'계산과정(As)'!Q42`);
  const read = async () => f.evaluate(async ([n, cells]) => { const z = await prepareZip(n); return (await LabRecalc.computeCells(z, { cells, compat: 'excel', write: false, today: new Date() })).values; }, [F, CELLS]);
  const tab = (v, r0) => [0, 1, 2, 3, 4].map(i => [v[`'시험기록부(As)'!D${r0 + i}`], v[`'시험기록부(As)'!H${r0 + i}`]]);
  const good = (t, k, pre = 'As ') => t.every(([n, x], i) => n === pre + STD[i] && typeof x === 'number' && Math.abs(x - STD[i] * k) < 1e-9), note = t => t.every(([n, x]) => n === MSG && x === MSG);
  const built = async tag => { const b64 = await f.evaluate(async n => { const u = await buildFile(n); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); }, F);
    if (OUT) { fs.mkdirSync(OUT, { recursive: true }); fs.writeFileSync(path.join(OUT, `as_gas_${tag}.xlsx`), Buffer.from(b64, 'base64')); }
    return f.evaluate(async b64 => { const B = await readBook(b64u8(b64)), S = B.sheets['시험기록부(As)'], at = c => { const t = S.get(c); return t ? t.v : null; }; return [34, 72].map(r0 => [0, 1, 2, 3, 4].map(i => [at('D' + (r0 + i)), at('H' + (r0 + i))])); }, b64); };
  // ① ③ 붙이는 모양마다
  let i = 0;
  for (const [name, [make, kp, kg]] of Object.entries(LAY)) { seq = 0; await clear(); await paste(make()); const v = await read(), tp = tab(v, 34), tg = tab(v, 72); i++;
    R.chk(good(tp, kp), `${name}: 입자상 표준물질 줄`, tp);
    if (kg) { R.chk(good(tg, kg), `${name}: 가스상 표준물질 줄 (이름·세기)`, { tg, q42: v[`'계산과정(As)'!Q42`], v42: v[`'계산과정(As)'!V42`] }); R.chk(typeof v[`'시험기록부(As)'!O92`] === 'number' && Math.abs(v[`'시험기록부(As)'!O92`] - kg) < 1e-6, `${name}: 가스상 기울기`, v[`'시험기록부(As)'!O92`]); R.chk(Math.abs(v[`'계산과정(As)'!K5`] - 0.1) < 1e-9, `${name}: 가스상 시료 농도`, v[`'계산과정(As)'!K5`]); }
    else { R.chk(note(tg), `${name}: 가스상 표준물질 줄은 알림`, tg); R.chk(v[`'시험기록부(As)'!O92`] === MSG, `${name}: 가스상 기울기도 알림`, v[`'시험기록부(As)'!O92`]); }
    if ([1, 2, 3, 7].includes(i)) { const b = await built('lay' + i); R.chk(good(b[0], kp) && good(b[1], kg), `${name}: 받은 엑셀에 저장된 값`, b); }
    if (i === 9) { const b = await built('lay' + i); R.chk(good(b[0], kp) && note(b[1]), `${name}: 받은 엑셀에도 알림`, b); } }
  // ② 따로 넣기: 입자상 → 가스상
  seq = 0; await clear(); await paste(P());
  let st = await f.evaluate(() => (document.querySelector('.rawst') || {}).innerText || ''); R.chk(/가스상 자료 없음/.test(st), '입자상만 넣으면 「가스상 자료 없음」 표시', st);
  await paste(G()); let v = await read(); R.chk(good(tab(v, 34), 1.1) && good(tab(v, 72), 2.2), '입자상 → 가스상 따로 붙여넣기: 두 표 모두', [tab(v, 34), tab(v, 72)]);
  st = await f.evaluate(() => (document.querySelector('.rawst') || {}).innerText || ''); R.chk(!/자료 없음/.test(st) && /넣음/.test(st), '둘 다 넣으면 표시 없음', st);
  { const b = await built('join'); R.chk(good(b[0], 1.1) && good(b[1], 2.2), '따로 넣은 뒤 받은 엑셀에 저장된 값', b); }
  await paste(P(3.3)); v = await read(); R.chk(good(tab(v, 34), 3.3) && good(tab(v, 72), 2.2), '입자상만 다시 넣으면 입자상만 바뀜', [tab(v, 34), tab(v, 72)]);
  await paste(G(4.4)); v = await read(); R.chk(good(tab(v, 34), 3.3) && good(tab(v, 72), 4.4), '가스상만 다시 넣으면 가스상만 바뀜', [tab(v, 34), tab(v, 72)]);
  const rows = await f.evaluate(([n, s]) => RAWG[`${n}|${s}`].grid.filter(r => r[1] === 'Sample Id').length, [F, SLOT]); R.chk(rows === 4, '다시 넣어도 표가 쌓이지 않음 (머리글 4줄)', rows);
  await clear(); await paste(G()); await paste(P()); v = await read(); R.chk(good(tab(v, 34), 1.1) && good(tab(v, 72), 2.2), '가스상 → 입자상 순서로 넣어도 같음', [tab(v, 34), tab(v, 72)]);
  await paste([...P(5.5), [], ...G(6.6)]); v = await read(); R.chk(good(tab(v, 34), 5.5) && good(tab(v, 72), 6.6), '두 측정이 든 표를 넣으면 통째로 바꿈', [tab(v, 34), tab(v, 72)]);
  // 파일 두 개를 함께
  await clear(); seq = 0; await f.evaluate(async ([n, s, a, b]) => { const mk = (t, nm) => new File([new TextEncoder().encode(t)], nm, { type: 'text/csv' }); await rawFiles(n, s, [mk(a, '입자상.csv'), mk(b, '가스상.csv')]); }, [F, SLOT, csv(P()), csv(G())]); await f.waitForTimeout(500);
  v = await read(); R.chk(good(tab(v, 34), 1.1) && good(tab(v, 72), 2.2), 'CSV 파일 두 개(입자상·가스상)를 함께 넣기', [tab(v, 34), tab(v, 72)]);
  // 화면 결과 줄: 알림으로 막히지 않음
  const c = await f.evaluate(async n => { const r = await calcNow(n); return r.rows.map(x => [x.st, x.why]); }, F); R.chk(c.length && c.every(x => x[1] !== MSG), '결과 줄이 「기기 자료 확인」이 아님', c);
  // 다른 기록부는 예전대로 통째로 바꿈
  const o = await f.evaluate(async () => { const n = FILE_LIST.find(x => /염화수소/.test(x)), s = ENTRY[n].raw[0].slot; newJob(true); await rawTake(n, s, { grid: [['a', 1], ['b', 2]], name: 'x', from: 'paste' }); await rawTake(n, s, { grid: [['c', 3]], name: 'y', from: 'paste' }); return RAWG[`${n}|${s}`].grid; }); R.chk(JSON.stringify(o) === '[["c",3]]', '다른 기록부: 나중에 넣은 표가 앞의 표를 바꿈', o);
  R.chk(T.errs.length === 0, '오류 없음', T.errs);
} catch (e) { R.chk(false, '끝까지 돎', String(e && e.stack || e)); } finally { R.done(); await T.close(); } })();
