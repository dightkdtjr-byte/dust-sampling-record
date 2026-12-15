// 스택파일럿 가져오기 시험 (v2.5 S1 시험 1~4 + 미리보기 화면)
//   node verify_js/sp_import.cjs <시험기록부.html> <스택파일럿 견본 폴더 (manifest.json · template/ · open/)> [src/App.jsx] [LABVAULT.html]
// 1 읽기: 견본 파일마다 manifest.json 정답과 같음 (작성용 그대로, 공개용 ±0.005) · 1e/1f · 모르는 파일·.xls 거절 · K 저장값 없으면 채취량 안 씀
// 2 합치기: 통합+기록지 (작성용·공개용) · 통합만 · 기록지만 · 날짜 다른 기록지 둘 · 다른 사업장 · 다른 배출구 · PAHs 기록지 · 직접 넣은 온도 · 같은 파일 다시
//           · 금속 두 날짜 · 암모니아 두 날 대기압 · 기본정보는 빈 칸만 · 되돌리기 = 넣기 전과 같음
// 3 단위: 염화수소 20행 27.2 mmH₂O → J3 = 2 (숫자) · 황화수소 H3 mmH₂O 그대로 · 먼지 D3 = 0.4379229 m³
// 4 어긋남: SP_ROWS ↔ App.jsx SAMPLING_LOG_SUBSTANCES·SHEET_TO_LOG_ROWS · 금속·VOC 이름 19개 → itemOf
// 5 화면: 파일 고르기 → 「시료채취기록부 자료 확인」 → 고르기 → 넣기 → 되돌리기 (375 px 가로 넘침 없음, 단추 44 px 이상)
// 6 LABVAULT (넷째 인자를 주면): LABVAULT 안(srcdoc 틀)에서 견본 파일 형식 알아보기 + 화면으로 넣기·되돌리기
// 견본 파일 값은 화면·기록에 남기지 않는다 (맞음/틀림과 칸 이름만 출력).
const { chromium } = require('playwright'); const path = require('path'); const fs = require('fs'); const { pathToFileURL } = require('url');
const [html, dir, appJsx, vault] = process.argv.slice(2);
if (!html || !dir) { console.error('쓰는 법: node verify_js/sp_import.cjs <시험기록부.html> <견본 폴더> [App.jsx] [LABVAULT.html]'); process.exit(2); }
const man = JSON.parse(fs.readFileSync(path.join(dir, 'manifest.json'), 'utf8'));
const results = []; let section = '';
const ok = (cond, label, detail) => { results.push({ section, label, pass: !!cond }); if (!cond) console.log(`  ✕ ${section} ${label}${detail !== undefined ? ' · ' + String(JSON.stringify(detail)).slice(0, 300) : ''}`); };

// 페이지 안 도우미 (window.H)
function pageHelpers() {
  const T = window.__labTest, FX = window.__fx;
  const F = { dust: '시험기록부_먼지.xlsx', hcl: '시험기록부_염화수소.xlsx', h2s: '시험기록부_황화수소.xlsx', nh3: '시험기록부_암모니아.xlsx', metal: '시험기록부_중금속.xlsm', as: '시험기록부_비소화합물.xlsx', voc: '시험기록부_VOCs.xlsm' };
  const b2u = b64 => { const s = atob(b64), a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); return a; };
  const serial = iso => (Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000;
  const xe = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  async function mut(rel, edits) {   // edits: [{ sheet, cell, num | str | drop:true }] → Uint8Array
    const zip = await JSZip.loadAsync(FX[rel], { base64: true });
    const wb = await zip.file('xl/workbook.xml').async('string'), rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    for (const e of edits) {
      const tag = [...wb.matchAll(/<sheet\b[^>]*>/g)].map(m => m[0]).find(t => (t.match(/\bname="([^"]*)"/) || [])[1] === xe(e.sheet));
      const rid = tag.match(/r:id="([^"]+)"/)[1], rt = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map(m => m[0]).find(t => (t.match(/\bId="([^"]+)"/) || [])[1] === rid);
      let tg = rt.match(/Target="([^"]+)"/)[1]; tg = tg.startsWith('/') ? tg.slice(1) : 'xl/' + tg;
      let xml = await zip.file(tg).async('string');
      const re = new RegExp(`<c\\b([^>]*?)\\br="${e.cell}"([^>]*?)(\\/>|>([\\s\\S]*?)<\\/c>)`);
      const m = xml.match(re); if (!m) throw new Error('칸 없음 ' + e.sheet + '!' + e.cell);
      const s = ((m[1] + m[2]).match(/\bs="(\d+)"/) || [])[1], sa = s ? ` s="${s}"` : '';
      let rep;
      if (e.drop) rep = m[0].replace(/<v>[^<]*<\/v>/, '');
      else if (e.num !== undefined) rep = `<c r="${e.cell}"${sa}><v>${e.num}</v></c>`;
      else rep = `<c r="${e.cell}"${sa} t="inlineStr"><is><t>${xe(e.str)}</t></is></c>`;
      xml = xml.replace(m[0], rep); zip.file(tg, xml);
    }
    return zip.generateAsync({ type: 'uint8array' });
  }
  const parse = async (rel, edits, name) => T.parseSP(name || rel.split('/').pop(), edits ? await mut(rel, edits) : b2u(FX[rel]));
  const reset = (inf) => { T.setEntry({ v: 1, job: null, samp: {}, sug: {}, wb: {} }); T.setInfo(inf || {}); try { localStorage.removeItem('labform-sp-v1'); } catch (e) {} };
  const snap = () => JSON.stringify({ e: T.entry(), i: T.info() });
  const row = (m, f, slot) => m.rows.find(r => r.f === f && r.slot === (slot || 'main'));
  const win = (r, k) => r && r.vals[k] && r.vals[k].win ? r.vals[k].win.v : undefined;
  const fld = (f, k, slot) => [...T.ENTRY[f].fields, ...(T.ENTRY[f].record || [])].find(x => x.k === k && x.slot === (slot || 'main') && !/:/.test(x.c));
  const near = (a, b, t) => typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= (t ?? 1e-9 * Math.max(1, Math.abs(b)));
  window.H = { T, F, mut, parse, reset, snap, row, win, fld, near, serial };
}

(async () => {
  const b = await chromium.launch(); const ctx = await b.newContext(); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.parseSP, null, { timeout: 120000 });
  const fx = {}; for (const f of man.files) fx[f.rel] = fs.readFileSync(path.join(dir, f.rel)).toString('base64');
  await p.evaluate(x => { window.__fx = x; }, fx);
  await p.evaluate(pageHelpers);
  const ev = (fn, arg) => p.evaluate(fn, arg);

  // ── 1. 읽기 ──
  section = '1 읽기';
  const FMT = { 'template-report': 'tpl-report', 'open-report': 'open-report', 'template-통합': 'tpl-log', 'open-통합': 'open-log' };
  const revs = new Set();
  for (const f of man.files) {
    const P = await ev(async rel => window.H.parse(rel), f.rel), d = f.detail, open = f.format.startsWith('open');
    ok(P.ok && P.fmt === FMT[f.format], `${f.rel} 형식`, [P.fmt, P.err]);
    if (!P.ok) continue;
    if (f.format.endsWith('통합')) {
      const head = d.head; ok(P.company === head.company[1], `${f.rel} 사업장`); ok(P.code === head.stack[1], `${f.rel} 배출구`);
      for (const day of d.days.filter(x => x.date)) { const q = P.days.find(x => x.date === day.date); ok(q && q.baro === day.pressure, `${f.rel} ${day.date} 대기압`); }
      ok(P.rows.length === d.rows.length, `${f.rel} 줄 수`, [P.rows.length, d.rows.length]);
      for (const r of d.rows) {
        const rn = open ? r.templateRow : r.excelRow, q = P.rows.find(x => x.row === rn), L = `${f.rel} ${rn}행`;
        if (!q) { ok(false, L + ' 없음'); continue; }
        ok(q.no === r.sampleNo, L + ' 시료번호'); ok(q.date === r.date, L + ' 날짜');
        ok(q.volL === (r.volumeL ?? null), L + ' 채취량', [q.volL, r.volumeL]);
        const kind = (r.input || {}).kind, press = open ? r.pressure : r.pressureMmH2O;
        if (kind === 'gas') { ok((q.temp ?? null) === (r.tempC ?? null), L + ' 온도'); ok((q.gauge ?? null) === (press ?? null), L + ' 압력'); }
        if (kind === 'particle') {
          ok(q.temp === undefined && q.gauge === undefined, L + ' 입자상 온도·압력 안 씀');
          if (open) { ok((q.sugTemp ?? null) === (r.tempC ?? null), L + ' 제안 온도'); ok((q.sugDH ?? null) === (r.pressure ?? null), L + ' 제안 차압'); }
        }
        ok(q.baro === r.dayAtmPressure, L + ' 그날 대기압');
      }
    } else {
      const t = d.truth, R = P.rep, tol = open ? 0.005 + 1e-9 : undefined;
      if (f.scenario.rev) revs.add(f.scenario.rev); else revs.add('1f');
      ok(P.kind === f.scenario.sheet, `${f.rel} 종류`, [P.kind]);
      ok(R.company === t.company && R.stack === t.stack && R.date === t.date, `${f.rel} 사업장·배출구·날짜`);
      const pairs = [['baro', t.atmPressure], ['o2', t.o2Avg], ['stdO2', t.standardO2 === '' || t.standardO2 == null ? undefined : Number(t.standardO2)], ['volL', t.gasVolumeYdL], ['temp', t.avgTm], ['dH', t.avgOrifice], ['stdL', t.vmStdSL]];
      for (const [k, v] of pairs) {
        if (v === undefined) { ok(R[k] === undefined || R[k] === null, `${f.rel} ${k} 없음`, R[k]); continue; }
        const same = await ev(([a, b, tl]) => window.H.near(a, b, tl), [R[k], v, tol]);
        ok(same, `${f.rel} ${k}`, { got: R[k] === undefined ? 'undefined' : typeof R[k] });
      }
    }
  }
  ok(revs.has('1e') && revs.has('1f'), '1e·1f 둘 다', [...revs]);
  const refuse = await ev(async () => {
    const { T } = window.H, out = {};
    const z = new JSZip(); z.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
    z.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>');
    z.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
    z.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>아무 표</t></is></c></row></sheetData></worksheet>');
    out.unknown = await T.parseSP('unknown.xlsx', await z.generateAsync({ type: 'uint8array' }));
    const ole = new Uint8Array(2048); ole.set([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]); out.xls = await T.parseSP('old.xls', ole);
    out.csv = await T.parseSP('rows.csv', new TextEncoder().encode('a,b\n1,2\n'));
    const s = atob(T.FILES['시험기록부_먼지.xlsx']), a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); out.own = await T.parseSP('own.xlsx', a);
    out.broken = await T.parseSP('broken.xlsx', new Uint8Array([0x50, 0x4B, 3, 4, 0, 0, 0]));
    const st = await window.H.parse('template/samplinglog-template-manualYd.xlsx', [{ sheet: '시료채취 작성', cell: 'K20', drop: true }]);
    const r20 = st.rows.find(r => r.row === 20), r19 = st.rows.find(r => r.row === 19);
    out.stale = { ok: st.ok, vol: r20 && r20.volL, msg: r20 && r20.msgs.join(), other: r19 && typeof r19.volL, fileMsg: st.msgs.length };
    const m = T.mergeSP([st]), hcl = m.rows.find(r => r.f === '시험기록부_염화수소.xlsx');
    out.stale.merged = hcl && !hcl.vals.volL; out.stale.rowMsg = hcl && hcl.msgsRows.join();
    return JSON.parse(JSON.stringify(out, (k, v) => k === 'hash' ? undefined : v));
  });
  ok(!refuse.unknown.ok && refuse.unknown.err === '시료채취기록부 파일 아님', '모르는 xlsx 거절', refuse.unknown.err);
  ok(!refuse.xls.ok && /2007/.test(refuse.xls.err), '.xls 거절', refuse.xls.err);
  ok(!refuse.csv.ok && /2007/.test(refuse.csv.err), '.csv 거절', refuse.csv.err);
  ok(!refuse.own.ok && refuse.own.fmt === 'own', '시험기록부 파일 거절', refuse.own.err);
  ok(!refuse.broken.ok, '깨진 zip 거절', refuse.broken.err);
  ok(refuse.stale.ok && refuse.stale.vol === null && /계산 안 된 파일/.test(refuse.stale.msg) && refuse.stale.other === 'number' && refuse.stale.fileMsg === 1, 'K 저장값 없음 → 그 줄 채취량만 안 씀', refuse.stale);
  ok(refuse.stale.merged && /계산 안 된 파일/.test(refuse.stale.rowMsg), 'K 저장값 없음 → 미리보기 알림', refuse.stale);

  // ── 2. 합치기 ──
  section = '2 합치기';
  const truth = rel => man.files.find(f => f.rel === rel).detail.truth;
  const tDust = truth('template/dust-auto-c2.xlsm'), oDust = truth('open/dust-auto-c2.xlsx'), tImp = truth('template/dust-imp2-c5.xlsm');
  const sc = async (name, fn, arg) => { section = '2 ' + name; const r = await ev(fn, arg); for (const [label, pass, detail] of r) ok(pass, label, detail); };
  // 공통: 넣기 → 되돌리기 = 넣기 전
  const undoCheck = `const before = H.snap(); const ap = T.applySP(m); C('넣기', !!ap, m.ready); const mid = H.snap(); C('넣기 뒤 바뀜', mid !== before); C('되돌리기', T.undoSP()); C('되돌리기 = 넣기 전', H.snap() === before, [before.length, H.snap().length]);`;

  await sc('작성용 통합+먼지', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('template/samplinglog-template-pick.xlsx'), dust = await H.parse('template/dust-auto-c2.xlsm');
    let m = T.mergeSP([log, dust]); const r = H.row(m, H.F.dust);
    C('파일 2개 씀', m.files.every(f => f.ok), m.files.map(f => f.msg));
    C('채취량 크게 다름 → 넣기 막힘', r.vals.volL.lvl === '크게 다름' && !r.vals.volL.win && !m.ready);
    C('크게 다름 상태', r.state.includes('크게 다름'));
    m = T.mergeSP([log, dust], undefined, { src: { [r.key + '|volL']: 0 } }); const q = H.row(m, H.F.dust);
    C('기록지 값 고르면 넣기 가능', m.ready && q.vals.volL.win.f === 'tpl-report');
    C('채취량 = 기록지', H.near(H.win(q, 'volL'), t.d.gasVolumeYdL)); C('온도 = 기록지', H.near(H.win(q, 'temp'), t.d.avgTm)); C('차압 = 기록지', H.near(H.win(q, 'dH'), t.d.avgOrifice));
    C('대기압', H.win(q, 'baro') === t.d.atmPressure && q.vals.baro.win.f === 'tpl-report' && q.vals.baro.lvl === ''); C('산소 = 기록지', H.near(H.win(q, 'o2'), t.d.o2Avg));
    C('시료번호·날짜 = 통합', H.win(q, 'no') === t.no && H.win(q, 'date') === t.d.date);
    C('새로 (값 넣기 켜진 기록부는 「채취값만 들어감」 없음)', q.state.includes('새로') && q.state.includes('채취값만 들어감') === !T.ENTRY[H.F.dust].on && H.row(m, H.F.hcl).state.includes('채취값만 들어감') === !T.ENTRY[H.F.hcl].on);
    const hcl = H.row(m, H.F.hcl); C('염화수소 = 통합', H.win(hcl, 'volL') === t.hcl.volumeL && H.win(hcl, 'gauge') === 27.2 && H.win(hcl, 'temp') === t.hcl.tempC && H.win(hcl, 'baro') === t.hcl.dayAtmPressure);
    C('염화수소 산소 = 제안만', !hcl.vals.o2 && (hcl.sug.o2 || []).some(s => H.near(s.v, t.d.o2Avg)));
    C('하이드라진·흡수액 = 기록부 없음', m.none.some(x => x.name === '하이드라진') && m.none.some(x => /흡수액/.test(x.why)));
    const inf = Object.fromEntries(m.info.filter(x => x.k !== 'sel').map(x => [x.k, x]));
    C('기본정보 제안 (빈 칸 체크)', inf.site.tick && inf.stack.v === 'S1' && inf.stack.tick && inf.sample.v === '2026-11-20' && inf.sample.tick);
    C('분석 항목 제안 (중금속·VOCs)', m.info.some(x => x.k === 'sel' && x.f === H.F.metal && x.tick) && m.info.some(x => x.k === 'sel' && x.f === H.F.voc && x.rows.length === 3));
    const before = H.snap(); const a = T.applySP(m); const E = T.entry(), I = T.info();
    C('넣기: 값 있는 기록부 모두', a && a.n === new Set(m.rows.filter(x => x.tick).map(x => x.f)).size && a.n >= 10, a && a.n);
    C('samp 저장 (먼지·염화수소·암모니아)', E.samp[H.F.dust].main.volL.f === 'tpl-report' && E.samp[H.F.hcl].main.gauge.v === 27.2 && E.samp[H.F.nh3].BA && E.samp[H.F.nh3].H2O2 && E.samp[H.F.nh3]['*'].baro);
    C('다른 값도 보관 (o)', (E.samp[H.F.dust].main.volL.o || []).some(o => o.f === 'tpl-log'));
    C('먼지 D3 = 0.4379229 m³', JSON.stringify(T.cellValue(H.F.dust, H.fld(H.F.dust, 'volM3'))) === JSON.stringify({ v: 0.4379229, s: 'sp' }) && H.fld(H.F.dust, 'volM3').c === '계산과정!D3');
    C('wb on · 날짜 (기본정보와 같으면 없음)', E.wb[H.F.dust].on && E.wb[H.F.dust].date === null && E.wb[H.F.h2s].date === '2026-11-21');
    C('기본정보 채움', I.site === t.d.company && I.stack === 'S1' && I.sample === '2026-11-20' && (I.sel[H.F.voc] || []).length === 3);
    C('job 파일 2개', E.job && E.job.files.length === 2 && E.job.site === t.d.company);
    C('되돌리기', T.undoSP()); C('되돌리기 = 넣기 전', H.snap() === before);
    return out; })()`), { d: tDust, no: '1120-GB-S1-P-1', hcl: man.files.find(f => f.rel === 'template/samplinglog-template-pick.xlsx').detail.rows.find(r => r.excelRow === 20) });

  await sc('공개용 통합+먼지', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('open/samplinglog-open-manualYd.xlsx'), dust = await H.parse('open/dust-auto-c2.xlsx');
    let m = T.mergeSP([log, dust]); let r = H.row(m, H.F.dust);
    C('채취량 크게 다름', r.vals.volL.lvl === '크게 다름' && !m.ready);
    m = T.mergeSP([log, dust], undefined, { src: { [r.key + '|volL']: 0 } }); r = H.row(m, H.F.dust);
    C('기록지 값 (±0.005)', m.ready && H.near(H.win(r, 'volL'), t.d.gasVolumeYdL, 0.005) && H.near(H.win(r, 'temp'), t.d.avgTm, 0.0050001) && H.near(H.win(r, 'dH'), t.d.avgOrifice, 0.005) && H.near(H.win(r, 'o2'), t.d.o2Avg, 0.005));
    C('출처 open-report', r.vals.volL.win.f === 'open-report' && r.vals.temp.win.f === 'open-report');
    C('통합 온도·차압 = 제안 (음수 표시)', r.sug.temp[0].v === 14.8 && !r.sug.temp[0].bad && r.sug.dH[0].v === -28.3 && r.sug.dH[0].bad === '음수');
    ${undoCheck}
    return out; })()`), { d: oDust });

  await sc('통합만', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('open/samplinglog-open-pick.xlsx'); const m = T.mergeSP([log]); const r = H.row(m, H.F.dust);
    C('넣기 가능', m.ready);
    C('입자상 온도·차압 비어 있음', !r.vals.temp && !r.vals.dH && !r.vals.o2);
    C('제안 온도 14.8 · 차압 −28.3 음수', r.sug.temp[0].v === 14.8 && r.sug.dH[0].v === -28.3 && r.sug.dH[0].bad === '음수');
    C('채취량 = 통합 (단위 확인)', H.win(r, 'volL') === 17.3 && r.vals.volL.win.f === 'open-log' && r.msgs.some(x => x.text === '단위 확인'));
    C('대기압 = 그날 줄', H.win(r, 'baro') === 758.3 && r.vals.baro.win.f === 'open-log');
    C('알림: 기록지 같이 넣기', m.hints.some(h => /시료채취기록부 파일/.test(h)));
    C('알림: 빈칸 0', m.hints.some(h => /0으로 계산/.test(h)));
    const before = H.snap(); T.applySP(m); const E = T.entry();
    C('제안 저장 (sug)', E.sug[H.F.dust].main.temp[0].v === 14.8 && E.sug[H.F.dust].main.dH[0].bad === '음수');
    C('온도 칸 비어 있음', T.cellValue(H.F.dust, H.fld(H.F.dust, 'temp')) === null);
    C('되돌리기', T.undoSP() && H.snap() === before);
    return out; })()`));

  await sc('기록지만', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const dust = await H.parse('template/dust-auto-c2-1e.xlsm'); const m = T.mergeSP([dust]); const r = H.row(m, H.F.dust);
    C('기록부 1종', m.rows.length === 1 && m.ready);
    C('1e 값', H.near(H.win(r, 'volL'), t.d.gasVolumeYdL) && H.win(r, 'baro') === t.d.atmPressure && H.near(H.win(r, 'o2'), t.d.o2Avg) && H.win(r, 'date') === t.d.date);
    C('시료번호 없음', !r.vals.no);
    const inf = Object.fromEntries(m.info.map(x => [x.k, x]));
    C('기본정보: 사업장·배출구(기록지 글)·채취일', inf.site.v === t.d.company && inf.stack.v === t.d.stack && inf.sample.v === t.d.date);
    ${undoCheck}
    return out; })()`), { d: truth('template/dust-auto-c2-1e.xlsm') });

  await sc('날짜 다른 먼지 기록지 둘', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('template/samplinglog-template-pick.xlsx'), a = await H.parse('template/dust-auto-c2.xlsm');
    const b = await H.parse('template/dust-imp2-c5.xlsm', [{ sheet: '기록지', cell: 'C8', num: H.serial('2026-11-21') }], 'dust-2.xlsm');
    C('바꾼 날짜 읽음', b.date === '2026-11-21');
    let m = T.mergeSP([log, a, b]); const pk = m.picks['rep|dust'];
    C('어느 기록지? 고르기 2개', pk && pk.options.length === 2, pk);
    C('기본 = 통합 줄 날짜', pk.value === '2026-11-20' && pk.def === '2026-11-20');
    let r = H.row(m, H.F.dust); m = T.mergeSP([log, a, b], undefined, { src: { [r.key + '|volL']: 0 } }); r = H.row(m, H.F.dust);
    C('기본 기록지 값', H.near(H.win(r, 'volL'), t.a.gasVolumeYdL) && !r.state.includes('날짜 다름'));
    m = T.mergeSP([log, a, b], undefined, { rep: { dust: '2026-11-21' }, src: { [r.key + '|volL']: 0 } }); r = H.row(m, H.F.dust);
    C('다른 기록지 고름 → 날짜 다름', H.near(H.win(r, 'volL'), t.b.gasVolumeYdL) && r.state.includes('날짜 다름'), r.state);
    ${undoCheck}
    C('고른 기록지 저장 (wb.pick.rep)', (() => { T.applySP(m); const v = T.entry().wb[H.F.dust].pick.rep; T.undoSP(); return v === '2026-11-21'; })());
    return out; })()`), { a: tDust, b: tImp });

  await sc('다른 사업장', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('template/samplinglog-template-pick.xlsx'), dust = await H.parse('template/dust-auto-c2.xlsm', [{ sheet: '기록지', cell: 'C5', str: '가람산업(주)' }], 'other.xlsm');
    C('바꾼 사업장 읽음', dust.company === '가람산업(주)');
    let m = T.mergeSP([log, dust]); const r = H.row(m, H.F.dust);
    C('빨간 알림', m.banner.some(x => x.bad && /사업장/.test(x.text)) && !m.ready);
    m = T.mergeSP([log, dust], undefined, { go: true, src: { [r.key + '|volL']: 0 } });
    C('「이 파일로 계속」 뒤 넣기 가능', m.ready && m.go);
    H.reset({ site: '가람산업(주)' }); const m2 = T.mergeSP([log]);
    C('기본정보 사업장과 다름 → 알림', m2.banner.some(x => x.bad && /기본정보/.test(x.text)) && !m2.ready);
    C('사업장 제안 체크 안 함 (지금 값 표시)', m2.info.some(x => x.k === 'site' && !x.tick && x.cur === '가람산업(주)'));
    H.reset({ site: '견본산업(주)', sample: '2026-11-19', stack: '' }); const m3 = T.mergeSP([log]);
    C('같은 사업장·가까운 날짜 → 알림 없음', !m3.banner.length && m3.ready);
    C('채운 칸은 체크 안 함, 빈 칸은 체크', m3.info.some(x => x.k === 'sample' && !x.tick && x.cur === '2026-11-19') && !m3.info.some(x => x.k === 'site') && m3.info.some(x => x.k === 'stack' && x.tick));
    const before = H.snap(); T.applySP(m3); const I = T.info();
    C('채운 칸 그대로 · 빈 칸만 채움', I.sample === '2026-11-19' && I.stack === 'S1');
    C('기록부 날짜 = 기본정보와 다르면 적음', T.entry().wb[H.F.dust].date === '2026-11-20');
    C('되돌리기', T.undoSP() && H.snap() === before);
    return out; })()`));

  await sc('다른 배출구 기록지', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('template/samplinglog-template-pick.xlsx'), dust = await H.parse('template/dust-auto-c2.xlsm', [{ sheet: '기록지', cell: 'C6', str: '9번 굴뚝' }], 'other-stack.xlsm');
    C('바꾼 배출구 읽음', dust.stack === '9번 굴뚝');
    let m = T.mergeSP([log, dust]);
    C('배출구 확인 알림 (빨강 아님) → 넣기 막힘', m.banner.length === 1 && !m.banner[0].bad && /배출구 확인/.test(m.banner[0].text) && !m.ready);
    C('다른 배출구 기록지 산소는 가스 기록부에 제안 안 함', !(H.row(m, H.F.hcl).sug.o2 || []).length);
    const r = H.row(m, H.F.dust); m = T.mergeSP([log, dust], undefined, { go: true, src: { [r.key + '|volL']: 0 } });
    C('「이 파일로 계속」 뒤 넣기 가능', m.ready);
    return out; })()`));

  await sc('PAHs 기록지', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const f = T.SP_ROWS.find(x => x.row === 41).file;
    const log = await H.parse('template/samplinglog-template-pick.xlsx'), a = await H.parse('template/pahs-auto-rect.xlsm'), b = await H.parse('open/pahs-imp2-c2.xlsx'), c = await H.parse('template/pahs-imp2-c2.xlsm');
    C('PAHs 기록지 알아봄 (작성용·공개용)', a.kind === 'pahs' && b.kind === 'pahs' && c.kind === 'pahs', [a.kind, b.kind, c.kind]);
    let m = T.mergeSP([log, a]); let r = H.row(m, f);
    C('41행 → PAHs 기록부', !!r && r.rows.includes(41));
    m = T.mergeSP([log, a], undefined, { src: { [r.key + '|volL']: 0 } }); r = H.row(m, f);
    C('채취량·온도·차압 = 기록지', m.ready && r.vals.volL.win.f === 'tpl-report' && H.near(H.win(r, 'volL'), t.a.gasVolumeYdL) && H.near(H.win(r, 'temp'), t.a.avgTm) && H.near(H.win(r, 'dH'), t.a.avgOrifice));
    const m2 = T.mergeSP([log, a, c]), p = m2.picks['rep|pahs'];
    C('같은 날 작성용 PAHs 기록지 둘 → 어느 기록지?', p && p.options.length === 2, p && p.options.length);
    const b2 = await H.parse('open/pahs-auto-rect.xlsx'), m3 = T.mergeSP([a, b2]), r3 = H.row(m3, f);
    C('같은 기록지의 작성용·공개용 → 작성용 먼저, 차이 없음', r3 && r3.vals.volL.win.f === 'tpl-report' && r3.vals.volL.lvl === '' && r3.vals.volL.list.some(s => s.f === 'open-report') && !m3.picks['rep|pahs'], r3 && [r3.vals.volL.lvl, Object.keys(m3.picks)]);
    return out; })()`), { a: truth('template/pahs-auto-rect.xlsm') });

  await sc('직접 넣은 온도 뒤 다시 넣기', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('template/samplinglog-template-pick.xlsx'), dust = await H.parse('template/dust-auto-c2.xlsm'), od = await H.parse('open/dust-auto-c2.xlsx');
    const key = H.F.dust + '|main';
    T.applySP(T.mergeSP([log, dust], undefined, { src: { [key + '|volL']: 0 } }));
    const F3 = H.fld(H.F.dust, 'temp').c, E0 = T.entry(); E0.wb[H.F.dust].vals[F3] = { v: 25, s: 't' }; T.setEntry(E0);
    C('직접 넣은 값이 먼저', T.cellValue(H.F.dust, H.fld(H.F.dust, 'temp')).v === 25);
    const again = T.mergeSP([log, dust]);
    C('같은 파일 다시 → 이미 넣은 파일', again.files.every(f => !f.ok && f.msg === '이미 넣은 파일') && !again.rows.length);
    const twice = T.mergeSP([od, od]); C('한 번에 같은 파일 둘', twice.files[0].ok && twice.files[1].msg === '이미 넣은 파일');
    let m = T.mergeSP([od]); let r = H.row(m, H.F.dust);
    C('충돌 줄: 지금 값 유지 (기본)', r.vals.temp.conflict && r.vals.temp.conflict.keep && r.vals.temp.conflict.typed === 25 && r.state.includes('지금 값 유지'));
    C('먼저 넣은 값과 다르면 바뀜', r.vals.volL.st === '바뀜' && r.vals.temp.st === '바뀜');
    const before = H.snap(); T.applySP(m);
    C('유지: 직접 넣은 25 그대로', T.cellValue(H.F.dust, H.fld(H.F.dust, 'temp')).v === 25 && T.entry().samp[H.F.dust].main.temp.f === 'open-report');
    C('job 파일 3개', T.entry().job.files.length === 3);
    C('되돌리기', T.undoSP() && H.snap() === before);
    m = T.mergeSP([od], undefined, { keep: { [key + '|temp']: 'new' } }); r = H.row(m, H.F.dust);
    C('새 값 고름', r.vals.temp.conflict && !r.vals.temp.conflict.keep);
    T.applySP(m); const cv = T.cellValue(H.F.dust, H.fld(H.F.dust, 'temp'));
    C('새 값: 직접 넣은 값 지우고 스택파일럿 값', cv.s === 'sp' && H.near(cv.v, t.temp, 0.005));
    C('되돌리기: 직접 넣은 값 돌아옴', T.undoSP() && H.snap() === before && T.cellValue(H.F.dust, H.fld(H.F.dust, 'temp')).v === 25);
    return out; })()`), { temp: oDust.avgTm });

  await sc('금속 두 날짜', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('template/samplinglog-template-pick.xlsx');
    let m = T.mergeSP([log]); let pk = m.picks.metals;
    C('금속 시료 고르기 2개', pk && pk.options.length === 2, pk);
    C('기록지 없음 → 줄 많은 쪽', pk.def === '1120-GB-S1-M-1|2026-11-20');
    const met = await H.parse('template/metal-auto-c2.xlsm', [{ sheet: '기록지', cell: 'C8', num: H.serial('2026-11-21') }], 'metal-2.xlsm');
    C('바꾼 날짜 읽음', met.date === '2026-11-21');
    m = T.mergeSP([log, met]); pk = m.picks.metals;
    C('기본 = 금속 기록지 날짜', pk.def === '1121-GB-S1-M-1|2026-11-21' && pk.value === pk.def);
    let mt = H.row(m, H.F.metal), as = H.row(m, H.F.as);
    C('중금속 = 고른 시료', H.win(mt, 'no') === '1121-GB-S1-M-1' && mt.rows.join() === '31');
    C('비소 행 32 빠짐 (다른 날)', !as || !as.rows.includes(32));
    m = T.mergeSP([log, met], undefined, { metals: '1120-GB-S1-M-1|2026-11-20' }); mt = H.row(m, H.F.metal); as = H.row(m, H.F.as);
    C('다른 시료 고름: 중금속·비소 같이', H.win(mt, 'no') === '1120-GB-S1-M-1' && H.win(as, 'no') === '1120-GB-S1-M-1' && mt.rows.join() === '25' && as.rows.join() === '32', [mt.rows, as && as.rows]);
    C('비소 가스상(33) = 입자상과 같은 채취 → 안 씀', !m.rows.some(r => r.rows.includes(33)));
    C('기록지 날짜 다름 표시', mt.state.includes('날짜 다름'));
    const P = { metals: '1120-GB-S1-M-1|2026-11-20', src: {} }; for (const r of m.rows) for (const [k, c] of Object.entries(r.vals)) if (c.lvl === '크게 다름') P.src[r.key + '|' + k] = 0;
    m = T.mergeSP([log, met], undefined, P);
    C('분석 항목 제안 = 고른 시료 금속', m.info.some(x => x.k === 'sel' && x.f === H.F.metal && x.v === '구리화합물'), m.info.filter(x => x.k === 'sel').map(x => x.v));
    const before = H.snap(); T.applySP(m); const E = T.entry();
    C('wb.pick.metals 둘 다', E.wb[H.F.metal].pick.metals === P.metals && E.wb[H.F.as].pick.metals === P.metals);
    C('되돌리기', T.undoSP() && H.snap() === before);
    return out; })()`));

  await sc('암모니아 두 날', new Function('t', `return (async () => { const H = window.H, T = H.T, out = [], C = (l, p, d) => out.push([l, !!p, d]);
    H.reset();
    const log = await H.parse('template/samplinglog-template-pick.xlsx');
    let m = T.mergeSP([log]); const id = 'baro|' + H.F.nh3, pk = m.picks[id];
    C('대기압 하나만: 고르기 2개', pk && pk.options.length === 2, pk);
    C('기본 = 첫 흡수액(BA) 날', pk.value === '2026-11-21' && m.shared[H.F.nh3].baro === 761.9);
    C('두 흡수액 값', H.win(H.row(m, H.F.nh3, 'BA'), 'volL') === 56.51 && H.win(H.row(m, H.F.nh3, 'H2O2'), 'temp') === 17);
    const mt = T.mergeSP([log], undefined, { tick: { [H.F.nh3 + '|BA']: false } });
    C('BA 빼면 고르기 없음', !mt.picks[id] && mt.shared[H.F.nh3].baro === 758.3);
    m = T.mergeSP([log], undefined, { baro: { [H.F.nh3]: '2026-11-20' } });
    C('다른 날 고름', m.shared[H.F.nh3].baro === 758.3);
    const before = H.snap(); T.applySP(m); const E = T.entry();
    C('I4 = 고른 날 대기압', E.samp[H.F.nh3]['*'].baro.v === 758.3 && E.wb[H.F.nh3].pick.baroDay === '2026-11-20');
    C('I4 칸 값', T.cellValue(H.F.nh3, H.fld(H.F.nh3, 'baro', '*')).v === 758.3);
    C('되돌리기', T.undoSP() && H.snap() === before);
    return out; })()`));

  // ── 3. 단위 ──
  section = '3 단위';
  const u = await ev(async () => {
    const H = window.H, T = H.T; H.reset();
    const log = await H.parse('template/samplinglog-template-manualYd.xlsx'); T.applySP(T.mergeSP([log]));
    const j3 = H.fld(H.F.hcl, 'gauge'), h3 = H.fld(H.F.h2s, 'gauge'), d3 = H.fld(H.F.dust, 'volM3');
    const r = { j3c: j3.c, j3u: j3.u, j3: T.cellValue(H.F.hcl, j3), src: T.entry().samp[H.F.hcl].main.gauge.v,
      h3c: h3.c, h3u: h3.u, h3: T.spValue(h3, { gauge: { v: 27.2 } }), d3c: d3.c, d3: T.spValue(d3, { volL: { v: 437.9229 } }),
      vol: T.cellValue(H.F.hcl, H.fld(H.F.hcl, 'volL')), m3: T.spValue(d3, { volL: { v: 17 } }) };
    T.undoSP(); return r;
  });
  ok(u.src === 27.2, '염화수소 20행 27.2 mmH₂O 저장 (원래 단위)', u.src);
  ok(u.j3c === '계산과정!J3' && /mmhg/i.test(u.j3u) && u.j3 && u.j3.v === 2 && typeof u.j3.v === 'number', '염화수소 J3 = 2 mmHg (숫자)', u.j3);
  ok(u.h3c === '계산과정!H3' && /mmh2o/i.test(u.h3u) && u.h3 === 27.2, '황화수소 H3 mmH₂O 그대로', u.h3);
  ok(u.d3c === '계산과정!D3' && u.d3 === 0.4379229, '먼지 D3 = 0.4379229 m³', u.d3);
  ok(u.vol && typeof u.vol.v === 'number' && u.m3 === 0.017, 'L 칸 그대로 · m³ 칸 ÷ 1000', [u.vol, u.m3]);

  // ── 4. 어긋남 ──
  section = '4 어긋남';
  const SP = await ev(() => ({ rows: window.H.T.SP_ROWS, files: Object.keys(window.H.T.ENTRY) }));
  const src = appJsx || path.join(__dirname, '..', '..', '..', 'src', 'App.jsx');
  const app = fs.readFileSync(src, 'utf8');
  const arr = app.match(/const SAMPLING_LOG_SUBSTANCES = (\[[\s\S]*?\n\]);/)[1], s2l = app.match(/const SHEET_TO_LOG_ROWS = (\{[^}]*\});/)[1];
  // App.jsx 는 이 저장소의 원본 (시험만 읽음): 배열 글자를 그대로 계산
  const SUBS = new Function('SAMPLING_LOG_BAG_OR_TUBE', 'return ' + arr)(['흡착관', '테들러백']), S2L = new Function('return ' + s2l)();
  ok(SUBS.length === SP.rows.length, 'SP_ROWS 줄 수 = App.jsx', [SUBS.length, SP.rows.length]);
  for (const s of SUBS) {
    const x = SP.rows.find(y => y.row === s.row);
    ok(x && x.name === s.name && x.kind === s.kind && (x.same ?? null) === (s.sameAs ?? null), `${s.row}행 ${s.name}`, x);
    if (x && x.file) ok(SP.files.includes(x.file), `${s.row}행 기록부 있음`, x.file);
    if (x && x.forms) for (const fs2 of Object.values(x.forms)) for (const f of fs2) ok(SP.files.includes(f), `${s.row}행 이름 꼴 기록부 있음`, f);
  }
  for (const [k, rows] of Object.entries(S2L)) ok(SP.rows.filter(x => x.report === k).map(x => x.row).join() === rows.join(), `기록지 ${k} 줄 = SHEET_TO_LOG_ROWS`, SP.rows.filter(x => x.report === k).map(x => x.row));
  const covered = new Set(SP.rows.flatMap(x => [x.file, ...Object.values(x.forms || {}).flat()]).filter(Boolean));
  ok(SP.files.every(f => covered.has(f)), '19종 모두 SP_ROWS 에 있음', SP.files.filter(f => !covered.has(f)));
  const names = SUBS.filter(s => (s.row >= 25 && s.row <= 31) || (s.row >= 42 && s.row <= 53)).map(s => ({ name: s.name, file: SP.rows.find(y => y.row === s.row).file }));
  ok(names.length === 19, '금속·VOC 이름 19개', names.length);
  const res = await ev(ns => ns.map(n => { const it = window.H.T.itemOf({ name: n.name }); return { n: n.name, it, inFile: !!it && window.H.T.DATA.some(d => d.file === n.file && d.item === it) }; }), names);
  for (const r of res) ok(r.it && r.inFile, `itemOf ${r.n}`, r.it);

  // ── 5. 화면 ──
  section = '5 화면';
  await p.setViewportSize({ width: 375, height: 800 });
  await ev(() => { window.H.reset(); }); await p.reload(); await p.waitForFunction(() => window.__labTest);
  await p.evaluate(x => { window.__fx = x; }, fx); await p.evaluate(pageHelpers);
  await p.waitForSelector('#spDrop');
  const tmp = fs.mkdtempSync(path.join(require('os').tmpdir(), 'spui-'));
  const fa = path.join(tmp, 'samplinglog-template-pick.xlsx'), fb = path.join(tmp, 'dust-auto-c2.xlsm');
  fs.copyFileSync(path.join(dir, 'template/samplinglog-template-pick.xlsx'), fa); fs.copyFileSync(path.join(dir, 'template/dust-auto-c2.xlsm'), fb);
  const h44 = async sel => p.$$eval(sel, els => els.filter(e => e.offsetParent).map(e => [e.id || e.textContent.trim(), Math.round(e.getBoundingClientRect().height)]).filter(x => x[1] < 44));
  ok(!(await h44('#spDrop button')).length, '카드 단추 44 px', await h44('#spDrop button'));
  await p.setInputFiles('#spFile', [fa, fb]);
  await p.waitForFunction(() => document.querySelector('#modal.open .spv'), null, { timeout: 60000 });
  ok(await p.textContent('#modalTitle') === '시료채취기록부 자료 확인', '창 제목');
  ok(await p.$eval('#spApply', e => e.disabled), '크게 다름 → 넣기 막힘');
  ok((await p.$$eval('.sptab .pill', els => els.map(e => e.textContent))).includes('크게 다름'), '크게 다름 표시');
  const over = () => p.evaluate(() => [document.documentElement.scrollWidth, ...[...document.querySelectorAll('#modal .spv, #modal .spv *')].filter(e => e.offsetParent && e.getBoundingClientRect().right > window.innerWidth + 1).slice(0, 3).map(e => e.className || e.tagName)]);
  const o1 = await over(); ok(o1[0] <= 375 && o1.length === 1, '375 px 가로 넘침 없음', o1);
  const small = await h44('.spv button'); ok(!small.length, '창 단추 44 px', small);
  await p.check(`input[data-sp-src="${'시험기록부_먼지.xlsx|main|volL'}"][value="0"]`);
  await p.waitForFunction(() => !document.querySelector('#spApply').disabled);
  ok(true, '고르면 넣기 가능');
  await p.click('#spApply');
  await p.waitForFunction(() => !document.querySelector('#modal.open'));
  const toastT = await p.evaluate(() => (document.querySelector('#toast') || {}).textContent || '');
  ok(/기록부 \d+종에 채취 값 넣음 · 빈 칸 \d+곳/.test(toastT), '알림 글', toastT);
  const st = await ev(() => ({ files: (window.H.T.entry().job || { files: [] }).files.length, card: document.querySelector('#spMsg').textContent, undo: !!document.querySelector('#spUndo'), d3: window.H.T.cellValue('시험기록부_먼지.xlsx', window.H.fld('시험기록부_먼지.xlsx', 'volM3')) }));
  ok(st.files === 2 && /넣은 파일 2개/.test(st.card) && st.undo, '카드: 넣은 파일 2개 · 되돌리기', st);
  ok(st.d3 && st.d3.v === 0.4379229, '먼지 D3 (화면으로 넣기)', st.d3);
  await p.reload(); await p.waitForFunction(() => window.__labTest);
  ok(await p.evaluate(() => (window.__labTest.entry().job || { files: [] }).files.length === 2), '새로 열어도 남음');
  await p.click('#spUndo');
  await p.waitForFunction(() => !document.querySelector('#spUndo'));
  ok(await p.evaluate(() => window.__labTest.entry().job === null && !Object.keys(window.__labTest.entry().samp).length), '되돌리기 (화면)');
  fs.rmSync(tmp, { recursive: true, force: true });

  section = '페이지';
  ok(!errs.length, '페이지 오류 없음', errs.slice(0, 3));

  // ── 6. LABVAULT 안 (srcdoc 틀: 주소 #이 없어 __LABFORM_TEST 를 미리 넣음) ──
  if (vault) {
    section = '6 LABVAULT';
    const vc = await b.newContext({ viewport: { width: 375, height: 800 } });
    await vc.addInitScript(() => { if (location.href.startsWith('about:srcdoc')) window.__LABFORM_TEST = true; });
    const vp = await vc.newPage(); const verrs = []; vp.on('pageerror', e => verrs.push(String(e))); vp.on('dialog', d => d.accept());
    await vp.goto(pathToFileURL(path.resolve(vault)).href + '#app=labform');
    let fr = null;
    for (let i = 0; i < 120 && !fr; i++) { fr = vp.frames().find(f => f !== vp.mainFrame() && f.url().startsWith('about:srcdoc')); if (!fr) await vp.waitForTimeout(500); }
    ok(!!fr, '틀 찾음');
    if (fr) {
      await fr.waitForFunction(() => window.__labTest && window.__labTest.parseSP, null, { timeout: 120000 });
      await fr.evaluate(x => { window.__fx = x; }, fx); await fr.evaluate(pageHelpers);
      ok(await fr.evaluate(() => window.top !== window), '틀 안에서 돎');
      const fm = await fr.evaluate(async rels => { const out = []; for (const r of rels) { const P = await window.H.parse(r); out.push([r, P.ok, P.fmt]); } return out; }, man.files.map(f => f.rel));
      for (const [rel, okk, fmt] of fm) ok(okk && fmt === FMT[man.files.find(f => f.rel === rel).format], `${rel} 형식 (틀)`, fmt);
      await fr.evaluate(() => window.H.reset());
      const tmp2 = fs.mkdtempSync(path.join(require('os').tmpdir(), 'spvault-'));
      const ga = path.join(tmp2, 'samplinglog-template-pick.xlsx'), gb = path.join(tmp2, 'dust-auto-c2.xlsm');
      fs.copyFileSync(path.join(dir, 'template/samplinglog-template-pick.xlsx'), ga); fs.copyFileSync(path.join(dir, 'template/dust-auto-c2.xlsm'), gb);
      await fr.waitForSelector('#spDrop');
      await fr.setInputFiles('#spFile', [ga, gb]);
      await fr.waitForFunction(() => document.querySelector('#modal.open .spv'), null, { timeout: 60000 });
      ok(await fr.textContent('#modalTitle') === '시료채취기록부 자료 확인', '창 제목 (틀)');
      const ov = await fr.evaluate(() => [document.documentElement.scrollWidth, window.innerWidth]);
      ok(ov[0] <= ov[1], '틀 가로 넘침 없음', ov);
      await fr.check('input[data-sp-src="시험기록부_먼지.xlsx|main|volL"][value="0"]');
      await fr.waitForFunction(() => !document.querySelector('#spApply').disabled);
      await fr.click('#spApply');
      await fr.waitForFunction(() => !document.querySelector('#modal.open'));
      const st = await fr.evaluate(() => ({ files: (window.H.T.entry().job || { files: [] }).files.length, d3: window.H.T.cellValue('시험기록부_먼지.xlsx', window.H.fld('시험기록부_먼지.xlsx', 'volM3')), undo: !!document.querySelector('#spUndo') }));
      ok(st.files === 2 && st.undo && st.d3 && st.d3.v === 0.4379229, '넣기 (틀): 파일 2개 · 먼지 D3', st);
      await fr.click('#spUndo');
      await fr.waitForFunction(() => !document.querySelector('#spUndo'));
      ok(await fr.evaluate(() => window.__labTest.entry().job === null), '되돌리기 (틀)');
      fs.rmSync(tmp2, { recursive: true, force: true });
    }
    ok(!verrs.length, 'LABVAULT 페이지 오류 없음', verrs.slice(0, 3));
    await vc.close();
  }
  await b.close();
  const by = {}; for (const r of results) { const k = r.section.split(' ')[0]; by[k] = by[k] || [0, 0]; by[k][r.pass ? 0 : 1]++; }
  for (const [k, [a, f]] of Object.entries(by)) console.log(`${k}: 통과 ${a} · 실패 ${f}`);
  const bad = results.filter(r => !r.pass).length;
  console.log(bad ? `시험 실패 ${bad}/${results.length}` : `시험 통과 ${results.length}/${results.length}`); process.exit(bad ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
