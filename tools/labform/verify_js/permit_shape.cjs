// 허가증 읽기(표 모양): 지어낸 허가증 PDF를 만들어 실제로 읽음 — 글자가 있는 PDF 그대로 / 스캔 흉내(쪽의 글자·괘선을 글자 인식 결과 꼴로)
//   ① 배출구 번호에 「#」가 없는 허가증(「A1」「A1호」「A-1」「배출구 1」「제1호」「No.1」「1」「A101201」「1호 배출구」): 배출구마다 제 물질·제 기준 (예전: 첫 배출구 하나에 모두 붙고 같은 물질은 첫 기준만 남음)
//      자가측정 표의 TMS 도 그 배출구·그 물질에만 · TMS 글자가 없으면(「월 2회」·「연속측정」뿐) TMS 로 잡지 않음
//   ② 단위 열이 없는 허가배출기준 표: 읽고, 단위는 기준 칸·머리글에 적힌 것 → 없으면 물질목록 단위 + 확인 표시 · 기간 열 둘 · 최대배출기준 열은 읽지 않음
//      머리글이 「허가배출기준」이 아닌 표·배출구 열이 없는 요약표는 읽지 않음(앞 배출구에 붙지 않음)
//   ③ 스캔본: 표가 다음 쪽으로 넘어갈 때 뒤쪽 물질(금속)이 그 배출구에 그대로 (예전: 셋째 배출구의 뒤쪽 금속이 빠지거나 다음 배출구에 붙음)
//   ④ 요즘 물질 이름(다이클로로메테인·트라이클로로에틸렌·1,2-다이클로로에테인·아크릴로나이트릴 …)이 제 물질로 (예전: 읽히지 않거나 트라이클로로에틸렌의 기준이 테트라클로로에틸렌으로 감) · 물질목록에 없는 비슷한 이름은 어느 물질에도 붙지 않음
//   node permit_shape.cjs <성적서발급시스템.html> [머리글자]      (사업장·값 모두 지어낸 것: 가람산업(주) · 오설록)
const { chromium } = require('playwright'), path = require('path'), { pathToFileURL } = require('url');
const CSS = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 30px;table-layout:fixed}th,td{border:1px solid #000;padding:6px;text-align:center}</style>';
const cell = (x, tag) => x === null ? '' : typeof x === 'object' ? `<${tag}${x.n ? ` rowspan="${x.n}"` : ''}${x.c ? ` colspan="${x.c}"` : ''}>${x.t}</${tag}>` : `<${tag}>${x}</${tag}>`;
const T = (h, rows) => `<table>${(Array.isArray(h[0]) ? h : [h]).map(hr => `<tr>${hr.map(x => cell(x, 'th')).join('')}</tr>`).join('')}${rows.map(r => `<tr>${r.map(x => cell(x, 'td')).join('')}</tr>`).join('')}</table>`;
const cover = '<h2>배출시설등 설치·운영 허가 검토 결과서</h2><table><tr><td>사업장명</td><td>가람산업(주)</td><td>대표자</td><td>오설록</td></tr></table><p>일반 사항을 적은 쪽</p><div style="page-break-after:always"></div>';
const NM = { dust: '먼지', so2: '황산화물', nox: '질소산화물', hcl: '염화수소', cu: '구리화합물', zn: '아연화합물', cr: '크롬화합물', ni: '니켈화합물', pb: '납화합물', cd: '카드뮴화합물', be: '베릴륨화합물', hg: '수은화합물', as: '비소화합물' };
const V0 = { dust: '10(12)', so2: '30(12)', nox: '70(12)', hcl: '5(12)', cu: '3.2', zn: '3.2', cr: '0.15(12)', ni: '1.0', pb: '0.016(12)', cd: '0.016(12)', be: '0.05(12)', hg: '0.01', as: '0.5' };
const U = k => /so2|nox|hcl|^as$/.test(k) ? 'ppm' : '㎎/S㎥';
const val = (k, i) => i ? V0[k].replace(/^[\d.]+/, v => String(+(v * (i + 1)).toFixed(6))) : V0[k];   // 배출구마다 다른 기준 (첫 배출구는 적힌 그대로: 「1.0」)
const UH = ['배출구', '오염물질', '단위', '허가배출기준', '비고'], NH = ['배출구', '오염물질', '허가배출기준', '비고'];
const C = [];
// codes: 배출구 칸 글 · sets(i): 그 배출구의 물질 id들 · o.row(k, i): 물질 줄의 칸들 · o.self: 자가측정 표의 주기 글(code 순번, 물질 id)
const mk = (id, name, codes, sets, o = {}) => { const S = codes.map((c, i) => sets(i));
  const lim = (cs, off = 0) => T(o.head || UH, cs.flatMap((c, j) => S[j + off].map((k, n) => [n ? null : { t: c, n: S[j + off].length }, ...(o.row ? o.row(k, j + off) : [NM[k], U(k), val(k, j + off), ''])])));
  const html = CSS + cover + '<h3>3. 허가배출기준</h3>' + (o.each ? codes.map((c, i) => lim([c], i)).join('') : lim(codes)) + (o.after || '')
    + '<div style="page-break-after:always"></div><h3>5. 자가측정</h3>' + T(['배출구', '오염물질', '측정주기', '비고'], codes.flatMap((c, i) => S[i].map((k, n) => [n ? null : { t: (o.selfCode || (x => x))(c), n: S[i].length }, NM[k], (o.self || (() => '월 2회'))(i, k), ''])));
  const want = {}; (o.codesRead || codes).forEach((c, i) => { want[c] = Object.fromEntries(S[i].map(k => [k, (o.want || (v => [v]))(val(k, i), k, i)])); });
  C.push({ id, name, html, want: o.none ? {} : want, tms: o.tms || {}, unit: o.unit, check: o.check, ask: o.ask }); };
const SET3 = i => [['dust', 'nox', 'pb'], ['dust', 'hcl', 'cd'], ['dust', 'so2', 'ni', 'pb']][i];
const tms3 = (i, k) => i === 0 && /dust|nox/.test(k) ? 'TMS' : i === 2 && k === 'so2' ? '연속측정(TMS)' : '월 2회', TMS3 = c => ({ [c[0]]: ['dust', 'nox'], [c[2]]: ['so2'] });
// ① 「#」 없는 배출구 번호
for (const [k, f, rd] of [['A1', i => `A${i}`], ['A1호', i => `A${i}호`], ['A-1', i => `A-${i}`], ['배출구 1', i => `배출구 ${i}`, i => `배출구${i}`], ['제1호', i => `제${i}호`], ['No.1', i => `No.${i}`], ['1', i => `${i}`], ['A101201', i => `A10120${i}`], ['1호 배출구', i => `${i}호 배출구`, i => `${i}호배출구`], ['A1 (소각시설)', i => `A${i}<br>(소각시설)`, i => `A${i}`]]) {
  const codes = [1, 2, 3].map(f), read = [1, 2, 3].map(rd || f); mk('A', `「#」 없는 배출구 번호 「${k}」 셋 · 자가측정 표에 TMS`, codes, SET3, { codesRead: read, self: tms3, tms: TMS3(read) }); }
mk('A', '「A-1호」, 자가측정 표에는 「A1」', ['A-1호', 'A-2호', 'A-3호'], SET3, { self: tms3, selfCode: c => c.replace(/-|호/g, ''), tms: TMS3(['A-1호', 'A-2호', 'A-3호']) });
mk('A', '「1」「2」「3」, 자가측정 표에는 「#1」', ['1', '2', '3'], SET3, { self: tms3, selfCode: c => '#' + c, tms: TMS3(['1', '2', '3']) });
mk('A', '「A1」 TMS 글자 없음(모두 「월 2회」) → TMS 아님', ['A1', 'A2', 'A3'], SET3, {});
mk('A', '「A1」 「연속측정」뿐(TMS 글자 없음) → TMS 아님 (「TMS 확인」 표시만)', ['A1', 'A2', 'A3'], SET3, { self: (i, k) => k === 'dust' ? '연속측정' : '월 2회', ask: true });
mk('A', '「#A1」(예전부터 읽던 꼴) 그대로', ['#A1', '#A2', '#A3'], SET3, { self: tms3, tms: TMS3(['#A1', '#A2', '#A3']) });
// ② 단위 열이 없는 표
const H3 = ['#A1', '#A2', '#A3'], MU = k => (U(k) === 'ppm' ? 'ppm' : 'mg/Sm³');
mk('B', '단위 열 없음 (기준 숫자만) → 물질목록 단위 + 확인 표시', H3, SET3, { head: NH, row: (k, i) => [NM[k], val(k, i), ''], unit: MU, check: true });
mk('B', '단위 열 없음, 「#」도 없음', ['A1', 'A2', 'A3'], SET3, { head: NH, row: (k, i) => [NM[k], val(k, i), ''], unit: MU, check: true });
mk('B', '단위 열 없음, 기준 칸에 단위가 같이 적힘 「0.016(12) ㎎/S㎥」', H3, SET3, { head: NH, row: (k, i) => [NM[k], val(k, i) + ' ' + U(k), ''], unit: MU, check: false });
mk('B', '단위 열 없음, 머리글에 단위 「허가배출기준(㎎/S㎥)」', H3, () => ['dust', 'pb', 'cd'], { head: ['배출구', '오염물질', '허가배출기준(㎎/S㎥)', '비고'], row: (k, i) => [NM[k], val(k, i), ''], unit: () => 'mg/Sm³', check: false });
mk('B', '단위 열 없음, 기간 열 둘', H3, SET3, { head: [[{ t: '배출구', n: 2 }, { t: '오염물질', n: 2 }, { t: '허가배출기준', c: 2 }, { t: '비고', n: 2 }], ['~’26.12', '’27.1~']], row: (k, i) => [NM[k], val(k, i), val(k, i + 3), ''], want: (v, k, i) => [v, val(k, i + 3)], unit: MU });
mk('B', '단위 열 없음, 「최대배출기준」 열이 옆에 (읽지 않음)', H3, SET3, { head: ['배출구', '오염물질', '최대배출기준', '허가배출기준', '비고'], row: (k, i) => [NM[k], '99', val(k, i), ''], unit: MU });
mk('B', '단위 열 없음, 머리글이 「배출허용기준」(허가배출기준 아님) → 읽지 않음', H3, SET3, { head: ['배출구', '오염물질', '배출허용기준', '비고'], row: (k, i) => [NM[k], val(k, i), ''], none: true });
mk('B', '배출구 열·단위 열이 없는 요약표가 뒤에 → 앞 배출구에 붙지 않음', ['#A1', '#A2'], SET3, { after: '<h3>참고</h3>' + T(['오염물질', '허가배출기준', '비고'], [['수은화합물', '0.01', ''], ['비소화합물', '0.5', '']]) });
// ③ 표가 다음 쪽으로 넘어감 (스캔 흉내에서도 뒤쪽 물질이 제 배출구에)
const ALL = ['dust', 'so2', 'nox', 'pb', 'hcl', 'cu', 'zn', 'cr', 'ni', 'cd', 'be'], MET = ['cu', 'pb', 'zn', 'cr', 'ni', 'cd', 'be', 'hg', 'as'];
mk('C', '배출구 셋 × 물질 11 (셋째 배출구가 쪽을 넘어감)', H3, () => ALL);
mk('C', '배출구 넷 × 물질 11 (넘어간 뒤에 넷째 배출구가 이어짐)', [...H3, '#A4'], () => ALL);
mk('C', '배출구마다 표 따로 × 물질 11', H3, () => ALL, { each: 1 });
mk('C', '배출구 다섯, 물질 수가 서로 다름', [...H3, '#A4', '#A5'], i => i === 0 ? ['dust', 'nox'] : i === 1 ? ['dust', 'hcl', 'cu'] : ['dust', ...MET]);
mk('C', '배출구 셋 × 물질 13', H3, () => ['dust', 'so2', 'nox', 'hcl', ...MET]);
mk('C', '「#」 없는 배출구 셋 × 물질 11', ['A1', 'A2', 'A3'], () => ALL);
// ④ 요즘 물질 이름
const NEW = { benzene: '벤젠', butadiene: '1,3-뷰타다이엔', dcm: '다이클로로메테인', tce: '트라이클로로에틸렌', pce: '테트라클로로에틸렌', dce: '1,2-다이클로로에테인', chloroform: '클로로폼', acrylonitrile: '아크릴로나이트릴', styrene: '스타이렌', ethylbenzene: '에틸벤젠', ccl4: '사염화탄소', vcm: '염화바이닐', hcho: '폼알데하이드', acetaldehyde: '아세트알데하이드', hcn: '사이안화수소', f: '플루오린화합물', br: '브로민화합물', cr: '크로뮴화합물', dmds: '이황화메틸', bap: '벤조(a)피렌' };
{ const ids = Object.keys(NEW), rows = ids.map((k, i) => [k, String(+(0.5 * (i + 1)).toFixed(1)) + (i % 3 ? '' : '.0').replace(/^(\d+\.\d)\.0$/, '$1')]);
  const row = ([k, v], i) => [i ? null : { t: '#A1', n: rows.length + 3 }, NEW[k], k === 'dmds' ? 'ppb' : /cr|bap/.test(k) ? '㎎/S㎥' : 'ppm', v, ''];
  const extra = [['다이클로로에틸렌', '77'], ['트리클로로에탄', '88'], ['메틸에틸케톤', '99']];   // 물질목록에 없는 이름: 어느 물질에도 붙지 않아야 함
  C.push({ id: 'D', name: '요즘 물질 이름 스무 가지 + 물질목록에 없는 비슷한 이름 셋', html: CSS + cover + '<h3>3. 허가배출기준</h3>' + T(UH, [...rows.map(row), ...extra.map(([n, v]) => [null, n, 'ppm', v, ''])]), want: { '#A1': Object.fromEntries(rows.map(([k, v]) => [k, [v]])) }, tms: {}, strict: true }); }

const PICK = process.argv[3], normV = v => String(v || '').replace(/\s+/g, '').replace(/^-$/, '');
let pass = 0, fail = 0; const ok = (c, l, x) => { c ? pass++ : fail++; if (!c || process.env.SHOW) console.log(`  ${c ? 'OK ' : '✕'} ${l}${c || x === undefined ? '' : '\n      ' + [].concat(x).slice(0, 8).join('\n      ')}`); };
(async () => { const b = await chromium.launch(), q = await b.newPage(), p = await b.newPage(), errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#reports'); await p.waitForFunction(() => window.SGS && window.__sgsTest && window.pdfjsLib, null, { timeout: 60000 });
  // 이름 맞추기 (글자 PDF 쪽 · 스캔 쪽)
  const NAMES = { '다이클로로메테인': 'dcm', '디클로로메탄': 'dcm', '트라이클로로에틸렌': 'tce', '트리클로로에틸렌': 'tce', '테트라클로로에틸렌': 'pce', '1,2-다이클로로에테인': 'dce', '1,2-디클로로에탄': 'dce', '아크릴로나이트릴': 'acrylonitrile', '아크릴로니트릴': 'acrylonitrile', '스티렌': 'styrene', '클로로에틸렌': 'vcm', '염화비닐': 'vcm',
    '다이클로로에틸렌': '', '디클로로에틸렌': '', '트리클로로에탄': '', '테트라클로로에탄': '', '메틸에틸케톤': '' };
  const nm = await p.evaluate(a => { const M = window.__sgsTest.master(), D = SGS.DEFAULT_MASTER, id = m => (m ? m.id : ''), old = JSON.parse(JSON.stringify(D)).map(m => Object.assign(m, { aliases: (m.aliases || []).filter(x => !/다이|트라이|나이트릴|스티렌/.test(x)) }));
    return { a: a.map(n => id(SGS.matchMaster(n, D))), f: a.map(n => id(SGS.matchMasterFuzzy(n, D))), o: a.map(n => id(SGS.matchMaster(n, old))), n: M.length }; }, Object.keys(NAMES));
  if (!PICK || PICK === 'D') Object.keys(NAMES).forEach((n, i) => { ok(nm.a[i] === NAMES[n], `이름 「${n}」 → ${NAMES[n] || '맞추지 않음'}`, `나옴: ${nm.a[i] || '없음'}`); ok(nm.f[i] === NAMES[n], `스캔 이름 「${n}」 → ${NAMES[n] || '맞추지 않음'}`, `나옴: ${nm.f[i] || '없음'}`); ok(nm.o[i] === NAMES[n], `예전에 저장한 물질목록(요즘 이름이 없음)으로도 「${n}」 → ${NAMES[n] || '맞추지 않음'}`, `나옴: ${nm.o[i] || '없음'}`); });
  let nRun = 0;
  for (const c of C) { if (PICK && c.id !== PICK) continue; nRun++;
    await q.setContent(c.html); const pdf = (await q.pdf({ format: 'A4' })).toString('base64');
    for (const mode of ['text', 'ocr']) {
      const r = await p.evaluate(async ([s, ocr]) => { const u = Uint8Array.from(atob(s), x => x.charCodeAt(0)), M = SGS.DEFAULT_MASTER; let m;
        if (ocr) { const d = await pdfjsLib.getDocument({ data: u.slice() }).promise, res = [];
          for (let n = 1; n <= d.numPages; n++) { const g = await SGS.pageGeometry(pdfjsLib, await d.getPage(n)); res.push({ text: SGS.joinLines(g.items), words: g.items.map(i => ({ s: i.s, x: i.x, y: i.y, w: i.w, h: i.h, c: 92 })), rulings: { W: g.W, H: g.H, hs: g.hs, vs: g.vs } }); }
          m = SGS.parsePermitFromOcr(res, M); }
        else m = await SGS.parsePermitPdf(pdfjsLib, u.slice(), M, () => {}, {});
        return { st: m.stacks.map(st => ({ code: st.code, ask: !!st.tmsAsk, items: st.items.map(i => ({ id: i.masterId, name: i.name, limits: i.limits, unit: i.unit, tms: !!i.tms, ask: !!i.tmsAsk, chk: !!i.needsCheck, why: i.checkReason })) })) }; }, [pdf, mode === 'ocr']).catch(e => ({ err: String(e).slice(0, 300) }));
      const bad = [];
      if (r.err) bad.push(r.err); else {
        for (const code of Object.keys(c.want)) { const st = r.st.find(s => s.code === code); if (!st) { bad.push(`${code} 없음 (읽은 배출구: ${r.st.map(s => s.code).join(' ') || '없음'})`); continue; }
          for (const [mid, lim] of Object.entries(c.want[code])) { const its = st.items.filter(i => i.id === mid);
            if (its.length !== 1) { bad.push(`${code} ${mid} ${its.length}줄 (나와야 ${lim.join('|')})`); continue; }
            const got = its[0].limits.map(normV).join('|'), want = lim.map(normV).join('|'); if (got !== want) bad.push(`${code} ${mid} 「${got}」 ≠ 「${want}」`);
            if (c.unit && its[0].unit !== c.unit(mid)) bad.push(`${code} ${mid} 단위 「${its[0].unit}」 ≠ 「${c.unit(mid)}」`);
            if (c.check !== undefined && mode === 'text' && its[0].chk !== c.check) bad.push(`${code} ${mid} 확인 표시 ${its[0].chk ? '있음' : '없음'} (${its[0].why || ''})`);
            const wt = (c.tms[code] || []).includes(mid); if (its[0].tms !== wt) bad.push(`${code} ${mid} TMS ${its[0].tms ? '로 잡힘' : '빠짐'}`); if (!wt && !c.ask && (its[0].ask || st.ask)) bad.push(`${code} ${mid} 「TMS 확인」 표시가 붙음`); }
          for (const i of st.items) if (!(i.id in c.want[code])) bad.push(`${code} 뜻밖의 ${i.id || i.name} 「${i.limits.join('|')}」`); }
        for (const s of r.st) if (!(s.code in c.want)) bad.push(`뜻밖의 배출구 ${s.code}: ${s.items.map(i => (i.id || i.name) + '=' + i.limits.join('|')).join(' ').slice(0, 200)}`); }
      ok(!bad.length, `${c.id} [${mode === 'ocr' ? '스캔' : '글자'}] ${c.name}`, bad); } }
  ok(nRun > 0, '읽은 허가증이 한 건 이상'); ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`permit_shape: ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.log('ERR ' + String(e && e.stack || e).slice(0, 600)); console.log('permit_shape: 0/1'); process.exit(1); });
