// 허가배출기준이 물질마다 제 자리에: 19종 기록부의 모든 물질에 서로 다른 기준을 허가증으로 넣고, 받은 시험기록부를 LibreOffice 로 다시 계산해
//   ① 입력 칸(첫 장 입력 표의 그 물질 이름 옆) ② 물질 장의 허가배출기준 칸 ③ 첫 장 요약표의 그 물질 줄 ④ 초과 판정(그 물질 기준의 1.5배 → 초과, 0.6배 → 초과 아님)
//   ⑤ 화면(배출구 표의 물질별 기준 · 최종값 판정 · 성적서로 보내는 값)을 물질 이름으로 확인. 허가증 물질 순서는 양식 순서와 다르게 넣음 (자리 순서로 맞추면 틀리게)
//   ⑥ 기준을 넣지 않은 물질: 양식의 예시 기준값(납 0.8 · 베릴륨 0.05 …)이 그 물질의 기준처럼 남지 않고 빈칸, 그 값으로 초과 판정도 하지 않음
//   node verify_js/limit_map.cjs <LABVAULT.html>      (모두 지어낸 값)
const H = require('./_flow.cjs'), fs = require('fs'), os = require('os'), path = require('path'), { execFileSync } = require('child_process');
const PY = `
import sys, os, re, json, openpyxl
d = sys.argv[1]; M = json.load(open(os.path.join(d, 'meta.json'), encoding='utf8')); out = {}
def show(c):
    v = c.value
    if v is None: return ''
    if isinstance(v, str): return v
    nf = str(c.number_format).strip(); m = re.fullmatch(r'0(?:\\.(0+))?(?:_ ?.*)?', nf)
    if m: return f'{v:.{len(m.group(1) or "")}f}'
    return f'{v:.10g}' if nf == 'General' else f'{v:.10g} [{nf}]'
norm = lambda s: re.sub(r'\\s+', '', str(s if s is not None else '')).lower()
for sub in M['sets']:
    o = out[sub] = {}
    for f, rows in M['rows'].items():
        p = os.path.join(d, 'o_' + sub, re.sub(r'\\.xlsm$', '.xlsx', f))
        if not os.path.exists(p): continue
        w = openpyxl.load_workbook(p, data_only=True); info = M['INFO'][f]; tabs = info.get('tabs')
        for r in rows:
            pi = info['permit'][str(r['row'])]; q = {}; ws = w[pi['sheet']]; c = ws[pi['cell']]
            q['inp'] = [pi['sheet'] + '!' + pi['cell'], show(c)]
            if pi.get('via'): q['left'] = str(ws.cell(c.row, c.column - 1).value)   # 입력 표: 값 칸 왼쪽의 물질 이름
            s = w[r['sheet']]; lab = [x for row in s.iter_rows(min_row=11, max_row=45, max_col=14) for x in row if norm(x.value).startswith('허가배출기준')]
            q['sheet'] = None; known = (M.get('cells') or {}).get(f + '|' + str(r['row']))
            if known: q['sheet'] = [known, show(w[known.rsplit('!', 1)[0]][known.rsplit('!', 1)[1]])]; lab = []
            for x in lab:
                right = [s.cell(x.row, k) for k in range(x.column + 1, x.column + 4)]; right = [y for y in right if y.value is not None]
                if right: q['sheet'] = [r['sheet'] + '!' + right[0].coordinate, show(right[0])]; break
                for k in range(x.row + 1, x.row + 12):   # 표 머리글 아래에 물질 줄이 있는 양식 (SOx·CO·NOx): A열에 그 물질 이름이 적힌 줄
                    if norm(r['item']) in norm(s.cell(k, 1).value): q['sheet'] = [r['sheet'] + '!' + s.cell(k, x.column).coordinate, show(s.cell(k, x.column))]; break
                if q['sheet']: break
            if tabs and r.get('label'):
                S = w[tabs['summary']]; hd = {}
                for cc in range(1, 13):
                    t = norm(S.cell(tabs['first'] - 1, cc).value)
                    if t.startswith('허가배출기준'): hd['lim'] = cc
                    if t.startswith('측정결과') or t.startswith('최종농도'): hd['res'] = cc
                for i in range(tabs['first'], tabs['last'] + 1):
                    if norm(S.cell(i, 1).value) == norm(r['label']):
                        q['sum'] = [tabs['summary'] + '!' + S.cell(i, hd['lim']).coordinate, show(S.cell(i, hd['lim']))]; q['sumRes'] = show(S.cell(i, hd['res'])); q['sumHidden'] = bool(S.row_dimensions[i].hidden)
            sh, ref = r['display'].rsplit('!', 1); q['disp'] = show(w[sh][ref])
            o[f + '|' + str(r['row'])] = q
        o['#err ' + f] = sum(1 for s in w for row in s.iter_rows() for x in row if isinstance(x.value, str) and re.match(r'#(VALUE!|DIV/0!|N/A|REF!|NAME\\?|NUM!|NULL!)', x.value))   # 오류 칸 수
print(json.dumps(out, ensure_ascii=False))`;
(async () => { const T = await H.start(), R = H.report('limit_map'), d = fs.mkdtempSync(path.join(os.tmpdir(), 'lmap-')); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  // 물질마다 다른 기준: 한 기록부 안에서는 2배 넘게 벌어지게 (다른 물질의 기준으로 판정하면 1.5배·0.6배 값에서 드러남), 글자 꼴도 섞음 (5.0 · 12(12) · 26)
  const plan = await f.evaluate(() => { const S = [5, 12, 26, 55, 120, 250, 520, 1100, 2300, 4800, 10000, 21000], n = {}, items = [], exp = {}, base = {};
    for (const [mid, item] of Object.entries(window.__labTest.MID)) { const rows = DATA.filter(r => r.item === item && permitInfo(r) && !permitInfo(r).formula); if (!rows.length) continue; const r = rows[0], i = n[r.file] = (n[r.file] || 0), mdl = Number(cur(r).mdl) || 0; let b = S[i]; while (b * 0.6 <= mdl * 3) b *= 10; n[r.file]++;   // 0.6배 값도 검출한계보다 크게
      const t = i % 3 === 0 ? b + '.0' : i % 3 === 1 && r.o2 ? b + '(12)' : String(b); items.push({ name: item, unit: cur(r).unit, limits: [t], masterId: mid }); for (const x of rows) { exp[key(x)] = t; base[key(x)] = b; } }
    items.reverse(); const mid = items.splice(5, 9); items.push(...mid);   // 허가증 순서: 양식 순서와 다름
    return { items, exp, base }; });
  R.chk(plan.items.length >= 36 && Object.keys(plan.exp).length >= 36, '⓪ 기준을 넣을 물질 (허가증 물질 → 기록부 줄)', [plan.items.length, Object.keys(plan.exp).length]);
  await T.make(p, f, { stacks: ['#1'], P: { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: plan.items }, { code: '#2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['9'], masterId: 'dust' }] }] } });
  await f.evaluate(() => { info.manager = '오설록'; _saveInfo(); });
  const got = await f.evaluate(() => info.permit), files = await f.evaluate(() => rdFilesSafe());
  R.chk(JSON.stringify(Object.entries(got).sort()) === JSON.stringify(Object.entries(plan.exp).sort()) && files.length === 19, '① 기본정보: 물질마다 제 기준 (19종)', { n: files.length, diff: Object.keys(plan.exp).filter(k => got[k] !== plan.exp[k]).map(k => [k, plan.exp[k], got[k]]) });
  // 화면: 배출구 표의 물질별 기준
  const scr = await f.evaluate(() => { const o = {}; for (const x of rdItems('#1')) for (const r of x.res || []) o[x.f + '|' + r.row] = r.limit; return o; });
  const srcKey = await f.evaluate(() => { const o = {}; for (const r of DATA) { const pi = permitInfo(r); if (!pi) continue; const s = pi.formula ? DATA.find(x => x.file === r.file && permitInfo(x) && !permitInfo(x).formula) : r; if (s) o[key(r)] = key(s); } return o; });
  { const bad = Object.entries(scr).filter(([k, v]) => v !== plan.exp[srcKey[k]]); R.chk(Object.keys(scr).length >= 36 && !bad.length, '② 화면 배출구 표: 물질 이름 옆 허가배출기준', { n: Object.keys(scr).length, bad }); }
  // 받기와 같은 길로 만든 엑셀 + 계산값 칸만 기준의 1.5배 · 0.6배로 바꾼 사본 (초과 판정이 그 물질의 기준을 쓰는지)
  const meta = await f.evaluate(() => { const rows = {}; for (const n of rdFilesSafe()) { const t = INFO[n].tabs; rows[n] = ENTRY[n].results.map(x => { const r = DATA.find(d => d.file === n && d.row === x.row), s = t && t.sheets.find(q => q.row === String(x.row)); return { row: x.row, item: r.item, sheet: r.sheet, display: x.display, calc: x.calc, calcO2: x.calcO2, label: s ? s.label || s.sheet : '' }; }).filter(x => permitInfo({ file: n, row: x.row })); } return { rows, INFO }; });
  const build = () => f.evaluate(async () => { const o = {}; for (const x of rdFilesSafe()) { const u = await buildFile(x); let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); o[x] = btoa(s); } return o; });
  const poke = (list, base, mult) => f.evaluate(async ([list, base, mult, src]) => { const o = {}, miss = [];
    for (const [n, b] of Object.entries(list)) { const z = await JSZip.loadAsync(b, { base64: true }), X = {}, load = async sh => X[sh] || (X[sh] = { p: await sheetPath(z, sh), x: await z.file(await sheetPath(z, sh)).async('string') }), sp = c => { const i = c.lastIndexOf('!'); return [c.slice(0, i), c.slice(i + 1)]; };
      for (const x of ENTRY[n].results) { const L = base[src[n + '|' + x.row]]; if (L === undefined) continue; const v = Number((L * mult).toPrecision(6));
        const [sh, ref] = sp(x.display), s = await load(sh), re = new RegExp('<c r="' + ref + '"(\\s[^>]*?)?>((?:(?!<c[\\s>])[\\s\\S])*?)</c>'), m = s.x.match(re), fm = m && /<f>([\s\S]*?)<\/f>/.exec(m[2]); if (!fm) { miss.push(n + '|' + x.row); continue; }
        const g = /^IF\(COUNTA\((?:[^()]|\([^()]*\))*\)&lt;=\d+,"(?:[^"]|"")*",([\s\S]*)\)$/.exec(fm[1]), F = g ? g[1] : fm[1]; if (g) s.x = s.x.replace(re, () => m[0].replace(fm[0], '<f>' + g[1] + '</f>'));   // 빈 측정에서 결과 칸을 감싼 식(값이 없으면 빈칸)을 벗김
        // 결과 칸이 읽는 측정값 칸: 식의 첫 AND( … &""="" ) 안에 적힌 칸 (금속 J22·L22, VOCs I32, 암모니아 계산과정!Q13·R13 …) → 숫자로 바꿈
        const U = F.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'), a0 = U.indexOf('AND('); let e = a0 + 4, dp = 1; while (a0 >= 0 && e < U.length && dp) { if (U[e] === '(') dp++; else if (U[e] === ')') dp--; e++; }
        const refs = a0 < 0 ? [] : [...U.slice(a0 + 4, e - 1).matchAll(/(?:'([^']+)'!|([^\s'!()&,=<>"+\-*\/]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?![\d(])/g)].map(q => [q[1] || q[2] || sh, q[3] + q[4]]);
        if (!refs.length) { miss.push(n + '|' + x.row); continue; }
        { const g0 = /^IF\((?:'([^']+)'|([^\s'!(]+))!\$?([A-Z]{1,3})\$?(\d+)<>0,/.exec(U); if (g0) { const t = await load(g0[1] || g0[2]); t.x = setCell(t.x, g0[3] + g0[4], 0); } }   // 기기 자료가 없다는 알림 칸(브로민·염화수소·플루오린 계산과정!C38)은 끔
        for (const [s2, r2] of refs) { const t = await load(s2); t.x = setCell(t.x, r2, v); } }
      for (const s of Object.values(X)) z.file(s.p, s.x); o[n] = await z.generateAsync({ type: 'base64', compression: 'DEFLATE' }); }
    return { o, miss }; }, [list, base, mult, srcKey]);
  const save = (sub, list) => { fs.mkdirSync(path.join(d, sub), { recursive: true }); for (const [n, b] of Object.entries(list)) fs.writeFileSync(path.join(d, sub, n.replace('.xlsm', '.xlsx')), Buffer.from(b, 'base64')); };
  const lo = sub => execFileSync('soffice', ['--headless', '-env:UserInstallation=file://' + d + '/lo', '--convert-to', 'xlsx', '--outdir', path.join(d, 'o_' + sub), ...fs.readdirSync(path.join(d, sub)).map(n => path.join(d, sub, n))], { stdio: 'ignore', timeout: 400000 });
  const read = (sets, cells) => { fs.writeFileSync(path.join(d, 'meta.json'), JSON.stringify({ ...meta, sets, cells })); return JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', PY, d], { maxBuffer: 1 << 26 }).toString()); };
  const A = await build(), HI = await poke(A, plan.base, 1.5), LO = await poke(A, plan.base, 0.6); save('a', A); save('hi', HI.o); save('lo', LO.o); for (const s of ['a', 'hi', 'lo']) lo(s);
  const X = read(['a', 'hi', 'lo']), keys = Object.keys(X.a).filter(k => !k.startsWith('#')), errs = o => Object.fromEntries(Object.entries(o).filter(([k]) => k.startsWith('#err ')).map(([k, v]) => [k.slice(5), v])), E = k => plan.exp[srcKey[k]], tbl = [];
  for (const k of keys) { const q = X.a[k], e = E(k), mm = [];
    if (srcKey[k] === k && q.inp[1] !== e) mm.push(['입력 칸', q.inp[0], q.inp[1]]);
    if (q.left !== undefined && q.left.toLowerCase() !== (meta.INFO[k.split('|')[0]].permit[k.split('|')[1]].via || '').toLowerCase() && q.left.toLowerCase() !== (meta.rows[k.split('|')[0]].find(r => String(r.row) === k.split('|')[1]) || {}).label.toLowerCase()) mm.push(['입력 표 이름', q.inp[0], q.left]);
    if (!q.sheet || q.sheet[1].replace(/\s+/g, '') !== e) mm.push(['물질 장', q.sheet && q.sheet[0], q.sheet && q.sheet[1]]);
    if (q.sum !== undefined && q.sum[1] !== e) mm.push(['요약표', q.sum[0], q.sum[1]]);
    if (mm.length) tbl.push({ k, 기준: e, 다름: mm }); }
  R.chk(keys.length >= 38 && !tbl.length, '③ 받은 엑셀(다시 계산): 입력 칸 · 물질 장 · 요약표 줄에 그 물질의 기준이 적힌 그대로', { n: keys.length, tbl });
  { const sums = keys.filter(k => X.a[k].sum !== undefined); R.chk(sums.length === 19 && sums.every(k => !X.a[k].sumHidden), '③-1 요약표가 있는 기록부(중금속 7 · VOCs 12): 물질 줄 19개가 모두 보임', sums.length); }
  const over = t => / \(초과\)$/.test(String(t)), num = t => /^\d/.test(String(t)), jud = [];
  for (const k of keys) { const h = X.hi[k], l = X.lo[k]; if (!(num(h.disp) && over(h.disp) && num(l.disp) && !over(l.disp))) jud.push([k, E(k), h.disp, l.disp]); else if (h.sumRes !== undefined && !(over(h.sumRes) && num(l.sumRes) && !over(l.sumRes))) jud.push([k, E(k), '요약표', h.sumRes, l.sumRes]); }
  R.chk(!jud.length && !HI.miss.length, '④ 엑셀 초과 판정: 그 물질 기준의 1.5배는 「(초과)」, 0.6배는 초과 아님 (물질 장 결과 칸 · 요약표 결과 칸)', { jud, miss: HI.miss });
  // 화면 판정(최종값만 입력) · 성적서로 보내는 값
  const qv = mult => f.evaluate(([base, mult, src]) => { const o = {}; entry.quick = {}; for (const n of rdFilesSafe()) { for (const x of ENTRY[n].results) { const L = base[src[n + '|' + x.row]]; if (L !== undefined) entry.quick[n + '|' + x.row] = { v: String(Number((L * mult).toPrecision(6))) }; } entry.quick[n + '|o2'] = { v: '12' }; }
    for (const n of rdFilesSafe()) for (const x of ENTRY[n].results) { const q = quickEval(n, x.row); if (q) o[n + '|' + x.row] = [q.st, q.text, q.limit]; } const rows = sendRows().map(r => [r.k, r.limit, r.text, r.item]), pay = buildPayload(sendRows()).items.map(i => [i.file + '|' + i.row, i.item, i.limit, i.over]); return { o, rows, pay }; }, [plan.base, mult, srcKey]);
  const QH = await qv(1.5), QL = await qv(0.6);
  { const bad = keys.filter(k => !(QH.o[k] && QH.o[k][0] === 'over' && QL.o[k] && QL.o[k][0] === 'ok')).map(k => [k, E(k), QH.o[k], QL.o[k]]); R.chk(!bad.length, '⑤ 화면 판정: 그 물질 기준의 1.5배는 초과, 0.6배는 초과 아님', bad); }
  { const item = k => { const [n, row] = k.split('|'); return (meta.rows[n].find(r => String(r.row) === row) || {}).item; }, bad = QH.pay.filter(([k, it, lim, ov]) => lim !== (plan.exp[srcKey[k]] || '') || it !== item(k) || !ov), bad2 = QL.pay.filter(([k, it, lim, ov]) => ov);
    R.chk(QH.pay.length >= 36 && !bad.length && !bad2.length, '⑤-1 성적서로 보내는 값: 물질 이름 · 그 물질의 기준(다른 줄의 기준 칸을 따라 쓰는 암모니아 「전체」 줄도) · 초과 표시', { n: QH.pay.length, bad, bad2 }); }
  await f.evaluate(() => { entry.quick = {}; saveEntry(); for (const c in CALC) delete CALC[c]; });
  // 허가증 대조에서 기준을 고치고 지움: 이름 옆 칸으로 (줄 번호가 아니라 그 물질로)
  await f.evaluate(() => rdSetStep('pm')); await p.waitForTimeout(800);
  const edit = { 납화합물: '', 베릴륨화합물: '', 스타이렌: '', 일산화탄소: '', 황화수소: '', 암모니아: '', 카드뮴화합물: '0.016(12)', 벤젠: '7.5' };
  for (const [nm, v] of Object.entries(edit)) { const loc = f.locator(`.pmc-s[data-pm-s="#1"] input[data-pm-lim][aria-label="${nm} 허가배출기준"]`); await loc.fill(v); await loc.dispatchEvent('change'); await p.waitForTimeout(350); }
  await p.waitForTimeout(600); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800); await T.idle(f);
  const st2 = await f.evaluate(() => { const by = {}; for (const r of DATA) if (permitInfo(r)) (by[r.item] = by[r.item] || []).push([key(r), info.permit[key(r)], permitOf(r)]); return by; });
  const gone = ['납화합물', '베릴륨화합물', '스타이렌', '일산화탄소', '황화수소', '암모니아'], goneK = gone.flatMap(i => st2[i].map(x => x[0]));
  R.chk(gone.every(i => st2[i].every(x => x[1] === undefined && x[2].t === (i === '일산화탄소' ? '해당없음' : ''))) && st2['카드뮴화합물'][0][1] === '0.016(12)' && st2['벤젠'][0][1] === '7.5' && st2['구리화합물'][0][1] === plan.exp[st2['구리화합물'][0][0]], '⑥ 허가증 대조에서 고침: 지운 물질만 기준 없음(양식 예시값을 쓰지 않음), 고친 값은 그 물질에', Object.fromEntries([...gone, '카드뮴화합물', '벤젠'].map(i => [i, st2[i]])));
  const exp2 = { ...plan.exp }; for (const k of goneK) delete exp2[k]; exp2[st2['카드뮴화합물'][0][0]] = '0.016(12)'; exp2[st2['벤젠'][0][0]] = '7.5';
  const scr2 = await f.evaluate(() => { const o = {}; for (const x of rdItems('#1')) for (const r of x.res || []) o[x.f + '|' + r.row] = r.limit; return o; });
  { const bad = Object.entries(scr2).filter(([k, v]) => v !== (exp2[srcKey[k]] || '')); R.chk(!bad.length, '⑥-1 화면 배출구 표: 지운 물질은 기준 없음, 나머지는 그대로', bad); }
  const B = await build(), pick = o => Object.fromEntries(Object.entries(o).filter(([n]) => /중금속|VOCs|SOx|황화수소|암모니아/.test(n))), base2 = { ...plan.base }; for (const k of goneK) base2[k] = 1e6; base2[st2['카드뮴화합물'][0][0]] = 0.016; base2[st2['벤젠'][0][0]] = 7.5;   // 기준이 없는 물질: 아주 큰 값도 초과가 아님
  const B2 = pick(B), HI2 = await poke(B2, base2, 1.5); save('b', B2); save('bhi', HI2.o); lo('b'); lo('bhi');
  const cells = Object.fromEntries(keys.map(k => [k, X.a[k].sheet[0]])), Y = read(['b', 'bhi'], cells), tbl2 = [];
  const kb = Object.keys(Y.b).filter(k => !k.startsWith('#'));
  for (const k of kb) { const q = Y.b[k], e = exp2[srcKey[k]] || (/SOx/.test(k) && goneK.includes(k) ? '해당없음' : ''), mm = [];
    if (srcKey[k] === k && q.inp[1] !== e) mm.push(['입력 칸', q.inp[0], q.inp[1]]); if (!q.sheet || q.sheet[1].replace(/\s+/g, '') !== e) mm.push(['물질 장', q.sheet && q.sheet[0], q.sheet && q.sheet[1]]); if (q.sum !== undefined && q.sum[1] !== e) mm.push(['요약표', q.sum[0], q.sum[1]]);
    const h = Y.bhi[k]; if (goneK.includes(srcKey[k]) ? !(num(h.disp) && !over(h.disp)) : !over(h.disp)) mm.push(['판정', h.disp]);
    if (mm.length) tbl2.push({ k, 기준: e, 다름: mm }); }
  R.chk(kb.length >= 26 && !tbl2.length, '⑦ 받은 엑셀: 기준을 넣지 않은 물질(납 · 베릴륨 · 스타이렌 · 황화수소 · 암모니아)은 빈칸이고 초과 판정도 없음 (양식 예시값 0.8 · 0.05 등이 남지 않음), 일산화탄소는 양식 글 「해당없음」, 나머지 물질은 제 기준', { n: kb.length, tbl2 });
  { const m = k => kb.filter(x => /중금속/.test(x)).map(x => [meta.rows[x.split('|')[0]].find(r => String(r.row) === x.split('|')[1]).item, Y.b[x].sum && Y.b[x].sum[1]]); console.log('  요약표(중금속):', JSON.stringify(m())); }
  // 기준을 하나도 넣지 않은 측정 (허가증의 기준 칸이 모두 빔): 19종 모두 기준 칸이 비고, 아주 큰 값도 초과가 아니며, 오류 칸이 늘지 않음
  await f.evaluate(() => { for (const i of rdStackOf('#1').items) i.limits = ['']; savePermit(); rdReimport('#1'); }); await p.waitForTimeout(500); await T.idle(f);
  const none = await f.evaluate(() => [Object.keys(info.permit).length, rdFilesSafe().length, DATA.filter(r => permitInfo(r) && permitOf(r).t !== '' && permitOf(r).t !== '해당없음').map(key)]);
  R.chk(none[0] === 0 && none[1] === 19 && !none[2].length, '⑧ 기준이 하나도 없는 측정: 화면에서 양식 예시값을 기준으로 쓰지 않음 (19종)', none);
  const base3 = Object.fromEntries(Object.keys(plan.base).map(k => [k, 1e6])), C = await build(), HI3 = await poke(C, base3, 1.5); save('c', HI3.o); lo('c');
  const Z = read(['c'], cells), kc = Object.keys(Z.c).filter(k => !k.startsWith('#')), tbl3 = [], eh = errs(X.hi), ec = errs(Z.c);
  for (const k of kc) { const q = Z.c[k], e = /SOx/.test(k) ? '해당없음' : '', mm = []; if (srcKey[k] === k && q.inp[1] !== e) mm.push(['입력 칸', q.inp[0], q.inp[1]]); if (!q.sheet || q.sheet[1] !== e) mm.push(['물질 장', q.sheet && q.sheet[0], q.sheet && q.sheet[1]]); if (q.sum !== undefined && q.sum[1] !== e) mm.push(['요약표', q.sum[0], q.sum[1]]);
    if (!(num(q.disp) && !over(q.disp))) mm.push(['판정', q.disp]); if (q.sumRes !== undefined && !(num(q.sumRes) && !over(q.sumRes))) mm.push(['요약표 결과', q.sumRes]); if (mm.length) tbl3.push({ k, 다름: mm }); }
  R.chk(kc.length >= 38 && !tbl3.length && !HI3.miss.length, '⑧-1 받은 엑셀 19종: 기준 칸이 모두 비고(SOx·NOx·CO 는 양식 글 「해당없음」) 결과는 초과 표시 없이 계산됨', { n: kc.length, tbl3 });
  { const more = Object.keys(ec).filter(n => ec[n] > (eh[n] || 0)).map(n => [n, eh[n], ec[n]]); R.chk(Object.keys(ec).length === 19 && !more.length, '⑧-2 기준 칸을 비워도 오류 칸(#VALUE! 등)이 늘지 않음', { more, 기준있음: eh, 기준없음: ec }); }
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 1500)); } R.done(); await T.close(); fs.rmSync(d, { recursive: true, force: true }); })();
