// 허가배출기준이 엑셀까지 가는 길 전체를 19종 양식의 모든 물질로 한 번에: 지어낸 허가증 PDF → 대조 화면 → 기본정보 → 받은 엑셀의 기준 칸 → 성적서로 보내는 값
//   허가증: 배출구 둘(#A1 · #A2), 물질은 19종 양식의 모든 물질(금속 · VOC · 가스상 …)을 양식에 적힌 이름 그대로, 물질마다·배출구마다 다른 기준
//           기준 글자 꼴 넷을 돌려 씀: 「1.0」(끝자리 0) · 「0.016(12)」(표준산소) · 「2.75」 · 「30(4)」
//   ① 읽은 허가증: 물질마다 제 기준 (이름이 다른 물질로 가거나 빠지지 않음) ② 대조 화면의 기준 칸 ③ 기본정보(물질 줄의 기준) · 배출구 표
//   ④ 받은 엑셀 19종: 양식의 기준 입력 칸에 적힌 그대로(「1.0」은 「1.0」) ⑤ 성적서로 보내는 값 ⑥ 대조에서 제외한 물질은 뒤 단계·엑셀·성적서로 가는 값에 없고, 허가증을 다시 읽어도 제외한 채
//   node verify_js/limit_all.cjs <LABVAULT.html>      (사업장·값 모두 지어낸 것: 가람산업(주) · 오설록)
const H = require('./_flow.cjs'), JSZip = require('jszip');
const CSS = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 30px;table-layout:fixed}th,td{border:1px solid #000;padding:5px;text-align:center}</style>';
const tb = (h, rows) => `<table><tr>${h.map(x => `<th>${x}</th>`).join('')}</tr>${rows.map(r => `<tr>${r.map(x => x === null ? '' : typeof x === 'object' ? `<td rowspan="${x.n}">${x.t}</td>` : `<td>${x}</td>`).join('')}</tr>`).join('')}</table>`;
const ST = ['#A1', '#A2'], SKIP = '벤젠';
// i 번째 물질, s 번째 배출구의 기준: 꼴 넷을 돌려 씀 (물질마다·배출구마다 다른 값)
const lim = (i, s) => { const n = i + 1 + s * 50; return [`${n}.0`, `0.${String(100 + n).slice(1).padStart(3, '0')}(12)`, `${n}.75`, `${n * 10}(4)`][i % 4]; };
const punit = u => /^mg/i.test(u) ? '㎎/S㎥' : /^ng/i.test(u) ? 'ng/Sm³' : u;
async function cells(bytes, want) {   // want: [[sheet, ref]] → 저장된 값
  const z = await JSZip.loadAsync(bytes), wb = await z.file('xl/workbook.xml').async('string'), rels = await z.file('xl/_rels/workbook.xml.rels').async('string'), dec = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const ss = z.file('xl/sharedStrings.xml') ? (await z.file('xl/sharedStrings.xml').async('string')).split(/<si>|<si [^>]*>/).slice(1).map(s => [...s.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(q => q[1]).join('')) : [];
  const pathOf = n => { const m = [...wb.matchAll(/<sheet\b[^>]*>/g)].map(x => x[0]).find(x => dec(/name="([^"]*)"/.exec(x)[1]) === n), id = /r:id="([^"]+)"/.exec(m)[1], r = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map(x => x[0]).find(x => x.includes(`Id="${id}"`)); return 'xl/' + /Target="([^"]+)"/.exec(r)[1].replace(/^\/xl\//, ''); };
  // 숫자로 저장된 칸은 그 칸의 표시 형식대로 보이는 글자로 (「0.0」 형식의 25 → 「25.0」): 엑셀에서 보이는 그대로 견줌
  const sty = await z.file('xl/styles.xml').async('string'), fm = Object.fromEntries([...(/<numFmts\b[\s\S]*?<\/numFmts>/.exec(sty) || [''])[0].matchAll(/<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g)].map(q => [q[1], dec(q[2])])), xfs = [...(/<cellXfs\b[\s\S]*?<\/cellXfs>/.exec(sty) || [''])[0].matchAll(/<xf\b[^>]*>/g)].map(q => (/numFmtId="(\d+)"/.exec(q[0]) || [0, '0'])[1]);
  const shown = (v, sx) => { const id = xfs[+sx || 0] || '0', code = id === '0' ? 'General' : id === '1' ? '0' : id === '2' ? '0.00' : fm[id] || '?', m = /^0(?:\.(0+))?(?:_.*)?$/.exec(code); return !/^-?\d+(?:\.\d+)?(?:E[-+]?\d+)?$/i.test(v) ? v : m ? Number(v).toFixed((m[1] || '').length) : code === 'General' ? String(Number(v)) : `${v} [${code}]`; };
  const X = {}, out = [];
  for (const [sh, ref] of want) { const x = X[sh] || (X[sh] = await z.file(pathOf(sh)).async('string')), m = x.match(new RegExp('<c r="' + ref + '"(\\s[^>]*?)?(?:/>|>((?:(?!<c[\\s>])[\\s\\S])*?)</c>)'));
    if (!m || !m[2]) { out.push(''); continue; } const v = (/<v>([\s\S]*?)<\/v>/.exec(m[2]) || [])[1], t = [...m[2].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(q => q[1]).join(''); out.push(/t="s"/.test(m[1] || '') ? dec(ss[+v] ?? '') : t ? dec(t) : shown(v || '', (/\bs="(\d+)"/.exec(m[1] || '') || [])[1])); }
  return out; }
(async () => { const T = await H.start(), R = H.report('limit_all'); try {
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  const till = async (g, n = 60) => { for (let i = 0; i < n; i++) { if (await g().catch(() => false)) return true; await p.waitForTimeout(500); } return false; };
  const wait = async () => { let seen = false; await till(async () => { if (await f.locator('#modal.open #pmAskAll').count()) { await f.click('#pmAskAll').catch(() => {}); seen = true; } return seen && await f.evaluate(() => pm.state === 'ready' && !document.querySelector('#modal.open') && !!document.querySelector('.pmc-pick')); }, 240); await p.waitForTimeout(1200); };
  // 19종 양식의 기준 입력 칸이 있는 모든 물질 줄
  const plan = await f.evaluate(() => DATA.filter(r => permitInfo(r) && !permitInfo(r).formula).map(r => ({ k: key(r), file: r.file, row: r.row, item: r.item, unit: cur(r).unit, sheet: permitInfo(r).sheet, cell: permitInfo(r).cell })));
  const items = [...new Set(plan.map(r => r.item))], unitOf = Object.fromEntries(plan.map(r => [r.item, r.unit])), files = [...new Set(plan.map(r => r.file))];
  R.chk(items.length >= 37 && files.length === 19, '⓪ 19종 양식의 기준 입력 칸이 있는 물질', [items.length, files.length]);
  const ord = items.slice().reverse(); { const mid = ord.splice(7, 11); ord.push(...mid); }   // 허가증 순서는 양식 순서와 다르게
  const E = s => Object.fromEntries(ord.map((it, i) => [it, lim(i, s)]));   // 배출구 s 의 물질 → 기준
  const html = CSS + '<h2>배출시설등 설치·운영 허가 검토 결과서</h2><table><tr><td>사업장명</td><td>가람산업(주)</td><td>대표자</td><td>오설록</td></tr></table><p>일반 사항을 적은 쪽</p><div style="page-break-after:always"></div><h3>3. 허가배출기준</h3>'
    + tb(['배출구', '오염물질', '단위', '허가배출기준', '비고'], ST.flatMap((c, s) => ord.map((it, i) => [i ? null : { t: c, n: ord.length }, it, punit(unitOf[it]), lim(i, s), ''])))
    + '<div style="page-break-after:always"></div><h3>5. 자가측정</h3>' + tb(['배출구', '오염물질', '측정주기', '비고'], ST.flatMap(c => ord.map((it, i) => [i ? null : { t: c, n: ord.length }, it, '반기 1회', ''])));
  const q = await T.ctx.newPage(); await q.setContent(html); const pdf = { name: '허가증.pdf', mimeType: 'application/pdf', buffer: await q.pdf({ format: 'A4' }) }; await q.close();
  const read = async () => { await f.locator('#rdPermitFile').first().setInputFiles(pdf); await wait(); };
  await read();
  // ① 읽은 허가증
  const got = await f.evaluate(() => pm.permit.stacks.map(s => ({ code: s.code, items: s.items.map(i => ({ name: i.name, item: itemOf(i), lim: (i.limits || []).join('|'), unit: i.unit, tms: !!i.tms, chk: !!i.needsCheck })) })));
  const bad1 = []; ST.forEach((c, s) => { const S = got.find(x => x.code === c), e = E(s); if (!S) { bad1.push(c + ' 없음'); return; }
    for (const it of ord) { const l = S.items.filter(i => i.item === it); if (l.length !== 1) bad1.push(`${c} ${it}: ${l.length}줄 (${S.items.filter(i => i.name.replace(/\s/g, '') === it.replace(/\s/g, '')).map(i => i.item + '=' + i.lim).join(',') || '읽히지 않음'})`); else if (l[0].lim !== e[it]) bad1.push(`${c} ${it}: 「${l[0].lim}」 ≠ 「${e[it]}」`); }
    for (const i of S.items) if (!ord.includes(i.item)) bad1.push(`${c} 뜻밖의 ${i.name}(${i.item})=${i.lim}`); if (S.items.some(i => i.tms)) bad1.push(c + ' TMS 로 잡힌 물질: ' + S.items.filter(i => i.tms).map(i => i.name)); });
  R.chk(got.length === 2 && !bad1.length, `① 읽은 허가증: 배출구 둘, 물질 ${ord.length}개가 모두 제 물질·제 기준 (TMS 로 잡힌 것 없음)`, bad1.slice(0, 12));
  // ② 대조 화면의 기준 칸
  const scr = await f.evaluate(() => Object.fromEntries([...document.querySelectorAll('.pmc-s')].map(S => [S.dataset.pmS, [...S.querySelectorAll('input[data-pm-lim]')].map(i => [(i.getAttribute('aria-label') || '').replace(/ 허가배출기준$/, ''), i.value])])));
  { const bad = []; ST.forEach((c, s) => { const e = E(s), l = scr[c] || []; for (const it of ord) { const x = l.filter(y => y[0].replace(/\s/g, '') === it.replace(/\s/g, '')); if (x.length !== 1 || x[0][1] !== e[it]) bad.push([c, it, e[it], x]); } if (l.length !== ord.length) bad.push([c, '줄 수', l.length]); });
    R.chk(!bad.length, '② 대조 화면: 물질 이름 옆 기준 칸에 그 물질의 기준', bad.slice(0, 8)); }
  // ⑥ 대조에서 한 물질을 제외
  await f.evaluate(([c, nm]) => { const k = pm.permit.stacks.find(s => s.code === c).items.findIndex(i => itemOf(i) === nm); document.querySelector(`[data-rd-skip="${c}|${k}"]`).click(); }, ['#A1', SKIP]); await p.waitForTimeout(500);
  for (const c of ST) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(500); }
  await f.click('#rdStepNext'); await p.waitForTimeout(500); for (const c of ST) { if (await f.locator(`.ri-st [data-rd-use="${c}"]`).count()) { await f.click(`.ri-st [data-rd-use="${c}"]`); await p.waitForTimeout(600); } await T.day(f, '2026-10-21'); }
  await f.click('#rdInfoSave'); await till(() => f.evaluate(() => /시험기록부/.test((document.querySelector('.rv-stp.on') || {}).innerText || '')), 120); await T.idle(f); await p.waitForTimeout(1500); await T.idle(f);
  const want = (s, it) => (s === 0 && it === SKIP ? '' : E(s)[it]);
  for (let s = 0; s < ST.length; s++) { const c = ST[s]; await f.evaluate(c => rdUse(c), c); await p.waitForTimeout(1500); await T.idle(f);
    // ③ 기본정보 · 배출구 표
    const st = await f.evaluate(c => ({ lim: Object.fromEntries(DATA.filter(r => permitInfo(r) && !permitInfo(r).formula).map(r => [key(r), limOf(r)])), tbl: Object.fromEntries(rdItems(c).flatMap(x => (x.res || []).map(r => [x.f + '|' + r.row, r.limit]))), files: rdFilesSafe(), sel: DATA.filter(r => ENTRY[r.file] && ENTRY[r.file].sel && (info.sel[r.file] || []).includes(String(r.row))).map(r => r.item), rows: [...document.querySelectorAll(`[data-rd-o="${c}"] .rv-r:not(.hd) .rv-c1`)].map(x => x.innerText.trim()) }), c);
    const bad3 = plan.filter(r => st.lim[r.k] !== want(s, r.item)).map(r => [r.item, want(s, r.item), st.lim[r.k]]), bad3b = plan.filter(r => r.k in st.tbl && st.tbl[r.k] !== want(s, r.item)).map(r => [r.item, want(s, r.item), st.tbl[r.k]]);
    R.chk(!bad3.length && !bad3b.length && st.files.length === 19 && Object.keys(st.tbl).length >= 36, `③ ${c} 기본정보·배출구 표: 물질 줄마다 그 물질의 기준 (19종)`, { n: st.files.length, bad3: bad3.slice(0, 8), bad3b: bad3b.slice(0, 8) });
    // ④ 받은 엑셀
    const xl = await f.evaluate(async () => { const o = {}; for (const x of rdFilesSafe()) { const u = await buildFile(x); let t = ''; for (let i = 0; i < u.length; i += 32768) t += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); o[x] = btoa(t); } return o; });
    const bad4 = []; for (const n of files) { const rows = plan.filter(r => r.file === n); if (!xl[n]) { bad4.push([n, '엑셀 없음']); continue; } const v = await cells(Buffer.from(xl[n], 'base64'), rows.map(r => [r.sheet, r.cell])); rows.forEach((r, i) => { if (v[i] !== want(s, r.item)) bad4.push([r.item, r.sheet + '!' + r.cell, want(s, r.item), v[i]]); }); }
    R.chk(!bad4.length, `④ ${c} 받은 엑셀 19종: 양식의 기준 입력 칸에 그 물질의 기준이 적힌 그대로 (「1.0」 · 「0.016(12)」 · 「30(4)」)`, bad4.slice(0, 10));
    // ⑤ 성적서로 보내는 값 (최종값을 모두 넣고)
    const pay = await f.evaluate(() => { entry.quick = {}; for (const n of rdFilesSafe()) { for (const x of ENTRY[n].results) entry.quick[n + '|' + x.row] = { v: '0.001' }; entry.quick[n + '|o2'] = { v: '12' }; } const o = buildPayload(sendRows()).items.map(i => [i.file + '|' + i.row, i.item, i.limit]); entry.quick = {}; saveEntry(); return o; });
    const src = await f.evaluate(() => { const o = {}; for (const r of DATA) { const pi = permitInfo(r); if (!pi) continue; const z = pi.formula ? DATA.find(x => x.file === r.file && permitInfo(x) && !permitInfo(x).formula) : r; if (z) o[key(r)] = z.item; } return o; });
    const bad5 = pay.filter(([k, it, l]) => src[k] && l !== want(s, src[k])).map(x => [...x, want(s, src[x[0]])]);
    R.chk(pay.length >= 36 - (s ? 0 : 1) && !bad5.length, `⑤ ${c} 성적서로 보내는 값: 물질마다 그 물질의 기준`, { n: pay.length, bad5: bad5.slice(0, 8) });
    if (s === 0) R.chk(!st.sel.includes(SKIP) && st.lim[plan.find(r => r.item === SKIP).k] === '' && !pay.some(x => x[1] === SKIP), `⑥ ${c} 대조에서 제외한 ${SKIP}: 항목 줄·기준·성적서로 보내는 값에 없음 (엑셀의 그 칸은 빈칸)`, { sel: st.sel.length, pay: pay.filter(x => x[1] === SKIP) });
    else R.chk(st.lim[plan.find(r => r.item === SKIP).k] === E(s)[SKIP] && pay.some(x => x[1] === SKIP), `⑥-1 ${c} 에서는 ${SKIP} 이 그대로 (제외는 그 배출구만)`, pay.filter(x => x[1] === SKIP)); }
  // ⑥-2 허가증을 다시 읽어도 제외한 채
  await f.evaluate(() => rdSetStep('pm')); await p.waitForTimeout(800); await read();
  const again = await f.evaluate(nm => pm.permit.stacks.map(s => [s.code, s.items.filter(i => itemOf(i) === nm).map(i => !!i.skip).join()]), SKIP);
  await f.evaluate(() => rdUse('#A1')); await p.waitForTimeout(1200); const lim2 = await f.evaluate(nm => DATA.filter(r => r.item === nm && permitInfo(r)).map(r => limOf(r)), SKIP);
  R.chk(JSON.stringify(again) === JSON.stringify([['#A1', 'true'], ['#A2', 'false']]) && lim2.every(v => v === ''), '⑥-2 같은 허가증을 다시 읽어도 제외한 물질은 제외한 채 (기준도 들어가지 않음)', { again, lim2 });
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 1500)); } R.done(); await T.close(); })();
