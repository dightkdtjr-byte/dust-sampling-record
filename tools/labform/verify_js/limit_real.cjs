// 허가배출기준이 받은 중금속 엑셀에 닿는지: 화면을 눌러 가며 처음부터 끝까지 (배출구 번호에 글자 · 배출구 여럿 · 지어낸 허가증 PDF)
//   ① 지어낸 허가증 PDF를 「허가증 넣기」 파일 칸으로 읽음 → 대조 화면 → 배출구 고름 → 「다음」 → 「만들기」 → 항목 줄의 「받기」로 받은 엑셀을 열어
//      입력 칸(V3:V9) · 물질 시트 J17 저장값 · 표준산소 AE32 저장값 · 요약표 G 저장값을 일곱 물질 모두 봄
//   ② 예전에 읽은 허가증(납·베릴륨 기준 칸이 빔)으로 만든 측정이 공유 폴더에 남아 있을 때: 새로 읽은 허가증으로 같은 사업장·채취일·배출구의 새 측정을 만들면
//      그 측정을 이어서 열되 방금 대조한 허가증의 기준이 들어감 (예전 허가증 사본이 새 허가증을 덮어 납 칸이 비던 일). 그 측정에서 손으로 넣은 기준은 그대로
//   ③ 배출구마다 다른 기준(납 #A1 0.02(12) · #A2 0.016(12) · #B1 없음) · TMS 물질 뒤의 납 · 단위 칸에 적힌 표준산소 「mg/Sm³ (O₂ 12%)」
//   ④ 위 막대 「내려받기 › 배출구 시험기록부 ZIP」 · 공유 폴더에 저장된 엑셀 · 다른 PC에서 그 측정을 열어 받은 엑셀 · 공유 폴더의 허가증 사본(회차.json)
//   ⑤ 검증 단계 「허가배출기준 없음: 물질(까닭)」 · 기준 글자 꼴(단위가 같이 적힘·각주 표시) · 허가증을 다시 읽어 배출구 번호 꼴만 달라진 때
//   node verify_js/limit_real.cjs <LABVAULT.html>      (사업장·값 모두 지어낸 것)
const H = require('./_flow.cjs'), fs = require('fs'), JSZip = require('jszip');
const MF = '시험기록부_중금속.xlsm', MET = ['구리화합물', '납화합물', '아연화합물', '크로뮴화합물', '니켈화합물', '카드뮴화합물', '베릴륨화합물'];
/* ---------- 지어낸 허가증 ---------- */
const CSS = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 30px;table-layout:fixed}th,td{border:1px solid #000;padding:6px;text-align:center}</style>';
const tb = (h, rows) => `<table><tr>${h.map(x => `<th>${x}</th>`).join('')}</tr>${rows.map(r => `<tr>${r.map(x => x === null ? '' : typeof x === 'object' ? `<td rowspan="${x.n}">${x.t}</td>` : `<td>${x}</td>`).join('')}</tr>`).join('')}</table>`;
const NM = { dust: '먼지', so2: '황산화물', nox: '질소산화물', hcl: '염화수소', cu: '구리화합물', zn: '아연화합물', cr: '크롬화합물', ni: '니켈화합물', pb: '납화합물', cd: '카드뮴화합물', be: '베릴륨화합물' };
const V0 = { dust: '10(12)', so2: '30(12)', nox: '70(12)', hcl: '5(12)', cu: '3.2', zn: '3.2', cr: '0.15(12)', ni: '1.0', pb: '0.016(12)', cd: '0.016(12)', be: '0.05(12)' };
const ORD = ['dust', 'so2', 'nox', 'pb', 'hcl', 'cu', 'zn', 'cr', 'ni', 'cd', 'be'];   // 납은 TMS 물질(질소산화물) 바로 뒤
const doc = (rowsOf, stacks) => CSS + `<h2>배출시설등 설치·운영 허가 검토 결과서</h2><table><tr><td>사업장명</td><td>가람산업(주)</td><td>대표자</td><td>오설록</td></tr></table><p>일반 사항을 적은 쪽</p><div style="page-break-after:always"></div><h3>3. 허가배출기준</h3>`
  + tb(['배출구', '오염물질', '단위', '허가배출기준', '비고'], stacks.flatMap(c => { const R = rowsOf(c); return R.map((x, i) => [i ? null : { t: c, n: R.length }, NM[x[0]], x[2] || (/so2|nox|hcl/.test(x[0]) ? 'ppm' : '㎎/S㎥'), x[1], '']); }))
  + '<div style="page-break-after:always"></div><h3>5. 자가측정</h3>' + tb(['배출구', '오염물질', '측정주기', '비고'], stacks.flatMap(c => { const R = rowsOf(c); return R.map((x, i) => [i ? null : { t: c, n: R.length }, NM[x[0]], /so2|nox/.test(x[0]) ? 'TMS' : '월 2회', '']); }));
const ST = ['#A1', '#A2', '#B1'];
const OLD = doc(() => ORD.map(k => [k, k === 'pb' || k === 'be' ? '-' : V0[k]]), ST);   // 예전에 읽힌 꼴: 납·베릴륨 기준 칸이 빔
const NEW = doc(c => ORD.filter(k => !(c === '#B1' && k === 'pb')).map(k => k === 'pb' ? [k, c === '#A1' ? '0.02(12)' : '0.016(12)'] : k === 'be' ? [k, '0.05', 'mg/Sm³ (O₂ 12%)'] : [k, V0[k]]), ST);
const WANT = c => ({ 구리화합물: '3.2', 아연화합물: '3.2', 크로뮴화합물: '0.15(12)', 니켈화합물: '1.0', 납화합물: c === '#A1' ? '0.02(12)' : c === '#B1' ? '' : '0.016(12)', 카드뮴화합물: '0.016(12)', 베릴륨화합물: '0.05(12)' });
/* ---------- 받은 엑셀 읽기 (저장값 포함) ---------- */
async function readX(bytes) { const z = await JSZip.loadAsync(bytes), wb = await z.file('xl/workbook.xml').async('string'), rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
  const ss = z.file('xl/sharedStrings.xml') ? (await z.file('xl/sharedStrings.xml').async('string')).split(/<si>|<si [^>]*>/).slice(1).map(s => [...s.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(q => q[1]).join('')) : [];
  const pathOf = n => { const m = [...wb.matchAll(/<sheet\b[^>]*>/g)].map(x => x[0]).find(x => x.includes(`name="${n}"`)), id = /r:id="([^"]+)"/.exec(m)[1], r = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map(x => x[0]).find(x => x.includes(`Id="${id}"`)); return 'xl/' + /Target="([^"]+)"/.exec(r)[1].replace(/^\/xl\//, ''); };
  const X = {}, sheet = async n => X[n] || (X[n] = await z.file(pathOf(n)).async('string')), dec = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
  const cell = (x, ref) => { const m = x.match(new RegExp('<c r="' + ref + '"(\\s[^>]*?)?(?:/>|>((?:(?!<c[\\s>])[\\s\\S])*?)</c>)')); if (!m || !m[2]) return ''; const v = (/<v>([\s\S]*?)<\/v>/.exec(m[2]) || [])[1], t = [...m[2].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(q => q[1]).join(''); return dec(/t="s"/.test(m[1] || '') ? (ss[+v] ?? '') : (t || v || '')); };
  const S = await sheet('시험기록부-금속화합물'), o = { V: {}, J: {}, O2: {}, G: {} };
  for (let r = 3; r <= 9; r++) o.V[cell(S, 'U' + r)] = cell(S, 'V' + r);
  for (const n of MET) { const x = await sheet(n); o.J[n] = cell(x, 'J17'); o.O2[n] = cell(x, 'AE32'); }
  for (let r = 12; r <= 18; r++) if (!new RegExp(`<row r="${r}"[^>]*hidden="1"`).test(S)) o.G[cell(S, 'A' + r)] = cell(S, 'G' + r);
  return o; }
const o2 = v => (/\((\d+(?:\.\d+)?)\)$/.exec(v) || [])[1] || '';
// 받은 엑셀이 바라는 기준과 같은가: 입력 칸 · J17 저장값 · AE32 저장값 · 요약표 G 저장값 (요약표는 고른 물질 줄만)
const same = (o, want) => !!o && MET.every(n => o.V[n] === want[n] && o.J[n] === want[n] && o.O2[n] === o2(want[n]) && (!(n in o.G) || o.G[n] === want[n]));
const brief = o => o ? MET.map(n => `${n.slice(0, 2)} ${o.V[n]}|${o.J[n]}|${o.O2[n]}|${o.G[n]}`).join(' · ') : '받지 못함';
(async () => { const T = await H.start(), R = H.report('limit_real'); try {
  const q = await T.ctx.newPage(), pdf = async html => { await q.setContent(html); return { name: '허가증.pdf', mimeType: 'application/pdf', buffer: await q.pdf({ format: 'A4' }) }; }, oldPdf = await pdf(OLD), newPdf = await pdf(NEW);
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  const till = async (g, n = 60) => { for (let i = 0; i < n; i++) { if (await g().catch(() => false)) return true; await p.waitForTimeout(500); } return false; };
  const wait = async () => { let seen = false; await till(async () => { if (await f.locator('#modal.open #pmAskAll').count()) { await f.click('#pmAskAll').catch(() => {}); seen = true; } return seen && await f.evaluate(() => pm.state === 'ready' && !document.querySelector('#modal.open') && !!document.querySelector('.pmc-pick')); }, 240); await p.waitForTimeout(1200); };
  const read = async file => { const [fc] = await Promise.all([p.waitForEvent('filechooser', { timeout: 30000 }), f.locator('label:has(#rdPermitFile)').first().click()]); await fc.setFiles(file); await wait(); };   // 화면의 허가증 파일 칸
  const fresh = async file => { await T.go(p, '#'); await p.waitForTimeout(800); await p.locator('#newFile').setInputFiles(file); await p.waitForTimeout(1500); f = await T.lf(p); await wait(); };   // 첫 화면 「새 측정」
  const pick = async cs => { await f.waitForFunction(() => !!RD && !!document.querySelector('.pmc-pick'), null, { timeout: 60000 }); for (const c of cs) if (!await f.evaluate(c => RD.stacks.includes(c), c)) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(500); } };
  const make = async day => { await f.click('#rdStepNext'); await p.waitForTimeout(500); for (const c of await f.evaluate(() => RD.stacks.slice())) { if (await f.locator(`.ri-st [data-rd-use="${c}"]`).count()) { await f.click(`.ri-st [data-rd-use="${c}"]`); await p.waitForTimeout(600); } await T.day(f, day); }
    await f.click('#rdInfoSave'); await till(() => f.evaluate(() => /시험기록부/.test((document.querySelector('.rv-stp.on') || {}).innerText || '')), 120); await T.idle(f); await p.waitForTimeout(1500); await T.idle(f); };
  const get = async c => { await f.evaluate(() => { if (RD_STEP !== 'in') rdSetStep('in'); }); await p.waitForTimeout(500); const sel = `[data-rd-get="${c}|${MF}"]`; if (!await f.locator(sel).count()) return null; const [dl] = await Promise.all([p.waitForEvent('download', { timeout: 90000 }), f.locator(sel).first().click()]); const by = fs.readFileSync(await dl.path()), o = await readX(by); if (process.env.LIMIT_REAL_OUT) fs.writeFileSync(require('path').join(process.env.LIMIT_REAL_OUT, `${++get.n}_${c.replace(/#/g, '')}.xlsm`), by); await p.waitForTimeout(800); return o; };   // 항목 줄 「받기」
  get.n = 0;   // LIMIT_REAL_OUT=<폴더>: 받은 엑셀을 그 폴더에 남김 (엑셀·리브레오피스로 열어 볼 때)
  const scr = c => f.evaluate(c => { const S = [...document.querySelectorAll('.pmc-s')].find(s => s.dataset.pmS === c), o = {}; if (S) for (const i of S.querySelectorAll('input[data-pm-lim]')) o[(i.getAttribute('aria-label') || '').replace(/ 허가배출기준$/, '')] = i.value; return o; }, c);   // 대조 화면에 보이는 기준
  const ckOf = async c => { await f.evaluate(() => rdSetStep('ck')); await p.waitForTimeout(900); const t = await f.evaluate(c => [...document.querySelectorAll(`[data-ck-o="${c}"] .ck-p`)].map(e => e.innerText.trim()).filter(t => /허가배출기준 없음/.test(t)), c); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(500); return t; };

  // ② 먼저: 예전에 읽은 허가증으로 만든 측정
  await read(oldPdf); const s0 = await scr('#A2'); await pick(['#A1', '#A2']); await make('2026-12-22');
  const id0 = await f.evaluate(() => RD.id), a0 = await get('#A2');
  R.chk(s0['납화합물'] === '-' && a0 && a0.V['납화합물'] === '' && a0.J['납화합물'] === '' && a0.V['카드뮴화합물'] === '0.016(12)' && a0.V['구리화합물'] === '3.2', '0. 예전에 읽은 허가증(납·베릴륨 기준 칸 「-」)으로 만든 측정: 납 칸은 빈칸(양식 예시값 아님), 다른 금속은 제 기준', brief(a0));
  const k0 = await ckOf('#A2'); R.chk(k0.length === 1 && /납화합물\(허가증의 기준 칸이 비어 있음\)/.test(k0[0]) && /베릴륨화합물\(허가증의 기준 칸이 비어 있음\)/.test(k0[0]) && !/카드뮴|구리/.test(k0[0]), '⑤ 검증 단계에 물질마다 까닭: 「허가배출기준 없음: 납화합물(허가증의 기준 칸이 비어 있음), …」', k0);
  await f.evaluate(() => rdUse('#A1')); await p.waitForTimeout(1500); await f.evaluate(() => { info.permit[key(DATA.find(r => r.item === '구리화합물'))] = '2.5'; _saveInfo(); rdStash(); rdSave(); shAuto(); }); await p.waitForTimeout(1500); await T.idle(f); await p.waitForTimeout(2500); await T.idle(f);   // 그 측정에서 손으로 넣은 기준

  // ①②③ 새로 읽은 허가증으로 같은 사업장·채취일·배출구의 새 측정
  await fresh(newPdf); const s1 = { A1: await scr('#A1'), A2: await scr('#A2'), B1: await scr('#B1') }, id1 = await f.evaluate(() => RD.id);
  R.chk(s1.A2['납화합물'] === '0.016(12)' && s1.A1['납화합물'] === '0.02(12)' && !('납화합물' in s1.B1) && s1.A2['카드뮴화합물'] === '0.016(12)' && id1 !== id0, '① 새 허가증을 읽은 대조 화면: 납 #A1 0.02(12) · #A2 0.016(12) · #B1 에는 납 없음', s1);
  await pick(ST); await make('2026-12-22');
  const st = await f.evaluate(() => ({ id: RD.id, stacks: RD.stacks.slice(), pb: (rdStackOf('#A2').items.find(i => itemOf(i) === '납화합물') || {}).limits, own: info.permit[key(DATA.find(r => r.item === '납화합물'))] ?? null, cur: RD.cur }));
  R.chk(st.id === id0 && ST.every(c => st.stacks.includes(c)), '② 공유 폴더에 같은 측정이 있어 그 측정을 이어서 엶 (새로 고른 #B1 도 더함)', st);
  R.chk(st.pb && st.pb[0] === '0.016(12)', '②-1 이어서 연 뒤에도 방금 대조한 허가증이 이 측정의 허가증 (예전 사본이 덮지 않음)', st);
  const g = {}; for (const c of ST) g[c] = await get(c);
  R.chk(same(g['#A2'], WANT('#A2')), '②-2 「받기」로 받은 #A2 엑셀: 납 0.016(12) 이 입력 칸·납화합물 시트 J17·요약표에, 표준산소 12 (저장값까지) · 일곱 물질 모두 제 기준', brief(g['#A2']));
  R.chk(same(g['#A1'], Object.assign(WANT('#A1'), { 구리화합물: '2.5' })), '③ #A1 은 그 배출구의 기준(납 0.02(12)) · 이 측정에서 손으로 넣은 구리 2.5 는 그대로', brief(g['#A1']));
  R.chk(same(g['#B1'], WANT('#B1')), '③-1 납이 없는 #B1 은 납 칸만 빈칸 (다른 배출구 값·예시값이 들어가지 않음)', brief(g['#B1']));
  R.chk(g['#A2'] && g['#A2'].V['베릴륨화합물'] === '0.05(12)' && g['#A2'].O2['베릴륨화합물'] === '12', '③-2 단위 칸에 적힌 표준산소 「mg/Sm³ (O₂ 12%)」: 베릴륨 0.05(12)', g['#A2'] && [g['#A2'].V['베릴륨화합물'], g['#A2'].O2['베릴륨화합물']]);
  const k1 = { A2: await ckOf('#A2'), B1: await ckOf('#B1') }; R.chk(!k1.A2.length && !k1.B1.some(t => /납/.test(t)), '⑤-1 기준이 모두 들어간 뒤에는 그 줄이 없음', k1);

  // ④ 위 막대 「내려받기」 ZIP
  await f.evaluate(() => rdUse('#A2')); await p.waitForTimeout(1500); await T.idle(f);
  { const d = p.locator('[data-dl]:visible'); if (await d.count()) await d.first().click(); else await p.evaluate(() => document.querySelector('[data-dl]').click()); await p.waitForTimeout(400); const [dl] = await Promise.all([p.waitForEvent('download', { timeout: 120000 }), p.locator('#dlMenu [data-dlk="stack"]').click()]); const z = await JSZip.loadAsync(fs.readFileSync(await dl.path())), n = Object.keys(z.files).find(n => /중금속|금속화합물/.test(n) && /\.xlsm$/.test(n)), o = n ? await readX(await z.file(n).async('uint8array')) : null;
    R.chk(same(o, WANT('#A2')), '④ 위 막대 「내려받기 › #A2 시험기록부 ZIP」 안의 중금속 엑셀도 같음', n ? brief(o) : Object.keys(z.files)); }
  // ④-1 공유 폴더: 항목 폴더에 기록부 엑셀을 둔 상태(프로그램은 엑셀을 저절로 만들지 않아 시험 도우미 표시로 대신함: _keepxl.cjs 와 같음)에서 납 최종값을 넣으면 그 엑셀이 저장됨
  await f.evaluate(() => { window.__lvKeepXl = true; });
  { const k = await f.evaluate(() => { const r = DATA.find(r => r.item === '납화합물'); return `#A2|${r.file}|${r.row}`; }), loc = f.locator(`input[data-rd-q="${k}"]`); if (await loc.count()) { await loc.first().fill('0.001'); await loc.first().press('Tab'); } await p.waitForTimeout(1500); await T.idle(f); await p.waitForTimeout(4000); await T.idle(f); }
  const disk = async () => p.evaluate(async () => { const out = {}; const walk = async (d, pre) => { for await (const [n, x] of d.entries()) { if (x.kind === 'directory') await walk(x, pre + n + '/'); else if (/\.xlsm$/.test(n) && /금속/.test(n) && !/^_/.test(pre)) out[pre + n] = Array.from(new Uint8Array(await (await x.getFile()).arrayBuffer())); else if (n === '회차.json') out[pre + n] = await (await x.getFile()).text(); } }; await walk(await navigator.storage.getDirectory(), ''); return out; });
  let D = await disk(); const xs = Object.keys(D).filter(k => /\.xlsm$/.test(k) && /#A2/.test(k));
  { const o = xs.length ? await readX(Uint8Array.from(D[xs[0]])) : null; R.chk(xs.length === 1 && same(o, WANT('#A2')), '④-1 공유 폴더 #A2 항목 폴더에 저장된 중금속 엑셀도 같음', xs.length ? brief(o) : Object.keys(D)); }
  { const rj = Object.keys(D).filter(k => /회차\.json$/.test(k)).map(k => JSON.parse(D[k])), pb = rj.map(j => ((j.permit.stacks.find(s => s.code === '#A2') || { items: [] }).items.find(i => /납/.test(i.name)) || {}).limits);
    R.chk(rj.length === 1 && pb[0] && pb[0][0] === '0.016(12)', '④-2 공유 폴더의 허가증 사본(회차.json)도 새로 읽은 것', pb); }
  // ④-3 다른 PC: 저장된 것을 모두 지우고 첫 화면에서 그 측정을 엶
  await T.idle(f); await p.waitForTimeout(3000); await T.idle(f);
  await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => r(); }); }); await p.close(); p = await T.newPage(false);
  await T.go(p, '#'); await p.waitForSelector('#fwMain .fw-row', { timeout: 30000 }); await p.locator('#fwMain .fw-row').filter({ hasText: '#A2' }).first().click(); await p.waitForTimeout(800); await p.locator('[data-fw-act="job"]').first().click(); await p.waitForTimeout(3000); f = await T.lf(p); await till(() => f.evaluate(() => !!(RD && RD.cur))); await p.waitForTimeout(2000);
  const h = { A2: await get('#A2'), A1: await get('#A1'), B1: await get('#B1') };
  R.chk(same(h.A2, WANT('#A2')) && same(h.A1, Object.assign(WANT('#A1'), { 구리화합물: '2.5' })) && same(h.B1, WANT('#B1')), '④-3 다른 PC에서 그 측정을 열어 받은 엑셀: 세 배출구 모두 같음', [brief(h.A2), brief(h.A1), brief(h.B1)]);
  // ⑤ 기준 글자 꼴 · 까닭 글 · 배출구 번호 꼴
  const u = await f.evaluate(() => { const L = (t, u) => { const x = limitFor(t, u, 'mg/Sm³'); return x.v !== undefined ? x.v : 'X'; }; return [L('0.016', 'mg/Sm³ (O₂ 12%)'), L('0.016', '㎎/S㎥(12%)'), L('0.016(12) mg/Sm³', ''), L('0.016 ㎎/S㎥ (12)', ''), L('0.016(12)*', '㎎/S㎥'), L('≤ 0.016(12)', 'mg/Sm3'), L('0.016(12) 이하', 'mg/Sm3'), L('0.016', 'ppm'), L('abc', 'mg/Sm3'), L('-', 'mg/Sm3'), L('3.2', '㎎/S㎥'), L('1.0', 'mg/Sm³')].join(' '); });
  R.chk(u === '0.016(12) 0.016(12) 0.016(12) 0.016(12) 0.016(12) 0.016(12) 0.016(12) X X X 3.2 1.0', '⑤-2 기준 글자 꼴: 단위 칸의 표준산소 · 기준 칸에 같이 적힌 단위 · 각주 표시 · 「이하」는 읽고, 다른 계열 단위·글자·「-」는 넣지 않음', u);
  const why = await f.evaluate(async () => { await rdUse('#A2'); const r = DATA.find(r => r.item === '납화합물'), k = key(r), keep = pm.permit, was = info.permit[k], out = [], set = fn => { pm.permit = cleanPermit(JSON.parse(JSON.stringify(keep))); const it = pm.permit.stacks.find(s => s.code === '#A2').items.find(i => itemOf(i) === '납화합물'); fn(it, pm.permit); out.push(limWhy(r) + '|' + permitOf(r).t); };
    delete info.permit[k]; set(() => {}); set(it => { it.skip = true; }); set(it => { it.unit = 'ppm'; }); set(it => { it.limits = ['약 0.02']; }); set(it => { it.limits = ['-']; }); set((it, P) => { P.periods = [{ label: '1차', start: null }, { label: '2차', start: '2026-07' }]; it.limits = ['0.02(12)', '']; });
    set((it, P) => { const S = P.stacks.find(s => s.code === '#A2'); S.items = S.items.filter(i => i !== it); }); set((it, P) => { P.stacks = P.stacks.filter(s => s.code !== '#A2'); }); set((it, P) => { P.site = '견본산업(주)'; });
    set((it, P) => { P.stacks.find(s => s.code === '#A2').code = 'A-2호'; });   // 허가증을 다시 읽어 번호 적는 꼴만 달라짐
    pm.permit = keep; info.permit[k] = was; return out; });
  R.chk(JSON.stringify(why) === JSON.stringify(['|0.016(12)', '제외함|', '단위가 다름 (ppm)|', '숫자가 아님 「약 0.02」|', '허가증의 기준 칸이 비어 있음|', '이 시기 칸이 비어 있음|', '허가증에 없음|', '허가증에 이 배출구 없음|', '다른 사업장 허가증|', '|0.016(12)']), '⑤-3 까닭 글: 제외함 · 단위가 다름 (ppm) · 숫자가 아님 「…」 · 기준 칸이 비어 있음 · 이 시기 칸이 비어 있음 · 허가증에 없음 / 번호 꼴만 다른 배출구(A-2호)는 같은 배출구로', why);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 1500)); } R.done(); await T.close(); })();
