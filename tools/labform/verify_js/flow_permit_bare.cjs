// 「#」 없는 배출구 번호(「A1호」「A2호」) + 단위 열이 없는 허가배출기준 표인 허가증 PDF를 화면으로 읽어 측정을 만듦
//   ① 배출구 둘이 따로 읽힘(예전: 「A1호」 하나에 모두 붙음 · 단위 열이 없으면 아무것도 읽히지 않음) ② 대조 화면에 배출구마다 제 물질, 단위는 물질목록 것 + 「확인 필요」
//   ③ 배출구를 골라 만들면 배출구마다 제 기준(납 A1호 0.016(12) · A2호 0.5 · 「1.0」은 「1.0」) ④ 폴더 이름에 그 배출구 번호
//   node verify_js/flow_permit_bare.cjs <LABVAULT.html>      (사업장·값 모두 지어낸 것: 가람산업(주) · 오설록)
const H = require('./_flow.cjs');
const CSS = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 30px;table-layout:fixed}th,td{border:1px solid #000;padding:5px;text-align:center}</style>';
const tb = (h, rows) => `<table><tr>${h.map(x => `<th>${x}</th>`).join('')}</tr>${rows.map(r => `<tr>${r.map(x => x === null ? '' : typeof x === 'object' ? `<td rowspan="${x.n}">${x.t}</td>` : `<td>${x}</td>`).join('')}</tr>`).join('')}</table>`;
const S = { 'A1호': [['먼지', '10(12)'], ['납화합물', '0.016(12)'], ['염화수소', '5']], 'A2호': [['먼지', '15'], ['납화합물', '0.5'], ['황화수소', '1.0']] };
const html = CSS + '<h2>배출시설등 설치·운영 허가 검토 결과서</h2><table><tr><td>사업장명</td><td>가람산업(주)</td><td>대표자</td><td>오설록</td></tr></table><div style="page-break-after:always"></div><h3>3. 허가배출기준</h3>' + tb(['배출구', '오염물질', '허가배출기준', '비고'], Object.entries(S).flatMap(([c, R]) => R.map((x, i) => [i ? null : { t: c, n: R.length }, x[0], x[1], ''])))
  + '<div style="page-break-after:always"></div><h3>5. 자가측정</h3>' + tb(['배출구', '오염물질', '측정주기', '비고'], Object.entries(S).flatMap(([c, R]) => R.map((x, i) => [i ? null : { t: c, n: R.length }, x[0], '반기 1회', ''])));
(async () => { const T = await H.start(), R = H.report('flow_permit_bare'); try { const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), ST = Object.keys(S);
  const q = await T.ctx.newPage(); await q.setContent(html); const pdf = { name: '허가증.pdf', mimeType: 'application/pdf', buffer: await q.pdf({ format: 'A4' }) }; await q.close();
  const till = async (g, n = 60) => { for (let i = 0; i < n; i++) { if (await g().catch(() => false)) return true; await p.waitForTimeout(500); } return false; };
  await f.locator('#rdPermitFile').first().setInputFiles(pdf); let seen = false; await till(async () => { if (await f.locator('#modal.open #pmAskAll').count()) { await f.click('#pmAskAll').catch(() => {}); seen = true; } return seen && await f.evaluate(() => pm.state === 'ready' && !document.querySelector('#modal.open') && !!document.querySelector('.pmc-pick')); }, 240); await p.waitForTimeout(1200);
  const got = await f.evaluate(() => pm.permit.stacks.map(s => [s.code, s.items.map(i => [itemOf(i), i.unit, i.limits.join('|'), !!i.needsCheck, !!i.tms].join('/'))]));
  const U = n => (/염화수소|황화수소/.test(n) ? 'ppm' : 'mg/Sm³'), want = ST.map(c => [c, S[c].map(x => [x[0], U(x[0]), x[1], true, false].join('/'))]);
  R.chk(JSON.stringify(got) === JSON.stringify(want), '① 배출구 둘이 따로, 물질마다 제 기준 · 단위는 물질목록 것 + 확인 표시 · TMS 로 잡힌 것 없음', got);
  const scr = await f.evaluate(() => [...document.querySelectorAll('.pmc-s')].map(X => [X.dataset.pmS, [...X.querySelectorAll('input[data-pm-lim]')].map(i => i.value).join(' '), /확인 필요/.test(X.innerText)]));
  R.chk(JSON.stringify(scr) === JSON.stringify(ST.map(c => [c, S[c].map(x => x[1]).join(' '), true])), '② 대조 화면: 배출구마다 제 물질의 기준 칸 · 「확인 필요」', scr);
  for (const c of ST) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(500); }
  await f.click('#rdStepNext'); await p.waitForTimeout(500); for (const c of ST) { if (await f.locator(`.ri-st [data-rd-use="${c}"]`).count()) { await f.click(`.ri-st [data-rd-use="${c}"]`); await p.waitForTimeout(600); } await T.day(f, '2026-10-21'); }
  await f.click('#rdInfoSave'); await till(() => f.evaluate(() => /시험기록부/.test((document.querySelector('.rv-stp.on') || {}).innerText || '')), 120); await T.idle(f); await p.waitForTimeout(1500); await T.idle(f);
  const st = {}; for (const c of ST) { await f.evaluate(c => rdUse(c), c); await p.waitForTimeout(1200); st[c] = await f.evaluate(() => [info.stack, DATA.filter(r => permitInfo(r) && !permitInfo(r).formula && limOf(r)).map(r => r.item + '=' + limOf(r)).sort().join(' ')]); }
  R.chk(ST.every(c => st[c][0] === c && st[c][1] === S[c].map(x => x[0] + '=' + x[1]).sort().join(' ')), '③ 만든 측정: 배출구마다 그 배출구의 기준만 (납 A1호 0.016(12) · A2호 0.5 · 황화수소 「1.0」)', st);
  const tree = await T.tree(p, 1), dirs = tree.filter(x => /가람산업\(주\) A[12]호\/$/.test(x));
  R.chk(dirs.length === 2 && dirs.every(x => /26\. 10\. 21\./.test(x)), '④ 공유 폴더에 배출구마다 측정 폴더 (채취일 「26. 10. 21.」 · 배출구 번호는 허가증에 적힌 그대로)', tree.slice(0, 8));
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 1500)); } R.done(); await T.close(); })();
