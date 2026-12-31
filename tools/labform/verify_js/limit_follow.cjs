// 허가배출기준은 허가증을 따름: 고른 물질 줄에 넣은 값이 없으면 이 측정 허가증의 그 배출구·시기 값이 화면·받은 엑셀·성적서로 보내는 값에 똑같이 들어감
//   ① 허가증 → 기본정보: 한 글자 단위(㎎/S㎥) · 원소 기호가 붙은 이름 「베릴륨(Be)」 · 전각 괄호·「이하」 기준도 그 물질에 (납이 비고 카드뮴만 들어가던 일)
//   ② 기본정보에 값이 없는 줄(예전에 만든 측정)은 허가증 값을 따름: 화면 · 엑셀 칸 · 성적서로 보내는 값 · 다른 배출구 · 시기. 보이는 기준이 같으면 지문(entryHash)도 같음
//   ③ 손으로 넣은 기준은 덮지 않음 (대조에서 다른 물질을 제외하거나 허가증을 다시 읽어도) · 허가증에 없는 물질·제외한 물질·다른 사업장 허가증은 따르지 않음(추측 없음)
//   ④ 같은 사업장 허가증을 다시 읽으면 고른 배출구가 모두 새 기준 · 제외한 물질은 그대로 제외
//   ⑤ 검증 단계: 「허가배출기준 없음: 베릴륨화합물(허가증에 없음)」 물질마다 까닭
//   node verify_js/limit_follow.cjs <LABVAULT.html>      (모두 지어낸 값)
const H = require('./_flow.cjs');
const M = (o = {}) => [['구리화합물', 'cu', '4'], ['아연화합물', 'zn', '8'], ['크로뮴화합물', 'cr', '0.3'], ['니켈화합물', 'ni', '1.5'], ['카드뮴화합물', 'cd', '0.02(12)'], ['납화합물', 'pb', '0.016(12)'], ['베릴륨화합물', 'be', '0.05']].filter(x => o[x[0]] !== null).map(([name, masterId, l]) => Object.assign({ name, unit: 'mg/Sm³', limits: [l], masterId }, o[name] || {}));
const PM = (o1, o2, extra) => Object.assign({ id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, ...M(o1)] }, { code: '#2', items: M(o2) }] }, extra || {});
(async () => { const T = await H.start(), R = H.report('limit_follow'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const st = c => f.evaluate(c => { const F = DATA.find(r => r.item === '납화합물').file, J = c !== RD.cur ? RD.jobs[c].info : info, own = {}, scr = {}, of = {}; for (const r of DATA.filter(r => r.file === F)) { own[r.item] = J.permit[key(r)] ?? null; of[r.item] = withJob(c, () => permitOf(r).t); } for (const x of rdItems(c)) if (x.f === F) for (const r of x.res) scr[r.label] = r.limit; return { own, scr, of, sel: (J.sel[F] || []).join(''), none: J.none || [] }; }, c);
  const cellOf = (item) => f.evaluate(async (item) => { const r = DATA.find(r => r.item === item), pi = permitInfo(r), z = await JSZip.loadAsync(await buildFile(r.file)), x = await z.file(await sheetPath(z, pi.sheet)).async('string'), m = x.match(new RegExp('<c r="' + pi.cell + '"(\\s[^>]*?)?(?:/>|>((?:(?!<c[\\s>])[\\s\\S])*?)</c>)')); if (!m || !m[2]) return '';
    const v = (/<v>([\s\S]*?)<\/v>/.exec(m[2]) || [])[1], t = [...m[2].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(q => q[1]).join(''); if (/t="s"/.test(m[1] || '')) { const ss = await z.file('xl/sharedStrings.xml').async('string'), si = ss.split(/<si>|<si [^>]*>/).slice(1)[+v] || ''; return [...si.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(q => q[1]).join(''); } return t || v || ''; }, item);
  const sent = () => f.evaluate(() => { const F = DATA.find(r => r.item === '납화합물').file; entry.quick = entry.quick || {}; for (const x of ENTRY[F].results) entry.quick[F + '|' + x.row] = { v: '0.001' }; entry.quick[F + '|o2'] = { v: '12' }; const rows = sendRows().filter(r => r.f === F), o = Object.fromEntries(buildPayload(rows).items.map(i => [i.item, i.limit])); for (const x of ENTRY[F].results) delete entry.quick[F + '|' + x.row]; delete entry.quick[F + '|o2']; return o; });
  // ① 허가증 → 기본정보
  await T.make(p, f, { stacks: ['#1', '#2'], P: PM({ 납화합물: { unit: '㎎/S㎥', limits: ['0.016（12）'] }, 베릴륨화합물: { name: '베릴륨(Be)', masterId: null, limits: ['0.05 이하'] }, 카드뮴화합물: { name: '카드뮴화합물(Cd)', masterId: null } }, { 납화합물: { limits: ['0.03'] } }) });
  await f.evaluate(() => rdUse('#1')); await p.waitForTimeout(1500); await T.idle(f);
  const a1 = await st('#1'), a2 = await st('#2');
  R.chk(a1.own['납화합물'] === '0.016(12)' && a1.own['카드뮴화합물'] === '0.02(12)' && a1.own['베릴륨화합물'] === '0.05' && a1.own['구리화합물'] === '4' && !a1.none.length && a1.sel.length === 7, '① 허가증의 납 0.016(12) (단위 ㎎/S㎥ · 전각 괄호) · 「베릴륨(Be)」 0.05 이하 · 「카드뮴화합물(Cd)」 0.02(12) 가 그 물질의 기준으로', a1);
  R.chk(a1.scr['납화합물'] === '0.016(12)' && a1.scr['베릴륨화합물'] === '0.05' && a2.own['납화합물'] === '0.03' && a2.scr['납화합물'] === '0.03', '①-1 화면 배출구 표: #1 납 0.016(12) · #2 납 0.03', [a1.scr, a2.scr]);
  // ①-2 시기가 둘인 허가증에서 값이 하나뿐인 물질: 대조 화면에 보이는 값 그대로
  const per = await f.evaluate(() => { const P2 = [{ label: '1차', start: null }, { label: '2차', start: '2025-01' }], k = key(DATA.find(r => r.item === '납화합물')), imp = (L, d) => { const w = info.sample; info.sample = d; try { return importFrom({ site: 'x', periods: P2, stacks: [] }, { code: '#1', items: [{ name: '납화합물', unit: 'mg/Sm³', limits: L, masterId: 'pb' }] }, -1).permit[k] ?? null; } finally { info.sample = w; } };
    return [imp(['0.016(12)'], '2026-10-21'), imp(['0.02(12)', '0.016(12)'], '2026-10-21'), imp(['0.02(12)', '0.016(12)'], '2024-10-21'), imp(['0.02(12)', ''], '2026-10-21'), pmLim({ limits: ['0.016(12)'] }, 1)]; });
  R.chk(JSON.stringify(per) === JSON.stringify(['0.016(12)', '0.016(12)', '0.02(12)', null, '0.016(12)']), '①-2 시기: 값이 하나뿐이면 그 값 · 둘이면 채취일의 시기 값 · 그 시기 칸이 비었으면 넣지 않음(추측 없음)', per);
  // ② 기본정보에 값이 없는 줄 → 허가증 값
  const h0 = await f.evaluate(() => { const F = DATA.find(r => r.item === '납화합물').file; return [entryHash(F), JSON.stringify(infoWrites(F))]; });
  await f.evaluate(() => { for (const c of RD.stacks) { const I = c === RD.cur ? info : RD.jobs[c].info; for (const it of ['납화합물', '베릴륨화합물']) delete I.permit[key(DATA.find(r => r.item === it))]; delete RD.jobs[c]._info; } _saveInfo(); rdStash(); rdSave(); render(); }); await p.waitForTimeout(600);
  const b1 = await st('#1'), b2 = await st('#2'), h1 = await f.evaluate(() => { const F = DATA.find(r => r.item === '납화합물').file; return [entryHash(F), JSON.stringify(infoWrites(F))]; });
  R.chk(b1.own['납화합물'] === null && b1.scr['납화합물'] === '0.016(12)' && b1.of['납화합물'] === '0.016(12)' && b1.scr['베릴륨화합물'] === '0.05' && b1.scr['카드뮴화합물'] === '0.02(12)', '② 납·베릴륨 값이 빠진 측정: 화면이 허가증 값을 따름 (카드뮴 값이 납에 가지 않음)', b1);
  R.chk(b2.own['납화합물'] === null && b2.scr['납화합물'] === '0.03' && b2.of['납화합물'] === '0.03', '②-1 다른 배출구는 그 배출구의 허가증 값 (#2 납 0.03)', b2);
  R.chk(h0[0] === h1[0] && h0[1] === h1[1], '②-2 보이는 기준이 같으면 기록부 지문(entryHash)·엑셀에 쓰는 값이 그대로', [h0[0], h1[0]]);
  const c1 = [await cellOf('납화합물'), await cellOf('베릴륨화합물'), await cellOf('카드뮴화합물')];
  R.chk(c1[0] === '0.016(12)' && c1[1] === '0.05' && c1[2] === '0.02(12)', '②-3 받은 엑셀: 납 칸 0.016(12) · 베릴륨 칸 0.05 · 카드뮴 칸 0.02(12)', c1);
  const s1 = await sent(); R.chk(s1['납화합물'] === '0.016(12)' && s1['베릴륨화합물'] === '0.05' && s1['카드뮴화합물'] === '0.02(12)', '②-4 성적서로 보내는 값: 물질마다 허가증 기준', s1);
  // ③ 손으로 넣은 값은 덮지 않음 · 추측 없음
  await f.evaluate(() => { info.permit[key(DATA.find(r => r.item === '납화합물'))] = '0.5'; _saveInfo(); rdStash(); rdSave(); rdSetStep('pm'); }); await p.waitForTimeout(700);
  await f.evaluate(() => { const k = pm.permit.stacks[0].items.findIndex(i => i.name === '구리화합물'); document.querySelector(`[data-rd-skip="#1|${k}"]`).click(); }); await p.waitForTimeout(900);
  const d1 = await st('#1'); R.chk(d1.own['납화합물'] === '0.5' && d1.scr['납화합물'] === '0.5' && d1.scr['구리화합물'] === undefined && d1.own['구리화합물'] === null && d1.of['구리화합물'] === '', '③ 손으로 넣은 납 0.5 는 대조에서 구리를 제외해도 그대로 · 제외한 구리는 줄도 기준도 없음', d1);
  { const loc = f.locator('.pmc-s[data-pm-s="#1"] input[data-pm-lim][aria-label="납화합물 허가배출기준"]'); await loc.fill('0.018(12)'); await loc.dispatchEvent('change'); await p.waitForTimeout(700); }
  const d2 = await st('#1'); R.chk(d2.own['납화합물'] === '0.018(12)' && d2.scr['납화합물'] === '0.018(12)', '③-1 대조 화면에서 납 기준을 고치면 그 값으로', d2.own);
  await f.evaluate(() => { const S = rdStackOf('#1'); S.items = S.items.filter(i => itemOf(i) !== '베릴륨화합물'); savePermit(); for (const k of Object.keys(info.permit)) if (/베릴륨/.test((DATA.find(r => key(r) === k) || {}).item)) delete info.permit[k]; _saveInfo(); rdStash(); rdSave(); render(); }); await p.waitForTimeout(500);
  const d3 = await st('#1'), c3 = await cellOf('베릴륨화합물'), s3 = await sent();
  R.chk(d3.of['베릴륨화합물'] === '' && c3 === '' && (s3['베릴륨화합물'] || '') === '' && d3.of['카드뮴화합물'] === '0.02(12)', '③-2 허가증에 없는 물질(베릴륨)을 골라 두면 기준은 빈 값: 화면 · 엑셀 칸 · 보내는 값 (다른 물질 값·양식 예시값을 쓰지 않음)', [d3.of, c3, s3]);
  const o1 = await f.evaluate(() => { const keep = pm.permit, r = DATA.find(r => r.item === '카드뮴화합물'), was = info.permit[key(r)]; delete info.permit[key(r)]; const a = permitOf(r).t; pm.permit = cleanPermit(Object.assign(JSON.parse(JSON.stringify(keep)), { site: '견본산업(주)' })); pm.permit.stacks[0].items.find(i => itemOf(i) === '카드뮴화합물').limits = ['9']; const b = permitOf(r).t; pm.permit = keep; info.permit[key(r)] = was; return [a, b]; });
  R.chk(o1[0] === '0.02(12)' && o1[1] === '', '③-3 다른 사업장 허가증을 불러 둔 때는 그 값을 따르지 않음', o1);
  // ⑤ 검증 단계: 허가증에 없는 베릴륨에 값을 넣어 줄이 보이는 때
  await f.evaluate(() => { const r = DATA.find(r => r.item === '베릴륨화합물'); entry.quick = entry.quick || {}; entry.quick[key(r)] = { v: '0.001' }; saveEntry(); rdSetStep('ck'); }); await p.waitForTimeout(900);
  const ck = await f.evaluate(() => [...document.querySelectorAll('[data-ck-o="#1"] .ck-p')].map(e => e.innerText.trim()).filter(t => /허가배출기준 없음/.test(t)));
  R.chk(ck.length === 1 && ck[0] === '허가배출기준 없음: 베릴륨화합물(허가증에 없음)', '⑤ 검증: 「허가배출기준 없음: 베릴륨화합물(허가증에 없음)」 한 줄 (기준이 있는 납·카드뮴·먼지는 없음)', ck);
  const ck2 = await f.evaluate(() => [...document.querySelectorAll('[data-ck-o="#2"] .ck-p')].map(e => e.innerText.trim()).filter(t => /허가배출기준 없음/.test(t))); R.chk(!ck2.length, '⑤-1 기준이 모두 있는 배출구(#2)에는 그 줄이 없음', ck2);
  // ④ 같은 사업장 허가증을 다시 읽음 (납은 그 전에 기본정보에서 손으로 0.7)
  await f.evaluate(() => { info.permit[key(DATA.find(r => r.item === '납화합물'))] = '0.7'; _saveInfo(); rdStash(); rdSave(); });
  await f.evaluate(P => { window.__labTest.setPermit(P); }, PM({ 카드뮴화합물: { limits: ['0.01(12)'] } }, { 납화합물: { limits: ['0.04'] }, 카드뮴화합물: { limits: ['0.01(12)'] } })); await p.waitForTimeout(1500); await T.idle(f);
  const e1 = await st('#1'), e2 = await st('#2'), sk = await f.evaluate(() => [RD.stacks.join(), pm.permit.stacks[0].items.filter(i => i.skip).map(i => i.name).join()]);
  R.chk(sk[0] === '#1,#2' && sk[1] === '구리화합물' && e1.scr['구리화합물'] === undefined, '④ 허가증을 다시 읽어도 같은 측정 · 제외한 구리는 그대로 제외', sk);
  R.chk(e1.scr['카드뮴화합물'] === '0.01(12)' && e1.scr['납화합물'] === '0.7' && e1.scr['베릴륨화합물'] === '0.05' && e2.scr['납화합물'] === '0.04' && e2.scr['카드뮴화합물'] === '0.01(12)' && e2.scr['구리화합물'] === '4', '④-1 고른 배출구 모두 새 허가증 기준 (#1 카드뮴 0.01(12) · 베릴륨 0.05 · #2 납 0.04), 손으로 넣은 #1 납 0.7 은 그대로', [e1.scr, e2.scr]);
  const c4 = [await cellOf('카드뮴화합물'), await cellOf('납화합물'), await cellOf('베릴륨화합물'), await cellOf('구리화합물')]; R.chk(c4.join('|') === '0.01(12)|0.7|0.05|', '④-2 받은 엑셀도 같음 (제외한 구리 칸은 빈칸)', c4);
  // ⑥ 다른 PC: 공유 폴더에서 이 측정을 엶 (납 값이 빠진 채 저장된 측정 = 예전 프로그램으로 만든 측정) → 폴더의 허가증 값을 따름
  await f.evaluate(() => { delete info.permit[key(DATA.find(r => r.item === '납화합물'))]; _saveInfo(); rdStash(); rdSave(); shAuto(); }); await p.waitForTimeout(1500); await T.idle(f); await p.waitForTimeout(3000); await T.idle(f);
  await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => r(); }); });
  await p.close(); const p2 = await T.newPage(false); await T.go(p2, '#work'); const g = await T.lf(p2); await p2.waitForTimeout(800);
  const pre = await g.evaluate(() => [!!RD, !!pm.permit]); await g.evaluate(async () => { await shOpenList(); const i = (shOpenList.js || []).findIndex(j => /#1/.test(j.path[3] || '')); await shOpenJob(i < 0 ? 0 : i); }); for (let i = 0; i < 40 && !(await g.evaluate(() => !!(RD && RD.cur))); i++) await p2.waitForTimeout(500); await p2.waitForTimeout(1500);
  const o2 = await g.evaluate(() => { const r = DATA.find(r => r.item === '납화합물'), c = DATA.find(r => r.item === '카드뮴화합물'), scr = {}; for (const x of rdItems(RD.cur)) if (x.f === r.file) for (const q of x.res) scr[q.label] = q.limit; return { cur: RD.cur, site: RD.site, permit: !!pm.permit, own: info.permit[key(r)] ?? null, pb: scr['납화합물'], cd: scr['카드뮴화합물'], cu: scr['구리화합물'], cell: String((infoWrites(r.file)[permitInfo(r).sheet] || []).find(w => w[0] === permitInfo(r).cell)) }; });
  R.chk(!pre[0] && !pre[1] && o2.cur === '#1' && o2.permit && o2.own === null && o2.pb === '0.016(12)' && o2.cd === '0.01(12)' && o2.cu === undefined && /^V\d+,0\.016\(12\)/.test(o2.cell), '⑥ 다른 PC에서 공유 폴더의 측정을 엶: 납 값이 빠져 있어도 폴더에 저장된 허가증의 0.016(12) 을 화면·엑셀에 씀', [pre, o2]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 1500)); } R.done(); await T.close(); })();
