const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs');
// 허가증 대조 → 기본정보 → 입력 → 검증을 사람이 하듯: 다음 칸으로 넘어가기, 배출구끼리 같은 기본정보, 허가증에 없는 물질, 항목 순서, 실측산소 표시, 검증에서 그 칸으로
(async () => { const T = await H.start(), R = H.report('step_keys'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), it = (name, unit, l, masterId) => ({ name, unit, limits: [l], masterId });
  const two = () => [it('먼지', 'mg/Sm³', '10(12)', 'dust'), it('황산화물', 'ppm', '50(12)', 'sox'), it('질소산화물', 'ppm', '70(12)', 'nox'), it('염화수소', 'ppm', '3', 'hcl'), it('암모니아', 'ppm', '20', 'nh3'), it('벤젠', 'ppm', '6', 'benzene')];
  await T.make(p, f, { P: { id: 'a', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: two() }, { code: '#2', items: two() }] }, repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); await T.idle(f);
  R.chk(await f.evaluate(() => RD.cur) === '#1', '만들기 뒤에는 맨 위 배출구부터', await f.evaluate(() => RD.cur));
  // 순서 · 허가증에 없는 물질 · 물질 이름
  const r1 = await f.evaluate(() => rdItems('#1').map(x => [plain(x.name), x.res.map(r => plain(chem(r.label)))])), ord = r1.map(x => x[0]), at = s => ord.findIndex(x => x.includes(s));
  R.chk(at('먼지') < at('황산화물') && at('황산화물') < at('염화수소') && at('염화수소') < at('암모니아') && at('암모니아') < at('휘발성') , '항목 순서가 허가증·폴더 번호와 같음', ord);
  R.chk(!r1.some(x => x[1].some(y => /일산화탄소/.test(y))) && r1.some(x => x[1].some(y => /질소산화물/.test(y))), '허가증에 없는 일산화탄소 칸은 없음', r1);
  R.chk(/벤젠/.test(await f.evaluate(() => [...document.querySelectorAll('[data-rd-o="#1"] .rv-nsub')].map(e => e.innerText).join())), '묶음 기록부 줄에 물질 이름이 보임');
  // Enter·Tab
  const q = s => f.evaluate(s => [...document.querySelectorAll('[data-rd-q]')].map(e => e.dataset.rdQ).find(k => k.startsWith('#1|') && new RegExp(s).test(k)), s), now = () => f.evaluate(() => (document.activeElement.dataset || {}).rdQ || document.activeElement.tagName), all = await f.evaluate(() => [...document.querySelectorAll('[data-rd-q]')].filter(e => e.offsetParent).map(e => e.dataset.rdQ));
  const k0 = await q('염화수소'), i0 = all.indexOf(k0); await f.click(`[data-rd-q="${k0}"]`); await p.keyboard.type('1.234'); await p.keyboard.press('Tab'); await p.waitForTimeout(900); const a1 = await now(); await p.keyboard.type('2.35'); await p.keyboard.press('Enter'); await p.waitForTimeout(900); const a2 = await now(); await p.keyboard.press('Shift+Tab'); await p.waitForTimeout(300); const a3 = await now();
  const v = await f.evaluate(() => Object.fromEntries(Object.entries(entry.quick).map(([k, x]) => [k, x.v]))); R.chk(a1 === all[i0 + 1] && a2 === all[i0 + 2] && a3 === all[i0 + 1], 'Tab·Enter로 다음 최종값 칸, Shift+Tab으로 앞 칸', [a1, a2, a3]); R.chk(Object.values(v).includes('1.234') && Object.values(v).includes('2.35'), '넘어가며 넣은 값이 그대로', v);
  // 실측산소
  const kn = await f.evaluate(() => { const x = rdItems('#1').find(x => x.res.some(r => /황산화물/.test(r.label))); return `#1|${x.f}|${x.res.find(r => /황산화물/.test(r.label)).row}`; }), ko = await f.evaluate(k => [...document.querySelectorAll('[data-rd-q]')].map(e => e.dataset.rdQ).find(x => x.startsWith(k.split('|').slice(0, 2).join('|') + '|o2')), kn);
  await f.fill(`[data-rd-q="${kn}"]`, '10'); await f.press(`[data-rd-q="${kn}"]`, 'Tab'); await p.waitForTimeout(500); await f.fill(`[data-rd-q="${ko}"]`, '30'); await f.press(`[data-rd-q="${ko}"]`, 'Enter'); await p.waitForTimeout(900);
  const o = await f.evaluate(([ko, kn]) => { const c = k => getComputedStyle([...document.querySelectorAll('[data-rd-q]')].find(e => e.dataset.rdQ === k)).borderTopColor; return { o: c(ko), n: c(kn), t: document.querySelector('[data-rd-o="#1"]').innerText.includes('실측산소 값 확인') }; }, [ko, kn]);
  R.chk(o.o === 'rgb(192, 57, 43)' && o.n !== o.o && o.t, '실측산소를 잘못 넣으면 그 칸이 빨갛고 「실측산소 값 확인」', o); await f.fill(`[data-rd-q="${ko}"]`, '9.8'); await f.press(`[data-rd-q="${ko}"]`, 'Enter'); await p.waitForTimeout(600);
  // 왼쪽 폴더
  await f.waitForFunction(() => FB.path && FB.home && FB.path.join('/') === FB.home.join('/') && /#1$/.test(FB.path[FB.path.length - 1]), null, { timeout: 15000 }).catch(() => {}); const l1 = await f.evaluate(() => FB.path.join('/')); const k2 = await f.evaluate(() => [...document.querySelectorAll('[data-rd-q]')].map(e => e.dataset.rdQ).find(k => k.startsWith('#2|') && /암모니아/.test(k)));
  await f.fill(`[data-rd-q="${k2}"]`, '1.5'); await f.press(`[data-rd-q="${k2}"]`, 'Enter'); await f.waitForFunction(() => /#2$/.test(FB.path[FB.path.length - 1] || ''), null, { timeout: 15000 }).catch(() => {}); const l2 = await f.evaluate(() => FB.path.join('/')); R.chk(/#1$/.test(l1) && /#2$/.test(l2), '값을 넣는 배출구의 폴더가 왼쪽에 보임', [l1, l2]); await T.idle(f);
  // 커서가 다음 칸에 남아 있어도 폴더에 넣은 파일이 들어가고 커서는 그대로
  { const b = await SP.form(f, '#1', '염화수소'); await f.evaluate(() => rdUse('#1')); await T.idle(f); const kk = await q('암모니아'); await f.click(`[data-rd-q="${kk}"]`); await p.keyboard.press('Enter'); await p.waitForTimeout(400); const c0 = await now();
    await f.evaluate(async b => { const h = await LVShare.ready(false), P = rdFoldPath('#1'), d = (await LVShare.list(h, P)).map(x => x.name).find(x => /염화수소/.test(x)); await LVShare.write(h, [...P, d], '내가.xlsx', Uint8Array.from(atob(b), c => c.charCodeAt(0))); }, b);
    await f.waitForFunction(() => { const x = FILE_LIST.find(x => /염화수소/.test(x)); return entry.wb[x] && entry.wb[x].src && entry.wb[x].src.name === '내가.xlsx'; }, null, { timeout: 45000 }).catch(() => {}); await p.waitForTimeout(1200);
    const s = await f.evaluate(() => { const x = FILE_LIST.find(x => /염화수소/.test(x)); return entry.wb[x] && entry.wb[x].src && entry.wb[x].src.name; }), c1 = await now(); R.chk(/\|/.test(c0) && s === '내가.xlsx', '커서가 칸에 남아 있어도 폴더에 넣은 파일이 들어감', [c0, s]); R.chk(c1 === c0, '읽은 뒤에도 커서는 그 칸에', [c0, c1]); }
  // 기본정보 같이
  await f.evaluate(() => rdUse('#1')); await f.evaluate(() => rdSetStep('info')); await f.waitForSelector('[data-i="reqno"]'); const set = async (k, v) => { await f.fill(`[data-i="${k}"]`, v); await f.press(`[data-i="${k}"]`, 'Tab'); };
  await set('reqno', '대기과-1234'); await set('manager', '오설록'); const g1 = await f.evaluate(() => { const i = RD.jobs['#2'].info; return [i.reqno, i.manager, i.repno]; }); R.chk(g1[0] === '대기과-1234' && g1[1] === '오설록' && g1[2] === 'MAMO-2026-38', '기본정보는 빈 배출구에도 같이 들어가고 성적서 번호는 따로', g1);
  await f.evaluate(() => { RD.jobs['#2'].info.reqno = '대기과-9'; }); await set('reqno', '대기과-5678'); R.chk(await f.evaluate(() => RD.jobs['#2'].info.reqno) === '대기과-9', '따로 넣은 배출구 값은 덮지 않음');
  // 검증 → 그 칸
  await f.evaluate(() => rdSetStep('ck')); await f.waitForSelector('[data-ck-go]'); const go = await f.evaluate(() => { const b = [...document.querySelectorAll('[data-ck-go]')].filter(x => x.dataset.ckGo.startsWith('#2|')).pop(); b.click(); return b.dataset.ckGo; }); await p.waitForTimeout(400);
  const g2 = await f.evaluate(() => { const e = document.activeElement, r = e.getBoundingClientRect(); return [e.dataset.rdQ || e.tagName, r.top > 0 && r.bottom < innerHeight]; }); R.chk(g2[0].startsWith(go + '|') && g2[1], '검증의 「값 넣기」는 그 항목 칸으로', [go, g2]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '멈춤', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); process.exit(0); })();
