// 두 PC가 같이 고칠 때의 드문 경우: 허가기준·제외, 가져오기 되돌리기, 맞춘 값이 없는 PC, 오래 쉰 PC, 저장하는 사이 옮긴 폴더, 저장한 때가 같은 두 저장 (이름은 모두 지어낸 것)
//   node verify_js/co_edge.cjs <시험기록부.html> <빈 임시 폴더> <1~6>
const { chromium, fs, path, start, pc, saved, idle, newRound, J, SITE, RND, DUST, DUSTV, SOX } = require('./_pc2.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 700))); };
const D = c => '계산과정!' + c, sleep = ms => new Promise(r => setTimeout(r, ms));
(async () => {
  const [html, tmp, part] = process.argv.slice(2), root = path.join(tmp, 'LABVAULT'), S = start(html, root), b = await chromium.launch(), two = part === '1' || part === '2';
  const open2 = async (p, st = '#1') => { await p.evaluate(a => shOpenPath(a), [SITE, RND, '시험기록부', st]); await p.waitForFunction(() => RD && RD.cur, null, { timeout: 30000 }); await idle(p); };
  const set = (p, o) => p.evaluate(([f, o]) => { for (const [c, v] of Object.entries(o)) entSet(f, c, v); saveEntry(); shAuto(50); }, [DUST, o]);
  const dirs = () => { try { return fs.readdirSync(path.join(root, '2026')).filter(n => n !== '허가증'); } catch (e) { return []; } }, disk = (c = '#1') => J(root, '2026', dirs().find(d => d.endsWith(c)) || '-', '시험기록부', '_프로그램용', '측정.json') || { info: {} };
  const rj = () => { const d = path.join(root, '_프로그램용', '회차'); return J(d, fs.readdirSync(d)[0], '_프로그램용', '회차.json'); };
  const val = (e, c) => { const x = (((e || {}).wb || {})[DUST] || { vals: {} }).vals[D(c)]; return x ? x.v : undefined; }, scr = p => p.evaluate(() => clone(entry));
  const wait = async (fn, ms = 25000) => { const t = Date.now(); while (Date.now() - t < ms) { if (await fn()) return true; await sleep(250); } return false; };
  const skew = (p, ms) => p.evaluate(ms => { const R = Date; window.Date = class extends R { constructor(...a) { a.length ? super(...a) : super(R.now() + ms); } static now() { return R.now() + ms; } }; }, ms);
  try {
    const A = await pc(b, S, 'A'); await newRound(A, '오설록', two ? ['#1', '#2'] : ['#1']); if (two) { await A.evaluate(() => rdMakeFolders()); await idle(A); await A.evaluate(() => rdUse('#1')); await idle(A); }
    await set(A, DUSTV); await wait(async () => val((disk() || {}).entry, 'H3') === DUSTV[D('H3')]); await idle(A); const B = await pc(b, S, 'B'); let C = null;
    const all = async (c, v, ms) => wait(async () => val(disk().entry, c) === v && val(await scr(A), c) === v && val(await scr(B), c) === v, ms), now = async cs => [cs.map(c => val(disk().entry, c)), ...await Promise.all([A, B].map(async p => { const e = await scr(p); return cs.map(c => val(e, c)); }))];
    if (part === '1') {   // 배출구마다 다른 PC가 기준을 고침
      await open2(B, '#2'); await B.evaluate(() => rdUse('#2')); await idle(B); const lim = (p, i, v) => p.evaluate(([i, v]) => { pm.permit.stacks[i].items[0].limits[0] = v; pm.permit.at = new Date().toISOString(); savePermit(); shAuto(50); }, [i, v]), L = P => P.stacks.map(s => s.items[0].limits[0]).join();
      await lim(A, 0, '25(12)'); await sleep(1500); await idle(A); await B.evaluate(() => { info.reqno = '견본-2'; saveInfo(); shAuto(50); }); await idle(B); await sleep(500); await idle(B); ok(rj().permit.stacks[0].items[0].limits[0] === '25(12)', '다른 배출구를 저장해도 고친 기준이 그대로', L(rj().permit));
      await Promise.all([lim(A, 0, '24(12)'), lim(B, 1, '80')]); const g = async () => [L(rj().permit), L(await A.evaluate(() => pm.permit)), L(await B.evaluate(() => pm.permit))]; ok(await wait(async () => (await g()).every(x => x === '24(12),80')), '두 PC가 서로 다른 배출구의 기준을 같이 고쳐도 둘 다 남음', await g());
      await A.evaluate(() => { pm.permit.stacks[0].items[0].skip = true; savePermit(); shAuto(50); }); ok(await wait(() => B.evaluate(() => pm.permit.stacks[0].items[0].skip)) && rj().permit.stacks[0].items[0].skip, '제외한 항목이 다른 PC에도 제외로 들어옴');
      const t = fs.statSync(path.join(root, '_프로그램용', '회차', fs.readdirSync(path.join(root, '_프로그램용', '회차'))[0], '_프로그램용', '회차.json')).mtimeMs; await sleep(4500); await B.evaluate(() => { info.reqno = '견본-3'; saveInfo(); shAuto(50); }); await idle(B); await sleep(3000); await idle(B); ok(fs.statSync(path.join(root, '_프로그램용', '회차', fs.readdirSync(path.join(root, '_프로그램용', '회차'))[0], '_프로그램용', '회차.json')).mtimeMs === t, '달라진 것이 없으면 회차.json 을 다시 쓰지 않음');
      await B.evaluate(() => { mgPoll.on = true; }); await A.evaluate(() => { const P = clone(pm.permit); P.fileName = '새 허가증.pdf'; P.periods = [{ label: '1차', start: '2026-01' }, { label: '2차', start: '2027-01' }]; for (const s of P.stacks) for (const i of s.items) { i.limits = ['20(12)', '15(12)']; i.skip = false; } pm.permit = P; savePermit(); shAuto(50); }); await wait(async () => rj().permit.fileName === '새 허가증.pdf'); await B.evaluate(() => { pm.permit.stacks[1].items[0].skip = true; savePermit(); mgPoll.on = false; shAuto(50); });
      const np = P => P.fileName === '새 허가증.pdf' && P.periods.length === 2 && P.stacks[0].items[0].limits.join() === '20(12),15(12)' && P.stacks[1].items[0].skip; ok(await wait(async () => np(rj().permit) && np(await A.evaluate(() => pm.permit)) && np(await B.evaluate(() => pm.permit))), '새로 읽은 허가증(기간이 다름)이 남고, 다른 PC가 그 사이 제외한 것도 남음', rj().permit);
    }
    if (part === '2') {   // 하나뿐인 항목을 제외한 배출구 · 가져오기 되돌리기
      await open2(B, '#1'); await A.evaluate(() => { pm.permit.stacks[0].items.forEach((it, i) => { if (!it.skip) rdSkip('#1', i); }); info.reqno = '견본-9'; saveInfo(); saveEntry(); shAuto(50); });
      { const z = await A.evaluate(() => [rdFilesSafe(), FILE_LIST.filter(isStarted)]); ok(!z[0].length && !z[1].length, '기록부가 하나도 없는 상태', z); } ok(await wait(async () => disk().info.reqno === '견본-9' && await B.evaluate(() => info.reqno === '견본-9' && pm.permit.stacks[0].items.every(i => i.skip))), '모두 제외한 배출구도 저장되고 다른 PC에 들어옴', [disk().info.reqno, rj().permit.stacks[0].items.map(i => i.skip)]);
      await A.evaluate(() => { pm.permit.stacks[0].items.forEach((it, i) => { if (it.skip) rdSkip('#1', i); }); shAuto(50); }); await idle(A); await A.evaluate(() => localStorage.setItem(SPSTORE, JSON.stringify({ samp: {}, sug: {}, job: entry.job, wb: {}, info: {} }))); await B.evaluate(f => { entry.samp[f] = { [ENTRY[f].slots[0].id]: { temp: { v: 12.3, f: 0, r: 'A1' }, volL: { v: 60.5, f: 0, r: 'B1' } } }; wbOf(f).on = true; saveEntry(); shAuto(50); }, SOX);
      await wait(() => A.evaluate(f => !!(entry.samp || {})[f], SOX)); const u = await A.evaluate(() => [spUndoable(), undoSP()]); await sleep(3000); ok(!u[0] && !u[1] && await A.evaluate(f => !!(entry.samp || {})[f], SOX), '「되돌리기」가 그 뒤 다른 PC에서 들어온 값을 지우지 않음', u);
    }
    if (part === '3') {   // 맞춘 값이 없는 PC (예전 판에서 하던 측정)
      await open2(B); await B.evaluate(() => { mgPoll.on = true; }); const no = () => B.evaluate(async () => { for (const k of Object.keys(MG)) delete MG[k]; for (const k of await rawDb.mgKeys()) await rawDb.del(k); });
      await no(); await set(B, { [D('M3')]: '7.7' }); await sleep(800); await idle(B); ok(val(disk().entry, 'M3') === '7.7' && val(disk().entry, 'H3') === DUSTV[D('H3')], '그 사이 바뀐 것이 없으면 내가 고친 값이 저장됨', await now(['M3', 'H3']));
      await all('M3', '7.7'); await idle(A); await set(A, { [D('H3')]: '19.9', [D('F3')]: '30.1' }); await wait(async () => val(disk().entry, 'F3') === '30.1'); await idle(A); await no(); await set(B, { [D('E11')]: '0.7777' }); await B.evaluate(() => { mgPoll.on = false; });
      ok(await all('H3', '19.9') && await all('F3', '30.1'), '다른 PC가 저장한 값을 예전 화면 값으로 되돌리지 않음', await now(['H3', 'F3', 'E11']));
    }
    if (part === '4') {   // 오래 쉰 PC
      await open2(B); await sleep(4500); await set(A, { [D('H3')]: '19.9' }); await all('H3', '19.9'); await idle(A); await A.evaluate(() => { mgPoll.on = true; }); await set(B, { [D('H3')]: '18.4' }); await wait(async () => val(disk().entry, 'H3') === '18.4');
      for (let i = 0; i < 62; i++) { const at = await B.evaluate(() => SHV.at); await B.evaluate(([f, c, v]) => { entSet(f, c, v); saveEntry(); shAutoRun(); }, [DUST, D('M3'), '8.' + (i + 10)]); await B.waitForFunction(t => SHV.at > t && !SHV.busy, at, { timeout: 20000 }); }
      const r = await A.evaluate(() => MG[SHV.id].rev); ok(disk().revs.length === 60 && !disk().revs.includes(r), '이름표가 밀려난 상태'); await A.evaluate(() => { mgPoll.on = false; }); await wait(async () => val(await scr(A), 'M3') === '8.71'); await sleep(5000); ok(await all('H3', '18.4', 8000) && await all('M3', '8.71', 8000), '오래 쉬다 돌아온 PC가 예전 값을 되살리지 않음', await now(['H3', 'M3']));
    }
    if (part === '5') {   // 저장하는 사이 다른 PC가 채취일을 바꿈
      for (const [at, day, v] of [['siteDirs', '2026-11-23', '7.7'], ['write', '2026-11-24', '6.6'], ['last', '2026-11-25', '5.5']]) { if (at === 'siteDirs') await open2(B); await sleep(4500); await idle(B);
        await B.evaluate(at => { const k = at === 'last' ? 'write' : at, w = LVShare[k], on = n => at === 'siteDirs' || n === (at === 'last' ? '측정.json' : '편집중.json'); window.__at = 0; LVShare[k] = async (...a) => { const r = at === 'write' && a[2] === '편집중.json' ? await w(...a) : null; if (!window.__at && on(a[2])) { window.__at = 1; await new Promise(q => { window.__go = () => { LVShare[k] = w; q(); }; }); } return r || w(...a); }; }, at);
        await set(B, { [D('M3')]: v }); await B.waitForFunction(() => window.__at); await A.evaluate(() => { mgWait = async () => {}; }); const was = await A.evaluate(() => SHV.path[1].slice(0, 10)); await A.evaluate(([a, d]) => { for (const c of RD.stacks) rdSetMeta(c, { days: { '2026-11-20': d }, sample: d, dayHand: '1' }); shAuto(50); }, [was, day]);
        ok(await wait(() => A.evaluate(d => SHV.path[1].startsWith(d), day)), '채취일을 ' + day + '로 바꿈', await A.evaluate(() => [SHV.path, SHV.msg])); await idle(A); await B.evaluate(() => window.__go()); const same = await wait(async () => dirs().length === 1 && val(disk().entry, 'M3') === v && val(await scr(A), 'M3') === v && val(await scr(B), 'M3') === v, 30000); await idle(B);
        ok(same && dirs().length === 1 && await B.evaluate(d => SHV.path[1].startsWith(d), day), '폴더가 둘로 갈라지지 않고 넣은 값도 남음 (' + at + ')', [dirs(), await now(['M3']), await B.evaluate(() => [SHV.path, SHV.msg])]); }
      // 저장하는 바로 그 순간 다른 PC가 삭제
      await sleep(4500); await idle(B); await B.evaluate(() => { const w = LVShare.write; window.__at = 0; LVShare.write = async (h, d, n, x) => { if (n === '측정.json' && !window.__at) { window.__at = 1; await new Promise(q => { window.__go = () => { LVShare.write = w; q(); }; }); } return w(h, d, n, x); }; }); await set(B, { [D('M3')]: '4.4' }); await B.waitForFunction(() => window.__at);
      await A.evaluate(async () => { const h = await LVShare.ready(false), id = RD.id, p = SHV.path; clearTimeout(shTimer); SHV.pending = false; await LVShare.write(h, [LVShare.P, '삭제'], id + '.json', JSON.stringify({ at: new Date().toISOString() })); await h.dropRound(p[0], p[1]); window.__lvDropRound(); }); await B.evaluate(() => window.__go()); ok(await wait(() => B.evaluate(() => SHV.msg === 'gone')) && !dirs().length, '저장하는 순간 다른 PC가 삭제해도 폴더가 되살아나지 않음', [dirs(), await B.evaluate(() => [SHV.msg, SHV.err])]);
    }
    if (part === '6') {   // 시계가 한 시간 빠른 PC가 저장한 뒤: 저장한 때가 똑같은 두 저장
      await open2(B); await skew(B, 3600e3); await set(B, { [D('F3')]: '25.5' }); await all('F3', '25.5'); await idle(B); await sleep(4500); await B.evaluate(() => { mgWait = async () => {}; const w = LVShare.write; LVShare.write = async (h, d, n, x) => { if (n === '측정.json' && !window.__at) { window.__at = 1; window.__sv = JSON.parse(x).saved; await new Promise(r => { window.__go = r; }); } return w(h, d, n, x); }; });
      await A.evaluate(() => { mgWait = async () => {}; }); await set(B, { [D('D11')]: '0.5511' }); await B.waitForFunction(() => window.__at); await set(A, { [D('E11')]: '0.6622' }); await wait(async () => val(disk().entry, 'E11') === '0.6622'); const a = disk().saved, s = await B.evaluate(() => window.__sv); await B.evaluate(() => window.__go()); console.log('   저장한 때', a, s);
      ok(await all('E11', '0.6622') && await all('D11', '0.5511'), '저장한 때가 비슷하거나 같아도 덮인 값을 되찾음', await now(['E11', 'D11']));
      await idle(A); await idle(B); await sleep(4500); const d = path.join(root, '2026', dirs()[0], '시험기록부', '_프로그램용', '측정.json'), j = JSON.parse(fs.readFileSync(d, 'utf8')); j.entry.wb[DUST].vals[D('G3')].v = '733'; j.revs.push('다른저장'); fs.writeFileSync(d, JSON.stringify(j)); ok(await all('G3', '733'), '저장한 때가 똑같은 파일이라도 이름표가 다르면 받음', await now(['G3']));
    }
    for (const p of [A, B]) ok(!p.__errs.length, p.__name + ' 화면 오류 없음', p.__errs.slice(0, 3));
  } catch (e) { fail++; console.log('✖ 시험 중 예외 ' + String(e && e.stack || e).slice(0, 900)); }
  console.log(`co_edge${part}: ${pass}/${pass + fail}`); await b.close(); S.close(); process.exit(fail ? 1 : 0);
})();
