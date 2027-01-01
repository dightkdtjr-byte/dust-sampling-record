// 측정 하나를 두 PC가 같이 열고 고침: 묻지 않고, 칸마다 합쳐 저장하고, 서로의 값이 저절로 들어오는가 (이름은 모두 지어낸 것)
//   node verify_js/co_edit.cjs <시험기록부.html> <빈 임시 폴더> <1|2|3|4|5>   (5: 3과 같은데 공유 폴더가 느릴 때. 옮긴 폴더를 다른 PC가 옛 이름으로 다시 만들지 않는가)
if (process.argv[4] === '5') { const http = require('http'), mk = http.createServer; http.createServer = (...a) => { const i = a.findIndex(x => typeof x === 'function'), h = a[i]; a[i] = (q, r) => setTimeout(() => h(q, r), Math.random() * 120 * (Math.random() < .1 ? 6 : 1)); return mk.apply(http, a); }; }
const { chromium, fs, path, start, pc, saved, idle, typeIn, newRound, J, tree, SITE, RND, DUST, DUSTV, SOX } = require('./_pc2.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 600))); };
const D = c => '계산과정!' + c, sleep = ms => new Promise(r => setTimeout(r, ms));
(async () => {
  const [html, tmp, no] = process.argv.slice(2), slow = no === '5', part = slow ? '3' : no, root = path.join(tmp, 'LABVAULT'); const S = start(html, root), b = await chromium.launch();
  const open2 = async (p, st = '#1') => { await p.evaluate(a => shOpenPath(a), [SITE, RND, '시험기록부', st]); await p.waitForFunction(() => RD && RD.cur, null, { timeout: 30000 }); await idle(p); };
  const set = (p, o, f = DUST) => p.evaluate(([f, o]) => { for (const [c, v] of Object.entries(o)) entSet(f, c, v); saveEntry(); shAuto(50); }, [f, o]);
  const dirs = () => { const y = path.join(root, '2026'); return fs.readdirSync(y).filter(n => n !== '허가증'); };
  const disk = (i = 0) => J(root, '2026', dirs()[i], '시험기록부', '_프로그램용', '측정.json');
  const val = (e, c, f = DUST) => ((((e || {}).wb || {})[f] || {}).vals || {})[c] ? e.wb[f].vals[c].v : undefined, scr = p => p.evaluate(() => clone(entry));
  const wait = async (fn, ms = 25000) => { const t = Date.now(); while (Date.now() - t < ms) { if (await fn()) return true; await sleep(250); } return false; };
  try {
    const A = await pc(b, S, 'A'); await newRound(A, '오설록', part === '3' ? ['#1', '#2'] : ['#1']); const t0 = await A.evaluate(() => SHV.at || 0);
    if (part === '3') { await A.evaluate(() => rdMakeFolders()); await idle(A); }
    if (await A.evaluate(() => RD.cur !== '#1')) { await A.evaluate(() => rdUse('#1')); await idle(A); } await set(A, DUSTV); await saved(A, t0); await idle(A);
    if (part === '3') { await A.evaluate(() => { shAllSoon(true); }); await wait(async () => dirs().length === 2); }
    const B = await pc(b, S, 'B'); await open2(B); ok(!B.__dlg.length, '다른 PC가 열어 둔 측정도 묻지 않고 열림', B.__dlg);
    const both = async (c, v, f) => wait(async () => String(val(await scr(A), c, f)) === String(v) && String(val(await scr(B), c, f)) === String(v) && String(val(disk().entry, c, f)) === String(v));
    if (part === '1') {
      await set(A, { [D('H3')]: '19.1' }); await set(B, { [D('M3')]: '7.7' });
      ok(await both(D('H3'), '19.1') && await both(D('M3'), '7.7'), '서로 다른 칸은 둘 다 남고, 두 화면에 모두 들어옴', [val(disk().entry, D('H3')), val(disk().entry, D('M3'))]);
      await set(A, { [D('F3')]: '21' }); await idle(A); await sleep(300); await set(B, { [D('F3')]: '22' }); ok(await both(D('F3'), '22'), '같은 칸은 나중에 저장한 값', val(disk().entry, D('F3')));
      await A.evaluate(() => { entry.quick = entry.quick || {}; delete entry.wb; entry.wb = {}; info.reqno = '견본-7'; saveInfo(); saveEntry(); shAuto(50); }); ok(await wait(async () => (await B.evaluate(() => info.reqno)) === '견본-7' && !(await scr(B)).wb[DUST] && !disk().entry.wb[DUST]), '한쪽에서 기록부를 비우면 다른 쪽도 비고, 기본정보도 들어옴', Object.keys(disk().entry.wb));
      await set(A, DUSTV); ok(await both(D('H3'), '18.4'), '다시 넣은 값이 들어옴');
      // 치는 중인 칸은 그대로
      await B.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, DUST); await B.waitForSelector('.entry [data-ec]'); const el = `[data-ec="${D('G3')}"]`; await B.click(el); await B.fill(el, ''); await B.type(el, '75', { delay: 50 });
      await set(A, { [D('H3')]: '20.5' }); await idle(A); for (const ch of '1.9') { await B.keyboard.type(ch); await sleep(900); } await sleep(5000); const typed = await B.evaluate(() => document.activeElement.value); await B.keyboard.press('Tab');
      ok(typed === '751.9' && await both(D('G3'), '751.9') && await both(D('H3'), '20.5'), '치고 있던 칸은 지워지지 않고, 다른 PC 값도 들어옴', [typed, val(disk().entry, D('G3')), val(disk().entry, D('H3'))]);
      const view = await wait(() => B.evaluate(c => { const e = document.querySelector(`[data-ec="${c}"]`); return !!e && e.value === '20.5'; }, D('H3'))); ok(view, '값 넣는 화면의 칸에도 다른 PC 값이 보임');
      const txt = await A.evaluate(() => document.body.innerText) + await B.evaluate(() => document.body.innerText); ok(!/자동 저장이 멈췄|그래도 저장|내 값으로 저장/.test(txt), '자동 저장이 멈췄다는 글이 없음');
      // 껐다 켠 PC: 그 사이 바뀐 값을 받고, 못 쓰고 닫은 값도 남음
      await B.evaluate(() => { location.hash = ''; }); await idle(B); S.__down = true; await B.evaluate(([f, c]) => { shAutoRun = async () => {}; entSet(f, c, '0.9999'); saveEntry(); rdStash(); rdSave(); shPendSet(true); }, [DUST, D('D3')]); await set(A, { [D('H3')]: '17.7', [D('M3')]: '6.6' }); await idle(A); await B.reload(); await B.waitForFunction(() => typeof SHV !== 'undefined' && SHV.st === 'ok' && RD && RD.cur, null, { timeout: 60000 });
      ok(await both(D('D3'), '0.9999') && await both(D('H3'), '17.7') && await both(D('M3'), '6.6'), '저장하지 못하고 닫은 값과 그 사이 다른 PC가 넣은 값이 모두 남음', [D('D3'), D('H3'), D('M3')].map(c => val(disk().entry, c)));
    }
    if (part === '2') {
      const cs = ['D3', 'F3', 'G3', 'H3', 'M3', 'A11', 'B11', 'D11', 'E11'].map(D), L = {}; let seed = 7; const rnd = n => (seed = (seed * 1103515245 + 12345) % 2147483648) % n;
      for (let k = 0; k < 14; k++) { const i = rnd(9), j = (i + 1 + rnd(8)) % 9, x = (1 + k / 100).toFixed(2), y = (2 + k / 100).toFixed(2); (L[cs[i]] = L[cs[i]] || []).push([x, Date.now()]); (L[cs[j]] = L[cs[j]] || []).push([y, Date.now()]); await Promise.all([set(A, { [cs[i]]: x }), set(B, { [cs[j]]: y })]); await sleep([0, 120, 400, 1300][rnd(4)]); }
      const same = async () => { const a = await scr(A), q = await scr(B), d = disk().entry; return Object.entries(L).filter(([c, l]) => { const t = l[l.length - 1][1], okv = l.filter(x => t - x[1] < 2500).map(x => x[0]), v = String(val(d, c)); return !okv.includes(v) || [a, q].some(e => String(val(e, c)) !== v); }); };   // 2.5초 안에 둘이 같은 칸을 고쳤으면 그 가운데 하나
      ok(await wait(async () => !(await same()).length, 40000), '두 PC가 14번 동시에 저장해도 없어지는 값이 없음', await same());
      // 서로 기다리지 못하고 통째로 덮은 경우
      await idle(A); await idle(B); await sleep(4500); await B.evaluate(() => { mgWait = async () => {}; const w = LVShare.write; window.__w = w; LVShare.write = async (h, d, n, x) => { if (n === '측정.json') { window.__at = 1; await new Promise(r => { window.__go = r; }); } return w(h, d, n, x); }; });
      await set(B, { [D('D11')]: '0.5511' }); await B.waitForFunction(() => window.__at); await A.evaluate(() => { mgWait = async () => {}; }); await set(A, { [D('E11')]: '0.6622', [D('D11')]: '0.1' }); await wait(async () => val(disk().entry, D('E11')) === '0.6622'); await B.evaluate(() => { LVShare.write = window.__w; window.__go(); });
      ok(await both(D('E11'), '0.6622') && await both(D('D11'), '0.5511'), '한쪽이 통째로 덮어도 덮인 값을 되찾음 (같은 칸은 나중 것)', [val(disk().entry, D('E11')), val(disk().entry, D('D11')), val(await scr(A), D('E11'))]);
      await sleep(6000); const n0 = S.log.length; await sleep(16000); const wr = S.log.slice(n0).filter(x => /^PUT/.test(x)); ok(wr.length <= 2, '가만히 두면 서로 번갈아 저장하지 않음', wr); const x = S.log.slice(n0).length; console.log('   16초 동안 물은 횟수(두 PC)', x);
      const xs = tree(root).filter(n => /\(2\)|\.xlsx$/.test(n)); ok(!xs.some(n => /\(2\)/.test(n)), '비켜 둔 엑셀 사본이 생기지 않음', xs);
    }
    if (part === '3') {
      await open2(B); await B.evaluate(() => rdUse('#2')); await idle(B); await B.evaluate(f => { entry.quick = { [f + '|o2']: { v: '11.5' } }; saveEntry(); shAuto(50); }, SOX); await idle(B);
      await set(A, { [D('H3')]: '19.3' }); await idle(A); ok(await wait(() => A.evaluate(f => withJob('#2', () => ((entry.quick || {})[f + '|o2'] || {}).v === '11.5'), SOX)), '다른 배출구에 넣은 값도 들어옴');
      // 채취일을 바꿈: 폴더가 둘로 갈라지지 않음
      const n0 = dirs().length; await A.evaluate(() => { const m = { '2026-11-20': '2026-11-23' }; for (const c of RD.stacks) rdSetMeta(c, { days: m, sample: '2026-11-23', dayHand: '1' }); }); await idle(A); await A.evaluate(() => shAllSoon(true)); await sleep(6000); await idle(A);
      await B.evaluate(() => rdUse('#1')); await idle(B); await set(B, { [D('M3')]: '5.5' }); ok(await wait(async () => val(await scr(A), D('M3')) === '5.5'), '채취일을 바꾼 뒤에도 서로 이어짐', await A.evaluate(() => [SHV.path, SHV.msg])); await sleep(6000); await idle(A); await idle(B);
      await wait(async () => (await A.evaluate(() => SHV.path.join())) === (await B.evaluate(() => SHV.path.join())));   // 옮긴 자리는 몇 초마다 봄
      const ps = [await A.evaluate(() => SHV.path), await B.evaluate(() => SHV.path)]; ok(ps[0][1] === '2026-11-23 회차' && ps[0].join() === ps[1].join(), '두 PC가 같은 새 채취일의 측정을 씀', ps); ok(dirs().length === n0, '측정 폴더가 더 생기지 않음', dirs()); if (slow) { await sleep(17000); ok(dirs().length === n0 && !dirs().some(d => /11\. 20/.test(d)), '폴더를 다시 살핀 뒤에도 그대로', dirs()); throw 0; }
      const r = await A.evaluate(() => rdSetNo('#1', 'MAMO-2026-77')); ok(!r.fail && await wait(() => B.evaluate(() => info.repno === 'MAMO-2026-77')) && await wait(async () => dirs().some(d => /^77\. /.test(d))) && dirs().length === n0, '성적서 번호도 바꿀 수 있고 다른 PC에 들어옴', [r, dirs()]);
      await set(B, { [D('F3')]: '23.3' }); ok(await wait(async () => val(await scr(A), D('F3')) === '23.3') && dirs().length === n0, '폴더 번호가 바뀐 뒤에도 이어짐', dirs());
      await A.evaluate(() => { const P = clone(pm.permit); P.stacks[0].items[0].limits = ['25(12)']; pm.permit = P; savePermit(); shAuto(50); }); await idle(A); await set(B, { [D('G3')]: '755' }); await idle(B); const R = J(root, '_프로그램용', '회차', fs.readdirSync(path.join(root, '_프로그램용', '회차')).find(n => /11-23/.test(n)), '_프로그램용', '회차.json'); ok(R && R.permit.stacks[0].items[0].limits[0] === '25(12)', '고친 허가증을 다른 PC가 되돌리지 않음', R && R.permit.stacks[0].items[0]);
      await B.evaluate(() => { window.confirm = () => true; }); const del = await A.evaluate(async () => { const h = await LVShare.ready(false), id = RD.id, sid = SHV.id; clearTimeout(shTimer); SHV.pending = false; await LVShare.write(h, [LVShare.P, '삭제'], id + '.json', JSON.stringify({ at: new Date().toISOString() })); await h.dropRound(SHV.path[0], SHV.path[1]); window.__lvDropRound(); return sid; }); await set(B, { [D('G3')]: '756' }); await idle(B); await sleep(1500); ok(!dirs().length && await B.evaluate(() => SHV.msg === 'gone'), '다른 PC가 삭제한 측정을 되살리지 않음', [dirs(), del]);
    }
    if (part === '4') {   // 합치기 셈만: 무작위로 만든 값 300벌
      const r = await A.evaluate(f => { let sd = 11; const rn = n => (sd = (sd * 1103515245 + 12345) % 2147483648) % n, cs = [...entryCells(f)].slice(0, 24), bad = []; let n = 0;
        const mk = () => { const o = { info: cleanInfo(info), entry: clone(entry) }; return o; }, ed = (o, tag) => { const ch = {}; const V = o.entry.wb[f].vals; for (let i = 0; i < 6; i++) { const c = cs[rn(cs.length)]; if (rn(4)) V[c] = { v: tag + i, s: 't' }; else delete V[c]; ch[c] = V[c] ? V[c].v : undefined; } if (rn(2)) { o.info.reqno = tag; ch.reqno = tag; } return ch; };
        for (let k = 0; k < 300; k++) { const B = mk(); ed(B, 'b' + k + '_'); const M = clone(B), T = clone(B), cm = ed(M, 'm' + k + '_'), ct = ed(T, 't' + k + '_'), R = mgAll(clone(B), M, T, true), v = c => R.entry.wb[f].vals[c] && R.entry.wb[f].vals[c].v, bv = c => B.entry.wb[f].vals[c] && B.entry.wb[f].vals[c].v;
          for (const c of cs) { const w = c in cm && cm[c] !== bv(c) ? cm[c] : c in ct ? ct[c] : bv(c); n++; if (v(c) !== w) bad.push([k, c, v(c), w]); } if (R.info.reqno !== (cm.reqno || ct.reqno || B.info.reqno)) bad.push([k, 'reqno']); if (mgS(mgAll(R, R, R, true)) !== mgS(R)) bad.push([k, 'idem']); }
        return { n, bad: bad.slice(0, 5) }; }, DUST); ok(r.n > 5000 && !r.bad.length, `무작위 300벌 ${r.n}칸이 규칙대로 합쳐짐`, r.bad);
      // 로우데이터 표와 그림, 기록부 두 벌
      const c2 = await A.evaluate(() => { const f = FILE_LIST.find(x => rawSlots(x).length), s = rawSlots(f)[0].slot, e = () => ({ info: cleanInfo(info), entry: emptyEntry() }), w = (raw, pics) => ({ on: true, date: null, vals: {}, gone: {}, pick: {}, ok: { batch: null }, sent: null, dl: null, at: '', raw, pics }), R = h => ({ [s]: { name: h, from: 'paste', at: '', n: 1, m: 1, h } }), P = k => ({ id: 'aaaa' + k, ext: 'png', name: k, w: 1, h: 1, k, from: 'add', at: '' });
        const B = e(), M = e(), T = e(); B.entry.wb[f] = w(R('a'), [P('p1')]); M.entry.wb[f] = w(R('a'), [P('p1'), P('p2')]); T.entry.wb[f] = w(R('b'), [P('p3')]); const X = mgAll(B, M, T, true).entry.wb[f]; return [X.raw[s].h, X.pics.map(p => p.k).sort().join()]; }); ok(c2.join('|') === 'b|p2,p3', '로우데이터 표와 그림도 더한 것은 남고 지운 것은 빠짐', c2);
    }
    for (const p of [A, B]) ok(!p.__errs.length, p.__name + ' 화면 오류 없음', p.__errs.slice(0, 3));
  } catch (e) { if (e !== 0) fail++; if (e !== 0) console.log('✖ 시험 중 예외 ' + String(e && e.stack || e).slice(0, 900)); }
  console.log(`co_edit${no}: ${pass}/${pass + fail}`); await b.close(); S.close(); process.exit(fail ? 1 : 0);
})();
