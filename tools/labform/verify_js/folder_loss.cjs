const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs');
// 사람이 폴더에 넣은 파일을 잃거나, 옛 파일이 화면에서 고친 값을 되돌리지 않는가 (채취일 고침 · 엑셀로 열어 둠 · 확인 필요 파일과 같은 이름 · 사업장명 고침 · 읽기가 끊김)
(async () => { const T = await H.start(), R = H.report('folder_loss'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), it = (name, l, masterId) => ({ name, unit: 'ppm', limits: [l], masterId });
  await T.make(p, f, { P: { id: 'a', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [it('염화수소', '3', 'hcl'), it('암모니아', '20', 'nh3'), it('황화수소', '5', 'h2s')] }, { code: '#2', items: [it('암모니아', '20', 'nh3')] }] }, repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); await T.idle(f);
  const h2s = await SP.form(f, '#1', '황화수소'), nh2 = await SP.form(f, '#2', '암모니아'); await f.evaluate(() => rdUse('#1')); await T.idle(f);
  await f.evaluate(() => { window.Z = { x: re => FILE_LIST.find(x => new RegExp(re).test(x)), u8: b => Uint8Array.from(atob(b), c => c.charCodeAt(0)), sig: b => fsSig(Z.u8(b)),
    put: async (dir, n, b) => LVShare.write(await LVShare.ready(false), [...rdFoldPath('#1'), ...dir], n, typeof b === 'string' ? Z.u8(b) : b),
    item: async re => (await LVShare.list(await LVShare.ready(false), rdFoldPath('#1'))).map(x => x.name).find(x => new RegExp(re).test(x)),
    ls: async () => { const h = await LVShare.ready(false), o = []; for (const d of await LVShare.list(h, rdFoldPath('#1'))) if (d.kind === 'directory' && /^\d\d/.test(d.name)) for (const y of await LVShare.list(h, [...rdFoldPath('#1'), d.name])) o.push([d.name + '/' + y.name, fsSig(new Uint8Array(await (await y.handle.getFile()).arrayBuffer()))]); return o; },
    first: () => { const w = entry.wb[Z.x('황화수소')]; return w ? Object.entries(w.vals)[0] : null; }, save: async () => { shAuto(0); await shSettle(); }, scan: async () => { for (let i = 0; i < 100 && (fsBusy || SHV.busy || SHV.pending); i++) await new Promise(r => setTimeout(r, 100)); document.activeElement && document.activeElement.blur(); const g = await rdFolderScan(); await shSettle(); return g; } }; });
  await f.evaluate(async b => { await Z.put([await Z.item('황화수소')], '내가.xlsx', b); await Z.put([await Z.item('황화수소')], '메모.pdf', btoa('memo')); await Z.scan(); await Z.scan(); }, h2s);
  const a0 = await f.evaluate(() => Z.first()); R.chk(!!a0, '넣은 파일을 읽음', a0);
  // ① 화면에서 값을 고치고 채취일을 하루 앞으로
  const a1 = await f.evaluate(async () => { const x = Z.x('황화수소'), [c] = Z.first(), d = new Date(Date.parse(isoDate(info.sample)) - 864e5).toISOString().slice(0, 10); entSet(x, c, '7.77'); for (const k in entry.wb) if (entry.wb[k].date) entry.wb[k].date = d; info.sample = d; RD.autoDay = ''; _saveInfo(); saveEntry(); await Z.save(); await Z.scan(); await Z.scan(); return { d, v: Z.first(), date: entry.wb[x].date, round: rdFoldPath('#1')[1] }; });
  R.chk(a1.v[1] === '7.77' || a1.v[1].v === '7.77', '① 채취일을 고쳐도 옛 파일이 화면에서 고친 값을 되돌리지 않음', a1); R.chk(a1.date === a1.d && a1.round.startsWith(a1.d), '① 고친 채취일 그대로', a1);
  // ② 엑셀로 열어 둔 채(지울 수 없음) 앞 항목을 제외 → 사본이 늘지 않음, 닫으면 따라감
  await f.evaluate(() => { const r = LVShare.remove; window.__rm = r; LVShare.remove = async (h, q, n, x) => /^내가/.test(n) && /03\./.test(q[q.length - 1]) ? false : r(h, q, n, x); rdSetStep('pm'); }); await f.waitForTimeout(500); await f.evaluate(() => document.querySelector('[data-rd-skip="#1|0"]').click()); await f.waitForTimeout(1200);
  const b1 = await f.evaluate(async () => { rdSetStep('in'); for (let i = 0; i < 3; i++) { SHV.saved = Object.assign({}, SHV.saved); await Z.save(); } await Z.scan(); return { ls: (await Z.ls()).map(x => x[0]).filter(x => /내가/.test(x)), v: Z.first() }; });
  R.chk(b1.ls.length === 1 && /^03\./.test(b1.ls[0]) && JSON.stringify(b1.v).includes('7.77'), '② 엑셀로 열어 둔 파일: 저장을 되풀이해도 사본이 늘지 않고 값도 그대로', b1);
  const b2 = await f.evaluate(async () => { LVShare.remove = window.__rm; await Z.save(); await Z.scan(); return { ls: (await Z.ls()).map(x => x[0]), v: Z.first() }; });
  R.chk(b2.ls.filter(x => /내가/.test(x)).join() === '02. 황화수소/내가.xlsx' && b2.ls.includes('02. 황화수소/메모.pdf') && !b2.ls.some(x => /^03/.test(x)) && JSON.stringify(b2.v).includes('7.77'), '② 닫으면 다음 저장 때 새 번호 폴더로 옮김 (다른 파일도 함께)', b2);
  // ③ 다른 배출구 파일이 프로그램이 쓰는 이름으로 들어와 「확인 필요」 → 화면에 값을 넣어도 덮지 않음
  const c1 = await f.evaluate(async b => { const x = Z.x('암모니아'), d = await Z.item('암모니아'); await Z.put([d], outName(x), b); await Z.scan(); await Z.scan(); return { d, n: outName(x), st: FSEEN[[...rdFoldPath('#1'), d, outName(x)].join('/')] }; }, nh2);
  R.chk(/\|wait$/.test(c1.st || ''), '③ 다른 배출구 파일은 확인 필요', c1); await T.quick(f, '#1', '암모니아', '1.1'); await T.idle(f);
  const c2 = await f.evaluate(async b => { await Z.save(); await Z.scan(); const l = await Z.ls(); return { l: l.filter(x => /암모니아/.test(x[0])), has: l.some(x => x[1] === Z.sig(b)), own: l.some(x => x[0].endsWith('/' + outName(Z.x('암모니아'))) && x[1] !== Z.sig(b)) }; }, nh2);
  R.chk(c2.has && c2.own, '③ 화면 값을 저장해도 그 파일은 다른 이름으로 남음', c2);
  // ④ 폴더 읽기가 입력 때문에 끊긴 것은 「못 읽음」으로 세지 않음
  const e1 = await f.evaluate(async () => { const x = Z.x('황화수소'), d = await Z.item('황화수소'), n = outName(x), zip = await JSZip.loadAsync(await buildFile(x)); zip.comment = 'x'; zip.file('docProps/custom-note.txt', '사람이 고침'); const u8 = await zip.generateAsync({ type: 'uint8array' }), key = [...rdFoldPath('#1'), d, n].join('/'); await Z.put([d], n, u8); const was = formRead; const i = document.createElement('input'); document.body.appendChild(i);
    const tries = []; for (let k = 0; k < 3; k++) { fsWait.add(key); fsUnread = true; window.formRead = formRead; const go = rdFolderScan(); setTimeout(() => i.focus(), 5); await go; tries.push(fsTry[key] || 0); i.blur(); } i.remove(); fsUnread = false; fsWait.clear(); return { tries, key }; });
  R.chk(e1.tries[2] < 3, '④ 입력 때문에 끊긴 읽기는 세지 않음', e1); await f.evaluate(async () => { await Z.scan(); await Z.save(); });
  // ⑤ 사업장명을 고쳐 새 폴더로 → 사람이 넣은 파일이 따라감, 예전 폴더는 없어짐
  const g0 = await f.evaluate(() => Z.ls()), g1 = await f.evaluate(async () => { const old = rdFoldPath('#1'); info.site = '가람산업(주) 1공장'; RD.site = info.site; _saveInfo(); await Z.save(); await Z.save(); await Z.scan(); const h = await LVShare.ready(false); return { now: rdFoldPath('#1')[0], ls: await Z.ls(), old: (await LVShare.list(h, old)).map(x => x.name), v: Z.first() }; });
  const mine = g0.filter(x => /내가|메모|\(2\)/.test(x[0])); R.chk(mine.length >= 3 && mine.every(x => g1.ls.some(y => y[0] === x[0] && y[1] === x[1])) && !g1.old.length, '⑤ 사업장명을 고쳐도 사람이 넣은 파일이 모두 새 폴더에 있음', { mine: mine.map(x => x[0]), now: g1.ls.map(x => x[0]), old: g1.old });
  R.chk(JSON.stringify(g1.v).includes('7.77'), '⑤ 화면에서 고친 값도 그대로', g1.v);
  // ⑥ 확인 필요 파일을 그 줄에 직접 첨부해 넣으면 폴더의 표시도 풀림
  const k1 = await f.evaluate(async b => { const l = Object.entries(FSIG).filter(([k, v]) => v === Z.sig(b) + '|wait').map(x => x[0]); const u = Z.u8(b); const R = await formRead('a.xlsx', u); R.sg = fsSig(u); await formApply({ R, code: '#1' }); return { l, now: l.map(k => FSIG[k]) }; }, nh2);
  R.chk(k1.l.length >= 1 && k1.now.every(x => /\|read$/.test(x)), '⑥ 직접 첨부하면 확인 필요 표시가 풀림', k1);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '멈춤', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); process.exit(0); })();
