// 진행 창은 오류가 나도 닫히고 글쇠가 풀리는가 · 삭제한 측정을 같은 사업장·같은 날로 다시 만들면 보이고 저장되고 성적서도 올라가는가
//   node verify_js/busy_del.cjs <LABVAULT.html>
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs');
(async () => { const T = await H.start(), R = H.report('busy_del'); try {
  const p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); await T.quick(f, '#1', '황화수소', '1.2'); await f.evaluate(() => rdUse('#2')); await w(600); await T.quick(f, '#2', '황화수소', '1.1'); await w(3000); await T.idle(f);
  const ids0 = await f.evaluate(() => { rdStash(); return [RD.id, ...RD.stacks.map(c => RD.jobs[c].sh.id)]; }), day = await f.evaluate(() => isoDate(info.sample));
  // ── 진행 창
  await T.go(p, ''); await w(1200); await p.evaluate(() => { window.__k = 0; document.addEventListener('keydown', () => { window.__k++; }); });
  const on = () => p.evaluate(() => [LVShare.busyOn(), !!document.querySelector('#lvBusy')]);
  const b1 = await p.evaluate(async () => { const o = []; for (const fn of [async () => { throw new Error('가'); }, () => { throw new Error('나'); }, async s => { await LVShare.busy('안', async () => { throw new Error('다'); }).catch(() => {}); o.push(LVShare.busyOn()); throw new Error('라'); }]) { try { await LVShare.busy('시험', fn); o.push('끝'); } catch (e) { o.push(e.message); } o.push(LVShare.busyOn(), !!document.querySelector('#lvBusy')); } return o; });
  R.chk(JSON.stringify(b1) === JSON.stringify(['가', false, false, '나', false, false, true, '라', false, false]), '하던 일이 오류로 끝나도 진행 창이 닫힘 (겹쳐 부른 것 포함)', b1);
  const b2 = await f.evaluate(async () => { try { await LVShare.busy('시험', async () => { throw new Error('마'); }); } catch (e) { return e.message; } }); R.chk(b2 === '마' && !(await on()).some(Boolean), '시험기록부 창에서 부른 진행 창도 오류 뒤에 닫힘', [b2, await on()]);
  await p.evaluate(() => { window.__hold = LVShare.busy('시험', () => new Promise((ok, no) => { window.__no = no; })).catch(e => e.message); }); await w(300); const k0 = await p.evaluate(() => window.__k); await p.keyboard.press('a'); await p.keyboard.press('Escape'); const k1 = await p.evaluate(() => window.__k), o1 = await on();
  await p.evaluate(() => window.__no(new Error('바'))); await w(200); await p.keyboard.press('a'); const k2 = await p.evaluate(() => window.__k);
  R.chk(k1 === k0 && o1[0] && o1[1] && k2 === k0 + 1 && !(await on()).some(Boolean), '하는 동안은 글쇠가 막히고(Esc 로 닫히지 않음) 오류로 끝나면 바로 풀림', [k0, k1, k2, o1]);
  { const y = (await T.tree(p, 0)).find(x => /^\d{4}\/$/.test(x)).slice(0, 4), D = (await T.dirs(p))[0];
    const b3 = await p.evaluate(async ([y, D]) => { const o = LVShare.write; LVShare.write = async () => { throw new DOMException('끊김', 'NoModificationAllowedError'); }; window.__ts = []; const t = toast; toast = (m, x) => { window.__ts.push(String(m)); return t(m, x); }; let err = ''; try { await fwDrop([new File(['x'], '메모.txt')], [y, D, '시험기록부']); } catch (e) { err = String(e); } LVShare.write = o; return { err, on: LVShare.busyOn(), ts: window.__ts.slice() }; }, [y, D]);
    R.chk(!b3.on && !(await on())[1] && (b3.err || b3.ts.length), '파일을 넣다가 쓰지 못해도 진행 창이 닫히고 알림', b3); }
  // ── 측정을 통째로 삭제한 뒤 같은 사업장·같은 날로 다시 만듦
  await p.evaluate(() => curDelete()); await p.waitForFunction(() => !LVShare.busyOn(), null, { timeout: 60000 }); await w(1500);
  const marks = () => p.evaluate(async () => { try { let d = await navigator.storage.getDirectory(); for (const x of ['_프로그램용', '삭제']) d = await d.getDirectoryHandle(x); const o = []; for await (const [n] of d.entries()) o.push(n.replace(/\.json$/, '')); return o; } catch (e) { return []; } });
  const m1 = await marks(); R.chk(ids0.every(i => m1.includes(i)) && !(await T.dirs(p)).length, '삭제하면 측정 폴더가 없어지고 삭제 표식이 남음', [m1.length, await T.dirs(p)]);
  await T.go(p, '#work'); await w(1000); await T.make(p, f, { stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); await T.quick(f, '#1', '황화수소', '2.2'); await f.evaluate(() => rdUse('#2')); await w(600); await T.quick(f, '#2', '황화수소', '2.1'); await w(3000); await T.idle(f); await f.evaluate(() => rdUse('#1')); await w(800); await T.idle(f);
  const n1 = await f.evaluate(() => { rdStash(); return { ids: [RD.id, ...RD.stacks.map(c => RD.jobs[c].sh.id)], msg: SHV.msg, err: SHV.err, day: isoDate(info.sample) }; }), mjson = c => f.evaluate(async ([day, c]) => { const m = await LVShare.readJSON(await LVShare.ready(false), ['가람산업(주)', day + ' 회차', '시험기록부', c, LVShare.P], '측정.json'); return m ? [m.id, m.saved, JSON.stringify(m.entry.quick || {})] : null; }, [day, c]);
  const j1 = await mjson('#1'), j2 = await mjson('#2'), d1 = await T.dirs(p);
  R.chk(n1.day === day && !n1.ids.some(i => m1.includes(i)) && !n1.msg && !n1.err && d1.length === 2 && j1 && j2 && /2\.2/.test(j1[2]) && /2\.1/.test(j2[2]), '같은 사업장·같은 날로 다시 만든 측정이 저장됨 (삭제 표식에 걸리지 않음)', [n1, d1, j1 && j1[2], j2 && j2[2]]);
  // 폴더에 넣은 파일을 읽음 (삭제 표식 때문에 건너뛰지 않음)
  const h1 = await SP.form(f, '#1', '암모니아'); await T.idle(f); const y = (await T.tree(p, 0)).find(x => /^\d{4}\/$/.test(x)).slice(0, 4), D1 = d1.find(x => /#1$/.test(x)), sub = (await T.tree(p, 3)).filter(x => x.startsWith(y + '/' + D1 + '/시험기록부/') && /암모니아\/$/.test(x))[0];
  await p.evaluate(async ([dir, b]) => { let d = await navigator.storage.getDirectory(); for (const x of dir) d = await d.getDirectoryHandle(x); const s = await (await d.getFileHandle('넣음.xlsx', { create: true })).createWritable(); await s.write(Uint8Array.from(atob(b), c => c.charCodeAt(0))); await s.close(); }, [sub.split('/').filter(Boolean), h1]);
  let got = null; for (let i = 0; i < 20 && !got; i++) { await f.evaluate(() => rdFolderScan()); await w(700); got = await f.evaluate(() => { const x = FILE_LIST.find(x => /암모니아/.test(x)), s = entry.wb[x] && entry.wb[x].src; return s && s.name; }); } await T.idle(f);
  R.chk(got === '넣음.xlsx' && !(await f.evaluate(() => SHV.msg)), '다시 만든 측정의 폴더에 넣은 파일을 읽음', got);
  // 성적서가 올라감
  await f.evaluate(() => rdSetStep('rep')); const rw = await T.rep(p); for (let i = 0; i < 40 && (await rw.evaluate(() => Object.keys(window.__sgsTest.reports()).length)) < 1; i++) await w(500);
  let reps = []; for (let i = 0; i < 30 && !reps.length; i++) { await p.evaluate(() => repSync()).catch(() => {}); await w(1000); reps = await f.evaluate(async day => (await LVShare.list(await LVShare.ready(false), ['가람산업(주)', day + ' 회차', '성적서', LVShare.P])).map(x => x.name).filter(n => /^성적서_.*\.json$/.test(n)), day); }
  R.chk(reps.some(x => /성적서_#1/.test(x)), '다시 만든 측정의 성적서가 공유 폴더에 올라감', reps);
  // ── 배출구 하나만 지움: 남은 배출구는 계속 저장되고 성적서도 올라감
  await f.evaluate(() => rdSetStep('in')); await T.go(p, ''); await w(1500); await p.evaluate(() => fwLoad()); await w(1200);
  await p.locator('#fwMain .fw-row').filter({ hasText: '가람산업(주) #2' }).first().click(); await w(500); await p.locator('#fwFoot [data-fw-do="del"]').click(); for (let i = 0; i < 80 && ((await T.dirs(p)).some(x => x.includes('#2')) || await p.evaluate(() => LVShare.busyOn())); i++) await w(400); await w(800);
  const m2 = await marks(), s2 = await p.evaluate(() => ({ ms: FW.ms.map(m => m.stack), on: LVShare.busyOn() })), r2 = await f.evaluate(() => ({ stacks: RD.stacks, cur: RD.cur, msg: SHV.msg }));
  R.chk(m2.includes(n1.ids[2]) && !m2.includes(n1.ids[0]) && !m2.includes(n1.ids[1]) && s2.ms.join() === '#1' && !s2.on && r2.stacks.join() === '#1' && !r2.msg, '배출구 하나를 지우면 그 배출구에만 삭제 표식 (측정 전체·남은 배출구에는 없음)', [m2.length - m1.length, s2, r2]);
  const sv0 = (await mjson('#1'))[1]; await T.go(p, '#work'); await w(1000); await T.quick(f, '#1', '황화수소', '2.6'); await w(5500); await T.idle(f); const j3 = await mjson('#1');
  R.chk(j3 && j3[1] !== sv0 && /2\.6/.test(j3[2]) && !(await f.evaluate(() => SHV.msg)) && (await T.dirs(p)).length === 1, '남은 배출구는 계속 저장되고 지운 배출구 폴더는 되살아나지 않음', [j3 && j3[2], await T.dirs(p)]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, 'ERR 멈춤', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); process.exit(0); })();
