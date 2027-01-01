// 성적서 번호가 없는 측정 폴더: 「분석 전 …」 → 채취일이 정해지면 「채취 26. 12. 20. …」 → 번호를 넣으면 「37. …」
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_day_dir'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), wait = async (fn, n = 40) => { for (let i = 0; i < n; i++) { if (fn(await T.dirs(p))) break; await p.waitForTimeout(500); } await T.idle(f); return (await T.dirs(p)).sort(); };
  await T.make(p, f, { repno: {} }); let d = await wait(x => x.length === 2);
  R.chk(d.join('|') === '분석 전 가람산업(주) #1|분석 전 가람산업(주) #2', '1. 번호·채취일이 없으면 「분석 전 …」', d);
  // 자료를 넣어 둔 뒤 이름이 바뀌어도 그대로 따라가야 함
  await p.evaluate(async () => { const y = String(new Date().getFullYear()), r = await navigator.storage.getDirectory(), k = await (await (await r.getDirectoryHandle(y)).getDirectoryHandle('분석 전 가람산업(주) #1')).getDirectoryHandle('채취기록부'), w = await (await k.getFileHandle('현장메모.txt', { create: true })).createWritable(); await w.write('메모'); await w.close(); });
  const y = String(new Date().getFullYear()), dd = `${y}-12-20`, tag = `채취 ${y.slice(2)}. 12. 20.`;
  await T.go(p, '#home'); await p.evaluate(async y => { FW.path = [y, '분석 전 가람산업(주) #1']; await fwLoad(); }, y);
  await T.day(f, dd); d = await wait(x => x.some(n => n.startsWith(tag)));
  const cur = await f.evaluate(() => RD.cur); R.chk(d.length === 2 && d.includes(`${tag} 가람산업(주) ${cur}`), '2. 채취일이 정해지면 폴더 이름이 채취일로', d);
  const other = cur === '#1' ? '#2' : '#1'; await f.evaluate(async ([o, v]) => { await rdUse(o); rdSetMeta(o, { sample: v }); }, [other, dd]); d = await wait(x => x.every(n => n.startsWith(tag)));
  R.chk(d.length === 2 && d.every(n => n.startsWith(tag)), '3. 다른 배출구도', d);
  await p.evaluate(() => fwLoad()); await p.waitForTimeout(800);
  R.chk(await p.evaluate(() => FW.path[1] || '') === `${tag} 가람산업(주) #1`, '4. 첫 화면에서 보고 있던 폴더도 새 이름으로 따라감', await p.evaluate(() => FW.path));
  let tr = await T.tree(p, 3); R.chk(tr.some(x => x.includes(`${tag} 가람산업(주) #1/채취기록부/현장메모.txt`)), '5. 넣어 둔 파일이 그대로 있음', tr.filter(x => /메모/.test(x)));
  // 번호 예시는 이미 쓴 번호 다음
  await T.day(f, `${y}-12-21`); d = await wait(x => x.some(n => n.includes('12. 21.'))); R.chk(d.length === 2 && d.filter(n => n.includes('12. 21.')).length === 1, '6. 채취일을 고치면 그 배출구 폴더만 바뀜', d);
  // 진짜 1번 측정이 생겨도 임시 번호와 겹치지 않음
  await f.evaluate(() => rdUse('#1')); await p.waitForTimeout(500);
  const r = await f.evaluate(() => rdSetNo('#1', 'MAMO-2026-37')); d = await wait(x => x.some(n => /^37\./.test(n)));
  R.chk(d.length === 2 && d.includes('37. 가람산업(주) #1') && d.filter(n => /^\d/.test(n)).length === 1, '7. 번호를 넣으면 그 배출구만 「37. …」', { d, r });
  tr = await T.tree(p, 3); R.chk(tr.some(x => x.includes('37. 가람산업(주) #1/채취기록부/현장메모.txt')), '8. 번호로 바뀐 뒤에도 파일이 있음', tr.filter(x => /메모/.test(x)));
  await T.day(f, `${y}-12-22`); await p.waitForTimeout(1500); await T.idle(f); d = await T.dirs(p); R.chk(d.includes('37. 가람산업(주) #1') && d.length === 2, '9. 번호가 있으면 채취일을 고쳐도 폴더 이름 그대로', d);
  // 번호를 지우면 다시 채취일
  await f.evaluate(() => { info.repno = ''; info.repnoAt = noStamp(info.repnoAt); saveInfo(); shAuto(100); }); d = await wait(x => !x.some(n => /^37\./.test(n)));
  R.chk(d.length === 2 && d.includes(`채취 ${y.slice(2)}. 12. 22. 가람산업(주) #1`), '10. 번호를 지우면 다시 채취일로', d);
  // 전에 만든 번호 폴더(번호를 넣은 적 없음)는 그대로, 다음 번호 예시는 그 다음
  const old = await p.evaluate(async () => { const h = await LVShare.ready(false), y = String(new Date().getFullYear()), rnd = LVShare.ROUND(y + '-03-02'); h.wantNo('견본산업(주)', rnd, '#5', 9); await LVShare.sub(h, LVShare.jobPath(y + '-03-02', '견본산업(주)', '#5', '시험기록부', y + '-03-02'), true); const a = await h.nameDay('견본산업(주)', rnd, '#5', y + '-03-02', false); return { dir: a.dir, no: a.no, same: await h.sameNo((await h.measures()).find(i => !i.no)) }; });
  R.chk(old.dir === '09. 견본산업(주) #5' && !old.same.length, '11. 전에 만든 번호 폴더는 그대로 · 번호 없는 폴더끼리 「같은 번호」 알림 없음', old);
  const ex = await f.evaluate(async () => { REPNO_EX.key = ''; REPNO_EX.at = 0; repnoEx(); for (let i = 0; i < 20 && !REPNO_EX.n; i++) await new Promise(r => setTimeout(r, 500)); return repnoEx(); }); R.chk(/-10$/.test(ex) || /-11$/.test(ex), '12. 번호 예시는 이미 쓴 가장 큰 번호(9) 다음', ex);
  // 이름을 바꾸는 바로 그 사이에 사람이 옛 폴더에 파일을 넣음(새 파일 · 고친 파일): 잃지 않아야 함
  const race = await p.evaluate(async () => { const h = await LVShare.ready(false), y = String(new Date().getFullYear()), rnd = LVShare.ROUND(y + '-04-02'), root = await navigator.storage.getDirectory();
    const put = async (dir, n, t) => { let d = root; for (const x of dir) d = await d.getDirectoryHandle(x); const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(t); await w.close(); }, get = async (dir, n) => { try { let d = root; for (const x of dir) d = await d.getDirectoryHandle(x); return await (await (await d.getFileHandle(n)).getFile()).text(); } catch (e) { return null; } };
    h.wantDay('견본산업(주)', rnd, '#7', ''); await LVShare.sub(h, LVShare.jobPath(y + '-04-02', '견본산업(주)', '#7', '시험기록부', y + '-04-02'), true); const A = [y, '분석 전 견본산업(주) #7'], B = [y, `채취 ${y.slice(2)}. 04. 02. 견본산업(주) #7`]; await put([...A, '채취기록부'], '고침.txt', '처음');
    const orig = FileSystemDirectoryHandle.prototype.removeEntry; let hit = 0; FileSystemDirectoryHandle.prototype.removeEntry = async function (n, o) { if (n === '폴더.json' && !hit) { hit = 1; await put([...A, '채취기록부'], '방금.txt', '새것'); await put([...A, '성적서'], '참고.txt', '새것2'); await put([...A, '채취기록부'], '고침.txt', '나중'); } return orig.call(this, n, o); };
    let r; try { r = await h.nameDay('견본산업(주)', rnd, '#7', y + '-04-02'); } finally { FileSystemDirectoryHandle.prototype.removeEntry = orig; }
    let left = true; try { await (await root.getDirectoryHandle(y)).getDirectoryHandle(A[1]); } catch (e) { left = false; }
    return { hit, dir: r && r.dir, a: await get([...B, '채취기록부'], '방금.txt'), b: await get([...B, '성적서'], '참고.txt'), c: await get([...B, '채취기록부'], '고침.txt'), left }; });
  R.chk(race.hit && race.a === '새것' && race.b === '새것2' && race.c === '나중' && !race.left, '13. 이름을 바꾸는 사이에 넣거나 고친 파일도 새 폴더로 옮겨짐 (옛 폴더는 없어짐)', race);
  R.chk(!T.errs.length, '오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); process.exitCode = 1; } R.done(); await T.close(); })();
