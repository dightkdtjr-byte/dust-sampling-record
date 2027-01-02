// 전체 삭제(설정): 모든 측정 · 성적서 · 허가증이 공유 폴더와 이 PC에서 없어지고, 표준물질 · QA/QC · 직접 만든 폴더는 그대로
//   node verify_js/del_all.cjs <LABVAULT.html>
//   취소하거나 글을 틀리게 쓰면 아무것도 안 지움 · 물어본 뒤에 다른 PC가 만든 측정은 둠 · 기록을 가진 다른 PC가 켜져도 되살아나지 않음 · 설정에서만 나옴
const H = require('./_flow.cjs'), WL = require('./_wipe.cjs'); const GA = '가람산업(주)', GY = '견본산업(주)', GN = '(주)가나다';
(async () => { const T = await H.start(), R = H.report('del_all'); try {
  const p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); let X = await WL.tools(T, p);
  const mk = async (site, day, stacks) => { await T.go(p, '#work'); await w(800); await T.make(p, X.f, { P: H.PERMIT(site), stacks, repno: {}, sample: day }); for (const c of stacks) await X.quick(c, '황화수소', '1.4'); await w(2000); await T.idle(X.f); return X.ids(); };
  const put = (path, name, t) => p.evaluate(async ([path, name, t]) => { let d = await navigator.storage.getDirectory(); for (const x of path) d = await d.getDirectoryHandle(x, { create: true }); const o = await (await d.getFileHandle(name, { create: true })).createWritable(); await o.write(t); await o.close(); }, [path, name, t]);
  const has = path => p.evaluate(async path => { let d = await navigator.storage.getDirectory(); try { for (const x of path.slice(0, -1)) d = await d.getDirectoryHandle(x); try { return await (await (await d.getFileHandle(path[path.length - 1])).getFile()).text(); } catch (e) { await d.getDirectoryHandle(path[path.length - 1]); return true; } } catch (e) { return false; } }, path);
  const A = await mk(GA, '2026-12-10', ['#1', '#2']); await X.f.evaluate(() => rdSetStep('rep')); const rw = await T.rep(p); await X.till(() => rw.evaluate(() => Object.keys(window.__sgsTest.reports()).length >= 1), 60); await w(3000); await T.idle(X.f);
  const B = await mk(GY, '2026-12-22', ['#1']);
  await put(['2026', '허가증', GA], '허가증.pdf', 'x'); await put(['2026', '허가증', GN], '허가증.pdf', 'x'); await put(['_공통', 'QAQC'], '김가람.json', JSON.stringify({ app: '시험기록부', name: '김가람', saved: '2026-12-01T00:00:00.000Z', v: {} })); await put(['2026', '기타 자료'], '메모.txt', '그대로'); await put(['기타', GA], '메모.txt', '그대로');
  const std = await has(['_공통', '표준물질.json']), n0 = (await T.dirs(p)).length, pc2 = await X.localDump(), keys = [GA, GY, ...Object.values(A.stacks).concat(Object.values(B.stacks)).flatMap(x => [x.sh, x.job]).filter(Boolean)];
  R.chk(n0 === 3 && X.total(await X.census(keys, [[A.rid], [B.rid]])) > 5, '0. 지우기 전: 측정 폴더 3개와 기록이 있음', n0);
  await T.go(p, '#'); await w(1500); R.chk(!await p.locator('#home [data-wipe], .side [data-wipe]').count(), '1. 첫 화면에는 전체 삭제가 없음');
  const open = async () => { await T.go(p, '#set'); await w(1000); await p.locator('[data-wipe]').click(); await p.waitForSelector('#wipeQ[open]', { timeout: 60000 }); await w(300); };
  await open(); const q = await p.evaluate(() => { const d = document.querySelector('#wipeQ'); return { t: d.innerText.replace(/\s+/g, ' '), off: d.querySelector('.wq-go').disabled }; }); R.chk(/측정 3개/.test(q.t) && /허가증 사업장 [23]곳/.test(q.t) && q.off, '2. 물음 창에 지울 개수가 보이고 단추는 잠겨 있음', q); if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT });
  await p.fill('#wipeQ input', '삭제'); R.chk(await p.locator('#wipeQ .wq-go').isDisabled(), '3. 글이 다르면 단추가 잠긴 그대로'); await p.press('#wipeQ input', 'Enter'); await w(500); await p.click('#wipeQ [data-x]'); await w(1500); R.chk((await T.dirs(p)).length === n0, '4. 취소하면 아무것도 안 지움');
  await open();   // 물어본 뒤 다른 PC가 만든 측정
  await p.evaluate(async () => { const r = await navigator.storage.getDirectory(), y = await r.getDirectoryHandle('2026'); let d = await y.getDirectoryHandle('90. (주)가나다 #9', { create: true }); d = await d.getDirectoryHandle('_프로그램용', { create: true }); const o = await (await d.getFileHandle('폴더.json', { create: true })).createWritable(); await o.write(JSON.stringify({ site: '(주)가나다', round: '2026-12-29 회차', stack: '#9', no: 90 })); await o.close(); });
  await p.fill('#wipeQ input', '전체삭제'); const bz = await p.evaluate(async () => { document.querySelector('#wipeQ .wq-go').click(); let on = false; for (let i = 0; i < 60 && !on; i++) { on = !!LVShare.busyOn(); await new Promise(r => setTimeout(r, 5)); } return on; }); await X.busyOff(); await w(2500);
  const d1 = await T.dirs(p); R.chk(bz && d1.length === 1 && /#9/.test(d1[0]), '5. 모두 지우고, 그 사이 다른 PC가 만든 측정만 남음', [bz, d1, T.dialogs]);
  const c1 = await X.census(keys, [[A.rid], [B.rid]]); delete c1['공유 폴더 그 밖']; R.chk(X.total(c1) === 0, '6. 지운 측정의 기록이 공유 폴더와 이 PC에 남지 않음', X.brief(c1));
  const reps = await (await T.rep(p)).evaluate(() => [Object.keys(window.__inboxState().reports || {}).length, Object.keys(window.__inboxState().permits || {}).length]); R.chk(!reps[0] && !reps[1], '7. 성적서와 성적서 쪽 허가증도 없음', reps);
  { const l = []; for (const s of [GA, GY, GN]) l.push(!!await has(['2026', '허가증', s])); R.chk(l.join() === 'false,false,true', '8. 허가증도 지움 (남은 측정의 사업장 것만 둠)', [l, await T.tree(p, 3)]); }
  R.chk(await has(['_공통', 'QAQC', '김가람.json']) && await has(['2026', '기타 자료', '메모.txt']) === '그대로' && await has(['기타', GA, '메모.txt']) === '그대로' && (!std || !!await has(['_공통', '표준물질.json'])), '9. QA/QC, 표준물질, 직접 만든 폴더는 그대로');
  await p.close(); await X.localLoad(pc2); const p2 = await T.newPage(); X = await WL.tools(T, p2); await T.go(p2, '#work'); await w2(p2, 4000); await T.idle(X.f); await T.go(p2, '#'); await w2(p2, 9000); const d2 = await T.dirs(p2); R.chk(d2.length === 1, '10. 기록을 가진 다른 PC를 켜도 되살아나지 않음', d2);
  const c2 = await X.census([A.rid, B.rid].filter(Boolean), [[A.rid], [B.rid]]); R.chk(!c2['공유 폴더 측정 폴더'].length && !c2['공유 폴더 회차 자료'].length, '11. 다른 PC가 회차 자료도 다시 만들지 않음', X.brief(c2));
  R.chk(!T.errs.length, '12. 화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, '시험이 끝까지 가지 못함', String(e.stack || e).slice(0, 600)); } R.done(); await T.close(); })();
const w2 = (p, ms) => p.waitForTimeout(ms);
