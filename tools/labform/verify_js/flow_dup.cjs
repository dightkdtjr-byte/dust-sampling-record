// 같은 사업장·채취일·배출구의 측정이 공유 폴더에 이미 있을 때 새 측정을 만들면: 빈 값으로 덮지 않고 그 측정을 이어서 엶 (57)
// 다른 PC가 저장한 측정과 같은 자리로 시작했지만 한 번도 저장하지 못한 내 측정을 삭제해도 그 PC의 폴더는 남음 (62)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_dup'); try {
  const otherPc = async p => { await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => r(); }); }); await p.close(); const q = await T.newPage(false); await T.go(q, '#work'); const f = await T.lf(q); await q.waitForTimeout(1000); return [q, f]; };
  const meas = p => p.evaluate(async () => { const root = await navigator.storage.getDirectory(), out = []; for await (const [y, yd] of root.entries()) { if (!/^\d{4}$/.test(y)) continue; for await (const [n, d] of yd.entries()) { if (!/^(\d+\. |채취 |분석 전 )/.test(n)) continue; let j = null, lk = null; try { const pd = await (await d.getDirectoryHandle('시험기록부')).getDirectoryHandle('_프로그램용'); j = JSON.parse(await (await (await pd.getFileHandle('측정.json')).getFile()).text()); lk = await (await (await pd.getFileHandle('편집중.json')).getFile()).text(); } catch (e) {} out.push({ dir: n, id: j && j.id, who: j && j.who, saved: j && j.saved, vals: j ? JSON.stringify(j.entry.wb).length : 0, lock: !!lk }); } } return out.sort((a, b) => a.dir < b.dir ? -1 : 1); });
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1'], repno: {} }); await T.quick(f, '#1', '황화수소', '1.2'); await p.waitForTimeout(5500); await T.idle(f);
  const idA = await f.evaluate(() => RD.id), a0 = await meas(p); console.log('PC-A', idA, JSON.stringify(a0));
  R.chk(a0.length === 1 && a0[0].id && a0[0].vals > 50, '0. PC-A 가 값을 넣어 저장한 측정 하나', a0);
  // PC-B (다른 PC): A 의 편집 중 표시가 살아 있음 → 같은 자리로 새 측정을 만들어도 저장되지 않음 → 삭제해도 A 폴더는 남음
  [p, f] = await otherPc(p);
  await T.make(p, f, { stacks: ['#1'], repno: {} }); await p.waitForTimeout(3000); await T.idle(f);
  const b1 = await f.evaluate(() => ({ lock: !!(SHV.msg && SHV.msg.lock), path: SHV.path, rid: RD.id })); console.log('PC-B 상태', JSON.stringify(b1));
  R.chk(b1.lock && !b1.path && b1.rid !== idA, '1. PC-B 의 새 측정은 A 가 편집 중이라 저장되지 않음', b1);
  await T.go(p, '#'); await p.waitForSelector('[data-cur-del]', { timeout: 20000 }); await p.click('[data-cur-del]'); await p.waitForTimeout(4000);
  const a1 = await meas(p); console.log('PC-B 삭제 뒤', JSON.stringify(a1), T.dialogs.slice(-1));
  R.chk(a1.length === 1 && a1[0].id === a0[0].id && a1[0].saved === a0[0].saved, '2. 저장된 적 없는 내 측정을 삭제해도 다른 PC가 저장한 같은 날 측정 폴더는 남음', a1);
  R.chk(/공유 폴더/.test(T.dialogs.slice(-1)[0] || '') && !/서버/.test(T.dialogs.slice(-1)[0] || ''), '2b. 삭제 확인 글', T.dialogs.slice(-1));
  // 다음 날(편집 중 표시가 8시간 넘음) 다른 PC가 같은 사업장·채취일·배출구(#1) + 새 배출구(#2)로 새 측정을 만듦
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [y, yd] of root.entries()) { if (!/^\d{4}$/.test(y)) continue; for await (const [n, d] of yd.entries()) { try { const pd = await (await d.getDirectoryHandle('시험기록부')).getDirectoryHandle('_프로그램용'), fh = await pd.getFileHandle('편집중.json'), L = JSON.parse(await (await fh.getFile()).text()); L.at = new Date(Date.now() - 9 * 3600e3).toISOString(); const w = await fh.createWritable(); await w.write(JSON.stringify(L)); await w.close(); } catch (e) {} } } });
  [p, f] = await otherPc(p); const n0 = T.dialogs.length;
  await T.make(p, f, { stacks: ['#1', '#2'], repno: {} });
  let st = null; for (let i = 0; i < 40; i++) { st = await f.evaluate(a => ({ rid: RD && RD.id, same: !!RD && RD.id === a, stacks: RD ? RD.stacks : [], path: SHV.path, msg: SHV.msg, cur: RD && RD.cur }), idA).catch(() => null); if (st && st.same) break; await p.waitForTimeout(500); }
  await p.waitForTimeout(1500); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  const row = await f.evaluate(() => [...document.querySelectorAll('[data-rd-o="#1"] .rv-r')].filter(x => /황화수소/.test(x.innerText)).map(x => x.innerText.replace(/\s+/g, ' ') + ' | ' + [...x.querySelectorAll('input')].map(i => i.value).join(',')));
  console.log('다시 만든 뒤', JSON.stringify(st), row, T.dialogs.slice(n0));
  R.chk(st && st.same, '3. 빈 새 측정 대신 공유 폴더에 있던 측정을 이어서 엶 (측정 id 같음)', st);
  R.chk(row.some(x => /1\.2/.test(x)), '4. 먼저 넣어 둔 값(황화수소 1.2)이 화면에 그대로', row);
  R.chk(st && st.stacks.includes('#1') && st.stacks.includes('#2'), '5. 새로 고른 배출구 #2 도 측정에 남음', st && st.stacks);
  await p.waitForTimeout(9000); await T.idle(f);
  const a2 = await meas(p); console.log('9초 뒤 공유 폴더', JSON.stringify(a2));
  const m1 = a2.find(x => / #1$/.test(x.dir));
  R.chk(m1 && m1.id === a0[0].id && m1.vals >= a0[0].vals, '6. 공유 폴더의 측정이 빈 값으로 덮이지 않음 (id·값 그대로)', [a0[0], m1]);
  R.chk(a2.filter(x => / #1( \(\d+\))?$/.test(x.dir)).length === 1, '7. #1 측정 폴더는 하나', a2.map(x => x.dir));
  R.chk(T.dialogs.slice(n0).every(d => !/덮어쓸까요/.test(d)), '8. 묻는 창 없이 이어서 엶', T.dialogs.slice(n0));
  console.log('errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
