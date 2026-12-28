// 표준물질 연혁: 고치면 한 건 남음(날짜·사람·줄·칸·옛 값→새 값) · 10분 안에 같은 줄은 한 건으로 묶음 · 다른 PC가 값과 연혁을 저절로 받음
//   · 두 PC가 같이 고쳐도 두 건 다 남고 겹치지 않음 · 한쪽이 덮어써도 다시 채워짐 · 끊긴 채 고치고 닫아도 다시 연결되면 들어감 · 연혁 화면(날짜 내림차순·줄 하나만)·엑셀
//   node verify_js/std_history.cjs <빈 임시 폴더>
const { chromium, fs, startServer, sleep, T, boot, waitFor, logFile, logJ, stdJ, shown, edit, rowOf, sync, local, openLog, me } = require('./_stdh.cjs');
(async () => { const ok = T('std_history'); const S = startServer(process.argv[2]); const b = await chromium.launch(); const shot = process.argv[3];
  const P1 = await boot(b, S, 'PC1'), P2 = await boot(b, S, 'PC2');
  ok(await me(P1, '오설록') === '오설록', 'PC1 실험자 = 오설록'); const i = await rowOf(P1), g = await P1.F.evaluate(i => ({ id: STD_G[i].id, lot: STD_G[i].d.lot, conc: STD_G[i].d.conc, maker: STD_G[i].d.maker, name: STD_G[i].d.name }), i);
  // (1) 한 건 · 묶기
  const t0 = Date.now(); await edit(P1, i, 'lot', 'LOT-H1'); await edit(P1, i, 'conc', '150 mg/L'); await edit(P1, i, 'lot', 'LOT-H2');
  let j = await waitFor(() => { const j = logJ(S); return j && shown(j).length && shown(j)[0].ch.conc && shown(j)[0].ch.lot[1] === 'LOT-H2' && j; }, 20000, 500);
  const e1 = j && shown(j)[0];
  ok(j && shown(j).length === 1, '같은 줄을 잇달아 세 번 고쳐도 공유 폴더 연혁은 한 건', j && shown(j).length);
  ok(e1 && e1.who === '오설록' && e1.g === g.id && e1.name === g.name && /염화수소/.test(e1.use), '고친 사람·줄(기록부·표준물질)이 남음', e1);
  ok(e1 && e1.ch.lot[0] === g.lot && e1.ch.lot[1] === 'LOT-H2' && e1.ch.conc[0] === g.conc && e1.ch.conc[1] === '150 mg/L', '칸마다 처음 값 → 마지막 값 (lot·농도)', e1 && e1.ch);
  ok(e1 && Math.abs(Date.parse(e1.at) - t0) < 60000 && e1.to >= e1.at, '날짜·시각이 남음', e1 && [e1.at, e1.to]);
  // (2) 따라가기: PC2 가 손대지 않아도 값과 연혁을 받음
  const got = await waitFor(async () => { const l = await local(P2); return l.log.length === 1 && l.std[g.id] && l.std[g.id].lot === 'LOT-H2' && l; }, 45000, 2000);
  ok(!!got, 'PC2 가 손대지 않아도 고친 값과 연혁을 받음 (30초마다)', await local(P2));
  // (3) PC2 (실험자 없음) 가 다른 칸을 고침 → 두 건, PC1 도 받음
  await edit(P2, i, 'maker', '견본제조'); await sleep(4000); await sync(P1);
  j = logJ(S); const e2 = shown(j).find(e => e.ch.maker);
  ok(shown(j).length === 2 && e2 && e2.who === '' && e2.ch.maker[0] === g.maker && e2.ch.maker[1] === '견본제조', '다른 PC가 고친 것은 따로 한 건 (실험자 없는 PC)', shown(j).map(e => [e.who, e.ch]));
  const v1 = stdJ(S)[g.id]; ok(v1 && v1.lot === 'LOT-H2' && v1.conc === '150 mg/L' && v1.maker === '견본제조', '표준물질 값은 두 PC 것이 모두 남음', v1);
  ok((await local(P1)).log.length === 2, 'PC1 도 두 건을 앎');
  // (4) 두 PC가 같이 고침 (서로 다른 줄·같은 줄) → 모두 남고 겹치지 않음
  const k = (i + 1) % 7;
  await Promise.all([edit(P1, k, 'maker', '가나다제조'), edit(P2, i, 'conc', '175 mg/L')]); await sleep(5000); await sync(P1); await sync(P2); await sync(P1);
  j = logJ(S); let ids = shown(j).map(e => e.id);
  ok(shown(j).some(e => e.ch.maker && e.ch.maker[1] === '가나다제조') && shown(j).some(e => e.ch.conc && e.ch.conc[1] === '175 mg/L'), '두 PC가 같이 고친 것이 둘 다 남음', shown(j).map(e => e.ch));
  ok(new Set(ids).size === ids.length && ids.length === 3, '겹친 건 없음 (PC2 는 방금 자기가 고친 건에 묶음 → 모두 3건)', ids);
  // (4b) 한쪽이 옛 내용으로 덮어써도(동시에 읽고 쓴 경우) 다음 맞춤 때 다시 채워짐
  const full = shown(logJ(S)).length; const lost = JSON.parse(fs.readFileSync(logFile(S), 'utf8')); lost.log = lost.log.slice(0, 1); fs.writeFileSync(logFile(S), JSON.stringify(lost));
  await sync(P2); ok(shown(logJ(S)).length === full, '연혁 파일이 덮여 건이 빠져도 다른 PC가 다시 채움', [shown(logJ(S)).length, full]);
  fs.writeFileSync(logFile(S), '{"log": [');   // 깨진 파일: 덮어쓰지 않고 기다림
  const r = await sync(P1); ok(r === false && fs.readFileSync(logFile(S), 'utf8') === '{"log": [', '깨진(쓰는 중인) 연혁 파일은 덮어쓰지 않음', r);
  fs.writeFileSync(logFile(S), JSON.stringify(lost)); await sync(P1); ok(shown(logJ(S)).length === full, '다시 읽히면 모두 채움', shown(logJ(S)).length);
  // (5) 10분이 지난 뒤 같은 줄을 고치면 새 건 · 되돌리면 그 건은 보이지 않음
  await P1.F.evaluate(() => { window.__now = Date.now; Date.now = () => window.__now() + 11 * 60000; });
  await edit(P1, i, 'lot', 'LOT-H3'); await sleep(300);
  await P1.F.evaluate(() => { Date.now = () => window.__now() + 40 * 60000; }); await edit(P1, k, 'conc', '잠깐'); await edit(P1, k, 'conc', await P1.F.evaluate(k => STD_G[k].d.conc, k));
  await P1.F.evaluate(() => { Date.now = window.__now; }); await sleep(4000); await sync(P1);
  j = logJ(S); const e3 = shown(j).find(e => e.ch.lot && e.ch.lot[1] === 'LOT-H3');
  ok(shown(j).length === full + 1 && e3 && e3.ch.lot[0] === 'LOT-H2' && e3.id !== e1.id, '10분 뒤에 고친 것은 새 건 (LOT-H2 → LOT-H3)', shown(j).map(e => e.ch));
  ok(j.log.length === full + 2 && shown(j).length === full + 1, '고쳤다가 바로 되돌린 건은 연혁에 보이지 않음', [j.log.length, shown(j).length]);
  // (6) 끊긴 채 고치고 닫음 → 다시 연결해 열면 연혁에 들어감
  await P1.ctx.route('**/__lv/**', r => r.abort()); await sleep(500);
  await P1.F.evaluate(() => { window.__now = Date.now; Date.now = () => window.__now() + 80 * 60000; }); await edit(P1, i, 'lot', 'LOT-OFF'); await P1.F.evaluate(() => { Date.now = window.__now; }); await sleep(5000);
  await P1.F.click('.qa-hd [data-std-log]'); await P1.F.waitForSelector('.stdlog'); await sleep(2500);
  const off = await P1.F.evaluate(() => ({ up: Object.keys(stdLog.up).length, hint: document.querySelector('.stdpage .qa-ft .hint').textContent, rows: document.querySelectorAll('.stdlog tbody tr').length }));
  ok(off.up === 1 && /이 PC에 저장/.test(off.hint) && !shown(logJ(S)).some(e => e.ch.lot && e.ch.lot[1] === 'LOT-OFF'), '끊긴 동안: 이 PC에만 있고 화면 글이 알림', off);
  ok(off.rows === full + 2, '끊긴 동안에도 연혁 화면에 방금 고친 것이 보임', off.rows);
  await P1.p.close(); await P1.ctx.unroute('**/__lv/**'); await P1.boot();
  j = await waitFor(() => { const j = logJ(S); return shown(j).some(e => e.ch.lot && e.ch.lot[1] === 'LOT-OFF') && j; }, 60000, 2000);
  ok(!!j && shown(j).length === full + 2, '다시 연결해 열면 끊긴 동안 고친 것이 공유 폴더 연혁에 들어감', j && shown(j).length);
  ok((await local(P1)).up.length === 0, '올린 뒤에는 못 올린 건 없음');
  await sync(P2); const n = full + 2;
  // (7) 연혁 화면: 날짜 내림차순 · 칸 · 줄 하나만 · 엑셀
  const rows = await openLog(P2); if (shot) await P2.p.screenshot({ path: shot + '_log.png' });
  ok(rows.length === n, 'PC2 연혁 화면에 모든 건이 보임', [rows.length, n]);
  const heads = await P2.F.evaluate(() => [...document.querySelectorAll('.stdlog thead th')].map(x => x.textContent)); ok(heads.join('|') === '날짜|기록부|표준물질|바뀐 내용|고친 사람', '표 머리: 날짜 / 기록부 / 표준물질 / 바뀐 내용 / 고친 사람', heads);
  const keys = await P2.F.evaluate(() => stdLogAll().map(e => e.to)); ok(keys.every((x, q) => !q || keys[q - 1] >= x), '최근 것부터 (날짜 내림차순)', keys);
  ok(/LOT-H3\s*LOT-OFF/.test(rows[0][3]) && rows[0][4] === '오설록', '맨 위 = 가장 나중에 고친 것 「옛 값 → 새 값」과 고친 사람', rows[0]);
  ok(rows.some(r => r[4] === '이름 없음' && /견본제조/.test(r[3])), '실험자 없는 PC가 고친 것은 「이름 없음」', rows.map(r => r[4]));
  ok(/^\d\d\. \d\d\. \d\d\. ?\d{2}:\d{2}$/.test(rows[0][0]), '날짜와 시각', rows[0][0]);
  await P2.F.evaluate(() => { window.__dn = []; const d0 = download; download = (n, b) => { window.__dn.push(n); d0(n, b); }; });
  const [dl] = await Promise.all([P2.p.waitForEvent('download'), P2.F.click('[data-std-xlsx]')]); const dn = (await P2.F.evaluate(() => window.__dn))[0]; const xp = await dl.path(), xb = fs.readFileSync(xp);
  const X = await P2.F.evaluate(async b64 => { const bin = atob(b64), u = new Uint8Array(bin.length); for (let q = 0; q < bin.length; q++) u[q] = bin.charCodeAt(q); const B = await readBook(u), sh = B.sheets['표준물질 연혁']; const out = []; for (let r = 1; r < 40; r++) { const row = 'ABCDEFGH'.split('').map(c => { const x = sh && sh.get(c + r); return x ? String(x.v) : ''; }); if (!row[0]) break; out.push(row); } return out; }, xb.toString('base64'));
  if (shot) fs.writeFileSync(shot + '_연혁.xlsx', xb);
  const cells = await P2.F.evaluate(() => stdLogAll().reduce((s, e) => s + Object.keys(e.ch).length, 0));
  ok(/^표준물질연혁_\d{8}\.xlsx$/.test(dn) && X.length === cells + 1 && X[0].join('|') === '날짜|시각|기록부|표준물질|칸|옛 값|새 값|고친 사람', '엑셀로 받기: 머리글 + 바뀐 칸마다 한 줄', [dn, X.length, cells, X[0]]);
  ok(X[1][5] === 'LOT-H3' && X[1][6] === 'LOT-OFF' && X[1][7] === '오설록' && /염화수소/.test(X[1][2]), '엑셀 첫 줄 = 가장 나중 것 (옛 값·새 값·사람)', X[1]);
  const one = await openLog(P2, k); if (shot) await P2.p.screenshot({ path: shot + '_row.png' });
  ok(one.length === 1 && /가나다제조/.test(one[0][3]), '줄의 「연혁 N건」을 누르면 그 줄 것만', one);
  await P2.F.click('.lg-f [data-std-log]'); await sleep(500); ok(await P2.F.evaluate(() => document.querySelectorAll('.stdlog tbody tr').length) === n, '「전체 보기」로 모두', n);
  await P2.F.click('.qa-hd [data-std-back]'); await sleep(300); if (shot) await P2.p.screenshot({ path: shot + '_std.png' });
  ok(await P2.F.evaluate(() => !!document.querySelector('.stdpage input[data-std]') && !document.querySelector('.stdlog')), '「표준물질」로 돌아오면 고치는 표');
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
