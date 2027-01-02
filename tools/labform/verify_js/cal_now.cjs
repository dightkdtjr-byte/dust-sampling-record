// 시료채취기록부를 넣으면 달력에 바로 뜨는지: 가. 작업 화면 배출구 줄에 넣고 바로 달력 · 나. 달력을 켜 둔 채 폴더에 넣음 · 다. 고를 것이 있으면 확인 창 · 라. 되돌리기
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs'); let bad = 0, n = 0; const ok = (c, m, x) => { n++; if (!c) bad++; console.log(`  ${c ? 'OK ' : '✕  '} ${m}${x === undefined ? '' : ' · ' + JSON.stringify(x).slice(0, 220)}`); };
(async () => { const Ts = []; try {
  const run = async fn => { const T = await H.start(); Ts.push(T); const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p); await T.make(p, f, {}); await T.idle(f); const D = await p.evaluate(() => calIso(new Date(Date.now() - 4 * 864e5))); await fn(p, f, D, SP.make(D), T); ok(!T.errs.length, '화면 오류 없음', T.errs); };
  const cell = (p, D, st) => p.waitForFunction(([d, st]) => [...document.querySelectorAll(`.cal-c[data-cal-day="${d}"] .cal-e.s, .cal-e.sp[data-cal-on~="${d}"]`)].some(e => e.innerText.includes(st)), [D, st], { timeout: 20000, polling: 100 }).then(() => true, () => false);
  const put = (f, b, nm) => f.locator('input[type=file][data-rd-file="#1"]').first().setInputFiles({ name: nm, mimeType: 'application/octet-stream', buffer: Buffer.from(b, 'base64') }), modal = f => f.evaluate(() => document.querySelector('#modal').classList.contains('open'));
  const cnt = f => f.evaluate(() => withJob('#1', () => ((entry.job || {}).files || []).length));
  await Promise.all([run(async (p, f, D, b64, T) => {
    await put(f, b64('e.xlsx'), '시료채취기록부.xlsx'); await p.evaluate(m => { location.hash = '#cal=' + m; }, D.slice(0, 7)); ok(await cell(p, D, '#1'), '가. 작업 화면에 넣고 바로 달력을 열어도 채취일 칸에 뜸'); ok(!(await modal(f)), '가. 고를 것이 없으면 확인 창 없이 바로 들어감');
    await T.idle(f); await T.go(p, '#work'); await f.waitForFunction(() => !document.documentElement.inert && !shAllBusy && RD.cur === '#1', null, { timeout: 40000 }); ok(await cnt(f) === 1, '라. 넣은 뒤 채취기록부 1개', await cnt(f)); await f.evaluate(() => undoSP()); ok(await cnt(f) === 0, '라. 되돌리면 넣기 전으로', await cnt(f));
    await put(f, b64('b.xlsx'), '다른 사업장.xlsx'); await f.waitForFunction(() => document.querySelector('#modal').classList.contains('open'), null, { timeout: 15000 }).catch(() => {}); ok(await modal(f), '다. 사업장이 다른 파일은 저절로 넣지 않고 확인 창'); ok(await cnt(f) === 0, '다. 확인하기 전에는 들어가지 않음');
  }), run(async (p, f, D, b64, T) => {
    await T.go(p, '#cal=' + D.slice(0, 7)); await p.waitForTimeout(3000); const dir = await p.evaluate(() => { const m = FW.ms.find(m => m.stack === '#1'); return [m.y, m.dir]; });
    await p.evaluate(async ([dir, b]) => { let d = await navigator.storage.getDirectory(); for (const n of [...dir, '채취기록부']) d = await d.getDirectoryHandle(n, { create: true }); const w = await (await d.getFileHandle('채취.xlsx', { create: true })).createWritable(); await w.write(Uint8Array.from(atob(b), c => c.charCodeAt(0))); await w.close(); }, [dir, b64('e.xlsx')]);
    ok(await cell(p, D, '#1'), '나. 달력을 켜 둔 채 폴더에 넣어도 저절로 뜸');
  })]);
} catch (e) { bad++; console.log('ERR', String(e.stack || e).slice(0, 500)); } console.log(`cal_now: ${n - bad}/${n}`); for (const T of Ts) await T.close(); process.exit(bad ? 1 : 0); })();
