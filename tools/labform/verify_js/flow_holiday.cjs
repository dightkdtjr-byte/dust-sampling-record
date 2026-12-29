// 발급기한: 2030년까지 공휴일을 빼고 셈 · 설정에서 대체공휴일을 더하면 기한과 시험기록부 식이 따라감
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_holiday'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), w = await T.rep(p);
  const pad = n => String(n).padStart(2, '0'), iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const r = await w.evaluate(() => { const L = SGS.DEFAULT_HOLIDAYS, out = {}; for (const s of ['2027-02-05', '2028-10-02', '2029-05-04', '2030-02-01', '2030-09-11', '2030-12-24', '2030-12-30']) out[s] = SGS.addWorkdays(s, 6, L); return { out, years: [...new Set(L.map(d => d.slice(0, 4)))].join(), L }; });
  const set = new Set([...r.L, '2031-01-01']), slow = (s, n) => { const d = new Date(s + 'T12:00:00'); while (n) { d.setDate(d.getDate() + 1); if (d.getDay() % 6 && !set.has(iso(d))) n--; } return iso(d); };
  R.chk(r.years === '2025,2026,2027,2028,2029,2030', '공휴일 목록 2025~2030년', r.years);
  R.chk(Object.entries(r.out).every(([s, d]) => d === slow(s, 6)), '근무일 6일 뒤 기한 (2027~2030년, 해 넘김 포함)', r.out);
  // 설정 화면에서 2030. 09. 16.(월)을 대체공휴일로 더함
  await w.evaluate(() => { location.hash = '#settings'; }); await p.waitForTimeout(1000); await w.evaluate(() => { document.querySelector('[data-hy="2030"]').click(); const d = document.querySelector('[data-hadd-d]'); d.value = '2030-09-16'; document.querySelector('[data-hadd-n]').value = '대체공휴일'; document.querySelector('[data-hadd]').click(); });
  const txt = await w.evaluate(() => document.querySelector('.hol-table').innerText); R.chk(/30\. 09\. 16\./.test(txt) && !/2030-/.test(txt), '표에 30. 09. 16. 꼴로 나옴', txt.slice(0, 200));
  if (process.argv[3]) { await w.evaluate(() => { let n = window; while (n !== n.parent) { n.frameElement && n.frameElement.scrollIntoView(); n = n.parent; } document.querySelector('#holBox').scrollIntoView(); }); await p.screenshot({ path: process.argv[3] + '_hol.png' }); }
  await p.waitForTimeout(1500);   // 「설정 저장」을 누르지 않아도 바로 적용
  const a = await w.evaluate(() => { const l = SGS.effectiveHolidays((window.__inboxState && JSON.parse(localStorage.getItem('lv-holidays'))) || []); return [l.includes('2030-09-16'), SGS.addWorkdays('2030-09-11', 1, l), SGS.addWorkdays('2030-09-11', 1, SGS.DEFAULT_HOLIDAYS)]; });
  R.chk(a[0] && a[1] === '2030-09-17' && a[2] === '2030-09-16', '더한 날만큼 기한이 밀림', a);
  const x = await f.evaluate(async () => { const F = FILE_LIST.find(f => /황화수소/.test(f)), z = await prepareZip(F, { entry: false }), s = serial('2030-09-16'); for (const k of Object.keys(z.files)) if (/sheet\d+\.xml$/.test(k)) { const t = await z.file(k).async('string'), m = t.match(/WORKDAY\([^{<]*\{([\d,]+)\}/); if (m) return m[1].split(',').includes(String(s)); } return null; });
  R.chk(x === true, '시험기록부의 시험검사기간 식에도 들어감', x);
  // 모든 양식의 WORKDAY 식에 더한 날이 들어가고 토·일은 안 넣음 · 식 길이는 엑셀 한도(8192) 안
  const all = await f.evaluate(async () => { const s = String(serial('2030-09-16')), bad = []; let n = 0; for (const F of FILE_LIST) { const z = await prepareZip(F, { entry: false }); for (const k of Object.keys(z.files)) if (/sheet\d+\.xml$/.test(k)) for (const m of (await z.file(k).async('string')).matchAll(/<f[^>]*>([^<]*WORKDAY\([^<]*)<\/f>/g)) { const l = (m[1].match(/\{([\d,]+)\}/) || [])[1]; n++; if (!l || !l.split(',').includes(s) || l.split(',').some(d => d % 7 < 2) || m[1].length > 8000) bad.push(F); } } return [n, bad]; });
  R.chk(all[0] >= 15 && !all[1].length, '모든 시험기록부의 WORKDAY 식에 들어감', all);
  // 폴더에 있는 엑셀: 발급 전이면 저절로 새 휴일로, 발급완료면 그대로
  await T.go(p, '#work'); await T.make(p, f, { stacks: ['#1'], sample: '2026-12-10' }); await T.quick(f, '#1', '황화수소', '1.1'); await T.idle(f); await require('./_sp_make.cjs').blank(f); await T.idle(f); await p.waitForTimeout(1500);
  const has = d => f.evaluate(async d => { const F = FILE_LIST.find(f => /황화수소/.test(f)), h = await LVShare.ready(false), q = [...rdFoldPath(RD.cur), outDir(F)], z = await JSZip.loadAsync(await (await fsFile(h, q, outName(F))).arrayBuffer()); for (const k of Object.keys(z.files)) if (/sheet\d+\.xml$/.test(k)) { const m = (await z.file(k).async('string')).match(/WORKDAY\([^{<]*\{([\d,]+)\}/); if (m) return m[1].split(',').includes(String(serial(d))); } return null; }, d), till = async (fn, want, n = 60) => { let v; for (let i = 0; i < n; i++) { v = await fn(); if (v === want) break; await p.waitForTimeout(500); } return v; };
  const b0 = await has('2026-12-14'); await p.evaluate(() => { location.hash = '#cal=2026-12'; }); await p.waitForSelector('[data-cal-day="2026-12-14"]', { timeout: 20000 }); await p.waitForFunction(() => CAL.hol && !CAL.busy, null, { timeout: 30000 });
  const due = () => p.evaluate(() => { const o = calList().find(o => o.stack === '#1'); return o && o.due; }), d0 = await due();
  await p.click('[data-cal-day="2026-12-12"]'); const sat = await p.locator('[data-hol-add]').count(); await p.click('[data-cal-day="2026-12-14"]'); await p.click('[data-hol-add]'); await p.keyboard.type('회사 휴무'); await p.evaluate(() => calPaint()); const typed = await p.inputValue('[data-hol-n]'); if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_add.png' }); await p.keyboard.press('Enter');
  await p.waitForSelector('[data-hol-off="2026-12-14"]', { timeout: 20000 }); await p.waitForFunction(() => !CAL.busy, null, { timeout: 30000 }); await p.waitForTimeout(800); if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_cal.png' });
  R.chk(sat === 0 && typed === '회사 휴무' && await p.evaluate(() => /회사 휴무/.test(document.querySelector('[data-cal-day="2026-12-14"]').innerText)), '달력에서 휴일 추가 (토·일에는 단추가 없고, 쓰던 이름이 남음)', [sat, typed]);
  const d1 = await due(); R.chk(b0 === false && await till(() => has('2026-12-14'), true) === true && d0 && d1 > d0, '달력에서 더한 휴일이 폴더의 엑셀과 발급기한에 바로 들어감', [b0, d0, d1]);
  await p.click('[data-hol-off="2026-12-14"]'); await p.waitForSelector('[data-hol-add="2026-12-14"]', { timeout: 20000 }); R.chk(await till(() => has('2026-12-14'), false) === false && await till(due, d0) === d0, '휴일에서 빼면 엑셀과 기한도 되돌아감', await due());
  await T.idle(f); await f.evaluate(() => { window.__iss = rdIssued; rdIssued = () => true; }); await p.click('[data-hol-add="2026-12-14"]'); await p.click('[data-hol-ok]'); await p.waitForSelector('[data-hol-off="2026-12-14"]', { timeout: 20000 }); await f.evaluate(() => shAuto(0)); await p.waitForTimeout(6000); await T.idle(f);
  R.chk(await has('2026-12-14') === false, '발급완료한 측정의 엑셀은 그대로'); await f.evaluate(() => { rdIssued = window.__iss; });
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, "ERR " + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
