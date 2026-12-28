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
  await w.evaluate(() => document.querySelector('#btnSaveSettings').click()); await p.waitForTimeout(1200);
  const a = await w.evaluate(() => { const l = SGS.effectiveHolidays((window.__inboxState && JSON.parse(localStorage.getItem('lv-holidays'))) || []); return [l.includes('2030-09-16'), SGS.addWorkdays('2030-09-11', 1, l), SGS.addWorkdays('2030-09-11', 1, SGS.DEFAULT_HOLIDAYS)]; });
  R.chk(a[0] && a[1] === '2030-09-17' && a[2] === '2030-09-16', '더한 날만큼 기한이 밀림', a);
  const x = await f.evaluate(async () => { const F = FILE_LIST.find(f => /황화수소/.test(f)), z = await prepareZip(F, { entry: false }), s = serial('2030-09-16'); for (const k of Object.keys(z.files)) if (/sheet\d+\.xml$/.test(k)) { const t = await z.file(k).async('string'), m = t.match(/WORKDAY\([^{<]*\{([\d,]+)\}/); if (m) return m[1].split(',').includes(String(s)); } return null; });
  R.chk(x === true, '시험기록부의 시험검사기간 식에도 들어감', x); R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, "ERR " + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
