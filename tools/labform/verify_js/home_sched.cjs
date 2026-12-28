// LABVAULT 홈 「성적서 일정」: 발급 전 성적서의 채취일·발급 기한(D-일)이 홈에 뜨는지 + 왼쪽 막대 맨 아래가 「설정」
//   node verify_js/home_sched.cjs <LABVAULT.html> [스크린샷]
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
(async () => { const [lv, shot] = process.argv.slice(2); const b = await chromium.launch(); const p = await (await b.newContext({ viewport: { width: 1440, height: 900 } })).newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  let pass = 0, fail = 0; const ok = (c, l, d) => { c ? pass++ : fail++; if (!c) console.log('  ✕ ' + l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 500))); };
  await p.goto(pathToFileURL(path.resolve(lv)).href); await p.waitForSelector('#newDrop', { timeout: 60000 });
  await p.waitForFunction(() => { const f = document.querySelector('iframe[data-app="report"]'); try { return f && typeof f.contentWindow.__lvSchedule === 'function' && f.contentWindow.__inboxState().ready; } catch (e) { return false; } }, null, { timeout: 90000 });
  ok(await p.evaluate(() => !document.querySelector('.hm-schs') && getComputedStyle(document.querySelector('iframe[data-app="report"]')).display === 'none'), '성적서가 없으면 일정 칸 없음 · 성적서 화면은 뒤에서만');
  const iso = n => { const d = new Date(Date.now() + n * 864e5); return new Date(d.getTime() - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
  await p.evaluate(async ([d1, d2]) => { const w = document.querySelector('iframe[data-app="report"]').contentWindow; const mk = (id, no, name, client, sd, issued) => ({ id, issueNo: no, stackName: name, client, issued, pages: [{ id: 'p1', sampleDate: sd }], items: [], updatedAt: new Date().toISOString() });
    for (const r of [mk('s1', 'LV-26-001', '가람산업(주) #A1', '가람산업(주)', d1), mk('s2', '', '견본산업(주) #C07', '견본산업(주)', d2), mk('s3', 'LV-26-000', '(주)가나다 #1', '(주)가나다', d1, true)]) await w.__lvPutReport({ report: r });
    await schedLoad(); }, [iso(-3), iso(4)]);
  await p.waitForSelector('.hm-schs', { timeout: 15000 });
  const s = await p.evaluate(() => ({ rows: [...document.querySelectorAll('.hm-sch')].map(x => x.innerText.replace(/\s+/g, ' ')), side: [...document.querySelectorAll('.side .si')].map(x => x.innerText.trim()).slice(-2) }));
  ok(s.rows.length === 2 && /가람산업\(주\) #A1/.test(s.rows[0]) && /LV-26-001/.test(s.rows[0]) && /기한 \d\d\. \d+\. \d+\./.test(s.rows[0]) && /D-\d+|오늘|지남/.test(s.rows[0]), '발급 전 성적서 2건: 이름 · 번호 · 채취일 · 발급 기한 D-일 (발급완료는 빠짐)', s.rows);
  ok(/채취 \d\d\. \d+\. \d+\./.test(s.rows[1]) && /번호 없음/.test(s.rows[1]) && s.rows.every(t => (t.match(/D-\d+|오늘|지남/g) || []).length === 1), '채취일이 앞으로 남았으면 둘째 줄은 채취일 · 남은 날 숫자는 줄마다 하나(발급 기한)', s.rows);
  ok(s.side[1] === '설정' && /내려받기/.test(s.side[0]) && true, '왼쪽 막대 맨 아래는 「설정」', s.side);
  if (shot) await p.screenshot({ path: shot });
  await p.click('.hm-sch'); await p.waitForTimeout(2500);
  ok(/#rep=reports/.test(p.url()), '누르면 성적서 화면으로', p.url());
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`home_sched: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 700)); process.exit(1); });
