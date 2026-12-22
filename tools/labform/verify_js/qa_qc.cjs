// QA/QC: 실험자마다 따로 넣은 정확도·정밀도·방법바탕시료·방법검출한계·정량한계가 그 실험자의 기록부에 들어가는지
//   node verify_js/qa_qc.cjs <LABVAULT.html> [스크린샷]
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
(async () => { const [lv, shot] = process.argv.slice(2); const b = await chromium.launch(); const ctx0 = await b.newContext({ viewport: { width: 1440, height: 900 } }); await ctx0.addInitScript(() => { try { localStorage.setItem('lv-side', 'show'); } catch (e) {} }); const p = await ctx0.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  let pass = 0, fail = 0; const ok = (c, l, d) => { c ? pass++ : fail++; if (!c) console.log('  ✕ ' + l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 500))); };
  await p.goto(pathToFileURL(path.resolve(lv)).href); await p.waitForSelector('#newDrop', { timeout: 60000 });
  await p.click('[data-qa-open]');
  const fr = p.frameLocator('iframe[data-app="labform"]');
  await fr.locator('.qapage').waitFor({ timeout: 90000 });
  ok(await fr.locator('.qa-tab').count() === 0, '실험자가 없으면 표 없음');
  const add = async n => { await fr.locator('#qaNew').fill(n); await fr.locator('#qaAddForm button').click(); await fr.locator(`.qa-p[aria-pressed="true"]:text-is("${n}")`).waitFor(); };
  const F = '시험기록부_염화수소.xlsx', A = '시험기록부_암모니아.xlsx';
  const set = async (key, v) => { const i = fr.locator(`input[data-qa="${key}"]`); await i.fill(v); await i.dispatchEvent('change'); };
  await add('김가람');
  ok(await fr.locator('.qa-tab tbody tr').count() >= 30, '항목 줄이 뜸', await fr.locator('.qa-tab tbody tr').count());
  await set(`${F}|시험기록부|0|acc`, '98.7'); await set(`${F}|시험기록부|0|mdl`, '0.031'); await set(`${A}|시험기록부 (H2O2)|0|mdl`, '0.055');
  await set(`${F}|시험기록부|0|prec`, '55');
  ok(await fr.locator(`input[data-qa="${F}|시험기록부|0|prec"]`).evaluate(x => x.classList.contains('bad')), '공정시험기준을 넘는 정밀도는 빨갛게');
  await set(`${F}|시험기록부|0|prec`, '1.2');
  await add('이나다'); await set(`${F}|시험기록부|0|acc`, '101');
  if (shot) { await fr.locator('.qa-p:text-is("김가람")').click(); await fr.locator(`input[data-qa="${F}|시험기록부|0|acc"]`).evaluate(x => x.scrollIntoView({ block: 'center' })); await p.waitForTimeout(300); await p.screenshot({ path: shot }); }
  const w = async fn => p.evaluate(fn);
  const cells = async (f, who) => p.evaluate(async ([f, who]) => { const w = document.querySelector('iframe[data-app="labform"]').contentWindow;
    return w.eval(`(async () => { if (${JSON.stringify(who)}) wbOf(${JSON.stringify(f)}).pick.qa = ${JSON.stringify(who)}; const B = await readBook(await buildFile(${JSON.stringify(f)})); const g = (s, r) => { const x = B.sheets[s] && B.sheets[s].get(r); return x ? x.v : null; };
      return { me: qa.me, D16: g('시험기록부', 'D16'), E16: g('시험기록부', 'E16'), I16: g('시험기록부', 'I16'), K16a: g('시험기록부 (H2O2)', 'K16'), K16b: g('시험기록부 (전체)', 'K16') }; })()`); }, [f, who]);
  const c1 = await cells(F, '');
  ok(c1.me === '김가람' && c1.D16 === 98.7 && c1.E16 === 1.2 && c1.I16 === 0.031, '처음 넣은 실험자가 이 PC 실험자 · 그 값이 기록부에 들어감', c1);
  const c2 = await cells(A, '');
  ok(c2.K16a === 0.055 && c2.K16b === 0.055, '암모니아 전체 시트는 같은 값을 따라감', c2);
  const c3 = await cells(F, '이나다');
  ok(c3.D16 === 101 && c3.I16 !== 0.031 && c3.E16 !== 1.2, '기록부의 실험자를 바꾸면 그 사람 값 · 안 넣은 칸은 양식 값', c3);
  const st = await p.evaluate(() => JSON.parse(document.querySelector('iframe[data-app="labform"]').contentWindow.localStorage.getItem('labform-qaqc-v1')));
  ok(Object.keys(st.people).length === 2 && st.people['김가람'].v[`${F}|시험기록부|0|mdl`] === 0.031, '이 PC에 저장', Object.keys(st.people));
  await p.click('[data-go=""]'); await p.waitForTimeout(300); await p.click('[data-qa-open]'); await fr.locator('.qapage').waitFor(); await fr.locator('.qa-p:text-is("김가람")').click();
  ok(await fr.locator(`input[data-qa="${F}|시험기록부|0|acc"]`).inputValue() === '98.7', '다시 열어도 값이 남음');
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`qa_qc: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 900)); process.exit(1); });
