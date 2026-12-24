// 채취일 자동 (v2.8.1): 새 측정 = 오늘, 스택파일럿 엑셀을 넣으면 파일 날로 (늘 체크), 같은 회차 다른 배출구도 따라감
//   node verify_js/sample_date.cjs <시험기록부.html> <스택파일럿 견본 폴더>
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'); const path = require('path'); const fs = require('fs'); const os = require('os');
(async () => {
  const [html, dir] = process.argv.slice(2);
  const b = await chromium.launch(); const p = await b.newPage(); p.on('dialog', d => d.accept());
  const errs = []; p.on('pageerror', e => errs.push(String(e)));
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 300)));
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  const today = await p.evaluate(() => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); });
  // 예전 회차 날짜가 남아 있어도 새 회차는 오늘
  await p.evaluate(() => { const T = window.__labTest; T.setPermit({ id: 'a', site: '견본산업(주)', permitNo: '1', periods: [], stacks: [{ code: 'A', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10'], masterId: 'dust' }] }] }); });
  await p.evaluate(() => { const i = window.__labTest.info(); i.sample = '2020-01-02'; i.receipt = '2020-01-03'; i.analysis = '2020-01-09'; window.__labTest.setInfo ? window.__labTest.setInfo(i) : null; });
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [
    { code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }] },
    { code: '#2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['20'], masterId: 'dust' }] }] };
  await p.evaluate(P => { window.__labTest.setPermit(P); }, P);
  await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(200); await p.click('[data-rd-stack="#2"]'); await p.waitForTimeout(300); await p.evaluate(() => window.__labTest.step('in')); await p.waitForTimeout(300);
  let i = await p.evaluate(() => window.__labTest.info());
  chk(i.sample === today && !i.receipt && !i.analysis, '새 측정: 채취일 = 오늘, 인수·분석일은 비움', { s: i.sample, r: i.receipt, a: i.analysis, today });
  const r0 = await p.evaluate(() => window.__labTest.rd());
  await p.evaluate(() => window.__labTest.rdUse('#1')); await p.waitForTimeout(300);
  // 스택파일럿 엑셀 → 파일 날로
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'sd-')), fa = path.join(tmp, 'dust-auto-c2.xlsm');
  fs.copyFileSync(path.join(dir, 'template/dust-auto-c2.xlsm'), fa);
  await p.setInputFiles('#rdSpFile', [fa]);
  await p.waitForFunction(() => document.querySelector('#modal.open .spv'), null, { timeout: 60000 });
  const prop = await p.evaluate(() => { const s = window.__labTest.spState(); return s && s.m.info.find(x => x.k === 'sample'); });
  chk(prop && prop.tick && /^\d{4}-\d{2}-\d{2}$/.test(prop.v), '스택파일럿 채취일: 저절로 넣은 오늘 날짜면 체크됨', prop);
  const ban = await p.evaluate(() => window.__labTest.spState().m.banner.map(b => b.text));
  chk(!ban.some(t => /채취일/.test(t)), '저절로 넣은 오늘 날짜는 「채취일 다름」 경고 안 함', ban);
  if (await p.$('#spGo')) await p.click('#spGo');
  const dis = await p.$eval('#spApply', e => e.disabled);
  if (dis) { const r = await p.$$('input[data-sp-src][value="0"]'); for (const x of r) await x.check().catch(() => {}); }
  await p.click('#spApply'); await p.waitForFunction(() => !document.querySelector('#modal.open'));
  i = await p.evaluate(() => window.__labTest.info());
  chk(prop && i.sample === prop.v, '넣으면 기본정보 채취일 = 파일 날', { s: i.sample, v: prop && prop.v });
  await p.waitForTimeout(900);
  const j2 = await p.evaluate(() => (window.__labTest.rd().jobs['#2'] || {}).info || {});
  chk(prop && j2.sample === prop.v, '같은 회차 #2 채취일도 따라감', { s2: j2.sample });
  chk(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(ok.map(x => '✔ ' + x).join('\n')); if (bad.length) console.log(bad.map(x => '✖ ' + x).join('\n'));
  console.log(`sample_date: 시험 통과 ${ok.length}/${ok.length + bad.length}`);
  await b.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
