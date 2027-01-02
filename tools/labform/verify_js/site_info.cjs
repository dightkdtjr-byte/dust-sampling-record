// 첫 화면에서 사업장·측정 폴더를 누르면 그 정보가 나옴(허가번호·배출구·측정 목록·물질별 허가배출기준과 단위) · 최종값 화면의 허가배출기준 옆 단위
//   node verify_js/site_info.cjs <LABVAULT.html> [화면 앞글자]
const H = require('./_flow.cjs'), shot = process.argv[3];
(async () => { const T = await H.start(), R = H.report('site_info'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p); await T.make(p, f, { stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-05', '#2': 'MAMO-2026-06' } });
  const c3 = await f.evaluate(() => [...document.querySelectorAll('.rv-r:not(.hd) .rv-c3')].map(e => e.textContent.trim())); R.chk(c3.some(x => /^10\(12\) mg\/Sm[3³]$/.test(x)) && c3.some(x => x === '5 ppm') && c3.every(x => !x || /[a-z]/i.test(x) || x === '항목별'), '① 최종값 화면: 허가배출기준 옆에 단위', c3); if (shot) await p.screenshot({ path: shot + 'in.png' });
  await p.evaluate(async P => { const h = await LVShare.ready(false); await LVShare.write(h, ['가람산업(주)', '허가증', LVShare.P], '허가증.json', JSON.stringify({ permit: Object.assign({}, P, { permitNo: '제2026-1호', fileName: '허가증.pdf' }) }));
    await LVShare.write(h, ['(주)가나다', '허가증', LVShare.P], '허가증.json', JSON.stringify({ permit: { site: '(주)가나다', permitNo: '제77호', fileName: '가나다.pdf', periods: [{ label: '2020년부터', start: '2020-01' }, { label: '2025년부터', start: '2025-01' }], stacks: [{ code: '#A', items: [{ name: '먼지', unit: 'mg/Sm3', limits: ['30(12)', '15(12)'] }, { name: '아연', unit: 'mg/Sm3', limits: ['9', '9'], skip: true }] }] } })); }, H.PERMIT());
  await T.go(p, '#'); await p.waitForSelector('#fwMain .fw-row'); const pv = () => p.locator('#fwPv').innerText(), till = async re => { for (let i = 0; i < 24; i++) { if (re.test(await pv())) return true; await p.waitForTimeout(500); } return false; };
  await p.locator('#fwMain .fw-row').filter({ hasText: '#1' }).first().click(); R.chk(await till(/먼지\s+10\(12\) mg\/Sm³[^]*암모니아\s+20 ppm/), '② 측정 폴더: 그 배출구의 물질별 기준과 단위', await pv()); if (shot) await p.screenshot({ path: shot + 'ms.png' });
  await p.waitForTimeout(3500); const site = n => p.locator(`#sideCur [data-fw-site="${n}"]`).first(); await site('가람산업(주)').click();
  R.chk(await till(/배출구\s+2곳/) && /05\. 가람산업\(주\) #1/.test(await pv()) && /#2 허가배출기준/.test(await pv()), '③ 사업장: 배출구 수 · 측정 목록 · 배출구별 기준', await pv()); if (shot) await p.screenshot({ path: shot + 'site.png' });
  await p.locator('[data-fp-m]').filter({ hasText: '#2' }).click(); R.chk(await till(/06\.\s*가람산업\(주\) #2\s*측정\s|06\.\s*가람산업\(주\) #2[^]*이 PC에서/), '④ 목록의 측정을 누르면 그 측정으로', await pv());
  await p.evaluate(() => { FW.path = [String(new Date().getFullYear())]; FW.site = '(주)가나다'; FW.dsel = null; FW.file = null; return fwLoad(); }); R.chk(await till(/제77호/) && /먼지\s+15\(12\) mg\/Sm³/.test(await pv()) && !/아연/.test(await pv()), '⑤ 측정이 없는 사업장도 허가증 정보: 지금 시기의 기준, 제외한 물질은 뺌', await pv());
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
