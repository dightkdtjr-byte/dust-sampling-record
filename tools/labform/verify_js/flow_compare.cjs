// 성적서 탭 「허가배출기준 대조」: 허가배출기준·측정결과·판정과 허가증 해당 쪽 그림이 함께 보이는가. 인자: LABVAULT.html [화면 앞글자]
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_compare'), shot = process.argv[3]; try {
  const q = await T.ctx.newPage(); const tr = (n, u, l) => `<tr><td>${n}</td><td>${u}</td><td>${l}</td></tr>`;
  await q.setContent(`<style>body{font:15px sans-serif;padding:40px}td,th{border:1px solid #333;padding:8px 26px}table{border-collapse:collapse}section{page-break-after:always}</style><section><h2>대기배출시설 허가증 (견본)</h2><p>가람산업(주)</p></section><section><h3>배출구 #1 허가배출기준</h3><table><tr><th>오염물질</th><th>단위</th><th>허가배출기준</th></tr>${tr('먼지', 'mg/Sm³', '10(12)')}${tr('황화수소', 'ppm', '5')}${tr('염화수소', 'ppm', '3')}${tr('암모니아', 'ppm', '20')}</table></section><section><h3>배출구 #2</h3></section>`);
  const pdf = (await q.pdf()).toString('base64'); await q.close();
  const p = await T.newPage(true); await p.setViewportSize({ width: 1440, height: 1100 }); await T.go(p, '#work'); const f = await T.lf(p), P = H.PERMIT(); P.fileName = '견본허가증.pdf'; P.stacks[0].items.forEach(i => { i.page = 2; });
  await f.evaluate(async b => { const s = atob(b), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); await pmSrcSet([new File([u], '견본허가증.pdf', { type: 'application/pdf' })]); }, pdf);
  await T.make(p, f, { P, stacks: ['#1'] }); await T.quick(f, '#1', '황화수소', '7.5'); await T.quick(f, '#1', '염화수소', '1.2');
  const look = async () => (await T.rep(p)).evaluate(() => ({ rows: [...document.querySelectorAll('#compareTable tr[data-ci]')].map(t => [t.querySelector('[data-cf=name]').value, t.querySelector('[data-cf=limit]').value, t.querySelector('.cmpres').textContent, t.querySelector('.cmpjud').textContent].join('|')), sum: (document.querySelector('#compareSum') || {}).textContent, imgs: [...document.querySelectorAll('#compareImages img')].map(i => [i.alt, i.naturalWidth > 500]) }));
  const wait = async fn => { let v; for (let i = 0; i < 40; i++) { v = await look().catch(() => null); if (v && fn(v)) return v; await p.waitForTimeout(500); } return v; };
  await f.evaluate(() => rdSetStep('rep')); let v = await wait(x => x.imgs.length && x.rows.some(r => /7\.5/.test(r)));
  R.chk(v.rows.join() === '먼지|10(12)||값 없음,황화수소|5|7.5|초과,염화수소|3|1.2|기준 이내,암모니아|20||값 없음', '허가배출기준, 측정결과, 판정', v.rows); R.chk(/초과 1건/.test(v.sum) && /값 없음 2건/.test(v.sum), '제목 옆 요약', v.sum);
  R.chk(v.imgs.length === 1 && v.imgs[0][0] === 'PDF 2쪽' && v.imgs[0][1], '이 배출구의 허가증 쪽만 그림으로', v.imgs);
  if (shot) { await p.waitForTimeout(1500); await (await T.rep(p)).evaluate(() => document.querySelector('#comparePanel').scrollIntoView()); await p.waitForTimeout(600); await p.screenshot({ path: shot + '_cmp.png' }); }
  { const r = await T.rep(p); await r.evaluate(() => { const t = document.querySelectorAll('#compareTable tr[data-ci]')[1].querySelector('[data-cf=limit]'); t.value = '8'; t.dispatchEvent(new Event('input', { bubbles: true })); }); v = await wait(x => /기준 이내/.test(x.rows[1])); R.chk(/7\.5\|기준 이내/.test(v.rows[1]), '기준을 고치면 판정도 바로', v.rows[1]); }
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(800); if (shot) await p.screenshot({ path: shot + '_info.png' });
  const n0 = await f.evaluate(async () => (await window.__lvPermitPages('#1', { src: '견본허가증.pdf|3', have: [2] })).images.length); R.chk(n0 === 0, '이미 받은 쪽은 다시 만들지 않음', n0); R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, '끝까지 돌지 못함', String(e.stack || e).slice(0, 600)); } R.done(); await T.close(); })();
