// 제목 밑 날짜와 아래 줄: 채취일을 정한 배출구만 나오고 바꾸면 바로 바뀜 · 고른 배출구의 테두리가 아래 줄로 삐져나오지 않음
//   node verify_js/head_day.cjs work/LABVAULT.html
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('head_day'), p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await p.setViewportSize({ width: 1440, height: 860 });
  const it = (name, unit, l, masterId) => ({ name, unit, limits: [l], masterId }), P = { id: 'g', site: '가람산업(주)', permitNo: '견본-1', periods: [], stacks: ['#1', '#2'].map(code => ({ code, items: [it('먼지', 'mg/Sm³', '10(12)', 'dust'), it('황화수소', 'ppm', '5', 'h2s'), it('염화수소', 'ppm', '3', 'hcl'), it('암모니아', 'ppm', '20', 'nh3')] })) };
  await T.go(p, '#work'); await p.evaluate(P => inLabform(w => w.lvUsePermit(P)), P); const f = await T.lf(p); await w(900);
  for (const c of ['#1', '#2']) { if (!await f.evaluate(c => RD.stacks.includes(c), c)) await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await w(300); }
  const box = await p.evaluate(() => inLabform(w => { const d = w.document, r = d.querySelector('.pmc-ft').getBoundingClientRect(), s = d.querySelector('.pmc-s.sel').getBoundingClientRect(); return { x: r.left, y: r.top, h: r.height, s: s.left, sb: s.bottom, fx: w.frameElement.getBoundingClientRect().left, fy: w.frameElement.getBoundingClientRect().top }; }));
  const clip = { x: Math.round(box.fx + box.x) - 4, y: Math.round(box.fy + box.y) + 4, width: 5, height: Math.round(box.h) - 8 }, png = (await p.screenshot({ clip })).toString('base64');
  const blue = await p.evaluate(async b => { const i = new Image(); i.src = 'data:image/png;base64,' + b; await i.decode(); const c = document.createElement('canvas'); c.width = i.width; c.height = i.height; const g = c.getContext('2d'); g.drawImage(i, 0, 0); const d = g.getImageData(0, 0, i.width, i.height).data; let n = 0; for (let k = 0; k < d.length; k += 4) if (d[k + 2] - d[k] > 60) n++; return n; }, png);
  R.chk(box.sb > box.y && blue === 0, '고른 배출구의 파란 테두리가 아래 줄 옆으로 나오지 않음', { blue, box });
  await f.click('#rdStepNext'); await w(500); const hd = () => f.evaluate(() => document.querySelector('#round .rv-hd p').innerText.replace(/^.*?\(주\)\s*/, '')), d = n => p.evaluate(n => calIso(new Date(Date.now() - n * 864e5)), n), k = s => s.slice(2).replace(/-/g, '. ') + '.';
  const set = async (c, v) => { await f.click(`.ri-st [data-rd-use="${c}"]`); await w(500); await f.evaluate(([c, v]) => { document.activeElement.blur(); return rdSetMeta(c, { sample: v, dayHand: '1' }); }, [c, v]); };
  const A = await d(2), B = await d(1); R.chk(await hd() === '분석 전', '처음에는 분석 전', await hd());
  await set('#1', A); R.chk(await hd() === `${k(A)} 측정`, '한 곳만 정하면 그 날짜만 (다른 배출구의 오늘은 섞이지 않음)', await hd());
  await set('#2', A); R.chk(await hd() === `${k(A)} 측정`, '두 곳이 같은 날이면 한 날짜', await hd());
  await set('#2', B); R.chk(await hd() === `${k(A)} ~ ${k(B)} 측정`, '다른 날이면 바로 기간으로', await hd());
  R.chk(!T.errs || !T.errs.length, '오류 없음', T.errs); await T.close(); R.done ? R.done() : R.end(); })();
