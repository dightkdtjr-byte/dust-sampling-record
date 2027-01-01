// 허가증 대조에서 제외한 항목은 홈의 측정 미리보기에도 나오지 않음: 같은 사업장의 허가증으로 둘째 측정을 시작한 뒤에도
//   node verify_js/skip_home.cjs work/LABVAULT.html
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('skip_home'), p = await T.newPage(true), w = ms => p.waitForTimeout(ms);
  const it = (name, l, masterId) => ({ name, unit: 'ppm', limits: [l], masterId }), P = () => ({ id: 'g', site: '가람산업(주)', permitNo: '견본-1', periods: [], stacks: ['#1', '#2'].map(code => ({ code, items: [it('황화수소', '5', 'h2s'), it('염화수소', '3', 'hcl'), it('암모니아', '20', 'nh3')] })) });
  const mk = async (c, no, back, skip) => { await T.go(p, '#work'); await p.evaluate(P => inLabform(w => w.lvUsePermit(P)), P()); const f = await T.lf(p); await w(900); if (!await f.evaluate(c => !!RD && RD.stacks.includes(c), c)) await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await w(300);
    if (skip) { await f.click(`[data-rd-skip="${c}|${skip}"]`); await w(400); } await f.click('#rdStepNext'); await w(500); await T.day(f, await p.evaluate(n => calIso(new Date(Date.now() - n * 864e5)), back)); await f.evaluate(n => { info.dayHand = true; info.repno = n; saveInfo(); }, no); await f.click('#rdInfoSave'); await f.waitForFunction(() => rdStep === 'in'); await T.idle(f); await T.quick(f, c, '황화수소', '1.25'); await T.idle(f); };
  const see = async re => { await p.evaluate(() => { location.hash = ''; }); await w(900); const r = await p.evaluate(async re => { const h = await LVShare.ready(false); FW.ms = await h.measures(); const m = FW.ms.find(m => new RegExp(re).test(m.dir)); if (!m) return ['폴더 없음', FW.ms.map(x => x.dir)]; FW.path = [m.y]; FW.dsel = m.dir; await fwLoad(); return 0; }, re); if (r) return r; await w(2500); return p.evaluate(() => [...document.querySelectorAll('#fwPv .fp-lim tbody td:first-child')].map(x => x.innerText)); };
  const Y = await p.evaluate(() => new Date().getFullYear()).catch(() => 2027);
  await mk('#1', `MAMO-${Y}-41`, 3, '1'); let v = await see('^41'); R.chk(v.join() === '황화수소,암모니아', '첫 측정: 제외한 염화수소가 없음', v);
  await mk('#2', `MAMO-${Y}-42`, 1); v = await see('^42'); R.chk(v.join() === '황화수소,염화수소,암모니아', '둘째 측정: 제외하지 않았으므로 모두', v);
  v = await see('^41'); R.chk(v.join() === '황화수소,암모니아', '첫 측정을 다시 보아도 염화수소가 살아나지 않음', v);
  await T.close(); R.done(); process.exit(0); })();
