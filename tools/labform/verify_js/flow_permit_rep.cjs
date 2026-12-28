// 저장된 허가증으로 측정한 성적서의 대조 화면: 그림이 없으면 원본에서 다시 받음
const H = require('./_flow.cjs'); const fs = require('fs'), os = require('os'), path = require('path');
const page = (site, code, items) => `<!doctype html><meta charset="utf-8"><style>body{font-size:12px;margin:30px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #000;padding:5px}</style>
<div style="page-break-after:always"><h2>대기오염물질 배출시설 설치허가 검토 결과서</h2><table><tr><td>상호(사업장)</td><td>${site}</td><td>대표자</td><td>홍길동</td></tr></table></div>
<div><h3>허가배출기준</h3><table><tr><th>배출구</th><th>방지시설</th><th>오염물질</th><th>단위</th><th>허가배출기준</th></tr>${code.map(c => items.map((i, k) => `<tr>${k ? '' : `<td rowspan=${items.length}>${c}</td><td rowspan=${items.length}>흡착에 의한 시설</td>`}<td>${i[0]}</td><td>${i[1]}</td><td>${i[2]}</td></tr>`).join('')).join('')}</table></div>`;
(async () => { const T = await H.start(), R = H.report('flow_permit_rep'), dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pmsrc')); try {
  const mk = async (n, h) => { const d = path.join(dir, n), g = await T.ctx.newPage(); fs.mkdirSync(d); await g.setContent(h); await g.pdf({ path: path.join(d, '허가증.pdf'), format: 'A4' }); await g.close(); return path.join(d, '허가증.pdf'); };
  const A = await mk('a', page('가람산업(주)', ['#A01', '#A02'], [['먼지', 'mg/Sm³', '10'], ['벤젠', 'ppm', '3']]));
  const p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  const read = async x => { const b64 = fs.readFileSync(x).toString('base64'); await p.evaluate(b64 => { const u = Uint8Array.from(atob(b64), c => c.charCodeAt(0)); inLabform(w => { w.readPermit(asFiles(w, [new File([u], '허가증.pdf', { type: 'application/pdf' })])); }); }, b64); await f.waitForSelector('#modal.open #pmAskIn', { timeout: 20000 }); await f.click('#pmAskAll'); await f.waitForFunction(() => pm.state === 'ready' && !document.querySelector('#modal.open'), null, { timeout: 60000 }); await p.waitForTimeout(2500); };
  const start = async code => { await f.waitForSelector(`.pmc-pick[data-rd-stack="${code}"]`, { timeout: 15000 }); await f.click(`.pmc-pick[data-rd-stack="${code}"]`); await p.waitForTimeout(500); await f.click('#rdStepNext'); await p.waitForTimeout(400); await f.click('#rdInfoSave'); await p.waitForTimeout(2500); await T.idle(f); };
  const toRep = async () => { await f.evaluate(() => rdSetStep('rep')); const w = await T.rep(p); let o = null; for (let i = 0; i < 40; i++) { await p.waitForTimeout(500); o = await w.evaluate(() => { const b = document.querySelector('#compareImages'); return { n: b ? b.querySelectorAll('img').length : -1, t: b ? b.innerText.replace(/\s+/g, ' ').slice(0, 120) : '' }; }); if (o.n > 0) break; } return o; };
  await read(A); await start('#A01'); const r1 = await toRep(); R.chk(r1.n === 1, '① 성적서 탭 대조에 허가증 쪽이 보임', r1);
  // 그림만 없어진 상태 (측정을 지우며 같이 지움 · 다른 PC에서 만든 성적서)
  const w = await T.rep(p); await w.evaluate(async () => { const S = window.__sgsTest.store; for (const id of new Set(Object.values(window.__sgsTest.reports()).map(r => r.permitId))) for (let n = 1; n < 4; n++) await S.del('permitImages', `${id}_p${n}`); });
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(1200); await p.reload(); await p.waitForTimeout(3000); f = await T.lf(p); await f.waitForFunction(() => typeof RD !== 'undefined' && RD && RD.cur, null, { timeout: 30000 });
  const r2 = await toRep(); R.chk(r2.n === 1, '② 그림이 없으면 다시 받아 보임 (「캡처가 저장되어 있지 않습니다」가 아님)', r2);
  // 측정을 지우고 저장된 허가증으로 다시
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800); await T.go(p, '#'); await p.evaluate(async () => { const h = await LVShare.ready(false); await LVShare.sub(h, ['가람산업(주)', '2026-03-02 회차', '시험기록부', '#Z9'], true); await h.rescan(); await fwLoad(); });
  await p.waitForSelector('[data-cur-del]', { timeout: 15000 }); await p.click('[data-cur-del]'); await p.waitForTimeout(4000);
  await T.go(p, '#site=' + encodeURIComponent('가람산업(주)')); await p.waitForSelector('#usePermit', { timeout: 20000 }); await p.click('#usePermit'); await p.waitForTimeout(1500); await start('#A02'); const r3 = await toRep(); R.chk(r3.n === 1, '③ 측정을 지운 뒤 저장된 허가증으로 다시 해도 대조에 보임', r3);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); fs.rmSync(dir, { recursive: true, force: true }); })();
