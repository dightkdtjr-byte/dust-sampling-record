// 기본정보를 비워 두고 마지막 성적서 화면에서 넣거나 고침 → 기본정보·측정.json·받은 엑셀에도 같은 값
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('meta_back'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p), it = (name, l, masterId) => ({ name, unit: 'ppm', limits: [l], masterId });
  await T.make(p, f, { P: { id: 'a', site: '가람산업(주)', permitNo: '1', periods: [], stacks: ['#1', '#2'].map(code => ({ code, items: [it('황화수소', '5', 'h2s')] })) }, stacks: ['#1', '#2'], repno: {}, sample: '2026-12-20' }); await T.idle(f);
  const wait = async (fn, ms = 40000) => { let v; for (let t = 0; t < ms; t += 500) { v = await fn(); if (v && v.ok) return v; await p.waitForTimeout(500); } return v || {}; };
  const inf = c => f.evaluate(c => { const i = c === RD.cur ? info : RD.jobs[c].info; return { client: i.client, reqno: i.reqno, reqdate: i.reqdate, sample: i.sample, receipt: i.receipt, ana1: i.ana1, ana2: i.ana2 }; }, c);
  await T.quick(f, '#1', '황화수소', '1.2'); await T.quick(f, '#2', '황화수소', '2.5'); await T.idle(f); await f.evaluate(c => rdUse(c), '#1'); await T.idle(f);
  await f.evaluate(() => rdSetStep('rep')); const r = await T.rep(p); await wait(async () => ({ ok: await r.evaluate(() => (document.querySelector('#f-stack') || {}).value === '#1') })); await p.waitForTimeout(3000);
  const i0 = await inf('#1'); R.chk(!i0.reqno && !i0.ana2, '처음에는 의뢰문서·분석 종료일이 빈칸', i0);
  { const pk = await r.evaluate(() => ['sampleDate', 'receiptDate', 'analysisStart', 'analysisEnd'].map(k => (document.querySelector(`[data-pk="${k}"]`) || {}).value)); R.chk(pk[0] && pk[1] === pk[0] && !pk[2] && !pk[3], '성적서 접수일(인수일) = 시료채취일, 분석기간은 성적서에서 넣을 빈칸', pk); }
  await r.fill('#f-client', '견본산업(주)'); await r.fill('#f-requestNo', '견본-77'); await r.evaluate(() => { const a = document.activeElement; if (a) a.blur(); });
  const day = i0.sample.slice(0, 8), set = async (k, v) => { await r.fill(`[data-pk="${k}"]`, v); await r.press(`[data-pk="${k}"]`, 'Tab'); };
  await set('receiptDate', day + '05'); await set('analysisStart', day + '06'); await set('analysisEnd', day + '09'); await r.click('#btnSave');
  let v = await wait(async () => { const i = await inf('#1'); return { ok: i.client === '견본산업(주)' && i.reqno === '견본-77' && i.receipt === day + '05' && i.ana1 === day + '06' && i.ana2 === day + '09', i }; }); R.chk(v.ok, '성적서에서 넣은 값이 기본정보에', v);
  const i2 = await inf('#2'); R.chk(i2.reqno === '견본-77' && !i2.ana1 && !i2.ana2, '의뢰문서는 빈 다른 배출구에도, 분석기간은 그 배출구만', i2);
  if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_rep.png' });
  await p.waitForTimeout(4000); await set('sampleDate', day + '03'); await r.click('#btnSave'); v = await wait(async () => { const i = await inf('#1'), d = await T.dirs(p); return { ok: i.sample === day + '03', i, d }; }); R.chk(v.ok, '시료채취일을 성적서에서 고치면 기본정보도', v);
  await p.waitForTimeout(6000); await T.idle(f); const js = await f.evaluate(async () => { const h = await LVShare.getDir(), j = await LVShare.readJSON(h, [...SHV.path, LVShare.P], '측정.json'); return j && j.info; }); R.chk(js && js.sample === day + '03' && js.reqno === '견본-77' && js.client === '견본산업(주)', '공유 폴더의 측정에도 저장', js);
  const xl = await f.evaluate(async () => { const F = FILE_LIST.find(x => /황화수소/.test(x)), r = await lvForm(null, '#1', withJob('#1', () => outDir(F))), B = await readBook(r.bytes), o = []; for (const s of Object.values(B.sheets)) for (const [, m] of s.rows()) for (const x of m.values()) if (x && x.v != null) o.push(String(x.v)); return o.filter(x => /견본산업|\d{4}[-.] ?\d+[-.] ?\d+|^46\d{3}$/.test(x)); }).catch(e => [String(e)]); R.chk(xl.some(x => /견본산업/.test(x)), '받은 시험기록부에도 새 의뢰기관', xl);
  { const n = String(Date.parse(day + '06') / 864e5 + 25569); R.chk(xl.includes(n) || xl.some(x => x.startsWith(day + '06')), '성적서의 분석 시작일이 시험기록부 분석일자에', [n, xl]); }
  // 그 뒤 기본정보에서 다시 고치면 성적서로 (한쪽이 굳지 않음)
  await f.evaluate(() => { info.client = '(주)가나다'; saveInfo(); rdStash(); rdSave(); autoSendSoon(); }); v = await wait(async () => { const c = await r.evaluate(() => Object.values(window.__sgsTest.reports()).filter(x => x.stackCode === '#1').map(x => x.client)); return { ok: c[0] === '(주)가나다', c }; }); await p.waitForTimeout(5000); R.chk(v.ok && (await inf('#1')).client === '(주)가나다', '기본정보에서 다시 고치면 성적서도 따라옴', [v, await inf('#1')]);
  if (T.errs.length) R.chk(false, '오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
