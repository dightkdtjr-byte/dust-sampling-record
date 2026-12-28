// 저장된 허가증을 불러오면 옆의 원본도 그 허가증이어야 함: 측정을 지운 뒤 · 이름이 같은 다른 사업장의 허가증 · 사진 여러 장 · 다른 PC
const H = require('./_flow.cjs'); const fs = require('fs'), os = require('os'), path = require('path');
const page = (site, code, items) => `<!doctype html><meta charset="utf-8"><style>body{font-size:12px;margin:30px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #000;padding:5px}</style>
<div style="page-break-after:always"><h2>대기오염물질 배출시설 설치허가 검토 결과서</h2><table><tr><td>상호(사업장)</td><td>${site}</td><td>대표자</td><td>홍길동</td></tr></table></div>
<div><h3>허가배출기준</h3><table><tr><th>배출구</th><th>방지시설</th><th>오염물질</th><th>단위</th><th>허가배출기준</th></tr>${code.map(c => items.map((i, k) => `<tr>${k ? '' : `<td rowspan=${items.length}>${c}</td><td rowspan=${items.length}>흡착에 의한 시설</td>`}<td>${i[0]}</td><td>${i[1]}</td><td>${i[2]}</td></tr>`).join('')).join('')}</table></div>`;
(async () => { const T = await H.start(), R = H.report('flow_permit_src'), dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pmsrc')); try {
  const mk = async (n, h) => { const d = path.join(dir, n), g = await T.ctx.newPage(); fs.mkdirSync(d); await g.setContent(h); await g.pdf({ path: path.join(d, '허가증.pdf'), format: 'A4' }); await g.close(); return path.join(d, '허가증.pdf'); };
  const A = await mk('a', page('가람산업(주)', ['#A01', '#A02'], [['먼지', 'mg/Sm³', '10'], ['벤젠', 'ppm', '3']])), B = await mk('b', page('견본산업(주)', ['#B07'], [['먼지', 'mg/Sm³', '20'], ['벤젠', 'ppm', '5']]));
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const read = async x => { const b64 = fs.readFileSync(x).toString('base64'); await p.evaluate(b64 => { const u = Uint8Array.from(atob(b64), c => c.charCodeAt(0)); inLabform(w => { w.readPermit(asFiles(w, [new File([u], '허가증.pdf', { type: 'application/pdf' })])); }); }, b64); await f.waitForSelector('#modal.open #pmAskIn', { timeout: 20000 }); await f.click('#pmAskAll'); await f.waitForFunction(() => pm.state === 'ready' && !document.querySelector('#modal.open'), null, { timeout: 60000 }); await p.waitForTimeout(2500); };
  const see = async () => { await f.waitForFunction(() => document.querySelector('#pmvBox canvas'), null, { timeout: 15000 }).catch(() => {}); await p.waitForTimeout(900); return f.evaluate(async () => { let t = ''; if (pmSrc.kind === 'pdf') { const d = await pdfjsLib.getDocument({ data: pmSrc.buf.slice(0) }).promise; for (let i = 1; i <= d.numPages; i++) t += (await (await d.getPage(i)).getTextContent()).items.map(x => x.str).join(''); } const cv = document.querySelector('#pmvBox canvas');
    return { site: pm.permit && pm.permit.site, src: /가람산업/.test(t) ? '가람' : /견본산업/.test(t) ? '견본' : pmSrc.kind, page: (document.querySelector('#pmvLb') || {}).textContent || '', cv: cv ? cv.width : 0, lens: !!document.querySelector('[data-pmv="lens"]') }; }); };
  const use = async site => { await T.go(p, '#'); await T.go(p, '#site=' + encodeURIComponent(site)); await p.waitForSelector('#usePermit', { timeout: 20000 }); await p.click('#usePermit'); await p.waitForTimeout(1500); return see(); };
  await read(A); const a0 = await see(); R.chk(a0.src === '가람' && a0.cv > 200, '⓪ 읽은 직후에는 원본이 보임', a0);
  for (const c of ['#A01', '#A02']) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(400); } await f.click('#rdStepNext'); await p.waitForTimeout(400); await f.click('#rdInfoSave');
  for (let i = 0; i < 60; i++) { if ((await T.dirs(p)).length === 2) break; await p.waitForTimeout(500); } await T.idle(f);
  // 배출구 하나를 지움 → 허가증은 남음
  await T.go(p, '#'); await p.waitForSelector('#fwMain .fw-row'); const row = p.locator('#fwMain .fw-row').filter({ hasText: '#A02' }).first(); await row.click(); await p.waitForTimeout(500); await p.locator('#fwFoot [data-fw-do="del"]').click(); await p.waitForTimeout(3500);
  const u1 = await use('가람산업(주)'); R.chk(u1.src === '가람' && u1.cv > 200 && u1.lens && /PDF 2 \/ 2/.test(u1.page), '① 배출구 하나를 지운 뒤 저장된 허가증을 불러오면 원본·쪽 넘기기·돋보기가 보임', u1);
  await T.go(p, '#work'); await read(B); const b0 = await see(); R.chk(b0.src === '견본', '② 다른 사업장 허가증(파일 이름 같음)을 읽음', b0);
  const u2 = await use('가람산업(주)'); R.chk(u2.site === '가람산업(주)' && u2.src === '가람' && u2.cv > 200 && u2.lens && /PDF 2 \/ 2/.test(u2.page), '③ 저장된 허가증으로 돌아오면 원본도 그 사업장 것', u2);
  const pg = await f.evaluate(async () => { const o = await window.__lvPermitPages('#A01'); return o && { n: o.images.length, p: o.images.map(x => x.page) }; }); R.chk(pg && pg.n === 1 && pg.p[0] === 2, '④ 성적서 대조 화면에도 그 쪽이 감', pg);
  // 다른 PC: 이 PC에 간직한 원본이 없음
  await f.evaluate(async () => { pmSrcOff(); const db = await pmIdb(); await new Promise(r => { const x = db.transaction('f', 'readwrite'); x.objectStore('f').clear(); x.oncomplete = r; }); });
  const u3 = await use('견본산업(주)'); R.chk(u3.src === '견본' && u3.cv > 200 && u3.lens && /PDF 2 \/ 2/.test(u3.page), '⑤ 원본을 간직하지 않은 PC에서도 공유 폴더에서 읽어 쪽 넘기기까지', u3);
  // 사진 여러 장으로 읽은 허가증
  await p.evaluate(async P => { const c = document.createElement('canvas'); c.width = 600; c.height = 800; c.getContext('2d').fillRect(0, 0, 600, 800); const u = new Uint8Array(await (await new Promise(r => c.toBlob(r, 'image/jpeg'))).arrayBuffer()), h = await LVShare.ready(false), b = ['(주)가나다', '허가증'];
    for (const n of ['사진1.jpg', '사진2.jpg']) await LVShare.write(h, b, n, u); await LVShare.write(h, [...b, LVShare.P], '허가증.json', JSON.stringify({ saved: new Date().toISOString(), who: 'x', permit: Object.assign(P, { fileName: '사진1.jpg, 사진2.jpg', ocr: true }) })); }, H.PERMIT('(주)가나다'));
  const u4 = await use('(주)가나다'); R.chk(u4.src === 'img' && u4.cv > 200 && /사진 1 \/ 2/.test(u4.page), '⑥ 사진 여러 장으로 읽은 허가증도 보임', u4);
  // 다른 PC가 같은 이름의 새 허가증을 넣음 → 값과 원본이 함께 새것
  await p.evaluate(async x => { const h = await LVShare.ready(false), b = ['(주)가나다', '허가증'], j = await LVShare.readJSON(h, [...b, LVShare.P], '허가증.json'); j.permit.fileName = '허가증.pdf'; await LVShare.write(h, b, '허가증.pdf', Uint8Array.from(atob(x), c => c.charCodeAt(0))); await LVShare.write(h, [...b, LVShare.P], '허가증.json', JSON.stringify(j)); }, fs.readFileSync(A).toString('base64'));
  const v1 = await use('(주)가나다'); await p.evaluate(async x => { const h = await LVShare.ready(false); await LVShare.write(h, ['(주)가나다', '허가증'], '허가증.pdf', Uint8Array.from(atob(x), c => c.charCodeAt(0))); }, fs.readFileSync(B).toString('base64'));
  const v2 = await use('(주)가나다'); R.chk(v1.src === '가람' && v2.src === '견본', '⑦ 이름이 같은 새 허가증으로 바뀌면 원본도 새것', [v1.src, v2.src]);
  // 취소하면 하던 측정의 허가증 그대로
  if (!(await f.evaluate(() => RD.stacks.length))) { await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(600); }
  T.onDialog = d => d.dismiss(); const c = await use('견본산업(주)'); T.onDialog = null; const rd = await f.evaluate(() => RD.site); R.chk(c.site === '(주)가나다' && rd === '(주)가나다' && /새 측정을 시작할까요/.test(T.dialogs.at(-1)), '⑧ 「새 측정을 시작할까요?」에서 취소하면 다른 사업장 허가증이 들어가지 않음', [c.site, rd]);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); fs.rmSync(dir, { recursive: true, force: true }); })();
