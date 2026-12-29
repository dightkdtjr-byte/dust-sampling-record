// TMS 읽기, 시험기록부 화면에서: 읽을 쪽 창이 자가측정 쪽을 미리 적어 주는지 · 읽은 뒤 대조표의 TMS 표시와 근거 쪽 · 「TMS 확인」 표시 · 저장
//   node tms_pages.cjs <시험기록부.html> <임시 폴더>      허가증은 fixtures.cjs 의 합성 견본
const { chromium } = require('playwright'), path = require('path'), fs = require('fs'), { pathToFileURL } = require('url'), { C, doc } = require('./_tms_fix.cjs');
const [html, out] = process.argv.slice(2); if (!html || !out) { console.log('ERR 쓰는 법: node tms_pages.cjs <시험기록부.html> <임시 폴더>'); console.log('tms_pages: 0/1'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, l, x) => { c ? pass++ : fail++; console.log(`  ${c ? 'OK ' : '✕'} ${l}${c || x === undefined ? '' : ' · ' + JSON.stringify(x).slice(0, 500)}`); };
(async () => { fs.mkdirSync(out, { recursive: true }); const b = await chromium.launch(), ctx = await b.newContext(), errs = [];
  const g = await ctx.newPage(), pdf = {}; for (const id of ['P10', 'P31', 'P15', 'N07', 'N04']) { await g.setContent(doc(C.find(c => c.id === id))); pdf[id] = path.join(out, `tms_${id}.pdf`); await g.pdf({ path: pdf[id], format: 'A4' }); } await g.close();
  const p = await ctx.newPage(); p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  let first = true; const open = async () => { if (first) await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); else { await p.evaluate(() => { localStorage.clear(); sessionStorage.clear(); }); await p.reload(); } first = false; await p.waitForSelector('#rdPermitFile', { state: 'attached', timeout: 60000 }); };
  // 허가증을 넣고 읽을 쪽 창의 내용을 돌려줌 → pages(없으면 미리 적힌 대로)로 읽음
  const read = async (id, pages) => { await p.setInputFiles('#rdPermitFile', pdf[id]); await p.waitForSelector('#modal.open #pmAskIn', { timeout: 60000 });
    const ask = await p.evaluate(() => ({ v: document.querySelector('#pmAskIn').value, body: document.querySelector('#modalBody').innerText.replace(/\s+/g, ' ') }));
    if (pages) await p.fill('#pmAskIn', pages); await p.click('#pmAskGo'); await p.waitForFunction(() => pm.permit && pm.state === 'ready' && document.querySelector('.pmc-list'), null, { timeout: 60000 }); await p.waitForTimeout(400);
    return ask; };
  const view = () => p.evaluate(() => ({ tms: [...document.querySelectorAll('.pmc-r .pmc-tag.tms')].map(e => [e.closest('[data-pm-s]').dataset.pmS, e.closest('.pmc-r').querySelector('.pmc-n').textContent, e.textContent, e.title, e.dataset.pmPg].join('|')),
    head: [...document.querySelectorAll('.pmc-h .pmc-tag.tms')].map(e => [e.closest('[data-pm-s]').dataset.pmS, e.textContent, e.title, e.dataset.pmPg].join('|')), stacks: pm.permit.stacks.map(s => s.code).join(' '),
    saved: JSON.parse(localStorage.getItem('labform-permit-v1') || '{"stacks":[]}').stacks.flatMap(s => s.items.filter(i => i.tms).map(i => [s.code, i.masterId, i.tmsSrc, i.tmsPage].join('|'))) }));
  const lb = () => p.evaluate(() => (document.querySelector('#pmvLb') || {}).textContent || '');

  await open(); let a = await read('P10'), v = await view();
  ok(a.v === '2-3' && /자가측정 표\(TMS 확인\): 3쪽/.test(a.body), '제목이 「배출구별 측정주기」인 쪽도 읽을 쪽에 미리 적힘 (2-3)', a);
  ok(v.tms.length === 2 && v.tms.every(x => /\|TMS\|/.test(x)) && /먼지/.test(v.tms.join()) && /질소산화물/.test(v.tms.join()), '읽은 뒤 대조표에서 먼지·질소산화물에 TMS', v.tms);
  ok(v.saved.length === 2 && v.saved.every(x => /\|freq\|3$/.test(x)), '저장한 허가증에 TMS 근거(자가측정 표)와 근거 쪽(3)', v.saved);
  if (v.tms.length) { await p.click('.pmc-r .pmc-tag.tms'); await p.waitForTimeout(500); } const l1 = await lb();
  ok(/PDF 3 \/ 3쪽/.test(l1), 'TMS 표시를 누르면 근거가 적힌 쪽(3쪽)을 보여 줌', l1);
  await p.reload(); await p.waitForFunction(() => typeof pm !== 'undefined' && pm.permit, null, { timeout: 60000 });
  const kept = await p.evaluate(() => pm.permit.stacks.flatMap(s => s.items.filter(i => i.tms).map(i => [i.masterId, i.tmsSrc, i.tmsPage].join('|'))));
  ok(kept.length === 2 && kept.every(x => /\|freq\|3$/.test(x)), '다시 열어도 TMS 근거와 쪽이 남음', kept);

  await open(); a = await read('P31', '2'); v = await view();
  ok(v.stacks === '#A1 #A2' && v.tms.length === 3 && v.tms.filter(x => /^#A1\|/.test(x)).length === 2 && v.tms.some(x => /^#A2\|질소산화물/.test(x) && /부착 현황/.test(x) && /\|5$/.test(x)), '읽을 쪽에 2쪽만 적어도 고르지 않은 쪽의 TMS(자가측정 표 4쪽 · TMS 부착 현황 표 5쪽)는 읽음', v);

  await open(); a = await read('P15'); v = await view();
  ok(v.tms.length === 3 && v.tms.every(x => /^#A1\|/.test(x) && /연속측정/.test(x)), '주기 「연속측정」 + 배출구 칸 「TMS 번호 : 3」 → 그 배출구의 연속측정 줄만 TMS', v.tms);

  await open(); a = await read('N07'); v = await view();
  ok(!v.tms.length && v.head.length === 1 && /^#A1\|TMS 확인\|/.test(v.head[0]), '배출구 칸 「TMS 번호 : 3」뿐: 물질에는 붙이지 않고 배출구에 「TMS 확인」', v);
  if (v.head.length) { await p.click('.pmc-h .pmc-tag.tms'); await p.waitForTimeout(500); } const l2 = await lb();
  ok(/PDF 2 \/ /.test(l2), '「TMS 확인」을 누르면 그 표시가 있던 쪽(2쪽)', l2);

  await open(); a = await read('N04'); v = await view();
  ok(v.tms.length === 3 && v.tms.every(x => /\|TMS 확인\|/.test(x)) && !v.saved.length, '주기 「연속측정」뿐(TMS라는 글자 없음): TMS로 붙이지 않고 그 줄에 「TMS 확인」', v);
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`tms_pages: ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.log('ERR ' + String(e && e.stack || e).slice(0, 700)); console.log('tms_pages: 0/1'); process.exit(1); });
