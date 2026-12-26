// 성적서 엑셀 인쇄: 양식의 고정 배율(66%)을 지켜 한 구역이 한 장에 들어가는지, 인쇄 범위가 $B$1:$J$35 꼴인지, 4쪽을 넘는 기본 양식에도 (표준산소) 표기가 붙는지
//   node verify_js/rep_xlsx_fit.cjs <성적서발급시스템.html> [결과 폴더]      값은 모두 합성 (가람산업(주)). LibreOffice 가 있으면 PDF 장 수도 셈
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const os = require('os'); const { pathToFileURL } = require('url'); const { execFileSync, spawnSync } = require('child_process');
const [html, outArg] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_xlsx_fit.cjs <성적서발급시스템.html> [결과 폴더]'); process.exit(2); }
const OUT = outArg || fs.mkdtempSync(path.join(os.tmpdir(), 'repx-')); fs.mkdirSync(OUT, { recursive: true });
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 500) : ''); } };
(async () => {
  const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1440, height: 900 } }); const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(html)).href + '#reports');
  await p.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent) && window.SGS && window.ExcelJS && window.JSZip && window.__inboxState && window.__inboxState().ready; }, null, { timeout: 60000 });
  const made = await p.evaluate(async () => {
    const T = window.__sgsTest; const dust = { name: '먼지', unit: 'mg/Sm³', masterId: 'dust', limits: ['30(12)'] };
    const many = n => [dust].concat(Array.from({ length: n - 1 }, (x, i) => ({ name: '시험물질' + (i + 1), unit: 'ppm', masterId: null, limits: ['5'] })));
    const permit = { site: '가람산업(주)', permitNo: 'T-43', fileName: 'x.pdf', periods: [], stacks: [{ code: '#A-1', items: many(1) }, { code: '#B-2', items: many(25) }, { code: '#C-3', items: many(70) }] };
    const mk = (id, round, stack) => JSON.stringify({ v: 2, from: 'labform', batches: [{ id, round, client: '견본기관', site: '가람산업(주)', stack, sampleDate: '2026-11-20', permit, items: [{ masterId: 'dust', item: '먼지', unit: 'mg/Sm³', value: '5.14', text: '5.1(12)', o2: { std: '12', meas: '9.9' } }], flows: [{ kind: '먼지', hr: 24001.3, day: '2026-11-20' }], skips: [], o2days: [{ date: '2026-11-20', o2s: [9.8, 9.9, 10] }] }] });
    for (const [id, rd, st] of [['x1', 'rdX1', '#A-1'], ['x2', 'rdX2', '#B-2'], ['x4', 'rdX4', '#C-3']]) await T.inboxAutoOne(T.inboxParse2(mk(id, rd, st))[0]);
    // 5회차 성적서 (원본 양식은 4쪽까지 → 기본 양식)
    const r1 = Object.values(T.reports()).find(r => r.labRound === 'rdX1'), r5 = JSON.parse(JSON.stringify(r1)); r5.issueNo = 'T-5';
    const pg0 = r5.pages[0], it0 = r5.items[0]; r5.pages = []; r5.items = [];
    for (let i = 0; i < 5; i++) { const pg = JSON.parse(JSON.stringify(pg0)); pg.id = 'pg5_' + i; r5.pages.push(pg); const it = JSON.parse(JSON.stringify(it0)); it.id = 'it5_' + i; it.pageId = pg.id; r5.items.push(it); }
    const five = await window.SGS.buildWorkbook(window.ExcelJS, r5, T.master(), T.settings());
    const out = { f13: String(five.worksheets[0].getCell('F13').value), e13: String(five.worksheets[0].getCell('E13').value), files: {} };
    for (const r of Object.values(T.reports())) { if (!/^rdX/.test(r.labRound || '')) continue; const x = await window.__lvXlsx(r.id); const buf = new Uint8Array(await x.blob.arrayBuffer()); let s = ''; for (let i = 0; i < buf.length; i += 8192) s += String.fromCharCode.apply(null, buf.subarray(i, i + 8192)); const zip = await window.JSZip.loadAsync(buf), wbx = await zip.file('xl/workbook.xml').async('string'), rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
      const rid = (wbx.match(/<sheet [^>]*r:id="([^"]*)"/) || [])[1], tg = ((rels.match(new RegExp('<Relationship[^>]*Id="' + rid + '"[^>]*>')) || [''])[0].match(/Target="([^"]*)"/) || [])[1] || '';
      out.files[r.labRound] = { b64: btoa(s), n: r.items.length, name: x.name, wbx, sx: await zip.file('xl/' + tg.replace(/^\/?xl\//, '')).async('string') }; }
    return out;
  });
  ok(made.e13 === '30(12)' && made.f13 === '5.1(12)', '4쪽을 넘는 성적서(기본 양식): 측정결과에 (표준산소) 표기', [made.e13, made.f13]);
  const soffice = spawnSync('soffice', ['--version'], { timeout: 30000 }).status === 0;
  for (const [rd, pages] of [['rdX1', 1], ['rdX2', 2], ['rdX4', 4]]) {
    const f = made.files[rd]; ok(!!f, rd + ' 엑셀 만들어짐'); if (!f) continue; const file = path.join(OUT, rd + '.xlsx'); fs.writeFileSync(file, Buffer.from(f.b64, 'base64'));
    const wbx = f.wbx, sx = f.sx;
    const ps = (sx.match(/<pageSetup[^>]*>/) || [''])[0];
    ok(/scale="66"/.test(ps) && !/<pageSetUpPr[^>]*fitToPage="1"/.test(sx), `${rd}: 성적서 시트는 양식의 고정 배율 66% (너비 맞춤 아님)`, [ps, (sx.match(/<pageSetUpPr[^>]*>/) || [''])[0]]);
    const areas = [...wbx.matchAll(/<definedName name="_xlnm\.Print_Area"[^>]*>([^<]*)<\/definedName>/g)].map(m => m[1]);
    const want = ['$B$1:$J$35', '$L$1:$T$35', '$V$1:$AB$35', '$AC$1:$AI$35'].slice(0, pages);
    ok(areas.length >= 1 && want.every(w => areas[0].includes('!' + w)) && areas[0].split(',').length === pages, `${rd}: 인쇄 범위 ${pages}구역 (빈 구역 없음, 줄·열 모두 고정 꼴)`, areas);
    ok(areas.every(a => !/\$[A-Z]+\d/.test(a)), `${rd}: 모든 시트의 인쇄 범위가 $A$1 꼴`, areas);
    if (soffice) { try { execFileSync('soffice', ['--headless', '-env:UserInstallation=' + pathToFileURL(path.join(OUT, 'lo')).href, '--convert-to', 'pdf', '--outdir', OUT, file], { timeout: 90000, stdio: 'ignore' });
      const pdf = fs.readFileSync(path.join(OUT, rd + '.pdf')).toString('latin1'), n = (pdf.match(/\/Type\s*\/Page[^s]/g) || []).length;
      ok(n === pages + 1, `${rd}: 인쇄하면 성적서 ${pages}장 + 유량 1장 (쪽 번호·비고 줄이 다음 장으로 넘어가지 않음)`, n); } catch (e) { ok(false, rd + ' PDF 변환', String(e).slice(0, 200)); } }
  }
  ok(!errs.length, '화면 오류 없음', errs);
  console.log(`rep_xlsx_fit: ${pass}/${pass + fail} 통과${soffice ? '' : ' (LibreOffice 없음: PDF 장 수는 건너뜀)'}`);
  await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
