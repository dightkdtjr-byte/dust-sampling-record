// 시험기록부 파일 이름 앞 번호: 성적서(허가증) 순 · 여러 물질 기록부는 모든 번호
//   node verify_js/file_no.cjs <시험기록부.html>
const { chromium } = require('playwright');
(async () => { let pass = 0, fail = 0; const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  ✓ ' : '  ✕ ') + m + (c || x === undefined ? '' : ' ' + JSON.stringify(x))); };
  const b = await chromium.launch(); const p = await b.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto('file://' + process.argv[2]); await p.waitForFunction(() => typeof FILE_LIST !== 'undefined' && FILE_LIST.length && typeof importFrom === 'function');
  const r = await p.evaluate(() => { const it = n => ({ name: n, rawName: n, unit: 'mg/Sm3', limits: ['10'] });
    const P = { site: '가람산업(주)', periods: [], stacks: [{ code: '#1', items: ['먼지', '구리화합물', '니켈화합물', '염화수소', '납화합물', '벤젠', '크로뮴화합물'].map(it) }] };
    info = cleanInfo(importFrom(P, P.stacks[0], -1)); const f = k => FILE_LIST.find(x => k.test(x));
    const o = {}; for (const [k, re] of [['먼지', /먼지/], ['중금속', /중금속/], ['염화수소', /염화수소/], ['VOCs', /VOCs/], ['암모니아', /암모니아/]]) { const x = f(re); o[k] = x ? (outDir(x) ? outDir(x) + '/' : '') + outName(x) : null; }
    const kept = JSON.stringify(cleanInfo(JSON.parse(JSON.stringify(info))).ord) === JSON.stringify(info.ord); return { o, ord: info.ord, kept }; });
  ok(/^01\. 먼지\/\d{6}_/.test(r.o['먼지'] || ''), '물질 하나 기록부: 「01. 먼지」 폴더 안, 엑셀 이름에는 번호 없음', r.o);
  ok(/^02\.~03\.,05\.,07\. [^/]+\/\d{6}_/.test(r.o['중금속'] || ''), '중금속: 해당 번호 모두 「02.~03.,05.,07. 」 폴더', r.o['중금속']);
  ok(/^04\. /.test(r.o['염화수소'] || '') && /^06\. /.test(r.o['VOCs'] || ''), '허가증 순서대로 04.(염화수소) · 06.(VOCs)', r.o);
  ok(/^\d{6}_/.test(r.o['암모니아'] || ''), '허가증에 없는 기록부는 번호 없이', r.o['암모니아']);
  ok(r.kept, '번호는 저장했다 다시 읽어도 그대로');
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`file_no: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 800)); process.exit(1); });
