// 성적서 유량 자릿수: 회차 값은 둘째 자리까지 보이고(맺지 않음), 평균과 첫 장은 첫째 자리로 한 번만 4사5입 (총칙 ES 01000.b 2.14.2 → KS Q 5002, 회사 양식 「유량」 시트와 같음)
//   화면 = 엑셀 저장값 = LibreOffice 로 다시 계산한 값 = 따로 만든 계산. 값은 모두 합성
//   node verify_js/flow_round.cjs <성적서발급시스템.html> [결과 폴더]
const { chromium } = require('playwright'); const fs = require('fs'), os = require('os'), path = require('path'); const { pathToFileURL } = require('url'); const { execFileSync, spawnSync } = require('child_process');
const [html, outArg] = process.argv.slice(2); const OUT = outArg || fs.mkdtempSync(path.join(os.tmpdir(), 'flr-')); fs.mkdirSync(OUT, { recursive: true });
let pass = 0, total = 0; const ck = (n, ok, d) => { total++; if (ok) pass++; else console.log(`✕ ${n} → ${JSON.stringify(d).slice(0, 700)}`); };
let seed = 7; const rnd = () => (seed = seed * 16807 % 2147483647) / 2147483647; const mean = a => a.reduce((s, v) => s + v, 0) / a.length;
const r1 = v => Math.round(+(v * 10).toFixed(7)) / 10, r2 = v => Math.round(+(v * 100).toFixed(6)) / 100;
const D = ['2026-10-12', '2026-10-13'];
const cases = [   // [표준산소 또는 '', 날짜별 { hr, o2 }]
  ['12', [{ hr: [24560.96], o2: [10, 10, 10] }]],   // 409.3493 → 409.3 (둘째 자리로 먼저 맺으면 409.35 → 409.4)
  ['', [{ hr: [24560.96], o2: [9.9, 10.1, 10] }]], ['', [{ hr: [24012.3, 25110], o2: [10.14, 10.15, 10.16] }]],
  ['4', [{ hr: [24012.3, 25110], o2: [9.9, 10.1, 10] }, { hr: [23987.6], o2: [10.2, 10.4, 10.3] }]]];
for (let i = 0; i < 36; i++) cases.push([['', '4', '12', '15'][i % 4], Array.from({ length: i % 3 === 0 ? 2 : 1 }, () => ({ hr: Array.from({ length: 1 + Math.floor(rnd() * 3) }, () => r2(500 + rnd() * 90000)), o2: Array.from({ length: 3 }, () => r2(3 + rnd() * 12)) }))]);
const want = ([std, days]) => { const b = days.flatMap(d => d.hr.map(h => h / 60)), od = days.map(d => days.length > 1 ? mean(d.o2) : r2(mean(d.o2))), a = std ? days.flatMap((d, i) => d.hr.map(h => h * (21 - od[i]) / (21 - +std) / 60)) : [];
  return [r1(mean(b)), std ? r1(mean(a)) : '-', r1(mean(days.flatMap(d => d.o2)))]; };
(async () => { const b = await chromium.launch(); try { const p = await b.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(html)).href + '#reports'); await p.waitForFunction(() => window.__inboxState && window.__inboxState().ready && window.ExcelJS && window.JSZip, null, { timeout: 60000 });
  const got = await p.evaluate(async ({ cases, D }) => { const T = window.__sgsTest, out = [];
    for (const [i, [std, days]] of cases.entries()) { const permit = { site: '가람산업(주)', permitNo: 'T', fileName: 'x.pdf', periods: [], stacks: [{ code: '#' + (i + 1), items: [{ name: '먼지', unit: 'mg/Sm³', masterId: 'dust', limits: [std ? `30(${std})` : '30'] }] }] };
      await T.inboxAutoOne(T.inboxParse2(JSON.stringify({ v: 2, from: 'labform', batches: [{ id: 'x' + i, round: 'r' + i, client: '견본기관', site: '가람산업(주)', stack: '#' + (i + 1), sampleDate: D[0], permit, items: [{ masterId: 'dust', item: '먼지', unit: 'mg/Sm³', value: '5.14', text: std ? `5.1(${std})` : '5.1', o2: { std, meas: '9.9' } }], skips: [], o2days: days.map((d, k) => ({ date: D[k], o2s: d.o2 })), flows: days.flatMap((d, k) => d.hr.map(hr => ({ kind: '먼지', hr, day: D[k] }))) }] }))[0]);
      const r = Object.values(T.reports()).find(r => r.labRound === 'r' + i), f = r.pages[0].flow, x = await window.__lvXlsx(r.id), buf = await x.blob.arrayBuffer(); const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf);
      const v = a => { const c = wb.worksheets[0].getCell(a).value; return c && typeof c === 'object' ? c.result : c; }; const fs = wb.getWorksheet('유량'); const dates = [], avgs = []; fs.eachRow(row => { const a = String(row.getCell(1).value || ''); if (/^\d+회차 .*시료채취일|^\d+회차   /.test(a)) dates.push(a); if (a === '평균') avgs.push(row.getCell(4).numFmt); });
      let s = ''; const u = new Uint8Array(buf); if (i < 8) for (const c of u) s += String.fromCharCode(c);
      out.push({ scr: [f.before, f.after, f.o2], run: f.days[0].runs[0].before, xl: [v('C10'), v('E10'), v('G10')], fmt: wb.worksheets[0].getCell('C10').numFmt, dates, avgs, b64: s && btoa(s) }); }
    return out; }, { cases, D });
  const num = v => v === '' || v === '-' ? '-' : +v; const bad = [];
  got.forEach((g, i) => { const w = want(cases[i]); if (JSON.stringify(g.scr.map(num)) !== JSON.stringify(w) || JSON.stringify(g.xl.map(num)) !== JSON.stringify(w)) bad.push([i, cases[i], w, g.scr, g.xl]); });
  ck(`유량·실측산소 ${got.length}건: 화면과 첫 장이 한 번만 맺은 값과 같음`, !bad.length, bad.slice(0, 2)); ck('409.349… → 409.3 (409.35 를 거쳐 409.4 가 되지 않음)', +got[0].xl[0] === 409.3 && got[0].run === '409.35', got[0].xl);
  ck('평균 칸과 첫 장 서식은 소수 첫째 자리', got.every(g => /0\.0$/.test(g.fmt) && g.avgs.length && g.avgs.every(x => /0\.0$/.test(x))), got[0].avgs);
  ck('날짜 끝에 점, 괄호 없음, 날마다 하나', got.every((g, i) => g.dates.length === cases[i][1].length && g.dates.every((d, k) => d.endsWith(D[k].slice(2).split('-').join('. ') + '.') && !/[()]/.test(d))), got.map(g => g.dates).slice(0, 4));
  if (spawnSync('soffice', ['--version'], { timeout: 30000 }).status === 0) { const files = got.map((g, i) => { if (!g.b64) return null; const f = path.join(OUT, `f${i}.xlsx`); fs.writeFileSync(f, Buffer.from(g.b64, 'base64')); return f; }).filter(Boolean);
    const py = `import sys,json,openpyxl,subprocess,os\nO=sys.argv[1];F=sys.argv[2:];N=[]\nfor f in F:\n w=openpyxl.load_workbook(f);n=f[:-5]+'_n.xlsx';w.save(n);N.append(n)\nsubprocess.run(['soffice','--headless','-env:UserInstallation=file://'+O+'/lo','--convert-to','xlsx','--outdir',O+'/re']+N,check=True,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=100)\nprint(json.dumps([[openpyxl.load_workbook(O+'/re/'+os.path.basename(n),data_only=True).worksheets[0][a].value for a in ('C10','E10','G10')] for n in N]))`;
    const lo = JSON.parse(execFileSync('python3', ['-I', '-c', py, path.resolve(OUT), ...files.map(f => path.resolve(f))], { timeout: 150000 }).toString()); const dif = lo.map((x, i) => [i, x, want(cases[i])]).filter(([, x, w]) => JSON.stringify(x.map(v => v == null ? '-' : typeof v === 'number' ? r2(v) : v)) !== JSON.stringify(w));
    ck(`수식을 다시 계산해도 같음 (LibreOffice ${lo.length}개)`, !dif.length, dif); }
  ck('화면 오류 없음', !errs.length, errs);
  } catch (e) { ck('끝까지 돌지 못함', false, String(e)); } finally { await b.close(); } console.log(`flow_round: ${pass}/${total} 통과`); process.exit(pass === total ? 0 : 1); })();
