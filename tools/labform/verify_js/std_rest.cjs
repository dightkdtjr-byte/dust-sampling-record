// 표준물질 화면에 모든 기록부가 나오는가 · 머리글이 다른 6종(사이안화수소·황화수소·암모니아·VOCs·이황화탄소·이황화메틸)을 화면에서 고치면 받은 엑셀의 모든 시트에 들어가는가
//   node verify_js/std_rest.cjs <시험기록부.html> [사진]
const { chromium } = require('playwright'), path = require('path');
(async () => {
  const b = await chromium.launch(), p = await (await b.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2, locale: 'ko-KR' })).newPage(), er = []; p.on('pageerror', e => er.push(String(e))); let ok = 0, n = 0;
  const chk = (c, t, v) => { n++; if (c) { ok++; console.log('  OK ', t); } else console.log('  ✕', t, JSON.stringify(v).slice(0, 700)); };
  await p.goto('file://' + path.resolve(process.argv[2]) + '#std'); await p.waitForSelector('.stdpage input');
  const G = await p.evaluate(() => STD_G.map((g, i) => ({ i, lab: stdUseName(g), d: g.d, files: g.files, n: g.use.length, use: g.use.map(u => [u.f, u.sheet, u.c.name || '']), lot: stdLotName(g.lot) })));
  const none = await p.evaluate(() => FILE_LIST.filter(f => !STD[f]).map(SHORT)); chk(none.sort().join('|') === ['SOx, CO, NOx', '먼지', '총탄화수소'].sort().join('|'), '표준물질 표가 없는 기록부(측정기·저울)만 빠짐', none);
  const txt = await p.evaluate(() => [...document.querySelectorAll('.stdpage tbody tr')].map(r => r.cells[0].textContent.trim())); for (const w of ['사이안화수소', '황화수소', '암모니아', '휘발성유기화합물', '염화바이닐', '이황화탄소', '이황화메틸']) chk(txt.includes(w), '목록에 ' + w, txt);
  const IS = ['d14-Terphenyl', 'd12-Benzo(a)pyrene', 'd10-Fluoranthene', 'd12-Benzo(e)pyrene', 'd10-Pyrene'], empty = G.filter(g => !(g.d.name && g.d.maker && g.d.conc && g.d.lot)); chk(empty.map(g => g.d.name).join() === IS.join() && empty.every(g => g.lab.includes('벤조(a)피렌')), '값이 빈 줄은 벤조(a)피렌의 내부표준물질 5종뿐', empty);
  // 받은 엑셀에서 표준물질 표를 머리글로 찾아 읽음 (프로그램의 칸 지도를 쓰지 않음)
  const read = f => p.evaluate(async f => { const zip = await JSZip.loadAsync(await buildFile(f)), out = [], ss = [...(await zip.file('xl/sharedStrings.xml').async('string')).matchAll(/<si>(.*?)<\/si>/gs)].map(m => [...m[1].replace(/<rPh.*?<\/rPh>/gs, '').matchAll(/<t(?: [^>]*)?>(.*?)<\/t>/gs)].map(x => x[1]).join('')), dec = t => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'), nz = t => dec(String(t ?? '')).replace(/\s+/g, ' ').trim();
    const wb = await zip.file('xl/workbook.xml').async('string');
    for (const m of wb.matchAll(/<sheet [^>]*name="([^"]+)"[^>]*>/g)) { if (/state="/.test(m[0]) || /raw/i.test(m[1])) continue; const x = await zip.file(await sheetPath(zip, dec(m[1]))).async('string'), C = {};
      for (const c of x.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>(.*?)<\/c>)/gs)) { const v = /<v>(.*?)<\/v>/s.exec(c[4] || ''), is = /<is>.*?<t[^>]*>(.*?)<\/t>/s.exec(c[4] || ''); C[c[1] + c[2]] = { v: /t="s"/.test(c[3]) ? nz(ss[+v[1]]) : is ? nz(is[1]) : v ? nz(v[1]) : '', f: /<f[ >]/.test(c[4] || '') }; }
      for (const [k, c] of Object.entries(C)) if (/^(표준물질|표준물질명|표준용액|표준물질 ?사용시약)$/.test(c.v)) for (let j = 1; j === 1 || /^(d\d+-|시험표준)/.test((C[k.replace(/\d/g, '') + (+k.replace(/\D/g, '') + j)] || {}).v || ''); j++) { const r = +k.replace(/\D/g, ''), o = { sheet: dec(m[1]), f: 0, hd: c.v, at: k.replace(/\d/g, '') + (r + j) }; for (const [a, h] of Object.entries(C)) if (+a.replace(/\D/g, '') === r && a.length < 4) { const t = h.v.replace(/\s/g, ''), q = t === c.v.replace(/\s/g, '') ? 'name' : t === '제조사' ? 'maker' : /^(파기일|유효기간)$/.test(t) ? 'exp' : /농도$/.test(t) ? 'conc' : /^[A-Za-z]+NO\.$/i.test(t) ? 'lot' : ''; if (q && !(q in o)) { const z = C[a.replace(/\d/g, '') + (r + j)] || {}; o[q] = z.v; if (z.f) o.f++; } } if ('maker' in o) out.push(o); } }
    return out; }, f);
  const V = G.find(g => g.lab.includes('휘발성유기화합물')), W = G.find(g => g.lab.includes('염화바이닐')); chk(V && W && V.n === 11 && W.n === 1, 'VOCs: 혼합 표준가스 11개 시트와 염화바이닐을 따로', [V && V.n, W && W.n]);
  const v0 = await read(V.files[0]); chk(v0.length === 12 && v0.filter(x => x.sheet !== 'VInyl chloride').every(x => x.maker === V.d.maker && x.lot === V.d.lot), '고치지 않아도 VOCs 시트 11개의 제조사가 화면과 같음', v0.map(x => [x.sheet, x.maker, x.lot]));
  const form0 = {}, hd = []; for (const f of [...new Set(G.flatMap(g => g.files))]) { const t = await read(f); form0[f] = t.map(x => x.f); hd.push(...t.map(x => [f.slice(6), x.sheet, x.hd])); } chk(hd.length >= 34 && hd.every(x => x[2] === '표준물질'), `모든 기록부의 표 머리글이 「표준물질」 (${hd.length}곳)`, hd.filter(x => x[2] !== '표준물질'));
  const WANT = await p.evaluate(() => Object.fromEntries(Object.entries(STD).map(([f, l]) => [f, l.length])));
  // 화면에서 줄마다 모두 고침 (한 줄에 다섯 칸)
  const NEW = i => ({ name: `시험표준-${i}`, maker: `시험제조-${i}`, exp: `2031-0${i % 9 + 1}-1${i % 9}`, conc: `${i + 11} mg/L`, lot: `NEW-${i}-77` });
  for (const g of G) for (const [k, v] of Object.entries(NEW(g.i))) { const s = `[data-std="${g.i}"][data-k="${k}"]`; await p.fill(s, v); await p.evaluate(s => { const e = document.querySelector(s); e.blur(); }, s); }
  const xl = iso => String(Math.round((Date.parse(iso) - Date.UTC(1899, 11, 30)) / 864e5)), dot = iso => iso.slice(2).split('-').join('. ') + '.';
  for (const f of [...new Set(G.flatMap(g => g.files))]) { const t = await read(f), gs = G.filter(g => g.files.includes(f)), bad = [];
    for (const x of t) { const g = gs.length === 1 ? gs[0] : /PAHs/.test(f) ? gs.find(g => g.use.some(u => u[0] === f && u[1] === x.sheet && u[2] === x.at)) : x.sheet === 'VInyl chloride' ? W : V, w = NEW(g.i); for (const k of ['name', 'maker', 'conc', 'lot']) if (x[k] !== w[k]) bad.push([x.sheet, k, x[k], w[k]]); if ('exp' in x && x.exp !== xl(w.exp) && x.exp !== dot(w.exp)) bad.push([x.sheet, 'exp', x.exp]); }
    chk(t.length === WANT[f] && t.length > 0 && !bad.length && JSON.stringify(t.map(x => x.f)) === JSON.stringify(form0[f]), `${f.slice(6)}: 표 ${t.length}곳 모두 고친 값, 이어진 수식은 그대로`, [t.length, bad.slice(0, 6), t.map(x => x.f), form0[f]]); }
  const no = await p.evaluate(() => [...document.querySelectorAll('.stdpage tbody tr')].filter(r => /기록부에 칸 없음/.test(r.textContent)).map(r => r.cells[0].textContent.trim())); chk(no.sort().join() === '사이안화수소,황화수소', '파기일 칸이 없는 기록부를 알림', no);
  const w = V.i; await p.click(`[data-std-reset="${w}"]`); chk((await read(V.files[0])).filter(x => x.sheet !== 'VInyl chloride').every(x => x.lot === V.d.lot && x.maker === V.d.maker), '「되돌리기」로 VOCs 가 처음 값으로');
  await p.evaluate(() => { for (const b of [...document.querySelectorAll('[data-std-reset]')]) { const e = document.querySelector('[data-std-reset]'); if (e) e.click(); } }); if (process.argv[3]) { await p.evaluate(() => scrollTo(0, 0)); await p.screenshot({ path: process.argv[3], fullPage: true }); }
  const ov = await p.evaluate(() => [...document.querySelectorAll('.stdpage :is(input, textarea)')].filter(e => e.scrollWidth > e.clientWidth + 1 || e.scrollHeight > e.clientHeight + 2).map(e => e.value)); chk(!ov.length, '칸에서 잘린 값 없음', ov);
  chk(!er.length, '화면 오류 없음', er); console.log(`std_rest: ${ok}/${n}`); await b.close(); process.exit(ok === n ? 0 : 1);
})();
