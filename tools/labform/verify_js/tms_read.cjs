// TMS 읽기: 합성 허가증(fixtures.cjs)을 PDF로 만들어 실제로 읽음. TMS가 적힌 허가증은 그 물질에 표시가 붙고, 아닌 허가증은 하나도 붙지 않아야 함
//   node tms_read.cjs <성적서발급시스템.html> [--table]      읽을 쪽은 프로그램이 미리 적어 주는 쪽(허가배출기준 표 + 자가측정 표) 그대로
const { chromium } = require('playwright'), path = require('path'), { pathToFileURL } = require('url'), { C, doc } = require('./_tms_fix.cjs');
const TABLE = process.argv.includes('--table'); let pass = 0, fail = 0;
const ok = (c, l, x) => { c ? pass++ : fail++; console.log(`  ${c ? 'OK ' : '✕'} ${l}${c || x === undefined ? '' : ' · ' + JSON.stringify(x).slice(0, 400)}`); };
const x_want = c => flat(c.want);
const flat = w => Object.keys(w).flatMap(k => w[k].map(i => k + ':' + i)).sort().join(' ');
(async () => { const b = await chromium.launch(), q = await b.newPage(), p = await b.newPage(), errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#reports'); await p.waitForFunction(() => window.SGS && window.__sgsTest && window.pdfjsLib, null, { timeout: 60000 });
  const rows = [];
  for (const c of C) { await q.setContent(doc(c)); const pdf = (await q.pdf({ format: 'A4' })).toString('base64');
    const r = await p.evaluate(async ([s, ocr, pick0]) => { const u = Uint8Array.from(atob(s), x => x.charCodeAt(0)), M = window.__sgsTest.master();
      // 고치기 전 프로그램의 쪽 고르기(scanPdfPages · pmScanPages)를 그대로 옮긴 것: SGS.permitPageKinds 가 없는 판에서만 씀
      const oldScan = (texts, total) => { const hits = [], selfHits = [];
        for (let p = 1; p <= total; p++) { const txt = texts[p];
          if (/허가배출기준|배출허용기준/.test(txt) && /(ppm|㎎|mg)/i.test(txt) && /배출구/.test(txt) && /단위/.test(txt) && !/복합악취|부지경계|인입농도|제거율|저감효율|허가배출기준의준수/.test(txt)) hits.push(p);
          else if (/자가측정/.test(txt) && /주기/.test(txt) && /(배출구|측정지점)/.test(txt) && /(황산화물|질소산화물|먼지|화합물|TMS|연속측정)/.test(txt)) selfHits.push(p); }
        const cont = (list, test) => { [...list].forEach(p0 => { for (let q = p0 + 1; q <= Math.min(total, p0 + 3); q++) { const t = texts[q] || ''; if (list.includes(q)) continue; if (test(t)) list.push(q); else break; } }); list.sort((a, b) => a - b); };
        cont(hits, t => /(ppm|㎎|mg)/i.test(t) && /(#[A-Z]|배출구|화합물|산화물)/.test(t) && !/복합악취|부지경계|자가측정|^\s*\d+\.\d+\s*수질/.test(t) && !/^.{0,40}(3\.3|수질오염물질)/.test(t));
        cont(selfHits, t => /(주기|연속측정|TMS|분기|매월|매년|반기)/.test(t) && /(#[A-Z]|측정지점|배출구|산화물|화합물)/.test(t) && !/복합악취|부지경계/.test(t.slice(0, 200)));
        return { hits, selfHits }; };
      const out = m => ({ tms: m.stacks.flatMap(st => st.items.filter(i => i.tms).map(i => st.code + ':' + i.masterId)).sort().join(' '), src: m.stacks.flatMap(st => st.items.filter(i => i.tms).map(i => (i.tmsSrc || '?') + '@' + (i.tmsPage || i.selfPage || 0))), n: m.stacks.map(st => st.code + '×' + st.items.length).join(' '),
        ask: m.stacks.flatMap(st => st.items.filter(i => i.tmsAsk).map(i => st.code + ':' + i.masterId)).sort().join(' '), askSt: m.stacks.filter(st => st.tmsAsk).map(st => st.code).join(' ') });
      if (ocr) {   // 스캔 흉내: 쪽의 글자·괘선을 글자 인식 결과 꼴로 바꿔 스캔 쪽 읽기로 넣음
        const d = await pdfjsLib.getDocument({ data: u.slice() }).promise, res = [];
        for (let n = 1; n <= d.numPages; n++) { const g = await SGS.pageGeometry(pdfjsLib, await d.getPage(n)); res.push({ text: SGS.joinLines(g.items), words: g.items.map(i => ({ s: i.s, x: i.x, y: i.y, w: i.w, h: i.h, c: 92 })), rulings: { W: g.W, H: g.H, hs: g.hs, vs: g.vs } }); }
        const m = SGS.parsePermitFromOcr(res, M); return { pages: 'OCR', a: out(m), all: out(m) }; }
      const d0 = await pdfjsLib.getDocument({ data: u.slice() }).promise, texts = {}; for (let n = 1; n <= d0.numPages; n++) texts[n] = (await (await d0.getPage(n)).getTextContent()).items.map(i => i.str).join('').replace(/\s+/g, '');
      const sc = SGS.permitPageKinds ? (k => ({ hits: k.hits, selfHits: k.self }))(SGS.permitPageKinds(texts, d0.numPages)) : oldScan(texts, d0.numPages), pick = pick0 || (sc.hits.length ? [...new Set([...sc.hits, ...(sc.selfHits || [])])].sort((x, y) => x - y) : null);
      const a = await SGS.parsePermitPdf(pdfjsLib, u.slice(), M, () => {}, pick ? { pages: pick } : {}), all = await SGS.parsePermitPdf(pdfjsLib, u.slice(), M, () => {}, {});
      return { pages: pick ? pick.join(',') : '전체', self: (sc.selfHits || []).join(','), a: out(a), all: out(all) }; }, [pdf, !!c.ocr, c.pick || null]).catch(e => ({ err: String(e).slice(0, 300) }));
    const want = flat(c.want), got = r.err ? 'ERR' : r.a.tms, good = !r.err && got === want && (c.kind === 'N' || r.a.src.every(s => !/^\?|@0$/.test(s))) && (!c.stacks || r.a.n === c.stacks) && (c.askSt === undefined || r.a.askSt === c.askSt);
    rows.push({ c, r, want, got, good });
    ok(good, `${c.id} ${c.name}`, r.err ? r : { 읽은쪽: r.pages, 나옴: got || '없음', 나와야: want || '없음', 전체읽기: r.all.tms || '없음', 근거: r.a.src, 배출구: r.a.n, 확인표시: r.a.askSt }); }
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  if (TABLE) { console.log('\n| 견본 | 종류 | 읽은 쪽 | 결과 | 읽은 TMS | 전체 읽기 | 근거 | 확인 표시 |\n|---|---|---|---|---|---|---|---|');
    for (const { c, r, got, good } of rows) console.log(`| ${c.id} ${c.name} | ${c.kind === 'P' ? 'TMS' : '아님'} | ${r.err ? '' : r.pages} | ${good ? '맞음' : c.kind === 'P' ? (got === x_want(c) ? '읽음 · 근거 쪽 없음' : got && got !== 'ERR' ? '다름' : '못 읽음') : got ? '잘못 붙음' : '확인 표시 없음'} | ${got || '-'} | ${r.err ? '' : r.all.tms || '-'} | ${r.err ? '' : [...new Set(r.a.src)].join(' ')} | ${r.err ? '' : [r.a.ask && '물질 ' + r.a.ask, r.a.askSt && '배출구 ' + r.a.askSt].filter(Boolean).join(' / ')} |`);
    const g = k => rows.filter(x => x.c.kind === k && x.good).length + '/' + rows.filter(x => x.c.kind === k).length; console.log(`\nTMS가 적힌 허가증 ${g('P')} · 아닌 허가증 ${g('N')}`); }
  console.log(`tms_read: ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.log('ERR ' + String(e && e.stack || e).slice(0, 600)); console.log('tms_read: 0/1'); process.exit(1); });
