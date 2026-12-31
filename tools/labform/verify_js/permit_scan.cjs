// 스캔본 허가증(글자 없는 그림 PDF)을 시험기록부 화면의 허가증 파일 칸으로 읽음: 진짜 글자 인식 길 (1~2분)
//   지어낸 허가증 PDF를 쪽 그림으로 바꿔 그림만 든 PDF를 만들고 읽음. 배출구 셋 × 물질 11, 셋째 배출구의 뒤쪽 금속 셋(니켈·카드뮴·베릴륨)이 다음 쪽으로 넘어감
//   ① 넘어간 쪽의 금속이 셋째 배출구에 붙음 (예전: 머리글 없는 쪽을 앞 쪽 표의 뒷부분으로 보지 못해 통째로 빠짐) ② 다른 배출구로 가지 않음 ③ 자가측정 표의 넘어간 쪽도 읽음
//   글자 인식이 이름 한두 개를 틀리게 읽는 것은 이 시험이 보지 않음 (넘어간 쪽 세 물질 가운데 둘 이상 · 값은 적힌 그대로)
//   node permit_scan.cjs <시험기록부.html>      (사업장·값 모두 지어낸 것: 가람산업(주) · 오설록)
const { chromium } = require('playwright'), path = require('path'), { pathToFileURL } = require('url');
const CSS = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 30px;table-layout:fixed}th,td{border:1px solid #000;padding:6px;text-align:center}</style>';
const tb = (h, rows) => `<table><tr>${h.map(x => `<th>${x}</th>`).join('')}</tr>${rows.map(r => `<tr>${r.map(x => x === null ? '' : typeof x === 'object' ? `<td rowspan="${x.n}">${x.t}</td>` : `<td>${x}</td>`).join('')}</tr>`).join('')}</table>`;
const NM = { dust: '먼지', so2: '황산화물', nox: '질소산화물', hcl: '염화수소', cu: '구리화합물', zn: '아연화합물', cr: '크롬화합물', ni: '니켈화합물', pb: '납화합물', cd: '카드뮴화합물', be: '베릴륨화합물' };
const V0 = { dust: '10(12)', so2: '30(12)', nox: '70(12)', hcl: '5(12)', cu: '3.2', zn: '3.2', cr: '0.15(12)', ni: '1.0', pb: '0.016(12)', cd: '0.016(12)', be: '0.05(12)' };
const ALL = ['dust', 'so2', 'nox', 'pb', 'hcl', 'cu', 'zn', 'cr', 'ni', 'cd', 'be'], ST = ['#A1', '#A2', '#A3'], TAIL = ['ni', 'cd', 'be'];
const HTML = CSS + '<h2>배출시설등 설치·운영 허가 검토 결과서</h2><table><tr><td>사업장명</td><td>가람산업(주)</td><td>대표자</td><td>오설록</td></tr></table><p>일반 사항을 적은 쪽</p><div style="page-break-after:always"></div><h3>3. 허가배출기준</h3>'
  + tb(['배출구', '오염물질', '단위', '허가배출기준', '비고'], ST.flatMap(c => ALL.map((k, i) => [i ? null : { t: c, n: ALL.length }, NM[k], /so2|nox|hcl/.test(k) ? 'ppm' : '㎎/S㎥', V0[k], ''])))
  + '<div style="page-break-after:always"></div><h3>5. 자가측정</h3>' + tb(['배출구', '오염물질', '측정주기', '비고'], ST.flatMap(c => ALL.map((k, i) => [i ? null : { t: c, n: ALL.length }, NM[k], '월 2회', ''])));
let pass = 0, fail = 0; const ok = (c, l, x) => { c ? pass++ : fail++; console.log(`  ${c ? 'OK ' : '✕'} ${l}${c || x === undefined ? '' : ' · ' + JSON.stringify(x).slice(0, 700)}`); };
(async () => { const b = await chromium.launch(), ctx = await b.newContext(), q = await ctx.newPage(), p = await ctx.newPage(), errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#test'); await p.waitForSelector('#rdPermitFile', { state: 'attached', timeout: 60000 });
  await q.setContent(HTML); const pdf = (await q.pdf({ format: 'A4' })).toString('base64');
  const imgs = await p.evaluate(async s => { const u = Uint8Array.from(atob(s), x => x.charCodeAt(0)), d = await pdfjsLib.getDocument({ data: u }).promise, out = [];
    for (let n = 1; n <= d.numPages; n++) { const pg = await d.getPage(n), vp = pg.getViewport({ scale: 2.5 }), cv = document.createElement('canvas'); cv.width = vp.width; cv.height = vp.height; const cx = cv.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height); await pg.render({ canvasContext: cx, viewport: vp }).promise; out.push(cv.toDataURL('image/png')); } return out; }, pdf);
  await q.setContent('<style>@page{size:A4;margin:0}body{margin:0}img{width:210mm;height:296.5mm;display:block;page-break-after:always}</style>' + imgs.map(u => `<img src="${u}">`).join('')); const scan = await q.pdf({ format: 'A4' });
  ok(imgs.length === 5, '지어낸 허가증: 표지 1쪽 + 허가배출기준 2쪽(셋째 배출구가 넘어감) + 자가측정 2쪽', imgs.length);
  await p.setInputFiles('#rdPermitFile', { name: '허가증.pdf', mimeType: 'application/pdf', buffer: scan }); await p.waitForSelector('#modal.open #pmAskIn', { timeout: 60000 });
  await p.fill('#pmAskIn', '2-' + imgs.length); await p.click('#pmAskGo'); const done = await p.waitForFunction(() => pm.permit && pm.state === 'ready' && document.querySelector('.pmc-list'), null, { timeout: 200000 }).then(() => true).catch(() => false);
  ok(done, '스캔본을 끝까지 읽음'); if (done) {
    const st = await p.evaluate(() => pm.permit.stacks.map(s => ({ code: s.code, items: s.items.map(i => ({ id: i.masterId, lim: (i.limits || []).join('|'), self: i.selfPage || 0 })) })));
    const of = c => (st.find(s => s.code === c) || { items: [] }).items, brief = st.map(s => s.code + ': ' + s.items.map(i => i.id + '=' + i.lim).join(' '));
    ok(ST.every(c => of(c).length >= 6) && st.length === 3, '배출구 셋을 읽음 (배출구마다 물질 여섯 이상)', brief);
    const tail = of('#A3').filter(i => TAIL.includes(i.id)), right = tail.filter(i => i.lim === V0[i.id]);
    ok(right.length >= 2 && right.length === tail.length, '① 다음 쪽으로 넘어간 금속(니켈·카드뮴·베릴륨)이 셋째 배출구에, 값은 적힌 그대로 (셋 가운데 둘 이상)', brief);
    ok(ST.every(c => { const ids = of(c).map(i => i.id); return new Set(ids).size === ids.length; }) && ST.every(c => of(c).every(i => !i.id || i.lim === V0[i.id])), '② 같은 물질이 한 배출구에 두 번 들어가지 않고, 읽힌 값은 모두 그 물질의 값', brief);
    ok(tail.some(i => i.self === 5), '③ 자가측정 표의 넘어간 쪽(5쪽)도 그 배출구의 물질로 읽음', of('#A3').map(i => [i.id, i.self])); }
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`permit_scan: ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.log('ERR ' + String(e && e.stack || e).slice(0, 600)); console.log('permit_scan: 0/1'); process.exit(1); });
