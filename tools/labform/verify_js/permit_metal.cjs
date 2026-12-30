// 허가증 읽기(중금속): 지어낸 허가증 PDF를 만들어 실제로 읽고, 물질마다 제 허가배출기준이 붙는지 봄 (납의 기준이 카드뮴으로 가거나 빠지지 않아야 함)
//   node permit_metal.cjs <성적서발급시스템.html> [--quick] [머리글자]     --quick: 모양마다 몇 건씩 · 머리글자(A~V): 그 모양만
//   읽는 길 둘: 글자가 있는 PDF 그대로 / 스캔 흉내(쪽의 글자·괘선을 글자 인식 결과 꼴로 바꿔 스캔 쪽 읽기로)
//   모양: A 납 이름 열 가지 · B 짧은 이름·기호 · C 산소 괄호 · D 표준산소농도 열 · E 일부만 기준 · F 물질 열 둘 나란히 · G 배출구 여럿 · H 기간 여럿 · I 단위 칸 합침 · J 같은 이름 두 번
//         K 괘선 없는 표 · L 한 칸에 이름·값을 쌓음 · M 두 줄 이름 사이의 「납」 · N 분류 칸 · O 좁은 열 · P 머리글이 두 칸에 걸침 · Q 연번 열 · R 쪽 넘김 · S 스캔 글자 틀림
//         T 나란한 물질 열 + 배출구·기간 · U 가로선 없는 줄(기준 글자가 위아래로 어긋남·납만 기준) · V 비슷한 이름
//   「드문 모양」(△)은 아직 읽지 못하는 모양: 틀린 물질에 붙지만 않으면 통과로 세지 않고 따로 적음
const { chromium } = require('playwright'), path = require('path'), { pathToFileURL } = require('url');
/* ---------- 지어낸 허가증(중금속) 모양 모음. 값·사업장은 모두 지어낸 것 (가람산업(주) · 오설록) ---------- */
const CSS = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 30px;table-layout:fixed}th,td{border:1px solid #000;padding:6px;text-align:center}p{margin:6px 0}.nb td,.nb th{border:0}</style>';
const cell = (x, tag) => x === null ? '' : typeof x === 'object' ? `<${tag}${x.n ? ` rowspan="${x.n}"` : ''}${x.c ? ` colspan="${x.c}"` : ''}>${x.t}</${tag}>` : `<${tag}>${x}</${tag}>`;
const T = (h, rows, cls) => `<table${cls ? ` class="${cls}"` : ''}>${(Array.isArray(h[0]) ? h : [h]).map(hr => `<tr>${hr.map(x => cell(x, 'th')).join('')}</tr>`).join('')}${rows.map(r => `<tr>${r.map(x => cell(x, 'td')).join('')}</tr>`).join('')}</table>`;
const cover = site => `<h2>배출시설등 설치·운영 허가 검토 결과서</h2><table><tr><td>상호(사업장명)</td><td>${site}</td><td>대표자</td><td>오설록</td></tr></table><p>일반 사항을 적은 쪽</p><div style="page-break-after:always"></div>`;
const V = { dust: '15(12)', cu: '0.5(12)', pb: '0.016(12)', zn: '1.2(12)', cr: '0.03(12)', ni: '0.04(12)', cd: '0.002(12)', be: '0.07(12)', hg: '0.0005(12)', as: '0.25(12)', so2: '30(12)', nox: '70(12)', hcl: '12(12)' };
const NM = { dust: '먼지', cu: '구리화합물', pb: '납화합물', zn: '아연화합물', cr: '크로뮴화합물', ni: '니켈 및 그 화합물', cd: '카드뮴화합물', be: '베릴륨화합물', hg: '수은화합물', as: '비소화합물', so2: '황산화물', nox: '질소산화물', hcl: '염화수소' };
const U = id => /so2|nox|hcl|^as$/.test(id) ? 'ppm' : '㎎/S㎥';
const PB = ['납', '납화합물', '납 및 그 화합물', '납(Pb)', 'Pb', '납화합물(Pb로서)', '납 화합물<br>(Pb로서)', '납 및 그<br>화합물', '납(Pb) 및 그 화합물', '납<br>(Pb)'];
const SHORT = { cu: '구리', pb: '납', zn: '아연', cr: '크롬', ni: '니켈', cd: '카드뮴', be: '베릴륨', hg: '수은', as: '비소' };
const SYM = { cu: '구리(Cu)', pb: '납(Pb)', zn: '아연(Zn)', cr: '크롬(Cr)', ni: '니켈(Ni)', cd: '카드뮴(Cd)', be: '베릴륨(Be)', hg: '수은(Hg)', as: '비소(As)' };
const ONLY = { cu: 'Cu', pb: 'Pb', zn: 'Zn', cr: 'Cr', ni: 'Ni', cd: 'Cd', be: 'Be', hg: 'Hg', as: 'As' };
const ORD = [['cu', 'pb', 'zn', 'cr', 'ni', 'cd', 'be'], ['pb', 'cd', 'be'], ['cd', 'pb', 'be'], ['be', 'cd', 'pb'], ['dust', 'pb', 'cd'], ['cd', 'be', 'pb', 'cu'], ['zn', 'ni', 'pb', 'cd', 'cr', 'be', 'cu'], ['dust', 'so2', 'nox', 'pb', 'cd', 'be', 'hg', 'as'], ['pb'], ['pb', 'cd']];
const C = [];
// rows: [id, name, unit, value] · 표 하나(배출구 여럿)
const lim = (stacks, rowsOf, o = {}) => `<h3>3. 허가배출기준</h3>` + (o.pre || '') + T(o.head || ['배출구', '오염물질', '단위', '허가배출기준', '비고'], stacks.flatMap(c => { const R = rowsOf(c); return R.map((x, i) => [i ? null : { t: c, n: R.length }, ...(o.row ? o.row(x, i, R) : [x[1], x[2], x[3], ''])]); }), o.cls);
const add = (id, name, html, want, x) => C.push({ id, name, html: CSS + cover('가람산업(주)') + html, want, ...(x || {}) });
const W = (stacks, rowsOf) => Object.fromEntries(stacks.map(c => [c, Object.fromEntries(rowsOf(c).map(x => [x[0], x[4] || [x[3]]]))]));
const std = (ids, nm) => ids.map(id => [id, (nm && nm(id)) || NM[id], U(id), V[id]]);
let n = 0; const id = p => p + String(++n).padStart(3, '0');
// A. 이름 모양 × 순서
for (const pb of PB) for (const o of [ORD[1], ORD[2], ORD[0], ORD[8]]) { const R = () => std(o, i => i === 'pb' ? pb : null); add(id('A'), `납 이름 「${pb.replace(/<br>/g, '⏎')}」 · ${o.join(' ')}`, lim(['#A1'], R), W(['#A1'], R)); }
for (const [k, tab] of [['짧은 이름', SHORT], ['이름(기호)', SYM], ['기호만', ONLY]]) for (const o of ORD) { const R = () => std(o, i => tab[i]); add(id('B'), `${k} · ${o.join(' ')}`, lim(['#A1'], R), W(['#A1'], R)); }
// C. 산소 괄호 모양
for (const [k, f] of [['0.016 (12)', v => v.replace('(', ' (')], ['0.016(12%)', v => v.replace(')', '%)')], ['괄호 앞 줄바꿈', v => v.replace('(', '<br>(')], ['0.016( 12 )', v => v.replace('(', '( ').replace(')', ' )')], ['O2 12%', v => v.replace(/\((\d+)\)/, '<br>(O2 $1%)')]])
  for (const o of [ORD[0], ORD[1], ORD[3]]) { const R = () => std(o).map(x => [x[0], x[1], x[2], f(x[3]), [x[3]]]); add(id('C'), `산소 「${k}」 · ${o.join(' ')}`, lim(['#A1'], R), W(['#A1'], R)); }
// D. 표준산소농도 열이 따로
for (const o of [ORD[0], ORD[1]]) { const R = () => std(o).map(x => [x[0], x[1], x[2], x[3].replace(/\(.*/, ''), [x[3].replace(/\(.*/, '')]]); add(id('D'), `표준산소농도 열 따로 · ${o.join(' ')}`, lim(['#A1'], R, { head: ['배출구', '오염물질', '단위', '허가배출기준', '표준산소농도(%)'], row: x => [x[1], x[2], x[3], '12'] }), W(['#A1'], R), { soft: 1 }); }
// E. 일부만 기준(납만 / 납 없음 / 「-」)
for (const [k, has] of [['납만 기준', i => i === 'pb'], ['납 「-」', i => i !== 'pb'], ['카드뮴·베릴륨 「-」', i => !/cd|be/.test(i)], ['카드뮴만 기준', i => i === 'cd']])
  for (const blank of ['-', '']) for (const o of [ORD[1], ORD[2], ORD[0]]) { const R = () => std(o).map(x => has(x[0]) ? x : [x[0], x[1], x[2], blank, [blank]]); add(id('E'), `${k} (빈 칸 「${blank}」) · ${o.join(' ')}`, lim(['#A1'], R), W(['#A1'], R)); }
// F. 두 물질 열이 나란히 (물질|단위|기준|물질|단위|기준)
for (const o of [ORD[0], ORD[1], ORD[5], ORD[6], ORD[7], ORD[9]]) for (const unit of [1, 0]) { const R = std(o), h = Math.ceil(R.length / 2), L = R.slice(0, h), Rt = R.slice(h);
  const rows = L.map((x, i) => { const y = Rt[i]; return [i ? null : { t: '#A1', n: h }, x[1], ...(unit ? [x[2]] : []), x[3], y ? y[1] : '', ...(unit ? [y ? y[2] : ''] : []), y ? y[3] : '']; });
  add(id('F'), `두 물질 열 나란히${unit ? '' : ' (단위 열 없음, 머리글에 단위)'} · ${o.join(' ')}`, `<h3>3. 허가배출기준</h3>${unit ? '' : '<p>(단위 : ㎎/S㎥)</p>'}` + T(['배출구', '오염물질', ...(unit ? ['단위'] : []), '허가배출기준', '오염물질', ...(unit ? ['단위'] : []), '허가배출기준'], rows), W(['#A1'], () => R), unit ? {} : { soft: 1 }); }
// G. 여러 배출구 (배출구마다 다른 물질·값)
{ const sets = { '#A1': ['dust', 'pb', 'cd'], '#A2': ['cd', 'be'], '#A3': ['pb', 'be', 'cu'], '#A4': ['cu', 'zn', 'cd'] }, mul = { '#A1': 1, '#A2': 2, '#A3': 3, '#A4': 4 };
  const R = c => std(sets[c]).map(x => [x[0], x[1], x[2], x[3].replace(/^[\d.]+/, v => String(+(v * mul[c]).toFixed(6)))]);
  add(id('G'), '배출구 넷, 물질·값이 서로 다름', lim(Object.keys(sets), R), W(Object.keys(sets), R));
  add(id('G'), '배출구 넷, 짧은 이름', lim(Object.keys(sets), c => R(c).map(x => [x[0], SHORT[x[0]] || x[1], x[2], x[3]])), W(Object.keys(sets), R));
  add(id('G'), '배출구 넷, 배출구마다 표 따로', Object.keys(sets).map(c => lim([c], R)).join(''), W(Object.keys(sets), R)); }
// H. 기간 여럿 (한 기간에만 기준)
{ const P3 = ['~’26.8', '’26.8~’28.7', '’28.7~'];
  for (const o of [ORD[0], ORD[1], ORD[2]]) for (const [k, f] of [['모두 있음', (i, v) => [v, v.replace(/^[\d.]+/, x => String(+(x * 0.5).toFixed(6))), v.replace(/^[\d.]+/, x => String(+(x * 0.25).toFixed(6)))]], ['납은 마지막 기간만', (i, v) => i === 'pb' ? ['-', '-', v] : [v, v, v]], ['납은 첫 기간만, 카드뮴은 마지막만', (i, v) => i === 'pb' ? [v, '-', '-'] : i === 'cd' ? ['-', '-', v] : [v, v, v]], ['납 빈칸 둘', (i, v) => i === 'pb' ? ['', '', v] : i === 'be' ? [v, '', ''] : [v, v, v]]]) {
    const R = () => std(o).map(x => [x[0], x[1], x[2], null, f(x[0], x[3])]);
    add(id('H'), `기간 셋 · ${k} · ${o.join(' ')}`, lim(['#A1'], R, { head: [[{ t: '배출구', n: 2 }, { t: '오염물질', n: 2 }, { t: '단위', n: 2 }, { t: '허가배출기준', c: 3 }, { t: '비고', n: 2 }], P3], row: x => [x[1], x[2], ...x[4], ''] }), W(['#A1'], R)); } }
// I. 단위 칸 합침 · 기준 칸 합침
for (const o of [ORD[0], ORD[1], ORD[2]]) { const R = () => std(o); add(id('I'), `단위 칸을 세로로 합침 · ${o.join(' ')}`, lim(['#A1'], R, { row: (x, i, A) => [x[1], i ? null : { t: x[2], n: A.length }, x[3], ''] }), W(['#A1'], R)); }
// J. 같은 이름 두 번 · 이름이 다른 이름을 품음
{ const R = () => [['pb', '납화합물', '㎎/S㎥', '0.016(12)'], ['cd', '카드뮴화합물', '㎎/S㎥', '0.002(12)'], ['pb', '납화합물', '㎎/S㎥', '0.016(12)'], ['be', '베릴륨화합물', '㎎/S㎥', '0.07(12)']]; add(id('J'), '납 두 번(같은 값)', lim(['#A1'], R), W(['#A1'], R));
  const R2 = () => [['cr', '크롬화합물', '㎎/S㎥', '0.03(12)'], ['pb', '납', '㎎/S㎥', '0.016(12)'], ['cd', '카드뮴', '㎎/S㎥', '0.002(12)'], ['hg', '수은', '㎎/S㎥', '0.0005(12)'], ['as', '비소', 'ppm', '0.25(12)']]; add(id('J'), '크롬·납·카드뮴·수은·비소', lim(['#A1'], R2), W(['#A1'], R2)); }
// K. 괘선 없는 표
for (const o of [ORD[0], ORD[1], ORD[2]]) { const R = () => std(o); add(id('K'), `괘선 없는 표 · ${o.join(' ')}`, lim(['#A1'], R, { cls: 'nb' }), W(['#A1'], R), { soft: 1 }); }
// L. 한 칸에 이름 여럿·값 여럿 (줄바꿈으로 쌓음)
for (const o of [ORD[1], ORD[2], ORD[0]]) { const R = std(o); add(id('L'), `한 칸에 이름·값을 줄바꿈으로 쌓음 · ${o.join(' ')}`, `<h3>3. 허가배출기준</h3>` + T(['배출구', '오염물질', '단위', '허가배출기준', '비고'], [['#A1', R.map(x => x[1]).join('<br>'), R.map(x => x[2]).join('<br>'), R.map(x => x[3]).join('<br>'), '']]), W(['#A1'], () => R)); }
// M. 이름 칸 높이가 다름(긴 이름이 두 줄) + 납 한 글자
for (const o of [['ni', 'pb', 'cd', 'be'], ['pb', 'ni', 'cd'], ['cd', 'ni', 'pb', 'be']]) { const R = () => std(o, i => i === 'pb' ? '납' : i === 'ni' ? '니켈 및<br>그 화합물' : i === 'cd' ? '카드뮴 및 그 화합물<br>(Cd로서)' : null); add(id('M'), `두 줄 이름 사이의 「납」 · ${o.join(' ')}`, lim(['#A1'], R), W(['#A1'], R)); }
// N. 분류 칸(입자상/가스상·특정대기유해물질)이 앞에 있음
for (const o of [ORD[0], ORD[1]]) { const R = () => std(o); add(id('N'), `분류 칸이 물질 앞 · ${o.join(' ')}`, lim(['#A1'], R, { head: ['배출구', '구분', '오염물질', '단위', '허가배출기준', '비고'], row: (x, i, A) => [i ? null : { t: '특정대기<br>유해물질', n: A.length }, x[1], x[2], x[3], ''] }), W(['#A1'], R)); }
// O. 좁은 열(글자가 접힘)
for (const o of [ORD[0], ORD[7]]) { const R = () => std(o, i => i === 'pb' ? '납 및 그 화합물' : null); add(id('O'), `좁은 물질 열 · ${o.join(' ')}`, '<style>.w col:nth-child(2){width:62px}.w col:nth-child(4){width:58px}</style>' + lim(['#A1'], R).replace('<table>', '<table class="w"><colgroup><col><col><col><col><col></colgroup>'), W(['#A1'], R)); }
// P. 머리글 「오염물질」이 두 칸에 걸침 ([구분|이름] · [이름|기호])
for (const o of [ORD[0], ORD[1], ORD[2]]) { const R = () => std(o, i => SHORT[i] || null);
  add(id('P'), `머리글이 [구분|이름] 두 칸에 걸침 · ${o.join(' ')}`, lim(['#A1'], R, { head: ['배출구', { t: '오염물질', c: 2 }, '단위', '허가배출기준', '비고'], row: (x, i, A) => [i ? null : { t: '입자상', n: A.length }, x[1], x[2], x[3], ''] }), W(['#A1'], R), { soft: 1 });
  add(id('P'), `머리글이 [이름|기호] 두 칸에 걸침 · ${o.join(' ')}`, lim(['#A1'], R, { head: ['배출구', { t: '오염물질', c: 2 }, '단위', '허가배출기준', '비고'], row: x => [x[1], ONLY[x[0]] || '-', x[2], x[3], ''] }), W(['#A1'], R), { soft: 1 }); }
// Q. 연번 열
for (const o of [ORD[0], ORD[1]]) { const R = () => std(o); add(id('Q'), `연번 열 · ${o.join(' ')}`, lim(['#A1'], R, { head: ['배출구', '연번', '오염물질', '단위', '허가배출기준', '비고'], row: (x, i) => [String(i + 1), x[1], x[2], x[3], ''] }), W(['#A1'], R)); }
// R. 표가 쪽을 넘어감 (머리글 되풀이 / 되풀이 없음)
for (const rep of [1, 0]) for (const o of [ORD[0], ORD[2]]) { const R = () => std(o); const h = lim(['#A1'], R, { row: (x, i) => [x[1], x[2], x[3], ''] });
  const cut = Math.ceil(o.length / 2); let k = 0; const html = (rep ? h.replace('<table>', '<table><thead>').replace('</tr><tr>', '</tr></thead><tr>') : h).replace(/<tr>/g, m => (++k === cut + 2 ? '<tr style="break-before:page">' : m));
  add(id('R'), `표가 쪽을 넘어감 (${rep ? '머리글 되풀이' : '머리글 없이 이어짐'}) · ${o.join(' ')}`, html, W(['#A1'], R), rep ? {} : { soft: 1 }); }
// S. 스캔 글자가 틀린 이름 (스캔 읽기에서만 맞춤)
for (const [bad, o] of [['남', ORD[1]], ['낭', ORD[2]], ['날', ORD[0]], ['남화합물', ORD[1]], ['납화함물', ORD[2]]]) { const R = () => std(o, i => i === 'pb' ? bad : null); const w = W(['#A1'], R), wt = JSON.parse(JSON.stringify(w)); if (bad.length === 1 || 1) delete wt['#A1'].pb;
  add(id('S'), `스캔 글자 「${bad}」 · ${o.join(' ')}`, lim(['#A1'], R), w, { wantText: wt, textNoPb: 1 }); }
// T. 두 물질 열 나란히 + 배출구 여럿(배출구 칸은 첫 줄에만, 합치지 않음) · 묶음 셋 · 기간 둘
{ const sets = { '#A1': ['pb', 'cd', 'be', 'cu'], '#A2': ['cd', 'pb', 'zn', 'ni'] }, mul = { '#A1': 1, '#A2': 3 }, R = c => std(sets[c]).map(x => [x[0], x[1], x[2], x[3].replace(/^[\d.]+/, v => String(+(v * mul[c]).toFixed(6)))]);
  for (const merge of [1, 0]) add(id('T'), `두 물질 열 나란히 · 배출구 둘 (${merge ? '배출구 칸 합침' : '배출구 칸 첫 줄에만'})`, '<h3>3. 허가배출기준</h3>' + T(['배출구', '오염물질', '단위', '허가배출기준', '오염물질', '단위', '허가배출기준'], Object.keys(sets).flatMap(c => { const A = R(c); return [0, 1].map(i => [merge ? (i ? null : { t: c, n: 2 }) : (i ? '' : c), A[i][1], A[i][2], A[i][3], A[i + 2][1], A[i + 2][2], A[i + 2][3]]); })), W(Object.keys(sets), R));
  const A = std(['cd', 'pb', 'be', 'cu', 'zn', 'ni']); add(id('T'), '물질 열 셋 나란히 · cd pb be / cu zn ni', '<h3>3. 허가배출기준</h3>' + T(['배출구', '오염물질', '단위', '허가배출기준', '오염물질', '단위', '허가배출기준', '오염물질', '단위', '허가배출기준'], [0, 1].map(i => [i ? null : { t: '#A1', n: 2 }, ...[0, 2, 4].flatMap(j => [A[i + j][1], A[i + j][2], A[i + j][3]])])), W(['#A1'], () => A));
  const B = std(['cd', 'pb', 'be', 'cu']).map(x => [x[0], x[1], x[2], null, [x[3], x[3].replace(/^[\d.]+/, v => String(+(v / 2).toFixed(6)))]]); B[1][4][0] = '-';
  add(id('T'), '두 물질 열 나란히 · 기간 둘 (납은 둘째 기간만)', '<h3>3. 허가배출기준</h3>' + T([['배출구', ...[0, 1].flatMap(() => [{ t: '오염물질', n: 2 }, { t: '단위', n: 2 }, { t: '허가배출기준', c: 2 }])].map((x, i) => i ? x : { t: x, n: 2 }), ['~’26.8', '’26.8~', '~’26.8', '’26.8~']], [0, 1].map(i => [i ? null : { t: '#A1', n: 2 }, ...[0, 2].flatMap(j => [B[i + j][1], B[i + j][2], ...B[i + j][4]])])), W(['#A1'], () => B));
  const D = std(['cd', 'pb', 'be']); add(id('T'), '두 물질 열 나란히 · 왼쪽 카드뮴 「-」, 오른쪽 납 (오른쪽 칸 하나 빔)', '<h3>3. 허가배출기준</h3>' + T(['배출구', '오염물질', '단위', '허가배출기준', '오염물질', '단위', '허가배출기준'], [[{ t: '#A1', n: 2 }, D[0][1], D[0][2], '-', D[1][1], D[1][2], D[1][3]], [null, D[2][1], D[2][2], '-', '', '', '']]), { '#A1': { cd: ['-'], pb: [V.pb], be: ['-'] } }); }
// V. 이름이 서로 비슷하거나 품는 물질
{ const X = [['hcl', '염화수소', 'ppm', '12'], ['h2s', '황화수소', 'ppm', '5'], ['hcn', '시안화수소', 'ppm', '3'], ['cs2', '이황화탄소', 'ppm', '8'], ['dmds', '이황화메틸', 'ppb', '9'], ['hg', '수은 및 그 화합물', '㎎/S㎥', '0.0005'], ['as', '비소 및 그 화합물', 'ppm', '0.25'], ['pb', '납 및 그 화합물', '㎎/S㎥', '0.016(12)'], ['cd', '카드뮴 및 그 화합물', '㎎/S㎥', '0.002(12)'], ['cr', '크롬 및 그 화합물', '㎎/S㎥', '0.03'], ['ni', '니켈 및 그 화합물', '㎎/S㎥', '0.04'], ['be', '베릴륨 및 그 화합물', '㎎/S㎥', '0.07']];
  add(id('V'), '비슷한 이름 열두 물질', lim(['#A1'], () => X), W(['#A1'], () => X)); add(id('V'), '비슷한 이름 열두 물질 (거꾸로)', lim(['#A1'], () => X.slice().reverse()), W(['#A1'], () => X));
  add(id('V'), '비슷한 이름 열두 물질 (좁은 물질 열)', '<style>.w2 col:nth-child(2){width:52px}</style>' + lim(['#A1'], () => X).replace('<table>', '<table class="w2"><colgroup><col><col><col><col><col></colgroup>'), W(['#A1'], () => X)); }
// L2. 한 칸에 짧은 이름을 쌓음 (기준도 같은 줄 수) · 줄 수가 안 맞으면 아무 물질에도 붙이지 않음
for (const o of [ORD[1], ORD[2], ['pb', 'cd']]) { const R = std(o, i => SHORT[i]);
  add(id('L'), `한 칸에 짧은 이름·값을 쌓음 · ${o.join(' ')}`, `<h3>3. 허가배출기준</h3>` + T(['배출구', '오염물질', '단위', '허가배출기준', '비고'], [['#A1', '먼지', '㎎/S㎥', '15(12)', ''], ['#A2', R.map(x => x[1]).join('<br>'), '㎎/S㎥', R.map(x => x[3]).join('<br>'), '']]), { '#A1': { dust: ['15(12)'] }, ...W(['#A2'], () => R) });
  add(id('L'), `한 칸에 짧은 이름 여럿, 기준은 가운데 하나 (줄 사이면 안 붙임, 가운데 줄이면 확인 표시) · ${o.join(' ')}`, `<h3>3. 허가배출기준</h3>` + T(['배출구', '오염물질', '단위', '허가배출기준', '비고'], [['#A1', '먼지', '㎎/S㎥', '15(12)', ''], [{ t: '#A2', n: 2 }, R.map(x => x[1]).join('<br>'), '㎎/S㎥', '0.016(12)', ''], [null, '아연', '㎎/S㎥', '1.2', '']]), { '#A1': { dust: ['15(12)'] }, '#A2': { zn: ['1.2'], ...(o.length % 2 ? { [o[1]]: ['0.016(12)'] } : {}) } }, o.length % 2 ? { check: ['#A2', o[1]] } : {}); }
// U. 줄 사이 가로선이 없는 스캔 표(한 칸에 여러 줄) · 기준 글자가 이름·단위보다 조금 위/아래에 찍힘 · 일부 물질만 기준
for (const o of [['pb', 'cd', 'be'], ['cd', 'pb', 'be'], ['cu', 'pb', 'cd', 'be'], ['be', 'cd', 'pb']]) for (const dy of [-4, -2, 0, 2, 4, 6]) for (const only of [null, 'pb']) { if (only && dy % 4) continue;
  const R = std(o, i => SHORT[i]).map(x => only && x[0] !== only ? [x[0], x[1], x[2], '', ['']] : x), col = (a, d) => `<div style="position:relative;height:${a.length * 18}px">${a.map((t, i) => `<div style="position:absolute;left:0;right:0;top:${i * 18 + (d || 0)}px;line-height:18px">${t}</div>`).join('')}</div>`;
  add(id('U'), `가로선 없는 줄 · 기준 글자 ${dy >= 0 ? '+' : ''}${dy}px${only ? ' · 납만 기준' : ''} · ${o.join(' ')}`, `<h3>3. 허가배출기준</h3>` + T(['배출구', '오염물질', '단위', '허가배출기준', '비고'], [['#A1', '먼지', '㎎/S㎥', '15(12)', ''], ['#A2', col(R.map(x => x[1])), col(R.map(x => x[2])), col(R.map(x => x[3]), dy), '']]), { '#A1': { dust: ['15(12)'] }, ...W(['#A2'], () => R) }); }

/* ---------- 읽고 견줌 ---------- */
const ARG = process.argv.slice(3), QUICK = ARG.includes('--quick'), PICK = ARG.find(a => /^[A-Z]\d*$/.test(a));
const normV = v => String(v || '').replace(/\s+/g, '').replace(/^-$/, '');
let pass = 0, fail = 0, sp = 0, sf = 0; const ok = (c, l, x) => { c ? pass++ : fail++; if (!c || process.env.SHOW) console.log(`  ${c ? 'OK ' : '✕'} ${l}${c || x === undefined ? '' : '\n      ' + [].concat(x).slice(0, 6).join('\n      ')}`); };
(async () => { const b = await chromium.launch(), q = await b.newPage(), p = await b.newPage(), errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#reports'); await p.waitForFunction(() => window.SGS && window.__sgsTest && window.pdfjsLib, null, { timeout: 60000 });
  // ① 이름 맞추기: 「납」은 납으로, 이름 조각·여러 이름이 든 칸은 어느 물질로도 가지 않음
  const NAMES = { '납': 'pb', '납화합물': 'pb', '납 및 그 화합물': 'pb', '납(Pb)': 'pb', 'Pb': 'pb', '납화합물(Pb로서)': 'pb', '납 및 그': 'pb', '카드뮴': 'cd', '카드뮴 및 그 화합물': 'cd', 'Cd': 'cd', '베릴륨': 'be', '베릴륨화합물': 'be', '크롬': 'cr', '크로뮴화합물': 'cr', '니켈 및 그': 'ni',
    '합물': '', '화합': '', '물': '', '그 화합물': '', '및 그 화합물': '', '(Pb로서)': '', '뮴화합물': '', '소화합물': '', '산화물': '', '수소': '', '납 카드뮴': '', '납\n카드뮴\n베릴륨': '', '카드뮴 납': '', '납화합물 카드뮴화합물': '', 'benzene': '' };
  const FUZZY = { '남': 'pb', '낭': 'pb', '남화합물': 'pb', '납화함물': 'pb', '카드륨': 'cd', '베릴룸': 'be', '그 화합물': '', '합물': '', '물': '', '뮴화합물': '', '납 카드뮴': '', '카드뮴 납': '', '곰': '' };
  const nm = await p.evaluate(([a, f]) => { const M = window.__sgsTest.master(), id = m => (m ? m.id : ''); return { a: a.map(n => id(SGS.matchMaster(n, M))), f: f.map(n => id(SGS.matchMasterFuzzy(n, M))) }; }, [Object.keys(NAMES), Object.keys(FUZZY)]);
  if (!PICK) { Object.keys(NAMES).forEach((n, i) => ok(nm.a[i] === NAMES[n], `이름 「${n.replace(/\n/g, '⏎')}」 → ${NAMES[n] || '맞추지 않음'}`, `나옴: ${nm.a[i] || '없음'}`));
    Object.keys(FUZZY).forEach((n, i) => ok(nm.f[i] === FUZZY[n], `스캔 이름 「${n}」 → ${FUZZY[n] || '맞추지 않음'}`, `나옴: ${nm.f[i] || '없음'}`)); }
  // ② 허가증 모양마다: 물질마다 제 기준
  const seen = {}; let nRun = 0;
  for (const c of C) { const L = c.id[0]; seen[L] = (seen[L] || 0) + 1; if (PICK ? !c.id.startsWith(PICK) : (QUICK && (seen[L] - 1) % 4)) continue; nRun++;
    await q.setContent(c.html); const pdf = (await q.pdf({ format: 'A4' })).toString('base64');
    for (const mode of ['text', 'ocr']) {
      const r = await p.evaluate(async ([s, ocr]) => { const u = Uint8Array.from(atob(s), x => x.charCodeAt(0)), M = window.__sgsTest.master(); let m;
        if (ocr) { const d = await pdfjsLib.getDocument({ data: u.slice() }).promise, res = [];
          for (let n = 1; n <= d.numPages; n++) { const g = await SGS.pageGeometry(pdfjsLib, await d.getPage(n)); res.push({ text: SGS.joinLines(g.items), words: g.items.map(i => ({ s: i.s, x: i.x, y: i.y, w: i.w, h: i.h, c: 92 })), rulings: { W: g.W, H: g.H, hs: g.hs, vs: g.vs } }); }
          m = SGS.parsePermitFromOcr(res, M); }
        else m = await SGS.parsePermitPdf(pdfjsLib, u.slice(), M, () => {}, {});
        return { st: m.stacks.map(st => ({ code: st.code, items: st.items.map(i => ({ id: i.masterId, name: i.name, raw: i.rawName, limits: i.limits, chk: i.needsCheck })) })) }; }, [pdf, mode === 'ocr']).catch(e => ({ err: String(e).slice(0, 300) }));
      const miss = [], wrong = [], WANT = mode === 'text' && c.wantText ? c.wantText : c.want;   // miss: 못 읽음 · wrong: 다른 값이 붙음
      if (r.err) wrong.push(r.err); else {
        for (const code of Object.keys(WANT)) { const st = r.st.find(s => s.code === code); if (!st) { miss.push(`${code} 없음 (읽은 배출구: ${r.st.map(s => s.code).join(' ') || '없음'})`); continue; }
          for (const [mid, lim] of Object.entries(WANT[code])) { const its = st.items.filter(i => i.id === mid);
            if (!its.length) { if (lim.some(v => normV(v))) miss.push(`${code} ${mid} 없음 (나와야 ${lim.join('|')})`); continue; }
            const got = its[0].limits.map(normV).join('|'), want = lim.map(normV).join('|'); if (got !== want) (got.replace(/\|/g, '') ? wrong : miss).push(`${code} ${mid} 「${got}」 ≠ 「${want}」 (읽은 이름 ${String(its[0].raw).replace(/\n/g, '⏎')})`); }
          for (const i of st.items) if (!(i.id in WANT[code]) && i.limits.some(v => normV(v))) wrong.push(`${code} 뜻밖의 ${i.id || i.name} 「${i.limits.join('|')}」`); }
        for (const s of r.st) if (!(s.code in WANT) && s.items.some(i => i.limits.some(v => normV(v)))) wrong.push(`뜻밖의 배출구 ${s.code}: ${s.items.map(i => i.id + '=' + i.limits.join('|')).join(' ')}`); }
      if (c.check && !r.err) { const it = ((r.st.find(s => s.code === c.check[0]) || {}).items || []).find(i => i.id === c.check[1]); if (it && !it.chk) wrong.push(`${c.check.join(' ')} 확인 표시 없음`); }
      const label = `${c.id} [${mode === 'ocr' ? '스캔' : '글자'}] ${c.name}`;
      if (c.soft && !wrong.length) { miss.length ? sf++ : sp++; if (miss.length && process.env.SHOW) console.log(`  △ ${label}\n      ${miss.slice(0, 3).join('\n      ')}`); }
      else ok(!miss.length && !wrong.length, label, wrong.concat(miss)); } }
  ok(nRun > 0, '읽은 허가증이 한 건 이상'); ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`허가증 ${nRun}건${QUICK ? ' (빠른 묶음)' : ''} · 드문 모양(아직 못 읽음, 틀린 값은 안 붙음) ${sf}건 / 읽음 ${sp}건`);
  console.log(`permit_metal: ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.log('ERR ' + String(e && e.stack || e).slice(0, 600)); console.log('permit_metal: 0/1'); process.exit(1); });
