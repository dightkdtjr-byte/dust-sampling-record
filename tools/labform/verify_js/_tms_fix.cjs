// 합성 허가증 견본 (TMS 읽기 시험용). 사업장·값은 모두 지어낸 것 (가람산업(주) · (주)가나다 · 견본산업(주))
//   node fixtures.cjs <폴더>   → 견본 PDF를 폴더에 씀 (눈으로 볼 때)
// 한 건: { id, kind: 'P'(TMS가 적힌 허가증) | 'N'(TMS가 아닌 허가증), name, pages: [쪽 HTML…], want: { '#A1': ['dust', …] }, land: 가로 쪽, ocr: 스캔 글자 흉내 }
const SUB = [['먼지', '㎎/S㎥', '15(12)', 'dust'], ['황산화물', 'ppm', '30(12)', 'so2'], ['질소산화물', 'ppm', '70(12)', 'nox'], ['염화수소', 'ppm', '12(12)', 'hcl'], ['일산화탄소', 'ppm', '50(12)', 'co'], ['황화수소', 'ppm', '5', 'h2s'], ['총탄화수소', 'ppm', '40', 'thc']];
const N = SUB.map(x => x[0]);
const cell = (x, tag) => x === null ? '' : typeof x === 'object' ? `<${tag}${x.n ? ` rowspan="${x.n}"` : ''}${x.c ? ` colspan="${x.c}"` : ''}>${x.t}</${tag}>` : `<${tag}>${x}</${tag}>`;
const T = (h, rows) => `<table><tr>${h.map(x => cell(x, 'th')).join('')}</tr>${rows.map(r => `<tr>${r.map(x => cell(x, 'td')).join('')}</tr>`).join('')}</table>`;
const CSS = '<meta charset="utf-8"><style>body{font:12px "Noto Sans CJK KR",sans-serif}table{border-collapse:collapse;width:100%;margin:10px 0 30px;table-layout:fixed}th,td{border:1px solid #000;padding:6px;text-align:center}p{margin:6px 0}</style>';
// 허가배출기준 표: stacks = ['#A1', …] · o.cell(code) 배출구 칸 글 · o.head 배출구 머리글 · o.note(name, code) 비고 · o.sub 물질 줄
const limit = (stacks, o = {}) => { const S = o.sub || SUB, extra = o.extraHead ? [o.extraHead] : [];
  return `<h3>${o.title || '3. 허가배출기준'}</h3>` + T([o.head || '배출구', ...extra, '오염물질', '단위', '허가배출기준', '비고'], stacks.flatMap(c => S.map((x, i) => [i ? null : { t: o.cell ? o.cell(c) : c, n: S.length }, ...(o.extraHead ? [i ? null : { t: o.extra(c), n: S.length }] : []), x[0], x[1], x[2], o.note ? o.note(x[0], c) : '']))); };
// 자가측정 표: o.freq(name, code) · o.note(name, code) · o.cell(code) · o.heads [배출구, 항목, 주기, 비고] · o.sub
const self = (stacks, o = {}) => { const S = o.sub || SUB, H = o.heads || ['배출구', '측정항목', '측정주기', '비고'];
  return (o.title === '' ? '' : `<h3>${o.title || '7. 자가측정'}</h3>`) + T(H, stacks.flatMap(c => S.map((x, i) => [i ? null : { t: o.cell ? o.cell(c) : c, n: S.length }, x[0], o.freq ? o.freq(x[0], c) : '1회/분기', o.note ? o.note(x[0], c) : '']))); };
const cover = site => `<h2>배출시설등 설치·운영 허가 검토 결과서</h2><table><tr><td>상호(사업장명)</td><td>${site}</td><td>대표자</td><td>오설록</td></tr></table><p>일반 사항을 적은 쪽</p>`;
const Q = '1회/분기', D3 = n => /먼지|황산|질소/.test(n), D2 = n => /먼지|질소/.test(n);
const pg = (...h) => h.join('');
const C = [];
const P = (id, name, pages, want, x) => C.push({ id, kind: 'P', name, pages, want, ...(x || {}) });
const NEG = (id, name, pages, x) => C.push({ id, kind: 'N', name, pages, want: {}, ...(x || {}) });

/* ---------- TMS가 적힌 허가증 ---------- */
P('P01', '측정주기 칸 「TMS」', [cover('가람산업(주)'), limit(['#A1']), self(['#A1'], { freq: n => D2(n) ? 'TMS' : Q })], { '#A1': ['dust', 'nox'] });
P('P02', '측정주기 칸 「연속(TMS)」·「상시(TMS)」', [cover('가람산업(주)'), limit(['#A1']), self(['#A1'], { freq: n => n === '먼지' ? '연속(TMS)' : n === '질소산화물' ? '상시(TMS)' : Q })], { '#A1': ['dust', 'nox'] });
P('P03', '주기 「연속」 + 측정방법 칸 「굴뚝자동측정기기」', [cover('가람산업(주)'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '측정방법', '비고'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], D3(x[0]) ? '연속' : Q, D3(x[0]) ? '굴뚝 자동측정기기' : '대기오염공정시험기준', '']))], { '#A1': ['dust', 'so2', 'nox'] });
P('P04', '세 물질에 걸쳐 합친 「TMS」 칸', [cover('가람산업(주)'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], i === 0 ? { t: 'TMS', n: 3 } : i < 3 ? null : Q, '']))], { '#A1': ['dust', 'so2', 'nox'] });
P('P05', '한 칸에 「먼지, SOx, NOx」 (쉼표·영문)', [cover('(주)가나다'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], [[{ t: '#A1', n: 3 }, '먼지, SOx, NOx', 'TMS', ''], [null, 'HCl, CO', Q, ''], [null, '황화수소, THC', '1회/반기', '']])], { '#A1': ['dust', 'so2', 'nox'] });
P('P06', '한 칸에 「먼지/SOx/NOx」·「HCl·CO」 (빗금·가운뎃점)', [cover('(주)가나다'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], [[{ t: '#A1', n: 3 }, '먼지/SOx/NOx', 'TMS', ''], [null, 'HCl·CO', '굴뚝자동측정기기(TMS)', ''], [null, '황화수소', Q, '']])], { '#A1': ['dust', 'so2', 'nox', 'hcl', 'co'] });
P('P07', '자가측정 표의 물질 이름이 영문 (Dust·SOx·NOx)', [cover('(주)가나다'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], [['Dust', 'TMS'], ['SOx', 'TMS'], ['NOx', 'TMS'], ['HCl', Q], ['CO', Q], ['H2S', Q]].map((x, i) => [i ? null : { t: '#A1', n: 6 }, x[0], x[1], '']))], { '#A1': ['dust', 'so2', 'nox'] });
P('P08', '배출구 번호 표기가 다름 (#A1 ↔ A-1, #A2 ↔ #A-2)', [cover('(주)가나다'), limit(['#A1', '#A2']), self(['A-1', '#A-2'], { freq: (n, c) => (c === 'A-1' ? D2(n) : n === '먼지') ? 'TMS' : Q })], { '#A1': ['dust', 'nox'], '#A2': ['dust'] });
P('P09', '자가측정 표가 다음 쪽으로 넘어감 (TMS 줄은 뒤쪽, 머리글 없음)', [cover('견본산업(주)'), limit(['#A1', '#A2']), self(['#A1'], { freq: () => Q }), T([{ t: '#A2', n: SUB.length }, '먼지', '상시(TMS)', ''], SUB.slice(1).map(x => [null, x[0], x[0] === '질소산화물' ? '상시(TMS)' : '1회/반기', '']))], { '#A2': ['dust', 'nox'] });
P('P10', '제목이 「배출구별 측정주기」 (자가측정이라는 말이 없는 쪽)', [cover('견본산업(주)'), limit(['#A1']), self(['#A1'], { title: '5. 배출구별 측정항목 및 측정주기', heads: ['측정지점', '측정항목', '측정주기', '비고'], freq: n => D2(n) ? 'TMS' : Q })], { '#A1': ['dust', 'nox'] });
P('P11', '제목 「자가측정」은 앞 쪽 끝에, 표는 다음 쪽', [cover('견본산업(주)'), limit(['#A1']) + '<h3>7. 자가측정</h3><p>가. 대기오염물질</p>', self(['#A1'], { title: '', heads: ['배출구', '오염물질', '측정주기', '비고'], freq: n => D2(n) ? 'TMS' : Q })], { '#A1': ['dust', 'nox'] });
P('P12', '표 아래 주석 「※ #A1 먼지, 질소산화물은 TMS로 측정」', [cover('가람산업(주)'), limit(['#A1', '#A2']), self(['#A1', '#A2'], { freq: () => Q }) + '<p>※ #A1 먼지, 질소산화물은 TMS로 측정</p>'], { '#A1': ['dust', 'nox'] });
P('P13', '허가배출기준 표 비고 「TMS 측정」「TMS 부착」「TMS 대체」「굴뚝자동측정기기로 갈음」', [cover('가람산업(주)'), limit(['#A1'], { note: n => ({ 먼지: 'TMS 측정', 황산화물: 'TMS 부착', 질소산화물: 'TMS 대체', 염화수소: '굴뚝자동측정기기로 갈음' })[n] || '' })], { '#A1': ['dust', 'so2', 'nox', 'hcl'] });
P('P14', '「굴뚝자동측정기기(TMS) 부착 현황」 표 (배출구 → 측정항목), 자가측정 표에는 TMS 글자 없음', [cover('가람산업(주)'), limit(['#A1', '#A2']), self(['#A1', '#A2'], { freq: () => Q }), '<h3>9. 굴뚝자동측정기기(TMS) 부착 현황</h3>' + T(['배출구', '배출시설', '측정항목', '부착일'], [['#A1', '소각시설', '먼지, 황산화물, 질소산화물, 염화수소, 일산화탄소', '2021. 3.'], ['#A2', '보일러', '질소산화물', '2022. 7.']])], { '#A1': ['dust', 'so2', 'nox', 'hcl', 'co'], '#A2': ['nox'] });
P('P15', '주기 「연속측정」 + 허가배출기준 표 배출구 칸 「#A1 (TMS 번호 : 3)」', [cover('(주)가나다'), limit(['#A1', '#A2'], { cell: c => c === '#A1' ? '#A1<br>(TMS 번호 : 3)' : c }), self(['#A1', '#A2'], { freq: (n, c) => c === '#A1' && D3(n) ? '연속측정' : Q })], { '#A1': ['dust', 'so2', 'nox'] });
P('P16', '주기 「연속」 + 표 아래 「※ 연속 : 굴뚝자동측정기기(TMS)에 의한 측정」', [cover('(주)가나다'), limit(['#A1']), self(['#A1'], { freq: n => D2(n) ? '연속' : Q }) + '<p>※ 연속 : 굴뚝자동측정기기(TMS)에 의한 측정</p>'], { '#A1': ['dust', 'nox'] });
P('P17', '자가측정 표에 「TMS 부착여부」 열 (○ / ×)', [cover('(주)가나다'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', 'TMS 부착여부'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], D2(x[0]) ? '상시' : Q, D2(x[0]) ? '○' : '×']))], { '#A1': ['dust', 'nox'] });
P('P18', '글자 꼴이 다름: 「ＴＭＳ」(전각)·「tms」·「T M S」·「굴뚝 TMS」·「굴뚝 자동 측정 기기」', [cover('견본산업(주)'), limit(['#A1']), self(['#A1'], { freq: n => ({ 먼지: 'ＴＭＳ', 황산화물: 'tms', 질소산화물: 'T M S', 염화수소: '굴뚝 TMS', 일산화탄소: '굴뚝 자동 측정 기기' })[n] || Q })], { '#A1': ['dust', 'so2', 'nox', 'hcl', 'co'] });
P('P19', '총탄화수소(THC) 줄에 「TMS」', [cover('견본산업(주)'), limit(['#A1']), self(['#A1'], { freq: n => n === '총탄화수소' || n === '먼지' ? 'TMS' : Q })], { '#A1': ['dust', 'thc'] });
P('P20', '가로로 놓인 자가측정 쪽 + 띄어 쓴 제목 「자 가 측 정」', [cover('견본산업(주)'), limit(['#A1']), self(['#A1'], { title: '7. 자 가 측 정', freq: n => D2(n) ? 'TMS' : Q })], { '#A1': ['dust', 'nox'] }, { land: [3] });
P('P21', '머리글 「배출구(TMS)」 + 칸 「#A1 (#5)」 + 주기 「연속측정」', [cover('가람산업(주)'), limit(['#A1', '#A2'], { head: '배출구<br>(TMS)', cell: c => c === '#A1' ? '#A1<br>(#5)' : c }), self(['#A1', '#A2'], { freq: (n, c) => c === '#A1' && D2(n) ? '연속측정' : Q })], { '#A1': ['dust', 'nox'] });
P('P22', '「TMS NO.」 열에 번호 + 주기 「상시」', [cover('가람산업(주)'), limit(['#A1', '#A2'], { extraHead: 'TMS NO.', extra: c => c === '#A1' ? '2' : '-' }), self(['#A1', '#A2'], { freq: (n, c) => c === '#A1' && D2(n) ? '상시' : Q })], { '#A1': ['dust', 'nox'] });
P('P23', '배출구 칸 「#A1 (TMS : 먼지, NOx)」, 자가측정 쪽 없음', [cover('가람산업(주)'), limit(['#A1', '#A2'], { cell: c => c === '#A1' ? '#A1<br>(TMS : 먼지, NOx)' : c })], { '#A1': ['dust', 'nox'] });
P('P24', '두 배출구에 걸쳐 합친 비고 칸 「먼지·NOx : TMS」', [cover('(주)가나다'), limit(['#A1', '#A2']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], ['#A1', '#A2'].flatMap((c, k) => SUB.map((x, i) => [i ? null : { t: c, n: SUB.length }, x[0], Q, k === 0 && i === 0 ? { t: '먼지·NOx : TMS', n: SUB.length * 2 } : null])))], { '#A1': ['dust', 'nox'], '#A2': ['dust', 'nox'] });
const contPg = (c, f) => T([{ t: c, n: SUB.length }, '먼지', f('먼지'), ''], SUB.slice(1).map(x => [null, x[0], f(x[0]), '']));
P('P25', '자가측정 표가 넷째 쪽 뒤까지 이어짐 (주기 「주 1회」·「월 2회」, 머리글 없음, 끝 쪽에 TMS)', [cover('견본산업(주)'), limit(['#A1', '#A2', '#A3', '#A4', '#A5'], { sub: SUB.slice(0, 4) }), self(['#A1'], { freq: () => Q }), contPg('#A2', n => n === '먼지' ? '주 1회' : '월 2회'), contPg('#A3', n => n === '먼지' ? '주 1회' : '월 2회'), contPg('#A4', n => n === '먼지' ? '주 1회' : '월 2회'), contPg('#A5', n => D2(n) ? 'TMS' : '월 2회')], { '#A5': ['dust', 'nox'] });
P('P26', '「불소화합물」 기준 줄 ↔ 자가측정 「HF」 「TMS」', [cover('견본산업(주)'), limit(['#A1'], { sub: [...SUB.slice(0, 3), ['불소화합물', 'ppm', '2(12)', 'f']] }), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], [['먼지', Q], ['SO2', Q], ['NO2', Q], ['HF', 'TMS']].map((x, i) => [i ? null : { t: '#A1', n: 4 }, x[0], x[1], '']))], { '#A1': ['f'] });
P('P27', '스캔 글자 흉내: 「TM5」「7MS」「T M S」「TMS.」', [limit(['#A1']), self(['#A1'], { freq: n => ({ 먼지: 'TM5', 황산화물: '7MS', 질소산화물: 'T M S', 염화수소: 'TMS.' })[n] || Q })], { '#A1': ['dust', 'so2', 'nox', 'hcl'] }, { ocr: true });
P('P28', '「자가측정」 표 머리글 「측정주기(연속: TMS)」 + 칸 「연속」', [cover('가람산업(주)'), limit(['#A1']), self(['#A1'], { heads: ['배출구', '측정항목', '측정주기<br>(연속 : TMS)', '비고'], freq: n => D2(n) ? '연속' : Q })], { '#A1': ['dust', 'nox'] });

P('P29', '「O2, 유량, 온도」 줄도 TMS (부대항목은 물질이 아님: 황산화물에 붙으면 안 됨)', [cover('가람산업(주)'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], [['먼지', 'TMS'], ['O2', 'TMS'], ['유량, 온도', 'TMS'], ['황산화물', Q], ['일산화탄소', Q], ['CO2', 'TMS']].map((x, i) => [i ? null : { t: '#A1', n: 6 }, x[0], x[1], '']))], { '#A1': ['dust'] });
P('P30', '배출구 TMS 표시 + 「연속측정」: 법정 TMS 물질만 (총탄화수소·황화수소의 「연속」은 붙이지 않음)', [cover('가람산업(주)'), limit(['#A1'], { cell: c => c + '<br>(TMS)' }), self(['#A1'], { freq: n => /먼지|총탄화|황화/.test(n) ? '연속측정' : Q })], { '#A1': ['dust'] });
P('P31', '읽을 쪽에 허가배출기준 쪽(2쪽)만 적음 → 고르지 않은 쪽의 자가측정 표·TMS 부착 현황 표도 TMS는 읽음', [cover('(주)가나다'), limit(['#A1', '#A2']), '<h3>6. 운영 관리</h3><p>일반 사항</p>', self(['#A1', '#A2'], { freq: (n, c) => c === '#A1' && D2(n) ? 'TMS' : Q }), '<h3>9. 굴뚝자동측정기기(TMS) 부착 현황</h3>' + T(['배출구', '배출시설', '측정항목', '부착일'], [['#A2', '보일러', '질소산화물', '2022. 7.']])], { '#A1': ['dust', 'nox'], '#A2': ['nox'] }, { pick: [2], stacks: '#A1×7 #A2×7' });
P('P32', '본문 글 「#A1 배출구에는 굴뚝자동측정기기(TMS)를 부착하여 먼지, 질소산화물을 측정한다」 (표 밖)', [cover('(주)가나다'), limit(['#A1', '#A2']) + '<p>#A1 배출구에는 굴뚝자동측정기기(TMS)를 부착하여 먼지, 질소산화물을 측정한다.</p>'], { '#A1': ['dust', 'nox'] });

P('P33', '주기 「TMS 고장 시 주 1회」(TMS가 있다는 글), 비고 「TMS 부착 계획」인 염화수소는 아님', [cover('견본산업(주)'), limit(['#A1']), self(['#A1'], { freq: n => D2(n) ? 'TMS 고장 시 주 1회' : Q, note: n => /염화/.test(n) ? 'TMS 부착 계획' : '' })], { '#A1': ['dust', 'nox'] });
P('P34', '배출구 전체에 걸쳐 합친 주기 칸 「TMS」: 법정 TMS 물질만 (황화수소·총탄화수소는 아님)', [cover('견본산업(주)'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '비고'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], i ? null : { t: 'TMS', n: SUB.length }, '']))], { '#A1': ['dust', 'so2', 'nox', 'hcl', 'co'] });

P('P35', '측정주기 아래 「TMS」·「수동측정」 두 칸 (TMS 칸에 「연속」, 아닌 줄은 「-」)', [cover('(주)가나다'), limit(['#A1']), '<h3>7. 자가측정</h3><table><tr><th rowspan="2">배출구</th><th rowspan="2">측정항목</th><th colspan="2">측정주기</th></tr><tr><th>TMS</th><th>수동측정</th></tr>' + SUB.map((x, i) => `<tr>${i ? '' : `<td rowspan="${SUB.length}">#A1</td>`}<td>${x[0]}</td><td>${D2(x[0]) ? '연속' : '-'}</td><td>${D2(x[0]) ? '-' : Q}</td></tr>`).join('') + '</table>'], { '#A1': ['dust', 'nox'] });
P('P36', '허가배출기준 표의 「TMS」 열에 ○ (먼지·질소산화물 줄만)', [cover('(주)가나다'), '<h3>3. 허가배출기준</h3>' + T(['배출구', '오염물질', '단위', '허가배출기준', 'TMS'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], x[1], x[2], D2(x[0]) ? '○' : '']))], { '#A1': ['dust', 'nox'] });

P('P37', '자가측정 표의 「TMS NO.」 열에 배출구 전체로 합친 번호 「3」 + 주기 「연속측정」인 먼지·질소산화물', [cover('(주)가나다'), limit(['#A1']), '<h3>7. 자가측정</h3>' + T(['배출구', '측정항목', '측정주기', 'TMS NO.'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], D2(x[0]) ? '연속측정' : Q, i ? null : { t: '3', n: SUB.length }]))], { '#A1': ['dust', 'nox'] });

/* ---------- TMS가 아닌 허가증 (하나도 붙으면 안 됨) ---------- */
NEG('N01', 'TMS라는 글자가 없음, 모두 분기 1회', [cover('가람산업(주)'), limit(['#A1']), self(['#A1'], { freq: () => Q })]);
NEG('N02', '비고 「TMS 미부착」·「TMS 해당없음」·「TMS 부착 시 면제」·「TMS 부착대상 아님」·「TMS 부착 면제」', [cover('가람산업(주)'), limit(['#A1']), self(['#A1'], { freq: () => Q, note: n => ({ 먼지: 'TMS 미부착', 황산화물: 'TMS 해당없음', 질소산화물: 'TMS 부착 시 면제', 염화수소: 'TMS 부착대상 아님', 일산화탄소: 'TMS 부착 면제' })[n] || '' })]);
NEG('N03', '측정기기 목록표 (측정범위·굴뚝부착형·연속측정·위탁관리)', [cover('가람산업(주)'), limit(['#A1']), '<h3>8. 측정기기 설치·운영</h3>' + T(['배출구', '측정항목', '측정범위', '형식', '측정주기', '관리'], SUB.slice(0, 3).map((x, i) => [i ? null : { t: '#A1', n: 3 }, x[0], '0～500ppm', '굴뚝부착형', '연속측정', '위탁관리']))]);
NEG('N04', '주기 「연속측정」·비고 「자동측정」뿐, TMS라는 글자도 배출구 표시도 없음', [cover('(주)가나다'), limit(['#A1']), self(['#A1'], { freq: n => D3(n) ? '연속측정' : Q, note: () => '자동측정' })]);
NEG('N05', '글 속의 「연속공정」「연속식 소각로」「상시 가동」', [cover('(주)가나다') + '<p>연속공정으로 운영하는 연속식 소각로이며 상시 가동함</p>', limit(['#A1'], { cell: c => c + '<br>(연속식 소각로)', note: () => '연속공정' }), self(['#A1'], { freq: () => Q, note: () => '상시 가동 시설' })]);
NEG('N06', '일반 조건의 글 「굴뚝자동측정기기(TMS)를 부착한 경우 자가측정을 면제」, 표에는 없음', [cover('(주)가나다'), limit(['#A1']), self(['#A1'], { freq: () => Q }) + '<p>※ 굴뚝자동측정기기(TMS)를 부착한 경우 해당 항목의 자가측정을 면제한다.</p><p>※ TMS 부착 예정 시설은 부착 후 변경신고</p>']);
NEG('N07', '배출구 칸 「TMS 번호 : 3」뿐 (어느 물질인지 적힌 곳 없음)', [cover('견본산업(주)'), limit(['#A1'], { cell: c => c + '<br>TMS 번호 : 3' }), self(['#A1'], { freq: () => Q })]);
NEG('N08', '방지시설 운영 표의 「먼지 · 연속 · 여과포 파손 감지기」 (배출구 TMS 표시 없음)', [cover('견본산업(주)'), limit(['#A1']), '<h3>6. 방지시설 운영관리</h3>' + T(['배출구', '측정항목', '측정주기', '측정방법'], [['#A1', '먼지', '연속', '여과포 파손 감지기'], ['#A1', '차압', '연속', '차압계']]), self(['#A1'], { freq: () => Q })]);
NEG('N09', '자가측정 표 「TMS 부착여부」 열이 모두 「×」·「해당없음」', [cover('견본산업(주)'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', 'TMS 부착여부'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], Q, i % 2 ? '×' : '해당없음']))]);
NEG('N10', '「TMS 부착 현황」 표에 다른 배출구(#A9)만, 주석 「#A1은 TMS 부착 대상 아님」', [cover('가람산업(주)'), limit(['#A1']), self(['#A1'], { freq: () => Q }) + '<p>※ #A1은 TMS 부착 대상 아님</p>', '<h3>9. 굴뚝자동측정기기(TMS) 부착 현황</h3>' + T(['배출구', '배출시설', '측정항목', '부착일'], [['#A9', '소각시설', '먼지, 질소산화물', '2021. 3.']])]);
NEG('N11', '측정방법 칸 「자동측정법(전기화학식)」 (수동 측정기)', [cover('가람산업(주)'), limit(['#A1']), `<h3>7. 자가측정</h3>` + T(['배출구', '측정항목', '측정주기', '측정방법'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], Q, /산화/.test(x[0]) ? '자동측정법(전기화학식)' : '대기오염공정시험기준']))]);
NEG('N12', '수질 TMS 표 (방류구 #W1 · TOC·SS, 「수질 TMS」)와 대기 자가측정 표가 같은 허가증', [cover('(주)가나다'), limit(['#A1']), self(['#A1'], { freq: () => Q }), '<h3>수질 자가측정</h3>' + T(['방류구', '측정항목', '측정주기', '비고'], [['#W1', 'TOC, SS, T-N', '연속', '수질 TMS'], ['#W1', 'pH', '연속', '수질 TMS']])]);
NEG('N13', '주기 「1회/분기 (굴뚝자동측정기기 설치 시 제외)」·「TMS 외 항목 반기 1회」', [cover('(주)가나다'), limit(['#A1']), self(['#A1'], { freq: n => D2(n) ? '1회/분기 (굴뚝자동측정기기 설치 시 제외)' : 'TMS 외 항목 반기 1회' })]);
NEG('N14', '스캔 글자 흉내: 제목 「자동측정」(자가측정을 잘못 읽음), 주기 「1회/분기」', [limit(['#A1']), self(['#A1'], { title: '7. 자동측정', freq: () => Q, note: () => '자동측정' })], { ocr: true });

NEG('N15', '측정기기 목록표(연속측정) + 배출구 칸 「TMS 번호 : 3」: 목록표는 쓰지 않음 (배출구에 「TMS 확인」만)', [cover('가람산업(주)'), limit(['#A1'], { cell: c => c + '<br>TMS 번호 : 3' }), '<h3>8. 측정기기 설치·운영</h3>' + T(['배출구', '측정항목', '측정범위', '형식', '측정주기', '관리'], SUB.slice(0, 3).map((x, i) => [i ? null : { t: '#A1', n: 3 }, x[0], '0～500ppm', '굴뚝부착형', '연속측정', '위탁관리']))], { askSt: '#A1' });
NEG('N16', '표 밖 조건 글 「※ #A1 배출구는 TMS 부착 시 자가측정 면제」「※ #A1은 2027년까지 TMS 부착 예정」', [cover('가람산업(주)'), limit(['#A1']), self(['#A1'], { freq: () => Q }) + '<p>※ #A1 배출구는 TMS 부착 시 자가측정 면제</p><p>※ #A1은 2027년까지 TMS 부착 예정</p>']);
NEG('N17', '한 줄에 배출구 둘과 물질이 섞임 「#A1은 먼지, #A2는 질소산화물을 TMS로 측정」: 물질은 정하지 않음', [cover('(주)가나다'), limit(['#A1', '#A2']) + '<p>#A1은 먼지, #A2는 질소산화물을 TMS로 측정</p>'], { askSt: '#A1 #A2' });
NEG('N18', '「TMS 부착 현황」 표의 줄이 「미부착(예정)」', [cover('(주)가나다'), limit(['#A1']), '<h3>9. 굴뚝자동측정기기(TMS) 부착 현황</h3>' + T(['배출구', '배출시설', '측정항목', '비고'], [['#A1', '소각시설', '먼지, 질소산화물', '미부착(예정)']])]);
NEG('N19', '자가측정 표의 배출구가 다른 번호(#A10·#A11)', [cover('(주)가나다'), limit(['#A1']), self(['#A10', '#A11'], { freq: n => D2(n) ? 'TMS' : Q })]);
NEG('N20', '「연속」 줄이 있는 운영 표 바로 아래에 다른 표의 제목 「굴뚝자동측정기기(TMS) 부착 현황」(#A9만)', [cover('견본산업(주)'), limit(['#A1']), '<h3>6. 방지시설 운영관리</h3>' + T(['배출구', '측정항목', '측정주기', '측정방법'], [['#A1', '먼지', '연속', '여과포 파손 감지기'], ['#A1', '차압', '연속', '차압계']]) + '<h3 style="margin:0">9. 굴뚝자동측정기기(TMS) 부착 현황</h3>' + T(['배출구', '배출시설', '측정항목', '부착일'], [['#A9', '소각시설', '먼지, 질소산화물', '2021. 3.']])]);
NEG('N21', '읽을 쪽에 2쪽만 적음: 고르지 않은 쪽의 허가배출기준 표(#A7)는 읽지 않음, 그 쪽의 「TMS 미부착」도 붙지 않음', [cover('견본산업(주)'), limit(['#A1']), limit(['#A7'], { title: '3. 허가배출기준 (변경 전)', note: () => 'TMS 미부착' }) + self(['#A1'], { freq: () => Q, note: () => 'TMS 미부착' })], { pick: [2], stacks: '#A1×7' });
NEG('N22', '표 제목 「대기 배출시설 (TMS 부착 시설 포함)」 아래의 시설 표(배출구 · 시설 · 오염물질)', [cover('견본산업(주)'), limit(['#A1']), '<h3>2. 대기 배출시설 (TMS 부착 시설 포함)</h3>' + T(['배출구', '배출시설', '오염물질', '방지시설'], [['#A1', '소각시설', '먼지, 질소산화물, 염화수소', '여과집진시설'], ['#A2', '보일러', '질소산화물', '-']])]);
NEG('N23', '변경 이력 글 「#A1 TMS 철거」「#A1 굴뚝자동측정기기 폐쇄」', [cover('견본산업(주)'), limit(['#A1']) + '<p>’26. 3. #A1 TMS 철거</p><p>#A1 굴뚝자동측정기기 폐쇄 (먼지, 질소산화물)</p>']);
NEG('N24', '허가배출기준 표의 「TMS」 열이 배출구 전체에 합친 「○」: 물질은 정하지 않음 (배출구에 「TMS 확인」만)', [cover('(주)가나다'), '<h3>3. 허가배출기준</h3>' + T(['배출구', '오염물질', '단위', '허가배출기준', 'TMS'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], x[1], x[2], i ? null : { t: '○', n: SUB.length }]))], { askSt: '#A1' });
NEG('N25', '허가배출기준 표의 「TMS 부착여부」 열이 모두 「×」', [cover('(주)가나다'), '<h3>3. 허가배출기준</h3>' + T(['배출구', '오염물질', '단위', '허가배출기준', 'TMS 부착여부'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], x[1], x[2], '×']))], { askSt: '' });
NEG('N26', '자가측정 표의 「TMS NO.」 열에 배출구 전체로 합친 번호 「3」뿐 (주기는 모두 분기 1회): 물질은 정하지 않음', [cover('(주)가나다'), limit(['#A1']), '<h3>7. 자가측정</h3>' + T(['배출구', '측정항목', '측정주기', 'TMS NO.'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], Q, i ? null : { t: '3', n: SUB.length }]))], { askSt: '#A1' });
NEG('N27', '자가측정 표의 「TMS 부착여부」 열이 배출구 전체(황화수소·총탄화수소 줄까지)로 합친 「○」: 물질은 정하지 않음', [cover('(주)가나다'), limit(['#A1']), '<h3>7. 자가측정</h3>' + T(['배출구', '측정항목', '측정주기', 'TMS 부착여부'], SUB.map((x, i) => [i ? null : { t: '#A1', n: SUB.length }, x[0], Q, i ? null : { t: '○', n: SUB.length }]))], { askSt: '#A1' });
const html = c => c.pages.map((h, i) => `<section style="${i ? 'break-before:page;' : ''}${(c.land || []).includes(i + 1) ? 'page:wide;' : ''}">${h}</section>`).join('');
const doc = c => CSS + '<style>@page wide{size:A4 landscape}</style>' + html(c);
module.exports = { C, doc, SUB, N };
if (require.main === module) (async () => { const { chromium } = require('playwright'), fs = require('fs'), path = require('path'), out = process.argv[2]; if (!out) { console.error('쓰는 법: node fixtures.cjs <폴더>'); process.exit(2); }
  fs.mkdirSync(out, { recursive: true }); const b = await chromium.launch(), q = await b.newPage();
  for (const c of C) { await q.setContent(doc(c)); fs.writeFileSync(path.join(out, c.id + '.pdf'), await q.pdf({ format: 'A4' })); }
  await b.close(); console.log(`견본 ${C.length}건 (TMS ${C.filter(c => c.kind === 'P').length} · 아님 ${C.filter(c => c.kind === 'N').length}) → ${out}`); })();
