// 달력 규칙: 채취일이 확정된 측정만 날짜 칸에 (넣은 시료채취기록부에서 채취일을 읽음 · 채취일을 손으로 고침 · 성적서를 발급함). 그 밖의 측정은 「채취일이 정해지지 않은 측정」에 모두 남고 기한은 보이지 않음
//   node verify_js/cal_rule.cjs <LABVAULT.html>      SHOT=그림.png
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('cal_rule'); try {
  await T.ctx.clock.setFixedTime(new Date('2026-12-29T10:00:00'));   // 오늘 = 26. 12. 29.
  const p = await T.newPage(true); await T.go(p, '#cal=2026-12'); await p.waitForSelector('.cal', { timeout: 30000 }); await p.waitForFunction(() => !!CAL.hol && !CAL.busy, null, { timeout: 40000 }).catch(() => {});
  // 경우마다 측정 하나 (폴더에서 읽어 둔 값을 지어냄). made = 만든 날, sample = 적혀 있는 채취일
  const out = await p.evaluate(() => { window.fwLoad = async () => {}; window.calLoad = async () => {}; window.calTick = async () => {}; window.fwMetaLoad = async () => {};
    let no = 10, seq = 0; const rid = d => 'R' + (new Date(d + 'T10:00:00').getTime() + ++seq).toString(36), ms = [], meta = {}, due = {};
    const add = (id, site, dir0, made, M, d) => { const dir = dir0 || `${++no}. ${site} #1`, m = { y: '2026', dir, site, stack: '#1', round: (M && M.info.sample || made) + ' 회차', no: dir0 ? 0 : no, rid: rid(made) }; ms.push(m);
      if (M) meta['2026/' + dir] = Object.assign({ t: Date.now(), round: '', tpl: ['a'], on: [], sp: 0, sd: [], saved: 'x', who: '', issued: false, issuedAt: 0, none: false }, M); if (d) due['2026/' + dir] = { t: Date.now(), s: '', h: CAL.hk, reps: [], open: false, d }; return m; };
    const I = (sample, hand) => Object.assign({ sample }, hand ? { dayHand: '1' } : {});
    add('a', '가람산업(주) 가', '', '2026-12-28', { info: I('2026-12-28'), days: ['2026-12-28'], none: true }, '2027-01-06');                            // 만들기만 함
    add('b', '가람산업(주) 나', '', '2026-12-28', { info: I('2026-12-28'), days: ['2026-12-28'], on: ['a'] }, '2027-01-06');                             // 값은 넣었지만 시료채취기록부 없음
    add('c', '가람산업(주) 다', '채취 26. 12. 21. 가람산업(주) 다 #1', '2026-12-28', { info: I('2026-12-21'), days: ['2026-12-21'], none: true }, '2026-12-30');   // 같은 회차 다른 배출구를 따라 날짜만 바뀜
    add('d', '견본산업(주) 가', '', '2026-12-28', { info: I('2026-12-22'), days: ['2026-12-22'], sp: 1, sd: ['2026-12-22'], on: ['a'] }, '2026-12-31'); // 시료채취기록부 넣음
    add('e', '견본산업(주) 나', '', '2026-12-28', { info: I('2026-12-28'), days: ['2026-12-28'], sp: 1, sd: [] }, '2027-01-06');                          // 넣었지만 날짜를 못 읽은 파일
    add('f', '견본산업(주) 다', '', '2026-12-28', { info: I('2026-12-23'), days: ['2026-12-23', '2026-12-24'], sp: 1, sd: ['2026-12-23', '2026-12-24'] }, '2027-01-04');   // 이틀 채취
    add('g', '(주)가나다 가', '', '2026-12-28', { info: I('2026-12-16', true), days: ['2026-12-16'], on: ['a'] }, '2026-12-24');                          // 채취일을 손으로 고침
    add('h', '(주)가나다 나', '', '2026-12-10', { info: I('2026-12-10'), days: ['2026-12-10'], on: ['a'], issued: true, issuedAt: Date.parse('2026-12-17') }, '2026-12-18');   // 발급완료 (시료채취기록부 없이)
    add('i', '(주)가나다 다', '', '2026-12-28', null, '');                                                                                                // 아직 읽지 못함
    add('j', '(주)가나다 라', '', '2026-12-15', { info: I('2026-12-15'), days: ['2026-12-15'], sp: 1, on: ['a'] }, '2026-12-23'); delete meta['2026/' + ms[ms.length - 1].dir].sd;   // 전에 읽어 둔 값 (sd 가 없음)
    const k = add('k', '견본산업(주) 라', '', '2026-12-29', { info: I('2026-12-29'), days: ['2026-12-29'], on: ['a'] }, '');                              // 확정 전인데 이 PC에 성적서 초안과 기한이 있음
    const l = add('l', '견본산업(주) 마', '', '2026-12-14', { info: I('2026-12-14'), days: ['2026-12-14'], on: ['a'] }, '');                              // 이 PC에서 발급한 성적서 (폴더의 엑셀은 아직 못 봄)
    // 이 PC에서 열어 둔 측정: 폴더에서 읽어 둔 값이 늦음. m = 방금 시료채취기록부를 넣음, n = 방금 넣은 것을 되돌림
    const rd = { v: 1, id: rid('2026-12-29'), site: '가람산업(주) 라', stacks: ['#1', '#2'], cur: '#1', at: '2026-12-29T01:00:00.000Z', autoDay: '2026-12-29', jobs: {
      '#1': { info: I('2026-12-18'), entry: { wb: {}, quick: {}, job: { files: [{ name: 'a.xlsx', days: ['2026-12-18', '2026-12-19'], idays: [['2026-12-18', 'x'], ['2026-12-19', 'y']] }] } } }, '#2': { info: I('2026-12-18'), entry: { wb: {}, quick: {}, job: null } } } };
    const m1 = add('', '가람산업(주) 라', '', '2026-12-29', { info: I('2026-12-29'), days: ['2026-12-29'], none: true }, '2026-12-30'); m1.rid = rd.id;
    const m2 = add('', '가람산업(주) 라', '12. 가람산업(주) 라 #2', '2026-12-29', { info: I('2026-12-18'), days: ['2026-12-18'], sp: 1, sd: ['2026-12-18'] }, '2026-12-30'); m2.rid = rd.id; m2.stack = '#2';
    FW.ms = ms; FW.meta = meta; CAL.due = due; CAL.day = '2026-12-22';
    CAL.loc = [{ id: 'x1', round: k.rid, stack: '#1', name: '초안 이름', sample: '2026-12-29', deadline: '2027-01-07', issued: false, at: '1', no: 'MAMO-2026-90' }, { id: 'x2', round: l.rid, stack: '#1', name: '발급 이름', sample: '2026-12-14', deadline: '2026-12-22', issued: true, at: '1' }];
    const keep = localStorage.getItem(RSTORE); localStorage.setItem(RSTORE, JSON.stringify(rd)); history.replaceState(null, '', '#cal=2026-12'); calPaint();
    const L = Object.fromEntries(calList().map(o => [(o.site + ' ' + o.stack).trim(), [o.days.join(), !!o.none, o.due, !!o.done]]));
    const cells = Object.fromEntries([...document.querySelectorAll('.cal-c')].map(c => [c.dataset.calDay, [...document.querySelectorAll(`.cal-e.sp[data-cal-on~="${c.dataset.calDay}"]`), ...c.querySelectorAll('.cal-e')].map(e => (e.classList.contains('d') ? '기한 ' : '') + [...e.querySelectorAll('span')].map(x => x.textContent).join(' ') + (e.querySelector('span') ? '' : e.textContent))]).filter(x => x[1].length));
    const hs = [...document.querySelectorAll('.cal-p h3')].map(h => { const rs = []; for (let e = h.nextElementSibling; e && e.tagName !== 'H3'; e = e.nextElementSibling) if (e.classList.contains('cal-r')) rs.push(e.innerText.replace(/\s+/g, ' ').trim()); return [h.firstChild.textContent, (h.querySelector('u') || {}).textContent || '', rs]; });
    // 측정 열두 개가 모두 확정 전이어도 목록에 다 나옴
    FW.ms = Array.from({ length: 12 }, (x, i) => ({ y: '2026', dir: `분석 전 견본산업(주) ${i + 1}공장 #1`, site: `견본산업(주) ${i + 1}공장`, stack: '#1', round: '2026-12-29 회차', no: 0, rid: rid('2026-12-' + String(10 + i)) })); FW.meta = Object.fromEntries(FW.ms.map(m => ['2026/' + m.dir, { t: Date.now(), round: '', info: I('2026-12-' + m.dir.length), tpl: [], on: [], sp: 0, sd: [], saved: 'x', who: '', issued: false, issuedAt: 0, days: [], none: true }])); CAL.loc = []; CAL.due = {}; localStorage.removeItem(RSTORE); calPaint();
    const many = [...document.querySelectorAll('.cal-p h3')].filter(h => /채취일 미정/.test(h.textContent)).map(h => { let n = 0; for (let e = h.nextElementSibling; e && e.tagName !== 'H3'; e = e.nextElementSibling) n++; return [h.textContent, n, h.nextElementSibling.innerText.replace(/\s+/g, ' ')]; })[0], inCells = document.querySelectorAll('.cal-e').length;
    if (keep === null) localStorage.removeItem(RSTORE); else localStorage.setItem(RSTORE, keep);
    return { L, cells, hs, many, inCells }; });
  const L = out.L, is = (k, days, none, due) => { const o = L[k]; return !!o && o[0] === days && o[1] === none && (due === undefined || o[2] === due); };
  R.chk(is('가람산업(주) 가 #1', '', true, ''), '만들기만 한 측정: 날짜 칸에 없음', L['가람산업(주) 가 #1']);
  R.chk(is('가람산업(주) 나 #1', '', true, ''), '값은 넣었지만 시료채취기록부가 없는 측정: 날짜 칸에 없고 기한도 없음', L['가람산업(주) 나 #1']);
  R.chk(is('가람산업(주) 다 #1', '', true, ''), '다른 배출구를 따라 날짜만 바뀐 측정(폴더 이름에 날짜): 날짜 칸에 없음', L['가람산업(주) 다 #1']);
  R.chk(is('견본산업(주) 가 #1', '2026-12-22', false, '2026-12-31'), '시료채취기록부를 넣은 측정: 그 채취일과 기한', L['견본산업(주) 가 #1']);
  R.chk(is('견본산업(주) 나 #1', '', true, ''), '시료채취기록부에서 날짜를 못 읽은 측정: 날짜 칸에 없음', L['견본산업(주) 나 #1']);
  R.chk(is('견본산업(주) 다 #1', '2026-12-23,2026-12-24', false, '2027-01-04'), '이틀 채취: 두 날 모두', L['견본산업(주) 다 #1']);
  R.chk(is('(주)가나다 가 #1', '2026-12-16', false, '2026-12-24'), '채취일을 손으로 고친 측정: 그 날', L['(주)가나다 가 #1']);
  R.chk(is('(주)가나다 나 #1', '2026-12-10', false) && L['(주)가나다 나 #1'][3], '발급완료한 측정: 시료채취기록부가 없어도 그대로 보임', L['(주)가나다 나 #1']);
  R.chk(is('(주)가나다 다 #1', '', false, ''), '아직 읽지 못한 측정: 어느 쪽에도 넣지 않음', L['(주)가나다 다 #1']);
  R.chk(is('(주)가나다 라 #1', '2026-12-15', false, '2026-12-23'), '전에 읽어 둔 값(파일 수만 있음): 시료채취기록부를 넣은 것으로 봄', L['(주)가나다 라 #1']);
  R.chk(is('견본산업(주) 라 #1', '', true, '') && !L['초안 이름'] && !L['발급 이름'], '확정 전 측정의 성적서 초안: 기한을 보이지 않고 따로 한 줄이 생기지도 않음', Object.keys(L));
  R.chk(is('견본산업(주) 마 #1', '2026-12-14', false, '2026-12-22') && L['견본산업(주) 마 #1'][3], '이 PC에서 발급한 성적서가 있는 측정: 그대로 보임', L['견본산업(주) 마 #1']);
  R.chk(is('가람산업(주) 라 #1', '2026-12-18,2026-12-19', false), '열어 둔 측정: 방금 넣은 시료채취기록부의 날로 (읽어 둔 값이 늦어도)', L['가람산업(주) 라 #1']);
  R.chk(is('가람산업(주) 라 #2', '', true, ''), '열어 둔 측정: 넣은 것을 되돌리면 바로 빠짐', L['가람산업(주) 라 #2']);
  const C = out.cells, all = Object.values(C).flat().join(' | ');
  R.chk((C['2026-12-22'] || []).includes('견본산업(주) 가 #1') && (C['2026-12-23'] || []).includes('견본산업(주) 다 #1') && (C['2026-12-24'] || []).includes('견본산업(주) 다 #1') && (C['2026-12-18'] || []).includes('가람산업(주) 라 #1'), '칸: 확정된 채취일에 업체명 전체', C);
  R.chk(!/가람산업\(주\) [가나다] |견본산업\(주\) [나라] |\(주\)가나다 다 /.test(all + ' ') && !(C['2026-12-28'] || []).length && !(C['2026-12-29'] || []).some(t => !/^기한 /.test(t)), '칸: 확정 전 측정은 채취일도 기한도 없음 (만든 날 28·29일 칸이 비어 있음)', [C['2026-12-28'], C['2026-12-29'], all.slice(0, 300)]);
  const nod = out.hs.find(h => h[0] === '채취일 미정'), nxt = out.hs.filter(h => /기한/.test(h[0])).flatMap(h => h[2]).join(' | ');
  R.chk(!!nod && nod[1] === '6' && ['가람산업(주) 가', '가람산업(주) 나', '가람산업(주) 다', '견본산업(주) 나', '견본산업(주) 라', '가람산업(주) 라 #2'].every(s => nod[2].some(t => t.startsWith(s))), '확정 전 측정 여섯 개가 「채취일 미정」에', nod);
  R.chk(!!nod && nod[2].every(t => /단계|결과/.test(t) && /만든 날 26\. 12\. 2[89]\./.test(t) && !/D-|지남|기한/.test(t)), '그 줄에는 단계와 만든 날 (기한 없음)', nod && nod[2].slice(0, 3));
  R.chk(!/가람산업\(주\) [가나다] |견본산업\(주\) [나라] /.test(nxt + ' '), '「기한 지남」·「다가오는 발급기한」에 확정 전 측정이 없음', nxt.slice(0, 300));
  R.chk(out.many && out.many[1] === 12 && /12$/.test(out.many[0]) && out.inCells === 0, '확정 전 측정이 열두 개여도 목록에 모두 (다섯 개에서 자르지 않음)', out.many);
  R.chk(await p.evaluate(() => { const e = { job: { files: [{ day: '2026-12-03' }, { days: ['2026-12-02', 'x'], idays: [['2026-12-04', 'f'], null] }, { name: 'a' }] } }; return entSpDays(e).join() === '2026-12-02,2026-12-03,2026-12-04' && !entSpDays({ job: { files: [{ name: 'a' }] } }).length && !entSpDays(null).length; }).catch(() => false), '시료채취기록부에서 읽은 날만 셈 (날짜가 없는 파일은 치지 않음)');
  if (process.env.SHOT) { await p.evaluate(() => { const P = document.querySelector('.cal-p'); P.scrollTop = P.scrollHeight; }); await p.screenshot({ path: process.env.SHOT }); }
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR 끝까지 돌지 못함', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
