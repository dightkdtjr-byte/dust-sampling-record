// 달력 칸: 업체명이 적힌 그대로 다 보이고(줄 바꿈), 칸이 내용만큼 늘어나 잘리거나 겹치지 않음. 여섯 곳인 날은 모두, 아주 많은 날만 「외 n건」. 오른쪽 목록도 이름 전체
//   node verify_js/cal_layout.cjs <LABVAULT.html>      SHOT=그림 앞글자 (너비마다 한 장)
const H = require('./_flow.cjs');
const LONG = '견본산업(주) 제2공장 소각시설', CORP = '주식회사 가나다 화성공장';
// 지어낸 측정 40개 남짓 (2026년 12월): [사업장, 배출구들, 채취일들, 상태] · 상태 sp = 시료채취기록부 넣음 · hand = 손으로 고침 · iss = 발급완료 · no = 확정 전
const FX = [
  ['견본산업(주)', ['#1'], ['2026-12-03'], 'iss'], ['가람산업(주)', ['#1', '#2'], ['2026-12-03'], 'iss'],
  ['(주)가나다', ['#1'], ['2026-12-08'], 'sp'], [LONG, ['#1', '#2', '#3'], ['2026-12-08'], 'sp'],
  ['가람산업(주)', ['#1', '#2'], ['2026-12-10'], 'sp'], ['(주)가나다', ['#3'], ['2026-12-10'], 'sp'], ['견본산업(주)', ['#1'], ['2026-12-10'], 'hand'], [LONG, ['#A-1'], ['2026-12-10'], 'sp'], [CORP, ['#1'], ['2026-12-10'], 'sp'], ['가람산업(주) 제1공장 보일러동', ['#2'], ['2026-12-10'], 'sp'],
  ...['견본산업(주) 본사', '견본산업(주) 제1공장', '견본산업(주) 제3공장 건조시설', '가람산업(주) 본사', '가람산업(주) 제2공장', '(주)가나다 본사', '(주)가나다 제1공장', '(주)가나다 제2공장 도장시설', '주식회사 가나다 평택공장', '가람산업(주) 물류동'].map(s => [s, ['#1'], ['2026-12-15'], 'sp']),
  ['가람산업(주)', ['#5'], ['2026-12-17'], 'sp'], [LONG, ['#7', '#8'], ['2026-12-17'], 'hand'],
  [CORP, ['#2', '#3'], ['2026-12-21', '2026-12-22'], 'sp'], ['견본산업(주)', ['#4'], ['2026-12-22'], 'sp'],
  ['(주)가나다', ['#9'], ['2026-12-24'], 'sp'], ['가람산업(주) 제1공장 보일러동', ['#1'], ['2026-12-28'], 'sp'], [LONG, ['#5'], ['2026-12-29'], 'sp'],
  ['견본산업(주)', ['#6'], ['2026-12-28'], 'no'], ['가람산업(주)', ['#7'], ['2026-12-28'], 'no'], ['(주)가나다 제2공장 도장시설', ['#1', '#2'], ['2026-12-29'], 'no'], [CORP, ['#5'], ['2026-12-29'], 'no'], [LONG, ['#9'], ['2026-12-24'], 'no'], ['가람산업(주) 물류동', ['#3'], ['2026-12-23'], 'no'], ['견본산업(주) 제1공장', ['#2'], ['2026-12-22'], 'no']];
exports.FX = FX;
exports.put = (p, fx) => p.evaluate(fx => {   // 폴더를 읽지 않고 목록만 채움 (그리는 것만 봄)
  window.fwLoad = async () => {}; window.calLoad = async () => {}; window.calTick = async () => {}; window.fwMetaLoad = async () => {};
  const ms = [], meta = {}, due = {}, add = (d, n) => { const t = new Date(d + 'T00:00:00'); t.setDate(t.getDate() + n); return calIso(t); }; let no = 100;
  for (const [site, stacks, days, st] of fx) for (const stack of stacks) { const dir = (st === 'no' ? `채취 ${kdate(days[0])} ` : `${++no}. `) + `${site} ${stack}`, k = '2026/' + dir, made = new Date(days[0] + 'T10:00:00').getTime() + no;
    ms.push({ y: '2026', dir, site, stack, round: days[0] + ' 회차', no: st === 'no' ? 0 : no, rid: 'R' + made.toString(36) });
    meta[k] = { t: Date.now(), round: '', info: Object.assign({ sample: days[0] }, st === 'hand' ? { dayHand: '1' } : {}), tpl: ['a'], on: ['a'], sp: st === 'sp' ? 1 : 0, sd: st === 'sp' ? days : [], saved: 'x', who: '', issued: st === 'iss', issuedAt: st === 'iss' ? Date.parse(add(days[0], 5)) : 0, days, none: false };
    due[k] = { t: Date.now(), s: '', h: CAL.hk, reps: [], open: false, d: add(days[days.length - 1], 7 + (no % 4)) }; }
  FW.ms = ms; FW.meta = meta; CAL.due = due; CAL.loc = []; CAL.day = '2026-12-10'; history.replaceState(null, '', '#cal=2026-12'); calPaint(); return ms.length; }, fx);
// 화면에서 재는 것: 잘린 줄 · 넘친 칸 · 겹친 줄 · 가로 넘침
exports.measure = p => p.evaluate(() => { const R = e => e.getBoundingClientRect(), cut = [], over = [], lap = [], g = document.querySelector('.cal-d'), gr = R(g);
  for (const c of document.querySelectorAll('.cal-c')) { const cr = R(c); if (c.scrollHeight > c.clientHeight + 1 || c.scrollWidth > c.clientWidth + 1) over.push(c.dataset.calDay); let y = cr.top;
    for (const e of c.children) { const r = R(e); if (e.scrollWidth > e.clientWidth + 1 || e.scrollHeight > e.clientHeight + 1) cut.push(c.dataset.calDay + ' ' + e.innerText.slice(0, 20)); if (r.top < y - 0.5 || r.left < cr.left - 0.5 || r.right > cr.right + 0.5 || r.bottom > cr.bottom + 0.5) lap.push(c.dataset.calDay + ' ' + e.innerText.slice(0, 20)); y = r.bottom; } }
  const cs = [...document.querySelectorAll('.cal-c')].map(R); for (let i = 0; i < cs.length; i++) { const a = cs[i], b = cs[i + 1], d = cs[i + 7]; if (b && (i + 1) % 7 && a.right > b.left + 0.5) lap.push('옆 칸 ' + i); if (d && a.bottom > d.top + 0.5) lap.push('아래 칸 ' + i); }
  const P = document.querySelector('.cal-p'), pr = R(P), pcut = [...P.querySelectorAll('.cal-r, .cal-r button, .cal-r small, .cal-r em')].filter(e => { const r = R(e); return e.scrollWidth > e.clientWidth + 1 || r.right > pr.right + 0.5 || r.left < pr.left - 0.5; }).map(e => e.innerText.slice(0, 20));
  const rows = []; for (let i = 0; i < cs.length; i += 7) rows.push(Math.round(cs[i].height));
  return { rows, cut, over, lap, pcut, pw: P.scrollWidth - P.clientWidth, doc: document.documentElement.scrollWidth - innerWidth, grid: [Math.round(gr.width), g.scrollHeight, g.clientHeight], cell: Math.round(R(document.querySelector('.cal-c')).width) }; });
if (require.main === module) (async () => { const T = await H.start(), R = H.report('cal_layout'); try {
  await T.ctx.clock.setFixedTime(new Date('2026-12-29T10:00:00'));   // 오늘 = 26. 12. 29. (화)
  const p = await T.newPage(true); await T.go(p, '#cal=2026-12'); await p.waitForSelector('.cal', { timeout: 30000 }); await p.waitForFunction(() => !!CAL.hol && !CAL.busy, null, { timeout: 40000 }).catch(() => {});
  const n = await exports.put(p, FX); await p.waitForTimeout(300);
  const txt = d => p.evaluate(d => [...document.querySelectorAll(`[data-cal-day="${d}"] .cal-e, [data-cal-day="${d}"] .cal-m`)].map(x => x.innerText.replace(/\s+/g, ' ').trim()), d);
  const d8 = await txt('2026-12-08'), d10 = await txt('2026-12-10'), d15 = await txt('2026-12-15'), d17 = await txt('2026-12-17');
  R.chk(n >= 40, '지어낸 측정 40개 남짓', n);
  R.chk(d8.includes('(주)가나다 #1') && d8.includes(LONG + ' #1 #2 #3'), '업체명이 적힌 그대로((주) 포함)와 배출구', d8);
  R.chk(d17.some(t => t === LONG + ' #7 #8'), '긴 이름도 끝까지', d17);
  R.chk(d10.filter(t => !/^(기한|발급)/.test(t)).length === 6 && !d10.some(t => /^외 \d+건$/.test(t)) && d10.includes(CORP + ' #1'), '여섯 곳인 날: 여섯 줄 모두 (「외 n건」 없음)', d10);
  R.chk(d15.length === 8 && d15[7] === '외 4건', '열한 줄인 날: 일곱 줄과 「외 4건」', d15);
  for (const [w, h] of [[1440, 900], [1280, 800], [1920, 1080], [1100, 800], [900, 800], [1366, 640]]) { await p.setViewportSize({ width: w, height: h }); await p.waitForTimeout(350); const m = await exports.measure(p);
    R.chk(!m.cut.length, `너비 ${w}: 잘린 줄 없음`, m.cut.slice(0, 6)); R.chk(!m.over.length && !m.lap.length, `너비 ${w}: 넘치거나 겹친 칸 없음`, [m.over.slice(0, 6), m.lap.slice(0, 6)]);
    R.chk(!m.pcut.length && m.pw <= 1 && m.doc <= 1, `너비 ${w}: 오른쪽 목록과 화면이 가로로 넘치지 않음`, [m.pcut.slice(0, 6), m.pw, m.doc, m.cell]);
    if (w === 900) R.chk(Math.min(...m.rows) * 1.5 < Math.max(...m.rows), '너비 900: 주마다 높이가 내용만큼 (모두 같은 높이로 늘어나지 않음)', m.rows);
    if (w === 1280) { const see = await p.evaluate(() => { document.querySelector('#lv').__mon = ''; CAL.day = ''; calPaint(); const d = document.querySelector('.cal-d').getBoundingClientRect(), c = document.querySelector('.cal-c[aria-pressed="true"]'), r = c.getBoundingClientRect(); const o = [c.dataset.calDay, r.top >= d.top - 1 && r.bottom <= d.bottom + 1, Math.round(document.querySelector('.cal-d').scrollTop)]; return o; });
      R.chk(see[0] === '2026-12-29' && see[1], '너비 1280: 처음 열면 오늘이 든 주가 보이는 데까지 내려가 있음', see); if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}${w}_today.png` }); await p.evaluate(() => { CAL.day = '2026-12-10'; calPaint(); document.querySelector('.cal-d').scrollTop = 0; }); }
    if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}${w}.png` }); }
  await p.setViewportSize({ width: 1440, height: 900 }); await p.waitForTimeout(300);
  const side = await p.evaluate(() => document.querySelector('.cal-p').innerText); R.chk(side.includes(CORP) && side.includes(LONG), '오른쪽 목록: 누른 날의 업체명 전체', side.slice(0, 200).replace(/\s+/g, ' '));
  const css = await p.evaluate(() => { const bad = []; for (const e of document.querySelectorAll('#lv .cal, #lv .cal *')) { const s = getComputedStyle(e); if (parseFloat(s.borderTopLeftRadius) > 8 || s.boxShadow !== 'none' || /gradient/.test(s.backgroundImage) || (s.backdropFilter && s.backdropFilter !== 'none')) bad.push([e.tagName, e.className, s.borderTopLeftRadius, s.boxShadow, s.backgroundImage.slice(0, 30)].join(' ')); } return bad; });
  R.chk(!css.length, '둥근 모서리 8px 이하 · 그림자·그러데이션 없음', css.slice(0, 5));
  const pin = await p.evaluate(() => { const a = document.querySelector('.sidepin'), r = a.getBoundingClientRect(), hit = [...document.querySelectorAll('.side .si, .side .ws, .side .sh, .side .srvline')].filter(e => { const t = document.createRange(); t.selectNodeContents(e); const q = t.getBoundingClientRect(); return q.width && q.left < r.right && q.right > r.left && q.top < r.bottom && q.bottom > r.top; }).map(e => e.innerText); return [r.width > 0, r.bottom <= innerHeight, hit]; });
  R.chk(pin[0] && pin[1] && !pin[2].length, '왼쪽 칸의 「숨기기」가 다른 글자와 겹치지 않음', pin);
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { console.log('ERR 끝까지 돌지 못함', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
