// 오늘을 26. 12. 30. 으로 놓고 도는 시험 (2026 폴더와 달력의 그 달을 보는 시험이 해가 바뀌어도 같게). 시험 파일 맨 앞에서 require('./_at.cjs')
//   시계는 그대로 가고 날짜만 옮김. 해가 바뀔 때의 동작은 flow_no · cal_now · conv_keep 이 오늘 날짜 그대로 봄
const { chromium } = require('playwright'), launch = chromium.launch.bind(chromium), off = Math.round((Date.parse('2026-12-30') - Date.now()) / 864e5) * 864e5;
chromium.launch = async a => { const b = await launch(a), nc = b.newContext.bind(b); b.newContext = async x => { const c = await nc(x); await c.addInitScript(off => { const D = Date; window.Date = class Date extends D { constructor(...a) { a.length ? super(...a) : super(D.now() + off); } static now() { return D.now() + off; } }; }, off); return c; }; return b; };
