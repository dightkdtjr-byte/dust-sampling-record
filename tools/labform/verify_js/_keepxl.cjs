// 시험 도우미: 「폴더에 기록부 엑셀이 이미 있는」 상태로 돌림. 실제로는 「받기」로 받은 엑셀을 사람이 폴더에 넣어야 있음 (프로그램이 저절로 만들지 않음)
//   NODE_OPTIONS="--require verify_js/_keepxl.cjs" node verify_js/…   (run_quick.sh 의 runx)
const { chromium } = require('playwright'), launch = chromium.launch.bind(chromium), on = () => { window.__lvKeepXl = true; };
const wrap = b => { const nc = b.newContext.bind(b); b.newContext = async (...a) => { const c = await nc(...a); await c.addInitScript(on); return c; }; b.newPage = async (...a) => (await b.newContext(...a)).newPage(); return b; };
chromium.launch = async (...a) => wrap(await launch(...a));
const lp = chromium.launchPersistentContext.bind(chromium); chromium.launchPersistentContext = async (...a) => { const c = await lp(...a); await c.addInitScript(on); return c; };
