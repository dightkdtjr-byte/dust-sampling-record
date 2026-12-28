// 시험 도우미 (표준물질 연혁): 줄 고치기 · 공유 폴더 연혁 파일 읽기 · 바로 맞추기 · 이름은 모두 지어낸 것
const L = require('./_pcx.cjs'); const { fs, path, sleep } = L;
const logFile = S => path.join(S.root, '_공통', '표준물질연혁.json');
const logJ = S => { try { return JSON.parse(fs.readFileSync(logFile(S), 'utf8')); } catch (e) { return null; } };
const stdJ = S => { try { return JSON.parse(fs.readFileSync(path.join(S.root, '_공통', '표준물질.json'), 'utf8')).v; } catch (e) { return null; } };
const shown = j => ((j && j.log) || []).filter(e => Object.keys(e.ch).length);
// 표준물질 화면(표)에서 i 번째 줄의 칸을 실제로 고침
async function edit(P, i, k, val) { await P.p.evaluate(() => { location.hash = '#std'; }); await P.F.evaluate(() => { if (location.hash !== '#std') location.hash = '#std'; }); await P.F.waitForSelector('.stdpage', { timeout: 30000 }); await P.F.evaluate(() => { if (stdView) { stdView = null; renderStdPage(); } });
  const sel = `input[data-std="${i}"][data-k="${k}"]`; await P.F.fill(sel, val); await P.F.dispatchEvent(sel, 'change'); await sleep(300); await P.F.evaluate(() => document.activeElement && document.activeElement.blur()); }
const rowOf = (P, f = L.F1) => P.F.evaluate(f => STD_G.findIndex(g => g.use.some(u => u.f === f)), f);
const sync = P => P.F.evaluate(async () => { await stdPull(); for (let i = 0; i < 40 && stdLogBusy; i++) await new Promise(r => setTimeout(r, 250)); return stdLogSync(); });
const local = P => P.F.evaluate(() => JSON.parse(JSON.stringify({ log: stdLog.log.filter(e => Object.keys(e.ch).length), up: Object.keys(stdLog.up), before: stdLog.before, std: std.v })));
// 연혁 화면을 열고 줄을 읽음 [[날짜, 기록부, 표준물질, 바뀐 내용, 고친 사람]]
async function openLog(P, row) { await P.p.evaluate(() => { location.hash = '#std'; }); await P.F.evaluate(() => { if (location.hash !== '#std') location.hash = '#std'; }); await P.F.waitForSelector('.stdpage'); await P.F.evaluate(() => { if (stdView) { stdView = null; renderStdPage(); } });
  await P.F.click(row == null ? '.qa-hd [data-std-log]' : `.std-act [data-std-log="${row}"]`); await P.F.waitForSelector('.stdlog'); await sleep(1500);
  return P.F.evaluate(() => [...document.querySelectorAll('.stdlog tbody tr')].map(tr => [...tr.cells].map(td => td.innerText.replace(/\s+/g, ' ').trim()))); }
async function me(P, name) { await L.qaPage(P); await P.add(name); await P.F.evaluate(n => { const s = document.querySelector('#qaMe'); if (s && s.value !== n) { s.value = n; s.dispatchEvent(new Event('change', { bubbles: true })); } }, name); await sleep(500); return P.F.evaluate(() => qa.me); }
module.exports = Object.assign({}, L, { logFile, logJ, stdJ, shown, edit, rowOf, sync, local, openLog, me });
