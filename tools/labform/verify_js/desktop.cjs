// LABVAULT.exe 와 같은 코드(tools/suite/desktop)를 켜서: 폴더를 고르지 않아도 연결 · 새 파일로 바꿔도 그대로 · 드라이브 로그인 전에는 쓰지 않음
//   xvfb-run -a node verify_js/desktop.cjs <LABVAULT.html>
const { _electron } = require('playwright'), fs = require('fs'), os = require('os'), path = require('path');
const D = path.join(__dirname, '../../suite/desktop'), EX = path.join(__dirname, '../../../node_modules/electron/dist/electron'), html = path.resolve(process.argv[2]);
let n = 0, bad = 0; const ck = (c, m, d) => { n++; if (!c) bad++; console.log((c ? '  OK  ' : '  ✕  ') + m + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 300))); };
(async () => {
  const T = fs.mkdtempSync(path.join(os.tmpdir(), 'lvx')), drive = path.join(T, 'K'), root = path.join(drive, '협업 문서함', 'LABVAULT'), dl = path.join(T, 'dl'); fs.mkdirSync(drive); fs.mkdirSync(dl); let a = null;
  const put = v => { const d = path.join(T, v); fs.mkdirSync(d); for (const f of fs.readdirSync(D)) if (/\.(cjs|html|png|json)$/.test(f)) fs.copyFileSync(path.join(D, f), path.join(d, f)); fs.copyFileSync(html, path.join(d, 'LABVAULT.html')); return d; };
  const errs = [], open = async d => { a = await _electron.launch({ executablePath: EX, args: ['--no-sandbox', d], env: { ...process.env, LANG: 'C.UTF-8', LC_ALL: 'C.UTF-8', LV_TEST_ROOT: drive, LV_TEST_DATA: path.join(T, 'data'), LV_TEST_DL: dl } }); a.process().stdout.on('data', x => { if (/막음/.test(x)) errs.push(String(x)); }); const p = await a.firstWindow(); p.on('pageerror', e => errs.push(String(e))); await p.waitForSelector('.srvline[data-vault] .vt', { state: 'attached', timeout: 60000 }); return p; };
  const line = p => p.evaluate(() => document.querySelector('.srvline[data-vault] .vt').textContent), until = async (p, t, ms) => { for (let i = 0; i < ms / 250; i++) { if (await line(p) === t) return true; await p.waitForTimeout(250); } return false; };
  try {
    const v1 = put('v1'); let p = await open(v1); await p.waitForTimeout(3000);
    ck(await line(p) !== '연결됨' && !fs.existsSync(path.join(drive, '협업 문서함')), '드라이브 로그인 전: 연결 안 됨, 폴더를 만들지도 않음', await line(p));
    fs.mkdirSync(root, { recursive: true }); ck(await until(p, '연결됨', 15000), '폴더가 보이면 누르지 않아도 연결', await line(p));
    await p.waitForTimeout(1500); ck(fs.existsSync(path.join(root, '_공통')) && fs.existsSync(path.join(root, '기타')), '공유 폴더에 기본 폴더를 만듦', fs.readdirSync(root));
    await p.evaluate(() => { localStorage.setItem('lv-test-keep', '1'); }); await a.close();
    const v2 = put('v2'); p = await open(v2); ck(await until(p, '연결됨', 8000), '새 파일로 바꿔 켜도 바로 연결', await line(p));
    ck(await p.evaluate(() => localStorage.getItem('lv-test-keep')) === '1' && await p.evaluate(() => location.search) === '', '내 PC에 남은 값도 그대로');
    const w2 = a.waitForEvent('window'); const got = p.evaluate(() => prompt('새 이름', '가.xlsx')); const q = await w2; await q.waitForFunction(() => document.getElementById('v').value); const was = await q.inputValue('#v'); await q.fill('#v', '나.xlsx'); await q.click('button[type=submit]').catch(() => {}); ck(await got === '나.xlsx' && was === '가.xlsx', '이름을 묻는 창', [was, await got]);
    { const w3 = a.waitForEvent('window'), g = p.evaluate(() => { const f = document.querySelector('iframe'); return (f && f.contentWindow.prompt ? f.contentWindow : window).prompt('새 이름', 'ㄱ'); }), r = await w3; await r.waitForFunction(() => document.getElementById('v').value); await r.click('#c').catch(() => {}); ck(await g === null, '안쪽 화면에서 취소 → 빈손'); }
    await p.evaluate(async () => { for (const x of ['a', 'b']) { const e = document.createElement('a'); e.href = URL.createObjectURL(new Blob([x])); e.download = '시험.xlsx'; document.body.appendChild(e); e.click(); await new Promise(r => setTimeout(r, 400)); } }); await p.waitForTimeout(1500); ck(fs.readdirSync(dl).sort().join() === '시험 (1).xlsx,시험.xlsx', '받기: 다운로드 폴더에, 이름이 겹치면 (1)', fs.readdirSync(dl));
    const K = await p.evaluate(async () => { const g = async (u, o) => (await fetch(u, o)).status; return [await g('http://localhost/__lv/list?p='), await g('http://example.com/').catch(() => 0), await fetch('https://example.com/').then(() => 1, () => 0)]; }); ck(K.join() === '403,0,0' || K.join() === '403,403,0', '열쇠 없이는 못 읽고 인터넷도 막힘', K); errs.splice(0);
    const h = p; await h.evaluate(async () => { const r = await LVShare.ready(false); await LVShare.write(r, ['2026', '시험'], '한글 이름.txt', new Uint8Array([1, 2, 3])); }); const f = path.join(root, '기타', '2026', '시험', '한글 이름.txt'); ck(fs.existsSync(f) && fs.readFileSync(f).length === 3, '실제 폴더에 파일이 생김');
    const G = await h.evaluate(async () => { const w = await winOf('labform', lfReady), f = w.eval('Object.keys(ENTRY).find(x => /VOC/i.test(x))'); await w.eval('buildFile')(f); let l = performance.now(), m = 0; const iv = setInterval(() => { const n = performance.now(); m = Math.max(m, n - l); l = n; }, 5); const u = await w.eval('buildFile')(f); clearInterval(iv); const wk = await workHtml(); return [w.eval('!!CW.w && !CW.dead'), u.length > 1e5, Math.round(m), wk.length < 9e6 && !!window.__lvForms]; });
    ck(G[0] && G[1] && G[2] < 700 && G[3], '큰 기록부(VOCs)를 만드는 동안 화면이 멈추지 않음', G);
    ck(!errs.length, '화면 오류 없음', errs); if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT });
  } catch (e) { console.log('  ✕ 끝까지 돌지 못함', String(e.stack || e).slice(0, 700)); bad++; }
  if (a) await a.close().catch(() => {}); fs.rmSync(T, { recursive: true, force: true }); console.log(`desktop: ${n - bad}/${n}`); process.exit(bad ? 1 : 0);
})();
