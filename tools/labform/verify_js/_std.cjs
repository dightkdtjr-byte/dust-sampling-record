// 시험 도우미: LABVAULT 안의 시험기록부 틀 · 배출구 둘인 측정 만들기 · 표준물질 화면에서 고치기 · 공유 폴더의 엑셀 칸 읽기
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
// 프레임 안에 넣는 도우미
const HELP = () => {
  window.__cellText = async (bytes, sheet, ref) => { const z = await JSZip.loadAsync(bytes), sp = await sheetPath(z, sheet); if (!sp) return { err: 'no sheet' }; const xml = await z.file(sp).async('string');
    const m = xml.match(new RegExp(`<c r="${ref}"([^>]*?)(?:/>|>([\\s\\S]*?)</c>)`)); if (!m) return { raw: null };
    const attrs = m[1], body = m[2] || '', t = (attrs.match(/\bt="([^"]*)"/) || [])[1] || '', s = (attrs.match(/\bs="([^"]*)"/) || [])[1] || '';
    const v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1]; let text = v;
    if (t === 's') { const ss = await z.file('xl/sharedStrings.xml').async('string'); const si = ss.match(/<si>[\s\S]*?<\/si>|<si\/>/g) || []; text = ((si[+v] || '').match(/<t[^>]*>([\s\S]*?)<\/t>/g) || []).map(x => x.replace(/<[^>]+>/g, '')).join(''); }
    else if (t === 'inlineStr') text = (body.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || []).map(x => x.replace(/<[^>]+>/g, '')).join('');
    let fmt = null; if (s !== '') { const st = await z.file('xl/styles.xml').async('string'); const cx = (st.match(/<cellXfs[\s\S]*?<\/cellXfs>/) || [''])[0].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || []; const id = ((cx[+s] || '').match(/numFmtId="(\d+)"/) || [])[1]; const nf = st.match(new RegExp(`<numFmt [^>]*numFmtId="${id}"[^>]*>`)); fmt = id + (nf ? ':' + ((nf[0].match(/formatCode="([^"]*)"/) || [])[1]) : ''); }
    return { t, s, v, text, fmt, f: /<f[\s>]/.test(body) }; };
  window.__stdCells = async (bytes, f, gid) => { const g = STD_G.find(g => g.id === gid) || STD_G[gid]; const out = []; for (const u of g.use) if (u.f === f) { const o = { sheet: u.sheet }; for (const k of STD_K) if (u.c[k]) { const c = await __cellText(bytes, u.sheet, u.c[k]); o[k] = c.text; if (k === 'exp') o.expFmt = c.fmt + '/t=' + c.t; } out.push(o); } return out; };
  window.__folderBytes = async (code, f) => { const h = await LVShare.ready(false); const info = withJob(code, () => ({ dir: outDir(f), name: outName(f) })); const base = rdFoldPath(code); const parts = info.dir ? [...base, info.dir] : base; const d = await LVShare.sub(h, parts, false); if (!d) return null; try { const fh = await d.getFileHandle(LVShare.safe(info.name)); const file = await fh.getFile(); return { bytes: new Uint8Array(await file.arrayBuffer()), mod: file.lastModified, path: parts.join('/') + '/' + info.name }; } catch (e) { return null; } };
  window.__sleep = ms => new Promise(r => setTimeout(r, ms));
};
async function serve(html) { const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0); await new Promise(r => setTimeout(r, 50)); return srv; }
async function findFrame(p, test) { for (let i = 0; i < 160; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(test).catch(() => false)) return x; } await p.waitForTimeout(500); } return null; }
async function openPage(ctx, url, errs, { clear = false, who = '오설록' } = {}) {
  const p = await ctx.newPage(); p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept(who));
  await p.goto(url); await p.waitForSelector('#vault', { state: 'attached', timeout: 15000 }).catch(() => {});
  if (clear) { await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); localStorage.clear(); }); await p.reload(); await p.waitForSelector('#vault', { state: 'attached' }); }
  if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1500);
  await p.evaluate(() => { location.hash = '#work'; }); await p.waitForTimeout(1000);
  const f = await findFrame(p, () => !!(window.__labTest && window.__labTest.setPermit)); if (!f) throw new Error('labform frame 없음');
  await f.evaluate(HELP); return { p, f };
}
const ITEMS = [['염화수소', 'ppm', '3'], ['플루오린화합물', 'ppm', '2'], ['브로민화합물', 'ppm', '2'], ['수은화합물', 'mg/Sm³', '0.05'], ['구리화합물', 'mg/Sm³', '5'], ['비소화합물', 'ppm', '2']];
const permit = (codes = ['#1', '#2'], site = '가람산업(주)') => ({ id: 'x', site, permitNo: '1', periods: [], stacks: codes.map(code => ({ code, items: ITEMS.map(([name, unit, l]) => ({ name, unit, limits: [l] })) })) });
async function makeRound(p, f, codes = ['#1', '#2'], repno = 'MAMO-2026-41') {
  await f.evaluate(P => { window.__labTest.setPermit(P); }, permit(codes)); await p.waitForTimeout(500);
  for (const c of codes) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(300); }
  await f.click('#rdStepNext'); await p.waitForTimeout(300);
  await f.click(`.ri-st [data-rd-use="${codes[0]}"]`); await p.waitForTimeout(500); await f.fill('#ip-repno', repno); await f.dispatchEvent('#ip-repno', 'input'); await f.dispatchEvent('#ip-repno', 'change'); await p.waitForTimeout(300);
  await f.click('#rdInfoSave');
  // 배출구마다 폴더에 기록부가 생길 때까지
  await f.waitForSelector(`input[data-rd-q^="${codes[0]}|"]`, { state: 'visible', timeout: 90000 }); await p.waitForTimeout(800);
  for (const c of codes) for (const q of await f.locator(`input[data-rd-q^="${c}|"]`).all()) { await q.fill('1.1'); await q.press('Tab'); await p.waitForTimeout(150); }   // 값을 넣은 기록부만 폴더에 저장됨
  await p.waitForTimeout(2500); await f.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 60000 }); await f.evaluate(c => rdUse(c), codes[0]); await f.waitForFunction(c => RD.cur === c, codes[0]);
  let st = null; for (let i = 0; i < 120; i++) { st = await f.evaluate(async codes => { const o = {}; for (const c of codes) { const fs = withJob(c, () => rdFilesSafe()); let n = 0; for (const x of fs) if (await __folderBytes(c, x)) n++; o[c] = [n, fs.length]; } return o; }, codes).catch(e => ({ err: String(e) })); if (st && !st.err && codes.every(c => st[c][1] > 0 && st[c][0] >= st[c][1])) break; await p.waitForTimeout(1000); }
  return st;
}
async function setStd(p, f, gid, k, val) { // 표준물질 화면에서 실제로 고침
  await p.evaluate(() => { location.hash = '#std'; }); await f.waitForSelector('.stdpage', { timeout: 30000 });
  const i = await f.evaluate(gid => STD_G.findIndex(g => g.id === gid), gid); const sel = `input[data-std="${i}"][data-k="${k}"]`;
  await f.fill(sel, val); await f.dispatchEvent(sel, 'change'); await p.waitForTimeout(300);
}
module.exports = { chromium, fs, serve, findFrame, openPage, makeRound, setStd, HELP, permit, ITEMS };
