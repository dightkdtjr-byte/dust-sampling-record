const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const html = process.argv[2], out = process.argv[3], W = +(process.argv[4] || 1440), Hh = +(process.argv[5] || 900);
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: W, height: Hh } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  await p.goto(url); await p.waitForSelector('#vault');
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.reload(); await p.waitForSelector('#vault'); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1500);
  const go = async h => { await p.evaluate(h => { location.hash = h; }, h); await p.waitForTimeout(1200); };
  await go('#work'); let f = null; for (let i = 0; i < 120 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); }
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }, { name: '암모니아', unit: 'ppm', limits: ['20'], masterId: 'nh3' }] }, { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
  await f.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500); await p.screenshot({ path: process.argv[3] + '_1pm.png' });
  await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(300); await f.click('.pmc-pick[data-rd-stack="#2"]'); await p.waitForTimeout(300); await p.screenshot({ path: process.argv[3] + '_1pm2.png' }); await f.click('#rdStepNext'); await p.waitForTimeout(300); await p.screenshot({ path: process.argv[3] + '_2info.png' });
  await f.click('.ri-st [data-rd-use="#1"]'); await p.waitForTimeout(500); await f.fill('#ip-repno', 'MAMO-2026-29'); await f.dispatchEvent('#ip-repno', 'input'); await f.dispatchEvent('#ip-repno', 'change'); await p.waitForTimeout(300); await p.screenshot({ path: process.argv[3] + '_2info2.png' }); await f.evaluate(() => scrollTo(0, 9999)); await p.waitForTimeout(300); await p.screenshot({ path: process.argv[3] + '_2info3.png' });
  const sticky = await f.evaluate(() => { location; return true; });
  await f.click('#rdInfoSave');
  let two = null; for (let i = 0; i < 80; i++) { two = await f.evaluate(async () => { try { const XL = async (R, pp) => { const o = []; for (const x of await LVShare.list(R, pp)) { if (x.kind === 'directory' && /^\d{2}\./.test(x.name)) { for (const y of await LVShare.list(R, [...pp, x.name])) if (/\.xls[xm]$/i.test(y.name)) o.push(x.name + '/' + y.name); } else if (/\.xls[xm]$/i.test(x.name)) o.push(x.name); } return o; }; const h = await LVShare.ready(false), out = {}; for (const c of ['#1', '#2']) { const pp = await LVShare.phys(h, rdFoldPath(c)); out[c] = pp ? { dir: pp[1], n: (await XL(LVShare.raw(h), pp)).length } : null; } return { out, step: (document.querySelector('.rv-stp.on') || {}).innerText || '' }; } catch (e) { return null; } }); if (two && two.out['#1'] && two.out['#2'] && two.out['#1'].n && two.out['#2'].n && /시험기록부/.test(two.step)) break; await p.waitForTimeout(500); }
  let mk = null; for (let i = 0; i < 40; i++) { mk = await f.evaluate(async () => { try { const h = await LVShare.ready(false), pp = await LVShare.phys(h, rdFoldPath('#1')); if (!pp) return null; return (await LVShare.list(LVShare.raw(h), pp.slice(0, 2))).filter(x => x.kind === 'directory').map(x => x.name); } catch (e) { return null; } }); if (mk && ['채취기록부', '시험기록부', '성적서'].every(k => mk.includes(k))) break; await p.waitForTimeout(500); }
  // 값을 하나도 넣지 않은 채로: 서버의 그 측정 폴더에 항목별 시험기록부 엑셀이 생겨야 함 (누구나 받을 수 있게)
  let got = null; for (let i = 0; i < 80; i++) { got = await f.evaluate(async () => { try { const h = await LVShare.ready(false), pp = await LVShare.phys(h, rdFoldPath('#1')); if (!pp) return null; const XL = async (R, pp) => { const o = []; for (const x of await LVShare.list(R, pp)) { if (x.kind === 'directory' && /^\d{2}\./.test(x.name)) { for (const y of await LVShare.list(R, [...pp, x.name])) if (/\.xls[xm]$/i.test(y.name)) o.push(x.name + '/' + y.name); } else if (/\.xls[xm]$/i.test(x.name)) o.push(x.name); } return o; }; const xs = await XL(LVShare.raw(h), pp); return { pp, names: xs, want: rdFilesSafe().length }; } catch (e) { return { err: String(e) }; } }); if (got && got.names && got.want && got.names.length >= got.want) break; await p.waitForTimeout(1000); }
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c ? '' : ' · ' + JSON.stringify(d).slice(0, 300)));
  chk(mk && ['채취기록부', '시험기록부', '성적서'].every(k => mk.includes(k)), '기본정보 「만들기」 → 서버에 측정 폴더(채취기록부·시험기록부·성적서)가 만들어짐', mk);
  chk(two && two.out['#1'] && two.out['#2'] && two.out['#1'].n >= 1 && two.out['#2'].n >= 1 && /시험기록부/.test(two.step), '「만들기」 한 번에 배출구마다 폴더와 시험기록부 엑셀이 생기고 다음 단계로', two);
  chk(two && two.out['#1'] && /^29\. /.test(two.out['#1'].dir), '기본정보의 시험성적서 번호 끝 숫자가 측정 폴더 번호 (MAMO-2026-29 → 29.)', two && two.out);
  chk(got && got.names && got.names.length && got.names.every(n => /^\d{2}\.[^/]*\/\d{6}_/.test(n)), '시험기록부는 항목 폴더(「01. 먼지」) 안에 · 엑셀 이름에는 번호 없음', got && got.names);
  chk(got && got.names && got.want > 0 && got.names.length >= got.want, '값 넣기 전에도 서버 측정 폴더에 항목별 시험기록부 엑셀이 있음', got);
  chk(got && got.pp && /^\d{4}$/.test(got.pp[0]) && /^\d+\. 가람산업\(주\) #1$/.test(got.pp[1]) && got.pp[2] === '시험기록부', '실제 폴더 = 연도\\「번호 사업장 배출구」\\시험기록부', got && got.pp);
  const fin = await f.evaluate(async () => { await fbGoJob('#1'); await new Promise(r => setTimeout(r, 800)); return { path: FB.path, rows: [...document.querySelectorAll('#rdTree .fb-r.dir i')].filter(x => /^\d{2}\./.test(x.textContent)).length }; });
  chk(fin.rows >= got.want && fin.path.join('/') === got.pp.join('/'), '파인더가 그 실제 폴더를 열고 기록부 줄을 보여 줌', fin);
  const up = await f.evaluate(async () => { fbGo([]); await fbLoad(); return FB.items.map(x => x.name); });
  chk(up.includes(got.pp[0]) && !up.some(n => /^_/.test(n)), '파인더 맨 위 = LABVAULT 실제 폴더 (연도 폴더 보임 · _프로그램용 숨김)', up);
  // 시료채취·시험기록부 단계: 기본정보·기록부 목록은 안 보이고, 배출구 칸에 채취기록부 넣기·시험기록부 내려받기
  const s3 = await f.evaluate(() => { const vis = q => { const e = document.querySelector(q); return !!e && getComputedStyle(e).display !== 'none'; }; return { info: vis('#app > #infoPanel'), cards: vis('#app > #cards'), sp: !!document.querySelector('[data-rd-o] label[for="rdSpFile"]'), dl: document.querySelectorAll('[data-rd-o] .rv-r:not(.hd) [data-rd-get]').length === document.querySelectorAll('[data-rd-o] .rv-r:not(.hd)').length && !document.querySelector('[data-rd-o] [data-rd-dl]') }; });
  const dlp = p.waitForEvent('download', { timeout: 60000 }).catch(() => null); await f.click('[data-rd-o] .rv-r:not(.hd) [data-rd-get]'); const dl1 = await dlp; const dn = dl1 ? await f.evaluate(() => outName(rdFilesSafe()[0])) : '';   // 점검 도구는 한글 파일 이름을 못 읽어, 받기가 일어났는지와 프로그램이 붙이는 이름을 봄
  chk(!!dl1 && /^\d{6}_먼지_.*시험기록부\.xlsx$/.test(dn), '항목 줄 「받기」: 그 시험기록부 하나만 엑셀로 받음', dn);
  chk(!s3.info && !s3.cards && s3.sp && s3.dl, '시료채취·시험기록부 단계: 기본정보·기록부 목록 없음 · 채취기록부 넣기 · 줄마다 받기 있음', s3);
  const sk = await f.evaluate(async () => { await rdUse('#1'); const x = FILE_LIST.find(n => /황화수소/.test(n)), b0 = outDir(x); rdSkip('#1', 0); const b1 = outDir(x); rdSkip('#1', 0); return { b0, b1, b2: outDir(x) }; });
  chk(/^02\./.test(sk.b0) && /^01\./.test(sk.b1) && sk.b2 === sk.b0, '앞 물질을 제외하면 뒤 시험기록부 번호가 당겨짐 (02. → 01.), 다시 포함하면 원래대로', sk);
  const nv = await f.evaluate(async () => { const h = await LVShare.ready(false), p1 = rdFoldPath('#1'), p2 = p1.map(x => String(x).replace('(주)', '㈜')); const a = await LVShare.phys(h, p1); await LVShare.sub(h, p2, true); const b = await LVShare.phys(h, p2); const ys = (await LVShare.list(LVShare.raw(h), [a[0]])).filter(x => /가람/.test(x.name)).map(x => x.name); return { a: a && a[1], b: b && b[1], ys, diff: p1.join() !== p2.join() }; });
  chk(nv.diff && nv.a && nv.a === nv.b && nv.ys.length === 2, '사업장 이름 표기만 다르면(「㈜」·「(주)」) 같은 측정 폴더 (폴더가 둘 생기지 않음)', nv);
  const lf = await f.evaluate(async () => { const h = await LVShare.ready(false), R = LVShare.raw(h); await fbGoJob('#1'); await new Promise(r => setTimeout(r, 800)); const base = FB.path.slice();
    await LVShare.mkdir(R, base, () => {}, '임시폴더'); await LVShare.write(R, [...base, '임시폴더'], '메모.txt', new TextEncoder().encode('x')); FB.at = null; await fbLoad(); await new Promise(r => setTimeout(r, 600));
    const btn = document.querySelectorAll('#rdTree [data-fb-del]').length, k = FB.items.findIndex(x => x.name === '임시폴더'), kk = FB.items.findIndex(x => x.name === '시험기록부');
    document.querySelector(`#rdTree .fb-r[data-fb-i="${k}"]`).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 60, clientY: 300 })); const menu = [...document.querySelectorAll('#fbMenu [data-m]')].map(b => b.dataset.m); return { btn, k, kk, menu }; });
  if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_left.png' });
  const lf2 = await f.evaluate(async ({ k, kk }) => { document.querySelector('#fbMenu [data-m="del"]').click(); await new Promise(r => setTimeout(r, 1500)); const gone = !FB.items.some(x => x.name === '임시폴더'); return { gone, kept: true }; }, lf);
  chk(lf.btn > 0 && lf.k >= 0 && lf.menu.join() === 'open,rename,del,new' && lf2.gone && lf2.kept, '왼쪽 폴더 창: 오른쪽 단추 메뉴 · 삭제', { lf, lf2 });
  if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_in.png' });
  // 빈 기록부를 폴더에서 다시 읽어도 결과가 생기지 않음 (값을 넣지 않은 파일이 「불검출」이 되던 것)
  const blank = await f.evaluate(async () => { for (const k of Object.keys(FSEEN)) delete FSEEN[k]; for (let i = 0; i < 20 && (SHV.busy || SHV.pending); i++) await new Promise(r => setTimeout(r, 500)); await rdFolderScan(); return { ok: sendRows().filter(r => r.ok).length, on: Object.keys(entry.wb).filter(n => entry.wb[n] && entry.wb[n].on).length }; }).catch(e => ({ err: String(e) }));
  chk(blank.ok === 0 && blank.on === 0, '값을 넣지 않은 시험기록부는 폴더에서 다시 읽어도 결과가 되지 않음', blank);
  // 성적서 단계: 같은 화면, 단계 줄 아래 전체 너비
  await f.evaluate(() => rdSetStep('rep')); let rp = null;
  for (let i = 0; i < 60; i++) { await p.waitForTimeout(500); rp = await p.evaluate(() => { const r = document.querySelector('.frame[data-app="report"]'), l = document.querySelector('.frame[data-app="labform"]'), d = r.contentDocument, rb = r.getBoundingClientRect(), lb = l.getBoundingClientRect(), vis = q => { const e = d.querySelector(q); return !!e && e.getBoundingClientRect().height > 20; };
    return { rept: document.body.classList.contains('rept'), on: r.classList.contains('on'), tab: d.documentElement.classList.contains('lv-tab'), full: Math.abs(rb.width - lb.width) < 2 && rb.left === lb.left, below: Math.abs(rb.top - lb.bottom) < 3, lh: Math.round(lb.height), ed: vis('.editor'), pv: vis('.previewcol'), no: (d.querySelector('#f-issueNo') || {}).value || '' }; }).catch(() => null); if (rp && rp.rept && rp.on && rp.ed && rp.pv) break; }
  chk(rp && rp.rept && rp.on && rp.tab && rp.full && rp.below && rp.lh < 420 && rp.ed && rp.pv, '「성적서」 단계: 단계 줄 아래 전체 너비로 성적서 수정·미리보기 (같은 화면)', rp);
  await p.waitForTimeout(1500); if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_rep.png' });
  await f.click('.rp-st [data-rd-use="#2"]'); let rp2 = null; for (let i = 0; i < 40; i++) { await p.waitForTimeout(500); rp2 = await p.evaluate(() => { const d = document.querySelector('.frame[data-app="report"]').contentDocument; return { rept: document.body.classList.contains('rept'), t: (d.querySelector('#f-stack') || {}).value || '', h: d.querySelector('#editTitle') ? d.querySelector('#editTitle').textContent : '' }; }).catch(() => null); if (rp2 && rp2.rept && /#?2/.test(rp2.t)) break; }
  chk(rp2 && rp2.rept && /2/.test(rp2.t) && !/1/.test(rp2.t), '성적서 단계에서 배출구를 바꾸면 그 배출구 성적서로 바뀜', rp2);
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  const off = await p.evaluate(() => { const l = document.querySelector('.frame[data-app="labform"]').getBoundingClientRect(); return { rept: document.body.classList.contains('rept'), h: Math.round(l.height), ih: innerHeight }; });
  chk(!off.rept && off.h > off.ih - 80, '성적서 단계를 떠나면 원래 화면으로', off);
  await f.evaluate(() => { scrollTo(0, 0); rdSetStep('in'); }); await p.waitForTimeout(900); await p.screenshot({ path: process.argv[3] + '_3in.png' });
  await f.evaluate(() => scrollTo(0, 9999)); await p.waitForTimeout(400); await p.screenshot({ path: process.argv[3] + '_3in2.png' });
  await f.evaluate(() => { scrollTo(0, 0); rdSetStep('ck'); }); await p.waitForTimeout(1200); await p.screenshot({ path: process.argv[3] + '_4ck.png' });
  await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(3500); await p.screenshot({ path: process.argv[3] + '_5rep.png' });
  await p.evaluate(() => { const d = document.querySelector('.frame[data-app="report"]').contentDocument; const e = d.querySelector('#itemTable'); if (e) e.scrollIntoView({ block: 'start' }); }); await p.waitForTimeout(800); await p.screenshot({ path: process.argv[3] + '_5rep2.png' });
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  for (const [h, n] of [['#qa', '6qa'], ['#std', '7std'], ['#set', '8set'], ['#rep=reports', '9reports'], ['#rep=', '9rep']]) { await go(h); await p.waitForTimeout(1500); await p.screenshot({ path: process.argv[3] + '_' + n + '.png' }); }
  await go('#'); await p.waitForTimeout(800); await p.click('#menuBtn, [aria-label="메뉴"], button:has-text("메뉴")').catch(() => {}); await p.waitForTimeout(500); await p.screenshot({ path: process.argv[3] + '_0menu.png' }); await p.keyboard.press('Escape'); await p.mouse.click(900, 500).catch(() => {});
  // 진행 중인 측정 삭제 (홈)
  await go('#'); await p.waitForSelector('[data-cur-del]', { timeout: 20000 });
  if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_home.png' });
  await p.click('[data-cur-del]'); let del = null;
  for (let i = 0; i < 40; i++) { del = await p.evaluate(async () => { const r = await navigator.storage.getDirectory(), out = []; try { const y = await r.getDirectoryHandle(String(new Date().getFullYear())); for await (const [n, x] of y.entries()) if (x.kind === 'directory' && /^(\d+\. |채취 |분석 전 )/.test(n)) out.push(n); } catch (e) {} return { dirs: out, cur: !!document.querySelector('[data-cur-del]') }; }); if (!del.dirs.length && !del.cur) break; await p.waitForTimeout(500); }
  chk(del && !del.dirs.length && !del.cur, '홈 「삭제」 → 진행 중인 측정과 서버의 측정 폴더가 지워짐', del);
  chk(!errs.length, '화면 오류 없음', errs);
  for (const l of ok) console.log('  ✓ ' + l); for (const l of bad) console.log('  ✕ ' + l); console.log('get_all: 시험 통과 ' + ok.length + '/' + (ok.length + bad.length));
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})();
