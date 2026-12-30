// LABVAULT 한 흐름 시험 (tools/suite/공유폴더.md): 브라우저 안 폴더(OPFS)를 K:\협업 문서함\LABVAULT 대신 골라
//   ① 처음 화면 = 저장 위치 줄 + 새 측정 + 사업장 (따로 된 「공유 폴더」 화면·프로그램 카드 없음) ② 폴더 고르기 → 사업장 폴더가 보임
//   ③ 사업장 → 회차 「열기」 → 시험기록부에서 그 회차가 열리고 위 막대에 사업장 › 회차 · ①②③ 단계 ④ 처음 화면에 엑셀 끌어 놓기 → 지금 회차 채취기록부로 읽음
//   ⑤ ③ 성적서 단계 → 성적서 프로그램 ⑥ 회차 「파일」 → 그 회차 폴더 ⑦ 예전 판 측정 열기 ⑧ 화면 오류 없음
//   node verify_js/share_vault.cjs <LABVAULT.html> <스택파일럿 견본 폴더(manifest.json)>
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const http = require('http');
(async () => {
  const [html, spDir] = process.argv.slice(2);
  if (!html || !spDir) { console.log('쓰는 법: node verify_js/share_vault.cjs <LABVAULT.html> <견본 폴더>'); process.exit(2); }
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const man = JSON.parse(fs.readFileSync(path.join(spDir, 'manifest.json'), 'utf8'));
  const log = man.files.find(f => /samplinglog-open/.test(f.rel)).rel;
  const b64 = rel => fs.readFileSync(path.join(spDir, rel)).toString('base64');
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1360, height: 860 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); }); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { setInterval(() => { if (typeof sideToggle === 'function' && document.body && document.body.classList.contains('sideoff')) sideToggle(); }, 80); window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__lvTestBackup = async () => (await navigator.storage.getDirectory()).getDirectoryHandle('백업시험', { create: true }); });
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 240)));
  const frameBy = async title => { const h = await p.waitForSelector(`iframe[title="${title}"]`, { state: 'attached', timeout: 120000 }); return h.contentFrame(); };
  const waitIn = async (title, src, ms = 60000) => { const f = await frameBy(title); const t = Date.now(); while (Date.now() - t < ms) { try { const v = await f.evaluate(new Function('return (' + src + ')')); if (v) return v; } catch (e) {} await p.waitForTimeout(300); } return null; };
  await p.goto(url); await p.waitForSelector('#vault');
  await p.evaluate(async () => {
    const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true });
    const put = async (parts, name, data) => { let d = LVShare.view(root); for (const x of parts) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle(name, { create: true })).createWritable(); await w.write(data); await w.close(); };
    const R = ['견본산업(주)', '2026-11-20 회차'];
    await put([...R, '_프로그램용'], '회차.json', JSON.stringify({ app: '시험기록부', id: 'Rtest1', site: '견본산업(주)', permit: null, stacks: ['S9', 'S10'] }));
    for (const s of ['S9', 'S10']) await put([...R, '시험기록부', s, '_프로그램용'], '측정.json', JSON.stringify({ app: '시험기록부', id: 'J' + s, round: 'Rtest1', who: '다른사람', saved: '2026-11-20T09:00:00Z', head: { date: '2026-11-20', site: '견본산업(주)', stack: s, files: [] }, info: { site: '견본산업(주)', stack: s, sample: '2026-11-20' }, entry: {} }));
    await put(['견본산업(주)', '시험기록부', '2026-10-02 S7', '_프로그램용'], '측정.json', JSON.stringify({ app: '시험기록부', who: '다른사람', head: { date: '2026-10-02', site: '견본산업(주)', stack: 'S7', files: [] }, info: { site: '견본산업(주)', stack: 'S7', sample: '2026-10-02' }, entry: {} }));
    await put(['가람산업(주)', '허가증'], '새허가증.pdf', '%PDF-1.4 test');
    await put(['가람산업(주)', '허가증', '_프로그램용'], '허가증.json', JSON.stringify({ saved: '2026-11-01T00:00:00Z', permit: { site: '가람산업(주)', fileName: '허가증.pdf', stacks: [] } }));
  });
  // ①
  const home = await p.evaluate(() => ({ cards: !!document.querySelector('#cards, .sp-card, #folderView, #shareModal'), words: /공유 폴더/.test(document.body.innerText), vault: document.querySelector('#vault').innerText, nw: !!document.querySelector('#newDrop #newFile'), bar: document.querySelector('.whead, .step') ? 'tabs' : 'none', round: [...document.querySelectorAll('.mtop *, .side *, .doc *')].filter(e => /50%|999/.test(getComputedStyle(e).borderRadius)).length }));
  chk(!home.cards && !home.words && /K:\\협업 문서함\\LABVAULT/.test(home.vault) && /서버/.test(home.vault) && /연결/.test(home.vault) && home.nw && home.bar === 'none' && home.round === 0, '처음 화면: 서버 K:\\협업 문서함\\LABVAULT · 새 측정 · 「공유 폴더」 화면·카드·동그라미 없음', home);
  // ②
  await p.click('#vault [data-vault]'); await p.waitForSelector('.site');
  const sites = await p.$$eval('.site', x => x.map(e => (e.querySelector('b') || e).textContent.trim())), vt = await p.$eval('.srvline[data-vault]', e => e.innerText) + (await p.$('#vault') ? ' · 줄 남음' : '');
  chk(sites.includes('견본산업(주)') && sites.includes('가람산업(주)') && vt === '서버 연결됨', '서버 연결 → 사업장 폴더 목록 · 왼쪽 「서버 연결됨」', { sites, vt });
  // 새 사업장 폴더 (이름은 prompt → 대화창 자동 응답 '시험자')
  await p.click('.side [data-side-more]'); await p.click('#newSite'); await p.waitForFunction(() => /#site=/.test(location.hash));
  const ns = await p.evaluate(async () => { const r = LVShare.view(await navigator.storage.getDirectory()); try { const d = await r.getDirectoryHandle('시험자'); await d.getDirectoryHandle('허가증'); return true; } catch (e) { return false; } });
  chk(ns, '「+ 새 사업장 폴더」 → 서버에 사업장 폴더(안에 허가증)', ns);
  await p.waitForSelector('[data-files-site]'); await p.click('[data-files-site]'); await p.waitForSelector('#fw:not([hidden]) .fw-it, #fw:not([hidden]) .fw-row');
  chk(await p.evaluate(() => !document.querySelector('#fw').hidden && !document.querySelector('#fsWin .lvfs')), '사업장 「파일」 → 예전 목록 대신 파인더가 열림');
  if (await p.evaluate(() => !document.querySelector('#fw').classList.contains('dock'))) await p.click('#fwX');
  await p.click('#crumb button[data-go=""]'); await p.waitForSelector('.site');
  const rd = await p.evaluate(async () => { const r = await navigator.storage.getDirectory(); for await (const [n] of r.entries()) if (n === '읽어보기.txt') return true; return false; });
  chk(rd, '폴더 맨 위 읽어보기.txt (프로그램이 만듦)');
  // ③
  await p.click('.site:has-text("견본산업(주)")'); await p.waitForSelector('.rounds [data-open-round="0"]');
  const rows = await p.$$eval('.rounds tbody tr', x => x.map(e => e.innerText.replace(/\s+/g, ' ')));
  chk(/26\. 11\. 20\./.test(rows[0]) && /S9/.test(rows[0]) && /S10/.test(rows[0]) && rows.some(r => /예전 판/.test(r)) && /#site=/.test(p.url()), '사업장 → 회차 목록 (예전 판 측정도)', rows);
  await p.click('.rounds [data-open-round="0"]');
  const r1 = await waitIn('시험기록부', "typeof RD !== 'undefined' && RD && RD.id === 'Rtest1' && { st: RD.stacks, cur: RD.cur }");
  chk(r1 && r1.st.join() === 'S9,S10' && /#work$/.test(p.url()), '회차 「열기」 → 시험기록부에 회차(배출구 2개)', r1);
  await p.waitForTimeout(400);
  const bar = await p.evaluate(() => ({ crumb: document.querySelector('#crumb').innerText.replace(/\s+/g, ' '), steps: document.querySelectorAll('.step, .whead').length, fw: !!document.querySelector('#fwOpen'), reps: [...document.querySelectorAll('.side [data-rep]')].map(b => b.dataset.rep).join() }));
  chk(/견본산업\(주\)/.test(bar.crumb) && /26\. 11\. 20\. 측정/.test(bar.crumb) && bar.steps === 0 && bar.fw && bar.reps === 'reports,permits,master,editions', '주소 칸: 홈 › 사업장 › 측정 · 단계 탭 없음 · 왼쪽에 폴더·성적서 메뉴', bar);
  const hid = await (await frameBy('시험기록부')).evaluate(() => { const b = document.querySelector('#btnShare'); return !b || !b.offsetParent; });
  chk(hid, '틀 안 시험기록부의 따로 된 폴더 단추 숨김');
  // ④
  // 내려받기
  if (await p.evaluate(() => !document.querySelector('#sideMore').classList.contains('open'))) await p.click('.side [data-side-more]');   // 「시험기록부 내려받기」는 「더 보기」 안
  await p.click('.side [data-dl]'); await p.waitForSelector('#dlMenu:not([hidden]) [data-dlk="all"]');
  const mi = await p.$$eval('#dlMenu [data-dlk]', x => x.map(e => e.dataset.dlk));
  const [dl] = await Promise.all([p.waitForEvent('download', { timeout: 180000 }), p.click('#dlMenu [data-dlk="stack"]')]);
  const zb = fs.readFileSync(await dl.path()), zt = zb.toString('latin1');   // 시험 브라우저는 blob 내려받기 이름을 「download」로 줌 → 내용으로 확인
  chk(mi.join().startsWith('stack,all,pick') && zb.slice(0, 2).toString() === 'PK' && !zb.includes(Buffer.from('기준표_')) && !zb.includes(Buffer.from('수정내역_')), '왼쪽 「시험기록부 내려받기」 → 지금 배출구 시험기록부 ZIP(기록부 엑셀만) · 19종 전체 · 하나씩', { mi, n: zb.length, pk: zt.slice(0, 2) });
  await p.click('#crumb button[data-go=""]'); await p.waitForSelector('#newDrop');
  await p.waitForSelector('[data-auto-permit]', { timeout: 20000 }).catch(() => {});
  const cur = await p.$eval('#lv', e => e.innerText.replace(/\s+/g, ' '));
  chk(/진행 중인 측정/.test(cur) && /견본산업/.test(cur) && /S9/.test(cur) && /S10/.test(cur) && /이어서 하기/.test(cur), '홈 「진행 중인 측정」 표 (배출구·결과·성적서)', cur.slice(0, 300));
  chk(/새로 들어온 파일/.test(cur) && /새허가증\.pdf/.test(cur) && await p.$('[data-auto-permit]'), '탐색기로 허가증 폴더에 넣은 PDF → 홈 「새로 들어온 파일」에 저절로', cur.slice(0, 300));
  const side = await p.$eval('.side', e => e.innerText.replace(/\s+/g, ' '));
  chk(/진행 중/.test(side) && /견본산업\(주\)/.test(side) && /성적서/.test(side), '왼쪽 나무: 진행 중 · 단계 · 사업장', side.slice(0, 200));
  await p.evaluate(b => { const dt = new DataTransfer(); dt.items.add(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], '받은_통합기록부.xlsx')); document.querySelector('#home').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, b64(log));
  const r2 = await waitIn('시험기록부', "typeof spState !== 'undefined' && spState && spState.m && !spState.busy && { n: spState.parsed.length, name: spState.raw[0].name }");
  chk(r2 && r2.name === '받은_통합기록부.xlsx' && /#work$/.test(p.url()), '처음 화면에 엑셀 끌어 놓기 → 지금 회차 채취기록부로 읽음', r2);
  await (await frameBy('시험기록부')).evaluate(() => { spState = null; closeModal(); });
  // 폴더에 넣으면 저절로: 회차 채취기록부 폴더에 엑셀을 넣음 (탐색기로 넣은 것과 같음)
  await p.evaluate(async b => { let d = LVShare.view(await navigator.storage.getDirectory()); for (const x of ['견본산업(주)', '2026-11-20 회차', '채취기록부']) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle('폴더에넣음.xlsx', { create: true })).createWritable(); await w.write(Uint8Array.from(atob(b), c => c.charCodeAt(0))); await w.close(); }, b64(log));
  const r4 = await waitIn('시험기록부', "typeof spState !== 'undefined' && spState && spState.m && !spState.busy && spState.raw[0].name", 40000);
  chk(r4 === '폴더에넣음.xlsx', '탐색기로 회차 채취기록부 폴더에 넣은 엑셀 → 저절로 읽어 넣기 창', r4);
  await (await frameBy('시험기록부')).evaluate(() => { spState = null; closeModal(); });
  // ⑤
  await p.click('.side [data-rep="reports"]');
  const rp = await waitIn('성적서', "typeof __inboxState === 'function' && __inboxState().ready && location.hash === '#reports' && location.hash");
  const vis = await p.evaluate(() => { const f = document.querySelector('iframe[title="성적서"]'); return f.classList.contains('on') && !document.querySelector('iframe[title="시험기록부"]').classList.contains('on') && getComputedStyle(f.contentDocument.querySelector('.topbar')).display === 'none'; });
  chk(rp && vis && /#rep=reports$/.test(p.url()), '왼쪽 「발급한 성적서」 → 같은 화면 안에 성적서 목록 (따로 된 위 막대 없음)', { rp, vis });
  // 폴더 창: 아이콘 보기에서 폴더 안으로 들어감 · 정렬 · 검색 · 끌어 놓기 등록 · PC별 보기 설정
  await p.click('#fwOpen'); await p.waitForSelector('#fw:not([hidden]) .fw-it');
  await p.click('[data-fw-view="icons"]'); await p.waitForSelector('#fw .fw-grid .fw-it');
  await p.dblclick('#fw .fw-grid .fw-it:has-text("2026")'); await p.waitForFunction(() => /2026/.test(document.querySelector('#fwPath').innerText) && [...document.querySelectorAll('#fw .fw-grid .fw-it')].some(e => /견본산업\(주\) S9/.test(e.innerText)));
  chk(true, '폴더 창 아이콘 보기: 두 번 누르면 폴더 안으로 들어감');
  await p.evaluate(() => { const dt = new DataTransfer(); dt.items.add(new File(['abc'], 'memo_test.txt')); document.querySelector('#fwBody').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); });
  let reg = false; for (let t = 0; t < 40 && !reg; t++) { reg = await p.evaluate(async () => { try { const r = await navigator.storage.getDirectory(); await (await r.getDirectoryHandle('2026')).getFileHandle('memo_test.txt'); return true; } catch (e) { return false; } }); if (!reg) await p.waitForTimeout(250); }
  chk(reg, '폴더 창에 파일 끌어 놓기 → 보고 있던 서버 폴더에 등록', reg);
  await p.click('[data-fw-up="0"]'); await p.waitForTimeout(400);
  await p.fill('#fwQ', 'memo_test'); await p.waitForFunction(() => [...document.querySelectorAll('#fw .fw-it, #fw .fw-row')].some(e => /memo_test\.txt/.test(e.innerText)), null, { timeout: 15000 }).catch(() => {});
  const fq = await p.$$eval('#fw .fw-it, #fw .fw-row:not(.hd)', x => x.map(e => e.innerText.replace(/\s+/g, ' ')));
  chk(fq.some(t => /memo_test\.txt/.test(t)), '폴더 창 검색: 아래 폴더까지 찾음', fq.slice(0, 5));
  await p.fill('#fwQ', ''); await p.selectOption('#fwSort', 'date'); await p.click('[data-fw-view="list"]'); await p.waitForSelector('#fw .fw-list');
  const pref = await p.evaluate(() => JSON.parse(localStorage.getItem('lv-folder-v1') || '{}'));
  chk(pref.view === 'list' && pref.sort === 'date' && await p.$$eval('#fwSort option', x => x.map(o => o.value).join()) === 'name,date,no', '폴더 창 보기·정렬(가나다·날짜·성적서 번호)은 이 PC에 기억', pref);
  if (await p.evaluate(() => !document.querySelector('#fw').classList.contains('dock'))) await p.click('#fwX');
  await p.evaluate(() => { location.hash = '#site=' + encodeURIComponent('견본산업(주)'); });
  // ⑥
  await p.waitForSelector('.rounds [data-files="0"]'); await p.click('.rounds [data-files="0"]');
  await p.waitForFunction(() => /(?:분석 전|채취 (전|[\d. ]+)) ?견본산업\(주\)/.test(document.querySelector('#fwPath').innerText) && [...document.querySelectorAll('#fw .fw-it, #fw .fw-row')].some(e => /시험기록부/.test(e.innerText)));
  chk(true, '회차 「파일」 → 파인더가 그 측정 폴더에서 열림 (탐색기와 같은 폴더)');
  if (await p.evaluate(() => !document.querySelector('#fw').classList.contains('dock'))) await p.click('#fwX');
  // ⑦
  await p.click('.rounds [data-open-old="0"]');
  const r3 = await waitIn('시험기록부', "info.stack === 'S7' && SHV.path && SHV.path.join('/')");
  chk(r3 === '견본산업(주)/시험기록부/2026-10-02 S7', '예전 판 측정 열기', r3);
  // 고친 기준은 서버 _공통\기준.json 하나 (모든 PC가 같이 씀)
  const lf = await frameBy('시험기록부');
  const ek = await lf.evaluate(() => { const k = key(DATA[0]); edits = cleanEdits({ [k]: { unit: 'TEST단위' } }); save(); return k; });
  await p.waitForTimeout(2500);
  const sj = await p.evaluate(async () => { try { const r = LVShare.view(await navigator.storage.getDirectory()); const f = await (await (await r.getDirectoryHandle('_공통')).getFileHandle('기준.json')).getFile(); return JSON.parse(await f.text()); } catch (e) { return null; } });
  chk(sj && sj.edits && sj.edits[ek] && sj.edits[ek].unit === 'TEST단위', '고친 기준 → 서버 _공통\\기준.json에 저장', sj && Object.keys(sj.edits || {}));
  await p.evaluate(async k => { const r = LVShare.view(await navigator.storage.getDirectory()); const w = await (await (await r.getDirectoryHandle('_공통')).getFileHandle('기준.json')).createWritable(); await w.write(JSON.stringify({ saved: '2999-01-01T00:00:00Z', edits: { [k]: { unit: '다른PC단위' } }, editions: [] })); await w.close(); }, ek);
  const pulled = await lf.evaluate(async k => { await cfgPull(); return edits[k] && edits[k].unit; }, ek);
  chk(pulled === '다른PC단위', '다른 PC가 고친 기준 → 이 PC도 가져옴', pulled);
  const sitesNow = await p.evaluate(() => Object.keys(SITES || {}));
  chk(!sitesNow.includes('_공통'), '_공통 폴더는 사업장 목록에 안 뜸', sitesNow);
  // 백업 폴더 (서버 말고 한 벌 더)
  await p.evaluate(() => { location.hash = '#set'; }); await p.waitForSelector('#bkSide');
  const setTxt = await p.$eval('#lv', e => e.innerText.replace(/\s+/g, ' '));
  chk(/설정/.test(setTxt) && /백업 폴더/.test(setTxt) && /사용자 이름/.test(setTxt) && /성적서 미리보기 자동/.test(setTxt) && /개정 이력/.test(setTxt), '설정 화면: 서버 · 백업 폴더 · 화면 · 성적서·기준', setTxt.slice(0, 200));
  await p.click('#bkSide');
  let bk = null; for (let t = 0; t < 60 && !bk; t++) { bk = await p.evaluate(async () => { try { const r = await navigator.storage.getDirectory(), b = await r.getDirectoryHandle('백업시험'); let d = b; for (const x of ['_프로그램용', '회차', '견본산업(주) 2026-11-20 회차', '_프로그램용']) d = await d.getDirectoryHandle(x); await d.getFileHandle('회차.json'); let self = false; try { await b.getDirectoryHandle('백업시험'); self = true; } catch (e) {} await b.getFileHandle('_백업기록.json'); return { self }; } catch (e) { return false; } }); if (!bk) await p.waitForTimeout(1000); }
  chk(bk && !bk.self, '「백업 폴더 정하기」 → 서버 전체가 백업 폴더로 복사 (백업 폴더 자신은 안 넣음)', bk);
  await p.waitForSelector('#bkLbl'); const bl = await p.$eval('#bkLbl', e => e.textContent);
  chk(/^백업: 백업시험/.test(bl), '설정에 백업 상태', bl);
  chk(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(ok.map(x => '✔ ' + x).join('\n')); if (bad.length) console.log(bad.map(x => '✖ ' + x).join('\n'));
  console.log(`share_vault: 시험 통과 ${ok.length}/${ok.length + bad.length}`);
  await b.close(); srv.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
