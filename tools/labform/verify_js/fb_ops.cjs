// 시험기록부 왼쪽 폴더 칸: 대소문자만 다른 이름 바꾸기 · 두 번 누름 · 같은 이름 파일 넣기 (이름은 모두 지어낸 것)
//   node verify_js/fb_ops.cjs work/rounds/final/시험기록부.html <빈 임시 폴더>
//   ① 윈도 폴더처럼 대소문자를 가리지 않을 때 memo.txt → MEMO.txt, raw → RAW 로 바꿔도 파일·폴더가 지워지지 않음
//   ② 기록부 줄을 두 번 누르면 원래 프로그램으로 엶 · csv 를 두 번 눌러도 새 탭은 하나만
//   ③ 같은 이름 파일을 넣으면 덮기 전에 한 번 물음
const { chromium, fs, path, start, pc, saved, typeIn, newRound, DUST, DUSTV } = require('./_pc2.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 500))); };
(async () => {
  const [html, tmp] = process.argv.slice(2); const root = path.join(tmp, 'LABVAULT'); fs.rmSync(root, { recursive: true, force: true }); const S = start(html, root, { caseInsensitive: true });
  const b = await chromium.launch(); let say = '', yes = true;
  try {
    const A = await pc(b, S, 'A', { dialog: d => d.type() === 'prompt' ? say : yes });
    await A.evaluate(() => { window.__opens = []; window.open = u => { window.__opens.push('open:' + String(u).slice(0, 20)); return null; }; window.__toasts = []; const o = window.toast; window.toast = function (m) { window.__toasts.push(String(m)); return o.apply(this, arguments); }; });
    await newRound(A, '오설록'); const t0 = await A.evaluate(() => SHV.at || 0);
    await typeIn(A, DUST, DUSTV); await A.evaluate(() => shAuto(50)); await saved(A, t0);
    await A.evaluate(() => rdSetStep('in')); await A.waitForSelector('#rdTree');
    const mname = fs.readdirSync(path.join(root, '2026')).find(n => /가람/.test(n)), md = path.join(root, '2026', mname), kd = path.join(md, '시험기록부');
    fs.writeFileSync(path.join(kd, 'memo.txt'), 'MEMO-DATA'); fs.mkdirSync(path.join(kd, 'raw'), { recursive: true }); fs.writeFileSync(path.join(kd, 'raw', 'peak.csv'), 'PEAK-DATA'); fs.writeFileSync(path.join(kd, '다른.txt'), 'OTHER');
    const go = async p => { await A.evaluate(p => { fbGo(p); return fbLoad(); }, p); await A.waitForTimeout(500); };
    const rowOf = n => A.evaluate(n => FB.items.findIndex(x => x.name === n), n);
    const here = () => fs.readdirSync(kd).filter(n => !/^_/.test(n));
    const KD = ['2026', mname, '시험기록부'];
    // ① 대소문자만 바꿈
    await go(KD); say = 'MEMO.txt'; await A.evaluate(k => fbRename(k), await rowOf('memo.txt')); await A.waitForTimeout(800);
    ok(here().includes('memo.txt') && fs.readFileSync(path.join(kd, 'memo.txt'), 'utf8') === 'MEMO-DATA', '① memo.txt → MEMO.txt: 파일이 그대로 남음', here());
    ok((await A.evaluate(() => window.__toasts.slice(-1)[0] || '')).includes('대소문자'), '① 대소문자만 다른 이름은 못 바꾼다고 알림', await A.evaluate(() => window.__toasts.slice(-2)));
    await go(KD); say = 'RAW'; await A.evaluate(k => fbRename(k), await rowOf('raw')); await A.waitForTimeout(800);
    ok(fs.existsSync(path.join(kd, 'raw', 'peak.csv')) && fs.readFileSync(path.join(kd, 'raw', 'peak.csv'), 'utf8') === 'PEAK-DATA', '① raw → RAW: 폴더와 안의 파일이 그대로 남음', here());
    await go(KD); say = '다른.TXT'; await A.evaluate(k => fbRename(k), await rowOf('memo.txt')); await A.waitForTimeout(800);
    ok(fs.readFileSync(path.join(kd, '다른.txt'), 'utf8') === 'OTHER' && here().includes('memo.txt'), '① 대소문자만 다른 남의 이름으로도 덮지 않음', here());
    await go(KD); say = '메모 새이름'; await A.evaluate(k => fbRename(k), await rowOf('memo.txt')); await A.waitForTimeout(1000);
    ok(here().includes('메모 새이름.txt') && !here().includes('memo.txt') && fs.readFileSync(path.join(kd, '메모 새이름.txt'), 'utf8') === 'MEMO-DATA', '① 보통 이름 바꾸기는 그대로 됨 (확장자 붙임)', here());
    // ② 두 번 누름
    await require('./_sp_make.cjs').blank(A);
    fs.writeFileSync(path.join(kd, '기기 #2 (재분석).csv'), 'a,b'); await go(KD);
    const dbl = async sel => { S.log.length = 0; await A.evaluate(() => { window.__opens.length = 0; }); const n = await A.locator(sel).count(); if (n) await A.locator(sel).first().dblclick(); await A.waitForTimeout(1500);
      return { n, osOpen: S.log.filter(l => /^OPEN /.test(l)).map(l => l.slice(-30)), opens: await A.evaluate(() => window.__opens.slice()) }; };
    await A.evaluate(async () => { for (const x of FB.items.filter(x => x.dir && /^\d{2}\./.test(x.name))) FB.xp.add([...x.at, x.name].join('/')); FB.at = null; await fbLoad(); });   // 항목 폴더를 펼침
    let r = await dbl('#rdTree .fb-r.file:has-text(".xlsx")');
    ok(r.n > 0 && r.osOpen.length === 1 && /\.xlsx$/.test(r.osOpen[0]), '② 항목 폴더의 엑셀을 두 번 누르면 그 엑셀을 원래 프로그램으로 엶 (한 번만)', r);
    await go(KD); r = await dbl('#rdTree .fb-r[data-fb-i]:has-text("기기 #2")');
    ok(r.osOpen.length === 1 && /재분석\)\.csv$/.test(r.osOpen[0]) && r.opens.length <= 1, '② csv 를 두 번 눌러도 새 탭은 하나 · 원래 프로그램으로 한 번 엶', r);
    // ③ 같은 이름 파일 넣기
    const put = list => A.evaluate(async ([list, dir]) => { await fbPut(list.map(([n, t]) => new File([t], n)), dir); }, [list, KD]);
    let d0 = A.__dlg.length; yes = false; await put([['다른.txt', 'NEW']]); await A.waitForTimeout(500);
    ok(fs.readFileSync(path.join(kd, '다른.txt'), 'utf8') === 'OTHER' && A.__dlg.length === d0 + 1 && /이미 있습니다/.test(A.__dlg[d0]), '③ 같은 이름: 묻고, 「취소」면 그대로 둠', A.__dlg.slice(d0));
    d0 = A.__dlg.length; yes = true; await put([['다른.txt', 'NEW'], ['메모 새이름.txt', 'NEW2'], ['처음.txt', 'FIRST']]); await A.waitForTimeout(500);
    ok(fs.readFileSync(path.join(kd, '다른.txt'), 'utf8') === 'NEW' && fs.readFileSync(path.join(kd, '처음.txt'), 'utf8') === 'FIRST' && A.__dlg.length === d0 + 1, '③ 여러 개가 겹쳐도 한 번만 묻고, 「확인」이면 바꿔 넣음', A.__dlg.slice(d0));
    d0 = A.__dlg.length; await put([['새로.txt', 'N']]); await A.waitForTimeout(500);
    ok(fs.existsSync(path.join(kd, '새로.txt')) && A.__dlg.length === d0, '③ 새 이름은 묻지 않고 넣음', A.__dlg.slice(d0));
    ok(!A.__errs.length, '화면 오류 없음', A.__errs.slice(0, 3));
  } catch (e) { fail++; console.log('✕ 시험 중 예외 ' + String(e).slice(0, 700)); }
  console.log(`fb_ops: 시험 통과 ${pass}/${pass + fail}`); await b.close(); S.close(); process.exit(fail ? 1 : 0);
})();
