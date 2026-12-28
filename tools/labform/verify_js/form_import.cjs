// 채운 시험기록부 엑셀 넣기 (v2.9.0): 값 넣기 화면 없이 양식 엑셀을 그대로 읽음 · 양식이 맞지 않으면 알림
//   node verify_js/form_import.cjs <시험기록부.html> <스택파일럿 견본 폴더>
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'); const path = require('path'); const fs = require('fs'); const os = require('os');
(async () => {
  const [html, dir] = process.argv.slice(2);
  const b = await chromium.launch(); const p = await b.newPage(); p.on('dialog', d => d.accept());
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') console.log('CONSOLE', m.text().slice(0, 500)); });
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 400)));
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  const files = await p.evaluate(() => FILE_LIST.filter(f => ENTRY[f] && unitsOf(f).length));
  chk(files.length === 19, '기록부 19종 모두 값 칸 지도 있음', files.length);
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'fi-'));
  // 1) 19종: 값을 넣어 내려받은 파일을 다시 읽으면 같은 기록부·같은 값
  let firstFile = null;
  for (const f of files.slice(0, +process.env.N || 99)) {
    const r = await p.evaluate(async f => {
      newJob(true); info.site = '가람산업(주)'; info.stack = '#1'; info.sample = '2026-12-10'; info.receipt = '2026-12-10'; save();
      const set = {}; let i = 0;
      const pol = unitsOf(f).some(u => u.fld.pol === 'sample') ? 'sample' : 'constant';
      for (const u of unitsOf(f)) { if (u.fld.g === 'name' || u.fld.pol !== pol) continue; const v = String(Number((1.5 + (i++ % 40) * 0.37).toFixed(2))); entSet(f, u.c, v); set[u.c] = v; }
      const bytes = await buildFile(f);
      newJob(true);
      const R = await formRead(f, bytes); if (!R.ok) return { ok: false, err: R.err, detail: R.detail };
      const got = Object.fromEntries(R.vals); const diff = Object.keys(set).filter(c => Number(got[c]) !== Number(set[c]));
      return { ok: true, f: R.f, n: Object.keys(set).length, diff: diff.slice(0, 5).map(c => [c, set[c], got[c]]), lab: R.chk.n, labBad: R.chk.bad.slice(0, 4), nb: R.chk.bad.length, date: R.date, target: R.target, b64: f === FILE_LIST.find(x => /먼지/.test(x)) ? btoa(Array.from(bytes, c => String.fromCharCode(c)).join('')) : null };
    }, f);
    chk(r.ok && r.f === f && r.n > 0 && !r.diff.length, `${path.basename(f)}: 내려받은 파일 → 같은 기록부·값 ${r.n}칸 같음`, r);
    chk(r.ok && r.lab >= 5 && r.nb === 0, `${path.basename(f)}: 이름표 ${r.lab}곳 모두 같음`, { lab: r.lab, nb: r.nb, bad: r.labBad });
    chk(r.ok && r.date === '2026-12-10' && /가람산업/.test(r.target || ''), `${path.basename(f)}: 채취일·대상 읽음`, { d: r.date, t: r.target });
    if (r.b64) { firstFile = path.join(tmp, 'dust_filled.xlsx'); fs.writeFileSync(firstFile, Buffer.from(r.b64, 'base64')); }
  }
  // 2) 빈 양식 그대로: 읽히고 예시 값이 있다고 알림
  const t0 = await p.evaluate(async () => { const f = FILE_LIST.find(x => /먼지/.test(x)); const R = await formRead('x.xlsx', b64u8(FILES[f])); return { ok: R.ok, f: R.f === f, same: R.same, nb: R.chk && R.chk.bad.length }; });
  chk(t0.ok && t0.f && t0.same > 0 && t0.nb === 0, '빈 양식 그대로: 읽고 예시 값 칸 수를 알림', t0);
  // 3) 양식이 맞지 않음: 시트 이름 바꿈 · 이름표 바꿈 · 시험기록부 아님
  const w = await p.evaluate(async () => {
    const f = FILE_LIST.find(x => /먼지/.test(x)), out = {};
    let z = await JSZip.loadAsync(b64u8(FILES[f])); let wb = await z.file('xl/workbook.xml').async('string'); const sh = formSheets(f)[0];
    z.file('xl/workbook.xml', wb.replace(`name="${sh}"`, 'name="바꾼이름"')); let R = await formRead('a.xlsx', await z.generateAsync({ type: 'uint8array' })); out.a = { ok: R.ok, form: R.form, err: R.err, d: R.detail };
    z = await JSZip.loadAsync(b64u8(FILES[f])); let ss = await z.file('xl/sharedStrings.xml').async('string');
    z.file('xl/sharedStrings.xml', ss.replace(/<t([^>]*)>([^<]{2,})<\/t>/g, (m, a, s) => `<t${a}>다른${s}</t>`)); R = await formRead('b.xlsx', await z.generateAsync({ type: 'uint8array' })); out.b = { ok: R.ok, form: R.form, err: R.err, d: R.detail };
    z = new JSZip(); z.file('[Content_Types].xml', '<Types/>'); z.file('xl/workbook.xml', '<workbook xmlns:r="x"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'); z.file('xl/_rels/workbook.xml.rels', '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>'); z.file('xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>');
    R = await formRead('c.xlsx', await z.generateAsync({ type: 'uint8array' })); out.c = { ok: R.ok, form: R.form, err: R.err };
    return out;
  });
  chk(!w.a.ok && w.a.form && /맞지 않음/.test(w.a.err), '시트 이름을 바꾼 파일: 양식이 맞지 않음 + 빠진 시트 알림', w.a);
  chk(!w.b.ok && w.b.form && /맞지 않음/.test(w.b.err) && /이름표/.test((w.b.d || []).join()), '이름표가 다른 파일: 양식이 맞지 않음 + 다른 칸 알림', w.b);
  chk(!w.c.ok && !w.c.form, '시험기록부가 아닌 엑셀: 시험기록부로 보지 않음 (스택파일럿 쪽으로 넘김)', w.c);
  // 4) 화면: 측정에서 파일을 넣으면 확인 창 → 넣기 → 값·계산
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }] }, { code: '#2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['20'], masterId: 'dust' }] }] };
  await p.evaluate(P => { newJob(true); window.__labTest.setPermit(P); }, P);
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(300);
  await p.evaluate(async () => { await rdToggle('#1'); await rdToggle('#2'); await rdUse('#2'); window.__labTest.step('in'); }); await p.waitForTimeout(500);
  chk(await p.evaluate(() => RD && RD.cur) === '#2', '지금 배출구 #2', await p.evaluate(() => RD && [RD.cur, RD.stacks]));
  await p.waitForSelector('#rdSpFile', { state: 'attached' });
  await p.setInputFiles('#rdSpFile', [firstFile]);
  try { await p.waitForSelector('#modal.open #formGo', { timeout: 20000 }); } catch (e) { console.log(bad.join('\n')); console.log('DBG', firstFile, await p.evaluate(() => ({ q: formQ.length, m: document.querySelector('#modal').className, t: document.querySelector('#modalBody').textContent.slice(0, 300), toast: (document.querySelector('#toast') || {}).textContent })), errs); throw e; }
  const body = await p.$eval('#modalBody', e => e.textContent);
  chk(/먼지/.test(body) && /#1/.test(body) && /26\. 12\. 10\./.test(body), '확인 창: 기록부·배출구(파일의 대상 #1)·채취일', body.slice(0, 200));
  await p.click('#formGo'); await p.waitForFunction(() => !document.querySelector('#modal.open'), null, { timeout: 30000 });
  const a = await p.evaluate(() => { const f = FILE_LIST.find(x => /먼지/.test(x)), w = entry.wb[f]; return { cur: RD.cur, n: w ? Object.keys(w.vals).length : 0, on: w && w.on, date: w && w.date }; });
  chk(a.cur === '#1' && a.n > 0 && a.on && a.date === '2026-12-10', '넣기: 파일의 배출구 #1 로 바꿔 값·채취일 넣음', a);
  const c = await p.evaluate(async () => { const f = FILE_LIST.find(x => /먼지/.test(x)); const c = await calcNow(f); return c && c.rows.map(r => r.st); });
  chk(Array.isArray(c) && c.length > 0 && !c.includes('err'), '넣은 값으로 계산됨', c);
  // 양식이 다른 파일 + 스택파일럿 파일
  const badFile = path.join(tmp, 'other_form.xlsx');
  fs.writeFileSync(badFile, Buffer.from(await p.evaluate(async () => { const f = FILE_LIST.find(x => /먼지/.test(x)); const z = await JSZip.loadAsync(b64u8(FILES[f])); const ss = await z.file('xl/sharedStrings.xml').async('string'); z.file('xl/sharedStrings.xml', ss.replace(/<t([^>]*)>([^<]{2,})<\/t>/g, (m, a, s) => `<t${a}>다른${s}</t>`)); return z.generateAsync({ type: 'base64' }); }), 'base64'));
  await p.setInputFiles('#rdSpFile', [badFile]);
  try { await p.waitForFunction(() => document.querySelector('#modal.open .formw.bad'), null, { timeout: 15000 }); } catch (e) { console.log(bad.join('\n')); console.log('DBG2', await p.evaluate(() => ({ h: location.hash, q: formQ.length, m: document.querySelector('#modal').className, tt: document.querySelector('#modalTitle').textContent, t: document.querySelector('#modalBody').textContent.slice(0, 300), n: document.querySelectorAll('#rdSpFile').length })), errs); throw e; }
  chk(/양식이 맞지 않음/.test(await p.$eval('#modalTitle', e => e.textContent)) && /이름표/.test(await p.$eval('#modalBody', e => e.textContent)), '화면: 양식이 맞지 않음 창 + 다른 곳');
  await p.click('#formNo'); await p.waitForFunction(() => !document.querySelector('#modal.open'));
  const sp = path.join(tmp, 'dust-auto-c2.xlsm'); fs.copyFileSync(path.join(dir, 'template/dust-auto-c2.xlsm'), sp);
  await p.setInputFiles('#rdSpFile', [sp]);
  await p.waitForFunction(() => document.querySelector('#modal.open .spv'), null, { timeout: 60000 });
  chk(true, '스택파일럿 파일은 예전처럼 미리보기 창');
  // 스택파일럿 기록지의 건조 배출가스 유량 (성적서 유량 칸으로 보냄)
  for (const [rel, want] of [['template/dust-auto-c2.xlsm', 24796.8], ['open/dust-auto-c2.xlsx', 24796.8], ['template/flow-auto-c2.xlsm', 22100.1], ['open/flow-auto-c2.xlsx', 22100.1]]) {
    const g = await p.evaluate(async b64 => { const r = await parseSP('x', b64u8(b64)); return r.rep && r.rep.gasFlow; }, fs.readFileSync(path.join(dir, rel)).toString('base64'));
    chk(typeof g === 'number' && Math.abs(g - want) < 0.06, `${rel}: 건조 배출가스 유량 ${want} Sm³/hr 읽음`, g);
  }
  chk(!errs.length, '화면 오류 없음', errs);
  console.log(bad.map(x => '  ✕ ' + x).join('\n')); console.log(`form_import: 시험 ${bad.length ? '실패' : '통과'} ${ok.length}/${ok.length + bad.length}`);
  await b.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
