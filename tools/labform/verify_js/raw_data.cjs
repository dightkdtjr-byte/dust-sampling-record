// 로우데이터 시험: 기록부마다 (1) 값 넣기 켠 상태 결과 (2) 양식 예시 표를 엑셀 복사 모양(TSV, 따옴표)으로 붙여넣은 결과 = (1)
// (3) 숫자를 바꾼 표 (4) 같은 표를 CSV 파일로 넣어도 (3)과 같음 (5) 내려받는 zip 의 시트 칸 = 표 (6) 지우기 → (1) (7) 다시 열어도 그대로
const { chromium } = require('playwright'); const { pathToFileURL } = require('url');
const [html] = process.argv.slice(2);
let pass = 0, fail = 0; const ok = (c, m) => { if (c) pass++; else { fail++; console.log('  ✕', m); } };
const q = (v, sep) => { const x = String(v ?? ''); return x.includes(sep) || /[\n"]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x; };
const toText = (g, sep) => g.map(r => r.map(v => q(v, sep)).join(sep)).join(sep === '\t' ? '\n' : '\r\n');
(async () => {
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1280, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  const url = pathToFileURL(html).href;
  await p.goto(url + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 });
  const files = await p.evaluate(() => Object.keys(window.__labTest.ENTRY).filter(f => (window.__labTest.ENTRY[f].raw || []).length));
  console.log('로우데이터 기록부', files.length);
  const res = async f => p.evaluate(async f => { const T = window.__labTest; const c = await T.calcNow(f); return JSON.stringify(c.rows.map(r => [r.row, r.st, r.calc, r.final])); }, f);
  const paste = async (slot, text) => { await p.evaluate(({ slot, text }) => { const el = document.querySelector(`[data-raw-paste="${CSS.escape(slot)}"]`); const dt = new DataTransfer(); dt.setData('text/plain', text); el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true })); }, { slot, text }); await p.waitForTimeout(500); };
  for (const f of files) {
    await p.evaluate(async f => { const T = window.__labTest; T.setEntry({ v: 1, job: null, samp: {}, sug: {}, wb: {} }); await T.loadTpl(f);
      const vals = {}; for (const u of T.unitsOf(f)) { if (u.fld.g !== 'samp' || u.rec || u.fld.pol !== 'sample') continue; const i = u.c.lastIndexOf('!'), S = T.tplSheet(f, u.c.slice(0, i)), x = S && S.get(u.c.slice(i + 1)); if (x && typeof x.v === 'number') vals[u.c] = { v: String(x.v), s: 't' }; }
      T.setEntry({ v: 1, job: { id: 'Jraw', at: '', site: '', stack: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, date: null, vals, gone: {}, pick: {}, ok: { batch: null }, sent: null, dl: null, at: '' } } });
      location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; T.render(); }, f);
    await p.waitForSelector('[data-raw-paste]');
    const base = await res(f);
    const slots = await p.$$eval('[data-raw-paste]', a => a.map(x => x.dataset.rawPaste));
    for (const slot of slots) {
      const grid = await p.evaluate(({ f, s }) => { const T = window.__labTest, R = T.ENTRY[f].raw.find(r => r.slot === s), S = T.tplSheet(f, R.sheet);
        const c0 = T.colNo(R.anchor), r0 = +R.anchor.match(/\d+$/)[0], g = [];
        for (const [r, m] of S.rows()) { if (r < r0 || r >= r0 + R.max[0]) continue; for (const [c, x] of m) { if (c < c0 || c >= c0 + R.max[1]) continue; (g[r - r0] = g[r - r0] || [])[c - c0] = x.t === 'e' ? '' : x.v; } }
        return Array.from(g, row => Array.from(row || [], v => v ?? '')); }, { f, s: slot });
      await paste(slot, toText(grid, '\t'));
      ok(await res(f) === base, `${f} [${slot}] 양식 표 그대로 붙여넣기 = 안 넣은 결과`);
      const g2 = grid.map(r => r.map(v => typeof v === 'number' && !Number.isInteger(v) ? v * 1.7 : v));
      await paste(slot, toText(g2, '\t')); const two = await res(f);
      if (two === base) console.log('  (참고)', f, slot, '숫자 바꾼 표에도 결과 같음 (시료 이름을 못 찾는 상태)');
      await p.setInputFiles(`[data-raw-file="${slot}"]`, { name: 'raw.csv', mimeType: 'text/csv', buffer: Buffer.from('﻿' + toText(g2, ','), 'utf8') }); await p.waitForTimeout(700);
      ok(await res(f) === two, `${f} [${slot}] CSV 파일 = 붙여넣기`);
      ok(/넣음/.test(await p.$eval(`[data-raw-slot="${slot}"] .rawst`, e => e.textContent)), `${f} [${slot}] 넣음 표시`);
      const cells = await p.evaluate(async ({ f, s }) => { const T = window.__labTest, R = T.ENTRY[f].raw.find(r => r.slot === s), z = await T.prepareZip(f), B = await T.readBook(await z.generateAsync({ type: 'uint8array' }));
        const S = B.sheets[R.sheet], c0 = T.colNo(R.anchor), r0 = +R.anchor.match(/\d+$/)[0], g = [];
        for (const [r, m] of S.rows()) { if (r < r0 || r >= r0 + R.max[0]) continue; for (const [c, x] of m) { if (c < c0 || c >= c0 + R.max[1]) continue; (g[r - r0] = g[r - r0] || [])[c - c0] = x.v; } }
        return Array.from(g, row => Array.from(row || [], v => v ?? '')); }, { f, s: slot });
      const norm = g => JSON.stringify(g.map(r => { const a = r.map(v => typeof v === 'number' ? +v.toPrecision(12) : String(v)); while (a.length && a[a.length - 1] === '') a.pop(); return a; }).filter((r, i, all) => i < all.length));
      const trimRows = g => { const a = JSON.parse(norm(g)); while (a.length && !a[a.length - 1].length) a.pop(); return JSON.stringify(a); };
      { const A = JSON.parse(trimRows(cells)), B2 = JSON.parse(trimRows(g2.map(r => r.map(v => typeof v === 'string' && /^\s*[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*$/.test(v) ? +v : v)))); let d = null; for (let i = 0; i < Math.max(A.length, B2.length) && !d; i++) for (let j = 0; j < Math.max((A[i]||[]).length, (B2[i]||[]).length); j++) if (JSON.stringify((A[i]||[])[j]) !== JSON.stringify((B2[i]||[])[j])) { d = [i, j, (A[i]||[])[j], (B2[i]||[])[j]]; break; }
        ok(!d, `${f} [${slot}] 내려받는 파일 시트 칸 = 넣은 표 ${JSON.stringify(d)}`); }
      await p.click(`[data-raw-clear="${slot}"]`); await p.waitForTimeout(500);
      ok(await res(f) === base, `${f} [${slot}] 지우기 → 처음 결과`);
    }
  }
  // 다시 열어도 그대로 (중금속)
  const f = files.find(x => /중금속/.test(x)) || files[0];
  await p.evaluate(async f => { const T = window.__labTest; T.setEntry({ v: 1, job: { id: 'Jreload', at: '', site: '', stack: '', files: [] }, samp: {}, sug: {}, wb: {} }); location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; T.render(); }, f);
  await p.waitForSelector('[data-raw-paste]');
  const s0 = await p.$eval('[data-raw-paste]', x => x.dataset.rawPaste);
  await paste(s0, '시료\t값\nS1-1\t1.5\nS1-2\t2.5'); await p.waitForTimeout(500);
  const before = await res(f);
  await p.goto('about:blank'); await p.goto(url + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 });
  await p.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; window.__labTest.render(); }, f); await p.waitForSelector('.rawst'); await p.waitForTimeout(2500);
  ok(await res(f) === before, '다시 연 뒤 로우데이터 그대로');
  ok(/넣음/.test(await p.$eval('.rawst', e => e.textContent)), '다시 연 뒤 넣음 표시');
  console.log('저장 방식', await p.evaluate(() => window.__labTest.rawDb.mode()));
  ok(!errs.length, '콘솔 오류 없음 ' + errs.slice(0, 3).join(' | '));
  console.log(`rawtest: ${fail ? '시험 실패' : '시험 통과'} ${pass}/${pass + fail}`);
  await b.close();
})();
