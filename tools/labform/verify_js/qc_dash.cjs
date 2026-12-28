// 양식 값만 있는 기록부에는 빨간 칸이 없어야 함 (검출한계 「-」을 「숫자만」으로 막으면 결과가 성적서로 안 감)
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'), path = require('path');
(async () => { const b = await chromium.launch(), p = await b.newPage(); await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 90000 });
  const r = await p.evaluate(async () => { const T = window.__labTest, bad = []; let n = 0; for (const f of FILE_LIST.filter(f => ENTRY[f])) { await T.loadTpl(f); T.setEntry({ v: 1, job: { id: 'J', at: '', site: '', stack: '', files: [] }, samp: {}, sug: {}, wb: { [f]: { on: true, date: null, vals: {}, gone: {}, pick: {}, ok: { batch: null }, sent: null, dl: null, at: '' } } });
    n++; for (const x of issuesOf(f)) if (x.chk.lv === 'red' && x.chk.msg !== '빈칸이면 0으로 계산됨') bad.push([f, x.u.lab, x.chk.msg]); }
    const f = FILE_LIST.find(x => /SOx/.test(x)), u = T.unitsOf(f).filter(u => /검출한계/.test(u.lab)); return { n, bad, dl: u.map(u => tplVal(f, u.c)), txt: u.map(u => checkUnit(f, u, '가').lv) }; });
  const ok = r.n > 15 && !r.bad.length && r.dl.join() === '-,-,-' && r.txt.every(x => x === 'red'); if (!ok) console.log('  ✕', JSON.stringify(r).slice(0, 900)); console.log(`qc_dash: ${ok ? 1 : 0}/1 통과`); await b.close(); process.exit(ok ? 0 : 1); })();
