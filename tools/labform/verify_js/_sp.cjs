const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const { pathToFileURL } = require('url');
(async () => { const b = await chromium.launch(); const p = await b.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href); await p.waitForFunction(() => typeof parseSP === 'function', null, { timeout: 60000 });
  for (const n of fs.readdirSync(process.argv[3])) { const b64 = fs.readFileSync(path.join(process.argv[3], n)).toString('base64');
    const o = await p.evaluate(async ([n, b64]) => { const u = Uint8Array.from(atob(b64), c => c.charCodeAt(0)); const r = await parseSP(n, u); const cut = (v, d = 0) => v === null || typeof v !== 'object' ? (typeof v === 'string' ? v.slice(0, 60) : v) : Array.isArray(v) ? (d > 2 ? '[' + v.length + ']' : v.slice(0, 6).map(x => cut(x, d + 1))) : d > 2 ? '{' + Object.keys(v).length + '}' : Object.fromEntries(Object.entries(v).slice(0, 30).map(([k, x]) => [k, cut(x, d + 1)])); const c = cut(r); delete c.hash; return c; }, [n, b64]);
    console.log('#### ' + n + '\n' + JSON.stringify(o).slice(0, 1800)); }
  console.log(errs); await b.close(); })();
