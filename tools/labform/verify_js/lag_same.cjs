// 렉 고침 뒤에도 계산 결과·받은 엑셀·폴더에 저장한 것이 한 글자도 달라지지 않는가
//   node verify_js/lag_same.cjs <LABVAULT.html> [견줄 LABVAULT.html]   (또는 LAG_BASE=<견줄 LABVAULT.html>)
//   같은 조작(배출구 3개 측정 · 채운 엑셀 2권 끌어 넣기 · 최종값 넣기 · 폴더 읽기)을 두 번 해서 견줌: 견줄 파일을 주면 그 판과, 없으면 같은 판을 새 창에서 한 번 더
//   견주는 것: 공유 폴더의 모든 파일(엑셀은 압축을 풀어 안의 파일마다, JSON 은 값) · 「받기」로 만드는 엑셀 · 계산 결과 · 성적서로 보내는 값. 때(날짜·시각)·무작위 번호·넣은 엑셀의 압축 지문(만들 때마다 다름. 안의 내용은 따로 견줌)만 지우고 견줌
const L = require('./_lag.cjs'), { H } = L; const fs = require('fs'), os = require('os'), path = require('path'), cp = require('child_process');
const DUMP = process.env.LAG_DUMP || '', BASE = process.argv[3] || process.env.LAG_BASE || '';
async function scenario() { const T = await H.start(); let out = null; try {
  const { p, f } = await L.setup(T); const A = await L.filled(f, '금속'), B = await L.filled(f, '먼지'); await T.idle(f); await L.quiet(p, f);
  if (A) { await L.drop(p, f, '채운 중금속.xlsx', A[1], A[0]); await L.quiet(p, f); }
  if (B) { await L.drop(p, f, '채운 먼지.xlsx', B[1], B[0]); await L.quiet(p, f); }
  await T.quick(f, '#1', '황화수소', '1.2'); await L.quiet(p, f); await f.evaluate(() => rdUse('#2')); await T.idle(f); await T.quick(f, '#2', '암모니아', '3.4'); await L.quiet(p, f); await f.evaluate(() => rdUse('#1')); await T.idle(f);
  await f.evaluate(() => rdFolderScan()); await L.quiet(p, f); await p.waitForTimeout(3000); await L.quiet(p, f);
  out = await f.evaluate(async ([fa, fb, RAW]) => {
    const sha = async u => [...new Uint8Array(await crypto.subtle.digest('SHA-1', u))].map(b => b.toString(16).padStart(2, '0')).join(''), enc = s => new TextEncoder().encode(s);
    const norm = s => s.replace(/\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?Z?/g, '<때>').replace(/\b1[6-9]\d{11}\b/g, '<ms>').replace(/J\d{8}-[0-9a-f]{4}/g, '<job>').replace(/LV:[0-9A-Za-z]+:/g, 'LV:<id>:');
    const ids = new Map(), idn = v => { if (!ids.has(v)) ids.set(v, '<id' + ids.size + '>'); return ids.get(v); };
    const strip = (o, k) => { if (Array.isArray(o)) return o.map(x => strip(x)); if (o && typeof o === 'object') { const r = {}; for (const key of Object.keys(o).sort()) { const v = o[key]; if (/^(id|round|labRound|rid|token|key|sid|dev|pageId)$/.test(key) && typeof v === 'string' && /[0-9a-z]{6,}/i.test(v)) r[key] = idn(v); else if (key === 'revs') r[key] = '<이름표>'; else if (key === 'seen' && v && typeof v === 'object') r[key] = Object.keys(v).sort().map(x => x + ' ' + String(v[x]).replace(/^[0-9a-z]+:/, '<지문>:')); else r[key] = strip(v, key); } return r; } return typeof o === 'string' ? norm(o) : o; };
    const zipd = async u => { const z = await JSZip.loadAsync(u), o = {}; for (const n of Object.keys(z.files).sort()) { if (z.files[n].dir) continue; o[n] = /\.(xml|rels|vml)$/i.test(n) ? await sha(enc(norm(await z.file(n).async('string')))) : await sha(await z.file(n).async('uint8array')); } return o; };
    const D = {}, walk = async (d, pre) => { const es = []; for await (const [n, x] of d.entries()) es.push([n, x]); es.sort((a, b) => a[0] < b[0] ? -1 : 1); for (const [n, x] of es) { const k = pre + n.replace(/^(기록_)[0-9a-z]+(\.json)$/, '$1*$2');
      if (x.kind === 'directory') { D[k + '/'] = 'dir'; await walk(x, k + '/'); continue; } const u = new Uint8Array(await (await x.getFile()).arrayBuffer());
      if (/\.xlsx$/i.test(n)) D[k] = await zipd(u); else if (/\.json$/i.test(n)) { let j; ids.clear(); try { j = JSON.parse(new TextDecoder().decode(u).replace(/\b[a-z]{2}_[0-9a-z]{10,}\b/g, m => idn(m))); } /* 무작위 번호(pg_… it_… 따위)는 파일 안에서 처음 나온 차례로 바꿈 */ catch (e) { j = null; } D[k] = j ? (RAW ? JSON.stringify(strip(j)) : await sha(enc(JSON.stringify(strip(j))))) : await sha(u); if (j && /측정\.json$/.test(n)) D[k + ' 값'] = JSON.stringify(strip({ info: j.info, wb: Object.fromEntries(Object.entries((j.entry || {}).wb || {}).map(([a, w]) => [a, w && { on: w.on, vals: w.vals, date: w.date }])), quick: (j.entry || {}).quick, files: j.files })); }
      else if (/\.(txt|csv)$/i.test(n)) D[k] = await sha(enc(norm(new TextDecoder().decode(u)))); else D[k] = await sha(u); } };
    await walk(await navigator.storage.getDirectory(), '');
    const G = {}; for (const x of [fa, fb].filter(Boolean)) G[x] = await zipd(await buildFile(x));   // 「받기」가 만드는 엑셀
    const C = {}; for (const x of [fa, fb].filter(Boolean)) { try { const r = await computeFile(x), ks = Object.keys(r.values).sort(); C[x] = ks.length + '칸 ' + await sha(enc(JSON.stringify(ks.map(k => [k, r.values[k]])))); C[x + ' 화면'] = JSON.stringify(((CALC[x] || {}).rows || []).map(w => strip(w))); } catch (e) { C[x] = 'ERR ' + e; } }   // 모든 칸의 계산값 + 화면에 보이는 결과 줄
    let S = ''; try { S = JSON.stringify(strip(JSON.parse(localStorage.getItem('suite-results-v2') || 'null'))); } catch (e) {}
    return { 폴더: D, 받기: G, 계산: C, 보냄: S };
  }, [A && A[0], B && B[0], !!process.env.LAG_RAW]);
  out.errs = T.errs.slice(0, 5);
} catch (e) { out = { ERR: String(e.stack || e).slice(0, 900) }; } await T.close(); return out; }
const flat = (o, pre = '', r = {}) => { for (const [k, v] of Object.entries(o || {})) { if (v && typeof v === 'object' && !Array.isArray(v)) flat(v, pre + k + ' › ', r); else r[pre + k] = typeof v === 'string' ? v : JSON.stringify(v); } return r; };
(async () => {
  const a = await scenario(); if (process.env.LAG_KEEP) fs.writeFileSync(process.env.LAG_KEEP, JSON.stringify(a)); if (DUMP) { fs.writeFileSync(DUMP, JSON.stringify(a)); return; }
  const R = H.report('lag_same'); let b = null;
  try { if (a.ERR) throw new Error(a.ERR); const tmp = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'lagsame-')), 'b.json');
    cp.execFileSync(process.execPath, [__filename, BASE || process.argv[2]], { env: { ...process.env, LAG_DUMP: tmp }, stdio: 'ignore', timeout: 200000 }); b = JSON.parse(fs.readFileSync(tmp, 'utf8')); if (b.ERR) throw new Error('견줄 쪽: ' + b.ERR);
    const what = BASE ? '고치기 전 판과' : '같은 판을 다시 돌린 것과';
    for (const k of ['폴더', '받기', '계산', '보냄']) { const x = flat({ [k]: a[k] }), y = flat({ [k]: b[k] }), ks = [...new Set([...Object.keys(x), ...Object.keys(y)])], diff = ks.filter(q => x[q] !== y[q]);
      R.chk(ks.length > 0 && !diff.length, `${what} 같음: ${k} (${ks.length}가지)`, diff.slice(0, 6).map(q => [q, String(x[q]).slice(0, 60), String(y[q]).slice(0, 60)])); }
    const xl = Object.keys(a.폴더).filter(k => /\.xlsx$/.test(k)).length, mj = Object.keys(a.폴더).filter(k => /측정\.json$/.test(k)).length;
    R.chk(xl >= 2 && mj >= 3 && Object.keys(a.받기).length === 2 && Object.values(a.계산).every(v => v && v.length > 10 && !/^ERR/.test(v)) && a.보냄.length > 20, '견준 것이 비어 있지 않음 (폴더의 엑셀·측정.json·받기·계산·보냄)', [xl, mj, Object.keys(a.받기).length, Object.values(a.계산).map(v => String(v).length), a.보냄.length]);
    R.chk(!a.errs.length && !(b.errs || []).length, '오류 없음', [a.errs, b.errs]);
  } catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); })();
