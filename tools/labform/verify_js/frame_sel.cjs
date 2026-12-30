// 겉 테두리: 프로그램이 만드는 엑셀을 여러 상태로 받아 frame_audit.py 로 점검 (둘레·쪽 나눔 줄이 굵은 선으로 이어짐, 표 가운데를 가로지르는 굵은 선 없음)
//   상태: 빈 양식 받기(plain) · 측정 안에서 받기(rd) × 중금속·VOCs 분석 항목 고르기(전부·앞 3·끝 하나·첫 하나·띄엄띄엄·첫째만 빼고·거꾸로 5·하나도 없음·양식 그대로)
//   node verify_js/frame_sel.cjs <LABVAULT.html> [받아 둘 폴더]   (폴더를 주면 받은 엑셀을 남김)
const H = require('./_flow.cjs'); const fs = require('fs'), path = require('path'), os = require('os'), cp = require('child_process'); const OUT = process.argv[3] || fs.mkdtempSync(path.join(os.tmpdir(), 'frame_sel_'));
(async () => { const T = await H.start(), R = H.report('frame_sel'); let n = 0; try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  const save = async (dir, name, sel) => { const b64 = await f.evaluate(async ([name, sel]) => { const keep = info.sel[name]; if (sel) info.sel[name] = sel; else delete info.sel[name]; try { const u = await buildFile(name); let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); return btoa(s); } finally { if (keep) info.sel[name] = keep; else delete info.sel[name]; } }, [name, sel]);
    fs.mkdirSync(path.join(OUT, dir), { recursive: true }); fs.writeFileSync(path.join(OUT, dir, name), Buffer.from(b64, 'base64')); n++; };
  const names = await f.evaluate(() => Object.keys(FILES)), tabs = await f.evaluate(() => Object.fromEntries(Object.entries(INFO).filter(([, v]) => v.tabs).map(([k, v]) => [k, v.tabs.sheets.map(x => x.row)])));
  const cases = rows => ({ all: rows, first3: rows.slice(0, 3), one: rows.slice(-1), first1: rows.slice(0, 1), odd: rows.filter((_, i) => i % 2 === 1), allbut1: rows.slice(1), rev5: rows.slice(0, 5).reverse(), none: [] });
  const round = async tag => { for (const nm of names) { await save(tag, nm, null); if (tabs[nm]) for (const [k, sel] of Object.entries(cases(tabs[nm]))) await save(tag + '_' + k, nm, sel); } };
  await f.evaluate(() => { newJob(true); info.site = '가람산업(주)'; info.sample = '2026-12-10'; }); await round('plain');
  await T.make(p, f, { sample: '2026-12-10' }); await T.idle(f); await round('rd');
  R.chk(n >= 19 * 2 + 2 * 2 * 8 && !T.errs.length, '엑셀 받음 (19종 × 2 + 중금속·VOCs × 고르기 8가지 × 2)', { n, errs: T.errs.slice(0, 3) });
  const r = cp.spawnSync('python3', ['-I', path.join(__dirname, '..', 'frame_audit.py'), OUT, '-q'], { encoding: 'utf8' }), bad = (r.stdout || '').split('\n').filter(l => l.startsWith('✕'));
  R.chk(r.status === 0 && !bad.length, '받은 엑셀 모두: 겉 테두리 끊김 없음 · 떠도는 굵은 선 없음', bad.length ? bad.slice(0, 8) : (r.stdout || r.stderr || '').trim().split('\n').pop());
  // 요약표 끝 줄: 고른 물질 수만큼만 보이고, 보이는 끝 줄 이름이 고른 마지막 물질
  const last = await f.evaluate(async () => { const out = []; for (const [nm, v] of Object.entries(INFO)) { const t = v.tabs; if (!t) continue; const rows = t.sheets.map(x => x.row), sel = rows.slice(0, 3); info.sel[nm] = sel; const B = await readBook(await buildFile(nm)); delete info.sel[nm]; const S = B.sheets[t.summary]; out.push([String((S.get('A' + (t.first + 2)) || {}).v), t.sheets[2].label, !!t.head, t.sheets.every(x => x.end && x.style)]); } return out; });
  R.chk(last.length === 2 && last.every(x => x[0] === x[1] && x[2] && x[3]), '요약표: 셋을 고르면 셋째 줄이 끝 줄 · 칸 지도에 가운데 줄·끝 줄 모양', last);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); if (!process.argv[3]) fs.rmSync(OUT, { recursive: true, force: true }); })();
