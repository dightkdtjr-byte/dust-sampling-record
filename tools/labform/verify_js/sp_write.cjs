// 스택파일럿 채취값 → 값 넣기 화면이 아직 없는 기록부에도 씀 (v2.5.0)
//   node verify_js/sp_write.cjs <시험기록부.html> <스택파일럿 견본 폴더 (manifest.json · template/ · open/)>
// 통합 기록부 4종 × (기록지 함께 / 통합만) 으로 넣은 뒤, 기록부마다 내려받을 zip 을 만들어
//  1 채취 칸(부피·온도·게이지압·대기압·차압·산소)마다 스택파일럿 값(기록부 단위)이 그 칸에 숫자로 들어감
//  2 시료번호 이름 규칙 칸 (수은·암모니아·페놀·알데하이드·황화수소·사이안화수소·THC·SOx·먼지)
//  3 쓴 칸 말고는 양식과 한 칸도 다르지 않음 (수식·예시 값 그대로)
//  4 스택파일럿 값이 없는 기록부는 양식 그대로 · 엔진 계산에 오류 없음 · 표준상태 채취량 칸이 바뀜
// 견본 파일 값은 출력하지 않음 (맞음/틀림과 칸 이름만).
const { chromium } = require('playwright'); const path = require('path'); const fs = require('fs'); const { pathToFileURL } = require('url');
const [html, dir] = process.argv.slice(2);
if (!html || !dir) { console.error('쓰는 법: node verify_js/sp_write.cjs <시험기록부.html> <견본 폴더>'); process.exit(2); }
const man = JSON.parse(fs.readFileSync(path.join(dir, 'manifest.json'), 'utf8'));
(async () => {
  const b = await chromium.launch(); const p = await (await b.newContext()).newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(html)).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.parseSP, null, { timeout: 120000 });
  const fx = {}; for (const f of man.files) fx[f.rel] = fs.readFileSync(path.join(dir, f.rel)).toString('base64');
  await p.evaluate(x => { window.__fx = x; }, fx);
  const logs = man.files.filter(f => /samplinglog/.test(f.rel)).map(f => f.rel);
  const sets = [];
  for (const L of logs) { const t = L.startsWith('template') ? 'template' : 'open'; sets.push([L]); sets.push([L, `${t}/mercury-auto-c2.${t === 'template' ? 'xlsm' : 'xlsx'}`, `${t}/metal-auto-c2.${t === 'template' ? 'xlsm' : 'xlsx'}`, `${t}/pahs-auto-rect.${t === 'template' ? 'xlsm' : 'xlsx'}`, `${t}/dust-auto-c2.${t === 'template' ? 'xlsm' : 'xlsx'}`]); }
  let pass = 0, fail = 0; const fails = [];
  for (const set of sets) {
    const r = await p.evaluate(async set => {
      const T = window.__labTest, out = { ok: [], bad: [] };
      const ok = (c, l, d) => (c ? out.ok : out.bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 160)));
      const b2u = b64 => { const s = atob(b64), a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); return a; };
      T.setEntry({ v: 1, job: null, samp: {}, sug: {}, wb: {} }); T.setInfo({}); try { localStorage.removeItem('labform-sp-v1'); } catch (e) {}
      const parsed = []; for (const rel of set) parsed.push(await T.parseSP(rel.split('/').pop(), b2u(window.__fx[rel])));
      // 사람이 미리보기에서 고르는 것: 기록지 (날짜별 기본값) · 크게 다름 (첫 값 = 통합 기록부)
      const pk = { go: true, rep: {}, src: {} }; let m = T.mergeSP(parsed, T.entry(), pk);
      for (let n = 0; n < 3 && !m.ready; n++) {
        for (const [k, v] of Object.entries(m.picks || {})) if (k.startsWith('rep|')) pk.rep[v.kind] = v.def || v.options[0].key;
        for (const r of m.rows) for (const [k, c] of Object.entries(r.vals || {})) if (c && c.lvl === '크게 다름') pk.src[r.key + '|' + k] = 0;
        m = T.mergeSP(parsed, T.entry(), pk);
      }
      ok(m.ready, '넣기 준비'); if (!m.ready) return out;
      ok(!!T.applySP(m), '넣기');
      const E = T.entry(), num = x => typeof x === 'number' ? x : null;
      for (const f of Object.keys(T.ENTRY)) {
        const started = T.isStarted(f), live = T.isLive(f);
        const base = await T.readBook(await T.baseBytes(f));
        const zip = await T.prepareZip(f), got = await T.readBook(await zip.generateAsync({ type: 'uint8array' }));
        const writes = live ? T.entryWrites(f) : [];
        const spw = [];
        // 1 채취 칸: 스택파일럿 값이 있으면 그 칸에
        for (const u of T.unitsOf(f)) {
          if (u.fld.g !== 'samp' || /:/.test(u.fld.c)) continue;
          const rec = ((E.samp[f] || {})[u.fld.slot || 'main']) || null, want = T.spValue(u.fld, rec);
          if (want === null) continue;
          const i = u.c.lastIndexOf('!'), x = got.sheets[u.c.slice(0, i)].get(u.c.slice(i + 1)); spw.push(u.c);
          if (live && E.wb[f] && E.wb[f].vals[u.c]) continue;
          ok(started && x && x.t === 'n' && Math.abs(x.v - want) <= 1e-9 * Math.max(1, Math.abs(want)), `${f} ${u.c} 채취값`, [x && x.v, x && x.t]);
        }
        // 2 이름 규칙
        const N = T.ENTRY[f].names, no = (() => { for (const s of Object.values(E.samp[f] || {})) if (s.no && String(s.no.v || '').trim()) return String(s.no.v).trim(); return ''; })();
        if (N && no && started) {
          const cells = N.cells.flatMap(c => { const i = c.lastIndexOf('!'), s = c.slice(0, i), [a, z] = c.slice(i + 1).split(':'); if (!z) return [c]; const col = a.match(/[A-Z]+/)[0], r1 = +a.match(/\d+/)[0], r2 = +z.match(/\d+/)[0], c2 = z.match(/[A-Z]+/)[0]; const out = []; const cn = s2 => [...s2].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0), nc = n => { let t = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) t = String.fromCharCode(65 + (n - 1) % 26) + t; return t; }; for (let r = r1; r <= r2; r++) for (let k = cn(col); k <= cn(c2); k++) out.push(`${s}!${nc(k)}${r}`); return out; });
          const mm = no.match(/^(.*)-(\d+)$/), bs = mm ? mm[1] : no, n = mm ? mm[2] : '1';
          cells.forEach((c, k) => {
            const want = N.rule === 'prefix' ? no.replace(/-\d+$/, '') : N.rule === 'parts' ? (no.split('-')[k] ?? '') : N.rule === 'runs' ? `${bs}-${k + 1}` : N.rule === 'fb' ? (k === 0 ? `${bs}-FB-${n}` : no) : N.rule === 'fbrep' ? (k < 3 ? `${bs}-FB-${n}-${k + 1}` : `${no}-${k - 2}`) : null;
            const i = c.lastIndexOf('!'), x = got.sheets[c.slice(0, i)].get(c.slice(i + 1)); spw.push(c);
            ok(x && String(x.v) === String(want), `${f} ${c} 시료 이름 (${N.rule})`, [x && x.v]);
          });
        }
        // 3 나머지 칸은 양식 그대로 (값 넣기 화면이 켜진 기록부는 그 화면이 쓰는 칸도 뺌)
        const skip = new Set([...spw, ...writes.map(w => w[0] + '!' + w[1])]);
        const ws = T.infoWrites(f); for (const [sh, list] of Object.entries(ws)) for (const [c] of list) skip.add(sh + '!' + c);
        let diff = 0, ex = [];
        for (const [sh, S] of Object.entries(base.sheets)) { const G = got.sheets[sh], GR = new Map(); for (const [r, row] of G.rows()) for (const [cn, y] of row) GR.set(r + ':' + cn, y); for (const [r, row] of S.rows()) for (let [cn, v] of row) { let c = '', n = cn; for (; n > 0; n = Math.floor((n - 1) / 26)) c = String.fromCharCode(65 + (n - 1) % 26) + c; const ref = `${sh}!${c}${r}`; if (skip.has(ref)) continue; const y = GR.get(r + ':' + cn); if (v.t === 'f' || (y && y.t === 'f')) continue; const nv = x => x && x.v !== undefined && x.v !== null ? String(x.v) : ''; if (nv(y) !== nv(v)) { diff++; if (ex.length < 3) ex.push(ref + '=' + JSON.stringify(v).slice(0, 40) + '/' + JSON.stringify(y).slice(0, 40)); } } }
        ok(diff === 0, `${f} 나머지 칸 양식 그대로`, ex);
        if (!started) ok(!spw.length || !Object.keys(E.samp[f] || {}).length, `${f} 넣은 값 없음 → 그대로`);
      }
      return out;
    }, set);
    pass += r.ok.length; fail += r.bad.length; for (const x of r.bad) fails.push(set.map(s => path.basename(s)).join('+') + ' · ' + x);
  }
  // 4 엔진 계산: 통합 작성용 + 기록지로 넣은 뒤 모든 기록부 계산 오류 없음, 표준상태 채취량 칸이 양식과 달라짐
  const r4 = await p.evaluate(async () => {
    const T = window.__labTest, out = { ok: [], bad: [] }, ok = (c, l, d) => (c ? out.ok : out.bad).push(l + (c ? '' : ' · ' + JSON.stringify(d).slice(0, 160)));
    for (const f of Object.keys(T.ENTRY)) {
      if (!T.isStarted(f)) continue;
      let res; try { res = await T.computeFile(f); } catch (e) { ok(false, `${f} 계산`, String(e)); continue; }
      ok(!!res, `${f} 계산됨`);
      for (const d of T.ENTRY[f].derived || []) { const zip = await T.prepareZip(f, { entry: false }); const base = await T.recalc(zip, [d.c]); const a = res && res.values ? res.values[d.c] : undefined, z = base && base.values ? base.values[d.c] : undefined; ok(typeof a === 'number' && Number.isFinite(a) && a > 0 && JSON.stringify(a) !== JSON.stringify(z), `${f} ${d.c} 표준상태 채취량 바뀜`, [a, z]); }
    }
    return out;
  });
  pass += r4.ok.length; fail += r4.bad.length; fails.push(...r4.bad.map(x => '계산 · ' + x));
  for (const x of fails.slice(0, 40)) console.log('  ✕ ' + x);
  console.log(`sp_write: 묶음 ${sets.length} · 맞음 ${pass} · 틀림 ${fail} · 화면 오류 ${errs.length}`); if (errs.length) console.log(errs.slice(0, 3));
  await b.close(); process.exit(fail || errs.length ? 1 : 0);
})();
