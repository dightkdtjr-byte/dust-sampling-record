// 폴더에 넣은 파일을 빨리 읽게 한 뒤에도 값이 제자리에 남는가
//   node verify_js/speed_drop.cjs <LABVAULT.html>
//   ① 두 배출구 파일을 한 번에 놓음 ② 읽는 사이에 다른 배출구에 넣음 ③ 측정.json 저장이 한 번 실패 ④ 한 배출구만 다시 저장된 뒤에 열어 고친 값이 되돌아가지 않음
//   ⑤ 기록부 화면을 연 채 첫 화면에서 넣음: 읽는 사이에 돌아오면 보던 화면, 다른 화면을 골랐으면 그 화면 ⑥ 파일을 알아볼 창이 없을 때 ⑦ 끌어올 때 미리 띄우기
const H = require('./_flow.cjs'), SP = require('./_sp_make.cjs');
(async () => { const T = await H.start(), R = H.report('speed_drop'); try {
  const p = await T.newPage(true), w = ms => p.waitForTimeout(ms); await T.go(p, '#work'); const f = await T.lf(p), it = (name, l, masterId) => ({ name, unit: 'ppm', limits: [l], masterId });
  await T.make(p, f, { P: { id: 'a', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [it('염화수소', '3', 'hcl'), it('황화수소', '5', 'h2s')] }, { code: '#2', items: [it('암모니아', '20', 'nh3'), it('황화수소', '5', 'h2s')] }] }, stacks: ['#1', '#2'], repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } }); await T.idle(f);
  const day = await f.evaluate(() => isoDate(info.sample)), h1 = await SP.form(f, '#1', '황화수소'), n2 = await SP.form(f, '#2', '암모니아'), c1 = await SP.form(f, '#1', '염화수소'); await T.idle(f);
  const y = (await T.tree(p, 0)).find(x => /^\d{4}\/$/.test(x)).slice(0, 4), D1 = (await T.dirs(p)).find(x => /#1$/.test(x)), D2 = (await T.dirs(p)).find(x => /#2$/.test(x)), A1 = [y, D1, '시험기록부', '02. 황화수소'], A2 = [y, D2, '시험기록부', '01. 암모니아'];
  const put = (dir, n, b) => p.evaluate(async ([dir, n, b]) => { let d = await navigator.storage.getDirectory(); for (const x of dir) d = await d.getDirectoryHandle(x); const s = await (await d.getFileHandle(n, { create: true })).createWritable(); await s.write(Uint8Array.from(atob(b), c => c.charCodeAt(0))); await s.close(); }, [dir, n, b]);
  // 측정.json 의 값(첫 칸)·읽은 파일 이름·파일 지문 과 폴더에 있는 파일의 지문
  const mj = (c, dir, n) => f.evaluate(async ([day, c, dir, n]) => { const h = await LVShare.ready(false), q = ['가람산업(주)', day + ' 회차', '시험기록부', c], m = await LVShare.readJSON(h, [...q, LVShare.P], '측정.json'), o = { stack: m.head.stack, saved: m.saved, wb: {} }; for (const [k, v] of Object.entries(m.entry.wb || {})) if (v && v.on) o.wb[plain(title(k))] = [v.src && v.src.name, Object.values(v.vals || {}).map(x => x.v)];
    if (n) { const g = await (await (await LVShare.sub(h, [...q, dir], false)).getFileHandle(n)).getFile(); o.sig = fsSig(new Uint8Array(await g.arrayBuffer())); o.seen = String((m.seen || {})[[...q, dir, n].join('/')] || ''); } return o; }, [day, c, dir, n]);
  const mod = (b, a, z) => f.evaluate(async ([b, a, z]) => { const u = Uint8Array.from(atob(b), c => c.charCodeAt(0)), R = await formRead('a.xlsx', u), c = R.vals.find(v => v[1] === a)[0], [s, ad] = c.split('!'), zf = await JSZip.loadAsync(u), q = await sheetPath(zf, s); let x = await zf.file(q).async('string'); x = x.replace(new RegExp(`(<c r="${ad}"[^>]*>(?:<f[^>]*>[^<]*</f>)?<v>)${a.replace('.', '\\.')}(</v>)`), '$1' + z + '$2'); zf.file(q, x); const o = await zf.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }); let t = ''; for (let j = 0; j < o.length; j += 8192) t += String.fromCharCode(...o.subarray(j, j + 8192)); return btoa(t); }, [b, a, z]);
  const quiet = () => p.waitForFunction(() => !NEWS.busy && !LVShare.busyOn(), null, { timeout: 150000 }), look = (D, wait) => p.evaluate(([D, wait]) => { NEWS.wait = {}; const q = newsLook([FW.ms.find(m => m.dir === D)]); return wait ? q : 0; }, [D, wait]);
  // 다른 측정을 열어 이 측정을 닫고 첫 화면으로
  await f.evaluate(() => rdSetStep('in')); await T.make(p, f, { P: { id: 'b', site: '(주)가나다', permitNo: '2', periods: [], stacks: [{ code: '#5', items: [it('암모니아', '20', 'nh3')] }, { code: '#6', items: [it('암모니아', '20', 'nh3')] }] }, stacks: ['#5'], repno: { '#5': 'MAMO-2026-51' } }); await T.idle(f);
  await p.evaluate(async ([y, Ds]) => { for (const D of Ds) { let d = await navigator.storage.getDirectory(); for (const x of [y, D, '시험기록부', '_프로그램용']) d = await d.getDirectoryHandle(x); await d.removeEntry('편집중.json').catch(() => {}); } }, [y, [D1, D2]]);
  await T.go(p, ''); await p.waitForFunction(() => (FW.ms || []).length === 3); await quiet(); await p.evaluate(() => { newsTick = async () => {}; window.__ts = []; const o = toast; toast = (m, x) => { window.__ts.push(String(m)); return o(m, x); }; });
  // ① 두 배출구 파일을 한 번에
  await p.evaluate(async ([a, b]) => { const F = (n, s) => new File([Uint8Array.from(atob(s), c => c.charCodeAt(0))], n); await fwAuto([F('황화.xlsx', a), F('암모.xlsx', b)], []); }, [h1, n2]); await quiet();
  let a = await mj('#1', '02. 황화수소', '황화.xlsx'), b = await mj('#2', '01. 암모니아', '암모.xlsx');
  R.chk(a.wb['황화수소'] && a.wb['황화수소'][0] === '황화.xlsx' && !a.wb['암모니아'] && b.wb['암모니아'] && b.wb['암모니아'][0] === '암모.xlsx' && Object.keys(b.wb).length === 1, '① 한 번에 놓은 두 배출구 파일이 저마다 제 배출구에 저장됨', [a.wb, b.wb]);
  R.chk(a.seen === a.sig + '|read' && b.seen === b.sig + '|read' && !(await p.evaluate(() => LVShare.busyOn())), '① 읽은 표시가 파일과 맞고 진행 창이 닫힘', [a.seen, a.sig, b.seen, b.sig]);
  // ② 읽는 사이에 다른 배출구에 넣음
  await put(A1, '황화.xlsx', await mod(h1, '1.5', '2.25')); const n2b = await mod(n2, '1.5', '3.75'); await look(D1, false); await p.waitForFunction(() => NEWS.now, null, { timeout: 60000 }); await put(A2, '암모.xlsx', n2b); await quiet(); await look(D2, true); await quiet();
  a = await mj('#1', '02. 황화수소', '황화.xlsx'); b = await mj('#2', '01. 암모니아', '암모.xlsx');
  R.chk(a.wb['황화수소'][1].includes('2.25') && !a.wb['황화수소'][1].includes('3.75') && b.wb['암모니아'][1].includes('3.75') && !b.wb['암모니아'][1].includes('2.25') && a.seen === a.sig + '|read' && b.seen === b.sig + '|read', '② 읽는 사이에 다른 배출구에 넣은 파일도 제 배출구에 들어가고 읽은 표시가 맞음', [a.wb['황화수소'][1].slice(0, 3), b.wb['암모니아'][1].slice(0, 3), a.seen === a.sig + '|read', b.seen === b.sig + '|read']);
  // ③ 측정.json 저장이 한 번 실패: 읽은 것으로 하지 않고 다음에 다시 읽음 (되풀이해 돌지 않음)
  await put(A1, '황화.xlsx', await mod(h1, '1.5', '4.5'));
  await p.evaluate(async () => { const x = await workWin(); x.eval(`window.__cw = FileSystemFileHandle.prototype.createWritable; window.__cn = 0; window.__lw = 0; FileSystemFileHandle.prototype.createWritable = function (...a) { if (this.name === '측정.json' && window.__cn++ < 1) return Promise.reject(new DOMException('끊김', 'NoModificationAllowedError')); return window.__cw.apply(this, a); }; { const o = lvWork; lvWork = (...a) => { window.__lw++; return o(...a); }; }`); window.__wf = workF; window.__ts.length = 0; });
  const t3 = Date.now(); await look(D1, true); await quiet(); const d3 = Date.now() - t3, s3 = await p.evaluate(D => ({ wait: Object.entries(NEWS.wait).filter(([k]) => k.endsWith(D)).map(([, t]) => Math.round((t - Date.now()) / 1000)), ts: window.__ts.slice(), n: (() => { try { return window.__wf.contentWindow ? window.__wf.contentWindow.__lw : -1; } catch (e) { return -1; } })(), busy: NEWS.busy, st: NEWS.st }), D1); a = await mj('#1', '02. 황화수소', '황화.xlsx');
  R.chk(!a.wb['황화수소'][1].includes('4.5') && a.seen !== a.sig + '|read' && s3.wait.length === 1 && s3.wait[0] > 20 && !s3.ts.some(t => /읽었습니다/.test(t)) && d3 < 30000 && !s3.busy, '③ 저장하지 못하면 읽었다고 하지 않고 잠시 뒤로 미룸 (바로 되풀이하지 않음)', [s3, d3, a.seen === a.sig + '|read']);
  await look(D1, true); await quiet(); a = await mj('#1', '02. 황화수소', '황화.xlsx'); b = await mj('#2', '01. 암모니아', '암모.xlsx');
  R.chk(a.wb['황화수소'][1].includes('4.5') && a.seen === a.sig + '|read' && b.wb['암모니아'][1].includes('3.75') && a.saved > b.saved, '③ 다음에 볼 때 읽어 저장함 (바뀌지 않은 배출구는 다시 쓰지 않음)', [a.wb['황화수소'][1].slice(0, 2), a.saved, b.saved]);
  // ④ 그 측정을 열어 화면에서 고친 값: 다른 항목 파일을 넣어도 이미 읽은 엑셀이 되돌리지 않음 · 기록부 화면이 그대로
  await p.evaluate(a => inLabform(x => x.shOpenPath(a)), ['가람산업(주)', day + ' 회차', '시험기록부', '#1']); await T.go(p, '#work'); await T.idle(f); await w(1500);
  const fx = await f.evaluate(() => { const x = FILE_LIST.find(x => /황화수소/.test(x)); location.hash = '#f=' + encodeURIComponent(x) + '&t=in'; return x; }); await w(1200);
  const st = () => f.evaluate(x => { const e = document.querySelector('#e-1'), c = e && e.dataset.ec; return { hash: decodeURIComponent(location.hash), e1: e ? e.value : null, v: c ? (entry.wb[x].vals[c] || {}).v : null, cl: Object.entries(entry.wb).filter(([, v]) => v && v.on).map(([k]) => plain(title(k))) }; }, fx), cell = await f.evaluate(() => document.querySelector('#e-1').dataset.ec);
  await f.click('#e-1'); await f.fill('#e-1', ''); await p.keyboard.type('9.99'); await T.go(p, ''); await T.idle(f); const s4 = await st();
  await put([y, D1, '시험기록부', '01. 염화수소'], '염화.xlsx', c1); await look(D1, true); await quiet(); const e4 = await st(); a = await mj('#1');
  const j4 = await f.evaluate(async ([day, x, cell]) => { const m = await LVShare.readJSON(await LVShare.ready(false), ['가람산업(주)', day + ' 회차', '시험기록부', '#1', LVShare.P], '측정.json'); return ((m.entry.wb[x].vals || {})[cell] || {}).v; }, [day, fx, cell]);
  R.chk(s4.v === '9.99' && e4.cl.includes('염화수소') && e4.v === '9.99' && e4.e1 === '9.99' && j4 === '9.99', '④ 화면에서 고친 값이 다른 파일을 읽은 뒤에도 그대로 (이미 읽은 엑셀을 다시 읽지 않음)', [s4.v, e4.v, e4.e1, j4, e4.cl]);
  R.chk(e4.hash === '#f=' + fx + '&t=in' && (await p.evaluate(() => where().v)) === 'home', '④ 읽은 뒤 보던 기록부 화면이 그대로', e4.hash);
  // ⑤ 읽히지 않는 파일이 있어 오래 걸리는 사이에 사람이 돌아옴
  await f.evaluate(() => { window.__gf = FileSystemFileHandle.prototype.getFile; FileSystemFileHandle.prototype.getFile = function () { return this.name === '막힘.xlsx' ? Promise.reject(new Error('끊김')) : window.__gf.call(this); }; });
  await put(A1, '막힘.xlsx', await mod(h1, '1.5', '7.5')); await look(D1, false); await w(1500); const m5 = (await st()).hash; await p.evaluate(() => { location.hash = '#work'; }); await w(700); const b5 = await st();
  R.chk(m5 === '' && b5.hash === '#f=' + fx + '&t=in' && b5.e1 === '9.99', '⑤ 읽는 사이에 돌아오면 바로 보던 기록부 화면 (치던 값 그대로)', [m5, b5.hash, b5.e1]);
  await quiet(); await T.go(p, ''); await w(300); await look(D1, false); await w(1500); await p.evaluate(() => { location.hash = '#work'; }); await w(300); const cx = await f.evaluate(() => { const x = FILE_LIST.find(x => /염화수소/.test(x)); location.hash = '#f=' + encodeURIComponent(x) + '&t=in'; return x; }); await quiet(); await w(500); const e5 = await st();
  R.chk(e5.hash === '#f=' + cx + '&t=in', '⑤ 그 사이 다른 기록부 화면을 골랐으면 그 화면에 그대로 둠', e5.hash);
  await f.evaluate(() => { FileSystemFileHandle.prototype.getFile = window.__gf; }); await T.go(p, ''); await w(300); await look(D1, true); await quiet(); a = await mj('#1');
  R.chk(a.wb['황화수소'][0] === '막힘.xlsx' && a.wb['황화수소'][1].includes('7.5'), '⑤ 못 읽던 파일은 읽히게 된 뒤에 읽음', a.wb['황화수소'] && [a.wb['황화수소'][0], a.wb['황화수소'][1].slice(0, 2)]);
  // ⑥ 파일을 알아볼 창을 띄우지 못함: 알리고 아무 데도 넣지 않음
  const tr0 = (await T.tree(p, 4)).length; await f.evaluate(() => { window.__sn = window.lvSniff; window.lvSniff = undefined; }); await p.evaluate(() => { workOff(); window.__w1 = workWin1; window.__wo = winOf; workWin1 = async () => null; winOf = async () => null; window.__ts.length = 0; });
  const r6 = await p.evaluate(async b => { let err = ''; try { await fwAuto([new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], '새.xlsx')], []); } catch (e) { err = String(e); } return { err, ts: window.__ts.slice(), busy: LVShare.busyOn(), ask: !!document.querySelector('dialog[open], .modal.open, #fwAsk.open') }; }, h1);
  await f.evaluate(() => { window.lvSniff = window.__sn; }); await p.evaluate(() => { workWin1 = window.__w1; winOf = window.__wo; });
  R.chk(!r6.err && r6.ts.some(t => /확인하지 못했습니다/.test(t)) && !r6.busy && !r6.ask && (await T.tree(p, 4)).length === tr0, '⑥ 파일을 알아볼 창이 없으면 알리고 넣지 않음 (진행 창은 닫힘)', r6);
  // ⑦ 끌어올 때 미리 띄우기: 파일이 아니면 띄우지 않음 · 파일이면 띄우고 끌기를 그만둬도 막히지 않음
  const drag = files => p.evaluate(files => { const dt = new DataTransfer(); if (files) dt.items.add(new File(['x'], 'a.xlsx')); else dt.setData('text/plain', 'x'); document.querySelector('#fwMain').dispatchEvent(new DragEvent('dragenter', { bubbles: true, cancelable: true, dataTransfer: dt })); document.querySelector('#fwMain').dispatchEvent(new DragEvent('dragleave', { bubbles: true, dataTransfer: dt })); return !!(workF || workP); }, files);
  await p.evaluate(() => workOff()); const g0 = await drag(false), g1 = await drag(true); await p.waitForFunction(() => !!workF && !workP, null, { timeout: 90000 }).catch(() => {}); const g2 = await p.evaluate(() => ({ f: !!workF, p: !!workP, busy: NEWS.busy, on: LVShare.busyOn() }));
  R.chk(!g0 && g1 && g2.f && !g2.p && !g2.busy && !g2.on, '⑦ 글자를 끌 때는 띄우지 않고, 파일을 끌 때만 읽는 창을 미리 띄움', [g0, g1, g2]);
  await put(A2, '암모.xlsx', await mod(n2, '1.5', '6.25')); await look(D2, true); await quiet(); b = await mj('#2', '01. 암모니아', '암모.xlsx'); R.chk(b.wb['암모니아'][1].includes('6.25') && b.seen === b.sig + '|read', '⑦ 미리 띄운 창으로 그 뒤에 넣은 파일을 읽음', b.wb['암모니아'][1].slice(0, 2));
  R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
} catch (e) { R.chk(false, 'ERR 멈춤', String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); process.exit(0); })();
