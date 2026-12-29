// 달력 속도 시험 공통 도구 (cal_speed.cjs · bench.cjs): 느린 공유 폴더 흉내(읽을 때마다 기다림) + 큰 견본 폴더(측정 300개쯤) 만들기
const path = require('path'); const fs = require('fs');
const FLOW = path.join(__dirname, '_flow.cjs');
exports.H = require(process.env.HARN || FLOW);
// 모든 창(틀 안 포함)에 들어감: 폴더·파일 읽기마다 localStorage.__lat(ms) 만큼 기다리고, 횟수를 맨 위 창의 __io 에 셈
exports.slow = () => {
  const T = (() => { try { return window.top.__io ? window.top : (window.top.__io = { n: 0, by: {}, lat: null }, window.top); } catch (e) { return window; } })();
  if (!T.__io) T.__io = { n: 0, by: {}, lat: null };
  const lat = () => { if (T.__io.lat == null) { try { T.__io.lat = +(T.localStorage.getItem('__lat') || 0); } catch (e) { T.__io.lat = 0; } } return T.__io.lat; };
  const hit = async k => { T.__io.n++; T.__io.by[k] = (T.__io.by[k] || 0) + 1; if (T.__io.trace) { const fr = (new Error().stack || '').split('\n').slice(2).map(l => (l.match(/at (?:async )?([\w.$<>]+) /) || [])[1]).filter(x => x && !/^(Object\.)?(hit|D\.|F\.)/.test(x)).slice(0, +(T.__io.depth || 7)).join('<'), tr = T.__io.tr || (T.__io.tr = {}); tr[fr] = (tr[fr] || 0) + 1; } const d = lat(); if (d > 0) await new Promise(r => setTimeout(r, d)); };
  const D = window.FileSystemDirectoryHandle && FileSystemDirectoryHandle.prototype, F = window.FileSystemFileHandle && FileSystemFileHandle.prototype; if (!D || !F || D.__slow) return; D.__slow = true;
  for (const k of ['getDirectoryHandle', 'getFileHandle']) { const o = D[k]; D[k] = async function (...a) { if (k === 'getFileHandle') { const N = T.__io.names || (T.__io.names = {}); N[a[0]] = (N[a[0]] || 0) + 1; } await hit(k); return o.apply(this, a); }; }
  { const o = F.getFile; F.getFile = async function (...a) { await hit('getFile'); return o.apply(this, a); }; }
  for (const k of ['entries', 'values', 'keys']) { const o = D[k]; D[k] = function (...a) { const me = this; return (async function* () { await hit('list'); yield* o.apply(me, a); })(); }; }
  D[Symbol.asyncIterator] = D.entries;
};
// 맨 위 창: 달력을 몇 번 그렸는지 · 긴 작업
exports.probe = () => {
  if (window !== window.top) return;
  window.__pb = { paints: 0, html: 0, paintMs: 0, maxPaint: 0, long: [], t0: 0, tl: [], loads: 0 };
  try { new PerformanceObserver(l => { for (const e of l.getEntries()) window.__pb.long.push([Math.round(e.startTime), Math.round(e.duration)]); }).observe({ entryTypes: ['longtask'] }); } catch (e) {}
  addEventListener('DOMContentLoaded', () => {
    const P = window.__pb, cp = window.calPaint, cl = window.calLoad; if (typeof cp !== 'function') return;
    window.calPaint = function () { const t = performance.now(); try { return cp.apply(this, arguments); } finally { const d = performance.now() - t; P.paints++; P.paintMs += d; if (d > P.maxPaint) P.maxPaint = d; } };
    window.calLoad = function () { P.loads++; return cl.apply(this, arguments); };
    const box = document.getElementById('lv'); if (!box) return;
    new MutationObserver(ms => { if (!ms.some(m => [...m.addedNodes].some(n => n.nodeType === 1 && n.classList && n.classList.contains('cal')))) return; P.html++;
      const g = box.querySelector('.cal-d'), s = box.querySelector('.cal-p'); P.tl.push({ t: Math.round(performance.now() - P.t0), c: box.querySelectorAll('.cal-c').length, s: box.querySelectorAll('.cal-e.s').length, d: box.querySelectorAll('.cal-e.d').length, wait: !!box.querySelector('.cal-l'), g: g ? g.innerHTML : '', p: s ? s.innerHTML : '', h1: (box.querySelector('.cal-h h1') || {}).innerText || '' }); }).observe(box, { childList: true });
  });
};
// 견본 공유 폴더: 사업장 25곳 × 2026년 5회차 × 배출구 2개 = 250 + 2025년 50 = 측정 300개. 오늘(TODAY) 기준 45일 지난 것은 발급완료
exports.fixture = async (p, opt = {}) => p.evaluate(async (opt) => {
  const iso0 = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`, TODAY = opt.rel ? iso0(new Date()) : opt.today || '2026-12-29', NS = opt.sites || 25, R = await navigator.storage.getDirectory();
  const sub = async (parts) => { let d = R; for (const q of parts) d = await d.getDirectoryHandle(q, { create: true }); return d; };
  const wr = async (parts, n, t) => { const w = await (await (await sub(parts)).getFileHandle(n, { create: true })).createWritable(); await w.write(typeof t === 'string' ? t : JSON.stringify(t)); await w.close(); };
  const iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const sites = ['가람산업(주)', '(주)가나다', '견본산업(주)']; for (let i = 0; sites.length < NS; i++) sites.push(`견본산업${String.fromCharCode(65 + i)}(주)`);
  const ITEMS = [['dust', '먼지', 'mg/Sm³', '10(12)'], ['h2s', '황화수소', 'ppm', '5'], ['hcl', '염화수소', 'ppm', '3'], ['nh3', '암모니아', 'ppm', '20']], PM = site => ({ site, permitNo: '1', fileName: '', ocr: false, tmsv: 0, periods: [], stacks: ['#1', '#2'].map((code, k) => ({ code, pages: [], items: ITEMS.slice(k ? 1 : 0, k ? 3 : 4).map(([masterId, name, unit, lim]) => ({ name, rawName: '', unit, masterId, limits: [lim], tms: false, skip: false, needsCheck: false, checkReason: '', page: 0, selfPage: 0 })) })) });
  const items = [], P = '_프로그램용', no = {}; let nrep = 0, nwait = 0;
  const rounds = []; if (opt.rel) { const T0 = new Date(); T0.setHours(0, 0, 0, 0);   // 오늘 기준: 2~360일 전에 고르게 + 한 해 넘은 것 (시험은 어느 날 돌려도 같게)
    for (let s = 0; s < NS; s++) for (let r = 0; r < 7; r++) { const d = new Date(T0); d.setDate(d.getDate() - (r < 6 ? 2 + r * 60 + (s * 7) % 58 : 372 + (s * 7) % 60)); while (d.getDay() % 6 === 0) d.setDate(d.getDate() - 1); rounds.push([sites[s], iso(d), s]); } }
  else for (let s = 0; s < NS; s++) { const site = sites[s];
    for (let r = 0; r < 5; r++) { const d = new Date(2026, 0, 6 + r * 73 + (s * 11) % 70); while (d.getDay() % 6 === 0) d.setDate(d.getDate() + 1); if (iso(d) > '2026-12-28') d.setTime(new Date(2026, 11, 14 + s % 12).getTime()); rounds.push([site, iso(d), s]); }
    { const d = new Date(2025, 9, 6 + (s * 7) % 80); while (d.getDay() % 6 === 0) d.setDate(d.getDate() + 1); rounds.push([site, iso(d), s]); } }
  rounds.sort((a, b) => a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : a[2] - b[2]);
  for (const [site, day, s] of rounds) { const y = day.slice(0, 4), round = day + ' 회차', rid = 'R' + (new Date(day + 'T09:00:00').getTime() - 3 * 864e5).toString(36), age = (Date.parse(TODAY) - Date.parse(day)) / 864e5, issued = age > 45, noday = age < 12 && s % 5 === 4, numbered = issued || age > 8 && s % 3 !== 0;
    await wr([P, '회차', `${site} ${round}`, P], '회차.json', { app: '시험기록부', version: '3.0.0', id: rid, site, permit: PM(site), stacks: ['#1', '#2'], saved: day + 'T01:00:00.000Z', who: '오설록' });
    await sub([y, '허가증', site]);
    for (const [k, stack] of ['#1', '#2'].entries()) { const n = numbered ? (no[y] = (no[y] || 0) + 1) : 0, head = n ? `${String(n).padStart(2, '0')}.` : noday ? '분석 전' : `채취 ${day.slice(2, 4)}. ${day.slice(5, 7)}. ${day.slice(8)}.`, dir = `${head} ${site} ${stack}`, its = ITEMS.slice(k ? 1 : 0, k ? 3 : 4), files = its.map(i => `시험기록부_${i[1]}.xlsx`);
      items.push({ y, dir, site, round, stack, no: n, rid });
      await wr([y, dir, P], '폴더.json', { site, round, stack, no: n, made: day + 'T00:00:00.000Z', rid });
      const wb = {}; if (age > 6 && !noday) for (const f of files) wb[f] = { on: true, date: day };
      await wr([y, dir, '시험기록부', P], '측정.json', { app: '시험기록부', version: '3.0.0', id: 'M' + rid.slice(1) + k, round: rid, saved: day + 'T02:00:00.000Z', who: '오설록', head: { date: day, site, stack, round: day, files: [] },
        info: Object.assign({ client: '', site, stack, sample: noday ? iso(new Date(parseInt(rid.slice(1), 36))) : day, receipt: '', hour: '', repno: n ? `MAMO-${y}-${n}` : '', files, notes: [] }, noday ? {} : { dayHand: '1' }), entry: { v: 1, lay: 1, job: { id: 'J', site, stack, files: [], std: {}, hol: '' }, samp: {}, sug: {}, wb, xl: {} }, files: {}, seen: {} });
      for (const [i, it] of its.entries()) await sub([y, dir, '시험기록부', `${String(i + 1).padStart(2, '0')}. ${it[1]}`]);   // 엑셀은 넣지 않음: 「새로 들어온 파일」 읽기가 돌아 재는 값이 흐려짐
      await sub([y, dir, '채취기록부']); await sub([y, dir, '성적서']);
      if (issued) await wr([y, dir, '성적서'], `시험성적서_${site}_${stack}.xlsx`, 'x');
      if (issued || age > 14 && s % 2 === 0) { nrep++; await wr([P, '회차', `${site} ${round}`, '성적서', P], `성적서_${stack}.json`, { app: '성적서', saved: day + 'T03:00:00.000Z', who: '오설록', report: { id: 'rp' + rid + k, labRound: rid, stackCode: stack, stackName: `${site} ${stack}`, issueNo: n ? `MAMO-${y}-${n}` : '', issued, createdAt: day + 'T03:00:00.000Z', updatedAt: day + 'T03:00:00.000Z', pages: [{ id: 'a', sampleDate: day, receiptDate: day, afternoon: true }], items: its.map(i => ({ pageId: 'a', masterId: i[0], name: i[1] })) }, permit: null }); }
      if (noday) nwait++; } }
  await wr([P], '측정목록.json', { v: 1, items }); await sub(['기타']);
  return { n: items.length, rounds: rounds.length, reports: nrep, noday: nwait, dec: items.filter(i => i.round.slice(0, 7) === TODAY.slice(0, 7)).length, y26: items.filter(i => i.y === TODAY.slice(0, 4)).length };
}, opt);
