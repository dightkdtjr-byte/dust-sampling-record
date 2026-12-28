// 두 PC 시험 공통: 같은 도우미(실제 폴더)에 붙는 브라우저 둘. 시험기록부 단독 파일용
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const start = require('./_lvsrv.cjs');
const SITE = '가람산업(주)', DAY = '2026-11-20', RND = DAY + ' 회차';
const PERMIT = { site: SITE, permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [
  { code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }] },
  { code: '#2', items: [{ name: '황산화물', unit: 'ppm', masterId: 'so2', limits: ['100'] }] }] };
const DUST = '시험기록부_먼지.xlsx', SOX = '시험기록부_SOx, CO, NOx.xlsx';
const DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8', '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500' };
async function pc(b, S, name, opt = {}) {
  const ctx = await b.newContext({ viewport: { width: 1400, height: 900 } }); const p = await ctx.newPage(); p.__name = name; p.__dlg = []; p.__errs = [];
  p.on('pageerror', e => p.__errs.push(String(e))); p.on('dialog', d => { p.__dlg.push(d.type() + ': ' + d.message().slice(0, 160)); const a = opt.dialog ? opt.dialog(d) : true; a === false ? d.dismiss() : d.accept(typeof a === 'string' ? a : undefined); });
  await p.goto(S.url + '#test'); await p.waitForFunction(() => !!window.LVShare && window.__labTest && document.querySelector('#btnShare'), null, { timeout: 120000 });
  await p.evaluate(() => { location.hash = ''; }); await p.evaluate(() => shRefresh()); await p.waitForFunction(() => SHV.st === 'ok', null, { timeout: 20000 });
  return p;
}
const saved = (p, after = 0) => p.waitForFunction(a => SHV.at && SHV.at > a && !SHV.busy && !SHV.pending, after, { timeout: 120000 });
const idle = p => p.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 120000 });
async function typeIn(p, f, vals) {
  await p.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, f); await p.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const cs = Object.keys(vals); for (const c of cs) await p.fill(`[data-ec="${c}"]`, vals[c]); await p.press(`[data-ec="${cs[cs.length - 1]}"]`, 'Tab');
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(300);
}
async function newRound(p, tester, stacks = ['#1'], permit = PERMIT, day = DAY) {
  await p.evaluate(([t, d]) => { closeModal(); window.__labTest.setInfo({ tester: t, client: '견본기관', sample: d, receipt: d, analysis: d }); }, [tester, day]);
  await p.evaluate(P => window.__labTest.setPermit(P), permit); await p.waitForTimeout(800); await p.evaluate(() => closeModal());
  for (const c of stacks) { await p.click(`[data-rd-stack="${c}"]`); await p.waitForTimeout(700); }
}
const J = (root, ...q) => { try { return JSON.parse(fs.readFileSync(path.join(root, ...q), 'utf8')); } catch (e) { return null; } };
module.exports = { chromium, fs, path, start, tree: start.tree, pc, saved, idle, typeIn, newRound, J, SITE, DAY, RND, PERMIT, DUST, SOX, DUSTV };
