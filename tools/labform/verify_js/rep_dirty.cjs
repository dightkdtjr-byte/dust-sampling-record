// 성적서 공유: 고치는 중(저장 전)에 다른 PC가 같은 성적서를 저장해 올리면 알리고, 저장할 때 어느 쪽을 남길지 물음
//   node verify_js/rep_dirty.cjs <LABVAULT.html>
const L = require('./_replv.cjs'); const [html] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_dirty.cjs <LABVAULT.html>'); process.exit(2); }
L.html(html); const T = L.check();
(async () => {
  const S = await L.start(); const { p, errs, dlg } = await L.pc(S, '오설록', true); const { path } = await L.first(p);
  const srv = async () => { const j = await L.readJ(p, path); return { req: j.report.requestNo, res: j.report.items.map(i => i.result).join() }; };
  const scr = () => p.evaluate(() => { const w = frames.report.contentWindow; return { res: (e => e && e.value)(w.document.querySelector('#itemTable input.result')), req: (e => e && e.value)(w.document.querySelector('#f-requestNo')), save: (e => e && e.textContent)(w.document.querySelector('#saveState')), top: (t => t && t.innerText)(document.querySelector('.toast')) }; });
  const other = async v => { const j = await L.readJ(p, path); j.who = '김하나'; j.report.items[0].result = v; j.report.updatedAt = new Date(Date.now() + 500).toISOString(); await L.writeJ(p, path, j); };
  await p.click('#repEd'); const B = await L.repFrame(p);
  // ① 고치는 중에 다른 PC가 13.1 로 올림 → 알림, 화면은 그대로
  await B.fill('#f-requestNo', '대기과-777'); await other('13.1');
  const t1 = await L.until(p, async () => { const s = await scr(); return /다른 PC에서 이 성적서를 고쳐 저장했습니다/.test(s.top || '') && s; }, 15000);
  T.ok(!!t1, '고치는 중에 다른 PC 수정이 들어오면 알림', await scr());
  T.ok(t1 && t1.req === '대기과-777' && t1.save === '다른 PC에서 고침. 「저장」을 누르세요', '고치던 내용은 화면에 그대로', t1);
  // ② 저장 → 물음. [취소]: 다른 PC 것을 불러옴 (공유 폴더의 13.1 을 덮지 않음)
  dlg.accept = false; dlg.seen.length = 0; await B.click('#btnSave'); await p.waitForTimeout(6000);
  const s2 = await scr(), v2 = await srv();
  T.ok(dlg.seen.some(m => /다른 PC에서 이 성적서를 고쳐 저장했습니다/.test(m)), '저장할 때 덮어쓸지 물음', dlg.seen);
  T.ok(v2.res === '13.1' && v2.req === '', '[취소]: 공유 폴더의 다른 PC 수정이 그대로', v2);
  T.ok(s2.res === '13.1' && s2.req === '' && s2.save === '저장됨', '[취소]: 화면에 다른 PC 것을 불러옴', s2);
  // ③ 다시 겹침 → [확인]: 이 PC 내용으로 덮음
  await B.fill('#f-requestNo', '대기과-778'); await other('14.2');
  await L.until(p, async () => /다른 PC에서 이 성적서를 고쳐 저장했습니다/.test((await scr()).top || '') && (await srv()).res === '14.2', 15000); await p.waitForTimeout(4000);
  dlg.accept = true; dlg.seen.length = 0; await B.click('#btnSave');
  const v3 = await L.until(p, async () => { const v = await srv(); return v.req === '대기과-778' && v; }, 15000);
  T.ok(dlg.seen.length === 1, '다시 겹치면 다시 물음', dlg.seen);
  T.ok(v3 && v3.res === '13.1', '[확인]: 이 PC 내용이 공유 폴더에 올라감', v3 || await srv());
  // ④ 겹치지 않으면 묻지 않음
  dlg.seen.length = 0; await B.fill('#f-requestNo', '대기과-779'); await B.click('#btnSave');
  T.ok(!!(await L.until(p, async () => (await srv()).req === '대기과-779', 15000)) && !dlg.seen.length, '겹치지 않은 저장은 묻지 않고 올라감', dlg.seen);
  T.ok(!errs.length, '화면 오류 없음', errs);
  console.log(`rep_dirty: ${T.pass}/${T.pass + T.fail} 통과`); await S.b.close(); S.srv.close(); process.exit(T.fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
