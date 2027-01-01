// 첫 화면의 상태 글: 왼쪽 칸 「측정 목록」은 배출구마다 한 줄 · 값 칸에 바로 넣은 결과도 「값을 넣은 시험기록부」로 셈 · 일부만 넣었으면 「결과 n/m」
//   · 발급완료한 측정은 목록·미리보기·왼쪽 칸에 「발급완료 날짜」, 단추는 「열어 보기」 · 1280 폭에서도 측정 폴더 이름이 잘리지 않음
//   node verify_js/home_state.cjs <LABVAULT.html> [화면 그림 앞글자]
require('./_at.cjs');
const H = require('./_flow.cjs'); const L = require('./_replv.cjs'); const shot = process.argv[3];
(async () => { const T = await H.start(), R = H.report('home_state'); let p, f;
  const snap = async n => { if (shot) await p.screenshot({ path: `${shot}${n}.png` }); };
  const home = async sel => { await p.evaluate(() => { location.hash = ''; }); await p.waitForSelector('#fw.dock:not([hidden])'); await p.waitForTimeout(800);
    await p.evaluate(async () => { await schedLoad(); FW.meta = {}; FW.path = []; FW.site = ''; FW.dsel = null; FW.file = null; await fwLoad(); }); await p.waitForTimeout(1200);
    await p.evaluate(() => { const n = document.querySelector('#sideCur [data-node="done"]:not(.open) [data-side-fold]'); if (n) n.click(); }); await p.waitForTimeout(200); const root = await p.evaluate(() => ({ pv: document.querySelector('#fwPv').innerText.replace(/\s+/g, ' '), go: (document.querySelector('#fwPv .fp-go') || {}).textContent, side: [...document.querySelectorAll('#sideCur .si.job')].map(e => e.innerText.replace(/\s+/g, ' ').trim()), sh: [...document.querySelectorAll('#sideCur .sh')].map(e => e.innerText.trim()), sch: [...document.querySelectorAll('#sideCur .hm-sch')].map(e => e.innerText.replace(/\s+/g, ' ').trim()) }));
    await p.evaluate(async () => { FW.path = ['2026']; await fwLoad(); }); await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row.d .t')].some(e => /단계|발급/.test(e.textContent)), null, { timeout: 20000 }).catch(() => {});
    await p.locator('#fwMain .fw-row[data-fw-p]').filter({ hasText: sel }).first().click(); await p.waitForTimeout(900);
    const dir = await p.evaluate(() => ({ rows: [...document.querySelectorAll('#fwMain .fw-row.d')].map(e => e.innerText.replace(/\s+/g, ' ')), cut: [...document.querySelectorAll('#fwMain .fw-row.d .n')].filter(e => e.scrollWidth > e.clientWidth + 1).map(e => e.textContent), pv: document.querySelector('#fwPv').innerText.replace(/\s+/g, ' '), go: (document.querySelector('#fwPv .fp-go') || {}).textContent, bar: [...document.querySelectorAll('#fwPv .fp-steps i')].map(e => e.className).join() }));
    return { root, dir }; };
  try {
    p = await T.newPage(true); await p.setViewportSize({ width: 1280, height: 800 }); await T.go(p, '#work'); f = await T.lf(p);
    const P = { id: 'x', site: '견본산업(주)', permitNo: '제2026-1호', periods: [], stacks: [{ code: '#1', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }] }, { code: '#2', items: [{ name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }] }] };
    await T.make(p, f, { P, repno: { '#1': 'MAMO-2026-51', '#2': 'MAMO-2026-52' } });
    const cur = await f.evaluate(() => RD.cur); if (cur !== '#1') { await f.evaluate(() => rdUse('#1')); await p.waitForTimeout(1500); await T.idle(f); }
    // (1) 값 넣기 전
    let s = await home('51. 견본산업');
    R.chk(s.root.side.length === 2 && /#1/.test(s.root.side[0]) && /#2/.test(s.root.side[1]) && s.root.side.every(t => /3단계 시료채취|결과 없음/.test(t)) && /^측정 목록/.test(s.root.sh.join()), '왼쪽 칸: 배출구마다 한 줄 (이름 + 단계) · 같은 측정이 여러 번 나오지 않음', s.root);
    R.chk(/값을 넣은 시험기록부 0 \/ 2/.test(s.dir.pv) && s.dir.go === '이어서 하기', '값 넣기 전: 0 / 2 · 「이어서 하기」', s.dir.pv);
    R.chk(!s.dir.cut.length && s.dir.rows.some(t => /^51\. 견본산업\(주\) #1 /.test(t)), '1280 폭에서도 측정 폴더 이름이 배출구까지 다 보임', [s.dir.cut, s.dir.rows]);
    await snap('before');
    // (2) 한 항목만 값 칸에 바로 넣음
    await T.go(p, '#work'); await p.waitForTimeout(800); await T.quick(f, '#1', '염화수소', '2.1'); await T.idle(f); await p.waitForTimeout(1500);
    s = await home('51. 견본산업');
    R.chk(/값을 넣은 시험기록부 1 \/ 2/.test(s.dir.pv) && /황화수소 남음/.test(s.dir.pv), '값 칸에 바로 넣은 결과도 값이 있는 것으로 셈 (1 / 2, 1개 남음)', s.dir.pv);
    R.chk(/#1 결과 1\/2/.test(s.root.pv) && !/#1 성적서 준비 완료/.test(s.root.pv), '일부만 넣었으면 「성적서 준비 완료」가 아니라 「결과 1/2」', s.root.pv);
    await p.evaluate(async () => { FW.path = ['2026', FW.cols[FW.cols.length - 1].items.find(x => /^51\./.test(x.name)).name, '시험기록부']; FW.dsel = null; await fwLoad(); }); await p.waitForTimeout(1500);
    const sub = await p.evaluate(() => [...document.querySelectorAll('#fwMain .fw-row.d')].map(e => e.innerText.replace(/\s+/g, ' ')));
    R.chk(sub.some(t => /염화수소.*값 있음/.test(t)) && sub.some(t => /황화수소.*값 없음/.test(t)), '시험기록부 폴더 목록도 같은 기준 (염화수소 값 있음 · 황화수소 값 없음)', sub);
    // (3) 나머지도 넣고 발급완료
    await T.go(p, '#work'); await p.waitForTimeout(800); await T.quick(f, '#1', '황화수소', '1.2'); await T.idle(f); await p.waitForTimeout(1500);
    s = await home('51. 견본산업');
    R.chk(/값을 넣은 시험기록부 2 \/ 2/.test(s.dir.pv) && /모두 넣음/.test(s.dir.pv) && !/#1 결과 \d\/\d/.test(s.root.pv), '모두 넣으면 2 / 2 모두 넣음', [s.dir.pv, s.root.pv]);
    R.chk(s.root.side.length === 2 && !s.root.sch.some(t => /견본산업\(주\) #1/.test(t)), '이 측정의 발급 전 성적서는 배출구 줄에 합쳐짐 (따로 한 줄 더 나오지 않음)', s.root);
    await T.go(p, '#work'); await p.waitForTimeout(600); await f.click('.pmc-ft [data-rd-step="ck"]'); await p.waitForTimeout(1200); await f.click('.pmc-ft [data-rd-step="rep"]');
    await L.until(p, async () => p.evaluate(() => { const r = document.querySelector('.frame[data-app="report"]'), d = r && r.contentDocument, ed = d && d.querySelector('.editor'); return document.body.classList.contains('rept') && ed && ed.getBoundingClientRect().height > 10 ? true : null; }), 60000);
    await p.waitForTimeout(2500); const B = await L.repFrame(p); await snap('rep');
    const hd = await p.evaluate(() => { const d = document.querySelector('.frame[data-app="labform"]').contentDocument, h = d.querySelector('.rv-h1'); return { x: Math.round(h.getBoundingClientRect().left), fs: getComputedStyle(h).fontSize }; });
    await B.click('#btnIssue'); await p.waitForTimeout(1500);
    const xl = await L.until(p, async () => { const a = (await L.tree(p)).filter(x => /성적서\/.*시험성적서.*\.xlsx$/.test(x)); return a.length ? a : null; }, 40000);
    R.chk(!!xl, '준비: 발급완료 처리 → 성적서 폴더에 시험성적서 엑셀', xl);
    s = await home('51. 견본산업'); await snap('issued');
    R.chk(s.dir.rows.some(t => /^51\. .*#1 발급완료 \d\d\. \d+\. \d+\./.test(t)) && s.dir.rows.some(t => /^52\. .*#2 (?:\d단계|결과)/.test(t)), '목록 상태: 발급한 배출구는 「발급완료 날짜」, 다른 배출구는 단계 그대로', s.dir.rows);
    R.chk(/단계 발급완료 \d\d\. \d+\. \d+\./.test(s.dir.pv) && s.dir.go === '열어 보기' && !/남음|모두 넣음/.test(s.dir.pv) && !/이어서 하기/.test(s.dir.pv) && s.dir.bar === 'g,g,g,g,g', '미리보기: 단계 「발급완료 날짜」 · 단추 「열어 보기」 · 「N개 남음」 줄 없음 · 단계 막대 모두 지남', [s.dir.pv, s.dir.go, s.dir.bar]);
    R.chk(s.root.side.some(t => /#1.*발급완료/.test(t)) && s.root.side.some(t => /#2.*(?:\d단계|결과)/.test(t)), '왼쪽 칸: 발급한 배출구 줄은 「발급완료 날짜」', s.root.side);
    R.chk(/#1 발급완료 \d\d\. \d+\. \d+\./.test(s.root.pv), '맨 위 미리보기(이 PC에서 하던 측정): #1 발급완료', s.root.pv);
    { const at = async (q, site) => { await p.evaluate(async ([q, site]) => { FW.path = q; FW.site = site || ''; FW.dsel = null; FW.file = null; await fwLoad(); }, [q, site]); await p.waitForTimeout(1500); return p.evaluate(() => document.querySelector('#fwPv').innerText.replace(/\s+/g, ' ')); };
      const d1 = await p.evaluate(() => FW.ms.find(m => /^51\./.test(m.dir)).dir), q1 = [await at(['2026', d1, '시험기록부']), await at(['2026'], '견본산업(주)')];
      R.chk(/열어 보기/.test(q1[0]) && !/이어서 하기/.test(q1[0]), '발급완료한 측정의 아래 폴더도 「열어 보기」', q1[0]);
      R.chk(/#1[^#]*발급완료[^#]*열어 보기/.test(q1[1]) && /#2[^#]*이어서 하기/.test(q1[1]), '사업장 정보: 측정마다 단추, 발급완료는 「열어 보기」', q1[1]);
      await p.locator('#fwPv [data-fp-job]').filter({ hasText: '이어서 하기' }).first().click(); await p.waitForTimeout(3000); const g = [await p.evaluate(() => location.hash), await f.evaluate(() => RD.cur)]; R.chk(g[0] === '#work' && g[1] === '#2', '사업장 정보의 「이어서 하기」로 그 측정이 열림', g); }
    // (4) 단계마다 제목 위치가 같은가 (1280 폭: 허가증 대조·기본정보·검증·성적서 모두 같은 왼쪽 선)
    const xs = {}; await T.go(p, '#work'); await p.waitForTimeout(600);
    for (const st of ['pm', 'info', 'ck']) { await f.click(`.rv-stp[data-rd-step="${st}"], [data-rd-step="${st}"]`).catch(() => {}); await p.waitForTimeout(900); xs[st] = await f.evaluate(() => { const h = document.querySelector('#round .rv-h1'); return h ? { x: Math.round(h.getBoundingClientRect().left), fs: getComputedStyle(h).fontSize, step: document.getElementById('round').dataset.step } : null; }); }
    xs.rep = hd;
    R.chk(['pm', 'info', 'ck'].every(k => xs[k] && xs[k].step === k) && new Set(Object.values(xs).map(v => v && v.x)).size === 1 && new Set(Object.values(xs).map(v => v && v.fs)).size === 1, '허가증 대조·기본정보·검증·성적서: 큰 제목의 가로 위치와 크기가 같음', xs);
    R.chk(!T.errs.length, '화면 오류 없음', T.errs.slice(0, 3));
  } catch (e) { R.chk(false, '시험이 끝까지 돌지 못함', String(e).slice(0, 600)); }
  R.done(); await T.close(); })();
