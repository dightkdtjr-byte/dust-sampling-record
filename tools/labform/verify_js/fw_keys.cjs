// ⑫ 키보드로만 다니기 (탐색기와 견줌): ↑↓ Home End Enter Backspace Alt+↑ Alt+←/→ 글자
const H = require('./_fwlib.cjs');
(async () => { const T = await H.start(), R = H.report('fw_keys'); try {
  const p = await T.newPage({ many: 120 }); let s; const press = async (k, ms = 350) => { await p.keyboard.press(k); await p.waitForTimeout(ms); return T.st(); };
  await T.goto('기타'); await T.click('기타/나 폴더'); await p.waitForTimeout(250);
  s = await press('ArrowDown'); R.chk(s.dsel === '다 폴더', '↓ : 아래 줄', { dsel: s.dsel });
  s = await press('ArrowUp'); s = await press('ArrowUp'); R.chk(s.dsel === '깊은 폴더', '↑ ↑ : 두 줄 위', { dsel: s.dsel });
  s = await press('End'); R.chk(s.file === '알수없음.bin', 'End : 마지막 줄(파일)', { file: s.file, dsel: s.dsel });
  s = await press('Home'); R.chk(s.dsel === '가 폴더', 'Home : 첫 줄', { dsel: s.dsel });
  s = await press('ArrowDown'); s = await press('Enter', 700); R.chk(s.path === '기타/깊은 폴더', '↓ 다음 Enter : 그 폴더로 들어감', { path: s.path });
  s = await press('Backspace', 700); R.chk(s.path === '기타' && s.dsel === '깊은 폴더', 'Backspace : 뒤로 · 나온 폴더가 골라져 있음', { path: s.path, dsel: s.dsel });
  s = await press('Alt+ArrowRight', 700); s = await press('Alt+ArrowLeft', 700); s = await press('Alt+ArrowRight', 700); R.chk(s.path === '기타/깊은 폴더', 'Alt+→ : 앞으로(방금 있던 깊은 폴더)', { path: s.path, hist: s.hist.slice(-3), hi: s.hi });
  s = await press('Alt+ArrowLeft', 700); R.chk(s.path === '기타', 'Alt+← : 뒤로', { path: s.path });
  await T.goto('기타/깊은 폴더/둘째'); s = await press('Alt+ArrowUp', 700); R.chk(s.path === '기타/깊은 폴더', 'Alt+↑ : 윗 폴더', { path: s.path });
  // 고른 것 없이 ↓
  await T.goto('기타'); await p.mouse.click(700, 820); s = await press('ArrowDown'); R.chk(s.dsel === '가 폴더', '고른 것이 없을 때 ↓ : 첫 줄', { dsel: s.dsel });
  // 글자(숫자)로 찾기: 맨 위에서 3 → 38. … · 3 7 → 37. …
  await T.goto(''); await p.mouse.click(700, 820); s = await press('3', 500); R.chk(s.dsel === '38. 가람산업(주) #2', '숫자 3 : 3으로 시작하는 첫 줄(38. 가람산업(주) #2)', { dsel: s.dsel, q: s.q });
  await p.waitForTimeout(1000); await p.keyboard.press('3'); await p.waitForTimeout(80); s = await press('7', 500); R.chk(s.dsel === '37. 가람산업(주) #1', '숫자 3, 7 을 이어서 : 37. 가람산업(주) #1', { dsel: s.dsel });
  // 긴 목록: ↓ 30번 → 고른 줄이 보임 · 머리줄 밑에 가리지 않음
  await T.goto('기타/많은 폴더'); await T.click('기타/많은 폴더/폴더 003'); await p.waitForTimeout(400); for (let i = 0; i < 30; i++) await p.keyboard.press('ArrowDown'); await p.waitForTimeout(500);
  let v = await p.evaluate(() => { const r = document.querySelector('#fwMain .on[data-fw-p]'), l = document.querySelector('#fwMain').firstElementChild, hd = l.querySelector('.hd').getBoundingClientRect(), lb = l.getBoundingClientRect(); if (!r) return null; const b = r.getBoundingClientRect(); return { name: r.title, in: b.top >= hd.bottom - 1 && b.bottom <= lb.bottom + 1 }; }); R.chk(v && v.name === '폴더 093' && v.in, '↓ 30번 : 서른 줄 아래(폴더 093)가 골라지고 화면 안에 보임', v);
  for (let i = 0; i < 25; i++) await p.keyboard.press('ArrowUp'); await p.waitForTimeout(500);
  v = await p.evaluate(() => { const r = document.querySelector('#fwMain .on[data-fw-p]'), l = document.querySelector('#fwMain').firstElementChild, hd = l.querySelector('.hd').getBoundingClientRect(), lb = l.getBoundingClientRect(); if (!r) return null; const b = r.getBoundingClientRect(); return { name: r.title, in: b.top >= hd.bottom - 1 && b.bottom <= lb.bottom + 1 }; }); R.chk(v && v.name === '폴더 018' && v.in, '↑ 25번 : 위로 올라가며 머리줄 밑에 가리지 않음', v);
  // 검색 칸에 글을 칠 때는 목록 키가 먹지 않아야 함
  await T.goto('기타'); await p.click('#fwQ'); await p.keyboard.type('ab'); await p.keyboard.press('Backspace'); await p.waitForTimeout(500); s = await T.st(); R.chk(s.path === '기타' && (await p.inputValue('#fwQ')) === 'a', '검색 칸 안에서 Backspace 는 글자만 지움(폴더는 그대로)', { path: s.path, q: await p.inputValue('#fwQ') });
  R.chk(!T.errs.length, '화면 오류 없음', T.errs);
} catch (e) { R.chk(false, 'ERR ' + String(e.stack || e).slice(0, 700)); } R.done(); await T.close(); })();
