// 화면 글 지킴이 (브라우저 없이 원본만 읽음): 화면에 보이는 글에 「서버」·느낌표가 없고, 한 가지를 한 가지 말로 부르는지
//   node verify_js/wording.cjs      (tools/labform 에서)
//   주석과 코드 안 이름은 보지 않음. 따옴표·백틱 안 글과 태그 사이 글만 봄
const fs = require('fs'), path = require('path');
const T = path.join(__dirname, '..', '..');
const FILES = { 시험기록부: 'labform/program_template.html', 바깥틀: 'suite/suite_template.html', 성적서: 'suite/apps/성적서발급시스템.html', 공통코드: 'suite/share_core.js', 도우미: 'suite/launcher/labvault_server.ps1' };
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) { pass++; console.log('  ✓ ' + m); } else { fail++; console.log('  ✕ ' + m, x === undefined ? '' : JSON.stringify(x).slice(0, 400)); } };
function texts(file) {   // [줄 번호, 글]
  const out = [], ps1 = /\.ps1$/.test(file);
  fs.readFileSync(path.join(T, file), 'utf8').split('\n').forEach((l, i) => {
    if (/^\s*(\/\/|\/\*|\*|<!--|#)/.test(l)) return;
    let s = l.replace(/\s{2,}\/\/.*$/, '').replace(/;\s*\/\/\s.*$/, ';'); if (ps1) s = s.replace(/\s{2,}#.*$/, '');
    const re = /'((?:[^'\\\n]|\\.)*[가-힣](?:[^'\\\n]|\\.)*)'|`([^`]*[가-힣][^`]*)`|"([^"\n]*[가-힣][^"\n]*)"|>([^<>{}\n]*[가-힣][^<>\n]*)</g; let m;
    while ((m = re.exec(s))) out.push([i + 1, (m[1] || m[2] || m[3] || m[4]).trim()]);
  });
  return out;
}
const hit = (rows, re, skip) => rows.filter(([, t]) => re.test(t) && !(skip && skip.test(t))).map(([n, t]) => n + ': ' + t.slice(0, 60));
const all = {}; for (const [k, f] of Object.entries(FILES)) all[k] = texts(f);
for (const [k, rows] of Object.entries(all)) {
  ok(rows.length > 0, `${k}: 화면 글 ${rows.length}개를 읽음`);
  ok(hit(rows, /서버/).length === 0, `${k}: 화면 글에 「서버」 없음`, hit(rows, /서버/).slice(0, 5));
  ok(hit(rows, /(다|요|오|죠|네|함|음|중|료)!/).length === 0, `${k}: 느낌표 없음`, hit(rows, /(다|요|오|죠|네|함|음|중|료)!/).slice(0, 5));   // 「시트 이름!칸」 같은 엑셀 주소는 빼고 봄
}
const lv = [...all.시험기록부, ...all.바깥틀, ...all.공통코드];
const one = (re, m, skip) => ok(hit(lv, re, skip).length === 0, m, hit(lv, re, skip).slice(0, 5));
one(/계속하기/, '「이어서 하기」 한 가지로 (「계속하기」 없음)');
one(/다시 스캔|스캔하면/, '허가증은 「읽기」로 (「스캔」 단추·안내 없음)');
one(/파일 선택|선택하세요/, '「고르기」 한 가지로 (「파일 선택」·「선택하세요」 없음)');
one(/이번 회차|회차 날짜/, '측정을 「회차」라고 부르지 않음');
one(/(?<!시료)채취기록부(를|와|에 |의 |\(| 모두| 넣기| 끌어| \$|<)/, '문서 이름은 「시료채취기록부」 한 가지로 (「채취기록부」는 폴더 이름만)');
one(/(놓으면|연결하면|고르면|읽으면|넣으면) [^<`'"]{0,40}(들어갑니다|시작됩니다|읽습니다|보입니다|채워집니다|저장됩니다|연결됩니다|만들어집니다|생깁니다|열립니다)/, '「놓으면 ~합니다」 꼴의 안내 글 없음', /붙여 넣으면|프로그램이 자동으로 읽습니다/);
one(/저절로/, '「자동으로」 한 가지로 (「저절로」 없음)');
one(/지울 수 없습니다/, '파일·폴더는 「삭제」로 (「지울 수 없습니다」 없음)');
ok(hit(all.성적서, /(저장|삭제|생성|분석|추가|초기화|되돌리기|넣기) 실패/, /console/).filter(x => !/인식 실패|양식 채우기|미리보기 실패|옮기기 실패|찾기 실패|인식기 실패|이미지 저장 실패/.test(x)).length === 0, '성적서: 알림 글은 「~하지 못했습니다」 (「~ 실패」 없음)', hit(all.성적서, /(저장|삭제|생성|분석|추가|초기화|되돌리기|넣기) 실패/).slice(0, 5));
const use = fs.readFileSync(path.join(T, 'labform', '사용법.txt'), 'utf8');
ok(!/서버/.test(use), '사용법.txt 에 「서버」 없음', (use.match(/.{0,20}서버.{0,20}/) || [])[0]);
ok(/표준물질/.test(use) && /연혁/.test(use) && /QA\/QC/.test(use) && /폴더의 엑셀을 읽는 규칙/.test(use) && /삭제/.test(use) && /번호/.test(use) && /첫 화면/.test(use), '사용법.txt: 첫 화면·표준물질 연혁·QA/QC·폴더 읽기·삭제·번호 규칙이 있음');
console.log(`wording: 시험 ${fail ? '실패' : '통과'} ${pass}/${pass + fail}`); process.exit(fail ? 1 : 0);
