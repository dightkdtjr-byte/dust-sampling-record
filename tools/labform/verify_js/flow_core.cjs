// 공유 폴더 공통 코드: 긴 이름의 확장자(68) · 두 PC가 같은 순간에 측정 폴더를 만들 때(70)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_core'); try {
  const p = await T.newPage(true);
  const s = await p.evaluate(() => { const long = '261120_먼지_가람산업(주) 가나다 일반산업단지 제2공장 열병합발전소 폐기물 소각시설 (대기 1종 사업장)_#1 소각로 방지시설 후단_시험기록부.xlsx';
    return { a: LVShare.safe(long), b: LVShare.safe('01. 가람산업(주) #1'), c: LVShare.safe('짧은 이름.xlsx'), d: LVShare.safe('가'.repeat(120)), e: LVShare.safe('가'.repeat(100) + '.견본자료') }; });
  console.log(JSON.stringify(s));
  R.chk(/\.xlsx$/.test(s.a) && s.a.length === 80, '1. 80자를 넘는 이름도 확장자(.xlsx)가 남음', s.a);
  R.chk(s.b === '01. 가람산업(주) #1' && s.c === '짧은 이름.xlsx' && s.d.length === 80 && s.e.length === 80, '2. 짧은 이름·폴더 이름은 그대로, 확장자 없는 긴 이름은 80자', s);
  // 다른 PC가 같은 순간에 만든 것처럼: 내 측정 폴더가 만들어지는 바로 그때 다른 폴더를 끼워 넣음
  const out = await p.evaluate(async () => {
    const h = await LVShare.ready(false), y = String(new Date().getFullYear()), day = y + '-03-02', rnd = LVShare.ROUND(day), root = await navigator.storage.getDirectory();
    const rival = async (dir, meta) => { const d = await (await root.getDirectoryHandle(y, { create: true })).getDirectoryHandle(dir, { create: true }); for (const k of ['채취기록부', '시험기록부', '성적서']) await d.getDirectoryHandle(k, { create: true }); const w = await (await (await d.getDirectoryHandle('_프로그램용', { create: true })).getFileHandle('폴더.json', { create: true })).createWritable(); await w.write(JSON.stringify(Object.assign({ made: '2020-01-01T00:00:00.000Z' }, meta))); await w.close(); };
    const names = async () => { const o = []; for await (const [n] of (await root.getDirectoryHandle(y)).entries()) if (/^(\d+\. |채취 |분석 전 )/.test(n)) o.push(n); return o.sort(); };
    const orig = FileSystemDirectoryHandle.prototype.getDirectoryHandle; let hook = null;
    FileSystemDirectoryHandle.prototype.getDirectoryHandle = async function (n, o) { if (hook && o && o.create && hook.re.test(n)) { const fn = hook.fn; hook = null; await fn(); } return orig.call(this, n, o); };
    const res = {};
    try {
      hook = { re: /^채취 .*가람산업/, fn: () => rival('01. (주)가나다 #1', { site: '(주)가나다', round: rnd, stack: '#1', no: 1 }) };
      await LVShare.sub(h, LVShare.jobPath(day, '가람산업(주)', '#1', '시험기록부', day), true); res.a = await names();
      hook = { re: /^채취 .*견본산업/, fn: () => rival('03. 견본산업(주) #3 먼저', { site: '견본산업(주)', round: rnd, stack: '#3', no: 3 }) };
      await LVShare.write(h, LVShare.jobPath(day, '견본산업(주)', '#3', '시험기록부', day), '견본.txt', 'x'); res.b = await names();
      res.file = await LVShare.readText(h, LVShare.jobPath(day, '견본산업(주)', '#3', '시험기록부', day), '견본.txt');
      res.ms = (await h.measures()).map(i => [i.dir, i.no]);
    } finally { FileSystemDirectoryHandle.prototype.getDirectoryHandle = orig; }
    return res; });
  console.log(JSON.stringify(out));
  R.chk(out.a.includes('01. (주)가나다 #1') && out.a.includes(`채취 ${String(new Date().getFullYear()).slice(2)}. 03. 02. 가람산업(주) #1`) && out.a.length === 2, '3. 번호 없는 측정은 다른 PC가 만든 진짜 1번과 겹치지 않음', out.a);
  R.chk(out.b.filter(x => /견본산업/.test(x)).length === 1 && out.b.includes('03. 견본산업(주) #3 먼저') && out.file === 'x', '4. 같은 측정 폴더가 둘 생기면 먼저 만든 폴더 하나만 씀', out.b);
  R.chk(new Set(out.ms.map(x => x[0])).size === out.ms.length && out.ms.filter(x => !x[1]).length === 1, '5. 폴더 이름이 겹치지 않음 · 번호 없는 측정은 번호 0', out.ms);
  console.log('errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
