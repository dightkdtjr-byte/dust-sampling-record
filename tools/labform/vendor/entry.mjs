// 브라우저 묶음 입구: window.LabRecalc
import { recalcWorkbookCaches } from './xlsxRecalc.mjs';

const toZip = async (zipOrBytes) => {
  if (zipOrBytes && typeof zipOrBytes.file === 'function') return zipOrBytes;
  const root = typeof window !== 'undefined' ? window : globalThis;
  if (!root.JSZip) throw new Error('LabRecalc: JSZip 이 없다 (JSZip 객체를 넘기거나 jszip 을 먼저 읽을 것)');
  return root.JSZip.loadAsync(zipOrBytes);
};

// computeCells(zip, { cells, inputs, today, compat, write })
//   zip    : JSZip 객체 (또는 파일 바이트 — window.JSZip 이 있으면 읽는다)
//   cells  : ["시트!A1", …] 돌려받을 칸 (없으면 모든 계산식 칸)
//   inputs : { "시트!A1": 값 } 입력칸 값 바꾸기 (write:false 일 때만; 파일은 그대로)
//   write  : 기본 false — true 면 zip 안 시트의 저장값을 새 계산값으로 바꾼다
// → { values: { "시트!A1": 값 }, stats: { computed, failed, failures, ms } }
//    값: 숫자·글자·true/false·null(빈칸)·'#DIV/0!' 같은 엑셀 에러 글자·'#FAIL!'(엔진이 계산 못 함)
async function computeCells(zipOrBytes, { cells = null, inputs = null, today = new Date(), compat = 'excel', write = false } = {}) {
  const zip = await toZip(zipOrBytes);
  const t0 = typeof performance !== 'undefined' ? performance.now() : Date.now();
  const collect = cells ? null : [];
  const res = await recalcWorkbookCaches(zip, { today, compat, write, inputs, collect, lazy: !!cells && !write });
  const values = {};
  const keys = cells || collect.map((c) => `${/^[A-Za-z0-9_.가-힣]+$/.test(c.sheet) ? c.sheet : `'${c.sheet.replace(/'/g, "''")}'`}!${c.addr}`);
  for (const k of keys) values[k] = res.get(k);
  const ms = (typeof performance !== 'undefined' ? performance.now() : Date.now()) - t0;
  return { values, stats: { computed: res.computed, failed: res.failed, failures: res.failures, ms } };
}

const api = { recalcWorkbookCaches, computeCells, version: 'spike-v6.1' };
const root = typeof window !== 'undefined' ? window : globalThis;
root.LabRecalc = api;
export { recalcWorkbookCaches, computeCells };
