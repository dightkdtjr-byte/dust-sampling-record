// 엑셀 파일 안의 계산식 결과(저장값)를 프로그램이 직접 계산해 채워 넣는다.
//
// [spike copy] 원본 src/xlsxRecalc.js 를 시험기록부 19종에 맞춰 고친 사본.
//   원본은 fast-formula-parser 의 계산 기능(연산자·함수)을 그대로 썼는데, 그 도구는
//   (1) IF(칸참조, …) 를 늘 참으로 보고 (2) 배열 계산(SUMPRODUCT·AGGREGATE·MMULT 안의 범위 연산)을 못 하고
//   (3) COUNTIFS·INDIRECT·TEXTJOIN·SLOPE 등이 없다. 그래서 이 사본은 그 도구를 "수식 읽기(문법)"에만 쓰고,
//   연산자·함수·참조·배열 계산은 아래 엔진이 직접 한다 (엑셀/리브레오피스 규칙).
import FormulaParserModule from 'fast-formula-parser';
import FormulaOperators from 'fast-formula-parser/formulas/operators.js';
import FormulaHelperModule from 'fast-formula-parser/formulas/helpers.js';

// (원본 그대로) 계산 도구의 함수를 그대로 쓰게 되는 경우(아래 엔진에 없는 함수)를 위한 빈칸 처리 보정
{
  const Infix = (FormulaOperators && (FormulaOperators.Infix || FormulaOperators.default?.Infix)) || null;
  if (Infix && !Infix.__blankAware) {
    const original = Infix.compareOp;
    Infix.compareOp = (value1, infix, value2, isArray1, isArray2) => {
      const first = (v, isArr) => (isArr && Array.isArray(v) ? v[0]?.[0] : v);
      const a = first(value1, isArray1); const b = first(value2, isArray2);
      if ((a === null || a === undefined) && typeof b === 'string') return original('', infix, b, false, false);
      if ((b === null || b === undefined) && typeof a === 'string') return original(a, infix, '', false, false);
      return original(value1, infix, value2, isArray1, isArray2);
    };
    Infix.__blankAware = true;
  }
  const helperRoot = FormulaHelperModule && (FormulaHelperModule.FormulaHelpers ? FormulaHelperModule : FormulaHelperModule.default);
  const H = helperRoot && helperRoot.FormulaHelpers;
  const Types = helperRoot && helperRoot.Types;
  if (H && Types && !H.__blankAware) {
    const originalAccept = H.accept.bind(H);
    H.accept = (param, type = null, defValue, flat = true, allowSingleValue = false) => {
      if (param && typeof param === 'object' && !Array.isArray(param) && 'value' in param && param.value === null && !param.isArray) {
        const types = Array.isArray(type) ? type : [type];
        if (types.includes(Types.STRING)) return '';
        if (types.includes(Types.NUMBER) || types.includes(Types.NUMBER_NO_BOOLEAN)) return 0;
        if (types.includes(Types.BOOLEAN)) return false;
      }
      return originalAccept(param, type, defValue, flat, allowSingleValue);
    };
    const originalCheck = H.checkFunctionResult.bind(H);
    H.checkFunctionResult = (result) => (result === null || result === undefined ? 0 : originalCheck(result));
    H.__blankAware = true;
  }
}

const FormulaParser = FormulaParserModule.default || FormulaParserModule;
const { FormulaError } = FormulaParser;

const colToNum = (letters) => {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
};
const numToCol = (n) => {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
};
// XML 규칙: 글 안의 줄바꿈 CRLF·CR 은 LF 로 읽는다 (엑셀·리브레오피스가 그렇게 읽는다). &#13; 로 적은 것은 그대로
const decodeXml = (text) => String(text).replace(/\r\n?/g, '\n')
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
  .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&amp;/g, '&');
// 엑셀이 글자를 _x000D_ 처럼 적어 둔 것
const unescapeOoxml = (text) => (text.includes('_x') ? text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16))) : text);
const encodeXml = (text) => String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const attr = (attrs, name) => {
  const m = new RegExp(`\\b${name}="([^"]*)"`).exec(attrs);
  return m ? m[1] : null;
};

// 공유 수식(shared formula): 기준 칸의 수식을 행·열 차이만큼 옮긴다. 문자열·$고정·시트 이름은 그대로 둔다
const shiftFormula = (formula, dRow, dCol) => {
  if (!dRow && !dCol) return formula;
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < formula.length) { if (formula[j] === '"') { if (formula[j + 1] === '"') { j += 2; continue; } break; } j += 1; }
      out += formula.slice(i, j + 1); i = j + 1; continue;
    }
    if (ch === "'") {
      let j = i + 1;
      while (j < formula.length) { if (formula[j] === "'") { if (formula[j + 1] === "'") { j += 2; continue; } break; } j += 1; }
      out += formula.slice(i, j + 1); i = j + 1; continue;
    }
    const m = /^(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/.exec(formula.slice(i));
    const prev = i > 0 ? formula[i - 1] : '';
    if (m && !/[A-Za-z0-9_.ㄱ-힝]/.test(prev)) {
      const [, cAbs, col, rAbs, row] = m;
      const newCol = cAbs ? col : numToCol(colToNum(col) + dCol);
      const newRow = rAbs ? row : String(Number(row) + dRow);
      out += `${cAbs}${newCol}${rAbs}${newRow}`;
      i += m[0].length; continue;
    }
    out += ch; i += 1;
  }
  return out;
};

// ───────────────────────── 값의 종류 ─────────────────────────
// 낱값: 숫자 · 글자 · 참/거짓 · null(빈칸) · FormulaError(에러)
// 참조: { ref: { sheet?, row, col } } 또는 { ref: { sheet?, from:{row,col}, to:{row,col} } }
// 배열: 2차원 배열(행들의 배열). 덧붙은 속성 — nr: 원래 행 수(시트의 마지막 자료 행 뒤는 잘라 두고 tail 로 대신),
//       nc: 열 수, tail: 잘린 행들의 값(한 행, 없으면 모두 빈칸), org: 범위에서 온 배열의 왼쪽 위 칸(암묵적 교차용)
const isErr = (v) => v instanceof FormulaError || (v !== null && typeof v === 'object' && !Array.isArray(v) && typeof v.error === 'string' && v.error.startsWith('#'));
const errText = (v) => (v instanceof FormulaError ? v.error : (v && v.error) || '#VALUE!');
const EXCEL_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']);
const isExcelErr = (v) => isErr(v) && !v.failed && EXCEL_ERRORS.has(errText(v));
const E_VALUE = FormulaError.VALUE; const E_NA = FormulaError.NA; const E_REF = FormulaError.REF;
const E_DIV0 = FormulaError.DIV0; const E_NUM = FormulaError.NUM; const E_NAME = FormulaError.NAME;
// 계산하지 못함(모르는 함수·내부 오류): 엑셀 에러와 구분해 저장값을 비워 둔다 (엑셀이 열 때 계산)
const failedError = (why) => { const e = new FormulaError('#VALUE!', String(why || 'failed'), {}); e.failed = true; return e; };
const isRef = (v) => v !== null && typeof v === 'object' && !Array.isArray(v) && v.ref !== undefined && !(v instanceof FormulaError);
const isArr = Array.isArray;
const OMIT = Symbol('omitted'); // 함수 인자를 비워 둠: IF(a,,b)

const mkArr = (rows, nr, nc, tail, org) => { rows.nr = nr; rows.nc = nc; if (tail) rows.tail = tail; if (org) rows.org = org; return rows; };
const arrRows = (a) => (a.nr !== undefined ? a.nr : a.length);
const arrCols = (a) => (a.nc !== undefined ? a.nc : (a.length ? a[0].length : 0));
const arrGet = (a, i, j) => (i < a.length ? a[i][j] : (a.tail ? a.tail[j] : null));
// 모든 값을 돈다. 잘린 행(tail)은 한 번만 부르고 몇 번 되풀이되는지(count)를 알려 준다
const eachVal = (a, cb) => {
  for (let i = 0; i < a.length; i += 1) { const line = a[i]; for (let j = 0; j < line.length; j += 1) cb(line[j], 1); }
  const rest = arrRows(a) - a.length;
  if (rest > 0) { const nc = arrCols(a); for (let j = 0; j < nc; j += 1) cb(a.tail ? a.tail[j] : null, rest); }
};
const fullRows = (a) => { // 잘린 행까지 모두 편 배열
  const nr = arrRows(a); if (a.length >= nr) return a;
  const nc = arrCols(a); const out = a.slice();
  const t = a.tail || new Array(nc).fill(null);
  for (let i = a.length; i < nr; i += 1) out.push(t);
  return mkArr(out, nr, nc);
};

// 리브레오피스/엑셀의 "거의 같음": 끝자리 이진수 오차는 같은 값으로 본다 (0.1+0.2=0.3 → 참)
const approxEqual = (a, b) => {
  if (a === b) return true;
  const x = a - b;
  return (x < 0 ? -x : x) < ((a < 0 ? -a : a) * (1 / (16777216 * 16777216)));
};
const approxAdd = (a, b) => (((a < 0 && b > 0) || (b < 0 && a > 0)) && approxEqual(a, -b) ? 0 : a + b);
const approxSub = (a, b) => (((a < 0 && b < 0) || (a > 0 && b > 0)) && approxEqual(a, b) ? 0 : a - b);
const approxFloor = (x) => { const f = Math.floor(x); return approxEqual(x, f + 1) ? f + 1 : f; };

// 숫자 → 글자 (일반 서식: 유효 15자리)
const numText = (n) => {
  if (n === 0) return '0';
  const abs = Math.abs(n);
  let e = Math.floor(Math.log10(abs));
  if (abs >= 10 ** (e + 1)) e += 1; else if (abs < 10 ** e) e -= 1;
  // 유효 15자리: 리브레오피스처럼 10의 거듭제곱을 곱해 반올림한다 (끝자리가 같게)
  let scaled = abs * 10 ** (14 - e);
  if (!Number.isFinite(scaled)) scaled = Number(abs.toPrecision(15)) * 10 ** (14 - e);
  let digits = Math.round(scaled);
  if (!Number.isFinite(digits)) { const p = Number(n.toPrecision(15)); const [m, x] = p.toExponential().split('e'); return `${m}E${Number(x) < 0 ? '-' : '+'}${String(Math.abs(Number(x))).padStart(2, '0')}`; }
  if (digits >= 1e15) { digits = Math.round(digits / 10); e += 1; }
  const d = String(digits).padStart(15, '0');
  const sign = n < 0 ? '-' : '';
  if (e >= 15 || e < -10) {
    const frac = d.slice(1).replace(/0+$/, '');
    return `${sign}${d[0]}${frac ? `.${frac}` : ''}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
  }
  if (e >= 0) { const frac = d.slice(e + 1).replace(/0+$/, ''); return `${sign}${d.slice(0, e + 1)}${frac ? `.${frac}` : ''}`; }
  return `${sign}0.${'0'.repeat(-e - 1)}${d.replace(/0+$/, '')}`;
};
const toStr = (v) => {
  if (typeof v === 'string') return v;
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return numText(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
};
const DAY_MS = 86400000;
const dateSerial = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / DAY_MS);
// 글자 → 숫자 (엑셀이 셈에서 글자를 숫자로 볼 때): 숫자·퍼센트·날짜·시각
const parseNumberText = (text) => {
  const t = text.trim();
  if (t === '') return null;
  let m = /^([+-]?)(\d{1,3}(?:,\d{3})+|\d+)?(\.\d*)?(?:[eE]([+-]?\d+))?(%?)$/.exec(t);
  if (m && (m[2] !== undefined || (m[3] !== undefined && m[3].length > 1))) {
    const n = Number(`${m[1]}${(m[2] || '0').replace(/,/g, '')}${m[3] && m[3].length > 1 ? m[3] : ''}${m[4] !== undefined ? `e${m[4]}` : ''}`);
    if (!Number.isFinite(n)) return null;
    return m[5] ? n / 100 : n;
  }
  const parts = parseDateTime(t);
  return parts ? parts.date + parts.time : null;
};
// 날짜·시각 글자 → { date: 날짜 일련번호(없으면 0), time: 하루 중 시각(0~1) }
function parseDateTime(text) {
  const t = text.trim();
  const m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?$/.exec(t);
  if (m) {
    const mo = Number(m[2]); const d = Number(m[3]);
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    return { date: dateSerial(Number(m[1]), mo, d), time: m[4] !== undefined ? (Number(m[4]) * 3600 + Number(m[5]) * 60 + Number(m[6] || 0)) / 86400 : 0 };
  }
  const tm = parseTimeText(t);
  return tm === null ? null : { date: 0, time: tm };
}
function parseTimeText(t) {
  const m = /^(\d{1,4}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*([AaPp][Mm]?)?$/.exec(t.trim());
  if (!m) return null;
  let h = Number(m[1]); const mi = Number(m[2]); const s = Number(m[3] || 0);
  if (mi > 59 || s >= 60) return null;
  if (m[4]) { if (h > 12) return null; const pm = /p/i.test(m[4]); h = (h % 12) + (pm ? 12 : 0); }
  return (h * 3600 + mi * 60 + s) / 86400;
}
const toNum = (v) => {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') { const n = parseNumberText(v); return n === null ? E_VALUE : n; }
  return isErr(v) ? v : E_VALUE;
};
const toBool = (v) => {
  if (typeof v === 'boolean') return v;
  if (v === null || v === undefined) return false;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; return E_VALUE; }
  return isErr(v) ? v : E_VALUE;
};
// 엑셀 비교: 숫자 < 글자 < 논리값. 글자는 대소문자 무시. 빈칸은 상대에 맞춰 0·""·FALSE
const typeRank = (v) => (typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : 3);
const compareValues = (a, b) => {
  if (a === null || a === undefined) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null || b === undefined) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = typeRank(a); const rb = typeRank(b);
  if (ra !== rb) return ra - rb;
  if (ra === 1) return approxEqual(a, b) ? 0 : (a < b ? -1 : 1);
  if (ra === 2) { const x = a.toUpperCase(); const y = b.toUpperCase(); return x === y ? 0 : (x < y ? -1 : 1); }
  return a === b ? 0 : (a ? 1 : -1);
};

// ROUND·TRUNC: 엑셀처럼 값의 유효 15자리로 본 뒤 자리를 맺는다 (1.005 → 1.01)
const roundDigits = (num, digits, mode) => {
  if (!Number.isFinite(num)) return E_NUM;
  digits = Math.trunc(digits);
  const cut = (x) => (mode === 'trunc' ? Math.trunc(x) : mode === 'up' ? Math.ceil(x) : Math.round(x));
  const text = String(Math.abs(Number(num.toPrecision(15))));
  let out;
  if (/e/i.test(text)) out = cut(Math.abs(num) * 10 ** digits) / 10 ** digits;
  else out = Number(`${cut(Number(`${text}e${digits}`))}e${-digits}`);
  if (!Number.isFinite(out)) out = 0;
  return num < 0 && out !== 0 ? -out : out;
};

// 와일드카드(* ? ~) 글자 → 정규식. 전체 일치(whole) 또는 부분(SEARCH)
const wildcardRegex = (pattern, whole) => {
  let re = '';
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length && '*?~'.includes(pattern[i + 1])) { re += pattern[i + 1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); i += 1; }
    else if (ch === '*') re += '[\\s\\S]*';
    else if (ch === '?') re += '[\\s\\S]';
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp(whole ? `^${re}$` : re, 'i');
};
const hasWildcard = (s) => /[*?]/.test(s);

// COUNTIF·COUNTIFS 조건 → 칸 값을 받아 참/거짓을 내는 함수
const makeCriteria = (crit) => {
  if (isErr(crit)) return (v) => isErr(v) && errText(v) === errText(crit);
  if (crit === null || crit === undefined) crit = 0; // 빈칸을 가리키는 조건은 0
  let op = '='; let operand = crit;
  if (typeof crit === 'string') {
    const m = /^(<=|>=|<>|=|<|>)/.exec(crit);
    if (m) { op = m[1]; operand = crit.slice(m[1].length); }
    if (typeof operand === 'string') {
      const n = operand.trim() === '' ? null : parseNumberText(operand);
      const u = operand.toUpperCase();
      if (n !== null) operand = n; else if (u === 'TRUE') operand = true; else if (u === 'FALSE') operand = false;
    }
  }
  if (typeof operand === 'number') {
    const num = (v) => (typeof v === 'number' ? v : (typeof v === 'string' && (op === '=' || op === '<>') ? parseNumberText(v) : null));
    switch (op) {
      case '=': return (v) => { const x = num(v); return x !== null && x === operand; };
      case '<>': return (v) => { const x = num(v); return !(x !== null && x === operand); };
      case '<': return (v) => typeof v === 'number' && v < operand;
      case '>': return (v) => typeof v === 'number' && v > operand;
      case '<=': return (v) => typeof v === 'number' && v <= operand;
      default: return (v) => typeof v === 'number' && v >= operand;
    }
  }
  if (typeof operand === 'boolean') {
    if (op === '=') return (v) => v === operand;
    if (op === '<>') return (v) => v !== operand;
    return () => false;
  }
  const text = String(operand);
  if (text === '') {
    // "" 또는 "=" : 빈칸만. "<>" : 빈칸이 아닌 칸
    if (op === '=') return (v) => v === null || v === undefined || (typeof crit === 'string' && crit === '' && v === '');
    if (op === '<>') return (v) => !(v === null || v === undefined);
    return () => false;
  }
  if (op === '=' || op === '<>') {
    const test = hasWildcard(text) || text.includes('~')
      ? ((re) => (v) => typeof v === 'string' && re.test(v))(wildcardRegex(text, true))
      : ((u) => (v) => typeof v === 'string' && v.toUpperCase() === u)(text.toUpperCase());
    return op === '=' ? test : (v) => !test(v);
  }
  const u = text.toUpperCase();
  return (v) => {
    if (typeof v !== 'string') return false;
    const x = v.toUpperCase();
    return op === '<' ? x < u : op === '>' ? x > u : op === '<=' ? x <= u : x >= u;
  };
};

// TEXT(값, 서식): 자주 쓰는 숫자 서식은 직접 (엑셀식 반올림), 그 밖은 계산 도구의 SSF
const formatNumber = (value, fmt) => {
  let m = /^(#,##)?0(?:\.(0+))?(%?)$/.exec(fmt);
  if (m) {
    const digits = m[2] ? m[2].length : 0;
    const scaled = m[3] ? value * 100 : value;
    const r = roundDigits(scaled, digits, 'round');
    let s = Math.abs(r).toFixed(digits);
    if (m[1]) { const [a, b] = s.split('.'); s = a.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (b !== undefined ? `.${b}` : ''); }
    return (scaled < 0 ? '-' : '') + s + (m[3] || '');
  }
  m = /^0(?:\.(0+))?E([+-])(0+)$/.exec(fmt);
  if (m) {
    const digits = m[1] ? m[1].length : 0;
    if (value === 0) return `0${digits ? `.${'0'.repeat(digits)}` : ''}E${m[2] === '+' ? '+' : ''}${'0'.repeat(m[3].length)}`;
    const p = Number(Math.abs(value).toPrecision(15));
    let ex = Math.floor(Math.log10(p));
    if (p >= 10 ** (ex + 1)) ex += 1; else if (p < 10 ** ex) ex -= 1;
    let mant = roundDigits(p / 10 ** ex, digits, 'round'); // 십진수 반올림 (1.0145 → 1.015)
    if (mant >= 10) { mant /= 10; ex += 1; }
    return `${value < 0 ? '-' : ''}${mant.toFixed(digits)}E${ex < 0 ? '-' : (m[2] === '+' ? '+' : '')}${String(Math.abs(ex)).padStart(m[3].length, '0')}`;
  }
  return null;
};

// ───────────────────────── 계산 엔진 ─────────────────────────
// books: Map(시트 이름 → { grid[row][col] = cell, formulas: [cell], maxRow, maxCol, pending })
function createEngine(books, names, today, stats, compat) {
  const SSF = FormulaParser.SSF;
  const E = { pos: null, depth: 0 };
  const parsers = [];
  const depParser = new FormulaParser.DepParser({ onVariable: () => null });
  // 계산 도구의 참조 모으기는 다른 시트의 범위와 좌표만 겹쳐도 칸 참조를 빼먹는다 → 그대로 다 모은다
  depParser.getCell = function getCell(ref) {
    if (ref.row != null && ref.col != null) this.data.push({ sheet: ref.sheet == null ? this.position.sheet : ref.sheet, row: ref.row, col: ref.col });
    return 0;
  };
  depParser.getRange = function getRange(ref) {
    if (ref.from && ref.from.row != null && ref.from.col != null) this.data.push({ sheet: ref.sheet == null ? this.position.sheet : ref.sheet, from: ref.from, to: ref.to });
    return [[0]];
  };
  // ROW(A1:A52)·COLUMN(…) 은 칸의 값을 읽지 않는다 → 참조로 치지 않는다 (엑셀도 순환 참조로 보지 않는다)
  const NO_VALUE_FNS = new Set(['ROW', 'COLUMN', 'ROWS', 'COLUMNS']);
  depParser.callFunction = function callFunction(name, args) {
    if (!NO_VALUE_FNS.has(String(name).toUpperCase())) for (const arg of args) if (arg != null) this.retrieveRef(arg);
    return { value: 0, ref: {} };
  };
  // INDEX(…):A9 처럼 함수 결과로 만든 범위: 계산 도구는 시트 전체로 봐서 없는 순환 참조가 생겼다 → 보이는 참조만 모은다
  depParser.utils.applyRange = (refs) => {
    let r1 = Infinity; let c1 = Infinity; let r2 = -1; let c2 = -1; let dynamic = false; let sheet;
    const proper = [];
    for (let ref of refs) {
      if (typeof ref === 'number') ref = { ref: { row: ref, col: undefined, wholeRow: true } };
      const r = ref && ref.ref;
      if (!r || ref instanceof FormulaError) { dynamic = true; continue; }
      let a1; let a2; let b1; let b2;
      if (r.from) { a1 = r.from.row; a2 = r.to.row; b1 = r.from.col; b2 = r.to.col; }
      else if (r.wholeRow) { a1 = r.row; a2 = r.row; b1 = 1; b2 = 16384; }
      else if (r.row !== undefined && r.col === undefined && Object.keys(r).length === 0) { dynamic = true; continue; }
      else if (r.row === undefined && r.col === undefined) { dynamic = true; continue; }
      else { a1 = r.row; a2 = r.row; b1 = r.col; b2 = r.col; }
      if (a1 === undefined || a1 === null) { a1 = 1; a2 = 1048576; }
      if (b1 === undefined || b1 === null) { b1 = 1; b2 = 16384; }
      if (r.sheet !== undefined && r.sheet !== null) sheet = r.sheet;
      proper.push(ref);
      if (a1 < r1) r1 = a1; if (a2 > r2) r2 = a2; if (b1 < c1) c1 = b1; if (b2 > c2) c2 = b2;
    }
    if (dynamic) { for (const ref of proper) depParser.retrieveRef(ref); return { value: 0, ref: {} }; }
    const out = r1 === r2 && c1 === c2 ? { ref: { row: r1, col: c1 } } : { ref: { from: { row: r1, col: c1 }, to: { row: r2, col: c2 } } };
    if (sheet !== undefined) out.ref.sheet = sheet;
    return out;
  };
  // 시트 이름은 대소문자를 가리지 않는다 (INDIRECT("'vinyl chloride'!A1"))
  const sheetAlias = new Map([...books.keys()].map((name) => [name.toLowerCase(), name]));
  const realSheet = (name) => (books.has(name) ? name : sheetAlias.get(String(name).toLowerCase()));
  const nullRows = new Map();
  const nullRow = (nc) => { let r = nullRows.get(nc); if (!r) { r = new Array(nc).fill(null); nullRows.set(nc, r); } return r; };
  const sheetOf = (ref) => (ref.sheet !== undefined && ref.sheet !== null ? (books.has(ref.sheet) ? ref.sheet : (sheetAlias.get(String(ref.sheet).toLowerCase()) || ref.sheet)) : E.pos.sheet);
  let evalCell;

  const cellValue = (sheet, row, col) => {
    const book = books.get(sheet);
    if (!book) return E_REF;
    const line = book.grid[row]; const cell = line && line[col];
    if (cell === undefined) return null;
    if (cell.formula === undefined) return cell.value;
    if (cell.state === 2) return cell.result;
    if (cell.state === 1) { stats.circular += 1; return cell.value; } // 순환 참조: 저장값
    stats.lazy += 1;
    return evalCell(sheet, cell); // 수식 글에 안 보이던 참조(INDIRECT 등): 그 자리에서 계산
  };
  const rangeCache = new Map();
  const rangeArray = (ref) => {
    const sheet = sheetOf(ref); const book = books.get(sheet);
    if (!book) return E_REF;
    let r1 = ref.from.row; let r2 = ref.to.row; let c1 = ref.from.col; let c2 = ref.to.col;
    if (r1 === null || r1 === undefined) { r1 = 1; r2 = 1048576; }
    if (c1 === null || c1 === undefined) { c1 = 1; c2 = Math.max(1, book.maxCol); }
    if (c2 > 16384) c2 = 16384;
    const nr = r2 - r1 + 1; const nc = c2 - c1 + 1;
    const fb = book.fbox;
    const constant = !fb || fb.r2 < r1 || fb.r1 > r2 || fb.c2 < c1 || fb.c1 > c2; // 범위 안에 수식이 없다 → 값이 안 바뀌니 재사용
    let key;
    if (constant) { key = `${sheet}|${r1},${c1},${r2},${c2}`; const hit = rangeCache.get(key); if (hit) return hit; }
    const last = Math.min(r2, book.maxRow);
    const rows = [];
    for (let r = r1; r <= last; r += 1) {
      const line = book.grid[r];
      if (!line) { rows.push(nullRow(nc)); continue; }
      const out = new Array(nc);
      for (let c = c1, j = 0; c <= c2; c += 1, j += 1) {
        const cell = line[c];
        out[j] = cell === undefined ? null : (cell.formula === undefined ? cell.value : (cell.state === 2 ? cell.result : cellValue(sheet, r, c)));
      }
      rows.push(out);
    }
    const arr = mkArr(rows, nr, nc, undefined, { sheet, row: r1, col: c1 });
    if (constant) rangeCache.set(key, arr);
    return arr;
  };
  // 참조 → 값 (칸: 낱값, 범위: 배열)
  const val = (a) => {
    if (a === null || typeof a !== 'object') return a;
    if (isArr(a) || a instanceof FormulaError) return a;
    if (a.ref !== undefined) {
      const r = a.ref;
      if (r.from) {
        if (r.from.row === r.to.row && r.from.col === r.to.col && r.from.row !== null && r.from.row !== undefined) return cellValue(sheetOf(r), r.from.row, r.from.col);
        return rangeArray(r);
      }
      if (r.row === undefined || r.col === undefined) return E_VALUE;
      return cellValue(sheetOf(r), r.row, r.col);
    }
    return E_VALUE; // 합집합 등
  };
  const first = (v) => (isArr(v) ? (arrRows(v) * arrCols(v) ? arrGet(v, 0, 0) : null) : v);
  const scalarArg = (a) => (a === OMIT || a === undefined ? undefined : first(val(a)));

  // 배열 계산: 낱값 함수 fn 을 배열의 칸마다 부른다 (한 칸·한 행·한 열짜리는 늘려서 맞춘다)
  const broadcast = (vals, fn) => {
    const n = vals.length;
    let count = 0; let only = -1;
    for (let k = 0; k < n; k += 1) if (isArr(vals[k])) { count += 1; only = k; }
    if (count === 0) return fn(vals[0], vals[1], vals[2], vals[3], vals[4]);
    let R = 1; let C = 1; let explicit = 0; let multi = false;
    let org; let orgOk = true; let orgR = 0; let orgC = 0;
    for (let k = 0; k < n; k += 1) {
      const a = vals[k]; if (!isArr(a)) continue;
      const r = arrRows(a); const c = arrCols(a);
      if (r > R) R = r; if (c > C) C = c;
      if (r > 1) { multi = true; if (a.length > explicit) explicit = a.length; }
      if (r * c > 1) {
        if (!a.org) orgOk = false;
        else if (!org) { org = a.org; orgR = r; orgC = c; }
        else if (org.row !== a.org.row || org.col !== a.org.col || org.sheet !== a.org.sheet || orgR !== r || orgC !== c) orgOk = false;
      }
    }
    if (!multi) explicit = 1;
    else for (let k = 0; k < n; k += 1) { const a = vals[k]; if (isArr(a)) { const r = arrRows(a); if (r > 1 && r < R && r > explicit) explicit = r; } }
    if (explicit > R) explicit = R;
    const args = vals.slice(); while (args.length < 5) args.push(undefined);
    let makeRow;
    if (count === 1) { // 흔한 경우: 배열이 하나 → 빈칸 결과는 한 번만 계산
      const a = vals[only]; const ar = arrRows(a);
      let nullDone = false; let nullVal;
      const one = (x) => {
        if (x === null) { if (!nullDone) { args[only] = null; nullVal = fn(args[0], args[1], args[2], args[3], args[4]); nullDone = true; } return nullVal; }
        args[only] = x; return fn(args[0], args[1], args[2], args[3], args[4]);
      };
      makeRow = (i) => {
        const ii = ar === 1 ? 0 : i;
        const line = ii < a.length ? a[ii] : (a.tail || nullRow(C));
        const out = new Array(C);
        for (let j = 0; j < C; j += 1) out[j] = one(line[j]);
        return out;
      };
    } else {
      const isA = vals.map(isArr); const rws = vals.map((a) => (isArr(a) ? arrRows(a) : 0)); const cls = vals.map((a) => (isArr(a) ? arrCols(a) : 0));
      makeRow = (i) => {
        const out = new Array(C);
        for (let j = 0; j < C; j += 1) {
          for (let k = 0; k < n; k += 1) {
            if (!isA[k]) continue;
            const a = vals[k]; const r = rws[k]; const c = cls[k];
            const jj = c === 1 ? 0 : j; const ii = r === 1 ? 0 : i;
            if (jj >= c || ii >= r) args[k] = E_NA;
            else args[k] = ii < a.length ? a[ii][jj] : (a.tail ? a.tail[jj] : null);
          }
          out[j] = fn(args[0], args[1], args[2], args[3], args[4]);
        }
        return out;
      };
    }
    const rows = new Array(explicit);
    for (let i = 0; i < explicit; i += 1) rows[i] = makeRow(i);
    let tail;
    if (R > explicit) { tail = makeRow(explicit); if (tail.every((x) => x === null)) tail = undefined; }
    return mkArr(rows, R, C, tail, orgOk && org ? org : undefined);
  };
  // 에러가 인자로 오면 그대로 돌려주는 감싸개 (대부분의 함수·연산자)
  const strict = (fn) => (a, b, c, d, e) => {
    if (a instanceof FormulaError) return a; if (b instanceof FormulaError) return b; if (c instanceof FormulaError) return c;
    if (d instanceof FormulaError) return d; if (e instanceof FormulaError) return e;
    return fn(a, b, c, d, e);
  };
  // 에러를 받아 처리하는 함수(ISERROR·IFERROR …): 계산 못 한 칸(failed)만은 그대로 번지게 한다
  const lenient = (fn) => (a, b, c, d, e) => {
    if (a instanceof FormulaError && a.failed) return a; if (b instanceof FormulaError && b.failed) return b;
    if (c instanceof FormulaError && c.failed) return c;
    return fn(a, b, c, d, e);
  };
  const fixNum = (x) => (Number.isFinite(x) ? (x === 0 ? 0 : x) : (Number.isNaN(x) ? E_VALUE : E_NUM));

  // ── 연산자 ──
  const arith = (op) => strict((a, b) => {
    const x = toNum(a); if (x instanceof FormulaError) return x;
    const y = toNum(b); if (y instanceof FormulaError) return y;
    return fixNum(op(x, y));
  });
  const OPS = {
    '+': arith(approxAdd),
    '-': arith(approxSub),
    '*': arith((x, y) => x * y),
    '/': strict((a, b) => {
      const x = toNum(a); if (x instanceof FormulaError) return x;
      const y = toNum(b); if (y instanceof FormulaError) return y;
      return y === 0 ? E_DIV0 : fixNum(x / y);
    }),
    '^': strict((a, b) => {
      const x = toNum(a); if (x instanceof FormulaError) return x;
      const y = toNum(b); if (y instanceof FormulaError) return y;
      if (x === 0 && y === 0) return E_NUM;
      if (x === 0 && y < 0) return E_DIV0;
      const r = x ** y; return Number.isNaN(r) ? E_NUM : fixNum(r);
    }),
    '&': strict((a, b) => toStr(a) + toStr(b)),
    '=': strict((a, b) => compareValues(a, b) === 0),
    '<>': strict((a, b) => compareValues(a, b) !== 0),
    '<': strict((a, b) => compareValues(a, b) < 0),
    '>': strict((a, b) => compareValues(a, b) > 0),
    '<=': strict((a, b) => compareValues(a, b) <= 0),
    '>=': strict((a, b) => compareValues(a, b) >= 0),
  };
  const applyInfix = (x, op, y) => broadcast([val(x), val(y)], OPS[op]);
  const negate = strict((a) => { const x = toNum(a); return x instanceof FormulaError ? x : (x === 0 ? 0 : -x); });
  const plusNum = strict((a) => toNum(a));
  const applyPrefix = (prefixes, value) => {
    let minus = 0; for (const p of prefixes) if (p === '-') minus += 1;
    if (minus === 0) return value;
    return broadcast([val(value)], minus % 2 ? negate : plusNum);
  };
  const percent = strict((a) => { const x = toNum(a); return x instanceof FormulaError ? x : x / 100; });
  const applyPostfix = (value) => broadcast([val(value)], percent);
  const applyRange = (refs) => {
    let sheet; let r1 = Infinity; let c1 = Infinity; let r2 = -1; let c2 = -1;
    for (let ref of refs) {
      if (ref instanceof FormulaError) return ref;
      if (typeof ref === 'number') ref = { ref: { row: ref, col: undefined } };
      if (!isRef(ref)) return E_VALUE;
      const r = ref.ref;
      if (r.sheet !== undefined && r.sheet !== null) { if (sheet !== undefined && sheet !== r.sheet) return E_VALUE; sheet = r.sheet; }
      let a1; let a2; let b1; let b2;
      if (r.from) { a1 = r.from.row; a2 = r.to.row; b1 = r.from.col; b2 = r.to.col; } else { a1 = r.row; a2 = r.row; b1 = r.col; b2 = r.col; }
      if (a1 === undefined || a1 === null) { a1 = 1; a2 = 1048576; }
      if (b1 === undefined || b1 === null) { b1 = 1; b2 = 16384; }
      if (a1 < r1) r1 = a1; if (a2 > r2) r2 = a2; if (b1 < c1) c1 = b1; if (b2 > c2) c2 = b2;
    }
    const out = r1 === r2 && c1 === c2 ? { ref: { row: r1, col: c1 } } : { ref: { from: { row: r1, col: c1 }, to: { row: r2, col: c2 } } };
    if (sheet !== undefined) out.ref.sheet = sheet;
    return out;
  };

  // ── 낱값 함수 (배열이 오면 칸마다) ──
  const S = (fn, acceptErrors) => {
    const g = acceptErrors ? lenient(fn) : strict(fn);
    return (args) => {
      const vals = new Array(args.length);
      for (let i = 0; i < args.length; i += 1) vals[i] = args[i] === OMIT ? undefined : val(args[i]);
      return broadcast(vals, g);
    };
  };
  const num1 = (fn) => S((a) => { const x = toNum(a); return x instanceof FormulaError ? x : fixNum(fn(x)); });
  const optNum = (v, def) => (v === undefined ? def : toNum(v));
  const trimText = (s) => toStr(s).replace(/^ +| +$/g, '').replace(/ {2,}/g, ' ');
  const substitute = (text, oldText, newText, instance) => {
    const src = toStr(text); const from = toStr(oldText); const to = toStr(newText);
    if (from === '') return src;
    if (instance === undefined) return src.split(from).join(to);
    const n0 = toNum(instance); if (n0 instanceof FormulaError) return n0;
    const n = Math.trunc(n0);
    if (n < 1) return E_VALUE;
    let at = -1;
    for (let i = 0; i < n; i += 1) { at = src.indexOf(from, at + 1); if (at < 0) return src; }
    return src.slice(0, at) + to + src.slice(at + from.length);
  };
  const serialToUTC = (serial) => new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * DAY_MS);
  const todaySerial = () => dateSerial(today.getFullYear(), today.getMonth() + 1, today.getDate());

  // ── 묶음 함수용 도구 ──
  // 숫자만 모은다: 범위·배열 안의 글자·논리값·빈칸은 건너뛰고, 직접 적은 값은 숫자로 바꾼다. 에러는 던진다
  const numsOf = (args) => {
    const out = [];
    for (const raw of args) {
      if (raw === OMIT) { out.push(0); continue; }
      const v = val(raw);
      if (isArr(v)) eachVal(v, (x, k) => { if (typeof x === 'number') { for (let i = 0; i < k; i += 1) out.push(x); } else if (x instanceof FormulaError) throw x; });
      else if (v instanceof FormulaError) throw v;
      else if (isRef(raw)) { if (typeof v === 'number') out.push(v); }
      else if (typeof v === 'number') out.push(v);
      else if (typeof v === 'boolean') out.push(v ? 1 : 0);
      else if (typeof v === 'string') { const x = toNum(v); if (x instanceof FormulaError) throw x; out.push(x); }
    }
    return out;
  };
  // 합: 리브레오피스처럼 잘림 오차를 따로 모아 더한다 (Neumaier) — SUM(0.1,0.2,-0.3) = 0
  const sum = (xs) => {
    let s = 0; let c = 0; let mem = 0;
    const add = (x) => { const t = s + x; c += Math.abs(s) >= Math.abs(x) ? (s - t) + x : (x - t) + s; s = t; };
    for (let i = 0; i < xs.length; i += 1) { const x = xs[i]; if (x === 0) continue; if (mem !== 0) add(mem); mem = x; }
    const total = s + c;
    if (!Number.isFinite(total)) return s + mem;
    if (mem === 0) return total;
    // 마지막 값이 그때까지의 합을 거의 지우면 0 (리브레오피스 KahanSum 과 같게)
    if (((mem < 0 && total > 0) || (total < 0 && mem > 0)) && approxEqual(mem, -total)) return 0;
    return total + mem;
  };
  const asArr = (v) => (isArr(v) ? v : mkArr([[v]], 1, 1));
  const logical = (args, isAnd) => {
    let seen = false; let res = isAnd; let err = null;
    const use = (b) => { seen = true; if (isAnd) { if (!b) res = false; } else if (b) res = true; };
    for (const raw of args) {
      if (raw === OMIT) { use(false); continue; }
      const v = val(raw);
      if (isArr(v)) eachVal(v, (x) => { if (x instanceof FormulaError) { if (!err) err = x; } else if (typeof x === 'boolean') use(x); else if (typeof x === 'number') use(x !== 0); });
      else if (v instanceof FormulaError) { if (!err) err = v; }
      else if (typeof v === 'boolean') use(v);
      else if (typeof v === 'number') use(v !== 0);
      else if (typeof v === 'string' && !isRef(raw)) { const b = toBool(v); if (b instanceof FormulaError) { if (!err) err = b; } else use(b); }
    }
    if (err) return err;
    return seen ? res : E_VALUE;
  };
  const xyPairs = (ya, xa) => {
    const Y = fullRows(asArr(val(ya))); const X = fullRows(asArr(val(xa)));
    if (Y instanceof FormulaError) throw Y; if (X instanceof FormulaError) throw X;
    const ys = []; const xs = [];
    Y.forEach((line) => line.forEach((v) => ys.push(v))); X.forEach((line) => line.forEach((v) => xs.push(v)));
    if (ys.length !== xs.length) throw E_NA;
    const py = []; const px = [];
    for (let i = 0; i < ys.length; i += 1) {
      if (ys[i] instanceof FormulaError) throw ys[i]; if (xs[i] instanceof FormulaError) throw xs[i];
      if (typeof ys[i] === 'number' && typeof xs[i] === 'number') { py.push(ys[i]); px.push(xs[i]); }
    }
    const n = px.length;
    if (n === 0) return { n: 0 };
    const mx = sum(px) / n; const my = sum(py) / n;
    let sxy = 0; let sxx = 0; let syy = 0;
    for (let i = 0; i < n; i += 1) { const dx = px[i] - mx; const dy = py[i] - my; sxy += dx * dy; sxx += dx * dx; syy += dy * dy; }
    return { n, mx, my, sxy, sxx, syy };
  };
  const parseRefText = (text) => {
    let t = String(text).trim(); let sheet;
    let m = /^'((?:[^']|'')+)'!(.+)$/.exec(t) || /^([^'!]+)!(.+)$/.exec(t);
    if (m) { sheet = m[1].replace(/''/g, "'"); t = m[2]; }
    m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(t);
    if (!m) {
      const named = !sheet && names.get(t.toUpperCase());
      if (!named) return E_REF;
      return named.from ? { ref: { sheet: named.sheet, from: { ...named.from }, to: { ...named.to } } } : { ref: { sheet: named.sheet, row: named.row, col: named.col } };
    }
    if (sheet !== undefined) { sheet = realSheet(sheet); if (sheet === undefined) return E_REF; }
    const c1 = colToNum(m[1].toUpperCase()); const r1 = Number(m[2]);
    if (r1 < 1 || r1 > 1048576 || c1 > 16384) return E_REF;
    let out;
    if (m[3]) {
      const c2 = colToNum(m[3].toUpperCase()); const r2 = Number(m[4]);
      out = { ref: { from: { row: Math.min(r1, r2), col: Math.min(c1, c2) }, to: { row: Math.max(r1, r2), col: Math.max(c1, c2) } } };
    } else out = { ref: { row: r1, col: c1 } };
    if (sheet !== undefined) out.ref.sheet = sheet;
    return out;
  };
  const refBox = (a) => { // 참조 → { sheet, r1, c1, r2, c2 }
    const r = a.ref;
    if (r.from) return { sheet: r.sheet, r1: r.from.row ?? 1, c1: r.from.col ?? 1, r2: r.to.row ?? 1048576, c2: r.to.col ?? 16384 };
    return { sheet: r.sheet, r1: r.row, c1: r.col, r2: r.row, c2: r.col };
  };
  const boxRef = (sheet, r1, c1, r2, c2) => {
    const out = r1 === r2 && c1 === c2 ? { ref: { row: r1, col: c1 } } : { ref: { from: { row: r1, col: c1 }, to: { row: r2, col: c2 } } };
    if (sheet !== undefined && sheet !== null) out.ref.sheet = sheet;
    return out;
  };
  const matchOne = (list) => strict((want) => {
    // 찾는 값이 빈칸: 엑셀은 0 으로 본다. 리브레오피스는 ""(빈 글자)로 본다 (compat: 'lo' 일 때만 그렇게)
    if (want === null || want === undefined) want = compat === 'lo' ? '' : 0;
    if (typeof want === 'string') {
      if (hasWildcard(want) || want.includes('~')) {
        const re = wildcardRegex(want, true);
        for (let i = 0; i < list.length; i += 1) if (typeof list[i] === 'string' && re.test(list[i])) return i + 1;
        return E_NA;
      }
      const u = want.toUpperCase();
      for (let i = 0; i < list.length; i += 1) if (typeof list[i] === 'string' && list[i].toUpperCase() === u) return i + 1;
      return E_NA;
    }
    for (let i = 0; i < list.length; i += 1) if (list[i] === want) return i + 1;
    return E_NA;
  });
  const matchSorted = (list, mode) => strict((want) => {
    if (want === null || want === undefined) want = 0;
    let found = -1;
    for (let i = 0; i < list.length; i += 1) {
      const v = list[i];
      if (v === null || v === undefined || v instanceof FormulaError || typeof v !== typeof want) continue;
      const c = compareValues(v, want);
      if (mode > 0 ? c <= 0 : c >= 0) found = i; else break;
    }
    return found >= 0 ? found + 1 : E_NA;
  });

  // ── 함수 표 ── (인자는 참조·배열·낱값·OMIT 그대로 받는다)
  const FN = {
    // 글자
    TRIM: S((s) => trimText(s)),
    UPPER: S((s) => toStr(s).toUpperCase()),
    LOWER: S((s) => toStr(s).toLowerCase()),
    LEN: S((s) => toStr(s).length),
    LEFT: S((s, n) => { const k = optNum(n, 1); if (k instanceof FormulaError) return k; return k < 0 ? E_VALUE : toStr(s).slice(0, Math.trunc(k)); }),
    RIGHT: S((s, n) => { const k = optNum(n, 1); if (k instanceof FormulaError) return k; if (k < 0) return E_VALUE; const t = toStr(s); const m = Math.trunc(k); return m === 0 ? '' : t.slice(-m); }),
    MID: S((s, start, n) => {
      const a = toNum(start); if (a instanceof FormulaError) return a;
      const b = toNum(n); if (b instanceof FormulaError) return b;
      if (a < 1 || b < 0) return E_VALUE;
      return toStr(s).substr(Math.trunc(a) - 1, Math.trunc(b));
    }),
    FIND: S((find, within, start) => {
      const st = optNum(start, 1); if (st instanceof FormulaError) return st;
      const f = toStr(find); const w = toStr(within); const from = Math.trunc(st);
      if (from < 1 || from > w.length + 1) return E_VALUE;
      const at = w.indexOf(f, from - 1);
      return at < 0 ? E_VALUE : at + 1;
    }),
    SEARCH: S((find, within, start) => {
      const st = optNum(start, 1); if (st instanceof FormulaError) return st;
      const f = toStr(find); const w = toStr(within); const from = Math.trunc(st);
      if (from < 1 || from > w.length) return E_VALUE;
      if (hasWildcard(f) || f.includes('~')) {
        const m = wildcardRegex(f, false).exec(w.slice(from - 1));
        return m ? m.index + from : E_VALUE;
      }
      const at = w.toUpperCase().indexOf(f.toUpperCase(), from - 1);
      return at < 0 ? E_VALUE : at + 1;
    }),
    SUBSTITUTE: S(substitute),
    REPT: S((s, n) => { const k = toNum(n); if (k instanceof FormulaError) return k; return k < 0 ? E_VALUE : toStr(s).repeat(Math.trunc(k)); }),
    CHAR: S((n) => { const k = toNum(n); if (k instanceof FormulaError) return k; const c = Math.trunc(k); return c < 1 || c > 255 ? E_VALUE : String.fromCharCode(c); }),
    EXACT: S((a, b) => toStr(a) === toStr(b)),
    VALUE: S((s) => {
      if (typeof s === 'number') return s;
      if (s === null || s === undefined) return 0;
      if (typeof s !== 'string') return E_VALUE;
      const n = parseNumberText(s); return n === null ? E_VALUE : n;
    }),
    TEXT: S((v, fmt) => {
      const f = toStr(fmt);
      let x = v;
      if (typeof x === 'string') { const n = parseNumberText(x); if (n === null) return x; x = n; }
      if (typeof x === 'boolean') return x ? 'TRUE' : 'FALSE';
      if (x === null || x === undefined) x = 0;
      if (f === '') return '';
      if (/^general$/i.test(f) || f === '@') return numText(x);
      const own = formatNumber(x, f);
      if (own !== null) return compat === 'lo' && /^-[0.,]*%?$/.test(own) ? own.slice(1) : own; // 리브레오피스는 -0.00 을 0.00 으로
      try { return SSF.format(f, x); } catch { return E_VALUE; }
    }),
    N: S((v) => (typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : 0)),
    T: S((v) => (typeof v === 'string' ? v : '')),
    // 정보·논리
    ISNUMBER: S((v) => typeof v === 'number', true),
    ISTEXT: S((v) => typeof v === 'string', true),
    ISNONTEXT: S((v) => typeof v !== 'string', true),
    ISLOGICAL: S((v) => typeof v === 'boolean', true),
    ISBLANK: S((v) => v === null || v === undefined, true),
    ISERROR: S((v) => v instanceof FormulaError, true),
    ISERR: S((v) => v instanceof FormulaError && v.error !== '#N/A', true),
    ISNA: S((v) => v instanceof FormulaError && v.error === '#N/A', true),
    NOT: S((v) => { const b = toBool(v); return b instanceof FormulaError ? b : !b; }),
    TRUE: () => true,
    FALSE: () => false,
    NA: () => E_NA,
    PI: () => Math.PI,
    IF: (args) => {
      if (args.length < 2) return E_VALUE;
      const t = args[0] === OMIT ? false : val(args[0]);
      if (!isArr(t)) { // 조건이 낱값이면 고른 쪽을 참조 그대로 돌려준다 (범위도 그대로 넘어간다)
        if (t instanceof FormulaError) return t;
        const b = toBool(t); if (b instanceof FormulaError) return b;
        if (b) return args[1] === OMIT ? 0 : args[1];
        if (args.length < 3) return false;
        return args[2] === OMIT ? 0 : args[2];
      }
      stats.arrayIf = (stats.arrayIf || 0) + 1;
      const a = args[1] === OMIT ? 0 : val(args[1]);
      const c = args.length < 3 ? false : (args[2] === OMIT ? 0 : val(args[2]));
      return broadcast([t, a, c], lenient((x, y, z) => {
        if (x instanceof FormulaError) return x;
        const b = toBool(x); if (b instanceof FormulaError) return b;
        return b ? y : z;
      }));
    },
    IFERROR: (args) => {
      const v = args[0] === OMIT ? null : val(args[0]);
      if (!isArr(v)) {
        if (v instanceof FormulaError) { if (v.failed) return v; return args[1] === undefined ? '' : (args[1] === OMIT ? 0 : args[1]); }
        return args[0] === OMIT ? null : args[0];
      }
      const alt = args[1] === undefined ? '' : (args[1] === OMIT ? 0 : val(args[1]));
      return broadcast([v, alt], lenient((x, y) => (x instanceof FormulaError ? y : x)));
    },
    IFNA: (args) => {
      const v = args[0] === OMIT ? null : val(args[0]);
      const alt = args[1] === undefined || args[1] === OMIT ? '' : val(args[1]);
      return broadcast([v, alt], lenient((x, y) => (x instanceof FormulaError && x.error === '#N/A' ? y : x)));
    },
    AND: (args) => logical(args, true),
    OR: (args) => logical(args, false),
    // 수
    ABS: num1(Math.abs),
    INT: num1(approxFloor),
    SQRT: S((a) => { const x = toNum(a); if (x instanceof FormulaError) return x; return x < 0 ? E_NUM : Math.sqrt(x); }),
    EXP: num1(Math.exp),
    LN: S((a) => { const x = toNum(a); if (x instanceof FormulaError) return x; return x <= 0 ? E_NUM : Math.log(x); }),
    LOG10: S((a) => { const x = toNum(a); if (x instanceof FormulaError) return x; return x <= 0 ? E_NUM : Math.log10(x); }),
    POWER: (args) => broadcast([val(args[0]), val(args[1])], OPS['^']),
    MOD: S((a, b) => {
      const x = toNum(a); if (x instanceof FormulaError) return x;
      const y = toNum(b); if (y instanceof FormulaError) return y;
      if (y === 0) return E_DIV0;
      return fixNum(approxSub(x, approxFloor(x / y) * y)); // 리브레오피스와 같은 끝자리 보정
    }),
    ROUND: S((a, d) => { const x = toNum(a); if (x instanceof FormulaError) return x; const k = optNum(d, 0); if (k instanceof FormulaError) return k; return roundDigits(x, k, 'round'); }),
    TRUNC: S((a, d) => { const x = toNum(a); if (x instanceof FormulaError) return x; const k = optNum(d, 0); if (k instanceof FormulaError) return k; return roundDigits(x, k, 'trunc'); }),
    ROUNDDOWN: S((a, d) => { const x = toNum(a); if (x instanceof FormulaError) return x; const k = optNum(d, 0); if (k instanceof FormulaError) return k; return roundDigits(x, k, 'trunc'); }),
    ROUNDUP: S((a, d) => { const x = toNum(a); if (x instanceof FormulaError) return x; const k = optNum(d, 0); if (k instanceof FormulaError) return k; return roundDigits(x, k, 'up'); }),
    SUM: (args) => fixNum(sum(numsOf(args))),
    AVERAGE: (args) => { const xs = numsOf(args); return xs.length ? fixNum(sum(xs) / xs.length) : E_DIV0; },
    MAX: (args) => { const xs = numsOf(args); let m = -Infinity; for (const x of xs) if (x > m) m = x; return xs.length ? m : 0; },
    MIN: (args) => { const xs = numsOf(args); let m = Infinity; for (const x of xs) if (x < m) m = x; return xs.length ? m : 0; },
    PRODUCT: (args) => { const xs = numsOf(args); let p = 1; for (const x of xs) p *= x; return xs.length ? fixNum(p) : 0; },
    MEDIAN: (args) => { const xs = numsOf(args).sort((a, b) => a - b); const n = xs.length; if (!n) return E_NUM; return n % 2 ? xs[(n - 1) / 2] : (xs[n / 2 - 1] + xs[n / 2]) / 2; },
    STDEV: (args) => {
      const xs = numsOf(args); const n = xs.length; if (n < 2) return E_DIV0;
      const m = sum(xs) / n; let v = 0; for (const x of xs) v += (x - m) * (x - m);
      return Math.sqrt(v / (n - 1));
    },
    COUNT: (args) => {
      let n = 0;
      for (const raw of args) {
        if (raw === OMIT) { n += 1; continue; }
        const v = val(raw);
        if (isArr(v)) eachVal(v, (x, k) => { if (typeof x === 'number') n += k; });
        else if (typeof v === 'number') n += 1;
        else if (!isRef(raw) && (typeof v === 'boolean' || (typeof v === 'string' && parseNumberText(v) !== null))) n += 1;
      }
      return n;
    },
    COUNTA: (args) => {
      let n = 0;
      for (const raw of args) {
        if (raw === OMIT) { n += 1; continue; }
        const v = val(raw);
        if (isArr(v)) eachVal(v, (x, k) => { if (x !== null && x !== undefined) n += k; });
        else if (v !== null && v !== undefined) n += 1;
      }
      return n;
    },
    COUNTBLANK: (args) => {
      const v = asArr(val(args[0])); let n = 0;
      eachVal(v, (x, k) => { if (x === null || x === undefined || x === '') n += k; });
      return n;
    },
    COUNTIF: (args) => {
      const rng = val(args[0]); if (rng instanceof FormulaError) return rng;
      const arr = asArr(rng);
      const crit = args[1] === OMIT || args[1] === undefined ? null : val(args[1]);
      return broadcast([crit], lenient((c) => { const test = makeCriteria(c); let n = 0; eachVal(arr, (x, k) => { if (test(x)) n += k; }); return n; }));
    },
    COUNTIFS: (args) => {
      const pairs = [];
      for (let i = 0; i + 1 < args.length; i += 2) {
        const rng = val(args[i]); if (rng instanceof FormulaError) return rng;
        const c = first(args[i + 1] === OMIT ? null : val(args[i + 1]));
        if (c instanceof FormulaError && c.failed) return c;
        pairs.push([asArr(rng), makeCriteria(c)]);
      }
      if (!pairs.length) return E_VALUE;
      const R = arrRows(pairs[0][0]); const C = arrCols(pairs[0][0]);
      let explicit = 0;
      for (const [a] of pairs) { if (arrRows(a) !== R || arrCols(a) !== C) return E_VALUE; if (a.length > explicit) explicit = a.length; }
      let n = 0;
      const rowCount = (i) => { let k = 0; for (let j = 0; j < C; j += 1) { let ok = true; for (const [a, test] of pairs) if (!test(arrGet(a, i, j))) { ok = false; break; } if (ok) k += 1; } return k; };
      for (let i = 0; i < explicit; i += 1) n += rowCount(i);
      if (R > explicit) n += rowCount(explicit) * (R - explicit);
      return n;
    },
    SUMPRODUCT: (args) => {
      const arrs = [];
      for (const raw of args) { const v = raw === OMIT ? 0 : val(raw); if (v instanceof FormulaError) return v; arrs.push(asArr(v)); }
      const R = arrRows(arrs[0]); const C = arrCols(arrs[0]);
      let explicit = 0;
      for (const a of arrs) { if (arrRows(a) !== R || arrCols(a) !== C) return E_VALUE; if (a.length > explicit) explicit = a.length; }
      let total = 0; let err = null;
      const rowSum = (i) => {
        let s = 0;
        for (let j = 0; j < C; j += 1) {
          let p = 1;
          for (let k = 0; k < arrs.length; k += 1) {
            const x = arrGet(arrs[k], i, j);
            if (typeof x === 'number') p *= x;
            else if (x instanceof FormulaError) { if (!err) err = x; p = 0; } else p = 0;
          }
          s += p;
        }
        return s;
      };
      for (let i = 0; i < explicit; i += 1) total += rowSum(i);
      if (R > explicit) total += rowSum(explicit) * (R - explicit);
      return err || fixNum(total);
    },
    AGGREGATE: (args) => {
      const fn = toNum(scalarArg(args[0])); if (fn instanceof FormulaError) return fn;
      const opt = toNum(scalarArg(args[1])); if (opt instanceof FormulaError) return opt;
      const ignoreErrors = [2, 3, 6, 7].includes(opt);
      const arrayForm = fn >= 14 && fn <= 19;
      const sources = arrayForm ? [args[2]] : args.slice(2);
      const nums = []; let err = null; let nonBlank = 0;
      for (const raw of sources) {
        if (raw === undefined || raw === OMIT) continue;
        const v = val(raw);
        eachVal(asArr(v), (x, k) => {
          if (x !== null && x !== undefined && !(x instanceof FormulaError)) nonBlank += k;
          if (typeof x === 'number') { for (let i = 0; i < k; i += 1) nums.push(x); } else if (x instanceof FormulaError) { if (x.failed || !ignoreErrors) { if (!err) err = x; } }
        });
      }
      if (err) return err;
      const kk = arrayForm ? toNum(scalarArg(args[3])) : NaN;
      if (kk instanceof FormulaError) return kk;
      switch (fn) {
        case 1: return nums.length ? sum(nums) / nums.length : E_DIV0;
        case 2: return nums.length;
        case 3: return nonBlank;
        case 4: return nums.length ? Math.max(...nums) : 0;
        case 5: return nums.length ? Math.min(...nums) : 0;
        case 6: return nums.reduce((a, b) => a * b, 1);
        case 9: return sum(nums);
        case 12: { const xs = nums.sort((a, b) => a - b); const n = xs.length; if (!n) return E_NUM; return n % 2 ? xs[(n - 1) / 2] : (xs[n / 2 - 1] + xs[n / 2]) / 2; }
        case 14: case 15: {
          const k = Math.ceil(kk);
          if (!(k >= 1 && k <= nums.length)) return E_NUM;
          if (k === 1) { let m = nums[0]; for (let i = 1; i < nums.length; i += 1) if (fn === 15 ? nums[i] < m : nums[i] > m) m = nums[i]; return m; }
          nums.sort((a, b) => a - b);
          return fn === 15 ? nums[k - 1] : nums[nums.length - k];
        }
        default: return failedError(`AGGREGATE ${fn}`);
      }
    },
    MMULT: (args) => {
      const A = val(args[0]); const B0 = val(args[1]);
      if (A instanceof FormulaError || B0 instanceof FormulaError) return E_VALUE;
      const a = asArr(A); const B = fullRows(asArr(B0));
      const ac = arrCols(a); const bc = arrCols(B);
      if (ac !== arrRows(B)) return E_VALUE;
      for (const line of B) for (const x of line) if (typeof x !== 'number') return E_VALUE;
      let bad = false;
      const mul = (line) => {
        const out = new Array(bc);
        for (let j = 0; j < bc; j += 1) { let s = 0; for (let k = 0; k < ac; k += 1) { const x = line[k]; if (typeof x !== 'number') { bad = true; return out; } s += x * B[k][j]; } out[j] = s; }
        return out;
      };
      const rows = a.map(mul);
      const nr = arrRows(a);
      const tail = nr > a.length ? mul(a.tail || nullRow(ac)) : undefined;
      return bad ? E_VALUE : mkArr(rows, nr, bc, tail);
    },
    SLOPE: (args) => { const p = xyPairs(args[0], args[1]); return !p.n || p.sxx === 0 ? E_DIV0 : p.sxy / p.sxx; },
    INTERCEPT: (args) => { const p = xyPairs(args[0], args[1]); return !p.n || p.sxx === 0 ? E_DIV0 : p.my - (p.sxy / p.sxx) * p.mx; },
    RSQ: (args) => { const p = xyPairs(args[0], args[1]); if (!p.n || p.sxx === 0 || p.syy === 0) return E_DIV0; const r = p.sxy / Math.sqrt(p.sxx * p.syy); return r * r; },
    TEXTJOIN: (args) => {
      const delim = toStr(scalarArg(args[0]));
      const ig = toBool(scalarArg(args[1]) ?? false); if (ig instanceof FormulaError) return ig;
      const parts = []; let err = null;
      for (const raw of args.slice(2)) {
        if (raw === OMIT) { if (!ig) parts.push(''); continue; }
        const v = val(raw);
        const push = (x) => { if (x instanceof FormulaError) { if (!err) err = x; } else if (x === null || x === undefined || x === '') { if (!ig) parts.push(''); } else parts.push(toStr(x)); };
        if (isArr(v)) (ig ? v : fullRows(v)).forEach((line) => line.forEach(push)); else push(v);
        if (isArr(v) && ig && v.tail) v.tail.forEach((x) => { if (x !== null && x !== '') for (let i = v.length; i < arrRows(v); i += 1) push(x); });
      }
      return err || parts.join(delim);
    },
    CONCATENATE: (args) => { let s = ''; for (const raw of args) { const v = scalarArg(raw); if (v instanceof FormulaError) return v; s += toStr(v); } return s; },
    // 찾기·참조
    ROW: (args) => {
      if (!args.length || args[0] === OMIT) return E.pos.row;
      if (!isRef(args[0])) return args[0] instanceof FormulaError ? args[0] : E_VALUE;
      const b = refBox(args[0]);
      if (b.r1 === b.r2) return b.r1;
      const rows = []; for (let r = b.r1; r <= b.r2; r += 1) rows.push([r]);
      return mkArr(rows, rows.length, 1);
    },
    COLUMN: (args) => {
      if (!args.length || args[0] === OMIT) return E.pos.col;
      if (!isRef(args[0])) return args[0] instanceof FormulaError ? args[0] : E_VALUE;
      const b = refBox(args[0]);
      if (b.c1 === b.c2) return b.c1;
      const line = []; for (let c = b.c1; c <= b.c2; c += 1) line.push(c);
      return mkArr([line], 1, line.length);
    },
    ROWS: (args) => { const a = args[0]; if (isRef(a)) { const b = refBox(a); return b.r2 - b.r1 + 1; } const v = val(a); return v instanceof FormulaError ? v : (isArr(v) ? arrRows(v) : 1); },
    COLUMNS: (args) => { const a = args[0]; if (isRef(a)) { const b = refBox(a); return b.c2 - b.c1 + 1; } const v = val(a); return v instanceof FormulaError ? v : (isArr(v) ? arrCols(v) : 1); },
    INDEX: (args) => {
      const src = args[0];
      if (src === undefined || src === OMIT) return E_VALUE;
      if (src instanceof FormulaError) return src;
      const pick = (raw) => { if (raw === undefined) return undefined; if (raw === OMIT) return 0; const x = toNum(first(val(raw))); return x instanceof FormulaError ? x : Math.trunc(x); };
      let r = pick(args[1]); let c = pick(args[2]);
      if (r instanceof FormulaError) return r; if (c instanceof FormulaError) return c;
      const ref = isRef(src); const box = ref ? refBox(src) : null;
      const arr = ref ? null : asArr(val(src));
      const R = ref ? box.r2 - box.r1 + 1 : arrRows(arr); const C = ref ? box.c2 - box.c1 + 1 : arrCols(arr);
      if (r === undefined) r = 0;
      if (c === undefined) { if (R === 1 && C > 1) { c = r; r = 1; } else c = C === 1 ? 1 : 0; }
      if (r < 0 || c < 0) return E_VALUE;
      if (r > R || c > C) return E_REF;
      if (ref) return boxRef(box.sheet, r ? box.r1 + r - 1 : box.r1, c ? box.c1 + c - 1 : box.c1, r ? box.r1 + r - 1 : box.r2, c ? box.c1 + c - 1 : box.c2);
      if (r && c) return arrGet(arr, r - 1, c - 1);
      if (r) return mkArr([(r - 1 < arr.length ? arr[r - 1] : (arr.tail || nullRow(C))).slice()], 1, C);
      if (c) return mkArr(arr.map((line) => [line[c - 1]]), R, 1, arr.tail ? [arr.tail[c - 1]] : undefined);
      return arr;
    },
    MATCH: (args) => {
      const src = val(args[1]); if (src instanceof FormulaError) return E_NA;
      const arr = asArr(src);
      const R = arrRows(arr); const C = arrCols(arr);
      if (R > 1 && C > 1) return E_NA;
      const list = [];
      if (C === 1) { for (let i = 0; i < arr.length; i += 1) list.push(arr[i][0]); if (arr.tail && arr.tail[0] !== null) for (let i = arr.length; i < R; i += 1) list.push(arr.tail[0]); } else if (arr.length) for (let j = 0; j < C; j += 1) list.push(arr[0][j]);
      let mode = args[2] === undefined ? 1 : (args[2] === OMIT ? 0 : toNum(scalarArg(args[2])));
      if (mode instanceof FormulaError) return mode;
      const want = args[0] === OMIT ? null : val(args[0]);
      return broadcast([want], mode === 0 ? matchOne(list) : matchSorted(list, mode));
    },
    INDIRECT: (args) => {
      const t = scalarArg(args[0]);
      if (t instanceof FormulaError) return t;
      if (typeof t !== 'string') return E_REF;
      return parseRefText(t);
    },
    // 날짜·시각
    TIME: S((h, m, s) => {
      const a = toNum(h); if (a instanceof FormulaError) return a;
      const b = toNum(m); if (b instanceof FormulaError) return b;
      const c = toNum(s); if (c instanceof FormulaError) return c;
      const total = Math.trunc(a) * 3600 + Math.trunc(b) * 60 + Math.trunc(c);
      if (total < 0) return E_NUM;
      return (total % 86400) / 86400;
    }),
    TIMEVALUE: S((t) => {
      if (typeof t !== 'string') return E_VALUE;
      const parts = parseDateTime(t);
      return parts ? parts.time : E_VALUE;
    }),
    DAY: S((serial) => {
      const n = toNum(serial); if (n instanceof FormulaError) return n;
      if (n < 0) return E_NUM;
      const d = Math.floor(n);
      if (d === 0) return 0;
      if (d <= 31) return d;
      if (d <= 59) return d - 31;
      if (d === 60) return 29;
      return serialToUTC(d).getUTCDate();
    }),
    MONTH: S((serial) => { const n = toNum(serial); if (n instanceof FormulaError) return n; return n < 0 ? E_NUM : (Math.floor(n) < 61 ? (Math.floor(n) <= 31 ? 1 : 2) : serialToUTC(n).getUTCMonth() + 1); }),
    YEAR: S((serial) => { const n = toNum(serial); if (n instanceof FormulaError) return n; return n < 0 ? E_NUM : (Math.floor(n) < 61 ? 1900 : serialToUTC(n).getUTCFullYear()); }),
    DATE: S((y, m, d) => {
      const a = toNum(y); if (a instanceof FormulaError) return a;
      const b = toNum(m); if (b instanceof FormulaError) return b;
      const c = toNum(d); if (c instanceof FormulaError) return c;
      return dateSerial(Math.trunc(a) < 1900 ? Math.trunc(a) + 1900 : Math.trunc(a), Math.trunc(b), Math.trunc(c));
    }),
    TODAY: () => todaySerial(),
    WORKDAY: (args) => {
      const s0 = scalarArg(args[0]); const n0 = scalarArg(args[1]);
      if (s0 instanceof FormulaError) return s0; if (n0 instanceof FormulaError) return n0;
      const startNum = toNum(s0); if (startNum instanceof FormulaError) return startNum;
      const stepNum = toNum(n0); if (stepNum instanceof FormulaError) return stepNum;
      const step = Math.trunc(stepNum);
      const skip = new Set();
      if (args[2] !== undefined && args[2] !== OMIT) {
        const h = val(args[2]);
        if (h instanceof FormulaError) return h;
        eachVal(asArr(h), (x) => { if (typeof x === 'number') skip.add(Math.floor(x)); else if (x instanceof FormulaError) throw x; });
      }
      const weekend = (serial) => { const wd = serialToUTC(serial).getUTCDay(); return wd === 0 || wd === 6; };
      let cur = Math.floor(startNum); let left = Math.abs(step); const dir = step < 0 ? -1 : 1;
      while (left > 0) { cur += dir; if (!weekend(cur) && !skip.has(cur)) left -= 1; }
      return cur < 0 ? E_NUM : cur;
    },
  };
  FN.CONCAT = FN.CONCATENATE; FN['STDEV.S'] = FN.STDEV;

  const callFn = (parser, rawName, args) => {
    let name = rawName.toUpperCase();
    if (name.startsWith('_XLFN.')) name = name.slice(6);
    if (name.startsWith('_XLWS.')) name = name.slice(6);
    const fn = FN[name];
    try {
      if (!fn) { // 엔진에 없는 함수: 계산 도구의 것을 그대로 (배열 계산은 안 됨)
        stats.fallback[name] = (stats.fallback[name] || 0) + 1;
        const libArgs = args.map((a) => (isArr(a) ? fullRows(a) : a));
        let r;
        try { r = parser._callFunction(name, libArgs); } catch (error) { return failedError(`${name}: ${error && error.message}`); }
        if (r === undefined) return failedError(`${name}: no result`);
        if (r instanceof FormulaError && r.message) return failedError(`${name}: ${r.message}`);
        return typeof r === 'number' ? fixNum(r) : r;
      }
      for (let i = 0; i < args.length; i += 1) if (args[i] === null) args[i] = OMIT;
      const r = fn(args);
      if (r === undefined) return null;
      return typeof r === 'number' ? fixNum(r) : r;
    } catch (error) {
      if (error instanceof FormulaError) return error;
      throw error;
    }
  };

  const makeParser = () => {
    const p = new FormulaParser({
      onCell: (ref) => cellValue(ref.sheet, ref.row, ref.col),
      onRange: (ref) => { const a = rangeArray(ref); return isArr(a) ? (a.length ? a : [nullRow(arrCols(a))]) : [[a]]; },
    });
    p.checkFormulaResult = (r) => r;
    p.callFunction = (name, args) => callFn(p, name, args);
    p.getVariable = (name) => {
      const ref = names.get(String(name).toUpperCase());
      if (!ref) return E_NAME;
      return ref.from ? { ref: { sheet: ref.sheet, from: { ...ref.from }, to: { ...ref.to } } } : { ref: { sheet: ref.sheet, row: ref.row, col: ref.col } };
    };
    p.utils.applyInfix = applyInfix; p.utils.applyPrefix = applyPrefix; p.utils.applyPostfix = applyPostfix; p.utils.applyRange = applyRange;
    return p;
  };

  // 수식의 최종 값: 참조·배열을 한 칸 값으로 (보통 수식의 범위는 수식 칸과 같은 행·열의 칸 = 암묵적 교차)
  const topValue = (v0, isArrayFormula) => {
    let v = v0; const pos = E.pos;
    if (isRef(v)) {
      const r = v.ref;
      if (r.from && !(r.from.row === r.to.row && r.from.col === r.to.col)) {
        const sheet = sheetOf(r);
        if (isArrayFormula) v = cellValue(sheet, r.from.row, r.from.col);
        else if (r.from.col === r.to.col && pos.row >= r.from.row && pos.row <= r.to.row) v = cellValue(sheet, pos.row, r.from.col);
        else if (r.from.row === r.to.row && pos.col >= r.from.col && pos.col <= r.to.col) v = cellValue(sheet, r.from.row, pos.col);
        // 여러 행·열 범위(다른 시트의 병합 칸 등): 수식 칸과 같은 자리의 칸
        else if (pos.row >= r.from.row && pos.row <= r.to.row && pos.col >= r.from.col && pos.col <= r.to.col) v = cellValue(sheet, pos.row, pos.col);
        else v = E_VALUE;
      } else v = val(v);
    }
    if (isArr(v)) {
      const R = arrRows(v); const C = arrCols(v);
      if (!isArrayFormula && v.org && R * C > 1) {
        if (C === 1) { const i = pos.row - v.org.row; v = i >= 0 && i < R ? arrGet(v, i, 0) : E_VALUE; }
        else if (R === 1) { const j = pos.col - v.org.col; v = j >= 0 && j < C ? arrGet(v, 0, j) : E_VALUE; }
        else { const i = pos.row - v.org.row; const j = pos.col - v.org.col; v = i >= 0 && i < R && j >= 0 && j < C ? arrGet(v, i, j) : E_VALUE; }
      } else v = R * C ? arrGet(v, 0, 0) : null;
    }
    if (v === null || v === undefined) return 0; // 엑셀: 빈 칸을 가리키는 수식의 결과는 0
    if (typeof v === 'number') return fixNum(v);
    if (typeof v === 'string' || typeof v === 'boolean' || v instanceof FormulaError) return v;
    return E_VALUE;
  };

  const quoteSheet = (name) => `'${String(name).replace(/'/g, "''")}'`;
  const nameText = new Map([...names].map(([key, ref]) => [key, ref.from
    ? `${quoteSheet(ref.sheet)}!$${numToCol(ref.from.col)}$${ref.from.row}:$${numToCol(ref.to.col)}$${ref.to.row}`
    : `${quoteSheet(ref.sheet)}!$${numToCol(ref.col)}$${ref.row}`]));
  const NAME_WORD = /^[A-Za-z_\u0080-￿][A-Za-z0-9_.\u0080-￿]*/;
  const CELL_WORD = /^[A-Z]{1,3}\d+$/;
  // 수식 안의 정의된 이름을 실제 칸 주소로 바꾼다 (계산 도구가 한 글자 이름 D 같은 것을 못 읽는다)
  const expandNames = (formula) => {
    if (nameText.size === 0) return formula;
    let out = ''; let i = 0;
    while (i < formula.length) {
      const ch = formula[i];
      if (ch === '"' || ch === "'") {
        let j = i + 1;
        while (j < formula.length) { if (formula[j] === ch) { if (formula[j + 1] === ch) { j += 2; continue; } break; } j += 1; }
        out += formula.slice(i, j + 1); i = j + 1; continue;
      }
      const m = NAME_WORD.exec(formula.slice(i));
      if (m) {
        const word = m[0]; const next = formula[i + word.length] || ''; const prev = i > 0 ? formula[i - 1] : '';
        const key = word.toUpperCase();
        const isName = !CELL_WORD.test(word) && next !== '(' && next !== '!' && next !== ':' && prev !== '!' && prev !== '$' && prev !== ':' && nameText.has(key);
        out += isName ? nameText.get(key) : word;
        i += word.length; continue;
      }
      out += ch; i += 1;
    }
    return out;
  };

  // 계산 도구가 못 읽는 표기를 고친다 (글자·따옴표 시트 이름 밖에서만): $B:$B → B:B, $2:$3 → 2:3, 1E3 → 1E+3, .5 → 0.5
  const normalizeFormula = (formula) => {
    if (!/\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\d:\$?\d|\d[eE]\d|\.\d/.test(formula)) return formula;
    const fix = (seg) => seg
      .replace(/(^|[^A-Za-z0-9_.$])\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_$(!])/g, '$1$2:$3')
      .replace(/(^|[^A-Za-z0-9_.$])\$?(\d+):\$?(\d+)(?![\d.A-Za-z_$])/g, '$1$2:$3')
      .replace(/(^|[^A-Za-z0-9_.$])(\d+\.?\d*)[eE](\d)/g, '$1$2E+$3')
      .replace(/(^|[^A-Za-z0-9_.$)])\.(\d)/g, '$10.$2');
    let out = ''; let i = 0; let start = 0;
    while (i < formula.length) {
      const ch = formula[i];
      if (ch === '"' || ch === "'") {
        let j = i + 1;
        while (j < formula.length) { if (formula[j] === ch) { if (formula[j + 1] === ch) { j += 2; continue; } break; } j += 1; }
        out += fix(formula.slice(start, i)) + formula.slice(i, j + 1); i = j + 1; start = i; continue;
      }
      i += 1;
    }
    return out + fix(formula.slice(start));
  };
  const ensureCell = (sheet, cell) => { if (cell !== undefined && cell.formula !== undefined && cell.state === 0) evalCell(sheet, cell); };
  const ensureDep = (dep, here) => {
    const sheet = dep.sheet ? (realSheet(dep.sheet) || dep.sheet) : here; const book = books.get(sheet);
    if (!book || book.pending === 0) return;
    if (!dep.from) { const line = book.grid[dep.row]; if (line) ensureCell(sheet, line[dep.col]); return; }
    const r1 = dep.from.row; const r2 = Math.min(dep.to.row, book.maxRow); const c1 = dep.from.col; const c2 = dep.to.col;
    if (r2 < r1) return;
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > book.formulas.length) {
      for (const cell of book.formulas) if (cell.state === 0 && cell.row >= r1 && cell.row <= r2 && cell.col >= c1 && cell.col <= c2) evalCell(sheet, cell);
    } else {
      for (let r = r1; r <= r2; r += 1) { const line = book.grid[r]; if (!line) continue; for (let c = c1; c <= c2; c += 1) ensureCell(sheet, line[c]); }
    }
  };

  evalCell = (sheetName, cell) => {
    if (cell.state === 2) return cell.result;
    if (cell.state === 1) { stats.circular += 1; return cell.value; }
    cell.state = 1;
    if (cell.expr === undefined) cell.expr = expandNames(normalizeFormula(cell.formula.replace(/_xlfn\./g, '').replace(/_xlws\./g, '')));
    const position = { sheet: sheetName, row: cell.row, col: cell.col };
    // 수식 글에 보이는 참조 칸을 먼저 계산해 둔다 (계산 도구를 겹쳐 부르는 깊이를 얕게)
    let deps = [];
    try { deps = depParser.parse(cell.expr, position, true) || []; } catch { deps = []; }
    cell.deps = deps;
    for (let i = 0; i < deps.length; i += 1) ensureDep(deps[i], sheetName);
    const saved = E.pos; E.pos = position; E.depth += 1;
    const parser = parsers[E.depth] || (parsers[E.depth] = makeParser());
    let result;
    try {
      result = topValue(parser.parse(cell.expr, position, true), cell.isArray);
      if (result instanceof FormulaError && !result.failed && !EXCEL_ERRORS.has(result.error)) result = failedError(result.message || result.error);
    } catch (error) {
      result = failedError((error && error.message) || error);
    } finally { E.depth -= 1; E.pos = saved; }
    if (result instanceof FormulaError && result.failed) stats.failures.push({ sheet: sheetName, addr: `${numToCol(cell.col)}${cell.row}`, why: String(result.message || '').slice(0, 300) });
    cell.result = result; cell.state = 2;
    const book = books.get(sheetName); if (book) book.pending -= 1;
    return result;
  };
  return { evalCell };
}

export async function recalcWorkbookCaches(zip, { today = new Date(), collect = null, write = true, compat = 'excel', inputs = null, lazy = false } = {}) {
  // [spike API A3] lazy: 전체를 돌지 않고 get() 으로 묻는 칸과 그 칸이 쓰는 칸만 계산한다 (write:false 일 때만)
  if (lazy && write) throw new Error('recalcWorkbookCaches: lazy 는 write:false 에서만 쓸 수 있다');
  // [spike API A1] inputs: { "시트!A1": 값 } — 파일을 고치지 않고 입력칸 값을 바꿔 계산한다 (write:false 일 때만)
  if (inputs && write) throw new Error('recalcWorkbookCaches: inputs 는 write:false 에서만 쓸 수 있다');
  const readText = async (path) => { const file = zip.file(path); return file ? file.async('string') : null; };
  const workbookXml = await readText('xl/workbook.xml');
  const relsXml = await readText('xl/_rels/workbook.xml.rels');
  if (!workbookXml || !relsXml) return { computed: 0, failed: 0 };

  const rels = {};
  for (const m of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const id = attr(m[1], 'Id'); const target = attr(m[1], 'Target');
    if (id && target) rels[id] = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`;
  }
  const sheets = [];
  for (const m of workbookXml.matchAll(/<sheet\b([^>]*)\/>/g)) {
    const name = decodeXml(attr(m[1], 'name') || '');
    const rid = attr(m[1], 'r:id');
    if (rid && rels[rid]) sheets.push({ name, path: rels[rid] });
  }
  const sharedXml = await readText('xl/sharedStrings.xml');
  const shared = [];
  if (sharedXml) {
    for (const m of sharedXml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
      // <rPh>(후리가나) 안의 <t>는 글자가 아니다
      const body = m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
      shared.push(unescapeOoxml([...body.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((t) => decodeXml(t[1])).join('')));
    }
  }

  // 시트별 칸: grid[row][col] = { row, col, value, formula?, state, result }
  const books = new Map();
  const sheetXmls = new Map();
  for (const sheet of sheets) {
    const xml = await readText(sheet.path);
    if (!xml) continue;
    sheetXmls.set(sheet.name, xml);
    const grid = []; const formulas = []; const all = [];
    const sharedMasters = new Map();
    let maxRow = 0; let maxCol = 0;
    for (const m of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attrs = m[1]; const inner = m[2] || '';
      const ref = attr(attrs, 'r'); if (!ref) continue;
      const rm = /^([A-Z]+)(\d+)$/.exec(ref); if (!rm) continue;
      const row = Number(rm[2]); const col = colToNum(rm[1]);
      const t = attr(attrs, 't');
      const fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
      const vm = /<v>([\s\S]*?)<\/v>/.exec(inner);
      let value = null;
      if (t === 's' && vm) value = shared[Number(vm[1])] ?? '';
      else if (t === 'inlineStr') value = unescapeOoxml([...inner.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((x) => decodeXml(x[1])).join(''));
      else if (t === 'str' && vm) value = decodeXml(vm[1]);
      else if (t === 'b' && vm) value = vm[1] === '1';
      else if (t === 'e' && vm) value = new FormulaError(decodeXml(vm[1]));
      else if (vm && vm[1] !== '') value = Number(vm[1]);
      const cell = { row, col, value, state: 0 };
      if (fm) {
        const fAttrs = fm[1]; const fText = fm[2] !== undefined ? decodeXml(fm[2]) : '';
        const fType = attr(fAttrs, 't');
        if (fType === 'shared') {
          const si = attr(fAttrs, 'si');
          if (fText) { sharedMasters.set(si, { row, col, formula: fText }); cell.formula = fText; } else cell.sharedSi = si;
        } else if (fText) cell.formula = fText;
        cell.isArray = fType === 'array';
      }
      (grid[row] || (grid[row] = []))[col] = cell;
      all.push(cell);
    }
    let fbox = null;
    for (const cell of all) {
      if (cell.sharedSi !== undefined) {
        const master = sharedMasters.get(cell.sharedSi);
        if (master) cell.formula = shiftFormula(master.formula, cell.row - master.row, cell.col - master.col);
        delete cell.sharedSi;
      }
      if (cell.formula !== undefined) {
        formulas.push(cell);
        if (!fbox) fbox = { r1: cell.row, r2: cell.row, c1: cell.col, c2: cell.col };
        else { if (cell.row < fbox.r1) fbox.r1 = cell.row; if (cell.row > fbox.r2) fbox.r2 = cell.row; if (cell.col < fbox.c1) fbox.c1 = cell.col; if (cell.col > fbox.c2) fbox.c2 = cell.col; }
      }
      if (cell.formula !== undefined || cell.value !== null) { if (cell.row > maxRow) maxRow = cell.row; if (cell.col > maxCol) maxCol = cell.col; }
    }
    books.set(sheet.name, { grid, formulas, maxRow, maxCol, fbox, pending: formulas.length });
  }

  if (inputs) {
    for (const [key, raw] of Object.entries(inputs)) {
      const k = splitRefKey(key);
      const book = k && books.get(k.sheet);
      if (!book) throw new Error(`recalcWorkbookCaches: 없는 칸 ${key}`);
      const line = book.grid[k.row] || (book.grid[k.row] = []);
      let cell = line[k.col];
      if (!cell) { cell = { row: k.row, col: k.col, value: null, state: 0 }; line[k.col] = cell; }
      if (cell.formula !== undefined) { // 계산식 칸에 값을 넣으면 그 칸은 값 칸이 된다
        delete cell.formula; delete cell.isArray; book.formulas = book.formulas.filter((c) => c !== cell); book.pending = book.formulas.length;
      }
      cell.value = raw === undefined || raw === '' ? null : raw;
      if (cell.value !== null) { if (k.row > book.maxRow) book.maxRow = k.row; if (k.col > book.maxCol) book.maxCol = k.col; }
    }
  }

  // 정의된 이름 (예: Ca → 계산식!$P$97)
  const names = new Map();
  for (const m of workbookXml.matchAll(/<definedName\b([^>]*)>([^<]*)<\/definedName>/g)) {
    const name = attr(m[1], 'name'); const text = decodeXml(m[2]);
    if (!name || attr(m[1], 'localSheetId') !== null) continue;
    const dm = /^'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(text);
    if (!dm) continue;
    const ref = { sheet: dm[1], row: Number(dm[3]), col: colToNum(dm[2]) };
    names.set(name.toUpperCase(), dm[4] ? { sheet: dm[1], from: { row: ref.row, col: ref.col }, to: { row: Number(dm[5]), col: colToNum(dm[4]) } } : ref);
  }

  const stats = { fallback: {}, failures: [], circular: 0, lazy: 0 };
  const engine = createEngine(books, names, today, stats, compat);

  let computed = 0; let failed = 0;
  for (const sheet of (lazy ? [] : sheets)) {
    const book = books.get(sheet.name);
    if (!book || book.formulas.length === 0) continue;
    const results = new Map();
    for (const cell of book.formulas) {
      const result = engine.evalCell(sheet.name, cell);
      const addr = `${numToCol(cell.col)}${cell.row}`;
      results.set(addr, result);
      if (collect) collect.push({ sheet: sheet.name, addr, formula: cell.formula, isArray: !!cell.isArray, deps: (cell.deps || []).map((d) => (d.from ? [d.sheet || sheet.name, d.from.row, d.from.col, Math.min(d.to.row, (books.get(d.sheet || sheet.name) || { maxRow: 0 }).maxRow), d.to.col] : [d.sheet || sheet.name, d.row, d.col, d.row, d.col])), value: result });
    }
    let xml = sheetXmls.get(sheet.name);
    xml = xml.replace(/<c\b([^>]*?)>(<f\b[\s\S]*?)<\/c>/g, (whole, attrs, inner) => {
      const ref = attr(attrs, 'r');
      if (!results.has(ref)) return whole;
      const result = results.get(ref);
      const fPart = /^<f\b[^>]*?(?:\/>|>[\s\S]*?<\/f>)/.exec(inner);
      if (!fPart) return whole;
      const cleanAttrs = attrs.replace(/\s+t="[^"]*"/, '');
      if (isErr(result)) {
        // 엑셀에 없는 에러값·계산하지 못한 칸 → 저장값을 비운다 (엑셀이 열 때 계산한다)
        if (!isExcelErr(result)) { failed += 1; return `<c${cleanAttrs}>${fPart[0]}</c>`; }
        computed += 1;
        return `<c${cleanAttrs} t="e">${fPart[0]}<v>${encodeXml(errText(result))}</v></c>`;
      }
      computed += 1;
      if (result === null || result === undefined) return `<c${cleanAttrs}>${fPart[0]}<v>0</v></c>`;
      if (typeof result === 'boolean') return `<c${cleanAttrs} t="b">${fPart[0]}<v>${result ? 1 : 0}</v></c>`;
      if (typeof result === 'number') {
        if (!Number.isFinite(result)) return `<c${cleanAttrs} t="e">${fPart[0]}<v>#NUM!</v></c>`;
        return `<c${cleanAttrs}>${fPart[0]}<v>${result}</v></c>`;
      }
      return `<c${cleanAttrs} t="str">${fPart[0]}<v>${encodeXml(String(result))}</v></c>`;
    });
    if (write) zip.file(sheet.path, xml);
  }
  // [spike API A2] get("시트!A1"): 계산이 끝난 칸 값 (빈칸 null, 에러는 '#DIV/0!' 같은 글자)
  const get = (key) => {
    const k = splitRefKey(key);
    const book = k && books.get(k.sheet);
    if (!book) return '#REF!';
    const cell = book.grid[k.row] && book.grid[k.row][k.col];
    let v = cell === undefined ? null : (cell.formula === undefined ? cell.value : (cell.state === 2 ? cell.result : engine.evalCell(k.sheet, cell)));
    if (isErr(v)) v = v.failed ? '#FAIL!' : errText(v); // #FAIL! = 엔진이 계산하지 못함 (엑셀 에러 아님)
    else if (typeof v === 'number' && !Number.isFinite(v)) v = '#NUM!';
    return v === undefined ? null : v;
  };
  return { computed, failed, fallback: stats.fallback, failures: stats.failures.slice(0, 200), arrayIf: stats.arrayIf || 0, circular: stats.circular, lazy: stats.lazy, get };
}

// "시트!A1" · "'시트 이름'!$A$1" → { sheet, row, col }
function splitRefKey(key) {
  const text = String(key); const at = text.lastIndexOf('!');
  if (at <= 0) return null;
  let sheet = text.slice(0, at);
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(text.slice(at + 1).trim());
  if (!m) return null;
  return { sheet, row: Number(m[2]), col: colToNum(m[1].toUpperCase()) };
}
