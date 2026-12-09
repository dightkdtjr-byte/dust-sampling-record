// 기록지 머리말을 대기오염공정시험기준 ES 01301.1f 표 1 '먼지시료채취 기록지 (예)'와 같은 배열로 다시 놓는 데 쓰는 도구.
// 양식(엑셀 틀)의 머리말은 예전 배열이라, 값을 다 채운 뒤에 칸을 옮기고 그 칸을 가리키던 수식·이름을 새 자리로 고친다.

// 옮길 칸: 예전 자리 → 새 자리. { to, style }로 적으면 값만 옮기고 서식은 style 칸(옮기기 전)의 것을 쓴다
//  왼쪽: 오리피스상관계수(Kf)와 산소량의 줄을 바꾸고, 내경을 맨 아래 줄로
//  오른쪽: 측정공 기압 ↔ 건식가스미터 기압, 흡입노즐 직경·배출가스 정압·여과지 번호를 한 줄씩 내려 플랜지 길이 자리를 만든다
//  표 1에 없는 값(면적·CO2·표준산소·여과지 무게·정압 mmHg)은 계산에 쓰이므로 인쇄 범위 밖(M열)에 둔다
export const RECORD_HEADER_MOVES = {
  C11: 'C12', C12: 'C11',
  G11: { to: 'C14', style: 'C12' },
  J7: 'J8', J8: 'J7',
  J11: 'J12',
  J14: { to: 'J13', style: 'J12' },
  J13: 'J14',
  G12: 'M5', F13: 'M6', B14: 'M7', D14: 'M8', F14: 'M9', J12: 'M10',
};

const targetOf = (move) => (typeof move === 'string' ? move : move.to);
const targetOf2 = targetOf;
const colNumber = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const splitRef = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { col: m[1], row: Number(m[2]) }; };
const cellPattern = (ref) => new RegExp(`<c r="${ref}"([^>]*?)(?:/>|>([\\s\\S]*?)</c>)`);

// 수식 글자 안의 칸 참조를 새 자리로 바꾼다.
//  - 시트 이름이 붙은 참조(기록지!C12)는 그 시트가 기록지일 때만
//  - 시트 이름이 없는 참조(C12)는 기록지 시트 안의 수식일 때만(ownSheet)
// 다른 시트를 가리키는 참조(노즐산정!C12, 노즐산정!A8:B14의 뒤쪽 B14)는 건드리지 않는다
export const remapRecordRefs = (text, moves, { ownSheet = false, isRecordSheet = (name) => name.startsWith('기록지') } = {}) => {
  const map = new Map(Object.entries(moves).map(([from, move]) => [from, targetOf(move)]));
  const swap = (d1, col, d2, row) => {
    const to = map.get(`${col}${row}`);
    if (!to) return `${d1}${col}${d2}${row}`;
    const t = splitRef(to);
    return `${d1}${t.col}${d2}${t.row}`;
  };
  const re = /(?<![A-Za-z0-9_$.!])((?:'[^']+'|[^\s!'"&,()+\-*/=<>:^;]+)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\d(A-Za-z_!.])/g;
  return text.replace(re, (whole, sheet, a1, c1, b1, r1, a2, c2, b2, r2) => {
    if (sheet) {
      const name = sheet.slice(0, -1).replace(/^'|'$/g, '');
      if (!isRecordSheet(name)) return whole;
    } else if (!ownSheet) return whole;
    const first = swap(a1, c1, b1, r1);
    return `${sheet || ''}${first}${c2 ? `:${swap(a2, c2, b2, r2)}` : ''}`;
  });
};

// 시트 XML 안의 모든 수식(<f>)에 remapRecordRefs를 적용한다
export const remapSheetFormulas = (xml, moves, options) => xml.replace(/(<f\b[^>]*>)([^<]*)(<\/f>)/g,
  (whole, open, body, close) => `${open}${remapRecordRefs(body, moves, options)}${close}`);

// 통합 문서의 이름 정의(기록지!$C$12 → 기록지!$C$11)도 같이 고친다
export const remapDefinedNames = (wbXml, moves, options) => wbXml.replace(/(<definedName\b[^>]*>)([^<]*)(<\/definedName>)/g,
  (whole, open, body, close) => `${open}${remapRecordRefs(body, moves, { ...options, ownSheet: false })}${close}`);

// 시트 XML에서 칸을 옮긴다 (값·수식·서식을 통째로). 비운 자리는 서식만 남긴 빈 칸으로 둔다.
// 서로 자리를 바꾸는 것(C11 ↔ C12)도 한 번에 처리한다
export const moveSheetCells = (xml, moves) => {
  const read = (ref) => {
    const m = cellPattern(ref).exec(xml);
    if (!m) return null;
    return { attrs: m[1], inner: m[2] === undefined ? null : m[2], style: (/\bs="(\d+)"/.exec(m[1]) || [])[1] ?? null };
  };
  const entries = Object.entries(moves).map(([from, move]) => ({ from, to: targetOf(move), styleRef: typeof move === 'string' ? null : move.style }));
  const sources = new Map(entries.map((e) => [e.from, read(e.from)]));
  const styleSources = new Map(entries.filter((e) => e.styleRef).map((e) => [e.styleRef, read(e.styleRef)]));
  const withRef = (ref, cell, style) => {
    if (!cell) return style !== null && style !== undefined ? `<c r="${ref}" s="${style}"/>` : '';
    let attrs = cell.attrs;
    if (style !== undefined) {
      attrs = attrs.replace(/\s*\bs="\d+"/, '');
      if (style !== null) attrs = `${attrs} s="${style}"`;
    }
    return cell.inner === null ? `<c r="${ref}"${attrs}/>` : `<c r="${ref}"${attrs}>${cell.inner}</c>`;
  };
  const placed = new Map(); // 새 자리 → 칸 XML
  const targets = new Set(entries.map((e) => e.to));
  entries.forEach((e) => {
    const src = sources.get(e.from);
    const style = e.styleRef ? (styleSources.get(e.styleRef) || {}).style ?? null : undefined;
    const existing = read(e.to);
    // 옮길 것이 없으면(빈 칸) 새 자리도 비운다
    placed.set(e.to, src ? withRef(e.to, src, style) : withRef(e.to, null, style !== undefined ? style : (existing ? existing.style : null)));
    // 비운 자리: 다른 칸이 옮겨 오지 않으면 서식만 남긴다
    if (!targets.has(e.from)) placed.set(e.from, src && src.style !== null ? `<c r="${e.from}" s="${src.style}"/>` : '');
  });
  let out = xml;
  placed.forEach((cellXml, ref) => {
    const hit = cellPattern(ref).exec(out);
    if (hit) { out = out.slice(0, hit.index) + cellXml + out.slice(hit.index + hit[0].length); return; }
    if (!cellXml) return;
    // 그 줄에 칸이 없었으면 열 순서에 맞춰 끼운다
    const { col, row } = splitRef(ref);
    const rowRe = new RegExp(`<row\\b(?=[^>]*\\br="${row}")([^>]*?)(/>|>([\\s\\S]*?)</row>)`);
    const rm = rowRe.exec(out);
    if (!rm) return;
    const inner = rm[3] || '';
    const cells = inner.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) || [];
    const at = cells.findIndex((c) => colNumber(splitRef(/r="([A-Z]+\d+)"/.exec(c)[1]).col) > colNumber(col));
    if (at < 0) cells.push(cellXml); else cells.splice(at, 0, cellXml);
    const rowAttrs = rm[1].replace(/\s*\/$/, '');
    out = `${out.slice(0, rm.index)}<row${rowAttrs}>${cells.join('')}</row>${out.slice(rm.index + rm[0].length)}`;
  });
  return out;
};

// 옮긴 칸에 달린 메모(빨간 삼각형)도 새 자리로 옮긴다: 메모 목록(comments)의 칸 주소와, 메모 상자(VML)의 행·열 번호
export async function moveSheetComments(zip, sheetPath, moves) {
  const relsFile = zip.file(sheetPath.replace(/([^/]+)$/, '_rels/$1.rels'));
  if (!relsFile) return 0;
  const rels = await relsFile.async('string');
  const targetOf = (type) => (new RegExp(`Type="[^"]*/relationships/${type}"[^>]*Target="([^"]+)"`).exec(rels) || new RegExp(`Target="([^"]+)"[^>]*Type="[^"]*/relationships/${type}"`).exec(rels) || [])[1];
  const pathOf = (target) => (target ? `xl/${target.replace(/^(\.\.\/)+/, '').replace(/^\/?xl\//, '')}` : '');
  const map = new Map(Object.entries(moves).map(([from, move]) => [from, targetOf2(move)]));
  let count = 0;
  const commentsFile = zip.file(pathOf(targetOf('comments')));
  if (commentsFile) {
    const xml = await commentsFile.async('string');
    const next = xml.replace(/(<comment\b[^>]*\bref=")([A-Z]+\d+)(")/g, (whole, a, ref, b) => { if (!map.has(ref)) return whole; count += 1; return `${a}${map.get(ref)}${b}`; });
    if (next !== xml) zip.file(pathOf(targetOf('comments')), next);
  }
  const vmlFile = zip.file(pathOf(targetOf('vmlDrawing')));
  if (vmlFile && count) {
    const vml = await vmlFile.async('string');
    const next = vml.replace(/<x:Row>(\d+)<\/x:Row>(\s*)<x:Column>(\d+)<\/x:Column>/g, (whole, row, gap, col) => {
      let letters = ''; let n = Number(col) + 1;
      while (n > 0) { letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters; n = Math.floor((n - 1) / 26); }
      const to = map.get(`${letters}${Number(row) + 1}`);
      if (!to) return whole;
      const t = splitRef(to);
      return `<x:Row>${t.row - 1}</x:Row>${gap}<x:Column>${colNumber(t.col) - 1}</x:Column>`;
    });
    if (next !== vml) zip.file(pathOf(targetOf('vmlDrawing')), next);
  }
  return count;
}
