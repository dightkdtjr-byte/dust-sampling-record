// 날짜 표기: 프로그램과 엑셀 어디서나 "26. 10. 21."처럼 두 자리 연도·월·일에 점을 찍고, 마지막에도 점을 찍는다.

// 'YYYY-MM-DD'(뒤에 시각이 붙어도 됨) → 'YY. MM. DD.'  날짜가 아니면 받은 글 그대로
export const dotDate = (value) => {
  const text = String(value ?? '').trim();
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(text);
  return m ? `${m[1].slice(2)}. ${m[2].padStart(2, '0')}. ${m[3].padStart(2, '0')}.` : text;
};

// 연도 없이 월·일만: 'YYYY-MM-DD' → 'MM. DD.'
export const dotMonthDay = (value) => {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(String(value ?? '').trim());
  return m ? `${m[2].padStart(2, '0')}. ${m[3].padStart(2, '0')}.` : String(value ?? '');
};

// 글 안에 섞여 있는 'YYYY-MM-DD'를 모두 'YY. MM. DD.'로 (예전에 저장된 연혁 글)
export const dotDatesIn = (value) => String(value ?? '').replace(/(?<!\d)(\d{4})-(\d{2})-(\d{2})(?!\d)/g, (w, y, mo, d) => `${y.slice(2)}. ${mo}. ${d}.`);

// 엑셀 날짜 칸의 표시 형식
export const DOT_DATE_FORMAT = 'yy". "mm". "dd"."';

// 엑셀 파일 안의 날짜 표시 형식을 모두 "26. 10. 21."로 바꾼다 (시각이 든 형식은 그대로 둔다)
export const dotDateFormats = async (zip) => {
  const file = zip.file('xl/styles.xml');
  if (!file) return;
  let xml = await file.async('string');
  const code = DOT_DATE_FORMAT.replace(/"/g, '&quot;');
  const isDateOnly = (formatCode) => {
    const bare = formatCode.replace(/&quot;[^&]*&quot;/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
    return /[yd]/i.test(bare) && !/[hs0#?@]/i.test(bare);
  };
  // 1) 직접 만든 날짜 형식
  xml = xml.replace(/<numFmt\b([^>]*?)formatCode="([^"]*)"([^>]*)\/>/g, (whole, a, formatCode, b) => (isDateOnly(formatCode) ? `<numFmt${a}formatCode="${code}"${b}/>` : whole));
  // 2) 엑셀에 들어 있는 날짜 형식(번호만 적는 것: 14~17, 27~31, 50~58)
  const builtin = (id) => (id >= 14 && id <= 17) || (id >= 27 && id <= 31) || (id >= 50 && id <= 58);
  const used = [...xml.matchAll(/<xf\b[^>]*\bnumFmtId="(\d+)"/g)].some((m) => builtin(Number(m[1])));
  if (used) {
    const ids = [...xml.matchAll(/<numFmt\b[^>]*\bnumFmtId="(\d+)"/g)].map((m) => Number(m[1]));
    const id = Math.max(163, ...ids) + 1;
    const tag = `<numFmt numFmtId="${id}" formatCode="${code}"/>`;
    if (/<numFmts\b[^>]*>/.test(xml)) {
      xml = xml.replace(/<numFmts\b([^>]*?)count="(\d+)"([^>]*)>/, (w, a, n, b) => `<numFmts${a}count="${Number(n) + 1}"${b}>${tag}`);
    } else {
      xml = xml.replace(/(<styleSheet\b[^>]*>)/, `$1<numFmts count="1">${tag}</numFmts>`);
    }
    xml = xml.replace(/(<xf\b[^>]*\bnumFmtId=")(\d+)(")([^>]*)(\/?>)/g, (whole, a, n, c, rest, end) => {
      if (!builtin(Number(n))) return whole;
      const attrs = /\bapplyNumberFormat=/.test(rest) ? rest : `${rest} applyNumberFormat="1"`;
      return `${a}${id}${c}${attrs}${end}`;
    });
  }
  zip.file('xl/styles.xml', xml);
};
