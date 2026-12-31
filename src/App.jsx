import React, { useEffect, useRef, useState, Fragment } from 'react';
import { createPortal } from 'react-dom';
import { createRoot } from 'react-dom/client';
import JSZip from 'jszip';
import { recalcWorkbookCaches } from './xlsxRecalc.js';
import { tidyWorkbook, rowsAt, hideRowBlocks, removeDrawingsOnHiddenRows, moveRowCells, insertSheetRows, readSheetCellText, centerSheetPictures, fitPictureInBox, setPictureSourceAspect, unlinkCameraPictures, boxSheetRanges, addSourcePictures, replaceSourcePictures, clearRowBlocks, deleteSheetRows, tidyCalcSheetLayout } from './xlsxTidy.js';
import { dotDate, dotMonthDay, dotDatesIn, dotDateFormats, DOT_DATE_FORMAT } from './dateText.js';
import { replacePicturesWithEquations, replaceLegendPictures, swapEquationPictures, CALC_SHEET_EQUATIONS_1E } from './xlsxEquations.js';
import { EQUATION_FALLBACK_PNG_BASE64 } from './xlsxEquationFallbacks.js';
import { RECORD_HEADER_MOVES, moveSheetCells, remapSheetFormulas, remapDefinedNames, moveSheetComments } from './xlsxRecordHeader.js';
import { fetchCityObservations as webFetchCityObservations, searchPlaces as webSearchPlaces, fetchLocalWeather as webFetchLocalWeather, simplifyWeatherText } from '../electron/weather.mjs';
import { spaceKoreanName, buildRecordSheets, buildSamplingLogSheets, buildPresetSheets, buildWorkbook, buildStackSectionSvg, renderSvgToPng } from './openWorkbook.js';

// 배포용(데스크톱 exe) 빌드 여부. `vite build --mode desktop` 에서 .env.desktop 으로 켜지며,
// 빌드 시점 상수라서 아래 분기의 회사 장비 값은 배포용 번들에 포함되지 않습니다.
const IS_DESKTOP_BUILD = import.meta.env.VITE_DESKTOP_BUILD === '1';

const DEFAULT_NOZZLE_SET = IS_DESKTOP_BUILD ? [] : [
  { num: 4, d: 3.21 }, { num: 5, d: 3.97 }, { num: 6, d: 4.79 },
  { num: 7, d: 5.54 }, { num: 8, d: 6.28 }, { num: 9, d: 7.10 },
  { num: 10, d: 7.86 }, { num: 11, d: 8.40 }, { num: 12, d: 9.24 },
  { num: 13, d: 10.18 }, { num: 14, d: 10.87 }, { num: 15, d: 11.70 },
  { num: 16, d: 12.56 }, { num: 17, d: 13.48 }, { num: 18, d: 14.30 },
  { num: 20, d: 15.95 }, { num: 22, d: 17.51 }, { num: 26, d: 20.72 }
];

// 수은·PAHs는 노즐 세트가 따로 있음 (각 양식 노즐산정 B39:C 목록)
const DEFAULT_GROUP_NOZZLE_SETS = IS_DESKTOP_BUILD ? { mercury: [], pahs: [] } : {
  mercury: [
    { num: 1, d: 4.10 }, { num: 2, d: 4.69 }, { num: 3, d: 5.10 }, { num: 4, d: 5.69 }, { num: 5, d: 6.05 },
    { num: 6, d: 6.72 }, { num: 7, d: 7.14 }, { num: 8, d: 7.69 }, { num: 9, d: 8.08 }, { num: 10, d: 8.68 },
    { num: 13, d: 10.00 }, { num: 15, d: 11.03 }, { num: 17, d: 12.12 }, { num: 18, d: 12.51 }, { num: 19, d: 13.10 },
  ],
  pahs: [
    { num: 1, d: 4.10 }, { num: 2, d: 4.39 }, { num: 3, d: 5.09 }, { num: 4, d: 5.68 }, { num: 5, d: 6.09 },
    { num: 6, d: 6.74 }, { num: 7, d: 7.08 }, { num: 8, d: 7.61 }, { num: 9, d: 8.13 }, { num: 10, d: 8.65 },
    { num: 11, d: 9.06 }, { num: 12, d: 9.70 }, { num: 13, d: 10.09 }, { num: 14, d: 10.68 }, { num: 15, d: 11.05 },
    { num: 16, d: 11.44 }, { num: 17, d: 12.16 }, { num: 18, d: 12.47 }, { num: 19, d: 13.12 },
  ],
};
// 기록부 → 노즐 세트 (먼지·금속·유량은 같은 세트)
const getNozzleGroupForSheet = (sheetId) => (sheetId === 'mercury' || sheetId === 'pahs' ? sheetId : 'dust');
const NOZZLE_GROUP_LABELS = { dust: '먼지·금속·유량', mercury: '수은', pahs: 'PAHs' };
const cloneDefaultGroupNozzleSets = () => ({
  mercury: DEFAULT_GROUP_NOZZLE_SETS.mercury.map((item) => ({ ...item })),
  pahs: DEFAULT_GROUP_NOZZLE_SETS.pahs.map((item) => ({ ...item })),
});

const DEFAULT_SAMPLERS = IS_DESKTOP_BUILD ? [] : [
  { id: 1, name: '샘플러 1호기 (1910162K)', yd: '0.991', dHAt: '47.6079' },
  { id: 2, name: '샘플러 2호기 (1910163K)', yd: '0.994', dHAt: '47.4726' },
  { id: 3, name: '샘플러 3호기 (1910164K)', yd: '1.0078', dHAt: '47.557' },
  { id: 4, name: '샘플러 4호기 (1910165K)', yd: '0.9976', dHAt: '47.6512' },
  { id: 5, name: '샘플러 5호기 (A2312850)', yd: '1', dHAt: '49.1' },
];

// 피토관 교정 성적서 (기록부 양식의 '피토' 시트 기준, 교정일 2026-01): 유속(m/s)별 Cp
const DEFAULT_PITOT_PRESETS = IS_DESKTOP_BUILD ? [] : [
  { id: 1, sn: 'YNJ0412', usage: '입자', length: '65', calDate: '2026-01-20', factor: '0.822', cpByVelocity: [{ v: '4.95', cp: '0.816' }, { v: '6.92', cp: '0.821' }, { v: '8.91', cp: '0.822' }, { v: '11.92', cp: '0.822' }, { v: '14.93', cp: '0.823' }, { v: '19.95', cp: '0.824' }, { v: '29.94', cp: '0.823' }, { v: '37.39', cp: '0.824' }] },
  { id: 2, sn: 'GNT-TECH 525', usage: '입자', length: '125', calDate: '2026-01-20', factor: '0.822', cpByVelocity: [{ v: '5.13', cp: '0.825' }, { v: '7.04', cp: '0.824' }, { v: '8.96', cp: '0.823' }, { v: '11.88', cp: '0.822' }, { v: '14.84', cp: '0.821' }, { v: '19.82', cp: '0.822' }, { v: '29.86', cp: '0.823' }, { v: '37.49', cp: '0.823' }] },
  { id: 3, sn: 'GNT-TECH 528', usage: '입자', length: '125', calDate: '2026-01-20', factor: '0.824', cpByVelocity: [{ v: '5.13', cp: '0.827' }, { v: '7.04', cp: '0.827' }, { v: '8.96', cp: '0.826' }, { v: '11.88', cp: '0.824' }, { v: '14.84', cp: '0.824' }, { v: '19.82', cp: '0.823' }, { v: '29.86', cp: '0.822' }, { v: '37.49', cp: '0.821' }] },
  { id: 4, sn: 'GNT-TECH 621', usage: '입자', length: '125', calDate: '2026-01-20', factor: '0.823', cpByVelocity: [{ v: '5.13', cp: '0.827' }, { v: '7.03', cp: '0.825' }, { v: '8.96', cp: '0.824' }, { v: '11.88', cp: '0.823' }, { v: '14.85', cp: '0.822' }, { v: '19.81', cp: '0.822' }, { v: '29.86', cp: '0.823' }, { v: '37.51', cp: '0.823' }] },
  { id: 5, sn: 'YNJ0022', usage: '입자', length: '230', calDate: '2026-01-20', factor: '0.811', cpByVelocity: [{ v: '4.96', cp: '0.807' }, { v: '6.91', cp: '0.809' }, { v: '8.89', cp: '0.810' }, { v: '11.9', cp: '0.811' }, { v: '14.9', cp: '0.813' }, { v: '19.92', cp: '0.814' }, { v: '29.91', cp: '0.814' }, { v: '37.39', cp: '0.814' }] },
  { id: 6, sn: 'YNJ0854', usage: '입자', length: '235', calDate: '2026-01-21', factor: '0.820', cpByVelocity: [{ v: '4.96', cp: '0.814' }, { v: '6.92', cp: '0.818' }, { v: '8.92', cp: '0.820' }, { v: '11.92', cp: '0.820' }, { v: '14.92', cp: '0.820' }, { v: '19.94', cp: '0.820' }, { v: '29.92', cp: '0.819' }, { v: '37.41', cp: '0.819' }] },
  { id: 7, sn: 'YNJ0046', usage: '입자', length: '295', calDate: '2026-01-20', factor: '0.826', cpByVelocity: [{ v: '4.96', cp: '0.815' }, { v: '6.92', cp: '0.822' }, { v: '8.9', cp: '0.825' }, { v: '11.91', cp: '0.826' }, { v: '14.92', cp: '0.825' }, { v: '19.92', cp: '0.825' }, { v: '29.94', cp: '0.828' }, { v: '37.42', cp: '0.828' }] },
  { id: 8, sn: 'ENK2404', usage: '수은', length: '55', calDate: '2026-01-20', factor: '0.826', cpByVelocity: [{ v: '5.13', cp: '0.826' }, { v: '7.03', cp: '0.826' }, { v: '8.96', cp: '0.826' }, { v: '11.88', cp: '0.826' }, { v: '14.85', cp: '0.825' }, { v: '19.82', cp: '0.825' }, { v: '29.87', cp: '0.824' }, { v: '37.51', cp: '0.823' }] },
  { id: 9, sn: 'GNT-TECH 1440', usage: '수은', length: '115', calDate: '2026-01-20', factor: '0.819', cpByVelocity: [{ v: '5.14', cp: '0.826' }, { v: '7.04', cp: '0.824' }, { v: '8.96', cp: '0.822' }, { v: '11.89', cp: '0.819' }, { v: '14.86', cp: '0.818' }, { v: '19.84', cp: '0.818' }, { v: '29.9', cp: '0.818' }, { v: '37.53', cp: '0.817' }] },
  { id: 10, sn: 'GNT-TECH 1444', usage: '수은', length: '115', calDate: '2026-01-20', factor: '0.822', cpByVelocity: [{ v: '5.14', cp: '0.825' }, { v: '7.03', cp: '0.824' }, { v: '8.96', cp: '0.823' }, { v: '11.88', cp: '0.822' }, { v: '14.85', cp: '0.822' }, { v: '19.83', cp: '0.821' }, { v: '29.87', cp: '0.820' }, { v: '37.52', cp: '0.820' }] },
  { id: 11, sn: 'ENK2407', usage: '수은', length: '215', calDate: '2026-01-20', factor: '0.827', cpByVelocity: [{ v: '5.13', cp: '0.828' }, { v: '7.03', cp: '0.828' }, { v: '8.95', cp: '0.827' }, { v: '11.88', cp: '0.827' }, { v: '14.84', cp: '0.826' }, { v: '19.82', cp: '0.825' }, { v: '29.87', cp: '0.825' }, { v: '37.5', cp: '0.824' }] },
  { id: 12, sn: 'YNJ0557', usage: '수은', length: '315', calDate: '2026-01-20', factor: '0.823', cpByVelocity: [{ v: '4.96', cp: '0.812' }, { v: '6.93', cp: '0.820' }, { v: '8.9', cp: '0.822' }, { v: '11.9', cp: '0.823' }, { v: '14.92', cp: '0.825' }, { v: '19.95', cp: '0.825' }, { v: '29.92', cp: '0.827' }, { v: '37.41', cp: '0.829' }] },
  { id: 13, sn: 'YNJ1336', usage: 'PAHs', length: '120', calDate: '2026-01-21', factor: '0.817', cpByVelocity: [{ v: '4.96', cp: '0.810' }, { v: '6.93', cp: '0.815' }, { v: '8.92', cp: '0.817' }, { v: '11.92', cp: '0.817' }, { v: '14.91', cp: '0.816' }, { v: '19.94', cp: '0.817' }, { v: '29.92', cp: '0.816' }, { v: '37.43', cp: '0.817' }] },
  { id: 14, sn: 'YNJ1319', usage: 'PAHs', length: '170', calDate: '2026-01-21', factor: '0.820', cpByVelocity: [{ v: '4.96', cp: '0.813' }, { v: '6.92', cp: '0.818' }, { v: '8.92', cp: '0.820' }, { v: '11.91', cp: '0.820' }, { v: '14.92', cp: '0.821' }, { v: '19.95', cp: '0.821' }, { v: '29.95', cp: '0.821' }, { v: '37.42', cp: '0.821' }] },
  { id: 15, sn: 'YNJ1374', usage: 'PAHs', length: '315', calDate: '2026-01-21', factor: '0.818', cpByVelocity: [{ v: '4.96', cp: '0.808' }, { v: '6.91', cp: '0.814' }, { v: '8.91', cp: '0.817' }, { v: '11.9', cp: '0.818' }, { v: '14.92', cp: '0.818' }, { v: '19.93', cp: '0.818' }, { v: '29.89', cp: '0.817' }, { v: '37.41', cp: '0.819' }] },
];

// 기록부 종류별 엑셀 양식 레이아웃: 기록지 측정행 범위, 임핀저 단수, 노즐 목록 행수, 측정번호 접두어
// o2: 계산식 시트의 표준산소 환산 칸 — 유량 Q(이름 Q가 가리키는 칸 포함), 농도 DC, '표준산소 환산 배출가스 유량' 묶음의 행 범위
// footer: 표준산소가 있으면 꼬리말 줄(83행)을 묶음 아래(92행)로 옮겨 그 묶음까지 인쇄한다 (먼지·중금속·수은·PAHs 양식은 묶음이 인쇄 범위 밖에 있었다)
// 굴뚝 단면적(㎡): 원형은 π(D/2)², 사각은 깊이(삽입 방향 안치수) × 다른 변
const calcStackArea = (data) => {
  const D = parseFloat(data?.stackDiameter);
  if (!Number.isFinite(D) || D <= 0) return NaN;
  if (data?.stackShape === 'rect') {
    const side = parseFloat(data?.stackSide);
    return Number.isFinite(side) && side > 0 ? D * side : NaN;
  }
  return Math.PI * Math.pow(D / 2, 2);
};
// 측정점 위치 (ES 01114 굴뚝 배출 시료채취방법)
//  - 원형: 직경에 따라 반경을 등면적으로 구분하고 r = R × 계수 위치 (단면적 0.25㎡ 이하는 중심 1점)
//  - 사각: 단면적에 따라 한 변 l 이하(1㎡ 이하 0.5m, 4㎡ 이하 0.667m, 그 이상 1m)의 등면적 사각형으로 나누고 각 중심
const computeSamplingPoints = (data) => {
  const D = parseFloat(data?.stackDiameter); const flange = parseFloat(data?.flangeLength) || 0;
  if (!Number.isFinite(D) || D <= 0) return null;
  const area = calcStackArea(data);
  // 소수 둘째 자리 반올림은 십진 기준으로 (36.985가 36.98로 내려가 엑셀 표시 36.99와 어긋나지 않게)
  const fix2 = (v) => (Math.round(Number((v * 100).toPrecision(12))) / 100).toFixed(2);
  const cm = (m) => fix2((m + flange) * 100);
  if (data?.stackShape === 'rect') {
    const side = parseFloat(data?.stackSide);
    if (!Number.isFinite(area)) return { rect: true, perRadius: 0, isCenterOnly: false, coeffs: [], area: '', nearInsertion: [], farInsertion: [], wallDistances: [], lines: 0, total: 0, diameterLabel: `${D} m` };
    const isCenterOnly = area <= 0.25;
    const l = area <= 1 ? 0.5 : area <= 4 ? 0.667 : 1;
    // 4개 이상의 사각형으로 나눈다 (한 방향에 최소 2구분)
    const n0 = isCenterOnly ? 1 : Math.max(2, Math.ceil(D / l - 1e-9));
    const lines0 = isCenterOnly ? 1 : Math.max(2, Math.ceil(side / l - 1e-9));
    // 측정점은 최대 20점: 표 2대로 나눠 20칸이 넘으면 20칸 이하의 등면적으로 다시 나눈다 (ES 01114 2.4.2 "20 점까지로 하고 등단면적으로 구분").
    // 칸이 정사각형에 가깝도록 깊이 방향 칸 수를 √(20 × 깊이 ÷ 폭)에서 정하고, 나머지 방향은 20칸을 넘지 않는 만큼 둔다
    const over = n0 * lines0 > 20;
    const n = over ? Math.max(2, Math.min(n0, 10, Math.floor(Math.sqrt((20 * D) / side) + 1e-6))) : n0;
    const lines = over ? Math.max(2, Math.min(lines0, Math.floor(20 / n))) : lines0;
    const dist = Array.from({ length: n }, (_, i) => ((i + 0.5) * D) / n);
    // 유속 분포가 대칭이면 수평 덕트는 1/2, 수직 굴뚝은 1/4 단면만 잴 수 있다 (ES 01114 2.4.2.2).
    // 숫자를 나누지 않고 "어느 점을 재는지"로 정한다: 측정공은 옆면 한쪽에 줄지어 있고,
    //  - 1/2: 측정공은 모두 쓰고, 측정공마다 벽에서 가까운 절반(깊이 방향)까지만 → 올림(n ÷ 2)점 (3 × 3 이면 6점)
    //  - 1/4: 측정공은 모두 쓰고, 측정공마다 벽에서 가까운 1/4까지만 → 올림(n ÷ 4)점 (3 × 3 이면 측정공마다 첫 점, 3점)
    const reduceFactor = isCenterOnly ? 1 : (data?.rectReduce === 'quarter' ? 4 : data?.rectReduce === 'half' ? 2 : 1);
    const keepDepth = Math.ceil(n / reduceFactor);
    const keepPorts = lines;
    return {
      rect: true, perRadius: n, lines, total: n * lines, isCenterOnly, coeffs: [], side, sideLimit: l, reduceFactor, keepDepth, keepPorts, cappedFrom: over ? n0 * lines0 : null,
      // 단면적이 20 m²를 넘으면 최대 20점 (ES 01114 2.4 표 2. ES 01301.1f부터 측정점 선정은 이 기준을 따른다)
      reduced: isCenterOnly ? 1 : Math.min(area > 20 ? 20 : Infinity, keepDepth * keepPorts),
      diameterLabel: `${D} × ${side} m`, area: area.toFixed(2),
      wallDistances: dist.map((d) => fix2(d * 100)),
      portPositions: Array.from({ length: lines }, (_, i) => ((((i + 0.5) * side) / lines) * 100).toFixed(1)),
      nearInsertion: dist.map(cm), farInsertion: isCenterOnly ? [] : Array.from({ length: lines }, (_, j) => fix2((((j + 0.5) * side) / lines) * 100)),
    };
  }
  const R = D / 2;
  let rnCoeffs = []; let isCenterOnly = false;
  if (area <= 0.25) isCenterOnly = true;
  else if (D <= 1) rnCoeffs = [0.707];
  else if (D <= 2) rnCoeffs = [0.500, 0.866];
  else if (D <= 4) rnCoeffs = [0.408, 0.707, 0.913];
  else if (D <= 4.5) rnCoeffs = [0.354, 0.612, 0.791, 0.935];
  else rnCoeffs = [0.316, 0.548, 0.707, 0.837, 0.949];
  const near = []; const far = [];
  if (isCenterOnly) { near.push(R); } else {
    for (let i = rnCoeffs.length - 1; i >= 0; i--) { near.push(R - rnCoeffs[i] * R); far.push(R + rnCoeffs[i] * R); }
  }
  return {
    rect: false, perRadius: isCenterOnly ? 1 : rnCoeffs.length, lines: 1, total: isCenterOnly ? 1 : rnCoeffs.length,
    isCenterOnly, coeffs: rnCoeffs, diameterLabel: `${D} m`, area: area.toFixed(2),
    wallDistances: near.map((d) => fix2(d * 100)),
    nearInsertion: near.map(cm), farInsertion: far.map(cm),
  };
};
// 통합 문서의 시트 순서를 바꾼다: first에 적은 시트를 그 순서로 맨 앞에, 나머지는 원래 순서대로.
// 시트 번호로 가리키는 것(이름 정의의 localSheetId, 처음 열 시트 activeTab)도 새 번호로 맞춘다
const reorderWorkbookSheets = (wbXml, first) => {
  const block = /<sheets>([\s\S]*?)<\/sheets>/.exec(wbXml);
  if (!block) return wbXml;
  const sheets = [...block[1].matchAll(/<sheet\b[^>]*\/>/g)].map((m) => m[0]);
  const nameOf = (tag) => (/\bname="([^"]*)"/.exec(tag) || [])[1];
  const head = first.map((name) => sheets.find((tag) => nameOf(tag) === name)).filter(Boolean);
  const next = [...head, ...sheets.filter((tag) => !head.includes(tag))];
  if (next.every((tag, i) => tag === sheets[i])) return wbXml;
  const newIndex = new Map(sheets.map((tag, i) => [i, next.indexOf(tag)]));
  return wbXml
    .replace(/<sheets>[\s\S]*?<\/sheets>/, () => `<sheets>${next.join('')}</sheets>`)
    .replace(/\blocalSheetId="(\d+)"/g, (w, n) => `localSheetId="${newIndex.has(Number(n)) ? newIndex.get(Number(n)) : n}"`)
    .replace(/\bactiveTab="(\d+)"/g, () => 'activeTab="0"');
};
// 통합 문서에서 시트 하나를 완전히 지운다: 시트 목록·관계·파일, 그 시트에만 딸린 그림·메모 파일, 그 시트의 이름 정의.
// 뒤 시트들의 번호(localSheetId)를 하나씩 당긴다. 바뀐 workbook.xml 글을 돌려준다 (없는 시트면 그대로)
const removeWorkbookSheet = async (zip, wbXml, sheetName) => {
  const tags = [...(/<sheets>([\s\S]*?)<\/sheets>/.exec(wbXml) || ['', ''])[1].matchAll(/<sheet\b[^>]*\/>/g)].map((m) => m[0]);
  const index = tags.findIndex((tag) => (/\bname="([^"]*)"/.exec(tag) || [])[1] === sheetName);
  if (index < 0) return wbXml;
  const rid = (/\br:id="([^"]+)"/.exec(tags[index]) || [])[1];
  const relsPath = 'xl/_rels/workbook.xml.rels';
  let rels = await zip.file(relsPath).async('string');
  const relTag = [...rels.matchAll(/<Relationship\b[^>]*\/>/g)].map((m) => m[0]).find((tag) => new RegExp(`\\bId="${rid}"`).test(tag));
  const target = relTag ? (/\bTarget="([^"]+)"/.exec(relTag) || [])[1] : '';
  const partPath = target ? `xl/${target.replace(/^\/?xl\//, '')}` : '';
  if (relTag) { rels = rels.replace(relTag, ''); zip.file(relsPath, rels); }
  const removed = [];
  if (partPath) {
    const partRelsPath = partPath.replace(/([^/]+)$/, '_rels/$1.rels');
    const partRelsFile = zip.file(partRelsPath);
    const children = [];
    if (partRelsFile) {
      const partRels = await partRelsFile.async('string');
      const dir = partPath.replace(/[^/]+$/, '');
      for (const m of partRels.matchAll(/\bTarget="([^"]+)"/g)) {
        const stack = [];
        for (const part of (dir + m[1]).split('/')) { if (part === '..') stack.pop(); else if (part && part !== '.') stack.push(part); }
        children.push(stack.join('/'));
      }
      zip.remove(partRelsPath);
    }
    zip.remove(partPath); removed.push(partPath);
    // 이 시트에만 딸린 파일(그림·메모·삽입 문서)은 다른 관계 파일이 가리키지 않을 때만 지운다
    const otherRels = [];
    for (const name of Object.keys(zip.files)) if (/\.rels$/.test(name)) otherRels.push(await zip.file(name).async('string'));
    for (const child of children) {
      const base = child.split('/').pop();
      if (!zip.file(child) || otherRels.some((text) => text.includes(`/${base}"`) || text.includes(`"${base}"`))) continue;
      const childRels = child.replace(/([^/]+)$/, '_rels/$1.rels');
      if (zip.file(childRels)) zip.remove(childRels);
      zip.remove(child); removed.push(child);
    }
    const ctFile = zip.file('[Content_Types].xml');
    if (ctFile) {
      let ct = await ctFile.async('string');
      for (const path of removed) ct = ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${path.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`), '');
      zip.file('[Content_Types].xml', ct);
    }
  }
  const quoted = `'${sheetName}'!`; const bare = `${sheetName}!`;
  return wbXml
    .replace(tags[index], '')
    .replace(/<definedName\b([^>]*)>([^<]*)<\/definedName>/g, (whole, attrs, body) => {
      const local = /\blocalSheetId="(\d+)"/.exec(attrs);
      if (local && Number(local[1]) === index) return '';
      // 지운 시트를 가리키는 이름은 함께 지운다 (다른 시트 이름의 뒷부분으로 들어 있는 경우는 빼고 본다)
      const rest = body.split(/'[^']*'!/).join('');
      if (body.includes(quoted) || rest.includes(bare)) return '';
      if (local && Number(local[1]) > index) return `<definedName${attrs.replace(/\blocalSheetId="\d+"/, `localSheetId="${Number(local[1]) - 1}"`)}>${body}</definedName>`;
      return whole;
    })
    .replace(/\bactiveTab="(\d+)"/g, () => 'activeTab="0"');
};
// ── 측정점 그림 (사각 굴뚝 · 수평 원형 굴뚝): 화면과 엑셀이 같은 그림을 쓴다 ──
// 원형 수직 굴뚝은 양식의 그림(한 반경 위의 측정점)을 쓰고, 양식에 없는 두 경우를 여기서 그린다. 정사각형 SVG 글을 돌려준다
//  - kind 'rect': 깊이 방향 n구분 × 측정공 m개(옆면 한쪽)의 격자와 각 칸 중심의 측정점. reduce 2·4면 잴 점만 진하게, 나머지는 빈 동그라미
//  - kind 'horizontal': 반경 n구분의 원에서 두 지름(측정공 2개) 위 모든 측정점
const TRAVERSE_COEFFS = [[0.707], [0.5, 0.866], [0.408, 0.707, 0.913], [0.354, 0.612, 0.791, 0.935], [0.316, 0.548, 0.707, 0.837, 0.949]];
const buildTraverseSvg = ({ kind, n = 3, lines = 3, depth = 1, side = 1, caption = '', reduce = 1, animate = false }) => {
  let ptCount = 0;
  const pt = () => (animate ? ` class="pt" style="animation-delay:${(Math.min(ptCount++, 40) * 0.05).toFixed(2)}s"` : '');
  const ink = '#1d1d1f'; const blue = '#0a84ff'; const grey = '#8e8e93';
  const parts = [`<svg xmlns="http://www.w3.org/2000/svg" width="266" height="266" viewBox="0 0 266 266" font-family="'Malgun Gothic','맑은 고딕',sans-serif">`, '<rect width="266" height="266" fill="#ffffff"/>'];
  // 글꼴에 따라 글자 폭이 달라도(윈도우의 맑은 고딕은 더 넓다) 그림 밖으로 나가지 않게, 어림한 폭이 넘치면 그 폭에 맞춰 줄인다
  const fitLength = (t, size, anchor, x) => {
    const est = [...String(t)].reduce((sum, ch) => sum + (/[\u1100-\uffff]/.test(ch) ? size : size * 0.58), 0) * 1.08;
    const room = anchor === 'middle' ? 2 * Math.min(x, 266 - x) - 8 : (anchor === 'end' ? x - 4 : 266 - x - 4);
    return est > room && room > 0 ? ` textLength="${Math.round(room)}" lengthAdjust="spacingAndGlyphs"` : '';
  };
  const text = (x, y, t, { size = 10, anchor = 'middle', color = ink, bold = false } = {}) => parts.push(`<text x="${x}" y="${y}" font-size="${size}" text-anchor="${anchor}" fill="${color}"${bold ? ' font-weight="700"' : ''}${fitLength(t, size, anchor, x)}>${String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;')}</text>`);
  if (kind === 'rect') {
    const nn = Math.max(1, Math.min(12, Math.round(n) || 1)); const mm = Math.max(1, Math.min(12, Math.round(lines) || 1));
    // 굴뚝 단면의 가로(깊이, 측정공에서 안쪽으로)·세로(측정공이 늘어선 변) 비율을 살리되 너무 길쭉하지 않게
    const ratio = Math.max(0.5, Math.min(2, (Number(depth) > 0 && Number(side) > 0) ? Number(depth) / Number(side) : 1));
    const maxW = 170; const maxH = 150;
    const w = ratio >= maxW / maxH ? maxW : maxH * ratio; const h = ratio >= maxW / maxH ? maxW / ratio : maxH;
    const x0 = 133 + 7 - w / 2; const y0 = 40 + (maxH - h) / 2;
    const keepN = Math.ceil(nn / (reduce === 4 ? 4 : reduce === 2 ? 2 : 1)); const keepM = mm;
    const reducedNow = keepN * keepM < nn * mm;
    text(133, 22, `사각 굴뚝: ${nn} × ${mm} = ${nn * mm}점${reducedNow ? ` → ${keepN * keepM}점 측정` : ''}`, { size: 12, bold: true });
    parts.push(`<rect x="${x0}" y="${y0}" width="${w}" height="${h}" fill="none" stroke="${ink}" stroke-width="1.4"/>`);
    for (let i = 1; i < nn; i++) parts.push(`<line x1="${x0 + (w * i) / nn}" y1="${y0}" x2="${x0 + (w * i) / nn}" y2="${y0 + h}" stroke="${grey}" stroke-width="0.7" stroke-dasharray="3 3"/>`);
    for (let j = 1; j < mm; j++) parts.push(`<line x1="${x0}" y1="${y0 + (h * j) / mm}" x2="${x0 + w}" y2="${y0 + (h * j) / mm}" stroke="${grey}" stroke-width="0.7" stroke-dasharray="3 3"/>`);
    const dot = nn * mm > 36 ? 2.2 : 3.2;
    // 측정공은 옆면 한쪽에 줄마다 하나: 측정공에서 안쪽(깊이 방향)으로 넣으며 각 칸의 중심에서 잰다
    for (let j = 0; j < mm; j++) {
      const y = y0 + (h * (j + 0.5)) / mm; const portUsed = j < keepM;
      parts.push(`<rect x="${x0 - 14}" y="${y - 3.5}" width="14" height="7" fill="#ffffff" stroke="${portUsed ? ink : grey}" stroke-width="0.9"/>`);
      if (portUsed) parts.push(`<line x1="${x0}" y1="${y}" x2="${x0 + (w * (keepN - 0.5)) / nn}" y2="${y}" stroke="${ink}" stroke-width="0.5"/>`);
      for (let i = 0; i < nn; i++) {
        const measured = portUsed && i < keepN;
        parts.push(`<circle cx="${x0 + (w * (i + 0.5)) / nn}" cy="${y}" r="${dot}" fill="${measured ? blue : '#ffffff'}" stroke="${measured ? blue : grey}" stroke-width="0.9"${pt()}/>`);
      }
    }
    text(x0 - 18, y0 - 6, '측정공', { size: 9, anchor: 'end' });
    for (let i = 0; i < nn && nn <= 8; i++) text(x0 + (w * (i + 0.5)) / nn, y0 + h + 13, String(i + 1), { size: 9, color: i < keepN ? blue : grey });
    // 설명은 두 줄로 나눠 그림 폭 안에 들어오게 한다
    if (caption) text(133, 236, caption, { size: 9 });
    else {
      text(133, 230, `측정공 ${reducedNow ? keepM : mm}개 · 측정공마다 ${reducedNow ? keepN : nn}점`, { size: 9 });
      text(133, 244, reducedNow ? '(● 측정점, ○ 생략점)' : '(각 칸의 중심에서 측정)', { size: 9 });
    }
  } else {
    // 원형: 'center'(중심 1점) · 'vertical'(측정공 1개, 한 지름) · 'horizontal'(측정공 2개, 두 지름)
    const red = '#d70015';
    const center = kind === 'center';
    const nn = center ? 0 : Math.max(1, Math.min(5, Math.round(n) || 1)); const coeffs = center ? [] : TRAVERSE_COEFFS[nn - 1];
    const cx = 133; const cy = 128; const R = 80; const horizontal = kind === 'horizontal';
    text(133, 22, center ? '원형 굴뚝: 중심 1점' : (horizontal ? `수평 굴뚝: 모든 측정점 ${nn * 4}점` : `수직 굴뚝: 반경당 ${nn}점`), { size: 12, bold: true });
    parts.push(`<circle cx="${cx}" cy="${cy}" r="${R + 5}" fill="none" stroke="${ink}" stroke-width="1.1"/>`, `<circle cx="${cx}" cy="${cy}" r="${R}" fill="none" stroke="${ink}" stroke-width="0.8"/>`);
    coeffs.forEach((c) => parts.push(`<circle cx="${cx}" cy="${cy}" r="${c * R}" fill="none" stroke="${grey}" stroke-width="0.7" stroke-dasharray="2.5 3"/>`));
    parts.push(`<line x1="${cx - R}" y1="${cy}" x2="${cx + R}" y2="${cy}" stroke="${ink}" stroke-width="0.8"/>`);
    if (horizontal) parts.push(`<line x1="${cx}" y1="${cy - R}" x2="${cx}" y2="${cy + R}" stroke="${ink}" stroke-width="0.8"/>`);
    else parts.push(`<line x1="${cx}" y1="${cy - 5}" x2="${cx}" y2="${cy + 5}" stroke="${ink}" stroke-width="0.8"/>`);
    parts.push(`<rect x="${cx - R - 20}" y="${cy - 4}" width="14" height="8" fill="#ffffff" stroke="${ink}" stroke-width="0.9"/>`);
    if (horizontal) parts.push(`<rect x="${cx - 4}" y="${cy - R - 20}" width="8" height="14" fill="#ffffff" stroke="${ink}" stroke-width="0.9"/>`);
    text(cx - R - 24, cy - 8, '측정공', { size: 9, anchor: 'end' });
    if (center) parts.push(`<circle cx="${cx}" cy="${cy}" r="3.4" fill="${blue}"${pt()}/>`);
    // 벽(측정공 쪽)에 가까운 점부터 1번. 측정공 쪽 반경은 파란 점, 건너편 반경은 빨간 빈 점(n′)
    const fromWall = [...coeffs].sort((x, y) => y - x);
    fromWall.forEach((c, i) => {
      const axes = horizontal ? [[-1, 0, 1, 0], [0, -1, 0, 1]] : [[-1, 0, 1, 0]];
      axes.forEach(([nx, ny, fx, fy], axis) => {
        parts.push(`<circle cx="${cx + fx * c * R}" cy="${cy + fy * c * R}" r="3.2" fill="#ffffff" stroke="${red}" stroke-width="1.1"${pt()}/>`);
        parts.push(`<circle cx="${cx + nx * c * R}" cy="${cy + ny * c * R}" r="3.4" fill="${blue}"${pt()}/>`);
        if (axis === 0) { text(cx + nx * c * R, cy - 8, String(i + 1), { size: 8, color: blue }); text(cx + fx * c * R, cy + 15, `${i + 1}′`, { size: 8, color: red }); }
      });
    });
    text(133, 238, caption || (center ? '단면적 0.25 m² 이하: 단면 중심에서 측정' : (horizontal ? `측정공 2개 · 두 지름 위의 모든 점 (반경당 ${nn}점 × 4)` : `측정공 1개 · ● 측정공 쪽 1~${nn}  ○ 건너편 1′~${nn}′`)), { size: 9 });
  }
  if (animate) parts.push('<style>.pt{animation:p .4s ease-out both}@keyframes p{from{opacity:0}to{opacity:1}}@media (prefers-reduced-motion:reduce){.pt{animation:none}}</style>');
  parts.push('</svg>');
  return parts.join('');
};
// 화면 아래에 잠깐 떴다 사라지는 알림 띠 (엑셀을 만들었을 때 등)
// 방금 누른 단추에 체크 표시를 잠깐 띄운다 (저장·추출이 끝났음을 그 자리에서 보여 준다)
let spLastButton = null;
let spLastClickAt = null;
// 움직임 끄기: 설정에서 끄면(또는 운영체제에서 움직임 줄이기를 켰으면) 모든 움직임 효과를 쓰지 않는다
const SP_NO_MOTION_KEY = 'stackpilot:noMotion';
const spApplyNoMotion = () => {
  try { document.documentElement.classList.toggle('sp-no-motion', localStorage.getItem(SP_NO_MOTION_KEY) === '1'); } catch { /* 무시 */ }
};
const spMotionOff = () => {
  try {
    if (document.documentElement.classList.contains('sp-no-motion')) return true;
    return Boolean(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  } catch { return false; }
};
if (typeof window !== 'undefined') {
  spApplyNoMotion();
  // 첫 화면에서 바꾸면 열려 있는 기록부 창에도 바로 적용한다
  window.addEventListener('storage', (event) => { if (event.key === SP_NO_MOTION_KEY) spApplyNoMotion(); });
}
// 창이 닫힐 때의 움직임: 화면이 한 점으로 둥글게 모여 들며 사라진다 ("창 닫기"를 눌렀으면 그 단추 쪽으로, 아니면 가운데로).
// 데스크톱 앱에서는 메인 프로세스가 저장 확인을 마친 뒤 이것을 부르고, 끝나면 창을 닫는다 (electron/main.cjs)
if (typeof window !== 'undefined') {
  window.__stackpilotPlayClose = () => new Promise((resolve) => {
    try {
      if (spMotionOff()) {
        try { if (window.__stackpilotDiscardDraft) window.__stackpilotDiscardDraft(); } catch { /* 무시 */ }
        resolve('off');
        return;
      }
      const root = document.documentElement;
      const recent = spLastClickAt && Date.now() - spLastClickAt.t < 1500;
      root.style.setProperty('--cx', recent ? `${spLastClickAt.x}px` : '50%');
      root.style.setProperty('--cy', recent ? `${spLastClickAt.y}px` : '50%');
      root.classList.add('sp-closing');
      // 닫기로 정해졌으므로(저장했거나, 저장하지 않기로 했거나) 임시본은 지운다. 임시본은 이 길을 거치지 않고 꺼졌을 때만 남는다
      try { if (window.__stackpilotDiscardDraft) window.__stackpilotDiscardDraft(); } catch { /* 무시 */ }
      window.setTimeout(resolve, 460);
    } catch { resolve(); }
  });
}
if (typeof document !== 'undefined') {
  document.addEventListener('click', (event) => {
    const button = event.target && event.target.closest ? event.target.closest('button') : null;
    if (button && !button.closest('.sp-ask')) spLastButton = button;
    spLastClickAt = { x: event.clientX, y: event.clientY, t: Date.now() };
    // 방금 누른 자리(화면 좌표)를 적어 둔다: 이어서 뜨는 기록부 창이 그 자리에서부터 펼쳐진다
    try { localStorage.setItem('stackpilot:lastClick', JSON.stringify({ x: event.screenX, y: event.screenY, t: Date.now() })); } catch { /* 저장 공간을 못 쓰면 가운데서 펼친다 */ }
  }, true);
}
const spButtonDone = () => {
  const button = spLastButton;
  if (!button || !button.isConnected) return;
  button.classList.remove('sp-btn-done');
  void button.offsetWidth;
  button.classList.add('sp-btn-done');
  window.setTimeout(() => button.classList.remove('sp-btn-done'), 1700);
};
const spToast = (message) => {
  try {
    document.querySelectorAll('.sp-toast').forEach((el) => el.remove());
    const el = document.createElement('div');
    el.className = 'sp-toast';
    el.setAttribute('role', 'status');
    el.textContent = `✓ ${message}`;
    document.body.appendChild(el);
    window.setTimeout(() => el.remove(), 2600);
  } catch { /* 알림 띠는 없어도 된다 */ }
};
// 단추 두 개에 할 일을 그대로 적은 물음 창. 돌려주는 값: 'primary' | 'secondary' | null(닫음)
// (브라우저의 확인/취소 창은 단추 글자를 바꿀 수 없어, 어느 쪽이 무슨 뜻인지 헷갈린다)
const spChoice = ({ title, lines = [], primary, secondary }) => new Promise((resolve) => {
  const overlay = document.createElement('div');
  overlay.className = 'sp-ask';
  overlay.setAttribute('role', 'dialog');
  overlay.setAttribute('aria-modal', 'true');
  const box = document.createElement('div');
  box.className = 'sp-ask-box';
  const h = document.createElement('p'); h.className = 'sp-ask-title'; h.textContent = title; box.appendChild(h);
  if (lines.length) {
    const ul = document.createElement('ul'); ul.className = 'sp-ask-list';
    lines.forEach((line) => { const li = document.createElement('li'); li.textContent = line; ul.appendChild(li); });
    box.appendChild(ul);
  }
  const row = document.createElement('div'); row.className = 'sp-ask-buttons';
  const done = (value) => { document.removeEventListener('keydown', onKey, true); overlay.remove(); resolve(value); };
  const onKey = (event) => { if (event.key === 'Escape') { event.preventDefault(); done(null); } };
  const button = (label, value, cls) => { const b = document.createElement('button'); b.type = 'button'; b.className = cls; b.textContent = label; b.addEventListener('click', () => done(value)); row.appendChild(b); return b; };
  button(secondary, 'secondary', 'sp-ask-secondary');
  const main = button(primary, 'primary', 'sp-ask-primary');
  box.appendChild(row); overlay.appendChild(box);
  overlay.addEventListener('mousedown', (event) => { if (event.target === overlay) done(null); });
  document.addEventListener('keydown', onKey, true);
  document.body.appendChild(overlay);
  main.focus();
});
// 비어 있는 칸으로 화면을 옮기고 테두리를 깜빡여 알려 준다
const spJumpToField = (name) => {
  try {
    const el = name && document.querySelector(`form [name="${name}"]`);
    if (!el) return;
    el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    el.classList.remove('sp-blink-ring');
    void el.offsetWidth;
    el.classList.add('sp-blink-ring');
    window.setTimeout(() => { el.classList.remove('sp-blink-ring'); try { el.focus({ preventScroll: true }); } catch { /* 무시 */ } }, 1700);
  } catch { /* 무시 */ }
};
const traverseSvgDataUrl = (options) => `data:image/svg+xml;charset=utf-8,${encodeURIComponent(buildTraverseSvg(options))}`;
// SVG 글을 PNG(바이트)로: 엑셀에 넣을 그림
const svgToPngBytes = (svg, size = 798) => new Promise((resolve, reject) => {
  const img = new Image();
  img.onload = () => {
    try {
      const canvas = document.createElement('canvas'); canvas.width = size; canvas.height = size;
      const g = canvas.getContext('2d'); g.fillStyle = '#ffffff'; g.fillRect(0, 0, size, size); g.drawImage(img, 0, 0, size, size);
      canvas.toBlob((blob) => { if (!blob) { reject(new Error('그림을 만들지 못했습니다.')); return; } blob.arrayBuffer().then((buf) => resolve(new Uint8Array(buf)), reject); }, 'image/png');
    } catch (error) { reject(error); }
  };
  img.onerror = () => reject(new Error('그림을 읽지 못했습니다.'));
  img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
});
// 정사각형 측정점 그림(SVG)을 가로로 넓은 흰 바탕(가로÷세로 = aspect)의 가운데에 놓아 PNG(base64)로 만든다.
// 기록지의 그림 틀은 칸 전체(가로로 긴 칸)를 채우므로, 파일에 미리 넣어 두는 그림도 같은 비율이어야 찌그러져 보이지 않는다
const svgToWidePngBase64 = (svg, aspect, height = 798) => new Promise((resolve, reject) => {
  const img = new Image();
  img.onload = () => {
    try {
      const width = Math.max(height, Math.round(height * aspect));
      const canvas = document.createElement('canvas'); canvas.width = width; canvas.height = height;
      const g = canvas.getContext('2d'); g.fillStyle = '#ffffff'; g.fillRect(0, 0, width, height); g.drawImage(img, Math.round((width - height) / 2), 0, height, height);
      resolve(canvas.toDataURL('image/png').replace(/^data:image\/png;base64,/, ''));
    } catch (error) { reject(error); }
  };
  img.onerror = () => reject(new Error('그림을 읽지 못했습니다.'));
  img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
});
// 유량 기록부의 기록지 시트를 공정시험기준 ES 01114의 '배출가스 유량 측정표'(표 3) 꼴로 바꾼다.
// 양식의 기록지는 먼지 시료 채취용(가스미터·오리피스 칸)이라 유량에는 맞지 않는다 → 머리칸의 먼지 전용 항목을 유량 항목으로 바꾸고,
// 아래 표를 '측정점 번호 · 동압 h · 온도 θs · 정압 Ps(mmHg) · √h'로 새로 짠다. 값은 모두 노즐산정의 측정점 표를 가리키는 수식이다.
// 내보내기의 맨 끝(노즐산정 지점 표를 늘린 뒤)에 한다. labels: 측정점 이름들(1줄 이상), is1f: 2026 개정 양식인지(머리칸 자리가 다르다)
const reshapeFlowRecordSheet = async (zip, sheetPath, labels, is1f) => {
  const sheetFile = zip.file(sheetPath); const stylesFile = zip.file('xl/styles.xml');
  if (!sheetFile || !stylesFile) return;
  let xml = await sheetFile.async('string'); let styles = await stylesFile.async('string');
  const esc = (t) => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  // ── 서식 만들기: 테두리와 표시 형식을 정해 새 서식 번호를 받는다 ──
  const listOf = (tag) => { const m = styles.match(new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)</${tag}>`)); return m ? m[1] : ''; };
  const countOf = (tag, item) => (listOf(tag).match(new RegExp(`<${item}\\b`, 'g')) || []).length;
  const appendTo = (tag, item, node) => {
    const index = countOf(tag, item);
    styles = styles.replace(new RegExp(`(<${tag}\\b[^>]*>)([\\s\\S]*?)(</${tag}>)`), (full, open, body, close) => `${open.replace(/count="\d+"/, `count="${index + 1}"`)}${body}${node}${close}`);
    return index;
  };
  const xfList = listOf('cellXfs').match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || [];
  const styleOfCell = (ref) => { const m = xml.match(new RegExp(`<c r="${ref}"([^>]*)`)); const sm = m && m[1].match(/\bs="(\d+)"/); return sm ? Number(sm[1]) : 0; };
  const fmtId = (code) => {
    if (code === 'General') return 0;
    const found = styles.match(new RegExp(`<numFmt numFmtId="(\\d+)" formatCode="${code.replace(/\./g, '\\.')}"`));
    if (found) return Number(found[1]);
    const used = [...styles.matchAll(/<numFmt numFmtId="(\d+)"/g)].map((m) => Number(m[1]));
    const id = Math.max(200, ...used) + 1;
    if (/<numFmts\b/.test(styles)) appendTo('numFmts', 'numFmt', `<numFmt numFmtId="${id}" formatCode="${code}"/>`);
    else styles = styles.replace(/<fonts\b/, `<numFmts count="1"><numFmt numFmtId="${id}" formatCode="${code}"/></numFmts><fonts`);
    return id;
  };
  const side = (name, kind) => (kind ? `<${name} style="${kind}"><color indexed="64"/></${name}>` : `<${name}/>`);
  const borderCache = new Map(); const xfCache = new Map();
  const borderId = (l, r, t, b) => {
    const key = [l, r, t, b].join('|');
    if (!borderCache.has(key)) borderCache.set(key, appendTo('borders', 'border', `<border>${side('left', l)}${side('right', r)}${side('top', t)}${side('bottom', b)}<diagonal/></border>`));
    return borderCache.get(key);
  };
  // base: 글꼴·맞춤을 물려받을 서식 번호. 채움은 없앤다
  const makeStyle = (base, { fmt = null, border = null } = {}) => {
    const key = `${base}|${fmt}|${border ? border.join(',') : ''}`;
    if (xfCache.has(key)) return xfCache.get(key);
    let xf = xfList[base] || xfList[0];
    const setAttr = (name, value) => { xf = new RegExp(`\\b${name}="[^"]*"`).test(xf) ? xf.replace(new RegExp(`\\b${name}="[^"]*"`), `${name}="${value}"`) : xf.replace(/^<xf\b/, `<xf ${name}="${value}"`); };
    setAttr('fillId', 0);
    if (fmt !== null) { setAttr('numFmtId', fmtId(fmt)); setAttr('applyNumberFormat', 1); }
    if (border) { setAttr('borderId', borderId(...border)); setAttr('applyBorder', 1); }
    const index = appendTo('cellXfs', 'xf', xf);
    xfCache.set(key, index);
    return index;
  };
  // ── 칸 쓰기 ──
  const cellXml = (ref, style, value) => {
    if (value === null || value === undefined || value === '') return `<c r="${ref}" s="${style}"/>`;
    if (typeof value === 'object' && value.formula) return `<c r="${ref}" s="${style}"><f>${esc(value.formula)}</f></c>`;
    if (typeof value === 'number') return `<c r="${ref}" s="${style}"><v>${value}</v></c>`;
    return `<c r="${ref}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
  };
  // 머리칸의 칸 하나를 바꾼다 (서식은 그대로 두거나 style로 바꾼다)
  const setCell = (ref, value, style = null) => {
    const pattern = new RegExp(`<c r="${ref}"(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</c>)`);
    if (!pattern.test(xml)) return;
    const next = cellXml(ref, style === null ? styleOfCell(ref) : style, value);
    xml = xml.replace(pattern, () => next);
  };
  const count = Math.max(1, labels.length);
  const first = 17; const last = first + count - 1; const avgRow = last + 1; const noteRow = avgRow + 1;
  const numBase = styleOfCell(is1f ? 'C12' : 'C11'); // 머리칸의 숫자 칸 (산소량 칸: 가운데 맞춤)
  const thinBox = ['thin', 'thin', 'thin', 'thin'];
  const numStyle = (fmt) => makeStyle(numBase, { fmt, border: thinBox });
  const velocity = (density) => ({ formula: `IFERROR(J5*SQRT(2*9.81*C${avgRow}/${density}),"")` });
  setCell('A1', '배출가스 유량 측정표');
  setCell('A10', ' 배출가스 밀도 (kg/m³) :'); setCell('C10', { formula: 'IFERROR(노즐산정!$K$15+0,"")' }, numStyle('0.000'));
  if (is1f) {
    // 2026 개정 양식: 기압 칸이 둘(J7 측정공, J8 건식가스미터) → J8에 굴뚝 단면적을 적는다
    setCell('H7', ' 기압 (mmHg) :');
    setCell('H8', ' 굴뚝 단면적 (㎡) :'); setCell('J8', { formula: 'IFERROR(M5+0,"")' }, numStyle('0.000'));
    setCell('A11', ' 배출가스 유속 (m/s) :'); setCell('C11', velocity('C10'), numStyle('0.00'));
    setCell('A13', ' 배출가스 정압 (mmHg) :'); setCell('C13', { formula: 'IFERROR(J13/13.6,"")' }, numStyle('0.00'));
    setCell('H10', ' 피토관 길이 (m) :');
    setCell('H12', ' 측정점 수 :'); setCell('J12', { formula: `COUNT(C${first}:C${last})` }, numStyle('General'));
    setCell('H14', ' 비 고 :'); setCell('J14', '', numStyle('General'));
  } else {
    // 이전 양식: 단면적·정압(mmHg) 칸은 이미 있다 → 먼지 전용 칸(오리피스·K factor·등속흡인계수·노즐·여과지)만 바꾼다
    setCell('A12', ' 배출가스 유속 (m/s) :'); setCell('C12', velocity('C10'), numStyle('0.00'));
    setCell('A13', ' √h 평균 :'); setCell('C13', { formula: `IFERROR(H${avgRow}+0,"")` }, numStyle('0.000'));
    setCell('H10', ' 피토관 길이 (m) :');
    setCell('H11', ' 측정점 수 :'); setCell('J11', { formula: `COUNT(C${first}:C${last})` }, numStyle('General'));
    setCell('H13', ' 비 고 :'); setCell('J13', '', numStyle('General'));
    ['C14', 'D14', 'E14', 'F14'].forEach((ref) => setCell(ref, ''));
  }
  // ── 아래 표: 15행부터 새로 짠다 ──
  const headBase = styleOfCell('D15'); const bodyBase = numBase;
  const docRowMatch = xml.match(/<row r="38"[\s\S]*?<\/row>/);
  const groups = [['A', 'B'], ['C', 'D'], ['E', 'F'], ['G'], ['H', 'I'], ['J', 'K']];
  const allCols = groups.flat();
  // 표의 바깥 둘레는 굵은 선(양식과 같게), 안쪽은 가는 선
  const edge = (col, top, bottom) => [col === 'A' ? 'medium' : 'thin', col === 'K' ? 'medium' : 'thin', top, bottom];
  const rowXml = (r, height, base, formats, values, top = 'thin', bottom = 'thin') => {
    const cells = allCols.map((col) => {
      const g = groups.findIndex((group) => group[0] === col);
      const gi = groups.findIndex((group) => group.includes(col));
      return cellXml(`${col}${r}`, makeStyle(base, { fmt: formats[gi], border: edge(col, top, bottom) }), g >= 0 ? values[g] : null);
    }).join('');
    return `<row r="${r}" ht="${height}" customHeight="1">${cells}</row>`;
  };
  const general = groups.map(() => 'General');
  const formats = ['General', '0.00', '0.0', '0.00', '0.000', '0.0'];
  const rows = [];
  rows.push(rowXml(15, 30.6, headBase, general, ['측정점\n번호', '배출가스 동압 h\n(mmH2O)', '배출가스 온도 θs\n(℃)', '배출가스 정압 Ps\n(mmHg)', '√h', '배출가스 정압\n(mmH2O)']));
  rows.push(rowXml(16, 24.75, headBase, general, []));
  for (let i = 0; i < count; i++) {
    const r = first + i; const src = `노즐산정!$%$${r}`; const pick = (col) => ({ formula: `IF(${src.replace('%', col)}="","",${src.replace('%', col)})` });
    const label = String(labels[i] ?? i + 1).trim();
    rows.push(rowXml(r, 24, bodyBase, formats, [
      /^\d+$/.test(label) ? Number(label) : label,
      pick('J'), pick('G'),
      { formula: `IF(J${r}="","",J${r}/13.6)` },
      { formula: `IFERROR(IF(C${r}="","",SQRT(C${r})),"")` },
      pick('I'),
    ]));
  }
  const avg = (col) => ({ formula: `IFERROR(AVERAGE(${col}${first}:${col}${last}),"")` });
  rows.push(rowXml(avgRow, 27.75, bodyBase, formats, ['평균', avg('C'), avg('E'), avg('G'), avg('H'), avg('J')], 'thin', 'medium'));
  rows.push(`<row r="${noteRow}" ht="24" customHeight="1">${cellXml(`A${noteRow}`, makeStyle(bodyBase, { fmt: 'General', border: [null, null, null, null] }), '[주 1] 배출시설의 조업 및 가동상태는 별지에 기록')}</row>`);
  // 문서번호 줄(양식의 38행)은 표 아래로: 표가 길어지면 함께 내려간다
  const docRow = Math.max(38, noteRow + 1);
  if (docRowMatch) rows.push(docRowMatch[0].replace(/<row r="38"/, `<row r="${docRow}"`).replace(/(<c r="[A-Z]+)38"/g, `$1${docRow}"`));
  xml = xml.replace(/<row r="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g, (full, r) => (Number(r) >= 15 ? '' : full));
  xml = xml.replace('</sheetData>', () => `${rows.join('')}</sheetData>`);
  // 병합: 15행부터의 옛 병합을 지우고 새로 묶는다
  const merges = [...xml.matchAll(/<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"\/>/g)].filter((m) => Number(m[2]) < 15).map((m) => `${m[1]}${m[2]}:${m[3]}${m[4]}`);
  groups.forEach((group) => merges.push(`${group[0]}15:${group[group.length - 1]}16`));
  for (let r = first; r <= avgRow; r++) groups.forEach((group) => { if (group.length > 1) merges.push(`${group[0]}${r}:${group[1]}${r}`); });
  merges.push(`A${noteRow}:K${noteRow}`, `A${docRow}:K${docRow}`);
  xml = xml.replace(/<mergeCells\b[\s\S]*?<\/mergeCells>/, () => `<mergeCells count="${merges.length}">${merges.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>`);
  xml = xml.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:Q${docRow}"/>`);
  // 측정점이 많아 한 쪽을 넘으면 인쇄 배율을 줄여 한 쪽에 담는다
  if (docRow > 38) xml = xml.replace(/(<pageSetup\b[^>]*\bscale=")(\d+)"/, (full, head, scale) => `${head}${Math.max(40, Math.floor(Number(scale) * 38 / docRow) - 1)}"`);
  zip.file(sheetPath, xml); zip.file('xl/styles.xml', styles);
  // 통합 문서: 시트를 보이게 하고, 인쇄 영역을 표 끝까지, 이름 Pa(건식가스미터 기압 칸)는 기압 칸으로 옮긴다 (그 칸에 굴뚝 단면적을 적었다)
  const wbFile = zip.file('xl/workbook.xml');
  if (wbFile) {
    let wb = await wbFile.async('string');
    wb = wb.replace(/(<definedName name="_xlnm\.Print_Area"[^>]*>기록지!\$A\$1:\$K\$)\d+(<\/definedName>)/, `$1${docRow}$2`)
      .replace(/(<definedName name="Pa"[^>]*>)기록지!\$J\$8(<\/definedName>)/, '$1기록지!$J$7$2');
    zip.file('xl/workbook.xml', wb);
  }
};
// 시트 이름 바꾸기: 통합 문서의 시트 목록, 이름 정의, 모든 시트의 수식에서 그 시트를 가리키는 곳을 함께 바꾼다.
// pairs: [[옛 이름, 새 이름], …]. 새 이름은 따옴표가 필요 없는 이름(한글·영문·숫자)만 쓴다. 내보내기의 맨 마지막에 한다
const renameWorkbookSheets = async (zip, pairs) => {
  const wbFile = zip.file('xl/workbook.xml');
  if (!wbFile) return;
  let wb = await wbFile.async('string');
  const esc = (t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const xmlText = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const active = pairs.filter(([from, to]) => from !== to && new RegExp(`<sheet\\b[^>]*\\bname="${esc(xmlText(from))}"`).test(wb) && !new RegExp(`<sheet\\b[^>]*\\bname="${esc(xmlText(to))}"`).test(wb));
  if (active.length === 0) return;
  const fix = (text) => {
    let out = text;
    for (const [from, to] of active) {
      // 따옴표로 감싼 참조('이름'!)와, 따옴표 없이 쓴 참조(이름!)를 모두 바꾼다. 다른 시트 이름의 뒷부분인 경우는 건드리지 않는다
      out = out.split(`'${xmlText(from)}'!`).join(`${to}!`).split(`&apos;${xmlText(from)}&apos;!`).join(`${to}!`);
      if (/^[A-Za-z0-9_가-힣]+$/.test(from)) out = out.replace(new RegExp(`(^|[^A-Za-z0-9_가-힣'.])${esc(from)}!`, 'g'), (w, lead) => `${lead}${to}!`);
    }
    return out;
  };
  for (const [from, to] of active) wb = wb.replace(new RegExp(`(<sheet\\b[^>]*\\bname=")${esc(xmlText(from))}(")`), (w, a, b) => `${a}${to}${b}`);
  wb = wb.replace(/(<definedName\b[^>]*>)([^<]*)(<\/definedName>)/g, (w, open, body, close) => `${open}${fix(body)}${close}`);
  zip.file('xl/workbook.xml', wb);
  for (const name of Object.keys(zip.files)) {
    if (!/^xl\/(?:worksheets|chartsheets|charts|drawings)\/[^/]+\.xml$/.test(name)) continue;
    const text = await zip.file(name).async('string');
    const next = /^xl\/worksheets\//.test(name)
      ? text.replace(/(<f\b[^>]*>)([^<]*)(<\/f>)/g, (w, open, body, close) => `${open}${fix(body)}${close}`).replace(/(<formula1>|<formula2>|<formula>)([^<]*)/g, (w, open, body) => `${open}${fix(body)}`)
      : fix(text);
    if (next !== text) zip.file(name, next);
  }
};
// 내보낸 기록부의 시트 이름 정리 (양식의 이름 → 짧고 내용에 맞는 이름)
//  - '기록지(수분량자동측정기)': 수분량 측정 방법과 상관없는 기록지이다 → '기록지'
//  - '먼지측정결과보고서': 수은·PAHs·유량 기록부에서도 이 이름이었다 → '결과보고서'
//  - '연소가스자료' → '연소가스', (유량) '시료측정위치 선정' → '시료측정위치'
const EXPORT_SHEET_RENAMES = [['기록지(수분량자동측정기)', '기록지'], ['먼지측정결과보고서', '결과보고서'], ['연소가스자료', '연소가스'], ['시료측정위치 선정', '시료측정위치']];
// 누출시험과 시료측정위치를 한 장에 담은 시트의 이름 (유량 기록부는 누출시험이 없다)
const positionSheetNameOf = (layout) => (layout.leakAsPosition ? '시료측정위치 선정' : '누출시험, 시료측정위치');
// 엑셀의 날짜 표시: 2026년 10월 29일
const EXPORT_DATE_FORMAT = DOT_DATE_FORMAT;
// 엑셀 색: 프로그램의 기록부별 색 테마와 같은 계열 (dark: 머리줄, header: 머리칸, soft: 요약 줄·묶음 띠, input: 입력칸)
const EXPORT_PALETTES = {
  // 형광 느낌이 나지 않게 채도를 낮춘 색
  dust: { dark: '3F6B57', header: 'D5E5DC', soft: 'E6EFEA', input: 'F4F8F6' },
  metal: { dark: '7A6A3A', header: 'EBE3C8', soft: 'F3EEDD', input: 'FAF8F0' },
  mercury: { dark: '3F5F8A', header: 'D3DEEC', soft: 'E5ECF4', input: 'F3F6FA' },
  pahs: { dark: '6A5587', header: 'DED6EA', soft: 'ECE7F2', input: 'F7F5FA' },
  flow: { dark: '3B6F7A', header: 'D0E3E7', soft: 'E3EEF0', input: 'F3F8F9' },
};
const O2_CALC_CELLS_A = { qCells: ['M85'], dcCell: 'M107', flowBlocks: [[84, 91]], footer: { from: 83, to: 92 } };
const EXPORT_TEMPLATE_LAYOUTS = {
  dust: { file: 'dust-template.xlsm', meterStartRow: 17, meterTemplateEndRow: 27, impingerRows: 4, nozzleRows: 18, filterPrefix: '먼지', leak: { firstRow: 14, hasMeter: true }, o2: O2_CALC_CELLS_A },
  metal: { file: 'dust-template.xlsm', meterStartRow: 17, meterTemplateEndRow: 27, impingerRows: 4, nozzleRows: 18, filterPrefix: '금속', leak: { firstRow: 14, hasMeter: true }, o2: O2_CALC_CELLS_A },
  mercury: { file: 'mercury-template.xlsm', meterStartRow: 17, meterTemplateEndRow: 27, impingerRows: 4, nozzleRows: 15, filterPrefix: '수은', leak: { firstRow: 14, hasMeter: true }, o2: O2_CALC_CELLS_A },
  pahs: { file: 'pahs-template.xlsm', meterStartRow: 17, meterTemplateEndRow: 24, impingerRows: 6, nozzleRows: 19, filterPrefix: 'PAHs', leak: { firstRow: 14, hasMeter: true }, o2: O2_CALC_CELLS_A },
  // 유량 양식은 인쇄되는 83~90행과 인쇄 범위 밖 92~99행(이름 Q가 가리키는 M93)에 같은 묶음이 두 번 있다
  flow: { file: 'flow-template.xlsm', meterStartRow: 17, meterTemplateEndRow: 25, impingerRows: 4, nozzleRows: 18, filterPrefix: '유량', leak: null, leakAsPosition: true, o2: { qCells: ['M84', 'M93'], dcCell: 'M115', flowBlocks: [[83, 90], [92, 99]] } }, // 유량 측정에는 누출시험이 없다 → 화면에서 빼고 엑셀 시트는 숨김
};
// 양식에서 주변 칸은 가운데 정렬인데 혼자 왼쪽·오른쪽으로 붙어 있던 표 칸들. 내보낼 때 가운데로 맞춘다
const EXPORT_CENTER_CELLS = (layout) => ({
  수분량: ['A5:B7', 'A10:B15', 'C19', 'C32'],
  노즐산정: ['D', 'F', 'H', 'I', 'J'].map((col) => `${col}39:${col}${38 + (layout.nozzleRows || 18)}`),
});

// 누출시험 기록 (양식 '누출시험' 시트): 구분별 유량계 멈춤 여부(O/X)와 가스미터 전·후 지시값
const LEAK_TEST_PARTS = [
  { key: 'device', label: '시료채취장치' },
  { key: 'impinger', label: '임핀저 트레인' },
  { key: 'samplingPart', label: '시료채취부' },
];
const createEmptyLeakTest = () => ({ device: 'O', impinger: 'O', samplingPart: 'O', meterBefore: '', meterAfter: '', note: '' });
const sanitizeLeakTest = (value) => {
  const base = createEmptyLeakTest();
  if (!value || typeof value !== 'object') return base;
  const ox = (v) => (String(v || '').trim().toUpperCase() === 'X' ? 'X' : 'O');
  const text = (v) => (v === undefined || v === null ? '' : String(v));
  return { device: ox(value.device), impinger: ox(value.impinger), samplingPart: ox(value.samplingPart), meterBefore: text(value.meterBefore), meterAfter: text(value.meterAfter), note: text(value.note) };

};
const SAMPLING_LOG_TEMPLATE_FILE = 'samplinglog-template.xlsx';
const SHEET_SHORT_LABELS = { dust: '먼지', metal: '금속', mercury: '수은', pahs: 'PAHs', flow: '유량', samplinglog: '종합' };
const SHEET_BADGE_COLORS = { dust: '#16a34a', metal: '#ca8a04', mercury: '#2563eb', pahs: '#9333ea', flow: '#0891b2', samplinglog: '#ea580c' };
// 첫 화면 기록부 카드에서 이름 아래에 긋는 붓 획의 색: 배경 판화의 잉크처럼 채도를 낮춘 색
const SHEET_CARD_INKS = { dust: '#4f7a5a', metal: '#c79a3a', mercury: '#3f6a94', pahs: '#7a5a8c', flow: '#3d8a96', samplinglog: '#c4523a' };
// 기록부 종류 아이콘 배지: 종류별 색 + 짧은 이름
// 글자 로고: 배경과 같은 판화풍. 굵은 한 획 글자를 잉크 한 판으로 찍고, 붉은 판을 살짝 어긋나게 겹친다.
// 'I'는 띠를 두른 굴뚝이고(띠는 뒤에 겹친 붉은 판과 헷갈리지 않게 종이색) 꼭대기에서 연기 한 덩이가 흐른다.
const WORDMARK_GLYPHS = {
  S: 'M38,0 H14 a12,12 0 0 0 0,24 H26 a12,12 0 0 1 0,24 H2',
  T: 'M0,0 H40 M20,0 V53.5',
  A: 'M3,53.5 L20,-2 L37,53.5 M10,34 H30',
  C: 'M38,0 H24 a24,24 0 0 0 0,48 H38',
  K: 'M5.5,-5.5 V53.5 M39,-5.5 L8,27 M18,18 L39,53.5',
  P: 'M5.5,53.5 V0 H25 a13.5,13.5 0 0 1 0,27 H5.5',
  L: 'M5.5,-5.5 V48 H38',
  O: 'M17,0 H23 a15,15 0 0 1 15,15 V33 a15,15 0 0 1 -15,15 H17 a15,15 0 0 1 -15,-15 V15 a15,15 0 0 1 15,-15 Z',
};
// intro: 프로그램을 켤 때의 첫 화면용. 글자·굴뚝·연기에 차례로 나타나는 움직임을 붙일 표시를 단다 (움직임은 index.css의 wm-*)
const StackpilotWordmark = ({ tone, className = '', stackI = true, intro = false }) => {
  const c = tone || SCENE_THEMES.basic.day.wm;
  const letters = 'STACKPILOT'.split('');
  // 글자마다 실제 너비가 달라서(I는 기둥 하나) 칸을 똑같이 나누면 I 양옆만 벌어진다.
  // 글자의 왼쪽·오른쪽 끝을 재서 틈을 맞추고, 짝마다 눈에 보이는 틈이 같도록 조금씩 당기거나 민다
  // (곧은 획끼리 만나는 I·L은 넓히고, 한쪽이 트인 C·K·L·T 옆은 좁힌다)
  const y0 = 30, gap = 21;
  const extents = { S: [-4.5, 44.5], T: [0, 40], A: [-3, 43], C: [-6.5, 38], K: [-1, 45], P: [-1, 45], I: [13.5, 26.5], L: [-1, 38], O: [-4.5, 44.5] };
  const tighten = { ST: 3, TA: 9, AC: 3, CK: 5, KP: 4, PI: -2, IL: -6, LO: 5, OT: 2 };
  const offsets = [];
  letters.reduce((pen, ch, i) => {
    const kern = i > 0 ? (tighten[letters[i - 1] + ch] || 0) : 0;
    offsets.push(pen - kern - extents[ch][0]);
    return pen - kern + (extents[ch][1] - extents[ch][0]) + gap;
  }, 6);
  const total = offsets[9] + extents.T[1] + 6;
  const ix = offsets[6] + 20, base = y0 + 53.5, top = stackI ? 8 : y0 - 5.5;
  // 'I': 다른 글자와 같은 굵기의 기둥. 굴뚝일 때는 위로 조금 더 솟고 살짝 가늘어진다
  const pillar = stackI ? `M${ix - 6.5},${base} L${ix - 5},${top} L${ix + 5},${top} L${ix + 6.5},${base} Z` : `M${ix - 6.5},${base} L${ix - 6.5},${top} L${ix + 6.5},${top} L${ix + 6.5},${base} Z`;
  const layer = (color) => (
    <g>
      <g stroke={color} strokeWidth="13" fill="none" strokeLinejoin="miter" strokeMiterlimit="2">
        {letters.map((ch, i) => (ch === 'I' ? null : <path key={i} d={WORDMARK_GLYPHS[ch]} transform={`translate(${offsets[i]} ${y0})`} className={intro ? 'wm-letter' : undefined} style={intro ? { '--i': i } : undefined} />))}
      </g>
      <path d={pillar} fill={color} className={intro ? 'wm-stack' : undefined} />
    </g>
  );
  const p = (dx, dy) => `${ix + dx * 0.26},${top - 1 - dy * 0.26}`;
  return (
    <svg className={className} viewBox={`0 -24 ${total + 3} 112`} role="img" aria-label="STACKPILOT">
      <defs>
        <filter id="wordmark-cut" x="-2%" y="-5%" width="104%" height="110%">
          <feTurbulence type="fractalNoise" baseFrequency="0.03" numOctaves="2" seed="4" result="n" />
          <feDisplacementMap in="SourceGraphic" in2="n" scale="1.6" xChannelSelector="R" yChannelSelector="G" />
        </filter>
      </defs>
      {stackI && (
        <g className={intro ? 'wm-plume' : undefined}>
          <path d={`M${ix - 4},${top + 2} L${ix - 4},${top - 1} C${p(-12, 30)} ${p(8, 60)} ${p(44, 62)} C${p(50, 90)} ${p(98, 100)} ${p(122, 78)} C${p(152, 106)} ${p(216, 106)} ${p(230, 72)} C${p(266, 86)} ${p(306, 64)} ${p(300, 42)} C${p(252, 28)} ${p(192, 40)} ${p(150, 33)} C${p(100, 25)} ${p(40, 34)} ${ix + 4},${top - 1} L${ix + 4},${top + 2} Z`} fill={c.plume} />
          <path d={`M${p(40, 44)} C${p(90, 52)} ${p(120, 44)} ${p(150, 52)} C${p(200, 64)} ${p(250, 52)} ${p(300, 42)} C${p(252, 28)} ${p(192, 40)} ${p(150, 33)} C${p(100, 25)} ${p(60, 32)} ${p(40, 44)} Z`} fill={c.plumeShade} />
        </g>
      )}
      <g filter="url(#wordmark-cut)">
        <g transform="translate(3 3)">{layer(c.accent)}</g>
        {layer(c.ink)}
      </g>
      {stackI && (
        <g className={intro ? 'wm-trim' : undefined}>
          {/* 굴뚝과 같은 밑동을 축으로 함께 솟도록, 보이지 않는 밑동 자리를 넣어 둔다 */}
          {intro && <rect x={ix - 7.5} y={base - 1} width="15" height="1" fill="none" />}
          <path d={`M${ix - 6.2},${top + 8} h12.4 l0.2,6 h-12.8 Z M${ix - 6.5},${top + 19} h13 l0.2,6 h-13.4 Z`} fill={c.band} />
          <rect x={ix - 7.5} y={top - 2.5} width="15" height="5" fill={c.ink} />
        </g>
      )}
    </svg>
  );
};

const SheetBadge = ({ sheetId, title }) => (
  <span
    className="inline-flex items-center justify-center min-w-[2.6rem] px-1.5 py-0.5 rounded-md text-[11px] font-bold text-white whitespace-nowrap shadow-sm"
    style={{ backgroundColor: SHEET_BADGE_COLORS[sheetId] || '#475569', boxShadow: 'inset 0 1px 0 rgba(255,255,255,0.25)' }}
    title={title || ''}
  >
    {SHEET_SHORT_LABELS[sheetId] || title || '-'}
  </span>
);

const SHEET_MENU = [
  // 통합시료채취기록부를 맨 앞에: 여기에 사업장·채취일·현장기상·시각을 먼저 적어 두면
  // 나머지 기록부에서 '통합기록부 값 가져오기'로 그 값을 가져올 수 있다
  {
    id: 'samplinglog',
    title: '통합시료채취기록부',
    desc: '먼저 작성 · 사업장별 물질 채취 현황 (가스·입자·VOCs)',
    toneClass: 'from-orange-200/70 to-amber-200/20',
    swatchClass: 'bg-orange-500',
    hoverTextClass: 'group-hover:text-orange-700',
  },
  {
    id: 'dust',
    title: '먼지시료채취기록부',
    desc: '먼지시료채취 및 등속흡인 기록',
    toneClass: 'from-emerald-200/60 to-teal-200/20',
    swatchClass: 'bg-emerald-500',
    hoverTextClass: 'group-hover:text-emerald-700',
  },
  {
    id: 'metal',
    title: '금속시료채취기록부',
    desc: '금속시료채취 및 등속흡인 기록',
    toneClass: 'from-yellow-200/70 to-amber-200/20',
    swatchClass: 'bg-yellow-400',
    hoverTextClass: 'group-hover:text-yellow-700',
  },
  {
    id: 'mercury',
    title: '수은시료채취기록부',
    desc: '수은시료채취 및 등속흡인 기록',
    toneClass: 'from-blue-200/70 to-sky-200/20',
    swatchClass: 'bg-blue-500',
    hoverTextClass: 'group-hover:text-blue-700',
  },
  {
    id: 'pahs',
    title: 'PAHs시료채취기록부',
    desc: 'PAHs시료채취 및 등속흡인 기록',
    toneClass: 'from-purple-200/70 to-violet-200/20',
    swatchClass: 'bg-purple-500',
    hoverTextClass: 'group-hover:text-purple-700',
  },
  {
    id: 'flow',
    title: '유량측정기록부',
    desc: '배출가스 유속·유량 측정 기록',
    toneClass: 'from-cyan-200/70 to-sky-200/20',
    swatchClass: 'bg-cyan-500',
    hoverTextClass: 'group-hover:text-cyan-700',
  },
];

// 통합시료채취기록부: 가스 샘플러 목록 (양식 '시료채취 작성' S6:T10 기준)
const DEFAULT_GAS_SAMPLERS = IS_DESKTOP_BUILD ? [] : [
  { id: 1, sn: '1910122', yd: '0.9857' },
  { id: 2, sn: '1910123', yd: '1.0036' },
  { id: 3, sn: '1910124', yd: '0.9985' },
  { id: 4, sn: '1910125', yd: '0.9892' },
  { id: 5, sn: 'A2304264', yd: '1' },
];

// 통합시료채취기록부 물질 목록: 양식 '시료채취 작성' 13~57행 순서 그대로
// kind: particle(입자 샘플러) / gas(가스 샘플러) / analyzer(가스분석기) / thc(총탄화수소측정기) / box(음압상자) / plain(시작·종료값 차이)
// collectors: 채취 기구를 고르는 물질 (이황화탄소·이황화메틸·VOCs는 흡착관 또는 테들러백으로 채취한다). 채취유량은 종료값-시작값
// 엑셀 sampler No. 칸에는 짧은 이름(흡착관/테들러백)을 적고, 화면에서는 풀어 쓴 이름을 보여 준다
const SAMPLING_LOG_BAG_OR_TUBE = ['흡착관', '테들러백'];
// 저장값 '테들러백'은 시료채취 주머니를 음압상자로 채취하는 경우이다 → 화면과 엑셀에는 '음압상자'로 적는다 (예전 저장본과 맞추려고 저장값은 그대로 둔다)
const SAMPLING_LOG_COLLECTOR_LABEL = { 흡착관: '흡착관', 테들러백: '음압상자', 흡수액: '흡수액(가스 샘플러)' };
// 엑셀 sampler No. 칸에 적는 이름 (양식의 표기 '음압상자1'을 따른다)
const SAMPLING_LOG_COLLECTOR_EXCEL = { 흡착관: '흡착관', 테들러백: '음압상자1' };
// 채취 기구별 흡입속도(L/min)·목표 채취량(L) 기본값 — 「대기오염공정시험기준」 요약표의 값 그대로
//  - 흡착관: 흡입속도 (100 ~ 250) mL/min, 표준채취량 (1 ~ 5) L          (ES 01511.1d·01509.1d·01512.1d·01513.1d·01514.1d·01520.b, ES 01113.c 3.3.1)
//  - 시료채취 주머니(음압상자): 흡입속도 (1 ~ 2) L/min, 표준채취량 (1 ~ 10) L  (같은 시험법들과 ES 01510.1d·01515.1c·01521.a·01522.1a)
//  - 흡수액(이황화탄소 자외선/가시선분광법): 흡입속도 약 0.1 L/min, 표준채취량 10 L  (ES 01309.2c)
const SAMPLING_LOG_COLLECTOR_PLAN = {
  흡착관: { suctionRate: '0.1~0.25', targetVolume: '1~5' },
  테들러백: { suctionRate: '1~2', targetVolume: '1~10' },
  흡수액: { suctionRate: '0.1', targetVolume: '10' },
};
// 그 물질을 그 채취 기구로 채취할 때의 기본값 (기준에 없는 조합은 빈칸)
const getSamplingLogCollectorPlan = (substance, collector) => {
  const name = collector || substance?.collectorDefault || (Array.isArray(substance?.collectors) ? substance.collectors[0] : '');
  if (!name || (Array.isArray(substance?.noPlanFor) && substance.noPlanFor.includes(name))) return { suctionRate: '', targetVolume: '' };
  return SAMPLING_LOG_COLLECTOR_PLAN[name] || { suctionRate: '', targetVolume: '' };
};
// 약어 색의 뜻 (약어에 마우스를 올리면 보이는 설명)
const SAMPLING_LOG_BADGE_LEGEND = [
  { kind: 'particle', code: 'P', text: '입자 샘플러 (여과지)' },
  { kind: 'gas', code: 'HCl', text: '가스 샘플러 (흡수액)' },
  { kind: 'analyzer', code: 'G', text: '현장측정 (가스분석기·총탄화수소측정기)' },
  { kind: 'box', code: 'VOCs', text: '흡착관·음압상자' },
  { kind: 'plain', code: 'BEN', text: '그 밖의 채취 (시작·종료값 차이)' },
];
const SAMPLING_LOG_SUBSTANCES = [
  { row: 13, code: 'P', name: '먼지', kind: 'particle', targetVolume: '1000', testPeriod: '2' },
  { row: 14, code: 'G', name: '황산화물', kind: 'analyzer', duration: '15', testPeriod: '현장측정' },
  { row: 15, code: 'G', name: '질소산화물', kind: 'analyzer', duration: '15', testPeriod: '현장측정' },
  { row: 16, code: 'G', name: '일산화탄소', kind: 'analyzer', duration: '15', testPeriod: '현장측정' },
  { row: 17, code: 'NH3', name: '암모니아-1(BA)', species: '암모니아', part: 'BA 흡수액', kind: 'gas', suffix: 'BA-1', suctionRate: '1~2', targetVolume: '20', duration: '20', testPeriod: '3' },
  { row: 18, code: 'NH3', name: '암모니아-2(H2O2)', species: '암모니아', part: 'H₂O₂ 흡수액', kind: 'gas', suffix: 'H2O2-1', suctionRate: '1~2', targetVolume: '20', duration: '20', testPeriod: '3' },
  { row: 19, code: 'F', name: '불소', kind: 'gas', suctionRate: '1', targetVolume: '40', duration: '40', testPeriod: '4' },
  { row: 20, code: 'HCl', name: '염화수소', kind: 'gas', suctionRate: '1', targetVolume: '20', duration: '20', testPeriod: '3' },
  { row: 21, code: 'H2S', name: '황화수소', kind: 'gas', suctionRate: '1', targetVolume: '20', duration: '20', testPeriod: '4' },
  { row: 22, code: 'HCN', name: '시안화수소', kind: 'gas', suctionRate: '1', targetVolume: '10', duration: '10', testPeriod: '3' },
  { row: 23, code: 'HDZ', name: '하이드라진', kind: 'gas', suctionRate: '1', targetVolume: '20', duration: '20', testPeriod: '7' },
  // 이황화탄소: VOCs 동시측정법(흡착관·테들러백) 또는 자외선/가시선분광법(흡수액 → 가스 샘플러, Yd 적용)
  // 이황화탄소: 시료채취 주머니(동시측정법 ES 01510.1d)와 흡수액(ES 01309.2c)만 기준에 흡입속도·채취량이 있다 → 흡착관은 빈칸
  // 기본 채취 기구는 음압상자(시료채취 주머니)
  { row: 24, code: 'CS2', name: '이황화탄소', kind: 'box', collectors: ['흡착관', '테들러백', '흡수액'], collectorDefault: '테들러백', noPlanFor: ['흡착관'], testPeriod: '9' },
  { row: 25, code: 'M', name: '구리', kind: 'particle', targetVolume: '1000', testPeriod: '6' },
  { row: 26, code: 'M', name: '카드뮴', kind: 'particle', targetVolume: '1000', testPeriod: '6' },
  { row: 27, code: 'M', name: '납', kind: 'particle', targetVolume: '1000', testPeriod: '6' },
  { row: 28, code: 'M', name: '크롬', kind: 'particle', targetVolume: '1000', testPeriod: '6' },
  { row: 29, code: 'M', name: '니켈', kind: 'particle', targetVolume: '1000', testPeriod: '6' },
  { row: 30, code: 'M', name: '아연', kind: 'particle', targetVolume: '1000', testPeriod: '6' },
  { row: 31, code: 'M', name: '베릴륨', kind: 'particle', targetVolume: '1000', testPeriod: '6' },
  { row: 32, code: 'M', name: '비소(입자상)', species: '비소', part: '입자상', kind: 'particle', targetVolume: '1000', testPeriod: '9' },
  { row: 33, code: 'As-G', name: '비소(가스상)', species: '비소', part: '가스상', kind: 'particle', duration: '입자상 동일', testPeriod: '9', sameAs: 32 },
  { row: 34, code: 'Hg', name: '수은', kind: 'particle', targetVolume: '1000', testPeriod: '9' },
  { row: 35, code: 'ALD-1', name: '알데히드-1', species: '포름알데하이드 · 아세트알데하이드', options: ['포름알데하이드', '아세트알데하이드'], part: '1회차', kind: 'gas', suctionRate: '1', targetVolume: '10', duration: '10', testPeriod: '7' },
  { row: 36, code: 'ALD-2', name: '알데히드-2', species: '포름알데하이드 · 아세트알데하이드', options: ['포름알데하이드', '아세트알데하이드'], part: '2회차', kind: 'gas', suctionRate: '1', targetVolume: '10', duration: '10', testPeriod: '7' },
  { row: 37, code: 'ALD-3', name: '알데히드-3', species: '포름알데하이드 · 아세트알데하이드', options: ['포름알데하이드', '아세트알데하이드'], part: '3회차', kind: 'gas', suctionRate: '1', targetVolume: '10', duration: '10', testPeriod: '7' },
  { row: 38, code: 'PN', name: '페놀', kind: 'gas', suctionRate: '1', targetVolume: '20', duration: '20', testPeriod: '4' },
  { row: 39, code: 'Br', name: '브롬', kind: 'gas', suctionRate: '1', targetVolume: '40', duration: '40', testPeriod: '4' },
  { row: 40, code: 'THC', name: '총탄화수소', kind: 'thc', duration: '30', testPeriod: '현장측정' },
  // 벤조(a)피렌: ES 01525.1a 5.2.5 — 4 시간 이상 또는 3 Sm3 이상
  // 벤조(a)피렌: 금속처럼 입자 샘플러로 등속흡인 채취한다 → 입자상 물질 (sampler No.에 입자 샘플러, 채취유량에 그 Yd)
  { row: 41, code: 'BZ', name: '벤조(a)피렌', kind: 'particle', targetVolume: '3000', duration: '240', testPeriod: '9' },
  { row: 42, code: 'VOCs', name: '염화비닐', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 43, code: 'VOCs', name: '벤젠', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 44, code: 'VOCs', name: '디클로로메탄', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 45, code: 'VOCs', name: '트리클로로에틸렌', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 46, code: 'VOCs', name: '1,3-부타디엔', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 47, code: 'VOCs', name: '테트라클로로에틸렌', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 48, code: 'VOCs', name: '1,2-디클로로에탄', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 49, code: 'VOCs', name: '클로로포름', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 50, code: 'VOCs', name: '아크릴로니트릴', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 51, code: 'VOCs', name: '스틸렌', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 52, code: 'VOCs', name: '에틸벤젠', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  { row: 53, code: 'VOCs', name: '사염화탄소', kind: 'box', collectors: SAMPLING_LOG_BAG_OR_TUBE, collectorDefault: '테들러백', testPeriod: '9' },
  // 벤지딘: 황산함침여지채취-기체크로마토그래피 ES 01518.1b(2025) 요약표 — 채취유량 1 L/min, 표준채취량 60 L
  { row: 54, code: 'BEN', name: '벤지딘', kind: 'plain', suctionRate: '1', targetVolume: '60', duration: '60', testPeriod: '7' },
  // 아닐린: 열탈착-기체크로마토그래피 ES 01520.b 요약표의 흡착관법 — (100 ~ 250) mL/min, (1 ~ 5) L
  { row: 55, code: 'AN', name: '아닐린', kind: 'plain', suctionRate: '0.1~0.25', targetVolume: '1~5', testPeriod: '9' },
  // 이황화메틸: 저온농축 기체크로마토그래피 — 시료채취 주머니로만 채취한다
  // 시료채취 주머니법: 흡입속도 (1 ~ 2) L/min, 표준채취량 (1 ~ 10) L (ES 01521.a, 01515.1c, 01522.1a 요약표)
  { row: 56, code: 'DMS', name: '이황화메틸', kind: 'box', suctionRate: '1~2', targetVolume: '1~10', testPeriod: '4' },
  { row: 57, code: 'EO', name: '에틸렌옥사이드', kind: 'box', suctionRate: '1~2', targetVolume: '1~10', testPeriod: '9' },
  { row: 58, code: 'PO', name: '프로필렌옥사이드', kind: 'box', suctionRate: '1~2', targetVolume: '1~10', testPeriod: '9' },
];

// 기록부(먼지·금속·수은·PAHs) 저장본을 통합시료채취기록부 행에 옮길 때의 대응표
const SHEET_TO_LOG_ROWS = { dust: [13], metal: [25, 26, 27, 28, 29, 30, 31, 32], mercury: [34], pahs: [41] };
const LOG_SOURCE_SHEETS = ['dust', 'metal', 'mercury', 'pahs', 'flow'];

// 지금 시각을 시간 칸에 넣을 꼴(HH:MM)로
const nowClock = () => {
  const d = new Date();
  return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
};
const NOW_BUTTON_CLASS = 'shrink-0 px-1.5 py-1 rounded border border-slate-300 bg-white text-[10px] font-bold text-slate-700 hover:bg-slate-100 disabled:opacity-40 whitespace-nowrap';

const addMinutesToClock = (hhmm, minutes) => {
  const m = /^(\d{1,2}):(\d{2})$/.exec(String(hhmm || '').trim());
  if (!m || !Number.isFinite(minutes)) return '';
  const total = ((parseInt(m[1], 10) * 60 + parseInt(m[2], 10) + Math.round(minutes)) % (24 * 60) + 24 * 60) % (24 * 60);
  return `${String(Math.floor(total / 60)).padStart(2, '0')}:${String(total % 60).padStart(2, '0')}`;
};

// 저장된 기록부 한 건에서 통합시료채취기록부 행에 넣을 값(시각, 가스미터 시작·종료, 미터 온도, 오리피스압)을 뽑는다
const buildSamplingLogValuesFromReport = (report) => {
  const meters = Array.isArray(report?.gasMeters) ? report.gasMeters : [];
  const volumes = meters.map((m) => parseFloat(m?.volume)).filter((v) => Number.isFinite(v));
  const fmt = (v) => (Number.isFinite(v) ? String(Math.round(v * 100) / 100) : '');
  const clean = (v) => (v === undefined || v === null || v === '-' ? '' : String(v));
  const totalMinutes = parseFloat(report?.totalSamplingMinutes);
  const start = clean(report?.samplingStartTime);
  // 종료 시각은 기록부에 적은 값('지금' 버튼 또는 직접 입력)을 그대로 쓴다. 계산해서 채우지 않는다.
  // 종료 칸이 생기기 전에 저장한 기록(종료 칸 자체가 없는 것)만 예전처럼 시작 + 총 채취시간으로 채운다
  const hasEndField = report && Object.prototype.hasOwnProperty.call(report, 'samplingEndTime');
  const end = hasEndField ? clean(report.samplingEndTime) : (start && Number.isFinite(totalMinutes) && totalMinutes > 0 ? addMinutesToClock(start, totalMinutes) : '');
  return {
    start,
    end,
    meterStart: volumes.length > 0 ? fmt(volumes[0]) : '',
    meterEnd: volumes.length > 1 ? fmt(volumes[volumes.length - 1]) : '',
    temp: clean(report?.avgTm),
    pressureH2O: clean(report?.avgOrifice),
  };
};

// 통합시료채취기록부에 적어 둔 값 가운데 기록부(먼지·금속·수은·PAHs·유량) 한 건에 옮길 것을 고른다.
// (buildSamplingLogValuesFromReport의 반대 방향. 빈 값은 빼서 기록부에 적어 둔 값을 지우지 않는다)
//  - 사업장명·배출구명, 입자 샘플러
//  - 그 기록부의 물질 줄(먼지 13행, 금속 25~32행 중 의뢰한 첫 줄, 수은 34행, 벤조(a)피렌 41행)의 일차·채취 시작·종료 시각
//  - 그 일차의 날짜와 현장기상(대기 온도·대기압, 날씨·습도·풍향·풍속)
// 물질 줄을 의뢰하지 않았으면(유량 기록부 포함) 기록부의 측정 일자와 같은 날짜의 일차, 없으면 날짜를 적은 첫 일차를 쓴다
// forcedDayIndex: 사용자가 고른 일차(여러 날일 때). 그 일차의 날짜·현장기상을 쓰고, 시각은 물질 줄이 그 일차일 때만 옮긴다
const buildReportValuesFromSamplingLog = (log, sheetId, currentDate = '', forcedDayIndex = null) => {
  const text = (v) => String(v ?? '').trim();
  const rowKeys = (SHEET_TO_LOG_ROWS[sheetId] || []).map(String);
  const rowKey = rowKeys.find((key) => log?.rows?.[key]?.requested) || '';
  const row = rowKey ? log.rows[rowKey] : null;
  const days = Array.isArray(log?.days) ? log.days : [];
  const forced = Number.isInteger(forcedDayIndex) && forcedDayIndex >= 0 && forcedDayIndex < days.length;
  let dayIndex = forced ? forcedDayIndex : (row ? Number(row.dayIndex) || 0 : -1);
  if (dayIndex < 0 && text(currentDate)) dayIndex = days.findIndex((day) => text(day?.date) === text(currentDate));
  if (dayIndex < 0) dayIndex = days.findIndex((day) => text(day?.date));
  const day = dayIndex >= 0 ? days[dayIndex] : null;
  const patch = {};
  const put = (field, value) => { if (text(value)) patch[field] = text(value); };
  put('company', log?.company);
  put('location', log?.stackName);
  put('samplerId', log?.particleSamplerId);
  if (row && (!forced || (Number(row.dayIndex) || 0) === dayIndex)) { put('samplingStartTime', row.start); put('samplingEndTime', row.end); }
  if (day) {
    put('date', day.date);
    put('atmTemp', day.temp);
    put('atmPressure', day.pressure);
    put('weather', day.weather);
    put('weatherHumidity', day.humidity);
    put('weatherWindDir', day.windDir);
    put('weatherWindSpeed', day.windSpeed);
  }
  return { patch, rowKey, dayIndex };
};

// 같은 사업장·배출구(스택)의 기록부를 한 묶음으로 묶되, 날짜가 이어지는 것(1·2·3일차처럼 사이가 3일 이내)만 같은 측정 건으로 본다.
// 날짜가 그보다 떨어져 있으면 같은 스택이라도 별도 묶음. (기록부 종류별로는 최신 저장본 하나를 대표로 사용)
const CAMPAIGN_MAX_GAP_DAYS = 3;
const formatDateRange = (dates) => {
  const list = (dates || []).filter(Boolean);
  if (list.length === 0) return '-';
  if (list.length === 1) return dotDate(list[0]);
  return `${dotDate(list[0])} ~ ${dotDate(list[list.length - 1])} (${list.length}일)`;
};
const daysBetween = (a, b) => {
  const t1 = Date.parse(a);
  const t2 = Date.parse(b);
  if (!Number.isFinite(t1) || !Number.isFinite(t2)) return Infinity;
  return Math.abs(t2 - t1) / 86400000;
};
// 사업장·배출구 이름 비교용: 앞뒤·중간 공백과 대소문자 차이는 같은 곳으로 본다
const normalizeSiteName = (value) => String(value || '').trim().replace(/\s+/g, ' ').toLowerCase();
// 통합시료채취기록부 일차 칸 수
const SAMPLING_LOG_DAY_SLOTS = 4;
// 통합시료채취기록부 엑셀: 날짜별 시트 열 → 입력 시트('시료채취 작성') 열
// 통합시료채취기록부 채취유량(K) 수식에서 고른 샘플러의 Yd를 표(O6:T10)에서 찾는 부분 (양식 원본의 수식과 같다)
const SAMPLING_LOG_YD_LOOKUP = {
  particle: 'IFERROR(INDEX($Q$6:$Q$10,MATCH("#"&SUBSTITUTE($P$3,"입자샘플러",""),$O$6:$O$10,0)),1)',
  gas: 'IFERROR(INDEX($T$6:$T$10,MATCH("#"&SUBSTITUTE($R$3,"가스샘플러",""),$R$6:$R$10,0)),1)',
};
const DAY_SHEET_INPUT_COLUMNS = { B: 'D', C: 'E', D: 'G', E: 'H', F: 'I', G: 'J', H: 'K', I: 'L', J: 'M', K: 'N' };
// includeBlank: 사업장·배출구·날짜를 하나도 안 적은 기록도 "정보 없음" 묶음으로 보여 준다 (저장 목록용)
const groupSheetReportsForLog = (reports, resolveSheetId, sheetFilter = LOG_SOURCE_SHEETS, { includeBlank = false } = {}) => {
  const sites = new Map();
  (reports || []).forEach((report) => {
    const sheetId = resolveSheetId(report);
    if (sheetFilter && !sheetFilter.includes(sheetId)) return;
    const company = String(report?.company || '').trim();
    const location = String(report?.location || report?.stackName || '').trim();
    const date = String(report?.date || '').trim();
    if (!company && !location && !date && !includeBlank) return;
    const key = `${normalizeSiteName(company)}|${normalizeSiteName(location)}`;
    if (!sites.has(key)) sites.set(key, { company, location, items: [] });
    sites.get(key).items.push({ report, sheetId, date });
  });

  const groups = [];
  sites.forEach(({ company, location, items }) => {
    // 날짜순으로 늘어놓고, 사이가 CAMPAIGN_MAX_GAP_DAYS보다 벌어지면 새 묶음
    const dated = items.filter((it) => it.date).sort((x, y) => x.date.localeCompare(y.date));
    const undated = items.filter((it) => !it.date);
    const clusters = [];
    dated.forEach((it) => {
      const last = clusters[clusters.length - 1];
      const fitsLast = last
        && daysBetween(last.dates[last.dates.length - 1], it.date) <= CAMPAIGN_MAX_GAP_DAYS
        && (last.dates.includes(it.date) || last.dates.length < SAMPLING_LOG_DAY_SLOTS);
      if (fitsLast) {
        last.items.push(it);
        if (!last.dates.includes(it.date)) last.dates.push(it.date);
      } else {
        clusters.push({ items: [it], dates: [it.date] });
      }
    });
    if (undated.length > 0) clusters.push({ items: undated, dates: [] });
    clusters.forEach((cluster) => {
      const group = { key: `${company}|${location}|${cluster.dates[0] || 'nodate'}`, company, location, dates: cluster.dates, bySheet: {}, reports: [] };
      cluster.items.forEach(({ report, sheetId }) => {
        group.reports.push(report);
        const current = group.bySheet[sheetId];
        if (!current || String(report.savedAt || '') > String(current.savedAt || '')) group.bySheet[sheetId] = report;
      });
      group.date = group.dates[group.dates.length - 1] || '';
      group.dateLabel = formatDateRange(group.dates);
      group.reports.sort((x, y) => String(y.savedAt || '').localeCompare(String(x.savedAt || '')));
      groups.push(group);
    });
  });
  return groups.sort((x, y) => (y.date || '').localeCompare(x.date || '') || x.company.localeCompare(y.company));
};

// 양식에서 의뢰 칸(C열)이 윗행과 병합된 행: 15, 18, 33, 36, 37
// 양식에서 의뢰 칸(C열)이 윗행과 병합된 행: 18(암모니아), 33(비소), 36·37(알데히드). 황산화물·질소산화물(14·15)은 별개 종이라 추출 시 병합을 풀고 각각 O 표시
// 프로그램에서는 줄마다 따로 의뢰하므로(암모니아 1·2, 비소 입자·가스, 알데히드 1~3회차), 추출할 때 병합을 모두 풀고 줄마다 O 표시를 한다.
// 병합해 두면 알데히드-1만 의뢰해도 2·3회차 줄에 샘플러 번호가 찍혔다
// 비소(입자상·가스상)만은 한 번에 채취하는 한 물질이라 양식대로 병합해 두고 O를 하나만 적는다 → 의뢰 개수(COUNTA)에 1로 잡힌다
const SAMPLING_LOG_MERGED_CHECK_ROWS = new Set(SAMPLING_LOG_SUBSTANCES.filter((item) => item.sameAs).map((item) => item.row));
const SAMPLING_LOG_UNMERGE_ON_EXPORT = ['C14:C15', 'C17:C18', 'C35:C37'];
// sampler No. 칸이 샘플러 이름 칸을 읽는 줄: 입자 샘플러(P3), 가스 샘플러(R3)
const SAMPLING_LOG_SAMPLER_NAME_ROWS = { P: [13, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 41], R: [17, 18, 19, 20, 21, 22, 23, 35, 36, 37, 38, 39] };
// 두 종이 묶인 물질(알데히드)의 이름: 한 종만 의뢰하면 그 종의 이름으로, 둘 다이면 묶음 이름으로.
// 회차 번호(알데히드-1의 '-1')는 그대로 붙인다
const samplingLogSpeciesName = (sub, row) => {
  if (!Array.isArray(sub.options)) return sub.name;
  const picked = row && row.requested && Array.isArray(row.speciesSel) ? sub.options.filter((opt) => row.speciesSel.includes(opt)) : sub.options;
  if (picked.length !== 1) return sub.name;
  const suffix = (/(-\d+)$/.exec(sub.name) || [''])[0];
  return `${picked[0]}${suffix}`;
};

// 종 고르기 칸에 쓰는 짧은 이름 (물질명 칸이 길어지지 않게)
const SAMPLING_LOG_SPECIES_SHORT = { 포름알데하이드: '포름', 아세트알데하이드: '아세트' };
// 물질 표 그룹 (표시용): 입자상 / 가스상 / 현장측정 / VOCs·기타
const SAMPLING_LOG_GROUPS = [
  { id: 'particle', title: '입자상 물질', note: '여과지 포집 · 입자 샘플러', kinds: ['particle'], color: 'emerald' },
  { id: 'gas', title: '가스상 물질', note: '흡수액 포집 · 가스 샘플러', kinds: ['gas'], color: 'sky' },
  { id: 'field', title: '현장측정', note: '가스분석기 · 총탄화수소측정기', kinds: ['analyzer', 'thc'], color: 'slate' },
  { id: 'vocs', title: 'VOCs · 기타', note: '흡착관 · 음압상자', kinds: ['box', 'plain'], color: 'violet' },
];
const SAMPLING_LOG_KIND_BADGE = {
  particle: 'bg-emerald-100 text-emerald-800 border-emerald-200',
  gas: 'bg-sky-100 text-sky-800 border-sky-200',
  analyzer: 'bg-slate-100 text-slate-700 border-slate-200',
  thc: 'bg-slate-100 text-slate-700 border-slate-200',
  box: 'bg-violet-100 text-violet-800 border-violet-200',
  plain: 'bg-amber-100 text-amber-800 border-amber-200',
};
const SAMPLING_LOG_GROUP_HEADER = {
  emerald: 'bg-emerald-50 text-emerald-900 border-emerald-200',
  sky: 'bg-sky-50 text-sky-900 border-sky-200',
  slate: 'bg-slate-100 text-slate-800 border-slate-200',
  violet: 'bg-violet-50 text-violet-900 border-violet-200',
};
// 종(種) 단위: 같은 측정 건을 여러 행으로 적는 것(암모니아 흡수액 2종, 비소 입자상·가스상, 알데히드 3회차)은 한 종으로 센다.
// 알데히드는 포름·아세트 2종. 에틸렌옥사이드·프로필렌옥사이드는 각각 한 줄 → 전체 43종
const getSubstanceSpeciesKey = (sub) => sub.species || sub.name;
const getSubstanceSpeciesCount = (sub, row = null) => {
  if (!Array.isArray(sub.options)) return 1;
  if (row && Array.isArray(row.speciesSel)) return Math.max(1, row.speciesSel.length);
  return sub.options.length;
};
const countSpecies = (subs, log = null) => {
  const seen = new Set();
  let total = 0;
  subs.forEach((sub) => {
    const key = getSubstanceSpeciesKey(sub);
    if (seen.has(key)) return;
    seen.add(key);
    total += getSubstanceSpeciesCount(sub, log ? log.rows[String(sub.row)] : null);
  });
  return total;
};
const SAMPLING_LOG_SPECIES_TOTAL = countSpecies(SAMPLING_LOG_SUBSTANCES);
// 엑셀의 의뢰 개수 칸에 넣을 수식. 양식은 O 표시한 줄 수(COUNTA)를 세는데, 화면은 종(種) 수를 센다
// → 같은 종을 여러 줄로 적는 것(암모니아 흡수액 2종, 알데히드 3회차)은 한 번만 세고,
//   한 줄에 두 종이 묶인 것(알데히드: 포름·아세트)은 고른 종 수만큼 센다. 비소 가스상은 의뢰 칸이 병합이라 원래 세지 않는다
const buildSamplingLogCountFormula = (log) => {
  const groups = new Map();
  SAMPLING_LOG_SUBSTANCES.filter((sub) => !sub.sameAs).forEach((sub) => {
    const key = getSubstanceSpeciesKey(sub);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(sub);
  });
  const rows = SAMPLING_LOG_SUBSTANCES.map((sub) => sub.row);
  let formula = `COUNTA(C${Math.min(...rows)}:C${Math.max(...rows)})`;
  groups.forEach((subs) => {
    const range = `C${subs[0].row}:C${subs[subs.length - 1].row}`;
    if (subs.length > 1) formula += `-MAX(0,COUNTA(${range})-1)`;
    if (Array.isArray(subs[0].options)) {
      // 화면과 같은 규칙: 의뢰한 첫 줄에서 고른 종 수
      const first = subs.find((sub) => log.rows[String(sub.row)]?.requested) || subs[0];
      const picked = getSubstanceSpeciesCount(first, log.rows[String(first.row)]);
      if (picked > 1) formula += `+MIN(1,COUNTA(${range}))*${picked - 1}`;
    }
  });
  return formula;
};
// 일차(채취일)를 같이 쓰는 묶음: 한 줄의 일차를 바꾸면 묶음에서 의뢰 표시한 줄이 모두 같이 바뀐다.
// 중금속(구리~베릴륨), 암모니아(흡수액 2종), 알데하이드(1~3회차), VOCs(염화비닐~사염화탄소)
const SAMPLING_LOG_DAY_GROUPS = [
  [25, 26, 27, 28, 29, 30, 31],
  [17, 18],
  [35, 36, 37],
  [42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53],
];
const getSamplingLogDayGroup = (rowKey) => SAMPLING_LOG_DAY_GROUPS.find((group) => group.includes(Number(rowKey))) || null;
// 묶음 안에서 한 줄만 다른 일차로 둘 수 있는 줄: 중금속과 VOCs만.
// 암모니아(흡수액 2종)와 알데하이드(1~3회차)는 한 물질을 나눠 적은 줄이라 언제나 같은 일차다
const SAMPLING_LOG_DAY_ALONE_ROWS = new Set([25, 26, 27, 28, 29, 30, 31, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53]);
const canSamplingLogDayAlone = (rowKey) => SAMPLING_LOG_DAY_ALONE_ROWS.has(Number(rowKey));
const getSamplingLogRowsOfSpecies = (sub) => SAMPLING_LOG_SUBSTANCES.filter((item) => getSubstanceSpeciesKey(item) === getSubstanceSpeciesKey(sub));

// 한 시료(같은 백·같은 흡착관)에 함께 채취하는 줄: VOCs(염화비닐 ~ 사염화탄소).
// 의뢰 표시한 줄끼리는 시작·종료 시각과 가스미터 시작·종료값(→ 채취유량)이 같이 움직인다.
// '따로' 둔 줄(다른 날 따로 채취한 것)과 채취 기구가 다른 줄(흡착관 ↔ 음압상자)은 함께 움직이지 않는다
const SAMPLING_LOG_SHARED_SAMPLE_ROWS = [42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53];
const SAMPLING_LOG_SHARED_SAMPLE_FIELDS = ['start', 'end', 'meterStart', 'meterEnd'];
const getSamplingLogSharedSampleMates = (rows, rowKey) => {
  if (!SAMPLING_LOG_SHARED_SAMPLE_ROWS.includes(Number(rowKey))) return [];
  const me = rows?.[String(rowKey)];
  if (!me || me.dayAlone) return [];
  const collectorOf = (key) => {
    const sub = SAMPLING_LOG_SUBSTANCES.find((item) => String(item.row) === String(key));
    return rows[String(key)]?.collector || sub?.collectorDefault || (Array.isArray(sub?.collectors) ? sub.collectors[0] : '') || '';
  };
  const mine = collectorOf(rowKey);
  return SAMPLING_LOG_SHARED_SAMPLE_ROWS.map(String)
    .filter((key) => key !== String(rowKey) && rows[key]?.requested && !rows[key]?.dayAlone && collectorOf(key) === mine);
};
// 줄 하나를 함께 채취하는 줄(있으면 첫 줄)의 시각·가스미터 값에 맞춘다 (없으면 그대로)
const adoptSamplingLogSharedSample = (rows, rowKey) => {
  const mate = getSamplingLogSharedSampleMates(rows, rowKey)[0];
  if (!mate) return rows[String(rowKey)];
  return { ...rows[String(rowKey)], ...Object.fromEntries(SAMPLING_LOG_SHARED_SAMPLE_FIELDS.map((field) => [field, rows[mate][field]])) };
};

// 다른 줄과 한 번에 채취하는 줄(비소 가스상 → 비소 입자상): 일차·시각·가스미터 값·온도·압력이 늘 같다
const SAMPLING_LOG_LINKED_FIELDS = ['dayIndex', 'start', 'end', 'meterStart', 'meterEnd', 'temp', 'pressureH2O'];
const getSamplingLogLinkedRowKeys = (rowKey) => {
  const sub = SAMPLING_LOG_SUBSTANCES.find((item) => String(item.row) === String(rowKey));
  if (!sub) return [String(rowKey)];
  const leader = sub.sameAs || sub.row;
  return SAMPLING_LOG_SUBSTANCES.filter((item) => item.row === leader || item.sameAs === leader).map((item) => String(item.row));
};
// 묶인 줄의 값을 맞춘다: 대표 줄(입자상)에 적힌 값을 쓰고, 대표 줄이 비어 있으면 따라가는 줄의 값을 쓴다
const syncSamplingLogLinkedRows = (rows) => {
  const next = { ...rows };
  SAMPLING_LOG_SUBSTANCES.filter((item) => item.sameAs).forEach((item) => {
    const followerKey = String(item.row), leaderKey = String(item.sameAs);
    const leader = next[leaderKey], follower = next[followerKey];
    if (!leader || !follower) return;
    const leaderHas = SAMPLING_LOG_LINKED_FIELDS.some((field) => field !== 'dayIndex' && String(leader[field] ?? '').trim() !== '');
    const merged = {};
    SAMPLING_LOG_LINKED_FIELDS.forEach((field) => {
      if (field === 'dayIndex') { merged.dayIndex = leaderHas || !follower.requested ? leader.dayIndex : follower.dayIndex; return; }
      const a = String(leader[field] ?? ''), b = String(follower[field] ?? '');
      merged[field] = a.trim() !== '' ? a : b;
    });
    next[leaderKey] = { ...leader, ...merged };
    next[followerKey] = { ...follower, ...merged };
  });
  return next;
};

const getSamplingLogStats = (log) => {
  // 다른 줄과 한 번에 채취하는 줄(비소 가스상)은 따로 세지 않는다
  const requested = SAMPLING_LOG_SUBSTANCES.filter((sub) => !sub.sameAs && log.rows[String(sub.row)]?.requested);
  const filled = requested.filter((sub) => {
    const row = log.rows[String(sub.row)];
    return row && row.start && row.end;
  });
  return { requestedCount: countSpecies(requested, log), requestedRows: requested.length, filledCount: filled.length, speciesTotal: SAMPLING_LOG_SPECIES_TOTAL };
};

// 기본값을 새로 넣은 칸: 예전 임시본·저장본에 빈칸으로 남아 있으면 기본값으로 채운다 (직접 적은 값은 그대로)
//  - 목표 채취량: 카드뮴 ~ 베릴륨 (구리와 같은 1000)
//  - 소요(분): 알데히드·페놀·브롬·벤지딘(목표 ÷ 흡입속도), 벤조(a)피렌(4시간)
const SAMPLING_LOG_FILL_BLANK_DEFAULTS = { targetVolume: [26, 27, 28, 29, 30, 31], duration: [35, 36, 37, 38, 39, 41, 54], testPeriod: [36, 37, 54, 55, 56] };
// 바뀌기 전의 기본값 (목표 L = 소요 분): 하이드라진 10 → 20 (ES 01319.1e)·검사기간 3 → 7, 벤지딘 20 → 60 (ES 01518.1b)
const SAMPLING_LOG_OLD_DEFAULTS = { 23: { volume: ['10'], testPeriod: '3' }, 54: { volume: ['20'] } };
// 엑셀 양식에서 흡입속도·목표 칸이 윗줄(구리)과 병합된 줄: 병합된 칸에는 적지 않는다
const SAMPLING_LOG_MERGED_PLAN_ROWS = new Set([26, 27, 28, 29, 30]);

const createEmptySamplingLogRow = (substance) => ({
  requested: false,
  dayIndex: 0,
  // 일차를 같이 쓰는 묶음(중금속·암모니아·알데하이드·VOCs) 안에서 이 줄만 다른 일차로 둘지
  dayAlone: false,
  start: '', end: '', meterStart: '', meterEnd: '', temp: '', pressureH2O: '',
  suctionRate: substance.suctionRate || (Array.isArray(substance.collectors) ? getSamplingLogCollectorPlan(substance).suctionRate : ''),
  targetVolume: substance.targetVolume || (Array.isArray(substance.collectors) ? getSamplingLogCollectorPlan(substance).targetVolume : ''),
  duration: substance.duration || '',
  testPeriod: substance.testPeriod || '',
  // 한 행에 두 종이 묶인 경우(알데히드) 어느 종을 의뢰하는지
  speciesSel: Array.isArray(substance.options) ? [...substance.options] : undefined,
  // 채취 기구를 고르는 물질(이황화탄소·이황화메틸): 흡착관 / 테들러백
  collector: Array.isArray(substance.collectors) ? (substance.collectorDefault || substance.collectors[0]) : undefined,
});

const createEmptySamplingLog = () => ({
  company: '', industry: '', facility: '', stackName: '', siteAbbr: '',
  particleSamplerId: '', particleSamplerYd: '', gasSamplerId: '', gasSamplerYd: '',
  // Yd 칸을 직접 고쳤는지: true면 프리셋을 고쳐도 그대로 둔다
  particleSamplerYdManual: false, gasSamplerYdManual: false,
  days: Array.from({ length: 4 }, () => ({ date: '', weather: '', temp: '', humidity: '', pressure: '', windDir: '', windSpeed: '' })),
  // 일차별 시료채취자: [{ name, rank }] (양식 한 줄에 9명까지)
  staffByDay: Array.from({ length: 4 }, () => []),
  rows: Object.fromEntries(SAMPLING_LOG_SUBSTANCES.map((item) => [String(item.row), createEmptySamplingLogRow(item)])),
});
// 시료채취자 명단(직급·이름) 정리: 이름이 있는 사람만, 같은 이름은 한 번만
const SAMPLING_LOG_STAFF_MAX = 9;
const sanitizeStaffList = (value, max = 200) => {
  const seen = new Set();
  return (Array.isArray(value) ? value : []).map((item) => ({ name: String(item?.name ?? '').trim(), rank: String(item?.rank ?? '').trim() }))
    .filter((item) => item.name && !seen.has(item.name) && seen.add(item.name)).slice(0, max);
};
const SAMPLING_LOG_STAFF_STORAGE_KEY = 'dust-sampling.staff.v1';

const sanitizeSamplingLog = (value) => {
  const base = createEmptySamplingLog();
  if (!value || typeof value !== 'object') return base;
  const text = (v) => (v === undefined || v === null ? '' : String(v));
  const next = { ...base };
  ['company', 'industry', 'facility', 'stackName', 'siteAbbr', 'particleSamplerId', 'particleSamplerYd', 'gasSamplerId', 'gasSamplerYd']
    .forEach((key) => { next[key] = text(value[key]); });
  next.particleSamplerYdManual = value.particleSamplerYdManual === true;
  next.gasSamplerYdManual = value.gasSamplerYdManual === true;
  next.days = base.days.map((day, idx) => {
    const src = Array.isArray(value.days) ? value.days[idx] : null;
    if (!src || typeof src !== 'object') return day;
    return Object.fromEntries(Object.keys(day).map((key) => [key, text(src[key])]));
  });
  next.staffByDay = base.staffByDay.map((list, idx) => sanitizeStaffList(Array.isArray(value.staffByDay) ? value.staffByDay[idx] : [], SAMPLING_LOG_STAFF_MAX));
  // 예전 저장본에는 57행이 '옥사이드' 한 줄(두 종 중 고르기)이었다 → 고른 종에 따라 57행(에틸렌옥사이드)·58행(프로필렌옥사이드)으로 나눈다
  const srcRows = value.rows && typeof value.rows === 'object' ? value.rows : {};
  const legacyOxide = srcRows['57'] && srcRows['58'] === undefined ? srcRows['57'] : null;
  const legacyOxidePicked = (name) => !Array.isArray(legacyOxide?.speciesSel) || legacyOxide.speciesSel.includes(name);
  next.rows = Object.fromEntries(SAMPLING_LOG_SUBSTANCES.map((item) => {
    const key = String(item.row);
    let src = srcRows[key] || null;
    if (legacyOxide && (item.row === 57 || item.row === 58)) src = { ...legacyOxide, requested: Boolean(legacyOxide.requested) && legacyOxidePicked(item.name) };
    const row = createEmptySamplingLogRow(item);
    if (src && typeof src === 'object') {
      row.requested = Boolean(src.requested);
      const di = parseInt(src.dayIndex, 10);
      row.dayIndex = Number.isFinite(di) && di >= 0 && di < 4 ? di : 0;
      Object.keys(row).forEach((field) => {
        if (field === 'requested' || field === 'dayIndex' || field === 'dayAlone' || field === 'speciesSel' || field === 'collector') return;
        if (src[field] !== undefined) row[field] = text(src[field]);
      });
      Object.entries(SAMPLING_LOG_FILL_BLANK_DEFAULTS).forEach(([field, rowsToFill]) => {
        if (rowsToFill.includes(item.row) && !String(row[field] ?? '').trim()) row[field] = item[field] || '';
      });
      row.dayAlone = src.dayAlone === true && canSamplingLogDayAlone(item.row);
      // 비소(가스상)의 흡입속도에는 예전에 기본값 1이 들어 있었다 → 뺐으므로 예전 저장본의 1도 비운다
      if (item.row === 33 && row.suctionRate === '1') row.suctionRate = '';
      // 벤젠의 소요에는 예전에 기본값 15가 들어 있었다 (공정시험기준에 근거가 없어 뺐다) → 예전 저장본의 15도 비운다
      if (item.row === 43 && row.duration === '15') row.duration = '';
      // 기본값이 바뀐 줄(하이드라진·벤지딘): 아직 채취하지 않았으면 남아 있는 예전 기본값을 새 기본값으로. 직접 고친 값과 채취한 기록은 그대로 둔다
      const was = SAMPLING_LOG_OLD_DEFAULTS[item.row];
      if (was && !['start', 'end', 'meterStart', 'meterEnd'].some((field) => row[field].trim())) {
        if (was.volume.some((v) => row.targetVolume === v && row.duration === v)) { row.targetVolume = item.targetVolume; row.duration = item.duration; }
        if (row.testPeriod === was.testPeriod) row.testPeriod = item.testPeriod;
      }
      if (Array.isArray(item.collectors) && item.collectors.includes(src.collector)) row.collector = src.collector;
      // 이황화탄소의 기본 채취 기구가 흡착관에서 음압상자로 바뀌었다 → 의뢰하지 않은 줄에 남아 있는 예전 기본값은 새 기본값으로 (흡입속도·목표도 그 값으로)
      if (item.row === 24 && !row.requested && src.collector === '흡착관') {
        row.collector = item.collectorDefault;
        const plan = getSamplingLogCollectorPlan(item, row.collector);
        if (!row.suctionRate) row.suctionRate = plan.suctionRate;
        if (!row.targetVolume) row.targetVolume = plan.targetVolume;
      }
      if (Array.isArray(item.options) && Array.isArray(src.speciesSel)) {
        const picked = item.options.filter((opt) => src.speciesSel.includes(opt));
        row.speciesSel = picked.length > 0 ? picked : [...item.options];
      }
    }
    return [key, row];
  }));
  next.rows = syncSamplingLogLinkedRows(next.rows);
  // '따로' 표시가 생기기 전의 저장본: 묶음 안에서 일차가 다른 줄이 있으면, 다수와 다른 줄을 '따로'로 본다 (적어 둔 일차를 그대로 지킨다)
  SAMPLING_LOG_DAY_GROUPS.forEach((group) => {
    const keys = group.map(String);
    if (!canSamplingLogDayAlone(group[0])) return;
    if (keys.some((k) => srcRows[k] && srcRows[k].dayAlone !== undefined)) return;
    const requested = keys.filter((k) => next.rows[k]?.requested);
    if (requested.length < 2) return;
    const counts = new Map();
    requested.forEach((k) => counts.set(next.rows[k].dayIndex, (counts.get(next.rows[k].dayIndex) || 0) + 1));
    if (counts.size < 2) return;
    const main = [...counts.entries()].sort((x, y) => y[1] - x[1])[0][0];
    requested.forEach((k) => { if (next.rows[k].dayIndex !== main) next.rows[k] = { ...next.rows[k], dayAlone: true }; });
  });
  return next;
};

// 시료번호: 날짜(mmdd)-시설약자-굴뚝명-물질코드-접미어 (양식 D열 수식과 동일)
const buildSamplingLogSampleNo = (log, substance) => {
  const row = log.rows[String(substance.row)];
  if (!row || !row.requested) return '';
  const date = log.days[row.dayIndex]?.date || '';
  const dt = date ? new Date(date) : null;
  const mmdd = dt && !Number.isNaN(dt.getTime())
    ? `${String(dt.getMonth() + 1).padStart(2, '0')}${String(dt.getDate()).padStart(2, '0')}`
    : '';
  return [mmdd, log.siteAbbr, log.stackName, substance.code, substance.suffix || '1'].map((v) => String(v || '').trim()).join('-');
};

// 엑셀 양식에서 회색으로 칠해 둔 칸(적지 않는 칸)을 정하는 규칙 — 화면과 엑셀 추출이 같이 쓴다
//  - 가스미터 온도·압력(L·M열): 가스 샘플러(흡수액)로 채취하는 줄만 적는다
//  - 가스미터 시작·종료값, 흡입속도·목표(I·J·O·P열): 분석기로 현장측정하는 줄(analyzer·thc)은 적지 않는다
const samplingLogUsesGasMeter = (substance, row) => substance.kind === 'gas'
  || (Array.isArray(substance.collectors) && (row?.collector || substance.collectorDefault || substance.collectors[0]) === '흡수액');
const samplingLogUsesMeter = (substance) => ['particle', 'gas', 'box', 'plain'].includes(substance.kind);

// 시료채취기록부의 결과값(수분량·산소·등속흡인계수·먼지농도·유량) 최종값 자리수:
// 소수 둘째 자리까지 구해 그 아래는 버리고(TRUNC), 첫째 자리로 4사5입(ROUND)
//  - 먼지농도 ES 01301.1 8.1, 수분량 ES 01321.1~.5, 산소 ES 01314.1~.3: "소수점 둘째 자리까지 계산하고 첫째 자리로 표기"
//  - 유량(ES 01114 3.5)·등속흡인계수(ES 01301.1f 5.2.12)는 식만 있고 자리수 규정이 없다 → 총칙 1.6·2.14.2
//    (마지막 유효숫자 다음 단위까지 계산해 KS Q 5002 4사5입으로 기록). 표기 자리는 회사 양식의 결과 칸(소수 첫째 자리)
//  - 국립환경과학원 「2026년 정기 숙련도 시험 세부지침(전분야)」·「2026년 대기분야 수시 숙련도 시험 세부지침」
//    <붙임 4> 먼지측정 결과 보고서(산소·수분량·등속흡입계수·먼지농도·표준산소환산 농도·유량):
//    "측정결과 계산은 소수점 둘째 자리까지 계산하고 반올림하여 소수점 첫째 자리까지 표기한다" → 같은 자리수
//  - 배출가스 유속(m/s)·가스미터 채취량은 결과 보고 항목이 아니라 중간값이므로 맺지 않는다
const EXPORT_RESULT_DIGITS = { calc: 2, show: 1 };
// 채취유량·표준 채취량(L) 최종값 자리수: 총칙 2.14.2(마지막 유효숫자 다음 자리까지 계산해 4사5입)에 따라,
// 유효숫자는 시험기준이 정한 가스미터 읽는 단위로 본다
//  - 입자 샘플러(먼지·금속·수은·비소·벤조(a)피렌): "가스미터의 눈금을 0.1 L까지 읽어둔다"
//    (ES 01112 8.2.1.1, ES 01114 5.3.4.2, ES 01301.2) → 둘째 자리까지 구해 버리고 첫째 자리로 4사5입
//  - 그 밖(가스 샘플러·흡착관 등): "가스미터의 지시 값을 0.01 L까지 확인한다"
//    (ES 01113 3.3.1.3·3.3.1.4, 암모니아·불소·염화수소·황화수소·사이안화수소·페놀·브로민·폼알데하이드 등 각 시험기준)
//    → 셋째 자리까지 구해 버리고 둘째 자리로 4사5입
const SAMPLING_LOG_VOLUME_DIGITS_PARTICLE = { calc: 2, show: 1 };
const SAMPLING_LOG_VOLUME_DIGITS_OTHER = { calc: 3, show: 2 };
const samplingLogVolumeDigits = (substance) => (substance?.kind === 'particle' ? SAMPLING_LOG_VOLUME_DIGITS_PARTICLE : SAMPLING_LOG_VOLUME_DIGITS_OTHER);
// 채취유량(L): 입자/가스 샘플러는 (종료값-시작값)×Yd, 음압상자 등은 종료값-시작값
const calcSamplingLogVolume = (log, substance) => {
  const row = log.rows[String(substance.row)];
  if (!row) return NaN;
  const a = parseFloat(row.meterStart), b = parseFloat(row.meterEnd);
  if (!Number.isFinite(a) || !Number.isFinite(b)) return NaN;
  if (substance.kind === 'particle') {
    const yd = parseFloat(log.particleSamplerYd);
    return (b - a) * (Number.isFinite(yd) && yd > 0 ? yd : 1);
  }
  if (substance.kind === 'gas' || row.collector === '흡수액') {
    const yd = parseFloat(log.gasSamplerYd);
    return (b - a) * (Number.isFinite(yd) && yd > 0 ? yd : 1);
  }
  if (substance.kind === 'box' || substance.kind === 'plain') return b - a;
  return NaN;
};

const getSkyPhaseByHour = (date = new Date()) => {
  const hour = date.getHours();
  if (hour >= 6 && hour < 11) return 'morning';
  if (hour >= 11 && hour < 16) return 'day';
  if (hour >= 16 && hour < 19) return 'dusk';
  return 'night';
};

// 계절: 풍경에 나오는 동물이 계절마다 다르다 (봄 나비·개구리, 여름 개구리·잠자리, 가을 잠자리·기러기, 겨울 학). 오리·수달·너구리·오소리는 사철 나온다
const SKY_SEASON_OPTIONS = [
  { id: 'auto', label: '자동' },
  { id: 'spring', label: '봄' },
  { id: 'summer', label: '여름' },
  { id: 'autumn', label: '가을' },
  { id: 'winter', label: '겨울' },
];
const sanitizeSkySeason = (value) => (SKY_SEASON_OPTIONS.some((opt) => opt.id === value) ? value : 'auto');
const getSeasonByDate = (date = new Date()) => {
  const month = date.getMonth() + 1;
  if (month >= 3 && month <= 5) return 'spring';
  if (month >= 6 && month <= 8) return 'summer';
  if (month >= 9 && month <= 11) return 'autumn';
  return 'winter';
};

const seededNoise = (seed) => {
  const x = Math.sin(seed * 12.9898) * 43758.5453;
  return x - Math.floor(x);
};

const SKYLINE_STARS = Array.from({ length: 46 }, (_, idx) => ({
  id: `star-${idx}`,
  left: `${2 + ((idx * 17) % 96)}%`,
  top: `${4 + ((idx * 13) % 44)}%`,
  size: 1.2 + (idx % 4) * 0.55,
  duration: 2.4 + (idx % 5) * 0.65,
  delay: (idx % 7) * 0.35,
}));

// 느리게 흘러가는 구름 (top: 화면 상단 기준 %, scale: 크기, duration: 한 번 가로지르는 시간)
const SKYLINE_CLOUDS = [
  { id: 'cl-1', top: '6%', scale: 1.25, duration: 170, delay: -20, opacity: 0.95 },
  { id: 'cl-2', top: '14%', scale: 0.8, duration: 130, delay: -75, opacity: 0.8 },
  { id: 'cl-3', top: '22%', scale: 1.05, duration: 200, delay: -140, opacity: 0.9 },
  { id: 'cl-4', top: '10%', scale: 0.6, duration: 115, delay: -40, opacity: 0.7 },
  { id: 'cl-5', top: '30%', scale: 0.9, duration: 185, delay: -110, opacity: 0.75 },
  { id: 'cl-6', top: '18%', scale: 1.4, duration: 230, delay: -180, opacity: 0.85 },
  { id: 'cl-7', top: '26%', scale: 0.7, duration: 150, delay: -10, opacity: 0.65 },
];

const SKY_PREVIEW_OPTIONS = [
  { id: 'auto', label: '자동' },
  { id: 'morning', label: '아침' },
  { id: 'day', label: '낮' },
  { id: 'dusk', label: '노을' },
  { id: 'night', label: '밤' },
];
const sanitizeSkyPreviewMode = (value) => {
  const mode = String(value || '').trim();
  return SKY_PREVIEW_OPTIONS.some((opt) => opt.id === mode) ? mode : 'auto';
};

const MOBILE_LIGHT_MAX_WIDTH = 768;
const DEFAULT_MEASURE_TOTAL_MINUTES = 60;
const DEFAULT_MEASURE_ROW_COUNT = 12;
const DEFAULT_SLOT_MINUTES = DEFAULT_MEASURE_TOTAL_MINUTES / DEFAULT_MEASURE_ROW_COUNT;
const PITOT_BASE_CP = 0.84; // 피토계수 자동 선정 시 유속 가계산에 쓰는 기준계수
const TABLE_PLAN_MAX_POINTS = 5; // 반경당 측정점 최대 개수
const RECT_PLAN_MAX_POINTS = 20; // 사각 굴뚝의 측정점 최대 개수 (ES 01114 표 2)
// 측정점 표에 둘 지점 수: 원형은 반경당 측정점 수(1~5), 사각은 실제로 잴 점 수(측정공 수 × 측정공마다 잴 점, 최대 20)
const plannedPointCount = (sp) => {
  if (!sp) return 0;
  if (sp.rect) return Math.min(RECT_PLAN_MAX_POINTS, Math.max(1, Math.round(Number(sp.reduced) || Number(sp.total) || 1)));
  return Math.min(TABLE_PLAN_MAX_POINTS, Math.max(1, sp.perRadius));
};
// 값이 적힌 마지막 지점까지의 개수 (표를 다시 만들어도 적어 둔 지점은 지우지 않는다)
const filledPointCount = (points) => {
  let last = 0;
  (points || []).forEach((point, i) => { if (['tp', 'sp', 'dp', 'ts'].some((k) => String(point?.[k] ?? '').trim() !== '')) last = i + 1; });
  return Math.min(RECT_PLAN_MAX_POINTS, last);
};
// 측정점 번호: 직접 고쳐 적은 번호가 있으면 그것, 없으면 순서(1, 2, 3…)
const pointLabelOf = (point, index) => String(point?.label ?? '').trim() || String(index + 1);
// 사각 굴뚝의 k번째 지점이 몇 번 측정공의 몇 번째 점인지 (측정공 1번의 점들부터 차례로)
const rectPointLabel = (sp, index) => {
  if (!sp || !sp.rect || !(sp.keepDepth > 0) || index >= sp.keepDepth * sp.keepPorts) return '';
  return `측정공 ${Math.floor(index / sp.keepDepth) + 1} · ${(index % sp.keepDepth) + 1}번`;
};
// 지점 수별 권장 지점당 행 수: 지점이 적으면 촘촘히(1점 6행), 많으면 지점당 3행
const RECOMMENDED_ROWS_PER_POINT = { 1: 6, 2: 4, 3: 4, 4: 3, 5: 3 };
// 기록표의 줄 시각: 측정점을 옮긴 직후에는 촘촘히, 그 지점에서 흐름이 잡힌 뒤로는 띄엄띄엄. 지점마다 같은 시간을 쓴다.
//  - 벤조(a)피렌(PAHs 기록부): 채취 시간이 4시간 안팎으로 길다 → 5분 단위. 옮긴 뒤 10~15분은 5분마다
//    (ES 01525.1a 5.2.3 "5 분 단위로 흡입유량을 조사하여 등속흡입이 되도록"), 그 뒤는 한 시간에 다섯 줄쯤, 줄 사이 20분 이하
//  - 그 밖의 기록부(먼지·금속·수은·유량): 1분 단위. 지점 수별 권장 줄 수(RECOMMENDED_ROWS_PER_POINT)는 그대로 두고,
//    앞쪽 절반은 짧은 간격으로, 뒤쪽 절반은 그 두 배쯤 되는 간격으로 둔다
// 유량: 시료를 빨아들이는 것이 아니라 측정점마다 동압·온도를 한 번 읽으면 되므로 지점당 한 줄만 만든다. 채취 시간(분)도 없다
const TIMED_ROWS_BY_SHEET = { pahs: { step: 5, rowsPerHour: 5, maxGapMinutes: 20 }, flow: { step: 1, once: true } };
const TIMED_ROWS_DEFAULT = { step: 1, rowsPerPoint: RECOMMENDED_ROWS_PER_POINT };
// rest 분을 count 줄로 나눈다 (step 단위, 남는 시간은 뒤쪽 줄에 붙여 뒤로 갈수록 간격이 같거나 길다)
const splitRestIntoOffsets = (start, rest, count, step) => {
  const offsets = [];
  const base = Math.floor(rest / count / step) * step;
  const extra = Math.round((rest - base * count) / step);
  let t = start;
  for (let i = 0; i < count; i += 1) {
    t += base + (count - i <= extra ? step : 0);
    offsets.push(t);
  }
  return offsets;
};
const buildTimedRowSchedule = (pointCount, totalMinutes, rule) => {
  const { step } = rule;
  const points = Math.max(1, Math.floor(Number(pointCount) || 1));
  const offsets = [];
  let perPoint;
  let denseInterval;
  let denseCount;
  if (rule.once) {
    // 지점마다 한 번만 재는 기록부(유량): 지점당 한 줄, 시간은 적지 않는다
    return { total: totalMinutes, perPoint: 0, rows: Array.from({ length: points }, (_, k) => ({ time: null, point: k + 1 })), denseInterval: 0, denseCount: 1, rowsPerPoint: 1, untimed: true };
  }
  if (rule.rowsPerPoint) {
    // 지점당 줄 수가 정해진 기록부
    const rowsPerPoint = rule.rowsPerPoint[points] || 3;
    perPoint = Math.max(rowsPerPoint * step, Math.ceil(totalMinutes / (points * step) - 1e-9) * step);
    denseCount = Math.ceil(rowsPerPoint / 2);
    const lateCount = rowsPerPoint - denseCount;
    // 뒤쪽 간격이 앞쪽의 두 배쯤 되도록 앞쪽 간격을 정한다
    denseInterval = Math.max(step, Math.floor(perPoint / (denseCount + 2 * lateCount) / step) * step);
    if (lateCount === 0) denseInterval = perPoint / denseCount;
    for (let i = 1; i <= denseCount; i += 1) offsets.push(i * denseInterval);
    if (lateCount > 0) offsets.push(...splitRestIntoOffsets(denseCount * denseInterval, perPoint - denseCount * denseInterval, lateCount, step));
  } else {
    // 시간으로 줄 수를 정하는 기록부(벤조(a)피렌)
    const { rowsPerHour, maxGapMinutes } = rule;
    perPoint = Math.max(step, Math.ceil(totalMinutes / (points * step) - 1e-9) * step);
    denseInterval = step;
    denseCount = Math.min(perPoint / step, perPoint >= 60 ? 3 : 2);
    for (let i = 1; i <= denseCount; i += 1) offsets.push(i * step);
    const rest = perPoint - denseCount * step;
    if (rest > 0) {
      const target = Math.round((perPoint * rowsPerHour) / 60) - offsets.length;
      const count = Math.min(rest / step, Math.max(1, target, Math.ceil(rest / maxGapMinutes - 1e-9)));
      offsets.push(...splitRestIntoOffsets(denseCount * step, rest, count, step));
    }
  }
  const rows = [];
  for (let k = 0; k < points; k += 1) offsets.forEach((offset) => rows.push({ time: Math.round((k * perPoint + offset) * 100) / 100, point: k + 1 }));
  return { total: perPoint * points, perPoint, rows, denseInterval, denseCount, rowsPerPoint: offsets.length };
};

// ── 사전 수분량 측정 방법 ──
// 사전 수분량 측정방법. 엑셀 수분량!C5 선택번호는 이 목록의 순서(1·2·3)를 그대로 쓴다
// 사후 수분량(채취 후 임핀저 전후 무게)은 방법이 아니라 아래쪽 칸에 따로 적는다
// 이름·기구·기록 항목은 「대기오염공정시험기준」 ES 01321(배출가스 중 수분량)을 따른다
//  - 흡습관법 ES 01321.1 (시료채취장치 1형): 흡습관 2개에 입자상 무수염화칼슘, 채취 전후 무게 차가 흡습 수분의 질량 ma
//  - 임핀저법 ES 01321.2 (시료채취장치 2형): 임핀저 4개(1·2번 물 100 g, 3번 빈 것, 4번 실리카젤 200 g), 전후 총무게 차가 ma
// 계산식(두 방법 공통): Xw = (22.4/18·ma) ÷ [Vm × 273/(273+θm) × (Pa+Pm)/760 + 22.4/18·ma] × 100
const DH_TARGETS_STORAGE_KEY = 'dust-sampling.dh-targets.v1';
const DEFAULT_DH_TARGETS = { max: 50, standard: 25, stable: 10 };
const MOISTURE_METHODS = [
  {
    id: 'imp2', label: '흡습관법 (2구)', stages: 2, standard: 'ES 01321.1',
    items: ['흡습관 1', '흡습관 2'], unitTitle: '흡습관',
    guide: '흡습관(U자관) 2개에 입자상 무수염화칼슘을 넣고, 채취 전(ma1)·후(ma2) 무게 차를 흡습 수분의 질량 ma로 씁니다. 흡습된 수분이 0.1 g~1.0 g이 되도록 흡입합니다.',
    maRange: [0.1, 1.0],
  },
  {
    id: 'impinger', label: '임핀저법 (4구)', stages: 4, standard: 'ES 01321.2',
    items: ['임핀저 1 (물 100 g)', '임핀저 2 (물 100 g)', '임핀저 3 (빈 것)', '임핀저 4 (실리카젤 200 g)'], unitTitle: '임핀저',
    guide: '임핀저 4개 중 1·2번에 물 100 g씩, 4번에 실리카젤 200 g을 넣고, 채취 전(ma1)·후(ma2) 총무게 차를 흡습 수분의 질량 ma로 씁니다.',
  },
  { id: 'auto', label: '자동측정법', standard: 'ES 01321.3', guide: '수분량 자동측정기로 5회 측정한 값의 평균을 씁니다.' },
];
const isImpingerMoistureMethod = (method) => Boolean(method && method.stages);
const createEmptyPreImpinger = () => ({
  impingers: [1, 2, 3, 4].map((id) => ({ id, initial: '', final: '' })),
  meterStart: '', meterEnd: '', meterTemp: '', pressure: '', orifice: '',
  // 흡습관법은 가스 샘플러로 흡입한다: 그 샘플러의 보정계수, 습식 가스미터 여부
  gasSamplerId: '', yd: '', wetMeter: false,
});
// 사전 수분량 계산에 쓰는 가스미터 보정계수: 흡습관법은 가스 샘플러의 Yd(적어 둔 값), 임핀저법은 입자 샘플러의 Yd
const getPreMoistureYd = (method, data) => {
  const num = (v) => { const n = parseFloat(v); return Number.isFinite(n) && n > 0 ? n : NaN; };
  if (method && method.id === 'imp2') {
    const own = num(data?.preImpinger?.yd);
    return Number.isFinite(own) ? own : 1;
  }
  const main = num(data?.gasMeterFactor);
  return Number.isFinite(main) ? main : 1;
};
// θ(℃)에서 물의 포화수증기압(mmHg). 습식 가스미터를 쓸 때 빼 주는 값 (ES 01114.c 식 9의 Pv)
// 시료채취 시간(분) 목록을 누적 시간으로: 이미 누적(5,10,15…)이면 그대로, 구간(5,5,5…)이면 더해 간다.
// 값이 줄어들지 않고 마지막이 처음보다 크면 누적으로 본다 (엑셀 내보내기와 화면 계산이 같은 기준을 쓴다)
const isCumulativeMinutes = (values) => values.length >= 2 && values.every((v, i) => i === 0 || v >= values[i - 1]) && values[values.length - 1] > values[0];
const toCumulativeMinutes = (values) => {
  if (isCumulativeMinutes(values)) return values;
  let sum = 0;
  return values.map((v) => { sum = Math.round((sum + v) * 100) / 100; return sum; });
};
// 묶음(공유) 수식 바로잡기: 묶음의 대표 칸(수식 글이 든 칸)을 값으로 덮어쓰면, 같은 묶음의 나머지 칸이
// '대표 없는 수식'으로 남아 엑셀이 파일을 열 때 오류(복구)를 낸다. 덮어쓰기 전 XML에서 대표 수식을 읽어,
// 남은 칸마다 제 자리에 맞게 옮긴 수식을 직접 적어 준다
const shiftA1Formula = (formula, dRow, dCol) => {
  const colName = (n) => { let out = ''; let x = n; while (x > 0) { out = String.fromCharCode(65 + ((x - 1) % 26)) + out; x = Math.floor((x - 1) / 26); } return out; };
  const colNum = (name) => name.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  // 따옴표 안(글자·시트 이름)은 건드리지 않는다
  return formula.split(/("[^"]*"|'[^']*')/).map((part, i) => (i % 2 === 1 ? part
    : part.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (whole, cAbs, col, rAbs, row, offset, str) => {
      if (/[A-Za-z_.]/.test(str[offset - 1] || '')) return whole;
      const nextCol = cAbs ? col : colName(colNum(col) + dCol);
      const nextRow = rAbs ? row : String(Number(row) + dRow);
      return `${cAbs}${nextCol}${rAbs}${nextRow}`;
    }))).join('');
};
const repairOrphanSharedFormulas = (beforeXml, afterXml) => {
  const refOf = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return m ? { col: m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0), row: Number(m[2]) } : null; };
  const decode = (t) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const encode = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const mastersOf = (xml) => {
    const map = new Map();
    for (const m of xml.matchAll(/<c\b[^>]*\br="([A-Z]+\d+)"[^>]*>\s*<f\b([^>]*)>([^<]*)<\/f>/g)) {
      const si = /\bsi="(\d+)"/.exec(m[2]);
      if (/t="shared"/.test(m[2]) && si && m[3]) map.set(si[1], { ref: m[1], formula: decode(m[3]) });
    }
    return map;
  };
  const before = mastersOf(beforeXml); const after = mastersOf(afterXml);
  return afterXml.replace(/(<c\b[^>]*\br="([A-Z]+\d+)"[^>]*>\s*)<f\b([^>]*)\/>/g, (whole, head, ref, attrs) => {
    const si = /\bsi="(\d+)"/.exec(attrs);
    if (!/t="shared"/.test(attrs) || !si || after.has(si[1]) || !before.has(si[1])) return whole;
    const master = before.get(si[1]); const a = refOf(master.ref); const b = refOf(ref);
    if (!a || !b) return whole;
    return `${head}<f>${encode(shiftA1Formula(master.formula, b.row - a.row, b.col - a.col))}</f>`;
  });
};
const saturationVaporMmHg = (tempC) => (Number.isFinite(tempC) ? 4.5812 * Math.pow(10, (7.5 * tempC) / (237.3 + tempC)) : NaN);
const getPreMoisturePv = (method, data) => {
  if (!method || method.id !== 'imp2' || !data?.preImpinger?.wetMeter) return 0;
  const pv = saturationVaporMmHg(parseFloat(data.preImpinger.meterTemp));
  return Number.isFinite(pv) ? pv : 0;
};
// 실제로 측정값이 들어간 마지막 기록표 행 (표 자동 생성으로 미리 채워지는 채취점·시간은 측정값으로 보지 않음)
const METER_MEASURED_FIELDS = ['stackTemp', 'dp', 'sp', 'pressure', 'volume', 'tmIn', 'tmOut', 'vacuum', 'impingerTemp'];
const getLastMeasuredMeterIdx = (rows) => (rows || []).reduce((lastIdx, row, idx) => (
  idx > 0 && METER_MEASURED_FIELDS.some((field) => {
    const raw = row?.[field];
    return raw !== null && raw !== undefined && String(raw).trim() !== '';
  }) ? idx : lastIdx
), 0);

const isMobileViewportWidth = () => {
  if (typeof window === 'undefined') return false;
  return window.innerWidth <= MOBILE_LIGHT_MAX_WIDTH;
};

const makeSparseLayout = (items, step = 2) =>
  items.filter((_, idx) => idx % step === 0 || idx === items.length - 1);

const buildPointSlotSequence = (pointCount, slotCount = DEFAULT_MEASURE_ROW_COUNT) => {
  const safePointCount = Math.max(1, Math.floor(Number(pointCount) || 1));
  const safeSlotCount = Math.max(1, Math.floor(Number(slotCount) || 1));
  const baseCount = Math.floor(safeSlotCount / safePointCount);
  const counts = Array.from({ length: safePointCount }, () => baseCount);
  let remainder = safeSlotCount - (baseCount * safePointCount);

  let left = 0;
  let right = safePointCount - 1;
  let applyFromStart = true;
  while (remainder > 0) {
    if (left > right) {
      left = 0;
      right = safePointCount - 1;
    }
    if (left === right) {
      counts[left] += 1;
      remainder -= 1;
      continue;
    }
    if (applyFromStart) {
      counts[left] += 1;
      left += 1;
    } else {
      counts[right] += 1;
      right -= 1;
    }
    applyFromStart = !applyFromStart;
    remainder -= 1;
  }

  const sequence = [];
  counts.forEach((count, idx) => {
    for (let i = 0; i < count; i += 1) {
      sequence.push(String(idx + 1));
    }
  });
  return sequence.slice(0, safeSlotCount);
};

// 시각표(줄마다 누적 분과 채취점)대로 기록표 줄을 만든다
const createGasMeterRowsBySchedule = (schedule, labels = []) => {
  const blank = { stackTemp: '', dp: '', sp: '', pressure: '', volume: '', tmIn: '', tmOut: '', vacuum: '', impingerTemp: '' };
  return [
    { id: 0, pointNum: '시작', time: schedule.some((row) => row.time === null) ? '' : '0', ...blank },
    ...schedule.map((row, idx) => ({ id: idx + 1, pointNum: String(labels[row.point - 1] || row.point), time: row.time === null ? '' : String(row.time), ...blank })),
  ];
};
const createGasMeterRowsByPoints = (pointCount, slotCount = DEFAULT_MEASURE_ROW_COUNT, slotMinutes = DEFAULT_SLOT_MINUTES, totalMinutes = null) => {
  const sequence = buildPointSlotSequence(pointCount, slotCount);
  const safeSlot = Number.isFinite(slotMinutes) && slotMinutes > 0 ? slotMinutes : DEFAULT_SLOT_MINUTES;
  const safeTotal = Number.isFinite(totalMinutes) && totalMinutes > 0 ? totalMinutes : safeSlot * sequence.length;
  // 시간 열은 누적 분(5, 10, 15 …). 마지막 행은 총 채취시간으로 맞춤
  const minutesForRow = (idx) => {
    const cumulative = Math.round(safeSlot * (idx + 1) * 100) / 100;
    if (idx >= sequence.length - 1) return Math.round(safeTotal * 100) / 100;
    return Math.min(cumulative, safeTotal);
  };
  const rows = [{
    id: 0,
    pointNum: '시작',
    time: '0',
    stackTemp: '',
    dp: '',
    sp: '',
    pressure: '',
    volume: '',
    tmIn: '',
    tmOut: '',
    vacuum: '',
    impingerTemp: '',
  }];

  sequence.forEach((pointNum, idx) => {
    rows.push({
      id: idx + 1,
      pointNum,
      time: String(minutesForRow(idx)),
      stackTemp: '',
      dp: '',
      sp: '',
      pressure: '',
      volume: '',
      tmIn: '',
      tmOut: '',
      vacuum: '',
      impingerTemp: '',
    });
  });

  return rows;
};

const normalizeGasMeterRows = (rows, fallbackPointCount = 5) => {
  const sourceRows = Array.isArray(rows)
    ? rows.filter((row) => row && typeof row === 'object')
    : [];

  const safeRows = sourceRows.length > 0
    ? sourceRows
    : createGasMeterRowsByPoints(Math.max(1, Number(fallbackPointCount) || 1));

  const normalizedRows = safeRows.map((row, idx) => ({
    id: idx,
    pointNum: idx === 0
      ? '시작'
      : (row.pointNum === undefined || row.pointNum === null ? '' : String(row.pointNum)),
    time: idx === 0
      ? '0'
      : (row.time === undefined || row.time === null ? '' : String(row.time)),
    stackTemp: row.stackTemp === undefined || row.stackTemp === null ? '' : String(row.stackTemp),
    dp: row.dp === undefined || row.dp === null ? '' : String(row.dp),
    sp: row.sp === undefined || row.sp === null ? '' : String(row.sp),
    pressure: row.pressure === undefined || row.pressure === null ? '' : String(row.pressure),
    volume: row.volume === undefined || row.volume === null ? '' : String(row.volume),
    tmIn: row.tmIn === undefined || row.tmIn === null ? '' : String(row.tmIn),
    tmOut: row.tmOut === undefined || row.tmOut === null ? '' : String(row.tmOut),
    vacuum: row.vacuum === undefined || row.vacuum === null ? '' : String(row.vacuum),
    impingerTemp: row.impingerTemp === undefined || row.impingerTemp === null ? '' : String(row.impingerTemp),
  }));

  if (normalizedRows.length === 1) {
    normalizedRows.push({
      id: 1,
      pointNum: '',
      time: String(DEFAULT_SLOT_MINUTES),
      stackTemp: '',
      dp: '',
      sp: '',
      pressure: '',
      volume: '',
      tmIn: '',
      tmOut: '',
      vacuum: '',
      impingerTemp: '',
    });
  }

  return normalizedRows;
};

const SKYLINE_FLYER_CSS = `
/* 긴 표의 가로 스크롤 막대: 표 아래쪽이 화면 밖일 때 화면 아래에 붙어 따라다닌다 */
.sp-sticky-scroll-x { position: sticky; bottom: 0; z-index: 20; min-height: 18px; overflow-x: scroll; overflow-y: hidden; background: rgba(255, 255, 255, 0.96); border-top: 1px solid #cbd5e1; border-radius: 0 0 8px 8px; }
/* 가로로 긴 표: 왼쪽 두 칸은 옆으로 밀어도 제자리에 남는다. 칸 테두리는 같이 밀려 나가므로 안쪽 그림자로 다시 긋는다 */
.sp-pin-table .sp-pin-0, .sp-pin-table .sp-pin-1 { position: sticky; z-index: 5; }
/* 고정한 칸은 속이 비치면 안 된다: 화면 양식이 연한 바탕색들을 투명하게 바꾸므로 종이색으로 못 박는다 */
.sp-pin-table .sp-pin-0, .sp-pin-table .sp-pin-1 { background-color: var(--ds-paper, #ffffff) !important; }
.sp-pin-table .sp-pin-0 { left: 0; width: var(--sp-pin-w, 40px); min-width: var(--sp-pin-w, 40px); max-width: var(--sp-pin-w, 40px); box-shadow: inset -1px 0 0 #e2e8f0, inset 0 -1px 0 #e2e8f0; }
.sp-pin-table .sp-pin-1 { left: var(--sp-pin-w, 40px); box-shadow: inset -1px 0 0 #94a3b8, inset 0 -1px 0 #e2e8f0, 4px 0 6px -4px rgba(15, 23, 42, 0.45); }
.sp-pin-table thead .sp-pin-0, .sp-pin-table thead .sp-pin-1 { z-index: 6; }
/* 표준 채취량이 목표에 닿았는지 알리는 줄 */
.sp-volume-note { display: flex; flex-wrap: wrap; align-items: baseline; gap: 4px 10px; padding: 8px 12px; border-radius: 8px; border: 1px solid; font-size: 12px; line-height: 1.4; }
.sp-volume-note strong { font-weight: 800; white-space: nowrap; }
.sp-volume-note[data-state="ok"] { background-color: #ecfdf5 !important; border-color: #6ee7b7; color: #065f46; }
.sp-volume-note[data-state="short"] { background-color: #fef2f2 !important; border-color: #fca5a5; color: #991b1b; }
/* 통합시료채취기록부: 채취 기구(흡착관·음압상자·흡수액) 고르는 칸 — 누르는 칸인 줄 알아보게 테두리 있는 단추 모양으로 */
html body .ds-page .sp-log-table select[title="채취 기구"] { width: 78px !important; min-width: 78px !important; max-width: 78px !important; height: auto !important; min-height: 0 !important; padding: 1px 4px !important; border: 1.5px solid #475569 !important; border-radius: 6px !important; background-color: #ffffff !important; color: #0f172a; font-size: 11px !important; font-weight: 800 !important; line-height: 1.2 !important; box-shadow: 0 1px 0 rgba(15, 23, 42, 0.12) !important; cursor: pointer; }
html body .ds-page .sp-log-table select[title="채취 기구"]:disabled { border-color: #cbd5e1 !important; color: #94a3b8; box-shadow: none !important; cursor: not-allowed; }
/* 통합시료채취기록부: 줄의 시각 입력 표시 — 미입력은 주황 점, 완료는 초록 동그라미에 ✓.
   (예전의 초록 점 'bg-emerald-500'은 옅은 배경색 규칙 [class*="bg-emerald-50"]에 걸려 거의 흰색으로 그려져, 완료하면 표시가 사라진 것처럼 보였다) */
.sp-done-mark { display: inline-flex; flex: none; align-items: center; justify-content: center; width: 8px; height: 8px; border-radius: 9999px; background-color: #f59e0b !important; }
.sp-done-mark[data-done="1"] { width: 14px; height: 14px; background-color: #059669 !important; color: #ffffff; font-size: 10px; font-weight: 900; line-height: 1; }
/* 통합시료채취기록부 표: 물질 줄의 높이를 모두 같게 (이름 칸은 두 줄까지) */
.ds-page .sp-log-table tbody tr.sp-log-row { height: 46px; }
.ds-page .sp-log-table tbody tr.sp-log-row > td { padding-top: 2px !important; padding-bottom: 2px !important; }
.sp-log-name { display: flex; flex-direction: column; justify-content: center; gap: 2px; width: 128px; }
.sp-log-name label { gap: 2px !important; }
.sp-log-name label input[type="checkbox"] { width: 12px !important; height: 12px !important; }
.ds-page .sp-log-table tbody td.sp-log-no { font-size: 9.5px; letter-spacing: -0.3px; }
html body .ds-page .sp-log-table tbody tr.sp-log-row td select.sp-day { min-width: 58px !important; padding-left: 1px !important; padding-right: 0 !important; font-size: 12px !important; text-align: left; text-align-last: left; }
.ds-page .sp-log-table thead th { padding-left: 1px !important; padding-right: 1px !important; letter-spacing: -0.3px; }
.ds-page .sp-log-table thead th.sp-pin-1 { padding-left: 6px !important; }
.sp-log-name-line { display: flex; flex-wrap: nowrap; align-items: center; gap: 3px; min-height: 16px; white-space: nowrap; line-height: 1.2; letter-spacing: -0.2px; }
.sp-log-name-line > .text-\\[10px\\] { font-size: 9.5px; }
html body .ds-page .sp-log-table tbody tr.sp-log-row td input:not([type="checkbox"]), html body .ds-page .sp-log-table tbody tr.sp-log-row td select:not([title="채취 기구"]) { padding-top: 4px !important; padding-bottom: 4px !important; }
/* 흡입속도·목표·소요·검사기간: '입자상 동일'·'현장측정' 같은 글자가 잘리지 않게 작은 글자로 */
html body .ds-page .sp-log-table input.sp-plan { font-size: 11px !important; padding-left: 1px !important; padding-right: 1px !important; letter-spacing: -0.2px; }
/* 의뢰하지 않은 줄의 값은 옅고 가늘게 (의뢰한 줄보다 눈에 띄지 않게) */
html body .ds-page .sp-log-table tbody td > input:disabled:not([type="checkbox"]) { font-weight: 400 !important; color: #a3a8a5 !important; }
/* 통합시료채취기록부: 엑셀 양식에서 회색으로 칠해 둔 칸(적지 않아도 되는 칸)은 화면에서도 회색 */
.sp-log-table td.sp-skip { background-color: #d4d4d4 !important; }
.sp-pin-table .sp-pin-group { position: sticky; left: 8px; width: max-content; max-width: 100%; }
.ds-page .sp-log-table thead th { white-space: normal; line-height: 1.25; }
/* 칸 안쪽 여백과 '지금'·'따로' 단추를 작게: 기본 창 크기에서 표가 한 화면에 들어오게 */
.ds-page .sp-log-table tbody td { padding-left: 2px !important; padding-right: 2px !important; }
.ds-page .sp-log-table tbody td.sp-pin-1 { padding-left: 4px !important; }
.ds-page .sp-log-table button.sp-now, .ds-page .sp-log-table button.sp-alone { padding: 3px 5px !important; font-size: 10px !important; min-width: 0 !important; }
/* 시각 칸의 시계 그림은 숨긴다 (칸을 좁히려고. 시각은 직접 치거나 '지금'으로 넣는다) */
.sp-log-table input.sp-time::-webkit-calendar-picker-indicator { display: block; margin: 0 0 0 1px; padding: 0; width: 14px; height: 14px; cursor: pointer; opacity: 0.85; }
.sp-log-table input.sp-time:disabled::-webkit-calendar-picker-indicator { display: none; }
.sp-log-table thead .sp-th-unit { display: block; font-size: 9.5px; font-weight: 500; opacity: 0.75; }
/* 막대가 어느 컴퓨터에서나 또렷이 보이게 직접 그린다 (스크롤 막대를 숨기는 환경에서도 보인다) */
.sp-sticky-scroll-x::-webkit-scrollbar { height: 16px; }
.sp-sticky-scroll-x::-webkit-scrollbar-track { background: #e2e8f0; }
.sp-sticky-scroll-x::-webkit-scrollbar-thumb { background: #64748b; border-radius: 8px; border: 3px solid #e2e8f0; }
.sp-sticky-scroll-x::-webkit-scrollbar-thumb:hover { background: #475569; }
@media (pointer: coarse) { .sp-sticky-scroll-x { display: none !important; } }
@keyframes skylineTwinkle {
  0%, 100% { opacity: 0.35; }
  50% { opacity: 0.9; }
}
.skyline-star {
  position: absolute;
  border-radius: 9999px;
  background: #e9dfc6;
  animation: skylineTwinkle var(--twinkle-duration, 3.2s) ease-in-out infinite;
  animation-delay: var(--twinkle-delay, 0s);
}
/* 해·달: 번짐 없는 납작한 색면 (판화의 한 판) */
.skyline-moon {
  position: absolute;
  left: 10%;
  top: 9%;
  width: clamp(44px, 5vw, 66px);
  height: clamp(44px, 5vw, 66px);
  border-radius: 9999px;
  background: #e9dfc6;
  -webkit-mask: radial-gradient(circle at 68% 40%, transparent 50%, #000 51%);
  mask: radial-gradient(circle at 68% 40%, transparent 50%, #000 51%);
  transform: rotate(-20deg);
}
.skyline-moon-halo { display: none; }
.skyline-sun {
  position: absolute;
  left: 9%;
  top: 9%;
  width: clamp(56px, 6.5vw, 86px);
  height: clamp(56px, 6.5vw, 86px);
  border-radius: 9999px;
  background: #f7f1df;
}
.skyline-sunrise-mountain, .skyline-sunrise-mountain-sheet {
  position: absolute;
  left: 64%;
  top: 44%;
  width: clamp(130px, 17vw, 250px);
  height: clamp(130px, 17vw, 250px);
  border-radius: 9999px;
  background: #d9603b;
}
.skyline-sunrise-mountain-sheet {
  top: 62%;
  width: clamp(90px, 11vw, 160px);
  height: clamp(90px, 11vw, 160px);
}
/* 구름: 밑이 평평하고 위가 올록볼록한 납작한 구름 (연기와 같은 판화 모양, 색은 하늘에 가깝게 옅게) */
@keyframes skylineCloudDrift {
  from { transform: translateX(-30vw) scale(var(--cloud-scale, 1)); }
  to { transform: translateX(125vw) scale(var(--cloud-scale, 1)); }
}
.skyline-cloud {
  position: absolute;
  left: 0;
  width: 200px;
  height: 56px;
  transform-origin: left center;
  animation: skylineCloudDrift calc(var(--cloud-duration, 160s) * 2) linear infinite;
  animation-delay: var(--cloud-delay, 0s);
  will-change: transform;
}
.skyline-cloud svg { display: block; width: 100%; height: 100%; overflow: visible; }
/* 종이 결: 화면 전체에 깔리는 고운 알갱이 */
.skyline-grain {
  position: absolute;
  inset: 0;
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='240' height='240'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='.8' numOctaves='2' stitchTiles='stitch'/%3E%3CfeColorMatrix values='0 0 0 0 .1 0 0 0 0 .1 0 0 0 0 .1 0 0 0 .7 -.2'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)'/%3E%3C/svg%3E");
  opacity: var(--grain-opacity, 0.5);
  mix-blend-mode: multiply;
}
@keyframes skylinePlume {
  from { transform: skewX(2deg); }
  to { transform: skewX(-7deg); }
}
/* 플레어 불꽃: 밑동은 붙인 채 길어졌다 짧아졌다 좌우로 일렁인다 */
@keyframes skylineFlare {
  0%, 100% { transform: scale(1, 1) skewX(0deg); }
  14% { transform: scale(0.88, 1.28) skewX(-7deg); }
  30% { transform: scale(1.1, 0.86) skewX(5deg); }
  46% { transform: scale(0.92, 1.4) skewX(-3deg); }
  62% { transform: scale(1.06, 0.95) skewX(8deg); }
  80% { transform: scale(0.9, 1.2) skewX(-5deg); }
}
.skyline-flare { animation: skylineFlare 1.7s ease-in-out infinite; }
.skyline-flare-core { animation: skylineFlare 1.1s ease-in-out infinite reverse; }
.skyline-plume {
  animation: skylinePlume var(--plume-duration, 16s) ease-in-out infinite alternate;
  animation-delay: var(--plume-delay, 0s);
}
@keyframes skylineBeacon {
  0%, 45% { opacity: 1; }
  55%, 100% { opacity: 0.15; }
}
.skyline-beacon {
  animation: skylineBeacon 2.8s linear infinite;
  animation-delay: var(--beacon-delay, 0s);
}
/* 학: 세 마리가 줄지어 하늘을 오른쪽에서 왼쪽으로 가로지른다. 한 번 지나가면 한동안 쉰다 */
@keyframes skylineCraneFly {
  0% { transform: translate(112vw, 7vh); }
  15% { transform: translate(74vw, 0.6vh); }
  62%, 100% { transform: translate(-45vw, -0.6vh); }
}
@keyframes skylineCraneFlap {
  from { transform: scaleY(1); }
  to { transform: scaleY(-0.78); }
}
@keyframes skylineCraneBob {
  from { transform: translateY(-2%); }
  to { transform: translateY(3%); }
}
.skyline-cranes {
  position: absolute;
  left: 0;
  top: 0.6%;
  width: clamp(170px, 19vw, 280px);
  aspect-ratio: 3.4;
  animation: skylineCraneFly 64s linear infinite;
  animation-delay: -8s;
  will-change: transform;
}
.skyline-crane { position: absolute; animation: skylineCraneBob 0.5s ease-in-out infinite alternate; animation-delay: var(--crane-delay, 0s); }
.skyline-crane svg { display: block; width: 100%; height: auto; overflow: visible; }
.skyline-crane-wing { transform-origin: 60px 31px; animation: skylineCraneFlap 0.5s ease-in-out infinite alternate; animation-delay: var(--crane-delay, 0s); }
/* 기러기: 일곱 마리가 ㅅ자로 하늘을 왼쪽에서 오른쪽으로 건넌다 */
@keyframes skylineGeeseFly {
  0% { transform: translate(-32vw, 5vh); }
  22% { transform: translate(12vw, 0.8vh); }
  62%, 100% { transform: translate(118vw, -0.6vh); }
}
.skyline-geese {
  position: absolute;
  left: 0;
  top: 2.2%;
  width: clamp(170px, 18vw, 270px);
  aspect-ratio: 3.4;
  animation: skylineGeeseFly 76s linear infinite;
  animation-delay: -9s;
  will-change: transform;
}
/* 나비: 둘레를 맴도는 길 + 날갯짓 */
@keyframes skylineFlutter {
  0%, 100% { transform: translate(0, 0); }
  14% { transform: translate(26px, -22px) rotate(8deg); }
  30% { transform: translate(56px, -5px) rotate(-6deg); }
  46% { transform: translate(36px, -42px) rotate(10deg); }
  62% { transform: translate(-8px, -26px) rotate(-8deg); }
  80% { transform: translate(-34px, -7px) rotate(5deg); }
}
@keyframes skylineWingbeat {
  from { transform: scaleX(1); }
  to { transform: scaleX(0.16); }
}
.skyline-flutter { animation: skylineFlutter var(--flutter-duration, 12s) ease-in-out infinite; animation-delay: var(--flutter-delay, 0s); }
.skyline-wingbeat { transform-box: fill-box; transform-origin: 50% 50%; animation: skylineWingbeat var(--beat, 0.28s) ease-in-out infinite alternate; }
/* 잠자리: 한자리에 떠 있다가 휙 옮겨 간다 + 날개 떨림 */
@keyframes skylineDart {
  0%, 17% { transform: translate(0, 0); }
  21%, 38% { transform: translate(84px, -18px); }
  42%, 60% { transform: translate(34px, -50px); }
  64%, 82% { transform: translate(-56px, -14px); }
  86%, 100% { transform: translate(0, 0); }
}
@keyframes skylineShimmer {
  from { opacity: 0.9; }
  to { opacity: 0.45; }
}
.skyline-dart { animation: skylineDart var(--dart-duration, 14s) ease-in-out infinite; animation-delay: var(--dart-delay, 0s); }
.skyline-shimmer { animation: skylineShimmer 0.09s linear infinite alternate; }
/* 너구리·오소리 걸음: 발을 앞에 디디고 땅을 밀며 뒤로 보낸 뒤, 들어 올려 다시 앞으로. 대각선 짝끼리 같이 나가고 몸이 살짝 들썩인다 */
@keyframes skylineTrot {
  0% { transform: translateY(0) rotate(-20deg); }
  55% { transform: translateY(0) rotate(20deg); }
  78% { transform: translateY(-2.6px) rotate(3deg); }
  100% { transform: translateY(0) rotate(-20deg); }
}
@keyframes skylineTrotBob {
  from { transform: translateY(0.3px) rotate(-0.9deg); }
  to { transform: translateY(-1.7px) rotate(0.9deg); }
}
/* 걸으면서 고개를 끄덕이고, 꼬리를 살랑거리고, 가끔 눈을 깜박인다 */
@keyframes skylineHeadNod {
  from { transform: rotate(-2.6deg); }
  to { transform: rotate(3.4deg); }
}
@keyframes skylineTailWag {
  0%, 100% { transform: rotate(-7deg); }
  50% { transform: rotate(9deg); }
}
@keyframes skylineBlink {
  0%, 93%, 100% { transform: scaleY(1); }
  96% { transform: scaleY(0.12); }
}
.skyline-head { transform-box: fill-box; transform-origin: 18% 100%; animation: skylineHeadNod calc(var(--trot, 0.6s) / 2) ease-in-out infinite alternate; }
.skyline-tail { transform-box: fill-box; transform-origin: 100% 62%; animation: skylineTailWag 1.5s ease-in-out infinite; }
.skyline-tail.is-low { transform-origin: 100% 18%; animation-duration: 0.9s; }
.skyline-blink { transform-box: fill-box; transform-origin: 50% 50%; animation: skylineBlink 4.6s linear infinite; }
.skyline-trot-a, .skyline-trot-b { transform-box: fill-box; transform-origin: 50% 0%; animation: skylineTrot var(--trot, 0.6s) linear infinite; }
.skyline-trot-b { animation-delay: calc(var(--trot, 0.6s) * -0.5); }
.skyline-trot-bob { transform-box: fill-box; transform-origin: 50% 100%; animation: skylineTrotBob calc(var(--trot, 0.6s) / 2) ease-in-out infinite alternate; }
/* 개구리 울음: 턱 밑 울음주머니가 세 번 부풀었다 꺼진다 */
@keyframes skylineFrogCroak {
  0%, 16%, 25%, 34%, 43%, 100% { transform: scale(0); }
  20.5%, 29.5%, 38.5% { transform: scale(1); }
}
.skyline-frog-sac {
  transform: scale(0);
  animation: skylineFrogCroak var(--frog-duration, 9s) ease-in-out infinite;
  animation-delay: var(--frog-delay, 0s);
}
.skyline-svg {
  position: absolute;
  left: 0;
  right: 0;
  bottom: 0;
  width: 100%;
  height: 100%;
  display: block;
  overflow: visible;
}
@media (prefers-reduced-motion: reduce) {
  .skyline-star, .skyline-cloud, .skyline-plume, .skyline-beacon, .skyline-flare, .skyline-flare-core, .skyline-frog-sac, .skyline-crane, .skyline-crane-wing, .skyline-flutter, .skyline-wingbeat, .skyline-dart, .skyline-shimmer, .skyline-head, .skyline-tail, .skyline-blink, .skyline-trot-a, .skyline-trot-b, .skyline-trot-bob { animation: none; }
  .skyline-geese { animation: none; transform: translate(60vw, 1vh); }
  .skyline-cranes { animation: none; transform: translate(72vw, 1vh); }
}
/* ── 첫 화면의 패널·버튼·카드: 흰 면을 부드럽게. 둥근 모서리, 가는 테두리, 낮게 깔리는 그림자 ── */
.sp-menu, .sp-modal { --sp-paper: #ffffff; --sp-paper-2: #f3f4f3; --sp-ink: #2a3944; --sp-soft: #66747c; --sp-line: rgba(42, 57, 68, 0.22); --sp-shadow: 0 1px 0 rgba(42, 57, 68, 0.1), 0 10px 24px -14px rgba(20, 28, 34, 0.55); }
.sp-modal { --sp-accent: #c4523a; }
.sp-panel {
  background: var(--sp-paper);
  border: 1px solid var(--sp-line);
  border-radius: 16px;
  box-shadow: var(--sp-shadow);
  color: var(--sp-ink);
}
.sp-kicker { font-size: 0.74rem; font-weight: 600; color: var(--sp-soft); }
.sp-title { font-weight: 800; color: var(--sp-ink); letter-spacing: -0.01em; }
.sp-btn {
  display: inline-flex; align-items: center; justify-content: center;
  padding: 0.45rem 0.95rem;
  border: 1px solid var(--sp-line); border-radius: 999px;
  background: var(--sp-paper); color: var(--sp-ink);
  font-size: 0.76rem; font-weight: 700; line-height: 1.2; white-space: nowrap;
  transition: background-color 0.15s ease, border-color 0.15s ease, transform 0.15s ease;
}
.sp-btn:hover { background: var(--sp-paper-2); border-color: rgba(42, 57, 68, 0.4); }
.sp-btn:active { transform: scale(0.97); }
.sp-btn-fill { background: var(--sp-ink); color: var(--sp-paper); border-color: var(--sp-ink); }
.sp-btn-fill:hover { background: #1f2c35; border-color: #1f2c35; }
.sp-btn-lg { padding: 0.7rem 1.6rem; font-size: 0.9rem; }
.sp-btn:focus-visible, .sp-card:focus-visible { outline: 3px solid var(--sp-accent); outline-offset: 2px; }
.sp-avatar { border: 1px solid var(--sp-line) !important; border-radius: 999px !important; }
.sp-menu .menu-avatar-fallback { background: var(--sp-ink) !important; color: var(--sp-paper) !important; }
/* 기록부 카드: 이름 아래에 붓으로 끝까지 한 번 그은 듯한 색 획으로 종류를 구분한다 */
.sp-card {
  display: block; text-align: left;
  padding: 1.1rem 1.25rem 1rem;
  background: var(--sp-paper);
  border: 1px solid var(--sp-line); border-radius: 16px;
  box-shadow: var(--sp-shadow);
  color: var(--sp-ink);
  transition: transform 0.18s ease, box-shadow 0.18s ease, background-color 0.18s ease;
}
.sp-card:hover { transform: translateY(-3px); background: #ffffff; box-shadow: 0 1px 0 rgba(42, 57, 68, 0.1), 0 18px 30px -16px rgba(20, 28, 34, 0.6); }
.sp-card:active { transform: translateY(0); }
.sp-card-mark {
  display: block; width: 100%; height: 0.42rem; margin: 0.35rem 0 0.5rem;
  background: var(--sp-card-color, var(--sp-ink));
  -webkit-mask: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 12' preserveAspectRatio='none'%3E%3Cpath d='M2,7 C12,3 26,4 40,5 C58,6 74,3 92,4 C104,4.5 114,5 118,6 C116,8.5 104,9 90,8.6 C70,8 52,10 34,9 C20,8.4 8,9.5 2,7 Z'/%3E%3C/svg%3E") center / 100% 100% no-repeat;
  mask: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 12' preserveAspectRatio='none'%3E%3Cpath d='M2,7 C12,3 26,4 40,5 C58,6 74,3 92,4 C104,4.5 114,5 118,6 C116,8.5 104,9 90,8.6 C70,8 52,10 34,9 C20,8.4 8,9.5 2,7 Z'/%3E%3C/svg%3E") center / 100% 100% no-repeat;
}
.sp-card-open { margin-top: 0.85rem; font-size: 0.72rem; font-weight: 600; color: var(--sp-soft); display: flex; justify-content: space-between; gap: 0.5rem; }
.sp-card:hover .sp-card-open { color: var(--sp-ink); }
.sp-empty { padding: 1.4rem; text-align: center; font-size: 0.78rem; color: var(--sp-soft); background: var(--sp-paper-2); border-radius: 12px; }
/* 설정·별명·로그인 창: 같은 종이 패널 */
div.sp-modal.sp-modal {
  background: var(--sp-paper) !important; color: var(--sp-ink);
  border: 1px solid var(--sp-line) !important; border-radius: 18px !important;
  box-shadow: 0 30px 60px -20px rgba(10, 16, 20, 0.6) !important;
  backdrop-filter: none !important; -webkit-backdrop-filter: none !important;
}
.sp-modal div[class*="bg-slate-50"], .sp-modal div.bg-white, .sp-modal div[class*="bg-emerald-50"], .sp-modal div[class*="bg-blue-50"] {
  background: var(--sp-paper-2) !important; border-color: transparent !important; border-radius: 12px !important; box-shadow: none !important;
  backdrop-filter: none !important; -webkit-backdrop-filter: none !important;
}
.sp-modal div[class*="bg-red-50"] { border-radius: 12px !important; }
.sp-modal button { border-radius: 999px !important; background-image: none !important; box-shadow: none !important; transition: background-color 0.15s ease, transform 0.15s ease; }
.sp-modal button.bg-white, .sp-modal button[class*="border-slate"], .sp-modal label[class*="border-slate"] {
  background: var(--sp-paper) !important; color: var(--sp-ink) !important; border: 1px solid var(--sp-line) !important;
}
.sp-modal button.bg-white:hover, .sp-modal button[class*="border-slate"]:hover { background: #f7f8f7 !important; }
.sp-modal button[class*="bg-emerald-6"], .sp-modal button[class*="bg-slate-7"], .sp-modal button[class*="bg-slate-8"], .sp-modal button[class*="bg-blue-6"] {
  background: var(--sp-ink) !important; color: var(--sp-paper) !important; border: 1px solid var(--sp-ink) !important;
}
/* 고른(먹색) 버튼은 마우스를 올려도 먹색 그대로: 흰 바탕으로 바뀌면 흰 글자가 안 보였다 */
.sp-modal button[class*="bg-emerald-6"]:hover, .sp-modal button[class*="bg-slate-7"]:hover, .sp-modal button[class*="bg-slate-8"]:hover, .sp-modal button[class*="bg-blue-6"]:hover { background: #1f2c35 !important; }
.sp-modal button:not(:disabled):active { transform: scale(0.97); }
/* 고른 테마 카드: 먹색 굵은 테두리 */
.sp-modal button.sp-theme-card { border-radius: 14px !important; }
.sp-modal button.sp-theme-card[aria-pressed="true"] { border-color: var(--sp-ink) !important; box-shadow: 0 0 0 2px var(--sp-ink) !important; background: #ffffff !important; }
.sp-modal input:not([type="checkbox"]):not([type="radio"]):not([type="range"]):not([type="file"]), .sp-modal select, .sp-modal textarea {
  background: #ffffff !important; border: 1px solid var(--sp-line) !important; border-radius: 10px !important; color: var(--sp-ink);
}
.sp-modal input:focus, .sp-modal select:focus, .sp-modal textarea:focus { border-color: var(--sp-ink) !important; box-shadow: 0 0 0 3px rgba(196, 82, 58, 0.28) !important; }
.sp-modal h3 { color: var(--sp-ink); }
@media (prefers-reduced-motion: reduce) { .sp-btn, .sp-card, .sp-modal button { transition: none; } }
`;

// ── 판화 포스터풍 공단 풍경 ──
// 잉크 다섯 가지쯤만 쓴다. 그라데이션·번짐 없이 납작한 색면과 가는 선으로만 그리고,
// 가장자리는 손으로 오린 듯 살짝 흔들리게, 화면은 한쪽(가운데 오른편)으로 몰아 비대칭으로 짠다.
// ── 배경 테마 × 시간대 ──
// 테마(기본·안개·세피아·청사진)마다 아침·낮·노을·밤 네 벌이 있다. 한 벌은 하늘, 해·달, 구름, 풍경 잉크, 글자 로고 색을 한꺼번에 정한다.
//  sky: 하늘 위·아래 색,  orb: sun(작은 해) · bigsun(산 위의 큰 해) · moon(초승달) · none,  stars: 별,  grain: 종이 결 세기
//  pal: 풍경 잉크 (light·beacon이 있으면 창에 불이 켜지고 굴뚝 경고등이 깜박인다),  wm: 글자 로고
const scene = (sky, orb, orbColor, cloud, pal, wm, extra = {}) => ({ sky, orb, orbColor, cloud, pal, wm, grain: 0.45, ...extra });
const ink = (ridge1, ridge2, far, inkColor, mid, band, plume, plumeShade, water, stroke, bank, light = null, beacon = null) => ({ ridge1, ridge2, far, ink: inkColor, mid, band, plume, plumeShade, water, stroke, bank, light, beacon });
const mark = (inkColor, mid, accent, band, plume, plumeShade) => ({ ink: inkColor, mid, accent, band, plume, plumeShade });
const SCENE_THEMES = {
  basic: {
    morning: scene(['#e6c296', '#f4e1c3'], 'bigsun', '#d9603b', ['#f4dfbe', '#ecd0a8'],
      ink('#e0ae8b', '#bf8672', '#93676a', '#2b2436', '#54425c', '#d9603b', '#f9ecd5', '#e9c9a5', '#eecda3', '#f9ecd5', '#1b1624'),
      mark('#2b2436', '#54425c', '#d9603b', '#f9ecd5', '#f9ecd5', '#e9c9a5')),
    day: scene(['#c5d3d2', '#ece6d6'], 'sun', '#f7f1df', ['#e4e9e1', '#d5ddd6'],
      ink('#b9c8c4', '#93aaaa', '#7b949a', '#2c4150', '#4f6875', '#c4523a', '#f7f2e5', '#dcd9ca', '#d5dcd0', '#f7f2e5', '#1d2c36'),
      mark('#2c4150', '#4f6875', '#c4523a', '#f7f2e5', '#f7f2e5', '#dcd9ca')),
    dusk: scene(['#3a3358', '#e08a5e'], 'bigsun', '#f7c873', ['#8a5a72', '#74486a'],
      ink('#9a5a6e', '#6f3f5e', '#55304f', '#1d1630', '#3a2a4c', '#f0a35e', '#f2c79f', '#d89a7c', '#de9668', '#f6d3aa', '#130d1d', '#ffd9a3', '#e5503f'),
      mark('#f6e3c8', '#cdb79c', '#e2603f', '#3a3358', '#8a5a72', '#74486a'), { stars: true }),
    night: scene(['#0f1b2a', '#24384c'], 'moon', '#e9dfc6', ['#22364a', '#1c2e40'],
      ink('#1e3348', '#18293b', '#132334', '#060c14', '#101c2a', '#7c2f29', '#34495e', '#2a3c50', '#1a2b3c', '#3b536a', '#03070c', '#e9b867', '#e5503f'),
      mark('#e9dfc6', '#bdb39a', '#e5503f', '#1c2e40', '#3b536a', '#2f4459'), { stars: true, grain: 0.4 }),
  },
  // 안개: 색을 거의 뺀 잿빛 한 계열. 시간대는 밝기와 온기만 바뀐다
  fog: {
    morning: scene(['#e2dbd0', '#f3eee5'], 'bigsun', '#e7bfa8', ['#ece6dc', '#dfd8cd'],
      ink('#d6cfc6', '#c4bcb4', '#b0a8a2', '#5e5a5c', '#7d787a', '#b56a55', '#f8f5ee', '#e6e0d6', '#e6e0d6', '#f8f5ee', '#423f42'),
      mark('#423f42', '#6a6668', '#b56a55', '#f8f5ee', '#f8f5ee', '#e6e0d6'), { grain: 0.5 }),
    day: scene(['#d6dbd4', '#eef0ea'], 'sun', '#f6f5ec', ['#e6e9e3', '#d9ddd6'],
      ink('#cfd5cf', '#bcc6c0', '#a8b4af', '#55666a', '#75878b', '#b56a55', '#f6f7f2', '#e3e6e0', '#dfe4de', '#f6f7f2', '#3b494d'),
      mark('#3b494d', '#5f7074', '#b56a55', '#f6f7f2', '#f6f7f2', '#e3e6e0'), { grain: 0.5 }),
    dusk: scene(['#8d8894', '#cfc3bf'], 'bigsun', '#e8ccb0', ['#aaa2aa', '#9a929b'],
      ink('#a79fa8', '#8f8792', '#7b7480', '#3d3a45', '#58545f', '#c07a5e', '#ddd3d0', '#c5bab8', '#c2b6b4', '#e2d9d6', '#26242c', '#f3d6a8', '#d9604a'),
      mark('#f1ebe6', '#c9c1bd', '#c07a5e', '#58545f', '#aaa2aa', '#9a929b'), { grain: 0.5 }),
    night: scene(['#2a2f34', '#454c52'], 'moon', '#dcdcd2', ['#3a4147', '#333a40'],
      ink('#3a4147', '#333a40', '#2c3238', '#15191d', '#232a30', '#6d3a33', '#4b545b', '#40484f', '#353c42', '#566068', '#0c0f12', '#e6c48a', '#d9604a'),
      mark('#dcdcd2', '#aeb0a8', '#c07a5e', '#2a2f34', '#4b545b', '#40484f'), { stars: true, grain: 0.4 }),
  },
  // 세피아: 오래된 인쇄물 같은 갈색 한 계열에 붉은 띠
  sepia: {
    morning: scene(['#efd2a4', '#f8ecd0'], 'bigsun', '#c9612f', ['#f6e3bd', '#ecd3a4'],
      ink('#e3b98a', '#cf9764', '#b07a4e', '#4a2f1e', '#714e36', '#c2502f', '#fdf5e2', '#eeddb9', '#efd6a6', '#fdf5e2', '#2c1c12'),
      mark('#4a2f1e', '#714e36', '#c2502f', '#fdf5e2', '#fdf5e2', '#eeddb9'), { grain: 0.55 }),
    day: scene(['#e3d2ac', '#f4ebd3'], 'sun', '#c9612f', ['#efe3c4', '#e3d3ac'],
      ink('#d9bb8c', '#c49a64', '#a67f50', '#47311f', '#6d5137', '#b5452c', '#fbf4e0', '#e9dcbd', '#e2d1a5', '#fbf4e0', '#2b1e14'),
      mark('#47311f', '#6d5137', '#b5452c', '#fbf4e0', '#fbf4e0', '#e9dcbd'), { grain: 0.55 }),
    dusk: scene(['#7a4a34', '#e0a064'], 'bigsun', '#f3c873', ['#a8683f', '#93582f'],
      ink('#a8683f', '#86502f', '#6b3e26', '#2a170e', '#4a2c1c', '#e8a85a', '#edc48e', '#d3a070', '#d99a5e', '#f3d2a0', '#1a0e08', '#ffd9a3', '#d9482f'),
      mark('#f8e6c4', '#d3bd98', '#d9482f', '#7a4a34', '#a8683f', '#93582f'), { grain: 0.55 }),
    night: scene(['#24170f', '#4a3322'], 'moon', '#ecdcb8', ['#3b2a1c', '#322317'],
      ink('#3b2a1c', '#322317', '#2a1d13', '#120b06', '#20150d', '#7a3220', '#4f3a28', '#433021', '#33241a', '#5e4630', '#0b0603', '#e9b867', '#d9482f'),
      mark('#ecdcb8', '#bfae8c', '#c2502f', '#24170f', '#4f3a28', '#433021'), { stars: true, grain: 0.45 }),
  },
  // 청사진: 파란 바탕에 흰 잉크로 찍은 도면
  blueprint: {
    morning: scene(['#5b8fc0', '#9cc3e2'], 'bigsun', '#fbe7ad', ['#8db6da', '#7ea9d0'],
      ink('#79a8d2', '#6898c6', '#a9c9e4', '#ffffff', '#d5e5f2', '#f2b84b', '#c4dcf0', '#b0cde6', '#4f84b8', '#cfe2f2', '#2a5f94'),
      mark('#ffffff', '#d5e5f2', '#f2b84b', '#2a5f94', '#c4dcf0', '#b0cde6'), { grain: 0.35 }),
    day: scene(['#1d4b76', '#2d6698'], 'none', '#eaf2f8', ['#356fa0', '#2d6494'],
      ink('#2a5f90', '#245684', '#4f82b0', '#eaf2f8', '#b3cbe0', '#f2b84b', '#4f84b4', '#42759f', '#1a456e', '#6f9dc4', '#0f3152'),
      mark('#eaf2f8', '#b3cbe0', '#f2b84b', '#1d4b76', '#4f84b4', '#42759f'), { grain: 0.35 }),
    dusk: scene(['#2a2f6a', '#5a5aa8'], 'bigsun', '#f2a04b', ['#4a4e98', '#40448a'],
      ink('#3b3f86', '#33377a', '#5b60a8', '#eef0fb', '#b9bde6', '#f2a04b', '#5d62ad', '#5055a0', '#262a62', '#7f84c8', '#171a47', '#ffe0a0', '#ff7a5a'),
      mark('#eef0fb', '#b9bde6', '#f2a04b', '#2a2f6a', '#5d62ad', '#5055a0'), { stars: true, grain: 0.35 }),
    night: scene(['#0b1e36', '#16365a'], 'moon', '#eaf2f8', ['#1c4470', '#183b62'],
      ink('#173a60', '#143354', '#2a5586', '#cfe0ee', '#94b2cc', '#e0a43f', '#244d78', '#1f436b', '#0c2440', '#3f6c98', '#07182c', '#ffe0a0', '#ff7a5a'),
      mark('#cfe0ee', '#94b2cc', '#e0a43f', '#0b1e36', '#244d78', '#1f436b'), { stars: true, grain: 0.35 }),
  },
};
const getSceneTheme = (theme, time) => (SCENE_THEMES[theme] || SCENE_THEMES.basic)[time] || SCENE_THEMES.basic.day;
const SKY_THEME_OPTIONS = [
  { id: 'basic', label: '기본' },
  { id: 'fog', label: '안개' },
  { id: 'sepia', label: '세피아' },
  { id: 'blueprint', label: '청사진' },
];
const sanitizeSkyTheme = (value) => (SKY_THEME_OPTIONS.some((opt) => opt.id === value) ? value : 'basic');

// 물가(공단 바닥) 높이
const SCENE_GROUND = 452;
// 굴뚝: x는 중심, w는 밑동 너비. plat는 작업대 높이 비율, plume은 연기 크기 배율(0이면 연기 없음)
const SCENE_STACKS = [
  { x: 700, w: 44, h: 384, plat: [0.52, 0.82], plume: 1.25 },
  { x: 776, w: 34, h: 300, plat: [0.6], plume: 0.9 },
  { x: 918, w: 26, h: 214, plat: [0.62], plume: 0 },
  { x: 318, w: 22, h: 190, plat: [0.64], plume: 0.6 },
];
const SCENE_FAR_STACKS = [{ x: 1452, w: 10, h: 132 }, { x: 1486, w: 8, h: 104 }, { x: 96, w: 9, h: 96 }, { x: 128, w: 7, h: 74 }];
const SCENE_TANKS = [{ x: 1010, w: 96, h: 58 }, { x: 1118, w: 96, h: 58 }, { x: 1226, w: 70, h: 44 }];
const SCENE_COLUMNS = [{ x: 838, w: 14, h: 150 }, { x: 862, w: 18, h: 118 }, { x: 962, w: 13, h: 132 }];
const SCENE_HALLS = [{ x: 520, w: 150, h: 46, teeth: 4 }, { x: 352, w: 130, h: 30, teeth: 0 }];
const SCENE_SILOS = [{ x: 214, w: 22, h: 74 }, { x: 240, w: 22, h: 74 }, { x: 266, w: 22, h: 74 }];
const SCENE_FLARE = { x: 1336, h: 236 };
// 앞 둑의 윗선 (x, 물가에서 내려온 높이). 풀은 이 선을 따라 심는다
const SCENE_BANK = [[0, 10], [140, 16], [300, 34], [520, 44], [1000, 50], [1320, 46], [1600, 30]];
const sceneBankY = (x) => {
  for (let i = 1; i < SCENE_BANK.length; i += 1) {
    const [x0, y0] = SCENE_BANK[i - 1], [x1, y1] = SCENE_BANK[i];
    if (x <= x1) return SCENE_GROUND + y0 + ((y1 - y0) * (x - x0)) / (x1 - x0);
  }
  return SCENE_GROUND + SCENE_BANK[SCENE_BANK.length - 1][1];
};
// 풀잎 한 장: 밑동이 넓고 끝이 뾰족한 휜 잎
const sceneBlade = (x, y, h, lean, w) => `M${x - w / 2},${y} Q${x + lean * 0.2 - w / 2},${y - h * 0.62} ${x + lean},${y - h} Q${x + lean * 0.4 + w / 2},${y - h * 0.5} ${x + w / 2},${y} Z`;
// 풀포기: 한 뿌리에서 부채꼴로 퍼지는 잎 여러 장
const sceneTuft = (x, size, seed) => {
  const y = sceneBankY(x) + 5, n = 5 + Math.floor(seededNoise(seed) * 4);
  return Array.from({ length: n }).map((_, k) => {
    const t = n === 1 ? 0 : k / (n - 1) - 0.5;
    const h = size * (0.55 + seededNoise(seed + k * 3 + 1) * 0.5) * (1 - Math.abs(t) * 0.5);
    return sceneBlade(x + t * size * 0.22, y, h, t * size * (0.7 + seededNoise(seed + k * 5 + 2) * 0.5), 2.2 + size * 0.035);
  }).join(' ');
};
const SCENE_TUFTS = [
  ...Array.from({ length: 24 }, (_, i) => ({ x: 6 + i * 13 + seededNoise(i * 3 + 7) * 8, size: 26 + seededNoise(i * 5 + 1) * 34, back: i % 3 === 1 })),
  ...Array.from({ length: 16 }, (_, i) => ({ x: 340 + i * 62 + seededNoise(i * 7 + 4) * 40, size: 12 + seededNoise(i * 11 + 2) * 14, back: false })),
  ...Array.from({ length: 18 }, (_, i) => ({ x: 1370 + i * 13 + seededNoise(i * 3 + 9) * 8, size: 22 + seededNoise(i * 5 + 6) * 32, back: i % 3 === 0 })),
];
// 부들: 길고 가는 줄기 끝에 통통한 이삭
const SCENE_CATTAILS = [
  ...Array.from({ length: 9 }, (_, i) => ({ x: 14 + i * 27 + seededNoise(i * 9 + 5) * 12, h: 62 + seededNoise(i * 4 + 8) * 40, lean: seededNoise(i * 6 + 3) * 16 - 4 })),
  ...Array.from({ length: 6 }, (_, i) => ({ x: 1436 + i * 29 + seededNoise(i * 8 + 1) * 12, h: 54 + seededNoise(i * 5 + 4) * 38, lean: seededNoise(i * 7 + 2) * -16 + 4 })),
];
// 개구리: 앞 둑 위를 폴짝폴짝 뛰어 왼쪽 풀숲과 오른쪽 풀숲 사이를 오간다.
// 착지점마다 잠깐 앉아 쉬고(가끔 길게 쉬며 운다), 포물선으로 뛰어 다음 착지점으로 간다. 끝까지 가면 돌아선다.
const SCENE_FROG_RANGE = [258, 1412];
const buildFrogTrack = (seed) => {
  const [x0, x1] = SCENE_FROG_RANGE;
  const xs = [];
  for (let x = x0, k = 0; x < x1 - 30; k += 1) { xs.push(x); x += 46 + seededNoise(seed + k * 7) * 26; }
  xs.push(x1);
  const pts = xs.map((x) => [x, sceneBankY(x) + 2]);
  // 가는 길 + 오는 길
  const stops = [...pts, ...pts.slice(0, -1).reverse()];
  const arc = (a, b) => {
    const dist = Math.abs(b[0] - a[0]);
    return [(a[0] + b[0]) / 2, Math.min(a[1], b[1]) - (20 + dist * 0.42)];
  };
  const f = (v) => v.toFixed(1);
  let path = `M${f(stops[0][0])},${f(stops[0][1])}`;
  const lengths = [0];
  for (let i = 1; i < stops.length; i += 1) {
    const a = stops[i - 1], b = stops[i], c = arc(a, b);
    path += ` Q${f(c[0])},${f(c[1])} ${f(b[0])},${f(b[1])}`;
    let len = 0, px = a[0], py = a[1];
    for (let k = 1; k <= 16; k += 1) {
      const t = k / 16, u = 1 - t;
      const x = u * u * a[0] + 2 * u * t * c[0] + t * t * b[0], y = u * u * a[1] + 2 * u * t * c[1] + t * t * b[1];
      len += Math.hypot(x - px, y - py); px = x; py = y;
    }
    lengths.push(lengths[i - 1] + len);
  }
  const total = lengths[lengths.length - 1];
  const HOP = 0.5;
  const motion = [], sit = [[0, 1]], up = [[0, 0]], down = [[0, 0]];
  let t = 0, turnAt = 0;
  for (let i = 0; i < stops.length - 1; i += 1) {
    // 쉬는 시간: 보통 1~2초, 네댓 번에 한 번은 길게, 돌아설 때도 길게
    let rest = 0.9 + seededNoise(seed + i * 13 + 5) * 1.3;
    if (i % 5 === 3) rest += 2.6;
    if (i === pts.length - 1) { rest += 2.4; turnAt = t + rest * 0.5; }
    motion.push([t, lengths[i] / total]);
    t += rest;
    motion.push([t, lengths[i] / total]);
    up.push([t, 1]); sit.push([t, 0]);
    up.push([t + HOP * 0.5, 0]); down.push([t + HOP * 0.5, 1]);
    t += HOP;
    down.push([t, 0]); sit.push([t, 1]);
  }
  motion.push([t, 1]);
  const T = t + 2.2;                    // 제자리로 돌아와 잠깐 쉰 뒤 다시 출발
  motion.push([T, 1]);
  const times = (list) => list.map(([time]) => (time / T).toFixed(5)).join(';');
  const vals = (list) => list.map(([, v]) => (typeof v === 'number' && v % 1 !== 0 ? v.toFixed(5) : v)).join(';');
  return {
    path, dur: T, turn: (turnAt / T).toFixed(5),
    motion: { keyTimes: times(motion), keyPoints: vals(motion) },
    sit: { keyTimes: times(sit), values: vals(sit) },
    up: { keyTimes: times(up), values: vals(up) },
    down: { keyTimes: times(down), values: vals(down) },
  };
};
const SCENE_FROG_TRACKS = [
  { ...buildFrogTrack(3), size: 0.82, phase: 0.04, croak: 9 },
  { ...buildFrogTrack(11), size: 0.68, phase: 0.55, croak: 13 },
];
// 앉은 모습(오른쪽을 본다)과 뛰는 모습(몸을 쭉 펴고 뒷다리를 뻗는다)
const SCENE_FROG_SIT = 'M-16,0 L-17,-2 Q-17,-8 -11,-11 L-4,-14.5 L3,-19 a4,4 0 0 1 7.6,0.6 L17,-13.5 Q18.6,-12 16.5,-10.8 L12,-9.5 Q10.5,-6.5 11,-4 L12.5,-1.2 L16,0 L8.5,0 L8,-4 Q4,-2.5 1,-4 L2.5,-1 L5,0 Z';
const SCENE_FROG_LEAP = 'M-30,-3 L-27,-6.5 L-15,-9 Q-6,-14.5 5,-14 a4,4 0 0 1 7.4,0.8 L20,-9.5 Q21.6,-7.6 19,-6.4 L14,-5 L17.5,-0.5 L14.5,0.5 L10.5,-4 Q2,-2.4 -6,-3.4 L-14,-4.2 L-27,-1.2 L-31,0.6 Z';
// 둑 위를 걸어 다니는 동물(너구리·오소리): 오른쪽 풀숲에서 나와 둑을 건너 왼쪽 풀숲으로 들어갔다가, 한참 뒤 되돌아온다
const SCENE_WALK_TRACK = (() => {
  const xs = [];
  for (let x = 1452; x >= 214; x -= 38) xs.push(x);
  const f = (v) => v.toFixed(1);
  return {
    path: `M${xs.map((x) => `${f(x)},${f(sceneBankY(x) + 0.5)}`).join(' L')}`,
    // 구간: 풀숲 속(0~4%) → 왼쪽으로 건넘(~40%) → 왼쪽 풀숲 속(~54%) → 오른쪽으로 건넘(~92%) → 풀숲 속
    keyTimes: '0;0.04;0.4;0.54;0.92;1',
    keyPoints: '0;0;1;1;0;0',
  };
})();
// 다리 한 짝: 허벅지는 통통하고 아래로 갈수록 가늘어지며, 끝은 작고 둥근 발이다 (앞으로 길게 내밀면 신발처럼 보인다).
// 맨 위는 몸통 속에 있어 그곳(엉덩이·어깨)을 축으로 움직인다
const sceneWalkerLeg = (x, h) => `M${x - 1.2},-${h} L${x + 6.8},-${h} L${x + 5.3},-3 Q${x + 6.3},-2.4 ${x + 6.3},-1.3 A1.5,1.5 0 0 1 ${x + 4.8},0.2 L${x + 2},0.2 A2,2 0 0 1 ${x + 0.5},-3 Z`;
// 한 걸음 주기(초): 발이 땅을 디디고 미는 동안 미끄러지지 않게, 걷는 빠르기와 다리 길이에서 계산한다
const SCENE_STEP_SWING = 20;   // 다리가 앞뒤로 벌어지는 각도
const SCENE_STEP_STANCE = 0.55; // 한 주기 가운데 발이 땅에 닿아 있는 비율
const sceneWalkerStep = (walker) => {
  const stride = 2 * walker.legH * Math.sin((SCENE_STEP_SWING * Math.PI) / 180) * walker.scale;
  const speed = (1452 - 214) / (walker.dur * 0.37);
  return stride / speed / SCENE_STEP_STANCE;
};
// 너구리: 만화 캐릭터처럼. 큰 머리, 둥근 귀, 눈가의 검은 띠와 큰 눈, 밝은 주둥이, 줄무늬 꼬리, 밝은 배. 걷는 쪽을 보는 옆모습
const renderSceneRaccoon = (pal, live = false) => (
  <>
    <g className={live ? 'skyline-tail' : undefined}>
    <path d="M-12,-19 C-21,-25 -29,-36 -40,-32 C-48,-29 -47,-18 -40,-15 C-32,-12 -22,-10.6 -12,-11.6 Z" fill={pal.mid} />
    <path d="M-40,-32 C-48,-29 -47,-18 -40,-15 C-38,-20 -38,-27 -40,-32 Z M-31.6,-32.4 C-29.6,-26 -29.6,-18.6 -32,-13 L-27,-11.8 C-24.6,-17.6 -24.6,-24.6 -26.4,-29.8 Z M-22.4,-26.6 C-20.8,-22 -20.8,-16.4 -22.4,-11.8 L-18,-11.4 C-16.6,-15.6 -16.6,-20.4 -18,-23.8 Z" fill={pal.bank} />
    <path d="M-42.6,-30.4 C-39,-34.6 -33,-34.4 -29,-31.4 C-34,-32 -39,-31.6 -42.6,-30.4 Z" fill={pal.plume} opacity="0.28" />
    </g>
    <ellipse cx="-3" cy="-14.6" rx="15.5" ry="11" fill={pal.mid} />
    <path d="M-17.4,-18.6 C-13,-27.4 5,-27.6 11.6,-19.6 C4,-23.4 -10,-23.6 -17.4,-18.6 Z" fill={pal.bank} opacity="0.3" />
    <path d="M-13,-9.6 C-8,-3.4 6,-3.4 11,-9.6 C5,-6.8 -7,-6.8 -13,-9.6 Z" fill={pal.plume} />
    <g className={live ? 'skyline-head' : undefined}>
    <circle cx="20" cy="-37.6" r="4.2" fill={pal.bank} />
    <path d="M1,-25 C1,-33 7,-38.6 14.6,-38.6 C21,-38.6 26,-34.6 27.6,-29 C28,-27.6 28.2,-26.4 28.2,-25.2 L28.2,-18 C26.6,-13.6 22,-10.8 15.6,-10.8 C11.6,-10.8 8.4,-12 6,-14 L0.6,-12.4 L3,-18.4 C1.6,-20.4 1,-22.6 1,-25 Z" fill={pal.mid} />
    <circle cx="6.6" cy="-35" r="4.8" fill={pal.bank} />
    <circle cx="7" cy="-34.6" r="2.3" fill={pal.plume} opacity="0.85" />
    <path d="M10.4,-32.6 C14.6,-36.4 21.6,-36.6 26.4,-31.8 C21.4,-34 15,-34 10.4,-32.6 Z" fill={pal.plume} opacity="0.75" />
    <path d="M3.2,-17.6 L-2.4,-15.2 L2.6,-14.2 L-0.6,-10.6 L6.6,-12.6 Z" fill={pal.mid} />
    <path d="M27,-29.4 C22.6,-32.8 15.6,-31.6 11.4,-27.2 C8.6,-24.2 7.6,-20.8 8.4,-18.2 C12.8,-17.8 17.4,-19.6 21,-22.6 C23.6,-24.6 25.8,-27 27,-29.4 Z" fill={pal.bank} />
    <path d="M19.6,-22.6 C24.4,-24 30,-22.6 32.8,-19.6 C34,-18.2 33.6,-16.4 32,-15.8 C28,-14.4 23.4,-13.8 19.6,-14.8 C18,-17 18,-20.6 19.6,-22.6 Z" fill={pal.plume} />
    <ellipse cx="32" cy="-19" rx="2.1" ry="1.7" fill={pal.bank} />
    <path d="M24.4,-15.4 C26,-14.2 28.6,-14.2 30.2,-15.6" stroke={pal.bank} strokeWidth="0.7" fill="none" strokeLinecap="round" opacity="0.8" />
    <path d="M27,-17.4 L35.6,-14.6 M26.6,-16.4 L34.4,-11.8" stroke={pal.plume} strokeWidth="0.45" fill="none" strokeLinecap="round" opacity="0.9" />
    <g className={live ? 'skyline-blink' : undefined}>
    <ellipse cx="19.2" cy="-26.2" rx="2.9" ry="3.2" fill={pal.plume} />
    <circle cx="19.9" cy="-26" r="1.9" fill={pal.bank} />
    <circle cx="20.6" cy="-26.9" r="0.65" fill={pal.plume} />
    </g>
    </g>
  </>
);
// 오소리: 낮고 긴 몸에 크고 둥근 흰 머리, 코에서 눈을 지나 귀로 가는 검은 줄, 큰 눈, 검은 다리와 배, 작게 처진 꼬리.
// (머리가 작고 뾰족하면 줄무늬 꼬리처럼 보여 뒤로 걷는 것 같다 → 머리를 크게, 꼬리는 작게)
const renderSceneBadger = (pal, live = false) => (
  <>
    <path className={live ? 'skyline-tail is-low' : undefined} d="M-19,-18.6 C-25,-20.4 -32,-17 -36.4,-9.6 C-34.6,-8 -32.4,-8.4 -31.4,-9.8 C-30.4,-7.6 -27.6,-7.6 -26.4,-9.6 C-24.6,-8 -21.6,-8.6 -19,-10.4 Z" fill={pal.mid} />
    <ellipse cx="-5" cy="-13.4" rx="19" ry="10.4" fill={pal.mid} />
    <path d="M-22.6,-16.6 C-16,-25.4 4,-25.6 12.6,-18 C3,-21.4 -13,-21.6 -22.6,-16.6 Z" fill={pal.plume} opacity="0.26" />
    <path d="M-21,-9 C-13,-3.2 5,-3.2 12,-9 C4,-6.2 -13,-6.2 -21,-9 Z" fill={pal.bank} />
    <g className={live ? 'skyline-head' : undefined}>
    <circle cx="21" cy="-34.4" r="3.8" fill={pal.bank} />
    <path d="M2,-23 C2,-31 8,-36.4 15.6,-36.4 C21.6,-36.4 26.4,-33 28.8,-28 C31.6,-26 35,-23 37,-19.8 C38.2,-17.8 37.2,-15.6 35,-15 L27.6,-12.4 C23.6,-10 19.6,-9.2 15.6,-9.4 C8.6,-9.8 2,-15 2,-23 Z" fill={pal.plume} />
    <path d="M36.6,-20.4 C31,-25 24.6,-29.4 17,-33.4 C13,-35.4 8.6,-34.4 6,-31.2 C5,-28.4 5.8,-25.6 8,-23.8 C16,-23.6 24.4,-21.6 32,-17 C34,-17.6 35.8,-18.8 36.6,-20.4 Z" fill={pal.bank} />
    <circle cx="8" cy="-33.6" r="4.6" fill={pal.bank} />
    <circle cx="8.4" cy="-33.2" r="2" fill={pal.mid} opacity="0.9" />
    <path d="M4.8,-36.4 C6.6,-38.6 9.6,-38.6 11.4,-36.6" stroke={pal.plume} strokeWidth="1.3" fill="none" strokeLinecap="round" />
    <g className={live ? 'skyline-blink' : undefined}>
    <ellipse cx="20.6" cy="-27" rx="2.9" ry="3.1" fill={pal.plume} />
    <circle cx="21.3" cy="-26.8" r="1.9" fill={pal.bank} />
    <circle cx="22" cy="-27.7" r="0.65" fill={pal.plume} />
    </g>
    <ellipse cx="36" cy="-18.4" rx="2.2" ry="1.8" fill={pal.bank} />
    <path d="M27.6,-13.4 C29.6,-12.4 32,-12.8 33.4,-14.4" stroke={pal.bank} strokeWidth="0.7" fill="none" strokeLinecap="round" opacity="0.75" />
    <path d="M27.6,-12.4 C23.6,-10 19.6,-9.2 15.6,-9.4 C11,-9.6 6.6,-12 4,-16 C11,-13.6 20,-13.4 29,-14.6 Z" fill={pal.bank} opacity="0.9" />
    </g>
  </>
);
// 수달: 머리만 물 위로 내밀고 헤엄친다 (손발은 물속에 있어 보이지 않는다). 둥근 머리, 작은 귀, 큰 눈, 밝은 주둥이와 수염, 낮은 등, 물 위에 길게 끌리는 꼬리
const renderSceneOtterSwim = (pal) => (
  <>
    <path d="M-78,1.5 L-58,1.5 M-72,-1.5 L-60,-0.5 M38,1.5 L46,1.5" stroke={pal.stroke} strokeWidth="1.8" strokeLinecap="round" fill="none" />
    <path d="M-64,0 C-56,-0.8 -48,-4.6 -42,-4.6 C-38.6,-4.6 -36.4,-2.6 -35.4,0 Z" fill={pal.mid} />
    <path d="M-30,0 Q-12,-8.6 3,0 Z" fill={pal.mid} />
    <circle cx="9.4" cy="-16.4" r="3" fill={pal.bank} />
    <path d="M3,0 C2,-9 7,-18 16,-19.4 C23,-20.4 29,-17 31.6,-12.4 C34,-11 35.4,-8.4 35,-5.6 C34.6,-3 33,-1 30.6,0 Z" fill={pal.mid} />
    <path d="M21,-11.6 C25,-13.6 31,-12.6 33.8,-9.6 C35.4,-7.6 35.2,-4.4 33.4,-2.2 C32.6,-1.2 31.6,-0.4 30.6,0 L13,0 C13.4,-5 16.4,-9.6 21,-11.6 Z" fill={pal.plume} />
    <ellipse cx="33.6" cy="-9.6" rx="2.4" ry="1.9" fill={pal.bank} />
    <path d="M27,-5.4 L39,-6.6 M27,-3.6 L39,-2.4" stroke={pal.bank} strokeWidth="0.5" strokeLinecap="round" opacity="0.7" fill="none" />
    <ellipse cx="21.4" cy="-14" rx="2.7" ry="2.9" fill={pal.plume} />
    <circle cx="22.1" cy="-13.8" r="1.8" fill={pal.bank} />
    <circle cx="22.8" cy="-14.7" r="0.6" fill={pal.plume} />
  </>
);
// 수달이 잠수하는 순간: 등이 둥글게 솟고, 굵다가 끝으로 갈수록 가늘어지는 꼬리가 뒤따라 올라온다 (손발은 보이지 않는다)
const renderSceneOtterDive = (pal) => (
  <>
    <path d="M-34,1.5 L-22,1.5 M26,1.5 L38,1.5 M-30,4.5 L34,4.5" stroke={pal.stroke} strokeWidth="1.8" strokeLinecap="round" fill="none" />
    <path d="M-6,-8 C-15,-15 -28,-21 -45,-22.6 C-37,-16 -31,-8 -28,0 L-12,0 Z" fill={pal.mid} />
    <path d="M-18,0 C-12,-17 12,-17 19,0 Z" fill={pal.mid} />
  </>
);
// 나비(봄): 풀숲과 들꽃 둘레를 팔랑팔랑 맴돈다.  잠자리(여름·가을): 물 위에 떠 있다가 휙 자리를 옮긴다
const SCENE_BUTTERFLIES = [
  { x: 166, up: 58, dur: 11, delay: 2, beat: 0.26 }, { x: 322, up: 38, dur: 14, delay: 6, beat: 0.31 },
  { x: 640, up: 26, dur: 16, delay: 9, beat: 0.24 }, { x: 1404, up: 52, dur: 12, delay: 4, beat: 0.29 },
];
const SCENE_DRAGONFLIES = [
  { x: 438, up: 34, dur: 13, delay: 3, dir: 1 }, { x: 912, up: 52, dur: 17, delay: 8, dir: -1 }, { x: 1248, up: 30, dur: 15, delay: 11, dir: 1 },
];
// 기러기(가을): 일곱 마리가 ㅅ자 대형으로 하늘을 가로지른다 (맨 앞이 오른쪽)
const SCENE_GEESE = [
  { left: '84%', top: '38%', delay: 0 },
  { left: '67%', top: '20%', delay: -0.14 }, { left: '67%', top: '58%', delay: -0.31 },
  { left: '50%', top: '4%', delay: -0.22 }, { left: '50%', top: '76%', delay: -0.08 },
  { left: '33%', top: '-10%', delay: -0.37 }, { left: '16%', top: '-24%', delay: -0.19 },
];
const renderSceneGoose = (pal) => (
  <svg viewBox="0 0 120 64" aria-hidden="true">
    <g transform="translate(120 0) scale(-1 1)">
      <g className="skyline-crane-wing">
        <path d="M56,31 Q62,15 79,8 Q82,18 77,31 Z" fill={pal.mid} />
      </g>
      <path d="M44,31 Q54,25 68,27 Q79,28 88,32 Q74,37 58,36 Q49,35 44,31 Z" fill={pal.ink} />
      <path d="M47,29 L27,26 L27,29.2 L46,33 Z" fill={pal.ink} />
      <ellipse cx="25" cy="27.6" rx="4" ry="2.9" fill={pal.ink} />
      <path d="M22,26.6 L14,28 L22,29 Z" fill={pal.ink} />
      <g className="skyline-crane-wing">
        <path d="M49,31 Q52,16 70,3 Q77,12 73,31 Z" fill={pal.ink} />
      </g>
    </g>
  </svg>
);
// 학(두루미) 무리: 맨 앞이 가장 크고, 뒤따르는 두 마리는 조금 작게 위·아래로 어긋나 난다
const SCENE_CRANES = [
  { left: '0%', top: '20%', width: '44%', delay: 0 },
  { left: '40%', top: '0%', width: '36%', delay: -0.22 },
  { left: '66%', top: '42%', width: '32%', delay: -0.41 },
];
// 학 한 마리: 흰 몸, 검은 목·날개 끝·다리, 붉은 정수리. 목은 앞으로, 다리는 뒤로 곧게 뻗는다
const renderSceneCrane = (pal) => (
  <svg viewBox="0 0 120 64" aria-hidden="true">
    <g className="skyline-crane-wing">
      <path d="M56,31 Q62,13 80,5 Q83,17 78,31 Z" fill={pal.plumeShade} />
    </g>
    <path d="M76,32 L112,36 M112,36 l6,-1.2 M112,36 l6,2" stroke={pal.ink} strokeWidth="1.3" strokeLinecap="round" fill="none" />
    <path d="M44,31 Q54,25 68,27 Q78,28 84,32 Q72,37 58,36 Q49,35 44,31 Z" fill={pal.plume} />
    <path d="M70,28.5 Q81,28.5 90,33.5 Q79,35.5 72,34 Z" fill={pal.ink} />
    <path d="M47,29.2 L20,25.6 L20,28.6 L46,33.2 Z" fill={pal.ink} />
    <ellipse cx="18" cy="27" rx="4.2" ry="3.1" fill={pal.plume} />
    <circle cx="18.6" cy="24.6" r="1.8" fill={pal.band} />
    <path d="M15,25.8 L2,28 L15,28.8 Z" fill={pal.ink} />
    <g className="skyline-crane-wing">
      <path d="M49,31 Q51,15 71,0 Q78,10 73,31 Z" fill={pal.plume} />
      <path d="M71,0 Q78,10 73,31 L67,31 Q71,16 64,6 Z" fill={pal.ink} />
    </g>
  </svg>
);

const renderSkylineSvg = ({ pal, scope, compact = false, season = 'summer' }) => {
  const id = (name) => `${scope}-sky-${name}`;
  const warm = season === 'spring' || season === 'summer';      // 개구리·새끼 오리가 나오는 철
  const stillScene = typeof window !== 'undefined' ? spMotionOff() : false;
  const G = SCENE_GROUND;
  const stackScale = compact ? 0.66 : 1;
  const night = Boolean(pal.light);
  const cut = `url(#${id('cut')})`;
  const halfAt = (st, t) => (st.w / 2) * (1 - 0.36 * t);
  // 창: 낮에는 한 단계 밝은 잉크, 밤에는 몇 칸만 불이 켜진다
  const windowFill = (seed) => (night ? (seededNoise(seed) > 0.42 ? pal.light : pal.mid) : pal.mid);

  // 연기: 목판화 구름처럼 세 번 굽이치는 납작한 덩어리 + 아랫면 그늘 한 판
  // 밑동은 굴뚝 구멍 너비(b)만큼 벌리고 굴뚝 꼭대기 테 안쪽에서 시작한다 → 연기가 굴뚝 입구에 꼭 맞는다
  // [a, c, t]: 첫째·둘째 봉우리가 솟는 정도와 꼬리가 늘어나는 정도. 이 값을 바꿔 가며 연기가 피어오르게 한다
  const plumePath = (cx, top, s, b, [a, c, t] = [0, 0, 0]) => {
    const p = (dx, dy) => `${cx + dx * s},${top - dy * s}`;
    return `M${cx - b},${top + 5} L${cx - b},${top} C${p(-12, 30)} ${p(8, 60)} ${p(44, 62)} C${p(50, 90 + a)} ${p(98, 100 + a)} ${p(122, 78 + (a + c) / 4)} C${p(152, 106 + c)} ${p(216, 106 + c)} ${p(230 + t / 2, 72 + c / 4)} C${p(266 + t, 86)} ${p(306 + t, 64)} ${p(300 + t, 42)} C${p(252 + t / 2, 28)} ${p(192, 40)} ${p(150, 33)} C${p(100, 25)} ${p(40, 34)} ${cx + b},${top} L${cx + b},${top + 5} Z`;
  };
  const plumeShadePath = (cx, top, s, [, , t] = [0, 0, 0]) => {
    const p = (dx, dy) => `${cx + dx * s},${top - dy * s}`;
    return `M${p(40, 44)} C${p(90, 52)} ${p(120, 44)} ${p(150, 52)} C${p(200, 64)} ${p(250 + t / 2, 52)} ${p(300 + t, 42)} C${p(252 + t / 2, 28)} ${p(192, 40)} ${p(150, 33)} C${p(100, 25)} ${p(60, 32)} ${p(40, 44)} Z`;
  };
  // 꼬리 끝에서 떨어져 나가는 작은 연기 덩이
  const plumePuffPath = (cx, top, s) => {
    const x = cx + 286 * s, y = top - 44 * s, q = (v) => v * s;
    return `M${x},${y} c${q(-10)},0 ${q(-10)},${q(-12)} ${q(2)},${q(-12)} c${q(3)},${q(-12)} ${q(24)},${q(-14)} ${q(31)},${q(-4)} c${q(12)},${q(-5)} ${q(24)},${q(5)} ${q(17)},${q(12)} c${q(5)},${q(2)} ${q(2)},${q(7)} ${q(-5)},${q(7)} Z`;
  };
  const PLUME_FRAMES = [[0, 0, 0], [13, -9, 18], [-7, 12, 6], [0, 0, 0]];
  const plumeAnim = (values, dur) => (
    <animate attributeName="d" dur={`${dur}s`} repeatCount="indefinite" calcMode="spline" keyTimes="0;0.34;0.68;1" keySplines="0.4 0 0.6 1;0.4 0 0.6 1;0.4 0 0.6 1" values={values.join(';')} />
  );
  const stacks = SCENE_STACKS.map((st) => ({ ...st, hh: Math.round(st.h * stackScale) }));
  const tufts = compact ? SCENE_TUFTS.filter((_, i) => i % 2 === 0) : SCENE_TUFTS;
  const cattails = compact ? SCENE_CATTAILS.filter((_, i) => i % 2 === 0) : SCENE_CATTAILS;
  const flareTop = G - SCENE_FLARE.h * stackScale;

  return (
    <svg className="skyline-svg" viewBox="0 0 1600 520" preserveAspectRatio="xMidYMax slice" aria-hidden="true">
      <defs>
        {/* 손으로 오린 가장자리: 윤곽을 살짝 흔든다 */}
        <filter id={id('cut')} x="-2%" y="-2%" width="104%" height="104%">
          <feTurbulence type="fractalNoise" baseFrequency="0.02" numOctaves="2" seed="7" result="n" />
          <feDisplacementMap in="SourceGraphic" in2="n" scale={compact ? 1.4 : 2} xChannelSelector="R" yChannelSelector="G" />
        </filter>
      </defs>

      {/* 먼 산 두 판 */}
      <g filter={cut}>
        <path d="M0,356 L90,330 L170,342 L260,300 L340,328 L420,312 L520,344 L640,322 L760,350 L900,318 L1010,340 L1120,296 L1230,332 L1330,306 L1450,338 L1540,320 L1600,330 L1600,520 L0,520 Z" fill={pal.ridge1} />
        <path d="M0,392 L120,372 L250,384 L360,360 L470,382 L600,396 L1010,396 L1130,372 L1260,350 L1380,366 L1480,344 L1600,358 L1600,520 L0,520 Z" fill={pal.ridge2} />
        {/* 먼 공단: 굴뚝, 낮은 건물, 탱크 줄 */}
        <g fill={pal.far}>
          {SCENE_FAR_STACKS.map((st, i) => <rect key={`far-${i}`} x={st.x - st.w / 2} y={G - st.h} width={st.w} height={st.h} />)}
          <path d={`M1400,${G} L1400,${G - 30} L1440,${G - 40} L1440,${G - 30} L1530,${G - 30} L1530,${G - 18} L1600,${G - 18} L1600,${G} Z M40,${G} L40,${G - 22} L84,${G - 22} L84,${G - 30} L150,${G - 30} L150,${G} Z`} />
          {[1540, 1566].map((x) => <path key={x} d={`M${x},${G} L${x},${G - 24} Q${x + 11},${G - 32} ${x + 22},${G - 24} L${x + 22},${G} Z`} />)}
        </g>
      </g>
      {/* 먼 송전탑과 전선: 전선의 양 끝은 허공에서 끊기지 않게 왼쪽은 탱크 뒤로, 오른쪽은 먼 공장 굴뚝까지 */}
      {!compact && (
        <g stroke={pal.far} fill="none" strokeWidth="1.2" strokeLinecap="round">
          {[[1180, 66], [1272, 60]].map(([x, h]) => (
            <path key={x} d={`M${x - 9},${G - 22} L${x - 2},${G - 22 - h} L${x + 2},${G - 22 - h} L${x + 9},${G - 22} M${x - 12},${G - 22 - h + 12} L${x + 12},${G - 22 - h + 12} M${x - 9},${G - 22 - h + 24} L${x + 9},${G - 22 - h + 24} M${x - 6},${G - 40} L${x + 6},${G - 52} M${x + 6},${G - 40} L${x - 6},${G - 52}`} />
          ))}
          <path d={`M1040,${G - 40} Q1120,${G - 56} 1168,${G - 76} M1192,${G - 76} Q1230,${G - 60} 1260,${G - 70} M1284,${G - 70} Q1360,${G - 50} 1452,${G - 96}`} strokeWidth="0.8" />
        </g>
      )}

      {/* 연기 (굴뚝 뒤) */}
      {stacks.filter((st) => st.plume > 0).map((st, i) => {
        const s = st.plume * (compact ? 0.7 : 1), top = G - st.hh, b = Math.max(3, halfAt(st, 1) - 1.5);
        return (
          <g key={`plume-${i}`} className="skyline-plume" style={{ '--plume-duration': `${6 + i * 2}s`, '--plume-delay': `-${i * 3}s`, transformOrigin: `${st.x}px ${top}px` }}>
            {/* 꼬리에서 떨어져 바람에 실려 가며 옅어지는 덩이 */}
            <g opacity="0">
              <path d={plumePuffPath(st.x, top, s)} fill={pal.plume} />
              <animateTransform attributeName="transform" type="translate" values={`0 0;${150 * s} ${-18 * s}`} dur={`${9 + i * 2}s`} begin={`-${i * 4}s`} repeatCount="indefinite" />
              <animate attributeName="opacity" values="0;0.9;0.75;0" keyTimes="0;0.12;0.55;1" dur={`${9 + i * 2}s`} begin={`-${i * 4}s`} repeatCount="indefinite" />
            </g>
            <path d={plumePath(st.x, top, s, b)} fill={pal.plume}>
              {plumeAnim(PLUME_FRAMES.map((v) => plumePath(st.x, top, s, b, v)), 7 + i * 2)}
            </path>
            <path d={plumeShadePath(st.x, top, s)} fill={pal.plumeShade}>
              {plumeAnim(PLUME_FRAMES.map((v) => plumeShadePath(st.x, top, s, v)), 7 + i * 2)}
            </path>
          </g>
        );
      })}

      {/* 공단: 잉크 한 판 + 왼쪽 밝은 면 한 판 */}
      <g filter={cut}>
        {/* 굴뚝으로 들어가는 연도(덕트): 옆에 붙은 상자만 있으면 떠 보인다 → 땅까지 내려오는 기둥 덕트로 잇는다 */}
        <path d={`M664,${G - 72} L684,${G - 72} L684,${G - 54} L676,${G - 54} L676,${G} L666,${G} L666,${G - 54} L664,${G - 54} Z M744,${G - 66} L762,${G - 66} L762,${G - 50} L755,${G - 50} L755,${G} L746,${G} L746,${G - 50} L744,${G - 50} Z M326,${G - 27} L354,${G - 27} L354,${G - 15} L326,${G - 15} Z`} fill={pal.ink} />
        {SCENE_SILOS.map((sl, i) => (
          <g key={`silo-${i}`}>
            <path d={`M${sl.x},${G} L${sl.x},${G - sl.h + 10} L${sl.x + sl.w / 2},${G - sl.h} L${sl.x + sl.w},${G - sl.h + 10} L${sl.x + sl.w},${G} Z`} fill={pal.ink} />
            <path d={`M${sl.x},${G} L${sl.x},${G - sl.h + 10} L${sl.x + 6},${G - sl.h + 6} L${sl.x + 6},${G} Z`} fill={pal.mid} />
          </g>
        ))}
        {SCENE_HALLS.map((f, i) => {
          const tw = f.teeth ? f.w / f.teeth : 0;
          const roof = f.teeth
            ? Array.from({ length: f.teeth }).map((_, k) => `L${f.x + k * tw},${G - f.h - 16} L${f.x + (k + 1) * tw},${G - f.h}`).join(' ')
            : `L${f.x},${G - f.h} L${f.x + f.w},${G - f.h}`;
          return <path key={`hall-${i}`} d={`M${f.x},${G} L${f.x},${G - f.h} ${roof} L${f.x + f.w},${G} Z`} fill={pal.ink} />;
        })}
        {/* 낮은 건물 지붕의 환기구와 굴뚝관 */}
        <path d={`M372,${G - 30} L372,${G - 38} L386,${G - 38} L386,${G - 30} Z M440,${G - 30} L440,${G - 52} L447,${G - 52} L447,${G - 30} Z M436,${G - 54} L451,${G - 54} L451,${G - 51} L436,${G - 51} Z`} fill={pal.ink} />
        {SCENE_TANKS.map((t, i) => (
          <g key={`tank-${i}`}>
            <path d={`M${t.x},${G} L${t.x},${G - t.h + 8} Q${t.x + t.w / 2},${G - t.h - 8} ${t.x + t.w},${G - t.h + 8} L${t.x + t.w},${G} Z`} fill={pal.ink} />
            <path d={`M${t.x},${G} L${t.x},${G - t.h + 8} Q${t.x + t.w * 0.14},${G - t.h + 2} ${t.x + t.w * 0.3},${G - t.h - 1} L${t.x + t.w * 0.3},${G} Z`} fill={pal.mid} />
          </g>
        ))}
        {SCENE_COLUMNS.map((c, i) => (
          <g key={`col-${i}`}>
            <path d={`M${c.x},${G} L${c.x},${G - c.h + c.w / 2} A${c.w / 2},${c.w / 2} 0 0 1 ${c.x + c.w},${G - c.h + c.w / 2} L${c.x + c.w},${G} Z`} fill={pal.ink} />
            <path d={`M${c.x},${G} L${c.x},${G - c.h + c.w / 2} Q${c.x + 1},${G - c.h + 3} ${c.x + 4},${G - c.h + 1} L${c.x + 4},${G} Z`} fill={pal.mid} />
          </g>
        ))}
        {stacks.map((st, i) => {
          const top = G - st.hh, ht = halfAt(st, 1);
          return (
            <g key={`stack-${i}`}>
              <path d={`M${st.x - st.w / 2 - 4},${G} L${st.x - st.w / 2 - 4},${G - 10} L${st.x + st.w / 2 + 4},${G - 10} L${st.x + st.w / 2 + 4},${G} Z`} fill={pal.ink} />
              <path d={`M${st.x - st.w / 2},${G} L${st.x - ht},${top} L${st.x + ht},${top} L${st.x + st.w / 2},${G} Z`} fill={pal.ink} />
              <path d={`M${st.x - st.w / 2},${G} L${st.x - ht},${top} L${st.x - ht * 0.3},${top} L${st.x - st.w * 0.16},${G} Z`} fill={pal.mid} />
            </g>
          );
        })}
      </g>
      {/* 굴뚝 띠와 꼭대기 테: 가장자리를 흔드는 필터 밖에서 그려 반듯한 수평선으로 */}
      {stacks.map((st, i) => {
        const top = G - st.hh, ht = halfAt(st, 1);
        return (
          <g key={`stack-band-${i}`}>
            {[14, 34].map((dy) => {
              const h0 = halfAt(st, 1 - dy / st.hh) + 0.8, h1 = halfAt(st, 1 - (dy + 9) / st.hh) + 0.8;
              return <path key={dy} d={`M${st.x - h0},${top + dy} L${st.x + h0},${top + dy} L${st.x + h1},${top + dy + 9} L${st.x - h1},${top + dy + 9} Z`} fill={pal.band} />;
            })}
            <rect x={st.x - ht - 3.5} y={top - 2} width={ht * 2 + 7} height="6" fill={pal.ink} />
          </g>
        );
      })}

      {/* 건물 창·문 (또렷한 사각형) */}
      <g>
        {Array.from({ length: 9 }).map((_, k) => <rect key={`wa-${k}`} x={528 + k * 15} y={G - 34} width="9" height="7" fill={windowFill(k * 3 + 1)} />)}
        <rect x="532" y={G - 18} width="22" height="18" fill={pal.mid} />
        <path d={`M543,${G - 18} L543,${G}`} stroke={pal.ink} strokeWidth="1" />
        {Array.from({ length: 6 }).map((_, k) => <rect key={`wb-${k}`} x={362 + k * 14} y={G - 22} width="7" height="5" fill={windowFill(k * 5 + 2)} />)}
        <rect x="456" y={G - 14} width="16" height="14" fill={pal.mid} />
      </g>

      {/* 가는 선: 난간·사다리·테두리·배관·울타리 (선은 흔들지 않고 또렷하게) */}
      <g stroke={pal.ink} fill="none" strokeLinecap="round">
        {stacks.map((st, i) => {
          const topF = st.plat[st.plat.length - 1];
          return (
            <g key={`st-line-${i}`}>
              {st.plat.map((f) => {
                const y = G - st.hh * f, hw = halfAt(st, f) + 9;
                return (
                  <g key={f}>
                    <path d={`M${st.x - hw},${y} L${st.x + hw},${y}`} strokeWidth="3" />
                    <path d={`M${st.x - hw},${y - 9} L${st.x + hw},${y - 9} M${st.x - hw},${y - 4.5} L${st.x + hw},${y - 4.5}`} strokeWidth="0.9" />
                    <path d={Array.from({ length: Math.floor((hw * 2) / 7) + 1 }).map((_, k) => `M${st.x - hw + k * 7},${y} L${st.x - hw + k * 7},${y - 9}`).join(' ')} strokeWidth="0.9" />
                    <path d={`M${st.x - hw},${y + 2} L${st.x - hw + 9},${y + 13} M${st.x + hw},${y + 2} L${st.x + hw - 9},${y + 13}`} strokeWidth="1.2" />
                  </g>
                );
              })}
              {/* 사다리: 오른쪽 면을 따라 맨 위 작업대까지, 등받이 고리 눈금 */}
              <path d={`M${st.x + st.w / 2 + 2},${G - 10} L${st.x + halfAt(st, topF) + 2},${G - st.hh * topF}`} strokeWidth="0.9" />
              {!compact && <path d={Array.from({ length: Math.floor((st.hh * topF) / 14) }).map((_, k) => { const t = (k * 14 + 16) / st.hh; return `M${st.x + halfAt(st, t) + 2},${G - st.hh * t} l4,0`; }).join(' ')} strokeWidth="0.8" />}
              {/* 이음 띠와 피뢰침 */}
              {!compact && [0.2, 0.36].map((f) => <path key={f} d={`M${st.x - halfAt(st, f)},${G - st.hh * f} L${st.x + halfAt(st, f)},${G - st.hh * f}`} stroke={pal.mid} strokeWidth="1" />)}
              <path d={`M${st.x + halfAt(st, 1) - 2},${G - st.hh} l0,-12`} strokeWidth="0.9" />
            </g>
          );
        })}
        {/* 탱크: 지붕 난간, 나선 계단, 몸통 띠 */}
        {SCENE_TANKS.map((t, i) => (
          <g key={`tank-line-${i}`}>
            <path d={`M${t.x + 2},${G - t.h + 1} L${t.x + t.w - 2},${G - t.h + 1}`} strokeWidth="0.9" />
            {!compact && <path d={Array.from({ length: Math.floor(t.w / 8) }).map((_, k) => `M${t.x + 4 + k * 8},${G - t.h + 1} l0,${k < 2 || k > t.w / 8 - 3 ? 6 : 3}`).join(' ')} strokeWidth="0.7" />}
            <path d={`M${t.x + t.w * 0.36},${G} L${t.x + t.w - 3},${G - t.h + 10}`} stroke={pal.mid} strokeWidth="1.6" />
            <path d={`M${t.x + t.w * 0.3},${G - t.h * 0.45} L${t.x + t.w},${G - t.h * 0.45}`} stroke={pal.mid} strokeWidth="0.8" />
          </g>
        ))}
        {/* 증류탑: 층마다 작업대, 꼭대기에서 휘어 내려오는 배관. 배관은 허공에서 끊기지 않게 옆 탑(첫째)이나 아래 배관 받침대까지 잇는다 */}
        {SCENE_COLUMNS.map((c, i) => (
          <g key={`col-line-${i}`}>
            {[0.34, 0.62, 0.86].map((f) => (
              <path key={f} d={`M${c.x - 5},${G - c.h * f} L${c.x + c.w + 5},${G - c.h * f} M${c.x - 5},${G - c.h * f - 6} L${c.x + c.w + 5},${G - c.h * f - 6} M${c.x - 5},${G - c.h * f} l0,-6 M${c.x + c.w + 5},${G - c.h * f} l0,-6`} strokeWidth={1} />
            ))}
            <path d={`M${c.x + c.w / 2},${G - c.h} l0,-8 q0,-5 6,-5 l${c.w / 2 + 2},0 q5,0 5,5 L${c.x + c.w + 13},${i === 0 ? G - SCENE_COLUMNS[1].h + 8 : G - 22}`} strokeWidth="1.3" />
          </g>
        ))}
        {/* 사일로 위 통로: 지붕 꼭대기에 얹힌 바닥판 + 난간, 왼쪽 끝으로 내려오는 사다리 */}
        <path d={`M216,${G - 74.5} L286,${G - 74.5}`} strokeWidth="2.2" />
        <path d={`M216,${G - 82} L286,${G - 82} ${[0, 1, 2, 3, 4, 5, 6, 7].map((k) => `M${216 + k * 10},${G - 74} l0,-8`).join(' ')}`} strokeWidth="0.9" />
        {!compact && <path d={`M211,${G} L211,${G - 76} L216,${G - 76} ${[0, 1, 2, 3, 4, 5, 6, 7].map((k) => `M211,${G - 8 - k * 9} l3,0`).join(' ')}`} strokeWidth="0.8" />}
        {/* 배관 받침대: 건물~큰 굴뚝, 증류탑~탱크 */}
        {!compact && <path d={`M586,${G - 34} L690,${G - 34} M586,${G - 28} L690,${G - 28} ${[0, 1, 2, 3].map((k) => `M${596 + k * 28},${G - 34} L${596 + k * 28},${G}`).join(' ')}`} strokeWidth="1.6" />}
        {!compact && <path d={`M880,${G - 22} L1010,${G - 22} M880,${G - 17} L1010,${G - 17} ${[0, 1, 2, 3, 4].map((k) => `M${888 + k * 28},${G - 22} l0,22`).join(' ')} M936,${G - 22} l0,-9 l14,0 l0,9`} strokeWidth="1.3" />}
        {/* 큰 굴뚝 버팀줄 */}
        {!compact && <path d={`M${SCENE_STACKS[0].x + 60},${G} L${SCENE_STACKS[0].x + halfAt(SCENE_STACKS[0], 0.82) + 6},${G - SCENE_STACKS[0].h * 0.82}`} strokeWidth="0.8" />}
        {/* 플레어 스택: 가는 철탑 */}
        <path d={`M${SCENE_FLARE.x - 12},${G} L${SCENE_FLARE.x - 2},${flareTop} M${SCENE_FLARE.x + 12},${G} L${SCENE_FLARE.x + 2},${flareTop} ${Array.from({ length: compact ? 5 : 9 }).map((_, k, arr) => {
          const n = arr.length, y0 = G - ((G - flareTop) * k) / n, y1 = G - ((G - flareTop) * (k + 1)) / n;
          const w0 = 12 - (10 * k) / n, w1 = 12 - (10 * (k + 1)) / n;
          return `M${SCENE_FLARE.x - w0},${y0} L${SCENE_FLARE.x + w1},${y1} M${SCENE_FLARE.x + w0},${y0} L${SCENE_FLARE.x - w1},${y1} M${SCENE_FLARE.x - w1},${y1} L${SCENE_FLARE.x + w1},${y1}`;
        }).join(' ')}`} strokeWidth="1" />
        <path d={`M${SCENE_FLARE.x},${G} L${SCENE_FLARE.x},${flareTop - 8}`} strokeWidth="2.2" />
        {/* 물가 울타리와 가로등 */}
        {!compact && <path d={`M190,${G - 9} L1310,${G - 9} ${Array.from({ length: 57 }).map((_, k) => `M${190 + k * 20},${G} l0,-9`).join(' ')}`} strokeWidth="0.7" opacity="0.8" />}
        {!compact && [498, 804, 1000, 1306].map((x) => <path key={x} d={`M${x},${G} l0,-26 q0,-4 5,-4 l4,0`} strokeWidth="1.1" />)}
      </g>

      {/* 플레어 불꽃, 밤의 불빛과 경고등 */}
      <path className="skyline-flare" style={{ transformOrigin: `${SCENE_FLARE.x}px ${flareTop - 8}px` }} d={`M${SCENE_FLARE.x},${flareTop - 8} q-8,-10 0,-24 q2,8 6,11 q4,6 -6,13 Z`} fill={night ? pal.light : pal.band} />
      <path className="skyline-flare-core" style={{ transformOrigin: `${SCENE_FLARE.x}px ${flareTop - 8}px` }} d={`M${SCENE_FLARE.x + 0.5},${flareTop - 8} q-3.5,-5 0,-11 q1,3 2.6,5 q1.6,3 -2.6,6 Z`} fill={pal.plume} />
      {night && (
        <g fill={pal.light}>
          {[[1024, 30], [1060, 30], [1132, 30], [1190, 30], [1240, 22], [844, 60], [868, 44], [968, 52], [1416, 16], [1500, 12], [70, 10], [224, 40], [276, 40]].map(([x, dy], i) => (
            <rect key={`win-${i}`} x={x} y={G - dy} width="4" height="4" />
          ))}
          {!compact && [498, 804, 1000, 1306].map((x) => <rect key={`lamp-${x}`} x={x + 6} y={G - 31} width="5" height="3" />)}
          {stacks.map((st, i) => st.plat.map((f) => <rect key={`pl-${i}-${f}`} x={st.x - halfAt(st, f) - 9} y={G - st.hh * f - 14} width="3" height="3" />))}
        </g>
      )}
      {pal.beacon && stacks.map((st, i) => (
        <circle key={`beacon-${i}`} className="skyline-beacon" cx={st.x} cy={G - st.hh - 6} r="2.6" fill={pal.beacon} style={{ '--beacon-delay': `-${i * 0.7}s` }} />
      ))}

      {/* 물: 한 판의 색면 위에 붓으로 그은 가로 획과 비친 그림자 */}
      <rect x="0" y={G} width="1600" height="70" fill={pal.water} />
      <g fill={pal.ink} opacity="0.3">
        {stacks.map((st, i) => <path key={`refl-${i}`} d={`M${st.x - st.w / 2},${G} L${st.x + st.w / 2},${G} L${st.x + st.w * 0.3},${G + Math.min(40, st.hh * 0.11)} L${st.x - st.w * 0.3},${G + Math.min(40, st.hh * 0.11)} Z`} />)}
        {SCENE_TANKS.map((t, i) => <path key={`reflt-${i}`} d={`M${t.x},${G} L${t.x + t.w},${G} L${t.x + t.w - 6},${G + 9} L${t.x + 6},${G + 9} Z`} />)}
        {SCENE_HALLS.map((f, i) => <path key={`reflh-${i}`} d={`M${f.x},${G} L${f.x + f.w},${G} L${f.x + f.w - 5},${G + 7} L${f.x + 5},${G + 7} Z`} />)}
      </g>
      <g stroke={pal.stroke} strokeLinecap="round" fill="none">
        <path d={`M120,${G + 9} L330,${G + 9} M560,${G + 15} L860,${G + 15} M980,${G + 8} L1190,${G + 8} M1280,${G + 18} L1470,${G + 18}`} strokeWidth="2.2" />
        <path d={`M640,${G + 23} L760,${G + 23} M260,${G + 24} L420,${G + 24} M1040,${G + 27} L1150,${G + 27} M420,${G + 5} L500,${G + 5} M1350,${G + 6} L1420,${G + 6}`} strokeWidth="1.2" />
      </g>

      {/* 오리: 봄·여름에는 어미 뒤로 새끼들이 한 줄로 따라가고, 가을·겨울에는 다 자란 오리만 지나간다. 반대쪽으로 가는 한 쌍도 있다 */}
      {[
        { y: G + 21, dur: 170, delay: -60, dir: 1, sizes: warm ? [1, 0.55, 0.55, 0.5, 0.55] : [1, 0.9, 0.86] },
        { y: G + 12, dur: 210, delay: -150, dir: -1, sizes: [0.8, 0.8] },
      ].slice(0, compact ? 1 : 2).map((flock, fi) => (
        <g key={`ducks-${fi}`}>
          <g transform={`translate(0 ${flock.y}) scale(${flock.dir} 1)`}>
            {flock.sizes.map((sz, k) => {
              const x = -flock.sizes.slice(0, k).reduce((sum, v) => sum + 14 + v * 22, 0);
              return (
                <g key={k} transform={`translate(${x} 0) scale(${sz})`}>
                  <path d="M-34,3.5 L-17,3.5 M-28,0.5 L-18,1.5" stroke={pal.stroke} strokeWidth={1.4 / sz} strokeLinecap="round" fill="none" />
                  <path d="M-12,0 L-16,-6 L-9,-2.5 Q-2,-4.5 4,-2.5 L4,-9 a4.3,4.3 0 1 1 6.6,3.6 L10.6,-2 Q12,3.5 6,4 L-8,4 Q-12,3.2 -12,0 Z" fill={pal.bank} />
                  <path d="M11.4,-10 l5.6,1.2 l-5.4,1.8 Z" fill={pal.band} />
                </g>
              );
            })}
          </g>
          <animateMotion dur={`${flock.dur}s`} begin={`${flock.delay}s`} repeatCount="indefinite" path="M-140,0 L1740,0" keyPoints={flock.dir > 0 ? '0;1' : '1;0'} keyTimes="0;1" calcMode="linear" />
        </g>
      ))}

      {/* 수달(사철): 둑 앞 물길을 따라 헤엄치다가 이따금 잠수해서 조금 앞에서 다시 올라온다 */}
      {!compact && (() => {
        const scale = 0.62;
        if (stillScene) return <g transform={`translate(900 ${G + 33}) scale(-${scale} ${scale})`}>{renderSceneOtterSwim(pal)}</g>;
        const cycle = { dur: '23s', begin: '-4s', repeatCount: 'indefinite', calcMode: 'discrete' };
        return (
          <g>
            <animateMotion dur="118s" begin="-52s" repeatCount="indefinite" calcMode="linear" path={`M1680,${G + 33} L120,${G + 33}`} />
            <g transform={`scale(-${scale} ${scale})`}>
              <g>
                <animate attributeName="opacity" values="1;0;1" keyTimes="0;0.6;0.86" {...cycle} />
                {renderSceneOtterSwim(pal)}
              </g>
              <g opacity="0">
                <animate attributeName="opacity" values="0;1;0" keyTimes="0;0.6;0.645" {...cycle} />
                {renderSceneOtterDive(pal)}
              </g>
              {/* 물속에 있는 동안: 들어간 자리에 잔물결만 남는다 */}
              <g opacity="0">
                <animate attributeName="opacity" values="0;1;0" keyTimes="0;0.645;0.72" {...cycle} />
                <path d="M-16,1.5 L16,1.5 M-8,4.5 L10,4.5" stroke={pal.stroke} strokeWidth="1.8" strokeLinecap="round" fill="none" />
              </g>
            </g>
          </g>
        );
      })()}

      {/* 앞 둑: 뒷줄 풀(한 단계 밝게) → 어두운 땅 → 앞줄 풀·부들·들꽃·돌 */}
      <path d={tufts.filter((t) => t.back).map((t, i) => sceneTuft(t.x, t.size * 1.25, i * 17 + 5)).join(' ')} fill={pal.ink} transform="translate(0 -3)" />
      <g filter={cut}>
        <path d={`M${SCENE_BANK.map(([x, dy]) => `${x},${G + dy}`).join(' L')} L1600,580 L0,580 Z`} fill={pal.bank} />
      </g>
      {/* 너구리·오소리(사철): 둑 위를 건너 풀숲에서 풀숲으로. 풀숲 속에 있는 동안은 보이지 않는다 */}
      {[
        { key: 'raccoon', show: true, dur: 168, begin: compact ? -70 : -9, scale: 0.62, legH: 15, legs: [[-13, 'a'], [-6.6, 'b'], [2.4, 'b'], [8.4, 'a']], art: renderSceneRaccoon, stillX: 1010 },
        { key: 'badger', show: !compact, dur: 214, begin: -150, scale: 0.6, legH: 13, legs: [[-19, 'a'], [-12.6, 'b'], [2.4, 'b'], [8.6, 'a']], art: renderSceneBadger, stillX: 560 },
      ].filter((walker) => walker.show).map((walker) => {
        const timing = { dur: `${walker.dur}s`, begin: `${walker.begin}s`, repeatCount: 'indefinite' };
        const figure = (
          <g style={{ '--trot': `${sceneWalkerStep(walker).toFixed(3)}s` }}>
            {/* 다리는 한 짝씩 따로: 저마다 제 엉덩이·어깨(다리 맨 위)를 축으로 움직이고, 대각선 짝끼리 같이 나간다. 먼 쪽 다리는 살짝 옅다 */}
            {walker.legs.map(([x, pair], k) => (
              <path key={x} className={stillScene ? undefined : `skyline-trot-${pair}`} d={sceneWalkerLeg(x, walker.legH)} fill={pal.bank} opacity={k % 2 === 1 ? 0.7 : 1} />
            ))}
            <g className={stillScene ? undefined : 'skyline-trot-bob'}><g transform="translate(0 -3.4)">{walker.art(pal, !stillScene)}</g></g>
          </g>
        );
        if (stillScene) return <g key={walker.key} transform={`translate(${walker.stillX} ${sceneBankY(walker.stillX) + 0.5}) scale(-${walker.scale} ${walker.scale})`}>{figure}</g>;
        return (
          <g key={walker.key}>
            <animateMotion {...timing} calcMode="linear" path={SCENE_WALK_TRACK.path} keyPoints={SCENE_WALK_TRACK.keyPoints} keyTimes={SCENE_WALK_TRACK.keyTimes} />
            {/* 갈 때는 왼쪽 보는 그림, 올 때는 오른쪽 보는 그림만 보인다 (늘 걷는 쪽을 본다) */}
            <g opacity="0" transform={`scale(-${walker.scale} ${walker.scale})`}>
              <animate attributeName="opacity" calcMode="discrete" values="0;1;0;0;0" keyTimes="0;0.04;0.4;0.54;0.92" {...timing} />
              {figure}
            </g>
            <g opacity="0" transform={`scale(${walker.scale})`}>
              <animate attributeName="opacity" calcMode="discrete" values="0;0;0;1;0" keyTimes="0;0.04;0.4;0.54;0.92" {...timing} />
              {figure}
            </g>
          </g>
        );
      })}
      {/* 개구리(봄·여름): 둑 위를 뛰어 왼쪽·오른쪽 풀숲 사이를 오간다. 앞줄 풀보다 먼저 그려 풀숲에 들어가면 가려진다 */}
      {warm && SCENE_FROG_TRACKS.slice(0, compact ? 1 : SCENE_FROG_TRACKS.length).map((frog, i) => {
        const timing = { dur: `${frog.dur.toFixed(2)}s`, begin: `-${(frog.dur * frog.phase).toFixed(2)}s`, repeatCount: 'indefinite' };
        const sitting = (
          <g>
            <g transform="translate(11.5 -7.5)"><circle className="skyline-frog-sac" cx="3.6" cy="1.2" r="5.2" fill={pal.plume} style={{ '--frog-duration': `${frog.croak}s`, '--frog-delay': `-${i * 3}s` }} /></g>
            <path d={SCENE_FROG_SIT} fill={pal.bank} />
            <path d="M-13,-1.5 Q-10,-10 -3,-7.5 Q1,-6 1,-4" stroke={pal.water} strokeWidth="0.9" strokeLinecap="round" fill="none" opacity="0.55" />
            <circle cx="6.8" cy="-19" r="1.5" fill={pal.water} />
          </g>
        );
        const leaping = (
          <>
            <path d={SCENE_FROG_LEAP} fill={pal.bank} />
            <circle cx="8.6" cy="-14.4" r="1.5" fill={pal.water} />
          </>
        );
        if (stillScene) return <g key={`frog-${i}`} transform={`translate(${i === 0 ? 692 : 1186} ${sceneBankY(i === 0 ? 692 : 1186) + 2}) scale(${frog.size})`}>{sitting}</g>;
        return (
          <g key={`frog-${i}`}>
            <animateMotion {...timing} calcMode="linear" path={frog.path} keyPoints={frog.motion.keyPoints} keyTimes={frog.motion.keyTimes} />
            <g transform={`scale(${frog.size})`}>
              <g>
                {/* 돌아올 때는 왼쪽을 본다 */}
                <animateTransform attributeName="transform" type="scale" calcMode="discrete" values="1 1;-1 1" keyTimes={`0;${frog.turn}`} {...timing} />
                <g>{sitting}<animate attributeName="opacity" calcMode="discrete" values={frog.sit.values} keyTimes={frog.sit.keyTimes} {...timing} /></g>
                <g opacity="0" transform="rotate(-26)">{leaping}<animate attributeName="opacity" calcMode="discrete" values={frog.up.values} keyTimes={frog.up.keyTimes} {...timing} /></g>
                <g opacity="0" transform="rotate(22)">{leaping}<animate attributeName="opacity" calcMode="discrete" values={frog.down.values} keyTimes={frog.down.keyTimes} {...timing} /></g>
              </g>
            </g>
          </g>
        );
      })}
      <g fill={pal.bank}>
        <path d={tufts.filter((t) => !t.back).map((t, i) => sceneTuft(t.x, t.size, i * 13 + 3)).join(' ')} />
        {!compact && [[468, 9, 4], [486, 6, 3], [826, 10, 4], [1108, 8, 3.5], [1126, 5, 2.5]].map(([x, rx, ry]) => (
          <ellipse key={`stone-${x}`} cx={x} cy={sceneBankY(x) + 1} rx={rx} ry={ry} />
        ))}
      </g>
      <g stroke={pal.bank} fill="none" strokeLinecap="round">
        {cattails.map((c, i) => {
          const y = sceneBankY(c.x) + 4, tx = c.x + c.lean, ty = y - c.h;
          return (
            <g key={`cattail-${i}`}>
              <path d={`M${c.x},${y} Q${c.x + c.lean * 0.2},${y - c.h * 0.6} ${tx},${ty}`} strokeWidth="1.4" />
              <path d={`M${c.x + c.lean * 0.62},${y - c.h * 0.84} L${c.x + c.lean * 0.86},${y - c.h * 0.95}`} strokeWidth="4.6" />
            </g>
          );
        })}
        {!compact && [[150, 44], [176, 36], [1402, 40], [330, 26]].map(([x, h], i) => {
          const y = sceneBankY(x) + 4;
          return (
            <g key={`umbel-${i}`}>
              <path d={`M${x},${y} L${x + 3},${y - h} M${x + 3},${y - h} l-6,-7 M${x + 3},${y - h} l1,-9 M${x + 3},${y - h} l7,-6`} strokeWidth="1" />
              <path d={`M${x - 3},${y - h - 7} l0,0 M${x + 4},${y - h - 9} l0,0 M${x + 10},${y - h - 6} l0,0`} strokeWidth="3.4" />
            </g>
          );
        })}
      </g>
      {/* 나비(봄): 흰 날개를 팔랑이며 풀숲 둘레를 맴돈다 */}
      {season === 'spring' && SCENE_BUTTERFLIES.slice(0, compact ? 2 : SCENE_BUTTERFLIES.length).map((bf, i) => (
        <g key={`butterfly-${i}`} transform={`translate(${bf.x} ${sceneBankY(bf.x) - bf.up})`}>
          <g className="skyline-flutter" style={{ '--flutter-duration': `${bf.dur}s`, '--flutter-delay': `-${bf.delay}s` }}>
            <g className="skyline-wingbeat" style={{ '--beat': `${bf.beat}s` }}>
              <path d="M0,0 Q-6,-10 -9,-4 Q-10,2 -1,1 Q-6,6 -2,6 Q0,4 0,1 Q0,4 2,6 Q6,6 1,1 Q10,2 9,-4 Q6,-10 0,0 Z" fill={pal.plume} stroke={pal.bank} strokeWidth="0.5" />
            </g>
            <path d="M0,-3 L0,4" stroke={pal.bank} strokeWidth="1.1" strokeLinecap="round" />
          </g>
        </g>
      ))}
      {/* 잠자리(여름·가을): 붉은 몸, 맑은 날개. 한자리에 떠 있다가 휙 옮겨 간다 */}
      {(season === 'summer' || season === 'autumn') && SCENE_DRAGONFLIES.slice(0, compact ? 1 : SCENE_DRAGONFLIES.length).map((df, i) => (
        <g key={`dragonfly-${i}`} transform={`translate(${df.x} ${sceneBankY(df.x) - df.up}) scale(${df.dir} 1)`}>
          <g className="skyline-dart" style={{ '--dart-duration': `${df.dur}s`, '--dart-delay': `-${df.delay}s` }}>
            <path className="skyline-shimmer" d="M1,-0.6 L-6,-8.5 L-2.5,-9 Z M2.5,-0.6 L6,-9.5 L9.5,-8.5 Z" fill={pal.plume} />
            <path d="M-4,0 L12,0.6" stroke={pal.band} strokeWidth="1.5" strokeLinecap="round" />
            <circle cx="-4.4" cy="-0.2" r="1.7" fill={pal.band} />
          </g>
        </g>
      ))}
    </svg>
  );
};

const SHEET_THEMES = {
  flow: {
    selection: 'selection:bg-cyan-100',
    pageBg: 'bg-cyan-50',
    pageTint: 'bg-cyan-100/40',
    headerBorder: 'border-t-cyan-600',
    headerIcon: 'text-cyan-600',
    focusRing: 'focus:ring-cyan-500',
    primaryButton: 'bg-cyan-600 hover:bg-cyan-700',
    primaryButtonSoft: 'bg-cyan-600 hover:bg-cyan-500',
    accentText: 'text-cyan-400',
  },
  samplinglog: {
    selection: 'selection:bg-orange-100',
    pageBg: 'bg-orange-50',
    pageTint: 'bg-orange-100/40',
    headerBorder: 'border-t-orange-600',
    headerIcon: 'text-orange-600',
    focusRing: 'focus:ring-orange-500',
    primaryButton: 'bg-orange-600 hover:bg-orange-700',
    primaryButtonSoft: 'bg-orange-600 hover:bg-orange-500',
    accentText: 'text-orange-400',
  },
  dust: {
    selection: 'selection:bg-emerald-100',
    pageBg: 'bg-emerald-50',
    pageTint: 'bg-emerald-100/40',
    headerBorder: 'border-t-emerald-600',
    headerIcon: 'text-emerald-600',
    focusRing: 'focus:ring-emerald-500',
    primaryButton: 'bg-emerald-600 hover:bg-emerald-700',
    primaryButtonSoft: 'bg-emerald-600 hover:bg-emerald-500',
    accentText: 'text-emerald-400',
  },
  metal: {
    selection: 'selection:bg-yellow-100',
    pageBg: 'bg-yellow-50',
    pageTint: 'bg-yellow-100/50',
    headerBorder: 'border-t-yellow-500',
    headerIcon: 'text-yellow-600',
    focusRing: 'focus:ring-yellow-500',
    primaryButton: 'bg-yellow-600 hover:bg-yellow-700',
    primaryButtonSoft: 'bg-yellow-600 hover:bg-yellow-500',
    accentText: 'text-yellow-400',
  },
  mercury: {
    selection: 'selection:bg-blue-100',
    pageBg: 'bg-blue-50',
    pageTint: 'bg-blue-100/50',
    headerBorder: 'border-t-blue-600',
    headerIcon: 'text-blue-600',
    focusRing: 'focus:ring-blue-500',
    primaryButton: 'bg-blue-600 hover:bg-blue-700',
    primaryButtonSoft: 'bg-blue-600 hover:bg-blue-500',
    accentText: 'text-blue-300',
  },
  pahs: {
    selection: 'selection:bg-purple-100',
    pageBg: 'bg-purple-50',
    pageTint: 'bg-purple-100/50',
    headerBorder: 'border-t-purple-600',
    headerIcon: 'text-purple-600',
    focusRing: 'focus:ring-purple-500',
    primaryButton: 'bg-purple-600 hover:bg-purple-700',
    primaryButtonSoft: 'bg-purple-600 hover:bg-purple-500',
    accentText: 'text-purple-300',
  },
};

const THEME_OVERRIDE_CSS = `
.theme-metal [class*="bg-emerald-50"], .theme-metal [class*="bg-teal-50"], .theme-metal [class*="bg-cyan-50"] { background-color: #fbfaf6 !important; }
.theme-metal [class*="bg-emerald-100"], .theme-metal [class*="bg-teal-100"], .theme-metal [class*="bg-cyan-100"] { background-color: #f6f1df !important; }
.theme-metal [class*="bg-emerald-200"], .theme-metal [class*="bg-teal-200"], .theme-metal [class*="bg-cyan-200"] { background-color: #fde68a !important; }
.theme-metal [class*="bg-emerald-600"], .theme-metal [class*="bg-teal-600"], .theme-metal [class*="bg-cyan-600"] { background-color: #ca8a04 !important; }
.theme-metal [class*="bg-emerald-700"], .theme-metal [class*="bg-teal-700"], .theme-metal [class*="bg-cyan-700"] { background-color: #a16207 !important; }
.theme-metal [class*="text-emerald-"], .theme-metal [class*="text-teal-"], .theme-metal [class*="text-cyan-"] { color: #a16207 !important; }
.theme-metal [class*="border-emerald-"], .theme-metal [class*="border-teal-"], .theme-metal [class*="border-cyan-"] { border-color: #facc15 !important; }
.theme-metal [class*="focus:ring-emerald-500"]:focus { --tw-ring-color: rgb(234 179 8 / 0.55) !important; }

.theme-mercury [class*="bg-emerald-50"], .theme-mercury [class*="bg-teal-50"], .theme-mercury [class*="bg-cyan-50"] { background-color: #f7f9fc !important; }
.theme-mercury [class*="bg-emerald-100"], .theme-mercury [class*="bg-teal-100"], .theme-mercury [class*="bg-cyan-100"] { background-color: #edf2f9 !important; }
.theme-mercury [class*="bg-emerald-200"], .theme-mercury [class*="bg-teal-200"], .theme-mercury [class*="bg-cyan-200"] { background-color: #bfdbfe !important; }
.theme-mercury [class*="bg-emerald-600"], .theme-mercury [class*="bg-teal-600"], .theme-mercury [class*="bg-cyan-600"] { background-color: #2563eb !important; }
.theme-mercury [class*="bg-emerald-700"], .theme-mercury [class*="bg-teal-700"], .theme-mercury [class*="bg-cyan-700"] { background-color: #1d4ed8 !important; }
.theme-mercury [class*="text-emerald-"], .theme-mercury [class*="text-teal-"], .theme-mercury [class*="text-cyan-"] { color: #1d4ed8 !important; }
.theme-mercury [class*="border-emerald-"], .theme-mercury [class*="border-teal-"], .theme-mercury [class*="border-cyan-"] { border-color: #60a5fa !important; }
.theme-mercury [class*="focus:ring-emerald-500"]:focus { --tw-ring-color: rgb(59 130 246 / 0.55) !important; }

.theme-pahs [class*="bg-emerald-50"], .theme-pahs [class*="bg-teal-50"], .theme-pahs [class*="bg-cyan-50"] { background-color: #faf8fc !important; }
.theme-pahs [class*="bg-emerald-100"], .theme-pahs [class*="bg-teal-100"], .theme-pahs [class*="bg-cyan-100"] { background-color: #f1ebf8 !important; }
.theme-pahs [class*="bg-emerald-200"], .theme-pahs [class*="bg-teal-200"], .theme-pahs [class*="bg-cyan-200"] { background-color: #e9d5ff !important; }
.theme-pahs [class*="bg-emerald-600"], .theme-pahs [class*="bg-teal-600"], .theme-pahs [class*="bg-cyan-600"] { background-color: #9333ea !important; }
.theme-pahs [class*="bg-emerald-700"], .theme-pahs [class*="bg-teal-700"], .theme-pahs [class*="bg-cyan-700"] { background-color: #7e22ce !important; }
.theme-pahs [class*="text-emerald-"], .theme-pahs [class*="text-teal-"], .theme-pahs [class*="text-cyan-"] { color: #7e22ce !important; }
.theme-pahs [class*="border-emerald-"], .theme-pahs [class*="border-teal-"], .theme-pahs [class*="border-cyan-"] { border-color: #c084fc !important; }
.theme-pahs [class*="focus:ring-emerald-500"]:focus { --tw-ring-color: rgb(168 85 247 / 0.55) !important; }
`;

const STORAGE_KEYS = {
  nozzles: 'dust-sampling.nozzles.v1',
  samplers: 'dust-sampling.samplers.v1',
  pitotPresets: 'dust-sampling.pitot-presets.v1',
  nozzlesUserPrefix: 'dust-sampling.nozzles.user.v1.',
  groupNozzles: 'dust-sampling.group-nozzles.v1',
  groupNozzlesUserPrefix: 'dust-sampling.group-nozzles.user.v1.',
  samplersUserPrefix: 'dust-sampling.samplers.user.v1.',
  gasSamplers: 'dust-sampling.gas-samplers.v1',
  gasSamplersUserPrefix: 'dust-sampling.gas-samplers.user.v1.',
  pitotUserPrefix: 'dust-sampling.pitot-presets.user.v1.',
  secureUsers: 'dust-sampling.secure-users.v2',
  activeUser: 'dust-sampling.secure-active-user.v2',
  lastLoginId: 'dust-sampling.last-login-id.v1',
  sessionAuth: 'dust-sampling.session-auth.v1',
  skyPreviewMode: 'dust-sampling.sky-preview-mode.v1',
  skySeason: 'dust-sampling.sky-season.v1',
  skyTheme: 'dust-sampling.sky-theme.v1',
  cloudSyncPrefix: 'dust-sampling.cloud-sync.v1.',
  samplingLogDraftPrefix: 'dust-sampling.samplinglog-draft.v1.',
  sheetDraftPrefix: 'dust-sampling.sheet-draft.v1.',
  sheetContext: 'dust-sampling.sheet-context.v1',
  pendingReport: 'dust-sampling.pending-report.v1',
  samplingLogOpen: 'dust-sampling.samplinglog-open.v1',
};

// 통합시료채취기록부 창이 지금 열려 있는지.
// 그 창이 살아 있는 동안 잡고 있는 잠금(Web Locks)으로 판단한다: 창이 닫히거나 꺼지면 바로 풀리고, 가려진 창·뒤에 있는 탭에서
// 브라우저가 타이머를 늦춰도 영향이 없다. 잠금을 쓸 수 없는 환경에서만 몇 초마다 남기는 표시를 본다
const SAMPLING_LOG_WINDOW_LOCK = 'stackpilot-samplinglog-window';
const isSamplingLogWindowOpen = async () => {
  try {
    if (typeof navigator !== 'undefined' && navigator.locks && typeof navigator.locks.query === 'function') {
      const state = await navigator.locks.query();
      return (state.held || []).some((lock) => lock.name === SAMPLING_LOG_WINDOW_LOCK);
    }
  } catch (error) {
    console.error('통합시료채취기록부 창 확인 실패:', error);
  }
  try {
    const current = JSON.parse(localStorage.getItem(STORAGE_KEYS.samplingLogOpen) || 'null');
    return Boolean(current && Number.isFinite(current.at) && Date.now() - current.at < 12000);
  } catch {
    return false;
  }
};

// 기록부 종류별 기본 목표 채취량(SL).
// PAHs(벤조(a)피렌): 대기오염공정시험기준 ES 01525.1a 5.2.5 "최종배출구에서 시료채취는 4 시간 이상 또는 3 Sm3 이상" → 3 000 SL
const DEFAULT_TARGET_VOLUME = 1000;
const TARGET_VOLUME_BY_SHEET = { pahs: 3000 };
const getDefaultTargetVolume = (sheetId) => TARGET_VOLUME_BY_SHEET[sheetId] || DEFAULT_TARGET_VOLUME;
// 주소(#sheet=...)에 적힌 기록부 종류: 새 기록지를 열 때 그 기록부의 기본값으로 시작하기 위해 읽는다
const getHashSheetId = () => {
  if (typeof window === 'undefined') return '';
  try { return new URLSearchParams(window.location.hash.replace(/^#/, '')).get('sheet') || ''; } catch { return ''; }
};

// 통합 시료채취기록부를 별도 창(window.open)으로 띄웠을 때 true (#sheet=samplinglog&popup=1)
const IS_POPUP_WINDOW = typeof window !== 'undefined'
  && new URLSearchParams(window.location.hash.replace(/^#/, '')).get('popup') === '1';

// 메뉴에서 새로 연 종합 기록부 창 (불러오기 아님): 다른 기록부처럼 빈 기록지로 시작한다
// 기록부 창: 열릴 때 화면이 떠오르듯 나타나게 표시를 붙인다 (움직임은 index.css)
if (IS_POPUP_WINDOW) document.documentElement.classList.add('sp-popup');
// 기록부 창을 띄울 때의 첫 화면: 제목이 떠오른 뒤 기록부 머리글 자리로 올라가고, 기록부가 위에서부터 차례로 나타난다.
// 화면 본체와 따로 그려 두어, 본 창의 로그인을 이어받는 동안에도 끊기지 않는다
const spSplash = (() => {
  if (!IS_POPUP_WINDOW || !/[#&]sheet=/.test(window.location.hash)) return null;
  const host = document.createElement('div');
  host.className = 'sp-opening';
  host.setAttribute('data-opening', '');
  // 본 창에서 방금 누른 자리를 이 창 안의 좌표로 바꿔, 거기서부터 화면이 펼쳐지게 한다
  try {
    const click = JSON.parse(localStorage.getItem('stackpilot:lastClick') || 'null');
    if (click && Date.now() - click.t < 8000 && window.innerWidth > 0) {
      const x = Math.max(0, Math.min(window.innerWidth, click.x - window.screenX - (window.outerWidth - window.innerWidth) / 2));
      const y = Math.max(0, Math.min(window.innerHeight, click.y - window.screenY - (window.outerHeight - window.innerHeight)));
      host.style.setProperty('--ox', `${x}px`);
      host.style.setProperty('--oy', `${y}px`);
    }
  } catch { /* 가운데서 펼친다 */ }
  document.body.appendChild(host);
  const root = createRoot(host);
  root.render(
    <>
      <div className="sp-opening-inner">
        <StackpilotWordmark className="sp-opening-mark" />
        <div className="sp-opening-bar"><span /></div>
        <p className="sp-opening-text">기록부 여는 중…</p>
      </div>
    </>,
  );
  const shownAt = Date.now();
  let state = 'show';
  const remove = () => { if (state === 'gone') return; state = 'gone'; root.unmount(); host.remove(); };
  const leave = () => {
    if (state !== 'show') return;
    if (spMotionOff()) { remove(); return; }
    state = 'leave';
    // 기록부를 처음 그리는 동안은 화면이 바빠 움직임이 뚝뚝 끊긴다. 화면이 한가해질 때까지(끊김 없이 0.3초쯤) 기다렸다가 걷는다
    const whenCalm = (run) => {
      const startedAt = performance.now();
      let last = startedAt, calm = 0;
      const tick = (now) => {
        calm = now - last < 60 ? calm + 1 : 0;
        last = now;
        // 느린 컴퓨터에서도 첫 화면이 오래 남지 않게 1.2초까지만 기다린다
        if (calm >= 20 || now - startedAt > 1200) run(); else requestAnimationFrame(tick);
      };
      requestAnimationFrame(tick);
    };
    window.setTimeout(() => whenCalm(() => {
      document.documentElement.classList.add('sp-popup-enter');
      host.classList.add('is-leaving');
      // 제목을 기록부 머리글의 제목 자리로 정확히 옮긴 뒤 그 자리의 제목과 바꿔 놓는다 (두 겹으로 겹쳐 보이지 않게)
      const mark = host.querySelector('.sp-opening-mark');
      const target = document.querySelector('.ds-page h1 svg');
      const from = mark && mark.getBoundingClientRect();
      const to = target && target.getBoundingClientRect();
      if (from && to && from.width > 0 && to.width > 0 && mark.animate) {
        target.style.visibility = 'hidden';
        const dx = (to.left + to.width / 2) - (from.left + from.width / 2);
        const dy = (to.top + to.height / 2) - (from.top + from.height / 2);
        const move = mark.animate(
          [{ transform: 'none' }, { transform: `translate(${dx}px, ${dy}px) scale(${to.width / from.width})` }],
          { duration: 600, easing: 'cubic-bezier(0.5, 0, 0.2, 1)', fill: 'forwards' },
        );
        const swap = () => { target.style.visibility = ''; remove(); };
        move.onfinish = swap;
        move.oncancel = swap;
        // 화면이 바빠 움직임이 늦어져도 끝까지 간 뒤에 바꾼다. 아래는 끝 신호가 아예 안 올 때만을 위한 것
        window.setTimeout(swap, 3000);
      } else {
        host.classList.add('is-fading');
        window.setTimeout(remove, 700);
      }
      // 기록부가 차례로 나타나는 움직임이 끝나면 표시를 뗀다
      window.setTimeout(() => document.documentElement.classList.remove('sp-popup-enter'), 1500);
    }), Math.max(0, 250 - (Date.now() - shownAt)));
  };
  // 무슨 일이 있어도 화면을 가린 채로 남지 않게 한다
  window.setTimeout(() => { if (state === 'show') remove(); }, 8000);
  return { leave, remove: () => { if (state === 'show') remove(); } };
})();
const OPENED_SAMPLING_LOG_FRESH = IS_POPUP_WINDOW && (() => {
  const params = new URLSearchParams(window.location.hash.replace(/^#/, ''));
  return params.get('sheet') === 'samplinglog' && !params.get('load');
})();

// 저장본을 불러와 연 통합시료채취기록부 창
const OPENED_SAMPLING_LOG_LOADED = IS_POPUP_WINDOW && (() => {
  const params = new URLSearchParams(window.location.hash.replace(/^#/, ''));
  return params.get('sheet') === 'samplinglog' && Boolean(params.get('load'));
})();
// 이 창이 켜지는 순간에 다른 통합시료채취기록부 창이 이미 떠 있었는지 (이 창이 잠금을 잡기 전에 물어 둔다)
const SAMPLING_LOG_OTHER_WINDOW_AT_START = (OPENED_SAMPLING_LOG_FRESH || OPENED_SAMPLING_LOG_LOADED) ? isSamplingLogWindowOpen().catch(() => false) : Promise.resolve(false);

// 기록부(먼지·금속·수은·PAHs·유량)를 적는 동안 자동으로 남겨 두는 임시본. 저장하지 않은 채 프로그램이 꺼져도 다시 열 때 이어 쓸 수 있다
const getSheetDraftStorageKey = (userId, sheetId) => (
  `${STORAGE_KEYS.sheetDraftPrefix}${encodeURIComponent(String(userId || '').trim().toLowerCase())}.${sheetId}`
);
const getSamplingLogDraftStorageKey = (userId) => (
  `${STORAGE_KEYS.samplingLogDraftPrefix}${encodeURIComponent(String(userId || '').trim().toLowerCase())}`
);

const getUserNozzlesStorageKey = (userId) => (
  `${STORAGE_KEYS.nozzlesUserPrefix}${encodeURIComponent(String(userId || '').trim().toLowerCase())}`
);

const getUserSamplersStorageKey = (userId) => (
  `${STORAGE_KEYS.samplersUserPrefix}${encodeURIComponent(String(userId || '').trim().toLowerCase())}`
);

const getUserGasSamplersStorageKey = (userId) => (
  `${STORAGE_KEYS.gasSamplersUserPrefix}${encodeURIComponent(String(userId || '').trim().toLowerCase())}`
);

const getUserPitotStorageKey = (userId) => (
  `${STORAGE_KEYS.pitotUserPrefix}${encodeURIComponent(String(userId || '').trim().toLowerCase())}`
);

const getUserCloudSyncStorageKey = (userId) => (
  `${STORAGE_KEYS.cloudSyncPrefix}${encodeURIComponent(String(userId || '').trim().toLowerCase())}`
);

const sanitizeCloudSyncConfig = (value) => {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return null;
  return {
    token: typeof value.token === 'string' ? value.token.trim() : '',
    gistId: typeof value.gistId === 'string' ? value.gistId.trim() : '',
  };
};

const persistSessionAuth = (userId, password) => {
  try {
    localStorage.setItem(
      STORAGE_KEYS.sessionAuth,
      JSON.stringify({ userId: String(userId || ''), password: String(password || '') })
    );
  } catch (error) {
    console.error('로그인 세션 저장 실패:', error);
  }
};

const readSessionAuth = () => {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.sessionAuth);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    const userId = String(parsed?.userId || '').trim();
    const password = typeof parsed?.password === 'string' ? parsed.password : '';
    if (!userId || !password) return null;
    return { userId, password };
  } catch (error) {
    console.error('로그인 세션 로딩 실패:', error);
    return null;
  }
};

const clearSessionAuth = () => {
  try {
    localStorage.removeItem(STORAGE_KEYS.sessionAuth);
  } catch (error) {
    console.error('로그인 세션 삭제 실패:', error);
  }
};

const cloneDefaultNozzles = () => DEFAULT_NOZZLE_SET.map(item => ({ ...item }));
const cloneDefaultSamplers = () => DEFAULT_SAMPLERS.map(item => ({ ...item }));
const cloneDefaultGasSamplers = () => DEFAULT_GAS_SAMPLERS.map(item => ({ ...item }));

// 통합 시료채취기록부의 가스 샘플러 프리셋 (번호, S/N, Yd)
const sanitizeGasSamplers = (value) => {
  if (!Array.isArray(value)) return null;
  return value
    .filter(item => item && typeof item === 'object')
    .map((item, idx) => {
      const parsedId = parseInt(item.id, 10);
      return {
        id: Number.isFinite(parsedId) ? parsedId : idx + 1,
        sn: item.sn === undefined || item.sn === null ? '' : String(item.sn),
        yd: item.yd === undefined || item.yd === null ? '' : String(item.yd),
        calDate: item.calDate === undefined || item.calDate === null ? '' : String(item.calDate).trim(),
      };
    });
};

const getStoredGasSamplersForUser = (userId) => {
  const normalizedId = String(userId || '').trim().toLowerCase();
  const canUseScoped = normalizedId && normalizedId !== 'user' && normalizedId !== 'user1';
  const tryKey = (key) => {
    try {
      const raw = localStorage.getItem(key);
      if (!raw) return null;
      const parsed = sanitizeGasSamplers(JSON.parse(raw));
      return parsed && parsed.length > 0 ? parsed : null;
    } catch (error) {
      console.error('가스 샘플러 프리셋 로딩 실패:', error);
      return null;
    }
  };
  if (canUseScoped) {
    const scoped = tryKey(getUserGasSamplersStorageKey(userId));
    if (scoped) return scoped;
  }
  return tryKey(STORAGE_KEYS.gasSamplers) || cloneDefaultGasSamplers();
};
const cloneDefaultPitotPresets = () => DEFAULT_PITOT_PRESETS.map(item => ({ ...item }));

// ── 교정 이력: 샘플러·가스 샘플러·피토관의 교정값이 바뀌어 저장될 때마다 한 줄씩 쌓는다 (지우지 않는다) ──
const PRESET_HISTORY_STORAGE_KEY = 'dust-sampling.preset-history.v1';
const PRESET_HISTORY_KINDS = {
  sampler: { label: '샘플러', name: (item) => item.name || `샘플러 ${item.id}`, detail: (item) => `Yd ${item.yd || '-'} / ΔH@ ${item.dHAt || '-'}`, filled: (item) => !!(item.yd || item.dHAt) },
  gas: { label: '가스 샘플러', name: (item) => `가스 샘플러 ${item.id}${item.sn ? ` (${item.sn})` : ''}`, detail: (item) => `Yd ${item.yd || '-'}`, filled: (item) => !!item.yd },
  pitot: {
    label: '피토관', name: (item) => item.sn || `피토관 ${item.id}`,
    detail: (item) => `길이 ${item.length || '-'} cm / 용도 ${item.usage || '-'} / Cp ${item.factor || '-'}${(item.cpByVelocity || []).length ? ` / 유속별 ${(item.cpByVelocity || []).map((row) => `${row.v}:${row.cp}`).join(', ')}` : ''}`,
    // 길이·용도를 적기 전에 쌓인 줄과 견줄 때 쓰는 예전 꼴 (꼴만 달라졌다고 새 줄이 생기지 않게)
    legacyDetail: (item) => `Cp ${item.factor || '-'}${(item.cpByVelocity || []).length ? ` / 유속별 ${(item.cpByVelocity || []).map((row) => `${row.v}:${row.cp}`).join(', ')}` : ''}`,
    filled: (item) => !!(item.sn && item.factor),
  },
  // 노즐: 세트(먼지·금속·유량 / 수은 / PAHs)마다 번호별 직경
  nozzle: { label: '노즐', name: (item) => item.name, detail: (item) => `직경 ${item.d || '-'} mm`, filled: (item) => !!(String(item.num ?? '').trim() && String(item.d ?? '').trim()) },
};
// 노즐 세트들을 연혁에 넣을 꼴로: 세트와 번호로 한 줄씩
const nozzleHistoryItems = (dustSet, groupSets) => [['dust', dustSet], ['mercury', groupSets?.mercury], ['pahs', groupSets?.pahs]]
  .flatMap(([group, list]) => (Array.isArray(list) ? list : []).map((item) => ({ id: `${group}-${item.num}`, num: item.num, d: item.d, name: `${NOZZLE_GROUP_LABELS[group]} 노즐 ${item.num}번` })));
// 연혁의 줄마다 같은 장비의 바로 앞 줄 값을 붙인다 (바꾸기 전 값을 보여 주려고)
const withPresetHistoryPrev = (history) => {
  const lastByKey = new Map();
  return (history || []).map((row) => {
    const key = `${row.kind}|${row.id}`;
    const prev = lastByKey.get(key);
    lastByKey.set(key, row);
    // 화면에는 달라진 부분만 보여 준다 (피토관은 유속별 계수까지 한 줄이라 전부 적으면 너무 길다)
    const parts = (text) => String(text || '').split(' / ');
    const now = parts(row.detail); const before = prev ? parts(prev.detail) : [];
    const changed = prev ? now.filter((part) => !before.includes(part)) : now;
    const prevChanged = prev ? before.filter((part) => !now.includes(part)) : [];
    if (prev && prev.calDate !== row.calDate) { changed.push(`교정일 ${dotDate(row.calDate) || '-'}`); prevChanged.push(`교정일 ${dotDate(prev.calDate) || '-'}`); }
    if (prev && prev.name !== row.name) { changed.push(`이름 ${row.name}`); prevChanged.push(`이름 ${prev.name}`); }
    return {
      ...row,
      prevDetail: prev ? `${prev.detail}${prev.calDate && prev.calDate !== row.calDate ? ` (교정일 ${dotDate(prev.calDate)})` : ''}` : '',
      changedText: changed.join(' / '), prevChangedText: prevChanged.join(' / '),
    };
  });
};
const readPresetHistory = () => {
  try {
    const list = JSON.parse(localStorage.getItem(PRESET_HISTORY_STORAGE_KEY));
    return Array.isArray(list) ? list.filter((row) => row && typeof row === 'object') : [];
  } catch { return []; }
};
const presetHistoryRow = (kind, item, at, note = '') => {
  const def = PRESET_HISTORY_KINDS[kind];
  return { at, kind, id: item.id, name: def.name(item), calDate: item.calDate || '', detail: def.detail(item), note };
};
// 장비마다 이력의 마지막 줄과 견줘, 처음 보는 장비이거나 교정일·교정값이 달라진 장비만 이력에 더한다
const appendPresetHistory = (kind, _prevList, nextList, user = '', note = '') => {
  const def = PRESET_HISTORY_KINDS[kind];
  const history = readPresetHistory();
  const now = new Date().toISOString();
  const added = [];
  (nextList || []).forEach((item) => {
    if (!def.filled(item)) return;
    const last = history.filter((row) => row.kind === kind && String(row.id) === String(item.id)).pop();
    const row = presetHistoryRow(kind, item, now, last ? '' : note);
    if (last && last.name === row.name && last.calDate === row.calDate && (last.detail === row.detail || (def.legacyDetail && last.detail === def.legacyDetail(item)))) return;
    added.push({ ...row, user });
  });
  if (added.length === 0) return history;
  const next = [...history, ...added];
  try { localStorage.setItem(PRESET_HISTORY_STORAGE_KEY, JSON.stringify(next)); } catch { /* 이력 저장 실패는 프리셋 저장을 막지 않는다 */ }
  return next;
};
const readStoredList = (key) => { try { const v = JSON.parse(localStorage.getItem(key)); return Array.isArray(v) ? v : []; } catch { return []; } };

const sanitizeNozzleSet = (value) => {
  if (!Array.isArray(value)) return null;
  return value
    .filter(item => item && typeof item === 'object')
    .map(item => ({
      num: item.num === undefined || item.num === null ? '' : String(item.num),
      d: item.d === undefined || item.d === null ? '' : String(item.d),
    }));
};

const sanitizeSamplers = (value) => {
  if (!Array.isArray(value)) return null;
  return value
    .filter(item => item && typeof item === 'object')
    .map((item, idx) => {
      const parsedId = parseInt(item.id, 10);
      return {
        id: Number.isFinite(parsedId) ? parsedId : idx + 1,
        name: typeof item.name === 'string' && item.name.trim() ? item.name : `샘플러 ${idx + 1}호기`,
        yd: item.yd === undefined || item.yd === null ? '' : String(item.yd),
        dHAt: item.dHAt === undefined || item.dHAt === null ? '' : String(item.dHAt),
        calDate: item.calDate === undefined || item.calDate === null ? '' : String(item.calDate).trim(),
      };
    });
};

const sanitizePitotPresets = (value) => {
  if (!Array.isArray(value)) return null;
  return value
    .filter(item => item && typeof item === 'object')
    .map((item, idx) => {
      const parsedId = parseInt(item.id, 10);
      const legacyName = typeof item.name === 'string' ? item.name.trim() : '';
      const snRaw = item.sn === undefined || item.sn === null ? '' : String(item.sn).trim();
      const cpByVelocity = Array.isArray(item.cpByVelocity)
        ? item.cpByVelocity
            .filter(row => row && typeof row === 'object')
            .map(row => ({
              v: row.v === undefined || row.v === null ? '' : String(row.v),
              cp: row.cp === undefined || row.cp === null ? '' : String(row.cp),
            }))
            .filter(row => row.v !== '' || row.cp !== '')
        : [];
      const text = (v) => (v === undefined || v === null ? '' : String(v).trim());
      return {
        id: Number.isFinite(parsedId) ? parsedId : idx + 1,
        sn: snRaw || legacyName || '',
        usage: text(item.usage),
        length: text(item.length),
        calDate: text(item.calDate),
        factor: item.factor === undefined || item.factor === null ? '' : String(item.factor),
        cpByVelocity,
      };
    });
};

// 유속별 피토계수 표: 각 행의 유속은 그 구간의 상한 (예: 4.95 m/s → 0~4.95 m/s 구간에 0.816 적용)
// 표의 마지막 유속을 넘으면 마지막 행의 Cp를 적용
const getPitotVelocityRows = (preset) => (
  Array.isArray(preset?.cpByVelocity)
    ? preset.cpByVelocity
        .map(row => ({ v: parseFloat(row.v), cp: parseFloat(row.cp) }))
        .filter(row => Number.isFinite(row.v) && row.v > 0 && Number.isFinite(row.cp) && row.cp > 0)
        .sort((a, b) => a.v - b.v)
    : []
);

const resolvePitotCpByVelocity = (preset, velocity) => {
  const nominal = parseFloat(preset?.factor);
  const rows = getPitotVelocityRows(preset);
  if (rows.length === 0) return Number.isFinite(nominal) ? nominal : NaN;
  if (!Number.isFinite(velocity) || velocity <= 0) return Number.isFinite(nominal) ? nominal : rows[0].cp;
  const band = rows.find((row) => velocity <= row.v + 1e-9);
  return band ? band.cp : rows[rows.length - 1].cp;
};

const formatPitotCp = (value) => (Number.isFinite(value) ? String(Math.round(value * 10000) / 10000) : '');

const getGroupNozzlesStorageKey = (userId) => {
  const normalizedId = String(userId || '').trim().toLowerCase();
  return normalizedId && normalizedId !== 'user' && normalizedId !== 'user1'
    ? `${STORAGE_KEYS.groupNozzlesUserPrefix}${encodeURIComponent(normalizedId)}`
    : STORAGE_KEYS.groupNozzles;
};
const sanitizeGroupNozzleSets = (value) => {
  const base = cloneDefaultGroupNozzleSets();
  if (!value || typeof value !== 'object') return base;
  ['mercury', 'pahs'].forEach((group) => {
    const parsed = sanitizeNozzleSet(value[group]);
    if (parsed) base[group] = parsed;
  });
  return base;
};
const getStoredGroupNozzlesForUser = (userId) => {
  try {
    const raw = localStorage.getItem(getGroupNozzlesStorageKey(userId));
    if (raw) return sanitizeGroupNozzleSets(JSON.parse(raw));
  } catch (error) {
    console.error('수은·PAHs 노즐 프리셋 로딩 실패:', error);
  }
  return cloneDefaultGroupNozzleSets();
};

const getStoredNozzlesForUser = (userId) => {
  const normalizedId = String(userId || '').trim().toLowerCase();
  const canUseScoped = normalizedId && normalizedId !== 'user' && normalizedId !== 'user1';
  if (!canUseScoped) {
    try {
      const legacyRaw = localStorage.getItem(STORAGE_KEYS.nozzles);
      if (legacyRaw) {
        const legacyParsed = sanitizeNozzleSet(JSON.parse(legacyRaw));
        if (legacyParsed && legacyParsed.length > 0) return legacyParsed;
      }
    } catch (error) {
      console.error('기존 노즐 프리셋 로딩 실패:', error);
    }
    return cloneDefaultNozzles();
  }

  const scopedKey = getUserNozzlesStorageKey(userId);
  try {
    const scopedRaw = localStorage.getItem(scopedKey);
    if (scopedRaw) {
      const scopedParsed = sanitizeNozzleSet(JSON.parse(scopedRaw));
      if (scopedParsed && scopedParsed.length > 0) return scopedParsed;
    }
  } catch (error) {
    console.error('사용자 노즐 프리셋 로딩 실패:', error);
  }

  try {
    const legacyRaw = localStorage.getItem(STORAGE_KEYS.nozzles);
    if (legacyRaw) {
      const legacyParsed = sanitizeNozzleSet(JSON.parse(legacyRaw));
      if (legacyParsed && legacyParsed.length > 0) return legacyParsed;
    }
  } catch (error) {
    console.error('기존 노즐 프리셋 로딩 실패:', error);
  }

  return cloneDefaultNozzles();
};

const getStoredSamplersForUser = (userId) => {
  const normalizedId = String(userId || '').trim().toLowerCase();
  const canUseScoped = normalizedId && normalizedId !== 'user' && normalizedId !== 'user1';
  if (!canUseScoped) {
    try {
      const legacyRaw = localStorage.getItem(STORAGE_KEYS.samplers);
      if (legacyRaw) {
        const legacyParsed = sanitizeSamplers(JSON.parse(legacyRaw));
        if (legacyParsed && legacyParsed.length > 0) return legacyParsed;
      }
    } catch (error) {
      console.error('기존 샘플러 프리셋 로딩 실패:', error);
    }
    return cloneDefaultSamplers();
  }

  const scopedKey = getUserSamplersStorageKey(userId);
  try {
    const scopedRaw = localStorage.getItem(scopedKey);
    if (scopedRaw) {
      const scopedParsed = sanitizeSamplers(JSON.parse(scopedRaw));
      if (scopedParsed && scopedParsed.length > 0) return scopedParsed;
    }
  } catch (error) {
    console.error('사용자 샘플러 프리셋 로딩 실패:', error);
  }

  try {
    const legacyRaw = localStorage.getItem(STORAGE_KEYS.samplers);
    if (legacyRaw) {
      const legacyParsed = sanitizeSamplers(JSON.parse(legacyRaw));
      if (legacyParsed && legacyParsed.length > 0) return legacyParsed;
    }
  } catch (error) {
    console.error('기존 샘플러 프리셋 로딩 실패:', error);
  }

  return cloneDefaultSamplers();
};

const getStoredPitotPresetsForUser = (userId) => {
  const normalizedId = String(userId || '').trim().toLowerCase();
  const canUseScoped = normalizedId && normalizedId !== 'user' && normalizedId !== 'user1';
  if (!canUseScoped) {
    try {
      const legacyRaw = localStorage.getItem(STORAGE_KEYS.pitotPresets);
      if (legacyRaw) {
        const legacyParsed = sanitizePitotPresets(JSON.parse(legacyRaw));
        if (legacyParsed && legacyParsed.length > 0) return legacyParsed;
      }
    } catch (error) {
      console.error('기존 피토 프리셋 로딩 실패:', error);
    }
    return cloneDefaultPitotPresets();
  }

  const scopedKey = getUserPitotStorageKey(userId);
  try {
    const scopedRaw = localStorage.getItem(scopedKey);
    if (scopedRaw) {
      const scopedParsed = sanitizePitotPresets(JSON.parse(scopedRaw));
      if (scopedParsed && scopedParsed.length > 0) return scopedParsed;
    }
  } catch (error) {
    console.error('사용자 피토 프리셋 로딩 실패:', error);
  }

  try {
    const legacyRaw = localStorage.getItem(STORAGE_KEYS.pitotPresets);
    if (legacyRaw) {
      const legacyParsed = sanitizePitotPresets(JSON.parse(legacyRaw));
      if (legacyParsed && legacyParsed.length > 0) return legacyParsed;
    }
  } catch (error) {
    console.error('기존 피토 프리셋 로딩 실패:', error);
  }

  return cloneDefaultPitotPresets();
};

const sanitizeSecureUsers = (value) => {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return null;
  const entries = Object.entries(value);
  if (entries.length === 0) return {};

  const result = {};
  entries.forEach(([user, record]) => {
    const userName = String(user || '').trim();
    if (!userName) return;
    if (!record || typeof record !== 'object' || Array.isArray(record)) return;

    const normalized = {
      salt: typeof record.salt === 'string' ? record.salt : '',
      verifierIv: typeof record.verifierIv === 'string' ? record.verifierIv : '',
      verifierCipher: typeof record.verifierCipher === 'string' ? record.verifierCipher : '',
      dataIv: typeof record.dataIv === 'string' ? record.dataIv : '',
      dataCipher: typeof record.dataCipher === 'string' ? record.dataCipher : '',
      updatedAt: typeof record.updatedAt === 'string' ? record.updatedAt : '',
      hintQuestion: typeof record.hintQuestion === 'string' ? record.hintQuestion : '',
      hintAnswerHash: typeof record.hintAnswerHash === 'string' ? record.hintAnswerHash : '',
      avatarUrl: sanitizeAvatarUrl(record.avatarUrl),
      nickname: typeof record.nickname === 'string' ? record.nickname : '',
    };

    if (!normalized.salt || !normalized.verifierIv || !normalized.verifierCipher || !normalized.dataIv || !normalized.dataCipher) return;
    result[userName] = normalized;
  });

  return result;
};

const normalizeHintText = (value) => String(value || '').trim().toLowerCase();
const ADMIN_USER_ID = 'dightkdtjr';
const ADMIN_PASSWORD_SHA256 = 'd3a8457d2972ea9b7c9973753a47336eec669a2479d3286a39b622dc53659bdb';
const BETA_USER_ID = 'user';
const BETA_USER_PASSWORD = 'beta-user';
const LEGACY_BETA_USER_ID = 'user1';
const LEGACY_BETA_USER_PASSWORD = 'beta-user1';

const getImpingerStageCount = (sheetId) => (sheetId === 'pahs' ? 6 : 4);

const normalizeImpingers = (value, stageCount) => {
  const targetCount = Number.isFinite(stageCount) && stageCount > 0 ? stageCount : 4;
  const source = Array.isArray(value) ? value : [];
  return Array.from({ length: targetCount }, (_, idx) => {
    const current = source[idx] || {};
    return {
      id: idx + 1,
      initial: current.initial === undefined || current.initial === null ? '' : String(current.initial),
      final: current.final === undefined || current.final === null ? '' : String(current.final),
    };
  });
};
const CLOUD_SYNC_FILE_NAME = 'stackpilot-cloud.json';
const CLOUD_SYNC_VERSION = 1;

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder();

const sha256Hex = async (text) => {
  const digest = await crypto.subtle.digest('SHA-256', textEncoder.encode(String(text || '')));
  return Array.from(new Uint8Array(digest)).map((b) => b.toString(16).padStart(2, '0')).join('');
};
const isAdminPassword = async (password) => Boolean(password) && (await sha256Hex(password)) === ADMIN_PASSWORD_SHA256;

const bytesToBase64 = (bytes) => {
  const arr = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < arr.length; i += chunkSize) {
    binary += String.fromCharCode(...arr.subarray(i, i + chunkSize));
  }
  return btoa(binary);
};

const base64ToBytes = (b64) => {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
};

const deriveVaultKey = async (password, saltB64) => {
  const baseKey = await crypto.subtle.importKey('raw', textEncoder.encode(password), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey(
    {
      name: 'PBKDF2',
      salt: base64ToBytes(saltB64),
      iterations: 120000,
      hash: 'SHA-256',
    },
    baseKey,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
};

const encryptTextWithKey = async (key, plainText) => {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const encrypted = await crypto.subtle.encrypt(
    { name: 'AES-GCM', iv },
    key,
    textEncoder.encode(plainText)
  );
  return {
    iv: bytesToBase64(iv),
    cipher: bytesToBase64(new Uint8Array(encrypted)),
  };
};

const decryptTextWithKey = async (key, ivB64, cipherB64) => {
  const decrypted = await crypto.subtle.decrypt(
    { name: 'AES-GCM', iv: base64ToBytes(ivB64) },
    key,
    base64ToBytes(cipherB64)
  );
  return textDecoder.decode(decrypted);
};

const encryptJsonWithKey = async (key, value) => {
  return encryptTextWithKey(key, JSON.stringify(value));
};

const decryptJsonWithKey = async (key, ivB64, cipherB64) => {
  const text = await decryptTextWithKey(key, ivB64, cipherB64);
  return JSON.parse(text);
};

const hashHintAnswer = async (answerText) => {
  const normalized = normalizeHintText(answerText);
  if (!normalized) return '';
  const digest = await crypto.subtle.digest('SHA-256', textEncoder.encode(normalized));
  return bytesToBase64(new Uint8Array(digest));
};

// 프로필 이미지는 사용하지 않음 (이름 첫 글자로 표시)
// 표 채우기 공통 도구: 한 칸(td) 안의 입력들, 값 넣기(React가 알아채도록 input 이벤트 발생)
const fillCellFields = (cell) => (cell ? [...cell.querySelectorAll('input, select')].filter((f) => !f.readOnly && !f.disabled && !['checkbox', 'radio', 'file', 'button'].includes(f.type)) : []);
const fillSetFieldValue = (field, value) => {
  const proto = field instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
  Object.getOwnPropertyDescriptor(proto, 'value').set.call(field, value);
  field.dispatchEvent(new Event(field instanceof HTMLSelectElement ? 'change' : 'input', { bubbles: true }));
};
// 같은 열·같은 자리의 입력을 다른 행에서 찾는다
const fillPeerFinder = (field) => {
  const cell = field.closest('td');
  const row = cell && cell.parentElement;
  const body = row && row.parentElement;
  if (!cell || !body || body.tagName !== 'TBODY') return null;
  const colIdx = [...row.children].indexOf(cell);
  const fieldIdx = fillCellFields(cell).indexOf(field);
  if (fieldIdx < 0) return null;
  const rows = [...body.children];
  const peerOf = (r) => {
    const peer = fillCellFields(r.children[colIdx])[fieldIdx];
    return peer && peer.tagName === field.tagName && peer.type === field.type ? peer : null;
  };
  return { rows, rowIdx: rows.indexOf(row), peerOf };
};
const fillValueInto = async (targets, value) => {
  for (const target of targets) {
    if (!target.isConnected) break;
    if (target.value !== value) fillSetFieldValue(target, value);
    // 한 칸씩 화면에 반영된 뒤 다음 칸을 채운다
    await new Promise((resolve) => setTimeout(resolve, 0));
  }
};

const PALETTE_STORAGE_KEY = 'dust-sampling.palette.v1';
// 테마 하나가 화면 배경(하늘·풍경)과 기록부 색을 함께 정한다. 세피아만 흙빛(어스) 색을 쓰고 나머지는 기본 색.
const APP_THEME_PALETTES = { basic: 'default', fog: 'default', sepia: 'earth', blueprint: 'default' };
// 예전에는 배경과 색을 따로 골랐다. 저장된 값을 테마 하나로 맞춘다 (기본 배경 + 어스 색 → 세피아)
const readStoredAppTheme = () => {
  let sky = 'basic', storedPalette = 'default';
  try {
    sky = sanitizeSkyTheme(localStorage.getItem(STORAGE_KEYS.skyTheme));
    storedPalette = localStorage.getItem(PALETTE_STORAGE_KEY) === 'earth' ? 'earth' : 'default';
  } catch { /* 저장소를 못 쓰면 기본 테마 */ }
  if (sky === 'basic' && storedPalette === 'earth') sky = 'sepia';
  return { sky, palette: APP_THEME_PALETTES[sky] || 'default' };
};

// 기상청 종관(ASOS) 관측 지점: [지점번호, 이름] (가나다순). 기상청 날씨누리 "도시별관측"에 나오는 지점
const KMA_STATIONS = [['105', '강릉'], ['259', '강진군'], ['201', '강화'], ['294', '거제'], ['284', '거창'], ['283', '경주시'], ['185', '고산'], ['172', '고창'], ['251', '고창군'], ['262', '고흥'], ['266', '광양시'], ['156', '광주'], ['279', '구미'], ['140', '군산'], ['238', '금산'], ['253', '김해시'], ['247', '남원'], ['295', '남해'], ['100', '대관령'], ['143', '대구'], ['133', '대전'], ['98', '동두천'], ['106', '동해'], ['165', '목포'], ['273', '문경'], ['288', '밀양'], ['102', '백령도'], ['235', '보령'], ['258', '보성군'], ['226', '보은'], ['271', '봉화'], ['159', '부산'], ['243', '부안'], ['236', '부여'], ['104', '북강릉'], ['296', '북부산'], ['255', '북창원'], ['93', '북춘천'], ['289', '산청'], ['137', '상주'], ['189', '서귀포'], ['129', '서산'], ['108', '서울'], ['181', '서청주'], ['188', '성산'], ['239', '세종'], ['90', '속초'], ['119', '수원'], ['254', '순창군'], ['174', '순천'], ['136', '안동'], ['257', '양산시'], ['202', '양평'], ['168', '여수'], ['252', '영광군'], ['277', '영덕'], ['121', '영월'], ['272', '영주'], ['281', '영천'], ['170', '완도'], ['115', '울릉도'], ['152', '울산'], ['130', '울진'], ['114', '원주'], ['263', '의령군'], ['278', '의성'], ['203', '이천'], ['211', '인제'], ['112', '인천'], ['244', '임실'], ['248', '장수'], ['260', '장흥'], ['146', '전주'], ['217', '정선군'], ['245', '정읍'], ['184', '제주'], ['221', '제천'], ['268', '진도군'], ['192', '진주'], ['155', '창원'], ['232', '천안'], ['95', '철원'], ['276', '청송군'], ['131', '청주'], ['135', '추풍령'], ['101', '춘천'], ['127', '충주'], ['216', '태백'], ['162', '통영'], ['99', '파주'], ['138', '포항'], ['264', '함양군'], ['285', '합천'], ['261', '해남'], ['177', '홍성'], ['212', '홍천'], ['169', '흑산도']];
// 관측 지점의 대략 위치 [위도, 경도]: 검색한 장소에서 가장 가까운 지점을 고르는 데 쓴다
const KMA_STATION_COORDS = { 90: [38.25, 128.56], 93: [37.95, 127.75], 95: [38.15, 127.30], 98: [37.90, 127.06], 99: [37.89, 126.77], 100: [37.68, 128.72], 101: [37.90, 127.74], 102: [37.97, 124.71], 104: [37.80, 128.86], 105: [37.75, 128.89], 106: [37.51, 129.12], 108: [37.57, 126.97], 112: [37.48, 126.62], 114: [37.34, 127.95], 115: [37.48, 130.90], 119: [37.27, 126.99], 121: [37.18, 128.46], 127: [36.97, 127.95], 129: [36.78, 126.49], 130: [36.99, 129.41], 131: [36.64, 127.44], 133: [36.37, 127.37], 135: [36.22, 127.99], 136: [36.57, 128.71], 137: [36.41, 128.16], 138: [36.03, 129.38], 140: [36.00, 126.76], 143: [35.88, 128.65], 146: [35.84, 127.12], 152: [35.58, 129.33], 155: [35.17, 128.57], 156: [35.17, 126.89], 159: [35.10, 129.03], 162: [34.85, 128.44], 165: [34.82, 126.38], 168: [34.74, 127.74], 169: [34.69, 125.45], 170: [34.40, 126.70], 172: [35.35, 126.60], 174: [35.02, 127.37], 177: [36.66, 126.69], 181: [36.64, 127.38], 184: [33.51, 126.53], 185: [33.29, 126.16], 188: [33.39, 126.88], 189: [33.25, 126.57], 192: [35.16, 128.04], 201: [37.71, 126.45], 202: [37.49, 127.49], 203: [37.26, 127.48], 211: [38.06, 128.17], 212: [37.68, 127.88], 216: [37.17, 128.99], 217: [37.38, 128.65], 221: [37.16, 128.19], 226: [36.49, 127.73], 232: [36.76, 127.29], 235: [36.33, 126.56], 236: [36.27, 126.92], 238: [36.11, 127.48], 239: [36.49, 127.24], 243: [35.73, 126.72], 244: [35.61, 127.29], 245: [35.56, 126.87], 247: [35.41, 127.33], 248: [35.66, 127.52], 251: [35.43, 126.70], 252: [35.28, 126.48], 253: [35.23, 128.89], 254: [35.37, 127.13], 255: [35.23, 128.67], 257: [35.31, 129.02], 258: [34.76, 127.21], 259: [34.63, 126.77], 260: [34.69, 126.92], 261: [34.55, 126.57], 262: [34.62, 127.28], 263: [35.32, 128.29], 264: [35.51, 127.75], 266: [34.94, 127.69], 268: [34.47, 126.26], 271: [36.94, 128.91], 272: [36.87, 128.52], 273: [36.63, 128.15], 276: [36.44, 129.04], 277: [36.53, 129.41], 278: [36.36, 128.69], 279: [36.13, 128.32], 281: [35.98, 128.95], 283: [35.82, 129.20], 284: [35.67, 127.91], 285: [35.57, 128.17], 288: [35.49, 128.74], 289: [35.41, 127.88], 294: [34.89, 128.60], 295: [34.82, 127.93], 296: [35.22, 128.96] };
const findNearestKmaStation = (lat, lon) => {
  let best = null;
  Object.entries(KMA_STATION_COORDS).forEach(([id, [sLat, sLon]]) => {
    const km = Math.hypot((lat - sLat) * 111, (lon - sLon) * 111 * Math.cos((lat * Math.PI) / 180));
    if (!best || km < best.km) best = { id, km };
  });
  return best;
};
const WEATHER_STATION_STORAGE_KEY = 'dust-sampling.weather-station.v1';
const WEATHER_PLACE_STORAGE_KEY = 'dust-sampling.weather-place.v1';
// 모바일(웹)에서 기상청 자료를 받아 줄 중계 서버 주소 (relay/kma-relay.js 를 올린 Cloudflare Workers 주소)
const WEATHER_RELAY_STORAGE_KEY = 'dust-sampling.weather-relay.v1';
// 날짜(YYYY-MM-DD)와 시각(HH:MM)으로 조회할 정시를 정한다. 시각이 없으면 오늘은 지금 시각, 지난 날은 12시
const buildKmaObservationTime = (date, timeText) => {
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const today = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  const day = /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) ? String(date) : today;
  if (day > today) return null;
  const m = /^(\d{1,2}):(\d{2})$/.exec(String(timeText || '').trim());
  let hour = m ? Math.min(23, parseInt(m[1], 10)) : (day === today ? now.getHours() : 12);
  if (day === today) hour = Math.min(hour, now.getHours());
  return { day, hour, tm: `${day.replace(/-/g, '.')}.${pad(hour)}:00` };
};
// 현재일기 글자(비·눈·안개 등)가 있으면 그것을, 없으면 전운량(10분위)으로 하늘 상태를 정한다
const describeKmaWeather = (obs) => {
  const text = simplifyWeatherText(obs.weather);
  if (text) return text;
  if (obs.cloud === null || obs.cloud === undefined) return '';
  if (obs.cloud <= 5) return '맑음';
  return obs.cloud <= 8 ? '구름많음' : '흐림';
};
// 무인 관측 지점은 하늘 상태(현재일기·운량)를 재지 않는다. 그럴 때는 하늘 상태를 재는 가장 가까운 지점의 값을 빌린다
const findNearestKmaSky = (stations, lat, lon) => {
  if (!Number.isFinite(lat) || !Number.isFinite(lon)) return null;
  let best = null;
  (stations || []).forEach((item) => {
    const text = describeKmaWeather(item);
    const pos = KMA_STATION_COORDS[item.stn];
    if (!text || !pos) return;
    const km = Math.hypot((lat - pos[0]) * 111, (lon - pos[1]) * 111 * Math.cos((lat * Math.PI) / 180));
    if (!best || km < best.km) best = { text, name: item.name, km };
  });
  return best;
};

// 엑셀 저장 이름: 폴더 = 날짜_사업장명_#배출구, 파일 = 날짜_기록부명_사업장명_#배출구
// folderDate: 묶음 폴더 이름에 쓸 날짜(그 측정의 첫날). 없으면 파일의 날짜와 같다
const buildExportNames = ({ date, title, company, location, ext, folderDate }) => {
  const clean = (v) => String(v || '').replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, ' ').trim();
  // 날짜는 20261029처럼 붙여 쓴다
  const day = (clean(date) || new Date().toISOString().slice(0, 10)).replace(/[-./\s]/g, '');
  const folderDay = clean(folderDate) ? clean(folderDate).replace(/[-./\s]/g, '') : day;
  const site = clean(company);
  const stackRaw = clean(location);
  const stack = stackRaw ? (stackRaw.startsWith('#') ? stackRaw : `#${stackRaw}`) : '';
  const join = (parts) => parts.filter(Boolean).join('_').replace(/[. ]+$/, '');
  return {
    folder: join([folderDay, site, stack]),
    file: `${join([day, clean(title), site, stack])}.${ext}`,
  };
};

// 프로필 사진: 이 기기에 저장하는 작은 이미지(data URL)만 허용
const AVATAR_MAX_LENGTH = 300000;
const sanitizeAvatarUrl = (value) => (
  typeof value === 'string' && /^data:image\/(png|jpeg|webp);base64,/.test(value) && value.length <= AVATAR_MAX_LENGTH ? value : ''
);
// 고른 사진을 가운데 기준 정사각형으로 잘라 256px JPEG로 줄인다
const resizeImageFileToAvatar = (file) => new Promise((resolve, reject) => {
  const url = URL.createObjectURL(file);
  const img = new Image();
  img.onload = () => {
    try {
      const size = 256;
      const side = Math.min(img.naturalWidth, img.naturalHeight);
      const canvas = document.createElement('canvas');
      canvas.width = size; canvas.height = size;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, size, size);
      ctx.drawImage(img, (img.naturalWidth - side) / 2, (img.naturalHeight - side) / 2, side, side, 0, 0, size, size);
      resolve(canvas.toDataURL('image/jpeg', 0.85));
    } catch (error) { reject(error); } finally { URL.revokeObjectURL(url); }
  };
  img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('image load failed')); };
  img.src = url;
});

// 자바스크립트 부동소수점 오차 방지용 안전한 반올림 함수 (K * dp 오차 보정용)
const roundDH = (val) => {
  return (Math.round((val + Number.EPSILON) * 100) / 100).toFixed(2);
};

const roundFixed = (val, digits = 2) => {
  const num = Number(val);
  if (!Number.isFinite(num)) return '-';
  const factor = Math.pow(10, digits);
  return (Math.round((num + Number.EPSILON) * factor) / factor).toFixed(digits);
};

// 결과 표기용 반올림: 엑셀의 표시 형식과 같은 4사5입(값의 유효 15자리 기준)으로 소수 digits 자리까지 맺는다.
// (toFixed만 쓰면 1.005가 1.00으로 나오는 것처럼 이진수 오차로 엑셀과 달라질 수 있다)
const roundLikeExcel = (value, digits) => {
  const num = Number(value);
  if (!Number.isFinite(num)) return '-';
  const text = String(Math.abs(Number(num.toPrecision(15))));
  if (/e/i.test(text)) return num.toFixed(digits);
  const rounded = Number(`${Math.round(Number(`${text}e${digits}`))}e-${digits}`);
  return (num < 0 && rounded !== 0 ? -rounded : rounded).toFixed(digits);
};
// 최종값 맺음 (대기오염공정시험기준 총칙 1.6·2.14.2): 계산 자리수(calcDigits)까지 구하고 그 아래는 버린 뒤(TRUNC),
// 표시 자리수(showDigits)로 한 번 4사5입(ROUND)한다. 엑셀에는 같은 모양의 ROUND(TRUNC(값,계산 자리),표시 자리)로 적는다.
// 중간 계산에는 쓰지 않는다 → 다음 계산은 언제나 맺지 않은 원래 값으로 한다
const truncLikeExcel = (value, digits) => {
  const num = Number(value);
  if (!Number.isFinite(num)) return NaN;
  const text = String(Math.abs(Number(num.toPrecision(15))));
  if (/e/i.test(text)) return Math.trunc(num * 10 ** digits) / 10 ** digits;
  const cut = Number(`${Math.trunc(Number(`${text}e${digits}`))}e-${digits}`);
  return num < 0 && cut !== 0 ? -cut : cut;
};
const roundFinal = (value, calcDigits, showDigits) => {
  if (value === '' || value === null || value === undefined) return '-';
  const cut = truncLikeExcel(value, calcDigits);
  return Number.isFinite(cut) ? roundLikeExcel(cut, showDigits) : '-';
};
const finalFormula = (expr, calcDigits, showDigits) => `ROUND(TRUNC(${expr},${calcDigits}),${showDigits})`;
// 등속흡인계수: 기록부에 적히는 값(소수 첫째 자리로 맺은 값)으로 보이고, 그 값이 90 이상 110 이하이면 적합으로 본다.
// 근거: 대기오염공정시험기준 총칙 1.6·2.14.2(한 자리 더 계산해 4사5입으로 맺어 기록), 2.13.6("a ~ b"는 a 이상 b 이하), ES 01301.1f 5.2.12(90 % ~ 110 %)
const showIsokinetic = (value) => (Number.isFinite(Number(value)) && value !== '' && value !== null ? roundFinal(Number(value), EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show) : '-');
const isIsokineticInRange = (value) => { const shown = Number(showIsokinetic(value)); return Number.isFinite(shown) && shown >= 90 && shown <= 110; };

// 유량 결과 표기: 자리수 규정이 없어 총칙 2.14.2에 따라 둘째 자리까지 구해 버리고 첫째 자리로 4사5입 (엑셀 결과보고서와 같은 값)
const formatFlowDisplay = (val) => {
  const num = Number(val);
  if (!Number.isFinite(num)) return '-';
  return roundFinal(num, EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show);
};

// 오리피스 차압과 동압의 상관계수 Kf의 상수 (ES 01301.1f 5.2.7.2 식 4, 부록 10.1 단위 (mmH2O·mm⁴)⁻¹)
//   Kf = 7.45×10⁻⁵ × Cp² × ΔH@ × Dn⁴ × (1 − Xw/100)² × (Md × Tm × Pg) / (Mw × Tg × Pa),  ΔH = Kf × Pv
//   ΔH@는 0 ℃, 760 mmHg 기준 오리피스미터계수(주 6). 1e에는 이 식이 없었고, 그동안 회사 양식·프로그램이 쓰던
//   8.001×10⁻⁵는 미국 EPA Method 5 식(ΔH@ 기준 68 °F)을 mm 단위로 옮긴 값이다 (두 값의 비 0.931 ≈ 273/293)
// 엑셀로 뽑기 전에 빠진 칸을 찾는다 (화면에서 '현재 내용 엑셀로 추출'을 누를 때 한 번 보여 준다).
// 꼭 있어야 기록부가 완성되는 칸만 본다. 돌려주는 값: ['일반 사항: 측정 일자, 대기압', …]
const findMissingForExport = (data, sheetId) => {
  const blank = (v) => String(v ?? '').trim() === '';
  const groups = [];
  const add = (title, names) => { if (names.length) groups.push(`${title}: ${names.join(', ')}`); };
  const pick = (pairs) => pairs.filter(([key]) => { const empty = blank(data?.[key]); if (empty && !groups.firstKey) groups.firstKey = key; return empty; }).map(([, label]) => label);
  const isFlow = sheetId === 'flow';
  add('일반 사항', pick([['date', '측정 일자'], ['company', '사업장명'], ['location', '배출구명'], ['sampler', '작성자'], ['weather', '날씨'], ['atmTemp', '대기 온도'], ['atmPressure', '대기압']]));
  const rect = data?.stackShape === 'rect';
  add('배출구 제원', pick(rect ? [['stackDiameter', '굴뚝 깊이'], ['stackSide', '굴뚝 폭']] : [['stackDiameter', '굴뚝 내경']]));
  const analyzer = Array.isArray(data?.gasAnalyzer) ? data.gasAnalyzer : [];
  if (!analyzer.some((row) => !blank(row?.o2))) add('배출가스 조성', ['O₂ 측정값']);
  const points = Array.isArray(data?.points) ? data.points : [];
  const countBlank = (rows, key) => rows.filter((row) => blank(row?.[key])).length;
  const pointNames = [['dp', '동압'], ['sp', '정압'], ['ts', '온도']]
    .map(([key, label]) => [label, countBlank(points, key)])
    // 정압은 한 점만 재서 적는 경우가 있으므로 전부 비었을 때만 알린다
    .filter(([label, n]) => (label === '정압' ? n === points.length : n > 0))
    .map(([label, n]) => `${label} (${points.length}점 중 ${n}점 빔)`);
  add('측정점별 동압·온도', points.length ? pointNames : ['측정점이 없음']);
  if (!isFlow) {
    const names = pick([['samplingStartTime', '채취 시작 시각'], ['samplingEndTime', '채취 종료 시각'], ['nozzleDiameter', '노즐 직경'], ['gasMeterFactor', '가스미터 보정계수(Yd)']]);
    const meters = Array.isArray(data?.gasMeters) ? data.gasMeters : [];
    const emptyVolume = countBlank(meters, 'volume');
    if (!meters.length) names.push('기록표가 없음');
    // 기록표는 줄을 다 쓰지 않는 경우가 많으므로 전부 비었을 때만 알린다
    else if (emptyVolume === meters.length) names.push('기록표 가스미터 값 (전부 빔)');
    add('시료 채취 기록', names);
  }
  if (sheetId === 'dust') add('먼지 시료 무게', pick([['filterInitial', '여과지 채취 전 무게'], ['filterFinal', '여과지 채취 후 무게']]));
  return groups;
};

/* global __APP_VERSION__, __APP_BUILD_DATE__ */
// 화면에 보이는 버전 표시 (vite.config.js 에서 빌드할 때 넣어 준다)
const APP_VERSION_LABEL = `버전 ${__APP_VERSION__}${__APP_BUILD_DATE__ ? ` (${__APP_BUILD_DATE__})` : ''}`;
const orificeKfConstant = (rev) => (rev === '1e' ? 8.001e-5 : 7.45e-5);
const orificeKfConstantExcel = (rev) => (rev === '1e' ? '8.001*10^-5' : '7.45*10^-5');
// ── 공정시험기준 개정 이력 ──
// 먼지·금속·수은·PAHs(벤조(a)피렌) 기록부는 모두 ES 01301.1(배출가스 중 먼지 – 반자동식 측정법)의 등속흡입 채취 방법과 기록지를 쓴다.
// 기록부마다 적용한 개정본을 함께 저장해 두고, 예전 기록부를 다시 뽑을 때는 그때의 기준(식·상수·기록지 배열)으로 나오게 한다.
//  from: 그 개정본을 적용하기 시작하는 측정일(시행일). 개정본을 고르지 않은 기록부(이 기능 이전에 저장한 것 포함)는 측정일로 정한다.
//        (1f 시행일 2026-12-07: 사용자 확인)
//        (1e: 국립환경과학원고시 제2024-34호, 2024-06-20 일부개정·시행으로 보인다. 고시 원문의 개정 목록까지는 확인하지 못했다)
const METHOD_REVISIONS = [
  { id: '1e', label: 'ES 01301.1e (2024.6.20. 개정)', from: '', summary: '표 3 기록지 · 오리피스 상관계수 상수 8.001×10⁻⁵ · 기호 V, r, Vic …' },
  { id: '1f', label: 'ES 01301.1f (2026.12.7. 개정)', from: '2026-12-07', summary: '표 1 기록지(플랜지 길이·r1~r5·합계/평균) · Kf 상수 7.45×10⁻⁵(식 4) · 식 3 노즐 직경 · 기호 v, ρ, Vlc …' },
];
const LATEST_METHOD_REV = METHOD_REVISIONS[METHOD_REVISIONS.length - 1].id;
const resolveMethodRev = (data) => {
  const chosen = String(data?.methodRev || '').trim();
  if (METHOD_REVISIONS.some((rev) => rev.id === chosen)) return chosen;
  const date = String(data?.date || '').slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return LATEST_METHOD_REV;
  let found = METHOD_REVISIONS[0].id;
  METHOD_REVISIONS.forEach((rev) => { if (!rev.from || date >= rev.from) found = rev.id; });
  return found;
};
// ES 01301.1f 식 3: 등속흡입을 위한 흡입노즐 직경 (mm)
//   Dn = √[ 606.98 × Vr × (P′a + ΔH@/13.6) ÷ (Tm × Cp × tr × (1 − Xw/100)) × √(Mw × Tg ÷ (Pg × Pv)) ]
//   Vr: 채취하고자 하는 흡입량(m³, 건식가스미터 조건) → 목표 채취량(SL)을 가스미터 온도·압력으로 환산해 넣는다
//   tr: 채취하고자 하는 시간(분), Tm·Tg: 절대온도(K), Pv: 평균 동압(mmH2O)
// 노즐 추천(ΔH 목표 기준)은 그대로 두고, 이 값은 "공정시험기준 식으로 계산한 직경"으로 함께 보여 주는 근거 자료다
const NOZZLE_EQ3_CONSTANT = 606.98;
const calcEq3NozzleDiameter = ({ targetSL, minutes, tm, pa, dHAt, cp, xw, mw, ts, pg, dp }) => {
  const Tm = tm + 273; const meterAbs = pa + dHAt / 13.6;
  const vr = (targetSL / 1000) * (Tm / 273) * (760 / meterAbs);
  const dn = Math.sqrt(((NOZZLE_EQ3_CONSTANT * vr * meterAbs) / (Tm * cp * minutes * (1 - xw / 100))) * Math.sqrt((mw * (ts + 273)) / (pg * dp)));
  return Number.isFinite(dn) && dn > 0 ? dn : NaN;
};
const calcExpectedOrificeDH = (kVal, dpVal) => {
  const kNum = parseFloat(kVal);
  const dpNum = parseFloat(dpVal);
  if (!Number.isFinite(kNum) || !Number.isFinite(dpNum)) return '-';
  // 엑셀과 동일하게 원값으로 곱한 뒤 최종값만 소수 둘째자리로 반올림
  return roundDH(kNum * dpNum);
};

const formatSavedDateTime = (value) => {
  const dt = new Date(value);
  if (!Number.isFinite(dt.getTime())) return '-';
  const yyyy = String(dt.getFullYear()).slice(2);
  const mm = String(dt.getMonth() + 1).padStart(2, '0');
  const dd = String(dt.getDate()).padStart(2, '0');
  const hh = String(dt.getHours()).padStart(2, '0');
  const min = String(dt.getMinutes()).padStart(2, '0');
  const ss = String(dt.getSeconds()).padStart(2, '0');
  return `${yyyy}. ${mm}. ${dd}. ${hh}:${min}:${ss}`;
};

const formatKFactorDisplay = (value) => {
  const num = parseFloat(value);
  return Number.isFinite(num) ? num.toFixed(2) : '-';
};

const PresetSaveIcon = ({ className = 'w-3.5 h-3.5' }) => (
  <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
    <path d="M5 4.75h11.2l2.05 2.05V19.25H5V4.75Z" stroke="currentColor" strokeWidth="1.6" />
    <path d="M8 4.75V9h7V4.75" stroke="currentColor" strokeWidth="1.6" />
    <path d="M8 14.25h7v5H8v-5Z" stroke="currentColor" strokeWidth="1.6" />
  </svg>
);

// 기록지 섹션 번호 줄: 머리글 아래에 붙어 스크롤해도 따라오고, 보고 있는 섹션을 표시
const SheetSectionNav = ({ scope }) => {
  const [items, setItems] = useState([]);
  const [active, setActive] = useState('');
  useEffect(() => {
    const heads = Array.from(document.querySelectorAll('h2.ds-sec-title'));
    const next = heads.map((h, i) => {
      const num = h.querySelector('.ds-sec-num')?.textContent?.trim() || String(i + 1);
      const title = (h.textContent || '').replace(num, '').replace(/\s*\(.*$/, '').trim();
      if (!h.id) h.id = `ds-sec-${scope}-${num}`;
      return { id: h.id, num, title };
    });
    const frame = requestAnimationFrame(() => setItems(next));
    if (!heads.length) return () => cancelAnimationFrame(frame);
    // 보고 있는 섹션 = 화면 위쪽(번호 줄 아래)을 지나간 마지막 제목
    let ticking = false;
    const update = () => {
      ticking = false;
      const line = 72;
      let current = heads[0];
      heads.forEach((h) => { if (h.getBoundingClientRect().top <= line) current = h; });
      setActive(current.id);
    };
    const onScroll = () => { if (!ticking) { ticking = true; requestAnimationFrame(update); } };
    window.addEventListener('scroll', onScroll, { passive: true });
    window.addEventListener('resize', onScroll);
    onScroll();
    return () => { cancelAnimationFrame(frame); window.removeEventListener('scroll', onScroll); window.removeEventListener('resize', onScroll); };
  }, [scope]);
  if (items.length < 2) return null;
  return (
    <nav className="ds-secnav" aria-label="기록지 섹션">
      {items.map((item) => (
        <a
          key={item.id}
          href={`#${item.id}`}
          className={`ds-secnav-item${active === item.id ? ' is-active' : ''}`}
          onClick={(e) => { e.preventDefault(); document.getElementById(item.id)?.scrollIntoView({ behavior: 'smooth', block: 'start' }); setActive(item.id); }}
        >
          <span className="ds-secnav-num">{item.num}</span>
          <span className="ds-secnav-title">{item.title}</span>
        </a>
      ))}
    </nav>
  );
};

// 가로로 긴 표 상자. 표가 길어서 상자의 아래쪽(가로 스크롤 막대)이 화면 밖에 있을 때는,
// 같은 일을 하는 가로 스크롤 막대를 화면 아래에 붙여 따라다니게 한다. 상자의 아래쪽이 보이면 사라진다.
// 상자의 위쪽이 화면 밖으로 올라갔을 때는 머리줄을 내려 보낼 거리(--sp-pin-top)도 알려 준다
function StickyScrollX({ className, children }) {
  const boxRef = useRef(null);
  const barRef = useRef(null);
  const [bar, setBar] = useState({ show: false, width: 0, bottom: 0 });
  useEffect(() => {
    const box = boxRef.current;
    if (!box) return undefined;
    const update = () => {
      const rect = box.getBoundingClientRect();
      // 화면 아래에 붙어 있는 버튼 줄(저장·엑셀 추출)이 있으면 그 위까지만 보이는 곳으로 친다
      const footer = document.querySelector('.ds-actionbar');
      const footerRect = footer ? footer.getBoundingClientRect() : null;
      const stuck = footerRect && footerRect.height > 0 && footerRect.bottom >= window.innerHeight - 2 && footerRect.top < window.innerHeight;
      const viewH = stuck ? footerRect.top : window.innerHeight;
      const bottom = Math.max(0, Math.round(window.innerHeight - viewH));
      // 머리줄: 화면 위에 붙어 있는 섹션 메뉴 줄이 있으면 그 바로 아래를 보이는 곳의 맨 위로 친다
      const nav = document.querySelector('.ds-secnav');
      const navRect = nav ? nav.getBoundingClientRect() : null;
      const viewTop = navRect && navRect.height > 0 && navRect.top <= 1 && navRect.bottom > 0 ? navRect.bottom : 0;
      const pinTop = Math.max(0, Math.min(Math.round(viewTop - rect.top), Math.round(rect.height) - 140));
      box.style.setProperty('--sp-pin-top', `${pinTop}px`);
      const overflows = box.scrollWidth > box.clientWidth + 1;
      // 상자 아래쪽이 보이는 곳 밖이고, 상자 위쪽은 충분히 들어와 있을 때만
      const show = overflows && rect.bottom > viewH - 2 && rect.top < viewH - 90;
      // 두 막대가 움직일 수 있는 거리를 똑같이 맞춘다 (상자는 세로 스크롤 막대만큼 좁다)
      const width = box.scrollWidth + (box.offsetWidth - box.clientWidth);
      setBar((prev) => (prev.show === show && prev.width === width && prev.bottom === bottom ? prev : { show, width, bottom }));
    };
    const fromBox = () => { const el = barRef.current; if (el && el.scrollLeft !== box.scrollLeft) el.scrollLeft = box.scrollLeft; };
    update();
    window.addEventListener('scroll', update, { passive: true, capture: true });
    window.addEventListener('resize', update);
    box.addEventListener('scroll', fromBox, { passive: true });
    const observer = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(update) : null;
    if (observer) { observer.observe(box); if (box.firstElementChild) observer.observe(box.firstElementChild); }
    return () => {
      window.removeEventListener('scroll', update, { capture: true });
      window.removeEventListener('resize', update);
      box.removeEventListener('scroll', fromBox);
      if (observer) observer.disconnect();
    };
  }, []);
  // 막대가 나타날 때 상자의 현재 위치에 맞춘다
  useEffect(() => {
    if (bar.show && barRef.current && boxRef.current) barRef.current.scrollLeft = boxRef.current.scrollLeft;
  }, [bar.show, bar.width]);
  return (
    <div className="relative">
      <div ref={boxRef} className={className}>{children}</div>
      <div
        ref={barRef}
        className="sp-sticky-scroll-x"
        style={{ display: bar.show ? 'block' : 'none', bottom: `${bar.bottom}px` }}
        onScroll={(e) => { const box = boxRef.current; if (box && box.scrollLeft !== e.currentTarget.scrollLeft) box.scrollLeft = e.currentTarget.scrollLeft; }}
        aria-hidden="true"
      >
        <div style={{ width: `${bar.width}px`, height: '1px' }} />
      </div>
    </div>
  );
}

// 프로그램을 켤 때의 첫 화면(본 창): 로고 글자가 하나씩 부드럽게 떠오르고 굴뚝이 솟아 연기가 흐른 뒤, 로고가 첫 화면의 제목 자리로 올라가며 풍경이 드러난다.
// 한 번 켤 때 한 번만 보인다(새로 고침 때는 건너뛴다). '움직임 끄기'면 보이지 않는다
(() => {
  if (typeof window === 'undefined' || IS_POPUP_WINDOW) return null;
  try {
    // 자동 시험(브라우저를 프로그램이 조종할 때)은 기다리지 않게 건너뛴다. 주소에 ?boot=1을 붙이면 시험에서도 본다
    const forced = /[?&]boot=1/.test(window.location.search);
    if (!forced && (navigator.webdriver || sessionStorage.getItem('stackpilot:boot') === '1')) return null;
    sessionStorage.setItem('stackpilot:boot', '1');
  } catch { return null; }
  if (spMotionOff() || (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches)) return null;
  // 첫 화면과 같은 하늘색·로고 색으로 (시간대·테마 설정을 따른다): 걷힐 때 색이 바뀌어 보이지 않게
  let theme = SCENE_THEMES.basic.day;
  try {
    const mode = sanitizeSkyPreviewMode(localStorage.getItem(STORAGE_KEYS.skyPreviewMode));
    theme = getSceneTheme(readStoredAppTheme().sky, mode === 'auto' ? getSkyPhaseByHour() : mode);
  } catch { /* 기본 색으로 */ }
  const host = document.createElement('div');
  host.className = 'sp-boot';
  host.setAttribute('data-boot', '');
  host.style.setProperty('--boot-a', theme.sky[0]);
  host.style.setProperty('--boot-b', theme.sky[1]);
  host.style.setProperty('--boot-ink', theme.wm.ink);
  document.body.appendChild(host);
  const root = createRoot(host);
  root.render(
    <StackpilotWordmark tone={theme.wm} className="sp-boot-mark" intro />,
  );
  const shownAt = Date.now();
  let done = false;
  const remove = () => { if (done) return; done = true; root.unmount(); host.remove(); };
  const leave = () => {
    const mark = host.querySelector('.sp-boot-mark');
    const target = document.querySelector('.sp-menu h1 svg');
    const from = mark && mark.getBoundingClientRect();
    const to = target && target.getBoundingClientRect();
    host.classList.add('is-leaving');
    if (from && to && from.width > 0 && to.width > 0 && mark.animate) {
      target.style.visibility = 'hidden';
      const dx = (to.left + to.width / 2) - (from.left + from.width / 2);
      const dy = (to.top + to.height / 2) - (from.top + from.height / 2);
      const move = mark.animate(
        [{ transform: 'none' }, { transform: `translate(${dx}px, ${dy}px) scale(${to.width / from.width})` }],
        { duration: 1000, easing: 'cubic-bezier(0.65, 0, 0.25, 1)', fill: 'forwards' },
      );
      const swap = () => { target.style.visibility = ''; remove(); };
      move.onfinish = swap; move.oncancel = swap;
      window.setTimeout(swap, 3000);
    } else window.setTimeout(remove, 950);
  };
  // 로고가 다 그려진 뒤(2.5초쯤), 첫 화면이 준비되어 있으면 걷는다. 준비가 늦으면 조금 더 기다린다
  const tryLeave = () => {
    if (done) return;
    const ready = document.querySelector('.sp-menu h1 svg');
    if (ready || Date.now() - shownAt > 6000) leave(); else window.setTimeout(tryLeave, 120);
  };
  window.setTimeout(tryLeave, 2700);
  // 무슨 일이 있어도 화면을 가린 채로 남지 않게 한다
  window.setTimeout(remove, 10000);
  return null;
})();

export default function App() {
  // 색 테마: 'default'(기본) | 'earth'(세이지·베이지·테라코타). 이 기기에 저장하고 모든 창에 같이 적용
  const [palette, setPalette] = useState(() => readStoredAppTheme().palette);
  useEffect(() => {
    if (palette === 'earth') document.documentElement.dataset.palette = 'earth';
    else delete document.documentElement.dataset.palette;
  }, [palette]);
  useEffect(() => {
    const onPaletteStorage = (event) => {
      if (event.key === PALETTE_STORAGE_KEY) setPalette(event.newValue === 'earth' ? 'earth' : 'default');
    };
    window.addEventListener('storage', onPaletteStorage);
    return () => window.removeEventListener('storage', onPaletteStorage);
  }, []);
  // ── 기상청 자료 가져오기 ──
  const [weatherStation, setWeatherStation] = useState(() => {
    try { const saved = localStorage.getItem(WEATHER_STATION_STORAGE_KEY); return KMA_STATIONS.some(([id]) => id === saved) ? saved : '108'; } catch { return '108'; }
  });
  const [weatherBusy, setWeatherBusy] = useState(false);
  // 기상청 자료를 받는 길: 설치형은 프로그램이 직접, 웹(모바일)은 설정한 중계 서버를 거친다
  const [weatherRelay, setWeatherRelay] = useState(() => { try { return localStorage.getItem(WEATHER_RELAY_STORAGE_KEY) || ''; } catch { return ''; } });
  const [weatherRelayDraft, setWeatherRelayDraft] = useState(null);
  const saveWeatherRelay = (value) => {
    const text = String(value || '').trim().replace(/\/+$/, '');
    if (text && !/^https:\/\/[^\s/]+(\/\S*)?$/.test(text)) { alert('https:// 로 시작하는 주소를 넣어 주세요.'); return; }
    setWeatherRelay(text);
    setWeatherRelayDraft(null);
    try { if (text) localStorage.setItem(WEATHER_RELAY_STORAGE_KEY, text); else localStorage.removeItem(WEATHER_RELAY_STORAGE_KEY); } catch (error) { console.error(error); }
  };
  const isDesktopApp = typeof window !== 'undefined' && Boolean(window.stackpilotDesktop?.fetchWeather);
  const weatherApi = (() => {
    if (isDesktopApp) return window.stackpilotDesktop;
    if (!weatherRelay) return null;
    // 사용자 정의 헤더 없이 GET만 보내면 브라우저가 사전 확인(preflight) 없이 바로 보낸다
    const relayFetch = (url) => fetch(`${weatherRelay}?u=${encodeURIComponent(url)}`);
    return {
      fetchWeather: (tm) => webFetchCityObservations(tm, relayFetch),
      searchPlaces: (query) => webSearchPlaces(query, relayFetch),
      fetchLocalWeather: (dongCode) => webFetchLocalWeather(dongCode, relayFetch),
    };
  })();
  const weatherUnavailableMessage = '모바일에서 기상청 자료를 쓰려면 ⚙ 설정의 "날씨 중계 주소"를 먼저 넣어 주세요.';
  // 검색해서 고른 장소(동 단위). 있으면 오늘 날씨는 그 동네 값으로 가져온다: { label, dongCode, lat, lon }
  const [weatherPlace, setWeatherPlace] = useState(() => {
    try {
      const saved = JSON.parse(localStorage.getItem(WEATHER_PLACE_STORAGE_KEY) || 'null');
      return saved && /^\d{10}$/.test(String(saved.dongCode || '')) ? saved : null;
    } catch { return null; }
  });
  const [weatherPlaceResults, setWeatherPlaceResults] = useState(null); // null: 검색 전, []: 결과 없음
  const saveWeatherPlace = (place) => {
    setWeatherPlace(place);
    try {
      if (place) localStorage.setItem(WEATHER_PLACE_STORAGE_KEY, JSON.stringify(place));
      else localStorage.removeItem(WEATHER_PLACE_STORAGE_KEY);
    } catch (error) { console.error(error); }
  };
  const changeWeatherStation = (stn, { keepPlace = false } = {}) => {
    setWeatherStation(stn);
    // 관측 지점을 직접 고르면 검색해 둔 장소는 지운다
    if (!keepPlace) { saveWeatherPlace(null); setWeatherPlaceResults(null); }
    try { localStorage.setItem(WEATHER_STATION_STORAGE_KEY, stn); } catch (error) { console.error(error); }
  };
  // 고른 지점의 정시 관측값을 받아 온다. 실패하면 알리고 null
  const fetchKmaObservation = async (date, timeText) => {
    if (!weatherApi) { alert(weatherUnavailableMessage); return null; }
    const when = buildKmaObservationTime(date, timeText);
    if (!when) { alert('측정 일자가 오늘보다 뒤라서 관측 자료가 없습니다.'); return null; }
    setWeatherBusy(true);
    try {
      // 장소를 검색해 두었고 측정일이 오늘이면: 그 동네의 현재 날씨(가까운 관측값 + 동네예보의 지금 하늘 상태)
      const now = new Date();
      const today = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
      if (weatherPlace && when.day === today && weatherApi.fetchLocalWeather) {
        try {
          const local = await weatherApi.fetchLocalWeather(weatherPlace.dongCode);
          if (local && (local.sky || local.humidity !== null || local.windDir)) {
            // 동네예보에서 하늘 상태를 못 읽었으면 가까운 관측 지점의 하늘 상태를 빌린다
            let sky = simplifyWeatherText(local.sky);
            let skyFrom = null;
            if (!sky) {
              try {
                const around = await weatherApi.fetchWeather(when.tm);
                skyFrom = findNearestKmaSky(around?.stations, Number(weatherPlace.lat), Number(weatherPlace.lon));
                if (skyFrom) sky = skyFrom.text;
              } catch (error) { console.error('가까운 지점의 하늘 상태 가져오기 실패:', error); }
            }
            return { name: weatherPlace.label, stn: '', weather: sky, weatherText: sky, skyFrom, cloud: null, temp: local.temp, humidity: local.humidity, windDir: local.windDir, windSpeed: local.windSpeed, shownTime: `${local.updated} 현재`, local: true };
          }
        } catch (error) {
          console.error('동네 날씨 가져오기 실패, 관측 지점 자료로 대신합니다:', error);
        }
      }
      const result = await weatherApi.fetchWeather(when.tm);
      const obs = (result?.stations || []).find((item) => item.stn === weatherStation);
      if (!obs) {
        alert(`기상청에 ${when.day} ${when.hour}시 관측 자료가 없습니다. 날짜와 시각을 확인해 주세요.`);
        return null;
      }
      // 고른 지점이 하늘 상태를 재지 않는 곳이면(무인 관측) 가장 가까운 유인 지점의 값을 쓴다
      let weatherText = describeKmaWeather(obs);
      let skyFrom = null;
      if (!weatherText) {
        const origin = weatherPlace && Number.isFinite(Number(weatherPlace.lat)) ? [Number(weatherPlace.lat), Number(weatherPlace.lon)] : KMA_STATION_COORDS[obs.stn];
        skyFrom = origin ? findNearestKmaSky(result.stations, origin[0], origin[1]) : null;
        if (skyFrom) weatherText = skyFrom.text;
      }
      return { ...obs, shownTime: String(result.tm || when.tm), weatherText, skyFrom };
    } catch (error) {
      console.error('기상청 자료 가져오기 실패:', error);
      alert('기상청 자료를 가져오지 못했습니다. 인터넷 연결을 확인하고 다시 시도해 주세요.');
      return null;
    } finally {
      setWeatherBusy(false);
    }
  };
  // 기온·기압은 현장에서 직접 잰 값을 적으므로 기상청 값으로 채우지 않는다
  const describeKmaObservation = (obs) => [
    obs.local ? `기상청 ${obs.name} · ${obs.shownTime}` : (weatherPlace ? `기상청 ${weatherPlace.label} 부근 · ${obs.shownTime} 관측` : `기상청 ${obs.name} 지점 · ${obs.shownTime} 관측`),
    `날씨 ${obs.weatherText || '(관측값 없음)'} · 습도 ${obs.humidity ?? '-'} % · 풍향 ${obs.windDir || '-'} · 풍속 ${obs.windSpeed ?? '-'} m/s`,
    ...(obs.skyFrom ? [`(날씨는 하늘 상태를 관측하는 가장 가까운 지점인 ${obs.skyFrom.name}의 값입니다. 약 ${Math.round(obs.skyFrom.km)} km)`] : []),
  ].join('\n');
  // 통합시료채취기록부: 그 일차의 기상·습도·풍향·풍속을 채운다 (시각은 그날 가장 이른 채취 시작 시각, 없으면 12시)
  const applyKmaWeatherToLogDay = async (dayIdx) => {
    const day = samplingLogData.days[dayIdx];
    if (!day || !day.date) { alert('먼저 채취일을 적어 주세요.'); return; }
    const starts = Object.values(samplingLogData.rows || {}).filter((row) => row && row.requested && row.dayIndex === dayIdx && /^\d{1,2}:\d{2}$/.test(String(row.start || ''))).map((row) => String(row.start).padStart(5, '0')).sort();
    // 기온·기압은 그날 저장한 기록부에 적어 둔 현장 측정값을 가져온다
    const fromSheets = findSiteWeatherFromSavedReports(day.date);
    const obs = await fetchKmaObservation(day.date, starts[0] || '');
    if (!obs && !fromSheets.temp && !fromSheets.pressure) return;
    if (!obs) {
      setSamplingLogData((prev) => ({ ...prev, days: prev.days.map((item, i) => (i === dayIdx ? { ...item, ...(fromSheets.temp ? { temp: fromSheets.temp } : {}), ...(fromSheets.pressure ? { pressure: fromSheets.pressure } : {}) } : item)) }));
      unsavedRef.current = true;
      alert(`${dayIdx + 1}일차의 기온·기압을 그날 저장한 기록부 값으로 채웠습니다.`);
      return;
    }
    setSamplingLogData((prev) => ({
      ...prev,
      days: prev.days.map((item, i) => (i === dayIdx ? {
        ...item,
        ...(fromSheets.temp ? { temp: fromSheets.temp } : {}),
        ...(fromSheets.pressure ? { pressure: fromSheets.pressure } : {}),
        weather: obs.weatherText || item.weather,
        humidity: obs.humidity === null ? item.humidity : String(obs.humidity),
        windDir: obs.windDir || item.windDir,
        windSpeed: obs.windSpeed === null ? item.windSpeed : String(obs.windSpeed),
      } : item)),
    }));
    unsavedRef.current = true;
    const sheetNote = fromSheets.temp || fromSheets.pressure
      ? `기온·기압은 그날 저장한 기록부 값(${[fromSheets.temp ? `${fromSheets.temp} ℃` : '', fromSheets.pressure ? `${fromSheets.pressure} mmHg` : ''].filter(Boolean).join(', ')})으로 채웠습니다.`
      : '기온과 기압은 사업장·배출구·날짜가 같은 저장 기록부가 없어 그대로 두었습니다.';
    alert(`${describeKmaObservation(obs)}\n\n${dayIdx + 1}일차의 기상·습도·풍향·풍속을 채웠습니다.\n${sheetNote}`);
  };
  // ── 날씨 위치 고르기: 지역 이름을 적어 기상청에서 찾고, 아래로 펼쳐지는 목록에서 고른다 ──
  const [weatherQuery, setWeatherQuery] = useState(null); // null이면 고른 위치 이름을 보여 준다
  const weatherSearchInputRef = useRef(null);
  const weatherPickerRef = useRef(null);
  const searchWeatherPlaces = async () => {
    const text = String(weatherSearchInputRef.current?.value || '').trim();
    if (!text) { alert('찾을 곳의 이름을 적어 주세요. (예: 안산, 고잔동, 온산읍)'); return; }
    if (!weatherApi) { alert(weatherUnavailableMessage); return; }
    setWeatherBusy(true);
    try {
      const list = await weatherApi.searchPlaces(text);
      setWeatherPlaceResults(Array.isArray(list) ? list : []);
    } catch (error) {
      console.error('장소 검색 실패:', error);
      alert('장소를 찾지 못했습니다. 인터넷 연결을 확인하고 다시 시도해 주세요.');
    } finally {
      setWeatherBusy(false);
    }
  };
  const chooseWeatherPlace = (item) => {
    const nearest = findNearestKmaStation(item.lat, item.lon);
    if (nearest) changeWeatherStation(nearest.id, { keepPlace: true });
    saveWeatherPlace({ label: item.address || item.title, dongCode: item.dongCode, lat: item.lat, lon: item.lon });
    setWeatherPlaceResults(null);
    setWeatherQuery(null);
  };
  // 목록 바깥을 누르면 목록을 닫는다
  useEffect(() => {
    if (weatherPlaceResults === null) return undefined;
    const onDown = (event) => {
      if (weatherPickerRef.current && !weatherPickerRef.current.contains(event.target)) { setWeatherPlaceResults(null); setWeatherQuery(null); }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [weatherPlaceResults]);
  const weatherStationSelect = (
    <span ref={weatherPickerRef} className="weather-picker">
      <input
        ref={weatherSearchInputRef}
        type="text"
        value={weatherQuery === null ? (weatherPlace ? weatherPlace.label : '') : weatherQuery}
        onFocus={(e) => e.target.select()}
        onChange={(e) => setWeatherQuery(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') { e.preventDefault(); searchWeatherPlaces(); }
          if (e.key === 'Escape') { setWeatherPlaceResults(null); setWeatherQuery(null); }
        }}
        placeholder="지역 이름 (예: 안산)"
        title="날씨를 가져올 위치. 지역 이름을 적고 Enter를 누르면 찾습니다"
        aria-label="날씨 위치"
        className="weather-picker-input"
      />
      <button type="button" onClick={searchWeatherPlaces} disabled={weatherBusy} className="px-2 py-1.5 rounded border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 font-bold text-xs disabled:opacity-50">{weatherBusy ? '찾는 중…' : '검색'}</button>
      {!weatherPlace && weatherPlaceResults === null && <span className="text-slate-500">위치를 정하지 않으면 서울 값을 가져옵니다</span>}
      {weatherPlaceResults !== null && (
        <div className="weather-picker-pop" role="listbox" aria-label="장소 검색 결과">
          <div className="weather-picker-head">
            <span>{weatherPlaceResults.length > 0 ? `검색 결과 ${weatherPlaceResults.length}곳` : '검색 결과 없음'}</span>
            <span role="button" tabIndex={0} className="weather-picker-close" onClick={() => { setWeatherPlaceResults(null); setWeatherQuery(null); }} onKeyDown={(e) => { if (e.key === 'Enter') { setWeatherPlaceResults(null); setWeatherQuery(null); } }}>닫기</span>
          </div>
          {weatherPlaceResults.length === 0 && <div className="weather-picker-empty">동 이름이나 시·군 이름으로 다시 찾아 보세요.</div>}
          {weatherPlaceResults.map((item) => {
            const title = String(item.title || '').trim();
            const address = String(item.address || '').trim();
            return (
              <div key={`${title}-${address}-${item.dongCode}`} role="option" aria-selected="false" tabIndex={0} className="weather-picker-item" onClick={() => chooseWeatherPlace(item)} onKeyDown={(e) => { if (e.key === 'Enter') chooseWeatherPlace(item); }}>
                <span className="weather-picker-title">{title || address}</span>
                {address && address !== title && <span className="weather-picker-address">{address}</span>}
              </div>
            );
          })}
        </div>
      )}
    </span>
  );

  const changePalette = (next) => {
    const value = next === 'earth' ? 'earth' : 'default';
    setPalette(value);
    try { localStorage.setItem(PALETTE_STORAGE_KEY, value); } catch (error) { console.error(error); }
  };
  // 기록부 종류별 엑셀 양식 (먼지와 금속은 같은 양식 사용)
  const getTemplateUrlForSheet = (sheetId) => {
    const layout = EXPORT_TEMPLATE_LAYOUTS[sheetId] || EXPORT_TEMPLATE_LAYOUTS.dust;
    return `${import.meta.env.BASE_URL}templates/${layout.file}`;
  };
  const [selectedSheet, setSelectedSheet] = useState('');
  const [nozzleSet, setNozzleSet] = useState(cloneDefaultNozzles);
  const [groupNozzleSets, setGroupNozzleSets] = useState(() => getStoredGroupNozzlesForUser(''));
  // 지금 열린 기록부가 쓰는 노즐 세트 (편집·추천 모두 이 세트 기준)
  const activeNozzleGroup = getNozzleGroupForSheet(selectedSheet);
  const activeNozzleSet = activeNozzleGroup === 'dust' ? nozzleSet : (groupNozzleSets[activeNozzleGroup] || []);
  const setActiveNozzleSet = (updater) => {
    if (activeNozzleGroup === 'dust') { setNozzleSet(updater); return; }
    setGroupNozzleSets((prev) => ({
      ...prev,
      [activeNozzleGroup]: typeof updater === 'function' ? updater(prev[activeNozzleGroup] || []) : updater,
    }));
  };
  const getNozzleSetForSheet = (sheetId) => {
    const group = getNozzleGroupForSheet(sheetId);
    return group === 'dust' ? nozzleSet : (groupNozzleSets[group] || []);
  };
  const [samplers, setSamplers] = useState(cloneDefaultSamplers);
  const [gasSamplers, setGasSamplers] = useState(cloneDefaultGasSamplers);
  const [pitotPresets, setPitotPresets] = useState(cloneDefaultPitotPresets);

  // 빈 기록지 (처음 열 때·로그아웃·불러오기 전 초기화에 공통 사용)
  const createInitialFormData = () => ({
    date: '', company: '', location: '', sampler: '',
    // 적용 공정시험기준 개정본 ('' = 측정일 기준 자동, '1e'·'1f' = 직접 고름)
    methodRev: '',
    weather: '', atmTemp: '', atmPressure: '',
    // 기상청에서 받은 습도·풍향·풍속: 기록부에는 적는 칸이 없지만, 통합시료채취기록부의 그 일차 현장기상으로 넘긴다
    weatherHumidity: '', weatherWindDir: '', weatherWindSpeed: '',
    totalStackDepth: '', flangeLength: '', stackDiameter: '', stackShape: 'circle', stackSide: '', stackOrientation: 'vertical', rectReduce: 'all', pitotInfo: '', pitotFactor: '0.84',
    pitotPresetId: '',
    standardO2: '',
    gasAnalyzer: [
      { time: '', o2: '', co2: '', co: '', nox: '', sox: '' },
      { time: '', o2: '', co2: '', co: '', nox: '', sox: '' },
      { time: '', o2: '', co2: '', co: '', nox: '', sox: '' }
    ],
    moistureValues: ['', '', '', '', ''],
    moistureMethod: 'auto',
    preImpinger: createEmptyPreImpinger(),
    impingers: normalizeImpingers([], getImpingerStageCount('dust')),
    // 동정압 측정 시 가스미터 온도 (예비조사 Tm)
    traverseTmIn: '', traverseTmOut: '',
    points: [
      { id: 1, tp: '', sp: '', dp: '', ts: '' }, { id: 2, tp: '', sp: '', dp: '', ts: '' },
      { id: 3, tp: '', sp: '', dp: '', ts: '' }, { id: 4, tp: '', sp: '', dp: '', ts: '' },
      { id: 5, tp: '', sp: '', dp: '', ts: '' },
    ],
    samplerId: '', targetVolume: String(getDefaultTargetVolume(getHashSheetId())), planSamplingTime: String(DEFAULT_MEASURE_TOTAL_MINUTES), samplingStartTime: '', samplingEndTime: '',
    leakTest: createEmptyLeakTest(),
    gasMeterFactor: IS_DESKTOP_BUILD ? '' : '0.991', deltaHAt: IS_DESKTOP_BUILD ? '' : '47.6079',
    recommendedNozzleNum: '', recommendedNozzleDia: '', usedNozzleNum: '',
    nozzleDiameter: '', kFactor: '',
    gasMeters: createGasMeterRowsByPoints(5),
    filterId: '', filterInitial: '', filterFinal: '', remarks: ''
  });
  const [formData, setFormData] = useState(createInitialFormData);
  // '통합기록부 값 가져오기'에서 며칠차를 가져올지 고르는 창 (채취일이 이틀 이상일 때만 뜬다)
  const [logDayPicker, setLogDayPicker] = useState(null);
  // 이 기록부에 적용하는 공정시험기준 개정본 (고르지 않았으면 측정일로 정한다)
  const methodRev = resolveMethodRev(formData);

  const [secureUsers, setSecureUsers] = useState({});
  const [samplingLogData, setSamplingLogData] = useState(createEmptySamplingLog);
  // 기록부별 별도 창 핸들 (이미 열려 있으면 다시 띄우지 않고 앞으로 가져옴)
  const sheetWindowsRef = useRef({});
  // 저장본을 불러와 연 창들 (기록부 종류 → 창 목록)
  const sheetLoadWindowsRef = useRef({});
  // 통합 기록부 임시 저장본이 어느 사용자 키로 로드됐는지 (로드 전에 빈 내용으로 덮어쓰지 않도록)
  const [samplingLogDraftReadyKey, setSamplingLogDraftReadyKey] = useState('');
  const [samplingLogRequestedOnly, setSamplingLogRequestedOnly] = useState(false);
  // 물질별 채취 기록에서 한 일차만 보기: null이면 끔, 0~3이면 그 일차에 의뢰한 줄만
  const [samplingLogDayOnly, setSamplingLogDayOnly] = useState(null);
  // 측정점 표 자동 생성 옵션: 총 채취시간(분, 비우면 1단계 예상 채취시간 또는 60분), 행 간격(분)
  const [tableTotalMinutes, setTableTotalMinutes] = useState('');
  const [activeUser, setActiveUser] = useState('');
  const [activeUserReports, setActiveUserReports] = useState([]);
  const [isUserUnlocked, setIsUserUnlocked] = useState(false);
  const [loginUserId, setLoginUserId] = useState(BETA_USER_ID);
  const [loginPassword, setLoginPassword] = useState('');
  const [profileAvatarUrl, setProfileAvatarUrl] = useState('');
  const [profileNickname, setProfileNickname] = useState('');
  const [authModal, setAuthModal] = useState('');
  // ── 엑셀 저장 위치 (설치형 프로그램에서만): 이 폴더 아래에 "날짜_사업장명_#배출구" 폴더를 만들어 저장한다 ──
  const [exportBase, setExportBase] = useState('');
  const canSetExportBase = typeof window !== 'undefined' && Boolean(window.stackpilotDesktop?.getExportBase);
  useEffect(() => {
    if (authModal !== 'settings' || !canSetExportBase) return;
    window.stackpilotDesktop.getExportBase().then((dir) => setExportBase(String(dir || ''))).catch((error) => console.error(error));
  }, [authModal, canSetExportBase]);
  const chooseExportBase = async () => {
    try { setExportBase(String(await window.stackpilotDesktop.chooseExportBase() || '')); } catch (error) { console.error(error); alert('저장 위치를 바꾸지 못했습니다.'); }
  };
  const resetExportBase = async () => {
    try { setExportBase(String(await window.stackpilotDesktop.resetExportBase() || '')); } catch (error) { console.error(error); }
  };

  const [cloudSyncConfig, setCloudSyncConfig] = useState({ token: '', gistId: '' });
  const [cloudSyncBusy, setCloudSyncBusy] = useState(false);
  const [isStorageHydrated, setIsStorageHydrated] = useState(false);
  const isPresetHydratingRef = useRef(false);
  const vaultKeyRef = useRef({});
  const cloudSyncBusyRef = useRef(false);
  const autoCloudRestoreDoneRef = useRef({});
  const autoCloudRestoreInFlightRef = useRef(false);
  const autoCloudUploadTimerRef = useRef(null);
  const autoCloudUploadInFlightRef = useRef(false);
  const autoCloudUploadFailRef = useRef(null);
  const unsavedRef = useRef(false);

  // ── 표 채우기(필다운): 표 안의 칸에서 Ctrl+D = 바로 윗칸 값 복사, Ctrl+Shift+D = 지금 값을 아래 끝까지 채우기 ──
  // 화면의 모든 입력 표(측정 기록, 측정점, 가스 분석 등)에 공통으로 적용
  useEffect(() => {
    const onKeyDown = async (event) => {
      if (!(event.ctrlKey || event.metaKey) || event.altKey || String(event.key).toLowerCase() !== 'd') return;
      const field = event.target;
      if (!(field instanceof HTMLInputElement || field instanceof HTMLSelectElement)) return;
      const found = fillPeerFinder(field);
      if (!found) return;
      event.preventDefault();
      const { rows, rowIdx, peerOf } = found;
      if (event.shiftKey) {
        await fillValueInto(rows.slice(rowIdx + 1).map(peerOf).filter(Boolean), field.value);
      } else {
        for (let i = rowIdx - 1; i >= 0; i--) {
          const above = peerOf(rows[i]);
          if (!above) continue;
          if (above.value !== field.value) fillSetFieldValue(field, above.value);
          break;
        }
      }
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, []);

  // ── 끌어서 채우기: 측정점 표·측정 기록표(.fill-drag-table)에서 칸을 고르면 오른쪽 아래에 작은 손잡이가 생기고,
  //    그 손잡이를 아래(또는 위)로 끌면 지나간 칸에 같은 값이 들어간다 (엑셀의 채우기 핸들) ──
  useEffect(() => {
    const handle = document.createElement('div');
    handle.className = 'fill-handle';
    handle.title = '끌어서 같은 값 채우기';
    handle.style.display = 'none';
    document.body.appendChild(handle);
    let source = null;
    let drag = null;
    const place = () => {
      if (!source || !source.isConnected) { handle.style.display = 'none'; return; }
      const rect = source.getBoundingClientRect();
      // 화면 아래에 붙어 있는 저장 버튼 줄에 가려진 칸에는 손잡이를 그리지 않는다
      const bar = document.querySelector('.ds-actionbar');
      const barTop = bar && getComputedStyle(bar).position === 'sticky' ? bar.getBoundingClientRect().top : window.innerHeight;
      if (rect.width === 0 || rect.bottom < 70 || rect.bottom > Math.min(window.innerHeight, barTop)) { handle.style.display = 'none'; return; }
      handle.style.display = 'block';
      handle.style.left = `${rect.right - 5}px`;
      handle.style.top = `${rect.bottom - 5}px`;
    };
    const clearMarks = () => document.querySelectorAll('.fill-target').forEach((el) => el.classList.remove('fill-target'));
    const onFocusIn = (event) => {
      if (drag) return;
      const field = event.target;
      const ok = (field instanceof HTMLInputElement || field instanceof HTMLSelectElement) && field.closest('.fill-drag-table tbody td') && fillCellFields(field.closest('td')).includes(field);
      source = ok ? field : null;
      place();
    };
    const onFocusOut = () => { if (!drag) { source = null; setTimeout(() => { if (!source && !drag) handle.style.display = 'none'; }, 0); } };
    const targetsAt = (clientY) => {
      const { rows, rowIdx, peerOf } = drag.found;
      // 포인터가 놓인 행 찾기 (표 밖으로 나가면 가장 가까운 끝 행)
      let hit = rowIdx;
      rows.forEach((r, i) => {
        const rect = r.getBoundingClientRect();
        if (clientY >= rect.top && clientY < rect.bottom) hit = i;
      });
      const first = rows[0].getBoundingClientRect();
      const last = rows[rows.length - 1].getBoundingClientRect();
      if (clientY < first.top) hit = 0;
      if (clientY >= last.bottom) hit = rows.length - 1;
      const [from, to] = hit >= rowIdx ? [rowIdx + 1, hit] : [hit, rowIdx - 1];
      const list = [];
      for (let i = from; i <= to; i++) { const peer = peerOf(rows[i]); if (peer) list.push(peer); }
      return list;
    };
    const onPointerDown = (event) => {
      if (!source) return;
      const found = fillPeerFinder(source);
      if (!found) return;
      event.preventDefault();
      drag = { found, value: source.value, targets: [] };
      handle.setPointerCapture(event.pointerId);
      document.body.classList.add('fill-dragging');
    };
    const onPointerMove = (event) => {
      if (!drag) return;
      clearMarks();
      drag.targets = targetsAt(event.clientY);
      drag.targets.forEach((el) => el.classList.add('fill-target'));
    };
    const onPointerUp = async (event) => {
      if (!drag) return;
      const { targets, value } = drag;
      try { handle.releasePointerCapture(event.pointerId); } catch { /* 이미 풀림 */ }
      drag = null;
      document.body.classList.remove('fill-dragging');
      clearMarks();
      await fillValueInto(targets, value);
      place();
    };
    document.addEventListener('focusin', onFocusIn);
    document.addEventListener('focusout', onFocusOut);
    handle.addEventListener('pointerdown', onPointerDown);
    handle.addEventListener('pointermove', onPointerMove);
    handle.addEventListener('pointerup', onPointerUp);
    handle.addEventListener('pointercancel', onPointerUp);
    window.addEventListener('scroll', place, true);
    window.addEventListener('resize', place);
    return () => {
      document.removeEventListener('focusin', onFocusIn);
      document.removeEventListener('focusout', onFocusOut);
      window.removeEventListener('scroll', place, true);
      window.removeEventListener('resize', place);
      handle.remove();
    };
  }, []);
  const [cloudRetryTick, setCloudRetryTick] = useState(0);
  const lastAutoCloudUploadSignatureRef = useRef('');
  const csvImportInputRef = useRef(null);
  const [menuCheckedReportKeys, setMenuCheckedReportKeys] = useState([]);
  const [expandedReportGroups, setExpandedReportGroups] = useState([]);
  // 저장 목록에서 찾을 말 (사업장명·배출구·날짜·기록부 이름)
  const [reportSearch, setReportSearch] = useState('');
  const [noMotion, setNoMotion] = useState(() => { try { return localStorage.getItem(SP_NO_MOTION_KEY) === '1'; } catch { return false; } });
  const toggleNoMotion = (off) => {
    try { if (off) localStorage.setItem(SP_NO_MOTION_KEY, '1'); else localStorage.removeItem(SP_NO_MOTION_KEY); } catch (error) { console.error(error); }
    spApplyNoMotion();
    setNoMotion(off);
  };
  // 같은 사업장·배출구의 지난 기록에서 굴뚝 제원을 가져올지 묻는 띠를 닫은 사업장
  const [specOfferClosed, setSpecOfferClosed] = useState('');
  const [sheetCheckedReportKeys, setSheetCheckedReportKeys] = useState([]);
  const [recommendations, setRecommendations] = useState(null);
  const [presetHistory, setPresetHistory] = useState(readPresetHistory);
  // 노즐 추천에 쓰는 오리피스압(ΔH) 기준: 빠른 채취의 상한, 표준·안정 채취의 목표값. 이 기기에 기억한다
  const [dhTargets, setDhTargets] = useState(() => {
    try { return { ...DEFAULT_DH_TARGETS, ...(JSON.parse(localStorage.getItem(DH_TARGETS_STORAGE_KEY)) || {}) }; } catch { return { ...DEFAULT_DH_TARGETS }; }
  });
  const getDhTargets = () => {
    const pick = (key) => { const v = parseFloat(dhTargets[key]); return Number.isFinite(v) && v > 0 ? v : DEFAULT_DH_TARGETS[key]; };
    return { max: pick('max'), standard: pick('standard'), stable: pick('stable') };
  };
  const changeDhTarget = (key, value) => {
    setDhTargets((prev) => {
      const next = { ...prev, [key]: value };
      try { localStorage.setItem(DH_TARGETS_STORAGE_KEY, JSON.stringify(next)); } catch { /* 저장 못 해도 이번 계산엔 쓴다 */ }
      return next;
    });
    setRecommendations(null);
  };
  const [skyPhase, setSkyPhase] = useState(() => getSkyPhaseByHour());
  const [skyThemeId, setSkyThemeId] = useState(() => readStoredAppTheme().sky);
  // 테마를 고르면 배경과 기록부 색이 함께 바뀐다
  const changeAppTheme = (id) => {
    const next = sanitizeSkyTheme(id);
    setSkyThemeId(next);
    try { localStorage.setItem(STORAGE_KEYS.skyTheme, next); } catch { /* 저장 못 해도 이번 화면엔 쓴다 */ }
    changePalette(APP_THEME_PALETTES[next]);
  };
  useEffect(() => {
    // 예전에 따로 저장된 배경·색을 테마 하나로 맞춰 다시 적어 둔다
    try {
      const stored = readStoredAppTheme();
      if (localStorage.getItem(STORAGE_KEYS.skyTheme) !== stored.sky) localStorage.setItem(STORAGE_KEYS.skyTheme, stored.sky);
      if ((localStorage.getItem(PALETTE_STORAGE_KEY) || 'default') !== stored.palette) localStorage.setItem(PALETTE_STORAGE_KEY, stored.palette);
    } catch { /* 저장 못 해도 이번 화면엔 쓴다 */ }
    // 다른 창에서 테마를 바꾸면 이 창의 배경도 따라 바뀐다
    const onThemeStorage = (event) => {
      if (event.key === STORAGE_KEYS.skyTheme) setSkyThemeId(sanitizeSkyTheme(event.newValue));
    };
    window.addEventListener('storage', onThemeStorage);
    return () => window.removeEventListener('storage', onThemeStorage);
  }, []);
  const [skyPreviewMode, setSkyPreviewMode] = useState(() => {
    try {
      return sanitizeSkyPreviewMode(localStorage.getItem(STORAGE_KEYS.skyPreviewMode));
    } catch (error) {
      console.error('하늘 시간대 설정 로딩 실패:', error);
      return 'auto';
    }
  });
  const [skySeasonMode, setSkySeasonMode] = useState(() => {
    try { return sanitizeSkySeason(localStorage.getItem(STORAGE_KEYS.skySeason)); } catch { return 'auto'; }
  });
  const changeSkySeason = (value) => {
    const next = sanitizeSkySeason(value);
    setSkySeasonMode(next);
    try { localStorage.setItem(STORAGE_KEYS.skySeason, next); } catch { /* 저장 못 해도 이번 화면엔 쓴다 */ }
  };
  const [isMobileViewport, setIsMobileViewport] = useState(() => isMobileViewportWidth());
  const [isKFactorEditing, setIsKFactorEditing] = useState(false);
  const displayUserName = String(profileNickname || '').trim() || activeUser || '';
  const displayUserNameWithFallback = displayUserName || '미선택';

  useEffect(() => {
    cloudSyncBusyRef.current = cloudSyncBusy;
  }, [cloudSyncBusy]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.skyPreviewMode, sanitizeSkyPreviewMode(skyPreviewMode));
    } catch (error) {
      console.error('하늘 시간대 설정 저장 실패:', error);
    }
  }, [skyPreviewMode]);

  // 로그인하면 지금 저장돼 있는 교정값을 이력의 첫 줄로 남긴다 (이미 이력이 있는 장비는 건너뛴다)
  useEffect(() => {
    if (!isUserUnlocked || !activeUser) return undefined;
    const timer = setTimeout(() => {
      const pick = (userKey, globalKey, fallback, sanitize) => {
        const own = readStoredList(userKey);
        const list = own.length > 0 ? own : readStoredList(globalKey);
        return sanitize(list.length > 0 ? list : fallback) || [];
      };
      appendPresetHistory('sampler', null, pick(getUserSamplersStorageKey(activeUser), STORAGE_KEYS.samplers, cloneDefaultSamplers(), sanitizeSamplers), activeUser, '처음 등록값');
      appendPresetHistory('gas', null, pick(getUserGasSamplersStorageKey(activeUser), STORAGE_KEYS.gasSamplers, cloneDefaultGasSamplers(), sanitizeGasSamplers), activeUser, '처음 등록값');
      setPresetHistory(appendPresetHistory('pitot', null, pick(getUserPitotStorageKey(activeUser), STORAGE_KEYS.pitotPresets, cloneDefaultPitotPresets(), sanitizePitotPresets), activeUser, '처음 등록값'));
    }, 1200);
    return () => clearTimeout(timer);
  }, [isUserUnlocked, activeUser]);

  const canUseUserScopedPresets = (userId) => {
    const normalizedId = String(userId || '').trim().toLowerCase();
    return Boolean(normalizedId) && normalizedId !== BETA_USER_ID && normalizedId !== LEGACY_BETA_USER_ID;
  };

  useEffect(() => {
    if (!activeUser) {
      setCloudSyncConfig({ token: '', gistId: '' });
      return;
    }
    try {
      const raw = localStorage.getItem(getUserCloudSyncStorageKey(activeUser));
      if (!raw) {
        setCloudSyncConfig({ token: '', gistId: '' });
        return;
      }
      const parsed = sanitizeCloudSyncConfig(JSON.parse(raw));
      setCloudSyncConfig(parsed || { token: '', gistId: '' });
    } catch (error) {
      console.error('클라우드 동기화 설정 로딩 실패:', error);
      setCloudSyncConfig({ token: '', gistId: '' });
    }
  }, [activeUser]);

  useEffect(() => {
    let cancelled = false;

    const bootstrap = async () => {
      try {
        const rawNozzles = localStorage.getItem(STORAGE_KEYS.nozzles);
        const rawSamplers = localStorage.getItem(STORAGE_KEYS.samplers);
        const rawPitotPresets = localStorage.getItem(STORAGE_KEYS.pitotPresets);
        const rawSecureUsers = localStorage.getItem(STORAGE_KEYS.secureUsers);

        if (rawNozzles) {
          const parsedNozzles = sanitizeNozzleSet(JSON.parse(rawNozzles));
          if (!cancelled && parsedNozzles) setNozzleSet(parsedNozzles);
        }

        if (rawSamplers) {
          const parsedSamplers = sanitizeSamplers(JSON.parse(rawSamplers));
          if (!cancelled && parsedSamplers && parsedSamplers.length > 0) setSamplers(parsedSamplers);
        }

        if (rawPitotPresets) {
          const parsedPitotPresets = sanitizePitotPresets(JSON.parse(rawPitotPresets));
          if (!cancelled && parsedPitotPresets && parsedPitotPresets.length > 0) setPitotPresets(parsedPitotPresets);
        }

        const parsedUsers = rawSecureUsers ? sanitizeSecureUsers(JSON.parse(rawSecureUsers)) : null;
        let normalizedUsers = parsedUsers || {};
        if (!cancelled) setSecureUsers(normalizedUsers);

        let restored = false;
        // 프로그램을 켜면 언제나 로그인 화면부터: 본 창은 지난번 로그인을 되살리지 않는다.
        // 로그인한 본 창에서 띄운 기록부 창만 그 로그인을 이어받는다.
        const savedSession = IS_POPUP_WINDOW ? readSessionAuth() : null;
        if (savedSession) {
          const { userId, password } = savedSession;
          const targetUser = normalizedUsers[userId];

          if (targetUser) {
            try {
              const key = await deriveVaultKey(password, targetUser.salt);
              const verifierText = await decryptTextWithKey(key, targetUser.verifierIv, targetUser.verifierCipher);
              if (verifierText === `vault:${userId}:verified`) {
                const decrypted = await decryptJsonWithKey(key, targetUser.dataIv, targetUser.dataCipher);
                const reports = Array.isArray(decrypted) ? decrypted.filter(item => item && typeof item === 'object') : [];
                const fixedAvatarUrl = sanitizeAvatarUrl(targetUser.avatarUrl);

                if (targetUser.avatarUrl !== fixedAvatarUrl) {
                  normalizedUsers = {
                    ...normalizedUsers,
                    [userId]: {
                      ...targetUser,
                      avatarUrl: fixedAvatarUrl,
                      updatedAt: new Date().toISOString(),
                    },
                  };
                  if (!cancelled) setSecureUsers(normalizedUsers);
                }

                if (!cancelled) {
                  openUserSession(userId, key, reports, normalizedUsers[userId]);
                  restored = true;
                }
              }
            } catch (error) {
              console.error('자동 로그인 복원 실패:', error);
            }
          }
        }

        if (!restored && !cancelled) {
          // 본 창을 새로 켤 때는 저장된 로그인을 지우지 않는다 (지우면 열려 있는 다른 창이 저장 확인 없이 잠긴다). 다음 로그인 때 덮어쓴다
          if (IS_POPUP_WINDOW) clearSessionAuth();
          setActiveUser('');
          setLoginUserId(BETA_USER_ID);
          setIsUserUnlocked(false);
          setActiveUserReports([]);
          setLoginPassword('');
          setProfileAvatarUrl('');
          setProfileNickname('');
          setAuthModal('');
        }
      } catch (error) {
        console.error('로컬 저장값 로딩 실패:', error);
      } finally {
        if (!cancelled) setIsStorageHydrated(true);
      }
    };

    bootstrap();
    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    if (!isStorageHydrated || isPresetHydratingRef.current) return;
    try {
      const targetKey = canUseUserScopedPresets(activeUser)
        ? getUserNozzlesStorageKey(activeUser)
        : STORAGE_KEYS.nozzles;
      localStorage.setItem(targetKey, JSON.stringify(nozzleSet));
    } catch (error) {
      console.error('노즐 설정 저장 실패:', error);
    }
  }, [nozzleSet, isStorageHydrated, activeUser]);

  useEffect(() => {
    if (!isStorageHydrated || isPresetHydratingRef.current) return;
    try {
      localStorage.setItem(getGroupNozzlesStorageKey(activeUser), JSON.stringify(groupNozzleSets));
    } catch (error) {
      console.error('수은·PAHs 노즐 설정 저장 실패:', error);
    }
  }, [groupNozzleSets, isStorageHydrated, activeUser]);

  useEffect(() => {
    if (!isStorageHydrated || isPresetHydratingRef.current) return;
    try {
      const targetKey = canUseUserScopedPresets(activeUser)
        ? getUserSamplersStorageKey(activeUser)
        : STORAGE_KEYS.samplers;
      localStorage.setItem(targetKey, JSON.stringify(samplers));
    } catch (error) {
      console.error('샘플러 설정 저장 실패:', error);
    }
  }, [samplers, isStorageHydrated, activeUser]);

  useEffect(() => {
    if (!isStorageHydrated || isPresetHydratingRef.current) return;
    try {
      const targetKey = canUseUserScopedPresets(activeUser)
        ? getUserGasSamplersStorageKey(activeUser)
        : STORAGE_KEYS.gasSamplers;
      localStorage.setItem(targetKey, JSON.stringify(gasSamplers));
    } catch (error) {
      console.error('가스 샘플러 설정 저장 실패:', error);
    }
  }, [gasSamplers, isStorageHydrated, activeUser]);

  useEffect(() => {
    if (!isStorageHydrated || isPresetHydratingRef.current) return;
    try {
      const targetKey = canUseUserScopedPresets(activeUser)
        ? getUserPitotStorageKey(activeUser)
        : STORAGE_KEYS.pitotPresets;
      localStorage.setItem(targetKey, JSON.stringify(pitotPresets));
    } catch (error) {
      console.error('피토 프리셋 저장 실패:', error);
    }
  }, [pitotPresets, isStorageHydrated, activeUser]);

  useEffect(() => {
    if (!isStorageHydrated) return;
    try {
      // 다른 창에서 받아 온 값은 다시 써 보내지 않는다. 받은 값을 되쓰면, 다른 창이 연달아 두 번 저장했을 때
      // 앞의 값으로 뒤의 값을 덮어쓰고 창끼리 끝없이 주고받는다 (저장 목록이 계속 깜빡이고 방금 저장한 것이 사라질 수 있다)
      const next = JSON.stringify(secureUsers);
      secureUsersWrittenRef.current = next;
      if (next === secureUsersReceivedRef.current) return;
      if (localStorage.getItem(STORAGE_KEYS.secureUsers) !== next) localStorage.setItem(STORAGE_KEYS.secureUsers, next);
    } catch (error) {
      console.error('보안 사용자 저장 실패:', error);
      // 저장 공간이 가득 차면 "저장했습니다"만 보고 재시작 후 사라지는 일이 없도록 알린다
      alert('저장 공간이 가득 차서 방금 저장한 기록이 이 PC에 보관되지 않았습니다.\n오래된 리포트를 엑셀로 추출한 뒤 삭제하고 다시 저장해주세요.');
    }
  }, [secureUsers, isStorageHydrated]);

  useEffect(() => {
    if (!isStorageHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.activeUser, activeUser);
    } catch (error) {
      console.error('활성 사용자 저장 실패:', error);
    }
  }, [activeUser, isStorageHydrated]);

  // ── 통합 시료채취기록부: 창 사이 공유 ──
  // 입력 중인 내용을 사용자별 임시 저장본으로 보관하고, 다른 창(별도 창/메인 창)의 변경을 storage 이벤트로 받아 동기화
  // 따로 연 창(solo): 다른 통합시료채취기록부 창이 떠 있는데 저장본을 불러와 새로 연 창.
  // 통합시료채취기록부 창들은 적던 내용(임시본)을 서로 주고받으므로, 그대로 두면 불러온 저장본이 먼저 떠 있던 창의 내용을 덮어쓴다
  // → 이 창은 임시본을 읽지도 쓰지도 않고, '열려 있는 통합시료채취기록부'로도 치지 않는다 (기록부 저장 시 자동 반영은 먼저 떠 있던 창으로 간다)
  const [samplingLogSolo, setSamplingLogSolo] = useState(false);
  const [samplingLogModeReady, setSamplingLogModeReady] = useState(!OPENED_SAMPLING_LOG_LOADED);
  useEffect(() => {
    if (!OPENED_SAMPLING_LOG_LOADED) return;
    SAMPLING_LOG_OTHER_WINDOW_AT_START.then((otherOpen) => { setSamplingLogSolo(Boolean(otherOpen)); setSamplingLogModeReady(true); });
  }, []);
  const samplingLogDraftKey = activeUser && isUserUnlocked && samplingLogModeReady && !samplingLogSolo ? getSamplingLogDraftStorageKey(activeUser) : '';
  // 다른 창에서 받아 온 임시본(문자열). 받은 그대로라면 다시 써 보내지 않는다 —
  // 늦게 도착한 옛 이벤트를 받아 놓고 되쓰면 더 새 값을 덮어쓰기 때문
  const samplingLogReceivedRef = useRef('');
  // 다른 창에서 받아 온 저장 목록(문자열). 같은 이유로 되쓰지 않는다
  const secureUsersReceivedRef = useRef('');
  // 이 창이 마지막으로 써 넣은 저장 목록과, 마지막으로 받아 반영한 저장 목록 (같은 것을 두 번 풀지 않으려고)
  const secureUsersWrittenRef = useRef('');
  const secureUsersSeenRawRef = useRef('');
  const samplingLogFreshRef = useRef(OPENED_SAMPLING_LOG_FRESH);
  useEffect(() => {
    if (!samplingLogDraftKey) {
      setSamplingLogDraftReadyKey('');
      return;
    }
    // 새로 연 창은 지난 임시본을 불러오지 않고 빈 기록지로 시작한다 (빈 임시본이 다른 창에도 전해진다)
    if (samplingLogFreshRef.current) {
      const key = samplingLogDraftKey;
      SAMPLING_LOG_OTHER_WINDOW_AT_START.then((otherOpen) => {
        if (!samplingLogFreshRef.current) return; // 이미 처리했다
        samplingLogFreshRef.current = false;
        if (otherOpen) {
          // 다른 통합시료채취기록부 창이 이미 떠 있다: 빈 기록지로 지우면 그 창이 적던 내용까지 지워지므로, 적던 내용을 그대로 이어받는다
          try {
            const raw = localStorage.getItem(key);
            if (raw) setSamplingLogData(sanitizeSamplingLog(JSON.parse(raw)));
          } catch (error) { console.error('통합 기록부 임시 저장본 로딩 실패:', error); }
        } else {
          setSamplingLogData(createEmptySamplingLog());
        }
        setSamplingLogDraftReadyKey(key);
      });
      return;
    }
    try {
      const raw = localStorage.getItem(samplingLogDraftKey);
      if (raw) setSamplingLogData(sanitizeSamplingLog(JSON.parse(raw)));
    } catch (error) {
      console.error('통합 기록부 임시 저장본 로딩 실패:', error);
    }
    setSamplingLogDraftReadyKey(samplingLogDraftKey);
  }, [samplingLogDraftKey]);

  useEffect(() => {
    if (!samplingLogDraftKey || samplingLogDraftReadyKey !== samplingLogDraftKey) return;
    try {
      // 정리된 형태로 저장해야 다른 창이 받은 값을 다시 써 보내는(옛 값으로 되돌리는) 일이 없다
      const next = JSON.stringify(sanitizeSamplingLog(samplingLogData));
      if (next === samplingLogReceivedRef.current) return;
      if (localStorage.getItem(samplingLogDraftKey) !== next) localStorage.setItem(samplingLogDraftKey, next);
    } catch (error) {
      console.error('통합 기록부 임시 저장 실패:', error);
    }
  }, [samplingLogData, samplingLogDraftKey, samplingLogDraftReadyKey]);

  useEffect(() => {
    const onStorage = async (event) => {
      if (!event || !event.key) return;
      if (samplingLogDraftKey && event.key === samplingLogDraftKey && event.newValue) {
        try {
          const received = sanitizeSamplingLog(JSON.parse(event.newValue));
          samplingLogReceivedRef.current = JSON.stringify(received);
          setSamplingLogData(received);
        } catch (error) {
          console.error('다른 창의 통합 기록부 동기화 실패:', error);
        }
        return;
      }
      if (event.newValue && event.key === getGroupNozzlesStorageKey(activeUser)) {
        try { setGroupNozzleSets(sanitizeGroupNozzleSets(JSON.parse(event.newValue))); } catch (error) { console.error(error); }
        return;
      }
      if (activeUser && event.newValue && (event.key === getUserNozzlesStorageKey(activeUser) || event.key === STORAGE_KEYS.nozzles)) {
        try { const parsed = sanitizeNozzleSet(JSON.parse(event.newValue)); if (parsed) setNozzleSet(parsed); } catch (error) { console.error(error); }
        return;
      }
      if (activeUser && event.newValue && (event.key === getUserSamplersStorageKey(activeUser) || event.key === STORAGE_KEYS.samplers)) {
        try { const parsed = sanitizeSamplers(JSON.parse(event.newValue)); if (parsed) setSamplers(parsed); } catch (error) { console.error(error); }
        return;
      }
      if (activeUser && event.newValue && (event.key === getUserGasSamplersStorageKey(activeUser) || event.key === STORAGE_KEYS.gasSamplers)) {
        try { const parsed = sanitizeGasSamplers(JSON.parse(event.newValue)); if (parsed) setGasSamplers(parsed); } catch (error) { console.error(error); }
        return;
      }
      if (activeUser && event.newValue && (event.key === getUserPitotStorageKey(activeUser) || event.key === STORAGE_KEYS.pitotPresets)) {
        try { const parsed = sanitizePitotPresets(JSON.parse(event.newValue)); if (parsed) setPitotPresets(parsed); } catch (error) { console.error(error); }
        return;
      }
      if (event.key === STORAGE_KEYS.sessionAuth && !event.newValue && activeUser) {
        // 다른 창에서 로그아웃하면 이 창도 잠근다 (기록부 창은 닫음)
        handleLockActiveUser();
        if (IS_POPUP_WINDOW) window.close();
        return;
      }
      if (event.key === STORAGE_KEYS.secureUsers && event.newValue) {
        // 다른 창에서 리포트를 저장하면 이 창의 저장 목록도 갱신 (덮어쓰기 방지)
        await takeStoredReports(event.newValue);
      }
    };
    // 다른 창이 저장한 저장 목록(raw)을 이 창에 반영한다
    const takeStoredReports = async (raw) => {
      try {
        if (!raw || raw === secureUsersSeenRawRef.current) return;
        secureUsersSeenRawRef.current = raw;
        const parsed = sanitizeSecureUsers(JSON.parse(raw));
        if (!parsed) return;
        secureUsersReceivedRef.current = JSON.stringify(parsed);
        setSecureUsers(parsed);
        const record = activeUser ? parsed[activeUser] : null;
        const key = activeUser ? vaultKeyRef.current[activeUser] : null;
        if (record && key) {
          const decrypted = await decryptJsonWithKey(key, record.dataIv, record.dataCipher);
          setActiveUserReports(Array.isArray(decrypted) ? decrypted.filter((item) => item && typeof item === 'object') : []);
        }
      } catch (error) {
        console.error('다른 창의 저장 목록 동기화 실패:', error);
      }
    };
    // 다른 창의 저장 알림을 놓쳤을 때를 대비해, 이 창으로 돌아오면(앞으로 나오거나 다시 보이면) 저장 목록을 한 번 더 맞춘다
    const onReturn = () => {
      if (document.visibilityState === 'hidden') return;
      try {
        const raw = localStorage.getItem(STORAGE_KEYS.secureUsers);
        if (raw && raw !== secureUsersWrittenRef.current) takeStoredReports(raw);
      } catch (error) { console.error(error); }
    };
    window.addEventListener('storage', onStorage);
    window.addEventListener('focus', onReturn);
    document.addEventListener('visibilitychange', onReturn);
    return () => {
      window.removeEventListener('storage', onStorage);
      window.removeEventListener('focus', onReturn);
      document.removeEventListener('visibilitychange', onReturn);
    };
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [samplingLogDraftKey, activeUser]);

  // 메인 창의 현재 기록부 정보(사업장·배출구·측정일)를 별도 창에서 가져갈 수 있도록 기록
  useEffect(() => {
    if (!selectedSheet || selectedSheet === 'samplinglog') return;
    try {
      localStorage.setItem(STORAGE_KEYS.sheetContext, JSON.stringify({
        company: formData.company || '',
        location: formData.location || '',
        date: formData.date || '',
        sheetTitle: SHEET_MENU.find((item) => item.id === selectedSheet)?.title || '',
      }));
    } catch (error) {
      console.error('기록부 정보 공유 실패:', error);
    }
  }, [formData.company, formData.location, formData.date, selectedSheet]);

  useEffect(() => {
    if (!IS_POPUP_WINDOW) return;
    const title = SHEET_MENU.find((item) => item.id === selectedSheet)?.title;
    document.title = title ? `StackPilot - ${title}` : 'StackPilot';
  }, [selectedSheet]);

  // 기록부를 별도 창으로 연다.
  //  - report 없음(메뉴를 누름): 그 기록부의 창이 이미 떠 있으면 새로 열지 않고 그 창을 앞으로 가져온다. 창의 내용은 건드리지 않는다
  //  - report 있음(저장본 불러오기): 언제나 새 창을 열어 거기서 불러온다 (떠 있는 창에 적던 내용을 덮어쓰지 않는다)
  const openSheetWindow = (sheetId, report = null) => {
    const windowName = `stackpilot-${sheetId}`;
    const baseUrl = `${window.location.pathname}${window.location.search}#sheet=${sheetId}&popup=1`;
    const blocked = () => alert('새 창을 열 수 없습니다. 브라우저의 팝업 차단을 해제한 뒤 다시 시도해주세요.');
    if (report) {
      const loadToken = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
      try {
        localStorage.setItem(STORAGE_KEYS.pendingReport, JSON.stringify({ token: loadToken, sheetId, report }));
      } catch (error) {
        console.error('리포트 전달 실패:', error);
      }
      const popup = window.open(`${baseUrl}&load=${loadToken}`, `${windowName}~${loadToken}`, 'popup=yes,width=1280,height=900');
      if (!popup) { blocked(); return; }
      sheetLoadWindowsRef.current[sheetId] = [...(sheetLoadWindowsRef.current[sheetId] || []).filter((win) => win && !win.closed), popup];
      try { popup.focus(); } catch (error) { console.error(error); }
      return;
    }
    // 데스크톱 앱: 창을 찾아 앞으로 가져오는 일은 메인 프로세스가 한다 (메뉴 창을 다시 켠 뒤에도, 불러와 연 창도 찾는다)
    try {
      if (window.stackpilotDesktop?.focusSheetWindow && window.stackpilotDesktop.focusSheetWindow(windowName)) return;
    } catch (error) { console.error(error); }
    const loaded = (sheetLoadWindowsRef.current[sheetId] || []).filter((win) => win && !win.closed);
    sheetLoadWindowsRef.current[sheetId] = loaded;
    const menuWindow = sheetWindowsRef.current[sheetId];
    const existing = menuWindow && !menuWindow.closed ? menuWindow : loaded[loaded.length - 1];
    if (existing) {
      try { existing.focus(); } catch (error) { console.error(error); }
      return;
    }
    const popup = window.open(baseUrl, windowName, 'popup=yes,width=1280,height=900');
    if (!popup) { blocked(); return; }
    sheetWindowsRef.current[sheetId] = popup;
    // 다른 창이 먼저 열어 둔 같은 이름의 창이면 그 창을 다시 쓰므로 앞으로 가져온다
    try { popup.focus(); } catch (error) { console.error(error); }
  };
  // 이미 열린 기록부 창에 불러오기를 보내면 주소(#...&load=)만 바뀌므로, 주소 변경도 감지한다
  const [hashLoadTick, setHashLoadTick] = useState(0);
  useEffect(() => {
    if (!IS_POPUP_WINDOW) return undefined;
    const onHash = () => { if (window.location.hash.includes('load=')) setHashLoadTick((t) => t + 1); };
    window.addEventListener('hashchange', onHash);
    return () => window.removeEventListener('hashchange', onHash);
  }, []);
  // 별도 창: 주소의 load 토큰과 맞는 리포트가 전달돼 있으면 열리자마자 불러오기
  useEffect(() => {
    if (!IS_POPUP_WINDOW || !activeUser || !isUserUnlocked || !samplingLogModeReady) return;
    const params = new URLSearchParams(window.location.hash.replace(/^#/, ''));
    const token = params.get('load');
    if (!token) return;
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.pendingReport);
      const parsed = raw ? JSON.parse(raw) : null;
      if (parsed && parsed.token === token && parsed.report) {
        localStorage.removeItem(STORAGE_KEYS.pendingReport);
        // 이미 열려 있던 창에 적던 내용이 있으면 덮어쓰기 전에 묻는다 (다른 창에서 이 창으로 불러오기를 보낸 경우)
        if (!unsavedRef.current || window.confirm('이 창에 저장하지 않은 내용이 있습니다.\n불러온 기록부로 바꿀까요?')) {
          loadReportIntoThisWindow(parsed.report, true);
        }
      }
    } catch (error) {
      console.error('전달된 리포트 불러오기 실패:', error);
    }
    params.delete('load');
    window.history.replaceState(null, '', `${window.location.pathname}${window.location.search}#${params.toString()}`);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeUser, isUserUnlocked, selectedSheet, hashLoadTick, samplingLogModeReady]);

  const buildReportKey = (id, savedAt) => String(id || savedAt || '');
  const getReportKey = (report) => buildReportKey(report?.id, report?.savedAt);

  const savedData = [...activeUserReports].sort((a, b) => {
    // 가장 최근 저장 파일이 항상 맨 위로 오도록 저장시각 기준 내림차순 정렬
    const aTime = new Date(a.savedAt || 0).getTime();
    const bTime = new Date(b.savedAt || 0).getTime();
    if (Number.isFinite(aTime) && Number.isFinite(bTime)) return bTime - aTime;
    if (Number.isFinite(bTime)) return 1;
    if (Number.isFinite(aTime)) return -1;
    return 0;
  });
  const resolveReportSheetId = (report) => {
    const byId = String(report?.sheetId || '').trim();
    if (byId && SHEET_MENU.some(item => item.id === byId)) return byId;

    const byTitle = String(report?.sheetTitle || '').trim();
    const matched = SHEET_MENU.find(item => item.title === byTitle);
    if (matched) return matched.id;
    if (byTitle === '시료채취기록부(종합)') return 'samplinglog'; // 예전 이름으로 저장된 리포트

    return 'dust';
  };
  // 저장 목록 찾기: 띄어 쓴 말이 모두 들어 있는 기록만 남긴다. 띄어쓰기·대소문자는 가리지 않고,
  // 날짜는 2026-11-20, 26. 11. 20., 11.20 어느 쪽으로 적어도 찾는다
  const reportSearchWords = reportSearch.toLowerCase().split(/\s+/).filter(Boolean);
  const reportMatchesSearch = (report) => {
    if (!reportSearchWords.length) return true;
    const sheetId = resolveReportSheetId(report);
    const title = SHEET_MENU.find((item) => item.id === sheetId)?.title || report.sheetTitle || '';
    const texts = [title, SHEET_SHORT_LABELS[sheetId] || ''];
    const collect = (source) => Object.values(source || {}).forEach((value) => {
      if ((typeof value === 'string' || typeof value === 'number') && String(value).length <= 80) texts.push(String(value));
    });
    collect(report);
    if (report.samplingLog && typeof report.samplingLog === 'object') {
      collect(report.samplingLog);
      collect(report.samplingLog.header);
    }
    [report.date, report.savedAt && String(report.savedAt).slice(0, 10)].filter(Boolean).forEach((day) => { texts.push(dotDate(String(day))); });
    const haystack = texts.join('|').toLowerCase().replace(/\s+/g, '');
    return reportSearchWords.every((word) => haystack.includes(word));
  };
  const savedDataShown = reportSearchWords.length ? savedData.filter(reportMatchesSearch) : savedData;
  const renderReportSearch = (total, shown) => (
    <div className="flex flex-wrap items-center gap-2 mb-3">
      <input
        type="search"
        name="report-search"
        value={reportSearch}
        onChange={(event) => setReportSearch(event.target.value)}
        placeholder="사업장명·배출구·날짜로 찾기 (예: 견본산업 11.20)"
        className="flex-1 min-w-[14rem] px-3 py-2 text-sm rounded-lg border border-slate-300 bg-white text-slate-800"
      />
      {reportSearchWords.length > 0 && (
        <>
          <span className="text-[11px] font-bold text-slate-600" data-report-search-count>{shown}건 찾음 / 전체 {total}건</span>
          <button type="button" onClick={() => setReportSearch('')} className="px-2 py-1 rounded border border-slate-300 bg-white text-slate-700 font-bold text-[11px]">찾기 지우기</button>
        </>
      )}
    </div>
  );
  const profileCombinedReportsAll = savedData.length;
  const profileCombinedReports = savedDataShown.map((report) => {
    const sheetId = resolveReportSheetId(report);
    const sheetMeta = SHEET_MENU.find(item => item.id === sheetId);
    return {
      ...report,
      _sheetId: sheetId,
      _sheetTitle: sheetMeta ? sheetMeta.title : (report.sheetTitle || '먼지시료채취기록부'),
    };
  });
  // 메뉴 목록: 사업장·스택명이 같은 리포트를 한 묶음으로 (날짜는 기간으로 표시)
  const profileReportGroups = groupSheetReportsForLog(profileCombinedReports, resolveReportSheetId, null, { includeBlank: true });
  const toggleReportGroup = (key) => setExpandedReportGroups((prev) => (prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]));

  // 저장 리포트 묶음 표 (메뉴와 기록부 창이 같은 양식 사용)
  // 펼치면 기록부 종류별로 최신 저장본 한 줄씩, 그 아래에 이전 저장본은 회색 줄로
  const renderReportGroupTable = ({ groups, checkedSet, toggleCheck, allChecked, toggleAll, allowCopy = false, emptyText = '저장된 리포트가 없습니다.' }) => {
    if (!groups || groups.length === 0) {
      return (
        <div className="p-5 text-center text-xs text-slate-500 border border-dashed border-slate-300 rounded-lg">{emptyText}</div>
      );
    }
    const summaryOf = (data) => {
      const sheetId = resolveReportSheetId(data);
      if (sheetId === 'samplinglog') return '통합시료채취기록부';
      if (sheetId === 'flow') return `유속 ${data.avgVelocity || '-'} m/s · 건조유량 ${data.dryFlowRate || '-'} Sm³/hr`;
      // 실측·보정 농도는 먼지 기록부에만 있는 값이다 (금속·수은·벤조(a)피렌은 등속흡인율만)
      const isoShown = data.isokineticRateShown && data.isokineticRateShown !== '-' ? data.isokineticRateShown : (Number.isFinite(parseFloat(data.isokineticRate)) ? showIsokinetic(parseFloat(data.isokineticRate)) : '-');
      if (sheetId !== 'dust') return `등속 ${isoShown}%`;
      // 먼지농도는 결과 표기 자리수(소수 첫째 자리)로 보인다. 예전에 저장한 기록은 표기값이 없으므로 계산값(둘째 자리)을 맺어서 보인다
      const shown = (display, calc) => (display && display !== '-' ? display : (Number.isFinite(parseFloat(calc)) ? roundFinal(parseFloat(calc), EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show) : '-'));
      return `등속 ${isoShown}% · 실측 ${shown(data.actualConcentrationShown, data.actualConcentration)} · 보정 ${shown(data.correctedConcentrationShown, data.correctedConcentration)}`;
    };
    const exportOne = async (data) => {
      if (resolveReportSheetId(data) === 'samplinglog') await exportSamplingLogExcel(data);
      else await exportToTemplateExcel(data);
    };
    const actionButtons = (data) => (
      <span className="inline-flex items-center gap-1">
        <button type="button" onClick={(e) => { e.stopPropagation(); handleLoadSavedReport(data); }} className="px-2 py-1 rounded text-[11px] border border-slate-300 bg-white text-slate-800 hover:bg-slate-50 font-bold whitespace-nowrap">불러오기</button>
        <button type="button" onClick={(e) => { e.stopPropagation(); exportOne(data); }} className="px-2 py-1 rounded text-[11px] border border-emerald-300 bg-white text-emerald-700 hover:bg-emerald-50 font-bold whitespace-nowrap">엑셀</button>
        {allowCopy && (
          <button type="button" onClick={(e) => { e.stopPropagation(); handleCopySavedReportToCurrentSheet(data); }} className={`px-2 py-1 rounded text-[11px] text-white font-bold whitespace-nowrap ${activeTheme.primaryButton}`}>이 기록부로 복사</button>
        )}
        <button type="button" onClick={(e) => { e.stopPropagation(); removeSavedReport(data.id, data.savedAt); }} className="px-2 py-1 rounded text-[11px] border border-red-200 bg-white text-red-600 hover:bg-red-50 font-bold whitespace-nowrap">삭제</button>
      </span>
    );
    return (
      <div className="overflow-x-auto rounded-lg border border-slate-200">
        <table className="w-full text-xs min-w-[1000px]">
          <thead className="bg-slate-100 text-slate-700">
            <tr>
              <th className="p-2 font-bold text-center w-8">
                <input type="checkbox" checked={allChecked} onChange={(e) => toggleAll(e.target.checked)} title="전체 선택" />
              </th>
              <th className="p-2 font-bold text-left">사업장</th>
              <th className="p-2 font-bold text-left">배출구(스택)</th>
              <th className="p-2 font-bold text-left">측정일자</th>
              <th className="p-2 font-bold text-left">저장된 기록부</th>
              <th className="p-2 font-bold text-center">건수</th>
              <th className="p-2 font-bold text-center w-24">상세</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {groups.map((group) => {
              const expanded = expandedReportGroups.includes(group.key);
              const groupKeys = group.reports.map(getReportKey).filter(Boolean);
              const groupAllChecked = groupKeys.length > 0 && groupKeys.every((k) => checkedSet.has(k));
              // 종류별 최신 저장본 + 이전 저장본
              const bySheet = SHEET_MENU
                .map((sheet) => ({ sheet, list: group.reports.filter((r) => resolveReportSheetId(r) === sheet.id) }))
                .filter(({ list }) => list.length > 0);
              return (
                <Fragment key={group.key}>
                  <tr className="hover:bg-slate-50 cursor-pointer" onClick={() => toggleReportGroup(group.key)}>
                    <td className="p-2 text-center">
                      <input type="checkbox" checked={groupAllChecked} onClick={(e) => e.stopPropagation()} onChange={(e) => groupKeys.forEach((k) => toggleCheck(k, e.target.checked))} title="이 묶음 전체 선택" />
                    </td>
                    <td className="p-2 font-bold text-slate-900 whitespace-nowrap">{group.company || (group.location || group.dates.length ? '-' : '(정보 없음)')}</td>
                    <td className="p-2 whitespace-nowrap">{group.location || '-'}</td>
                    <td className="p-2 whitespace-nowrap">{group.dateLabel}</td>
                    <td className="p-2">
                      <div className="flex flex-wrap gap-1">
                        {bySheet.map(({ sheet, list }) => (
                          <button key={sheet.id} type="button" onClick={(e) => { e.stopPropagation(); handleLoadSavedReport(list[0]); }} title={`${sheet.title} 최신 저장본 열기`} className="hover:opacity-80">
                            <SheetBadge sheetId={sheet.id} title={sheet.title} />
                          </button>
                        ))}
                      </div>
                    </td>
                    <td className="p-2 text-center font-bold">{group.reports.length}</td>
                    <td className="p-2 text-center"><span className="text-[11px] font-bold text-slate-600">{expanded ? '접기 ▴' : '펼치기 ▾'}</span></td>
                  </tr>
                  {expanded && bySheet.map(({ sheet, list }) => list.map((data, idx) => {
                    const reportKey = getReportKey(data);
                    const isLatest = idx === 0;
                    return (
                      <tr key={reportKey || data.savedAt} className={`${isLatest ? 'bg-slate-50/60' : 'bg-slate-50/30 text-slate-500'} hover:bg-slate-100 cursor-pointer`} onClick={() => handleLoadSavedReport(data)} title="클릭하면 불러옵니다">
                        <td className="p-2 text-center">
                          <input type="checkbox" checked={checkedSet.has(reportKey)} onClick={(e) => e.stopPropagation()} onChange={(e) => toggleCheck(reportKey, e.target.checked)} />
                        </td>
                        <td className="p-2 pl-6" colSpan="2">
                          <span className="inline-flex items-center gap-2">
                            {isLatest ? <SheetBadge sheetId={sheet.id} title={sheet.title} /> : <span className="inline-block min-w-[2.6rem] text-center text-[11px] text-slate-400">└ 이전</span>}
                            <span className={isLatest ? 'text-slate-700' : 'text-slate-500'}>저장 {formatSavedDateTime(data.savedAt)}</span>
                          </span>
                        </td>
                        <td className="p-2 whitespace-nowrap">{dotDate(data.date) || '-'}</td>
                        <td className="p-2 text-slate-600 whitespace-nowrap">{summaryOf(data)}</td>
                        <td className="p-2 text-center"></td>
                        <td className="p-2 text-center">{actionButtons(data)}</td>
                      </tr>
                    );
                  }))}
                </Fragment>
              );
            })}
          </tbody>
        </table>
      </div>
    );
  };
  const menuSelectableReportKeys = profileCombinedReports.map(getReportKey).filter(Boolean);
  const menuSelectableReportKeySet = new Set(menuSelectableReportKeys);
  const menuCheckedReportKeysValid = menuCheckedReportKeys.filter((key) => menuSelectableReportKeySet.has(key));
  const menuCheckedReportKeySet = new Set(menuCheckedReportKeysValid);
  const isAllMenuReportsChecked =
    menuSelectableReportKeys.length > 0 && menuCheckedReportKeysValid.length === menuSelectableReportKeys.length;
  const profileSheetCounts = SHEET_MENU.reduce((acc, item) => {
    // 카드의 저장 건수는 찾는 말과 상관없이 전체를 센다
    acc[item.id] = savedData.filter((report) => resolveReportSheetId(report) === item.id).length;
    return acc;
  }, {});
  const savedFitCount = savedData.filter(item => item.isokineticStatus === '적합').length;
  const savedFailCount = savedData.filter(item => item.isokineticStatus === '부적합').length;
  const savedAvgActualC = (() => {
    const nums = savedData
      .map(item => parseFloat(item.actualConcentration))
      .filter(v => Number.isFinite(v));
    if (nums.length === 0) return '-';
    return (nums.reduce((acc, cur) => acc + cur, 0) / nums.length).toFixed(2);
  })();
  // 찾는 중에는 보이는 기록만 고를 수 있다 (안 보이는 기록이 같이 지워지거나 추출되지 않게)
  const sheetSelectableReportKeys = savedDataShown.map(getReportKey).filter(Boolean);
  const sheetSelectableReportKeySet = new Set(sheetSelectableReportKeys);
  const sheetCheckedReportKeysValid = sheetCheckedReportKeys.filter((key) => sheetSelectableReportKeySet.has(key));
  const sheetCheckedReportKeySet = new Set(sheetCheckedReportKeysValid);
  const isAllSheetReportsChecked =
    sheetSelectableReportKeys.length > 0 && sheetCheckedReportKeysValid.length === sheetSelectableReportKeys.length;

  const getConfiguredNozzles = () => {
    return activeNozzleSet
      .map((n) => ({ num: parseInt(n.num, 10), d: parseFloat(n.d) }))
      .filter((n) => !isNaN(n.num) && !isNaN(n.d) && n.d > 0)
      .sort((a, b) => a.num - b.num);
  };

  useEffect(() => {
    if (!isStorageHydrated || !isUserUnlocked || !activeUser) return undefined;
    const timer = setTimeout(() => {
      if (isPresetHydratingRef.current) return;
      // 샘플러·피토관도 고치면 저절로 저장되므로 같이 남긴다 (저장 단추를 누르지 않아도 연혁에서 빠지지 않게)
      appendPresetHistory('sampler', null, sanitizeSamplers(samplers) || [], activeUser, '처음 등록값');
      appendPresetHistory('gas', null, sanitizeGasSamplers(gasSamplers) || [], activeUser, '처음 등록값');
      appendPresetHistory('pitot', null, sanitizePitotPresets(pitotPresets) || [], activeUser, '처음 등록값');
      const next = appendPresetHistory('nozzle', null, nozzleHistoryItems(nozzleSet, groupNozzleSets), activeUser, '처음 등록값');
      setPresetHistory((prev) => (prev.length === next.length ? prev : next));
    }, 2500);
    return () => clearTimeout(timer);
  }, [nozzleSet, groupNozzleSets, samplers, gasSamplers, pitotPresets, isStorageHydrated, isUserUnlocked, activeUser]);

  const saveNozzlePresets = () => {
    const sanitized = sanitizeNozzleSet(activeNozzleSet) || [];
    try {
      if (activeNozzleGroup === 'dust') {
        const targetKey = canUseUserScopedPresets(activeUser)
          ? getUserNozzlesStorageKey(activeUser)
          : STORAGE_KEYS.nozzles;
        localStorage.setItem(targetKey, JSON.stringify(sanitized));
      } else {
        localStorage.setItem(getGroupNozzlesStorageKey(activeUser), JSON.stringify({ ...groupNozzleSets, [activeNozzleGroup]: sanitized }));
      }
      setActiveNozzleSet(sanitized);
      alert(`${NOZZLE_GROUP_LABELS[activeNozzleGroup]} 노즐 프리셋을 저장했습니다.`);
    } catch (error) {
      console.error('노즐 프리셋 수동 저장 실패:', error);
      alert('노즐 프리셋 저장에 실패했습니다.');
    }
  };

  const handleNozzleConfigChange = (index, field, value) => {
    setActiveNozzleSet(prev => prev.map((item, i) => (
      i === index ? { ...item, [field]: value } : item
    )));
  };

  const addNozzleConfig = () => {
    setActiveNozzleSet(prev => [...prev, { num: '', d: '' }]);
  };

  const removeNozzleConfig = (index) => {
    setActiveNozzleSet(prev => prev.filter((_, i) => i !== index));
  };

  const resetNozzleDefaults = () => {
    setActiveNozzleSet(activeNozzleGroup === 'dust' ? cloneDefaultNozzles() : cloneDefaultGroupNozzleSets()[activeNozzleGroup]);
  };

  const handleSamplerPresetChange = (index, field, value) => {
    setSamplers(prev => {
      const next = prev.map((item, i) => (i === index ? { ...item, [field]: value } : item));
      const selected = next.find(s => String(s.id) === formData.samplerId);
      if (selected) {
        setFormData(current => ({
          ...current,
          gasMeterFactor: selected.yd,
          deltaHAt: selected.dHAt
        }));
      }
      return next;
    });
  };

  const saveSamplerPresets = () => {
    const sanitized = sanitizeSamplers(samplers) || [];
    try {
      const targetKey = canUseUserScopedPresets(activeUser)
        ? getUserSamplersStorageKey(activeUser)
        : STORAGE_KEYS.samplers;
      setPresetHistory(appendPresetHistory('sampler', readStoredList(targetKey), sanitized, activeUser));
      localStorage.setItem(targetKey, JSON.stringify(sanitized));
      setSamplers(sanitized);
      alert('샘플러 프리셋을 저장했습니다.');
    } catch (error) {
      console.error('샘플러 프리셋 수동 저장 실패:', error);
      alert('샘플러 프리셋 저장에 실패했습니다.');
    }
  };

  const saveGasSamplerPresets = () => {
    const sanitized = sanitizeGasSamplers(gasSamplers) || [];
    try {
      const targetKey = canUseUserScopedPresets(activeUser)
        ? getUserGasSamplersStorageKey(activeUser)
        : STORAGE_KEYS.gasSamplers;
      setPresetHistory(appendPresetHistory('gas', readStoredList(targetKey), sanitized, activeUser));
      localStorage.setItem(targetKey, JSON.stringify(sanitized));
      setGasSamplers(sanitized);
      alert('가스 샘플러 프리셋을 저장했습니다.');
    } catch (error) {
      console.error('가스 샘플러 프리셋 저장 실패:', error);
      alert('가스 샘플러 프리셋 저장에 실패했습니다.');
    }
  };
  const addGasSamplerPreset = () => {
    setGasSamplers(prev => {
      const nextId = prev.reduce((max, item) => Math.max(max, Number(item.id) || 0), 0) + 1;
      return [...prev, { id: nextId, sn: '', yd: '', calDate: '' }];
    });
  };
  const removeGasSamplerPreset = (index) => {
    setGasSamplers(prev => prev.filter((_, idx) => idx !== index));
  };
  const handleGasSamplerPresetChange = (index, field, value) => {
    setGasSamplers(prev => prev.map((item, idx) => (idx === index ? { ...item, [field]: value } : item)));
  };
  const resetGasSamplerDefaults = () => {
    setGasSamplers(cloneDefaultGasSamplers());
  };

  const addSamplerPreset = () => {
    setSamplers(prev => {
      const maxId = prev.reduce((max, item) => Math.max(max, Number(item.id) || 0), 0);
      return [...prev, { id: maxId + 1, name: `샘플러 ${maxId + 1}호기`, yd: '1.000', dHAt: '40.0' }];
    });
  };

  const removeSamplerPreset = (index) => {
    setSamplers(prev => {
      const removed = prev[index];
      const next = prev.filter((_, i) => i !== index);
      if (removed && String(removed.id) === formData.samplerId) {
        setFormData(current => ({ ...current, samplerId: '' }));
      }
      return next;
    });
  };

  const resetSamplerDefaults = () => {
    setSamplers(cloneDefaultSamplers());
    setFormData(prev => ({ ...prev, samplerId: '' }));
  };

  const handlePitotPresetConfigChange = (index, field, value) => {
    setPitotPresets(prev => {
      const next = prev.map((item, i) => (i === index ? { ...item, [field]: value } : item));
      const selected = next.find(item => String(item.id) === formData.pitotPresetId);
      if (selected) {
        const selectedSn = String(selected.sn || '').trim();
        setFormData(current => ({
          ...current,
          pitotFactor: selected.factor,
          pitotInfo: selectedSn || current.pitotInfo,
        }));
      }
      return next;
    });
  };

  const handlePitotCpRowChange = (presetIndex, rowIndex, field, value) => {
    setPitotPresets(prev => prev.map((item, i) => {
      if (i !== presetIndex) return item;
      const rows = Array.isArray(item.cpByVelocity) ? item.cpByVelocity : [];
      return { ...item, cpByVelocity: rows.map((row, r) => (r === rowIndex ? { ...row, [field]: value } : row)) };
    }));
  };

  const addPitotCpRow = (presetIndex) => {
    setPitotPresets(prev => prev.map((item, i) => (
      i === presetIndex
        ? { ...item, cpByVelocity: [...(Array.isArray(item.cpByVelocity) ? item.cpByVelocity : []), { v: '', cp: '' }] }
        : item
    )));
  };

  const removePitotCpRow = (presetIndex, rowIndex) => {
    setPitotPresets(prev => prev.map((item, i) => (
      i === presetIndex
        ? { ...item, cpByVelocity: (Array.isArray(item.cpByVelocity) ? item.cpByVelocity : []).filter((_, r) => r !== rowIndex) }
        : item
    )));
  };

  const savePitotPresets = () => {
    const sanitized = sanitizePitotPresets(pitotPresets) || [];
    try {
      const targetKey = canUseUserScopedPresets(activeUser)
        ? getUserPitotStorageKey(activeUser)
        : STORAGE_KEYS.pitotPresets;
      setPresetHistory(appendPresetHistory('pitot', readStoredList(targetKey), sanitized, activeUser));
      localStorage.setItem(targetKey, JSON.stringify(sanitized));
      setPitotPresets(sanitized);
      alert('피토 프리셋을 저장했습니다.');
    } catch (error) {
      console.error('피토 프리셋 수동 저장 실패:', error);
      alert('피토 프리셋 저장에 실패했습니다.');
    }
  };

  const addPitotPreset = () => {
    setPitotPresets(prev => {
      const maxId = prev.reduce((max, item) => Math.max(max, Number(item.id) || 0), 0);
      return [...prev, { id: maxId + 1, sn: '', usage: '', length: '', calDate: '', factor: '0.84', cpByVelocity: [] }];
    });
  };

  const removePitotPreset = (index) => {
    setPitotPresets(prev => {
      const removed = prev[index];
      const next = prev.filter((_, i) => i !== index);
      if (removed && String(removed.id) === formData.pitotPresetId) {
        setFormData(current => ({ ...current, pitotPresetId: '' }));
      }
      return next;
    });
  };

  const resetPitotDefaults = () => {
    setPitotPresets(cloneDefaultPitotPresets());
    setFormData(prev => ({ ...prev, pitotPresetId: '' }));
  };

  // 노즐/샘플러/피토 프리셋을 한 번에 저장
  const persistAllEquipmentPresets = (nozzles, samplerList, pitotList, gasSamplerList = null) => {
    const scoped = canUseUserScopedPresets(activeUser);
    localStorage.setItem(scoped ? getUserNozzlesStorageKey(activeUser) : STORAGE_KEYS.nozzles, JSON.stringify(nozzles));
    localStorage.setItem(scoped ? getUserSamplersStorageKey(activeUser) : STORAGE_KEYS.samplers, JSON.stringify(samplerList));
    localStorage.setItem(scoped ? getUserPitotStorageKey(activeUser) : STORAGE_KEYS.pitotPresets, JSON.stringify(pitotList));
    localStorage.setItem(scoped ? getUserGasSamplersStorageKey(activeUser) : STORAGE_KEYS.gasSamplers, JSON.stringify(gasSamplerList || sanitizeGasSamplers(gasSamplers) || []));
  };

  const saveAllEquipmentPresets = () => {
    const nozzles = sanitizeNozzleSet(nozzleSet) || [];
    const samplerList = sanitizeSamplers(samplers) || [];
    const pitotList = sanitizePitotPresets(pitotPresets) || [];
    const gasList = sanitizeGasSamplers(gasSamplers) || [];
    try {
      {
        const scoped = canUseUserScopedPresets(activeUser);
        appendPresetHistory('sampler', readStoredList(scoped ? getUserSamplersStorageKey(activeUser) : STORAGE_KEYS.samplers), samplerList, activeUser);
        appendPresetHistory('gas', readStoredList(scoped ? getUserGasSamplersStorageKey(activeUser) : STORAGE_KEYS.gasSamplers), gasList, activeUser);
        setPresetHistory(appendPresetHistory('pitot', readStoredList(scoped ? getUserPitotStorageKey(activeUser) : STORAGE_KEYS.pitotPresets), pitotList, activeUser));
      }
      persistAllEquipmentPresets(nozzles, samplerList, pitotList, gasList);
      const groupSets = sanitizeGroupNozzleSets(groupNozzleSets);
      localStorage.setItem(getGroupNozzlesStorageKey(activeUser), JSON.stringify(groupSets));
      setNozzleSet(nozzles);
      setGroupNozzleSets(groupSets);
      setSamplers(samplerList);
      setPitotPresets(pitotList);
      setGasSamplers(gasList);
      alert(`장비 프리셋을 저장했습니다.\n노즐 ${nozzles.length}개 (수은 ${groupSets.mercury.length} / PAHs ${groupSets.pahs.length}) / 샘플러 ${samplerList.length}개 / 가스 샘플러 ${gasList.length}개 / 피토관 ${pitotList.length}개`);
    } catch (error) {
      console.error('장비 프리셋 전체 저장 실패:', error);
      alert('장비 프리셋 저장에 실패했습니다.');
    }
  };

  // 설정 창의 "장비 프리셋 초기화": 이 PC에 저장된 노즐/샘플러/피토관 프리셋을 모두 지우고 기본 상태로 되돌림
  const resetAllEquipmentPresets = () => {
    const message = IS_DESKTOP_BUILD
      ? '이 PC에 저장된 노즐/샘플러/피토관 프리셋을 모두 지울까요?\n(지운 뒤에는 처음부터 다시 입력합니다.)'
      : '이 PC에 저장된 노즐/샘플러/피토관 프리셋을 모두 지우고 초기값으로 되돌릴까요?';
    if (!window.confirm(message)) return;
    const presetPrefixes = [
      STORAGE_KEYS.nozzles, STORAGE_KEYS.samplers, STORAGE_KEYS.pitotPresets, STORAGE_KEYS.gasSamplers,
      STORAGE_KEYS.nozzlesUserPrefix, STORAGE_KEYS.samplersUserPrefix, STORAGE_KEYS.pitotUserPrefix, STORAGE_KEYS.gasSamplersUserPrefix,
      STORAGE_KEYS.groupNozzles, STORAGE_KEYS.groupNozzlesUserPrefix,
    ];
    try {
      const staleKeys = [];
      for (let i = 0; i < localStorage.length; i++) {
        const key = localStorage.key(i);
        if (key && presetPrefixes.some((prefix) => key.startsWith(prefix))) staleKeys.push(key);
      }
      staleKeys.forEach((key) => localStorage.removeItem(key));
    } catch (error) {
      console.error('장비 프리셋 초기화 실패:', error);
    }
    const nozzles = cloneDefaultNozzles();
    const samplerList = cloneDefaultSamplers();
    const pitotList = cloneDefaultPitotPresets();
    const gasList = cloneDefaultGasSamplers();
    try {
      persistAllEquipmentPresets(nozzles, samplerList, pitotList, gasList);
    } catch (error) {
      console.error('장비 프리셋 초기화 저장 실패:', error);
    }
    setNozzleSet(nozzles);
    setGroupNozzleSets(cloneDefaultGroupNozzleSets());
    setSamplers(samplerList);
    setPitotPresets(pitotList);
    setGasSamplers(gasList);
    setFormData(prev => ({ ...prev, samplerId: '', pitotPresetId: '' }));
    alert('장비 프리셋을 초기화했습니다.');
  };

  // 설정 창의 "전체 초기화": 이 PC에 저장된 앱 데이터를 모두 지우고 처음 상태로 재시작
  const resetAllAppData = () => {
    const first = window.confirm(
      '전체 초기화를 진행할까요?\n\n이 PC에 저장된 모든 데이터가 삭제됩니다.\n- 모든 계정과 저장된 리포트\n- 노즐 / 샘플러 / 피토관 프리셋\n- 로그인 상태, 클라우드 동기화 설정, 앱 설정'
    );
    if (!first) return;
    const second = window.confirm('정말 삭제할까요? 삭제한 데이터는 복구할 수 없습니다.');
    if (!second) return;
    try {
      localStorage.clear();
    } catch (error) {
      console.error('전체 초기화 실패:', error);
      alert('전체 초기화에 실패했습니다.');
      return;
    }
    window.location.reload();
  };

  const persistReportsEncrypted = async (userName, reports, keyOverride = null) => {
    const targetUser = secureUsers[userName];
    if (!targetUser) throw new Error('사용자 정보가 없습니다.');
    const key = keyOverride || vaultKeyRef.current[userName];
    if (!key) throw new Error('잠금 해제가 필요합니다.');

    const encryptedData = await encryptJsonWithKey(key, reports);
    setSecureUsers(prev => {
      const current = prev[userName];
      if (!current) return prev;
      return {
        ...prev,
        [userName]: {
          ...current,
          dataIv: encryptedData.iv,
          dataCipher: encryptedData.cipher,
          updatedAt: new Date().toISOString(),
        },
      };
    });
  };

  const createVaultUserRecord = async (userId, password, reports = [], hintQuestion = '', hintAnswer = '') => {
    const salt = bytesToBase64(crypto.getRandomValues(new Uint8Array(16)));
    const key = await deriveVaultKey(password, salt);
    const verifierText = `vault:${userId}:verified`;
    const verifier = await encryptTextWithKey(key, verifierText);
    const encryptedData = await encryptJsonWithKey(key, reports);
    const hintAnswerHash = hintAnswer ? await hashHintAnswer(hintAnswer) : '';

    return {
      key,
      record: {
        salt,
        verifierIv: verifier.iv,
        verifierCipher: verifier.cipher,
        dataIv: encryptedData.iv,
        dataCipher: encryptedData.cipher,
        hintQuestion: hintQuestion || '',
        hintAnswerHash,
        avatarUrl: '',
        nickname: '',
        updatedAt: new Date().toISOString(),
      },
    };
  };

  const openUserSession = (userId, key, reports, userRecord = null) => {
    const fixedAvatarUrl = sanitizeAvatarUrl(userRecord && userRecord.avatarUrl);
    const userNozzles = getStoredNozzlesForUser(userId);
    const userSamplers = getStoredSamplersForUser(userId);
    const userGasSamplers = getStoredGasSamplersForUser(userId);
    const userPitotPresets = getStoredPitotPresetsForUser(userId);

    isPresetHydratingRef.current = true;
    vaultKeyRef.current[userId] = key;
    setActiveUser(userId);
    setLoginUserId(userId);
    localStorage.setItem(STORAGE_KEYS.lastLoginId, userId);
    setNozzleSet(userNozzles);
    setGroupNozzleSets(getStoredGroupNozzlesForUser(userId));
    setSamplers(userSamplers);
    setGasSamplers(userGasSamplers);
    setPitotPresets(userPitotPresets);
    setActiveUserReports(Array.isArray(reports) ? reports : []);
    setIsUserUnlocked(true);
    setLoginPassword('');
    setProfileAvatarUrl(fixedAvatarUrl);
    setProfileNickname((userRecord && userRecord.nickname) || '');

    setTimeout(() => {
      isPresetHydratingRef.current = false;
    }, 0);
  };

  const updateActiveUserProfile = (profilePatch) => {
    if (!activeUser || !isUserUnlocked) return;
    setSecureUsers(prev => {
      const current = prev[activeUser];
      if (!current) return prev;
      return {
        ...prev,
        [activeUser]: {
          ...current,
          ...profilePatch,
          updatedAt: new Date().toISOString(),
        },
      };
    });
  };

  const avatarFileInputRef = useRef(null);
  const handleProfileAvatarFile = async (event) => {
    const file = event.target.files && event.target.files[0];
    event.target.value = '';
    if (!file) return;
    if (!activeUser || !isUserUnlocked) { alert('로그인 후 프로필 사진을 바꿀 수 있습니다.'); return; }
    if (!/^image\//.test(file.type)) { alert('사진 파일(JPG, PNG 등)을 골라 주세요.'); return; }
    try {
      const dataUrl = sanitizeAvatarUrl(await resizeImageFileToAvatar(file));
      if (!dataUrl) throw new Error('avatar too large');
      updateActiveUserProfile({ avatarUrl: dataUrl });
      setProfileAvatarUrl(dataUrl);
    } catch (error) {
      console.error('프로필 사진 변경 실패:', error);
      alert('이 사진은 사용할 수 없습니다. 다른 사진을 골라 주세요.');
    }
  };
  const handleRemoveProfileAvatar = () => {
    if (!activeUser || !isUserUnlocked) return;
    if (!window.confirm('프로필 사진을 지우고 기본 모양으로 돌릴까요?')) return;
    updateActiveUserProfile({ avatarUrl: '' });
    setProfileAvatarUrl('');
  };

  const handleSaveProfileNickname = () => {
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 별명을 저장할 수 있습니다.');
      return false;
    }

    const nextNickname = profileNickname.trim().slice(0, 24);
    updateActiveUserProfile({ nickname: nextNickname });
    setProfileNickname(nextNickname);
    alert('별명이 저장되었습니다.');
    return true;
  };



  const handleBetaQuickLogin = async () => {
    const userId = BETA_USER_ID;
    const password = BETA_USER_PASSWORD;

    try {
      let targetUser = secureUsers[userId];

      if (!targetUser) {
        const legacyUser = secureUsers[LEGACY_BETA_USER_ID];
        if (legacyUser) {
          try {
            const legacyKey = await deriveVaultKey(LEGACY_BETA_USER_PASSWORD, legacyUser.salt);
            const legacyVerifier = await decryptTextWithKey(legacyKey, legacyUser.verifierIv, legacyUser.verifierCipher);
            if (legacyVerifier === `vault:${LEGACY_BETA_USER_ID}:verified`) {
              const legacyDecrypted = await decryptJsonWithKey(legacyKey, legacyUser.dataIv, legacyUser.dataCipher);
              const legacyReports = Array.isArray(legacyDecrypted) ? legacyDecrypted.filter(item => item && typeof item === 'object') : [];
              const migrated = await createVaultUserRecord(userId, password, legacyReports);
              setSecureUsers(prev => ({ ...prev, [userId]: migrated.record }));
              openUserSession(userId, migrated.key, legacyReports, migrated.record);
              persistSessionAuth(userId, password);
              setAuthModal('');
              return;
            }
          } catch (legacyError) {
            console.error('legacy beta migration failed:', legacyError);
          }
        }

        const created = await createVaultUserRecord(userId, password, []);
        targetUser = created.record;
        setSecureUsers(prev => ({ ...prev, [userId]: created.record }));
        openUserSession(userId, created.key, [], created.record);
        persistSessionAuth(userId, password);
        setAuthModal('');
        return;
      }

      const key = await deriveVaultKey(password, targetUser.salt);
      const verifierText = await decryptTextWithKey(key, targetUser.verifierIv, targetUser.verifierCipher);
      if (verifierText !== `vault:${userId}:verified`) throw new Error('Invalid beta credentials');

      const decrypted = await decryptJsonWithKey(key, targetUser.dataIv, targetUser.dataCipher);
      const reports = Array.isArray(decrypted) ? decrypted.filter(item => item && typeof item === 'object') : [];
      const fixedAvatarUrl = sanitizeAvatarUrl(targetUser.avatarUrl);

      if (targetUser.avatarUrl !== fixedAvatarUrl) {
        setSecureUsers(prev => {
          const current = prev[userId];
          if (!current) return prev;
          return {
            ...prev,
            [userId]: {
              ...current,
              avatarUrl: fixedAvatarUrl,
              updatedAt: new Date().toISOString(),
            },
          };
        });
        targetUser = { ...targetUser, avatarUrl: fixedAvatarUrl };
      }

      openUserSession(userId, key, reports, targetUser);
      persistSessionAuth(userId, password);
      setAuthModal('');
    } catch (error) {
      console.error(error);
      alert('사용자 로그인 중 오류가 발생했습니다.');
    }
  };

  const openAdminLoginModal = () => {
    setLoginUserId('');
    setLoginPassword('');
    setAuthModal('admin');
  };


  const handleLoginUser = async () => {
    const userId = loginUserId.trim();
    if (!userId) {
      alert('아이디를 입력해주세요.');
      return;
    }
    if (!loginPassword) {
      alert('비밀번호를 입력해주세요.');
      return;
    }

    const isAdminLogin = userId.toLowerCase() === ADMIN_USER_ID && (await isAdminPassword(loginPassword));

    try {
      let targetUser = secureUsers[userId];
      if (!targetUser && isAdminLogin) {
        const created = await createVaultUserRecord(userId, loginPassword, []);
        targetUser = created.record;
        setSecureUsers(prev => ({ ...prev, [userId]: created.record }));
        openUserSession(userId, created.key, [], created.record);
        persistSessionAuth(userId, loginPassword);
        setAuthModal('');
        return;
      }

      if (!targetUser) throw new Error('Invalid credentials');
      const key = await deriveVaultKey(loginPassword, targetUser.salt);
      const verifierText = await decryptTextWithKey(key, targetUser.verifierIv, targetUser.verifierCipher);
      if (verifierText !== `vault:${userId}:verified`) throw new Error('Invalid credentials');
      const decrypted = await decryptJsonWithKey(key, targetUser.dataIv, targetUser.dataCipher);
      const reports = Array.isArray(decrypted) ? decrypted.filter(item => item && typeof item === 'object') : [];

      const fixedAvatarUrl = sanitizeAvatarUrl(targetUser.avatarUrl);
      if (targetUser.avatarUrl !== fixedAvatarUrl) {
        setSecureUsers(prev => {
          const current = prev[userId];
          if (!current) return prev;
          return {
            ...prev,
            [userId]: {
              ...current,
              avatarUrl: fixedAvatarUrl,
              updatedAt: new Date().toISOString(),
            },
          };
        });
        targetUser = { ...targetUser, avatarUrl: fixedAvatarUrl };
      }

      openUserSession(userId, key, reports, targetUser);
      persistSessionAuth(userId, loginPassword);
      setAuthModal('');
    } catch (error) {
      console.error(error);

      if (isAdminLogin) {
        try {
          const recreated = await createVaultUserRecord(userId, loginPassword, []);
          setSecureUsers(prev => ({ ...prev, [userId]: recreated.record }));
          openUserSession(userId, recreated.key, [], recreated.record);
          persistSessionAuth(userId, loginPassword);
          setAuthModal('');
          alert('관리자 계정을 표준 비밀번호로 초기화하고 로그인했습니다.');
          return;
        } catch (adminError) {
          console.error(adminError);
        }
      }

      clearSessionAuth();
      setIsUserUnlocked(false);
      setActiveUserReports([]);
      setProfileAvatarUrl('');
      setProfileNickname('');
      alert('아이디 또는 비밀번호가 올바르지 않습니다.');
    }
  };

  const handleDeleteActiveUser = async () => {
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 계정 삭제가 가능합니다.');
      return;
    }

    const willDelete = window.confirm(`[${displayUserNameWithFallback}] 계정을 삭제할까요?\n저장된 모든 리포트가 함께 삭제됩니다.`);
    if (!willDelete) return;

    const verifyPassword = window.prompt('삭제 확인을 위해 비밀번호를 다시 입력하세요.');
    if (verifyPassword === null) return;
    if (!verifyPassword) {
      alert('비밀번호를 입력해주세요.');
      return;
    }

    try {
      const targetUser = secureUsers[activeUser];
      if (!targetUser) throw new Error('Missing user');
      const key = await deriveVaultKey(verifyPassword, targetUser.salt);
      const verifierText = await decryptTextWithKey(key, targetUser.verifierIv, targetUser.verifierCipher);
      if (verifierText !== `vault:${activeUser}:verified`) throw new Error('Invalid password');

      setSecureUsers(prev => {
        const next = { ...prev };
        delete next[activeUser];
        return next;
      });
      delete vaultKeyRef.current[activeUser];
      clearSessionAuth();

      setActiveUser('');
      setIsUserUnlocked(false);
      setActiveUserReports([]);
      setLoginUserId(BETA_USER_ID);
      setLoginPassword('');
      setProfileAvatarUrl('');
      setProfileNickname('');
      setMenuCheckedReportKeys([]);
      setSheetCheckedReportKeys([]);
      setSelectedSheet('');
      if (window.location.hash) {
        window.history.pushState(null, '', window.location.pathname + window.location.search);
      }

      alert('계정이 삭제되었습니다.');
    } catch (error) {
      console.error(error);
      alert('비밀번호가 올바르지 않아 계정을 삭제할 수 없습니다.');
    }
  };

  const handleLockActiveUser = () => {
    if (activeUser) {
      delete vaultKeyRef.current[activeUser];
    }
    clearSessionAuth();
    setActiveUser('');
    setIsUserUnlocked(false);
    setActiveUserReports([]);
    // 다음에 로그인하는 사람에게 이전 사용자의 입력 내용이 넘어가지 않도록 화면 데이터도 비움
    setFormData(createInitialFormData());
    setSamplingLogData(createEmptySamplingLog());
    setLoginUserId(BETA_USER_ID);
    setLoginPassword('');
    setProfileAvatarUrl('');
    setProfileNickname('');
    setMenuCheckedReportKeys([]);
    setSheetCheckedReportKeys([]);
    setAuthModal('');
    setSelectedSheet('');
    if (window.location.hash) {
      window.history.pushState(null, '', window.location.pathname + window.location.search);
    }
  };

  const persistCloudSyncConfig = (nextConfig) => {
    if (!activeUser) return;
    const sanitized = sanitizeCloudSyncConfig(nextConfig) || { token: '', gistId: '' };
    setCloudSyncConfig(sanitized);
    try {
      localStorage.setItem(getUserCloudSyncStorageKey(activeUser), JSON.stringify(sanitized));
    } catch (error) {
      console.error('클라우드 동기화 설정 저장 실패:', error);
    }
  };

  const parseGithubApiError = async (response) => {
    try {
      const parsed = await response.json();
      if (typeof parsed?.message === 'string' && parsed.message.trim()) {
        return parsed.message.trim();
      }
    } catch {
      // ignore json parse failure
    }
    return `HTTP ${response.status}`;
  };

  const buildCloudSyncPayload = () => {
    const userRecord = secureUsers[activeUser];
    if (!userRecord) throw new Error('현재 계정 데이터가 없습니다.');

    return {
      app: 'StackPilot',
      version: CLOUD_SYNC_VERSION,
      exportedAt: new Date().toISOString(),
      userId: activeUser,
      secureUser: userRecord,
      nozzles: sanitizeNozzleSet(nozzleSet) || [],
      groupNozzles: sanitizeGroupNozzleSets(groupNozzleSets),
      samplers: sanitizeSamplers(samplers) || [],
      gasSamplers: sanitizeGasSamplers(gasSamplers) || [],
      pitotPresets: sanitizePitotPresets(pitotPresets) || [],
      presetHistory: readPresetHistory(),
    };
  };

  const buildCloudSyncPayloadSignature = () => {
    const userRecord = secureUsers[activeUser];
    if (!userRecord || !activeUser) return '';
    try {
      return JSON.stringify({
        userId: activeUser,
        secureUser: userRecord,
        nozzles: sanitizeNozzleSet(nozzleSet) || [],
        groupNozzles: sanitizeGroupNozzleSets(groupNozzleSets),
        samplers: sanitizeSamplers(samplers) || [],
        gasSamplers: sanitizeGasSamplers(gasSamplers) || [],
        pitotPresets: sanitizePitotPresets(pitotPresets) || [],
        presetHistory: presetHistory.length,
      });
    } catch (error) {
      console.error('클라우드 시그니처 생성 실패:', error);
      return '';
    }
  };

  const handleSaveCloudSyncConfig = () => {
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 설정 가능합니다.');
      return;
    }
    persistCloudSyncConfig(cloudSyncConfig);
    alert('클라우드 동기화 설정을 저장했습니다.');
  };

  const uploadCloudSyncToGist = async ({ silent = false } = {}) => {
    if (!activeUser || !isUserUnlocked) {
      if (!silent) alert('로그인 후 업로드 가능합니다.');
      return { ok: false, reason: 'not-authenticated' };
    }
    if (cloudSyncBusyRef.current) {
      if (!silent) alert('클라우드 동기화가 진행 중입니다.');
      return { ok: false, reason: 'busy' };
    }
    const token = String(cloudSyncConfig.token || '').trim();
    if (!token) {
      if (!silent) alert('GitHub PAT를 입력해주세요.');
      return { ok: false, reason: 'missing-token' };
    }

    try {
      cloudSyncBusyRef.current = true;
      setCloudSyncBusy(true);
      const payload = buildCloudSyncPayload();
      const content = JSON.stringify(payload, null, 2);
      const gistId = String(cloudSyncConfig.gistId || '').trim();
      const headers = {
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
      };
      const requestBody = {
        description: `StackPilot Cloud Sync (${activeUser})`,
        files: {
          [CLOUD_SYNC_FILE_NAME]: { content },
        },
      };

      let response;
      if (gistId) {
        response = await fetch(`https://api.github.com/gists/${encodeURIComponent(gistId)}`, {
          method: 'PATCH',
          headers,
          body: JSON.stringify(requestBody),
        });
      } else {
        response = await fetch('https://api.github.com/gists', {
          method: 'POST',
          headers,
          body: JSON.stringify({ ...requestBody, public: false }),
        });
      }

      if (!response.ok) {
        const reason = await parseGithubApiError(response);
        throw new Error(reason);
      }

      const result = await response.json();
      const nextGistId = typeof result?.id === 'string' ? result.id : gistId;
      if (!nextGistId) throw new Error('Gist ID를 확인할 수 없습니다.');

      persistCloudSyncConfig({ token, gistId: nextGistId });
      if (!silent) alert('클라우드 백업 업로드가 완료되었습니다.');
      return { ok: true, gistId: nextGistId };
    } catch (error) {
      console.error('클라우드 업로드 실패:', error);
      if (!silent) alert(`클라우드 업로드 실패: ${error?.message || '알 수 없는 오류'}`);
      return { ok: false, reason: error?.message || 'upload-failed' };
    } finally {
      cloudSyncBusyRef.current = false;
      setCloudSyncBusy(false);
    }
  };

  // 백업 내용(클라우드 또는 백업 파일)을 이 기기에 적용한다. 이 기기에만 있는 기록은 합쳐서 남긴다
  const applySyncPayload = async (payload, { silent = false } = {}) => {
    if (!payload || typeof payload !== 'object' || payload.app !== 'StackPilot') throw new Error('StackPilot 백업 형식이 아닙니다.');
    if (String(payload.userId || '') !== activeUser) {
      throw new Error(`현재 로그인(${activeUser})과 백업 계정(${payload.userId || '알수없음'})이 다릅니다.`);
    }

    const sanitizedUserMap = sanitizeSecureUsers({ [activeUser]: payload.secureUser });
    const cloudUser = sanitizedUserMap ? sanitizedUserMap[activeUser] : null;
    if (!cloudUser) throw new Error('클라우드 사용자 데이터가 올바르지 않습니다.');

    const localKey = vaultKeyRef.current[activeUser];
    if (!localKey) throw new Error('복원을 위해 다시 로그인해주세요.');
    // 이 기기의 계정과 백업의 계정은 암호화 소금(salt)이 다를 수 있다 (캐시를 지우고 다시 만든 경우).
    // 기본 계정은 비밀번호가 정해져 있으므로 백업의 salt로 열쇠를 다시 만들어 연다
    let key = localKey;
    if (cloudUser.salt !== secureUsers[activeUser]?.salt) {
      if (activeUser === BETA_USER_ID) key = await deriveVaultKey(BETA_USER_PASSWORD, cloudUser.salt);
      else throw new Error('이 기기의 계정과 백업의 계정 암호가 달라 열 수 없습니다. 백업을 만든 기기에서 같은 계정으로 로그인해 주세요.');
    }
    const decrypted = await decryptJsonWithKey(key, cloudUser.dataIv, cloudUser.dataCipher);
    const cloudReports = Array.isArray(decrypted) ? decrypted.filter(item => item && typeof item === 'object') : [];

    // 이 PC에만 있는 리포트(업로드 실패 중 저장한 것 등)를 잃지 않도록 클라우드 것과 합친다.
    // 같은 리포트면 더 최근에 저장된 쪽을 남긴다.
    let localReports = [];
    try {
      const storedUsers = JSON.parse(localStorage.getItem(STORAGE_KEYS.secureUsers) || '{}');
      const localUser = storedUsers?.[activeUser];
      if (localUser?.dataIv && localUser?.dataCipher) {
        const localDecrypted = await decryptJsonWithKey(localKey, localUser.dataIv, localUser.dataCipher);
        if (Array.isArray(localDecrypted)) localReports = localDecrypted.filter(item => item && typeof item === 'object');
      }
    } catch (localError) {
      console.warn('로컬 리포트 읽기 실패, 클라우드 데이터만 사용:', localError);
    }
    const mergedByKey = new Map();
    [...cloudReports, ...localReports].forEach((report) => {
      const reportKey = getReportKey(report);
      if (!reportKey) return;
      const existing = mergedByKey.get(reportKey);
      const time = (item) => new Date(item?.savedAt || 0).getTime() || 0;
      if (!existing || time(report) >= time(existing)) mergedByKey.set(reportKey, report);
    });
    const restoredReports = [...mergedByKey.values()];
    const hasLocalOnly = restoredReports.length !== cloudReports.length
      || localReports.some((report) => !cloudReports.some((c) => getReportKey(c) === getReportKey(report) && c.savedAt === report.savedAt));

    const restoredNozzles = sanitizeNozzleSet(payload.nozzles);
    const groupNozzleKey = getGroupNozzlesStorageKey(activeUser);
    if (payload.groupNozzles && !(silent && localStorage.getItem(groupNozzleKey))) {
      const restoredGroups = sanitizeGroupNozzleSets(payload.groupNozzles);
      setGroupNozzleSets(restoredGroups);
      localStorage.setItem(groupNozzleKey, JSON.stringify(restoredGroups));
    }
    const restoredSamplers = sanitizeSamplers(payload.samplers);
    const restoredPitot = sanitizePitotPresets(payload.pitotPresets);
    const restoredGasSamplers = Array.isArray(payload.gasSamplers) ? sanitizeGasSamplers(payload.gasSamplers) : null;
    // 교정 이력은 백업의 것과 이 기기의 것을 합친다 (같은 줄은 한 번만)
    if (Array.isArray(payload.presetHistory)) {
      const seen = new Set();
      const merged = [...payload.presetHistory, ...readPresetHistory()]
        .filter((row) => row && typeof row === 'object')
        .filter((row) => { const key = `${row.at}|${row.kind}|${row.id}|${row.calDate}|${row.detail}|${row.note || ''}`; if (seen.has(key)) return false; seen.add(key); return true; })
        .sort((a, b) => String(a.at).localeCompare(String(b.at)));
      try { localStorage.setItem(PRESET_HISTORY_STORAGE_KEY, JSON.stringify(merged)); } catch { /* 이력만 못 살려도 나머지는 복원한다 */ }
      setPresetHistory(merged);
    }

    if (hasLocalOnly) {
      const mergedCipher = await encryptJsonWithKey(key, restoredReports);
      setSecureUsers(prev => ({
        ...prev,
        [activeUser]: { ...cloudUser, dataIv: mergedCipher.iv, dataCipher: mergedCipher.cipher, updatedAt: new Date().toISOString() },
      }));
    } else {
      setSecureUsers(prev => ({
        ...prev,
        [activeUser]: cloudUser,
      }));
    }
    setActiveUserReports(restoredReports);
    // 계정 기록을 백업 쪽으로 바꿨으므로 열쇠도 그에 맞춘다 (이후 저장이 같은 열쇠로 암호화되도록)
    vaultKeyRef.current[activeUser] = key;

    const nozzleTargetKey = canUseUserScopedPresets(activeUser)
      ? getUserNozzlesStorageKey(activeUser)
      : STORAGE_KEYS.nozzles;
    const samplerTargetKey = canUseUserScopedPresets(activeUser)
      ? getUserSamplersStorageKey(activeUser)
      : STORAGE_KEYS.samplers;
    const pitotTargetKey = canUseUserScopedPresets(activeUser)
      ? getUserPitotStorageKey(activeUser)
      : STORAGE_KEYS.pitotPresets;

    const hasLocalPreset = (storageKey) => {
      try { const v = JSON.parse(localStorage.getItem(storageKey) || 'null'); return Array.isArray(v) && v.length > 0; } catch { return false; }
    };
    if (restoredNozzles && restoredNozzles.length > 0 && !(silent && hasLocalPreset(nozzleTargetKey))) {
      setNozzleSet(restoredNozzles);
      localStorage.setItem(nozzleTargetKey, JSON.stringify(restoredNozzles));
    }
    if (restoredSamplers && restoredSamplers.length > 0 && !(silent && hasLocalPreset(samplerTargetKey))) {
      setSamplers(restoredSamplers);
      localStorage.setItem(samplerTargetKey, JSON.stringify(restoredSamplers));
    }
    const gasSamplerTargetKey = canUseUserScopedPresets(activeUser) ? getUserGasSamplersStorageKey(activeUser) : STORAGE_KEYS.gasSamplers;
    if (restoredGasSamplers && restoredGasSamplers.length > 0 && !(silent && hasLocalPreset(gasSamplerTargetKey))) {
      setGasSamplers(restoredGasSamplers);
      localStorage.setItem(gasSamplerTargetKey, JSON.stringify(restoredGasSamplers));
    }
    if (restoredPitot && restoredPitot.length > 0 && !(silent && hasLocalPreset(pitotTargetKey))) {
      setPitotPresets(restoredPitot);
      localStorage.setItem(pitotTargetKey, JSON.stringify(restoredPitot));
    }

    return restoredReports;
  };

  // 장비 프리셋(노즐·샘플러·가스 샘플러·피토관)을 엑셀 한 파일로 내보낸다
  const exportPresetsExcel = async () => {
    try {
      const sheets = buildPresetSheets({
        nozzles: { '먼지·금속': nozzleSet || [], 수은: groupNozzleSets?.mercury || [], PAHs: groupNozzleSets?.pahs || [] },
        samplers, gasSamplers, pitotPresets,
        history: withPresetHistoryPrev(presetHistory).map((row) => ({ ...row, kindLabel: PRESET_HISTORY_KINDS[row.kind]?.label || row.kind })),
      });
      const buffer = await buildWorkbook(sheets);
      const stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      const url = URL.createObjectURL(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', `${stamp}_장비프리셋.xlsx`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
      console.error('프리셋 엑셀 만들기 실패:', error);
      alert('프리셋 엑셀을 만들지 못했습니다.');
    }
  };

  // ── 백업 파일: 설정 없이 쓰는 백업. 휴대폰이면 '파일' 앱(iCloud Drive 등)에 저장해 두면 캐시를 지워도 되살릴 수 있다 ──
  const backupFileInputRef = useRef(null);
  const exportBackupFile = () => {
    try {
      const payload = buildCloudSyncPayload();
      const stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      const blob = new Blob([JSON.stringify(payload)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', `StackPilot_백업_${activeUser}_${stamp}.json`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      try { localStorage.setItem(`dust-sampling.last-backup.${activeUser}`, new Date().toISOString()); } catch { /* 무시 */ }
    } catch (error) {
      console.error('백업 파일 만들기 실패:', error);
      alert('백업 파일을 만들지 못했습니다.');
    }
  };
  const importBackupFile = async (event) => {
    const file = event.target.files && event.target.files[0];
    event.target.value = '';
    if (!file) return;
    if (!activeUser || !isUserUnlocked) { alert('로그인 후 불러올 수 있습니다.'); return; }
    try {
      const payload = JSON.parse(await file.text());
      const restored = await applySyncPayload(payload, { silent: false });
      alert(`백업을 불러왔습니다. 기록 ${restored.length}건`);
    } catch (error) {
      console.error('백업 파일 불러오기 실패:', error);
      alert(`백업 파일을 불러오지 못했습니다: ${error?.message || '알 수 없는 오류'}`);
    }
  };

  const restoreCloudSyncFromGist = async ({ silent = false } = {}) => {
    if (!activeUser || !isUserUnlocked) {
      if (!silent) alert('로그인 후 복원 가능합니다.');
      return { ok: false, reason: 'not-authenticated' };
    }
    if (cloudSyncBusyRef.current) {
      if (!silent) alert('클라우드 동기화가 진행 중입니다.');
      return { ok: false, reason: 'busy' };
    }
    const token = String(cloudSyncConfig.token || '').trim();
    const gistId = String(cloudSyncConfig.gistId || '').trim();
    if (!token) {
      if (!silent) alert('GitHub PAT를 입력해주세요.');
      return { ok: false, reason: 'missing-token' };
    }
    if (!gistId) {
      if (!silent) alert('Gist ID를 입력해주세요.');
      return { ok: false, reason: 'missing-gist-id' };
    }

    try {
      cloudSyncBusyRef.current = true;
      setCloudSyncBusy(true);
      const headers = {
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${token}`,
      };
      const gistResponse = await fetch(`https://api.github.com/gists/${encodeURIComponent(gistId)}`, {
        method: 'GET',
        headers,
      });
      if (!gistResponse.ok) {
        const reason = await parseGithubApiError(gistResponse);
        throw new Error(reason);
      }

      const gistData = await gistResponse.json();
      const fileMap = gistData?.files || {};
      const targetFile = fileMap[CLOUD_SYNC_FILE_NAME] || Object.values(fileMap)[0];
      if (!targetFile) throw new Error('Gist 파일을 찾지 못했습니다.');

      let rawContent = typeof targetFile.content === 'string' ? targetFile.content : '';
      if ((!rawContent || targetFile.truncated) && targetFile.raw_url) {
        const rawResponse = await fetch(targetFile.raw_url, { headers });
        if (!rawResponse.ok) {
          const reason = await parseGithubApiError(rawResponse);
          throw new Error(reason);
        }
        rawContent = await rawResponse.text();
      }
      if (!rawContent) throw new Error('클라우드 파일 내용이 비어 있습니다.');

      const payload = JSON.parse(rawContent);
      const restoredReports = await applySyncPayload(payload, { silent });

      persistCloudSyncConfig({ token, gistId });
      setMenuCheckedReportKeys([]);
      setSheetCheckedReportKeys([]);
      if (!silent) alert(`클라우드 복원 완료: 리포트 ${restoredReports.length}건`);
      return { ok: true, restoredCount: restoredReports.length };
    } catch (error) {
      console.error('클라우드 복원 실패:', error);
      if (!silent) alert(`클라우드 복원 실패: ${error?.message || '알 수 없는 오류'}`);
      return { ok: false, reason: error?.message || 'restore-failed' };
    } finally {
      cloudSyncBusyRef.current = false;
      setCloudSyncBusy(false);
    }
  };

  const handleCloudUploadToGist = async () => {
    await uploadCloudSyncToGist({ silent: false });
  };

  const handleCloudRestoreFromGist = async () => {
    await restoreCloudSyncFromGist({ silent: false });
  };

  useEffect(() => {
    return () => {
      if (autoCloudUploadTimerRef.current) {
        clearTimeout(autoCloudUploadTimerRef.current);
      }
    };
  }, []);

  useEffect(() => {
    lastAutoCloudUploadSignatureRef.current = '';
    if (autoCloudUploadTimerRef.current) {
      clearTimeout(autoCloudUploadTimerRef.current);
      autoCloudUploadTimerRef.current = null;
    }
  }, [activeUser, cloudSyncConfig.token, cloudSyncConfig.gistId]);

  useEffect(() => {
    if (!isStorageHydrated || !activeUser || !isUserUnlocked) return;
    // 자동 복원은 메인 창에서만 (기록부 창을 열 때마다 복원·업로드가 겹치지 않게)
    if (IS_POPUP_WINDOW) return;
    const token = String(cloudSyncConfig.token || '').trim();
    const gistId = String(cloudSyncConfig.gistId || '').trim();
    if (!token || !gistId) return;
    const restoreKey = `${activeUser}|${token}|${gistId}`;
    if (autoCloudRestoreDoneRef.current[restoreKey]) return;

    autoCloudRestoreDoneRef.current[restoreKey] = true;
    autoCloudRestoreInFlightRef.current = true;
    void (async () => {
      await restoreCloudSyncFromGist({ silent: true });
      autoCloudRestoreInFlightRef.current = false;
    })();
  }, [isStorageHydrated, activeUser, isUserUnlocked, cloudSyncConfig.token, cloudSyncConfig.gistId]);

  useEffect(() => {
    if (!isStorageHydrated || !activeUser || !isUserUnlocked) return;
    if (cloudSyncBusyRef.current || autoCloudRestoreInFlightRef.current || autoCloudUploadInFlightRef.current) return;

    const token = String(cloudSyncConfig.token || '').trim();
    const gistId = String(cloudSyncConfig.gistId || '').trim();
    if (!token) return;
    if (gistId) {
      const restoreKey = `${activeUser}|${token}|${gistId}`;
      if (!autoCloudRestoreDoneRef.current[restoreKey]) return;
    }

    const nextSignature = buildCloudSyncPayloadSignature();
    if (!nextSignature || nextSignature === lastAutoCloudUploadSignatureRef.current) return;

    if (autoCloudUploadTimerRef.current) {
      clearTimeout(autoCloudUploadTimerRef.current);
      autoCloudUploadTimerRef.current = null;
    }

    // 업로드 실패(현장 인터넷 끊김 등) 뒤에는 1분 쉬었다가 다시 시도
    const failed = autoCloudUploadFailRef.current;
    const retryWait = failed && failed.signature === nextSignature
      ? Math.max(1200, 60000 - (Date.now() - failed.at))
      : 1200;
    autoCloudUploadTimerRef.current = setTimeout(async () => {
      if (autoCloudUploadInFlightRef.current || cloudSyncBusyRef.current || autoCloudRestoreInFlightRef.current) return;
      autoCloudUploadInFlightRef.current = true;
      const result = await uploadCloudSyncToGist({ silent: true });
      if (result?.ok) {
        lastAutoCloudUploadSignatureRef.current = nextSignature;
        autoCloudUploadFailRef.current = null;
      } else {
        autoCloudUploadFailRef.current = { signature: nextSignature, at: Date.now() };
        setCloudRetryTick((tick) => tick + 1);
      }
      autoCloudUploadInFlightRef.current = false;
      autoCloudUploadTimerRef.current = null;
    }, retryWait);
  }, [
    isStorageHydrated,
    activeUser,
    isUserUnlocked,
    cloudSyncConfig.token,
    cloudSyncConfig.gistId,
    cloudSyncBusy,
    activeUserReports,
    nozzleSet,
    groupNozzleSets,
    samplers,
    pitotPresets,
    secureUsers,
    cloudRetryTick,
  ]);

  const clearActiveUserReports = async () => {
    if (!activeUser) return;
    if (!isUserUnlocked) {
      alert('먼저 로그인해주세요.');
      return;
    }
    if (!window.confirm(`'${displayUserNameWithFallback}' 사용자의 저장 리포트를 모두 삭제할까요?`)) return;

    try {
      await persistReportsEncrypted(activeUser, []);
      setActiveUserReports([]);
      setMenuCheckedReportKeys([]);
      setSheetCheckedReportKeys([]);
    } catch (error) {
      console.error(error);
      alert('리포트 삭제 중 오류가 발생했습니다.');
    }
  };

  const removeSavedReport = async (id, savedAt) => {
    const targetKey = buildReportKey(id, savedAt);
    if (!targetKey) {
      alert('삭제할 리포트 키를 찾지 못했습니다.');
      return;
    }
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 삭제할 수 있습니다.');
      return;
    }

    const nextReports = (activeUserReports || []).filter((item) => buildReportKey(item.id, item.savedAt) !== targetKey);

    try {
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      setMenuCheckedReportKeys((prev) => prev.filter((key) => key !== targetKey));
      setSheetCheckedReportKeys((prev) => prev.filter((key) => key !== targetKey));
    } catch (error) {
      console.error(error);
      alert('리포트 삭제 중 오류가 발생했습니다.');
    }
  };

  const toggleMenuReportCheck = (reportKey, checked) => {
    if (!reportKey) return;
    setMenuCheckedReportKeys((prev) => {
      if (checked) {
        if (prev.includes(reportKey)) return prev;
        return [...prev, reportKey];
      }
      return prev.filter((key) => key !== reportKey);
    });
  };

  const toggleMenuAllReportChecks = (checked) => {
    setMenuCheckedReportKeys(checked ? menuSelectableReportKeys : []);
  };

  const handleDeleteCheckedMenuReports = async () => {
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 선택 삭제가 가능합니다.');
      return;
    }
    if (menuCheckedReportKeysValid.length === 0) {
      alert('삭제할 리포트를 먼저 선택해주세요.');
      return;
    }
    if (!window.confirm(`선택한 ${menuCheckedReportKeysValid.length}건 리포트를 삭제할까요?`)) return;

    const selectedSet = new Set(menuCheckedReportKeysValid);
    const nextReports = (activeUserReports || []).filter(
      (item) => !selectedSet.has(buildReportKey(item.id, item.savedAt))
    );
    try {
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      setMenuCheckedReportKeys([]);
      setSheetCheckedReportKeys((prev) => prev.filter((key) => !selectedSet.has(key)));
    } catch (error) {
      console.error(error);
      alert('선택 삭제 중 오류가 발생했습니다.');
    }
  };

  const toggleSheetReportCheck = (reportKey, checked) => {
    if (!reportKey) return;
    setSheetCheckedReportKeys((prev) => {
      if (checked) {
        if (prev.includes(reportKey)) return prev;
        return [...prev, reportKey];
      }
      return prev.filter((key) => key !== reportKey);
    });
  };

  const toggleSheetAllReportChecks = (checked) => {
    setSheetCheckedReportKeys(checked ? sheetSelectableReportKeys : []);
  };

  const handleDeleteCheckedSheetReports = async () => {
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 선택 삭제가 가능합니다.');
      return;
    }
    if (sheetCheckedReportKeysValid.length === 0) {
      alert('삭제할 리포트를 먼저 선택해주세요.');
      return;
    }
    if (!window.confirm(`선택한 ${sheetCheckedReportKeysValid.length}건 리포트를 삭제할까요?`)) return;

    const selectedSet = new Set(sheetCheckedReportKeysValid);
    const nextReports = (activeUserReports || []).filter(
      (item) => !selectedSet.has(buildReportKey(item.id, item.savedAt))
    );

    try {
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      setSheetCheckedReportKeys([]);
      setMenuCheckedReportKeys((prev) => prev.filter((key) => !selectedSet.has(key)));
    } catch (error) {
      console.error(error);
      alert('선택 삭제 중 오류가 발생했습니다.');
    }
  };

  const parseCsvLine = (line) => {
    const result = [];
    let curr = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          curr += '"';
          i += 1;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (ch === ',' && !inQuotes) {
        result.push(curr);
        curr = '';
      } else {
        curr += ch;
      }
    }
    result.push(curr);
    return result.map((val) => val.trim());
  };

  const handleImportCsvReports = async (event) => {
    const file = event?.target?.files?.[0];
    if (!file) return;
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 CSV 임포트가 가능합니다.');
      event.target.value = '';
      return;
    }

    try {
      const rawText = await file.text();
      const normalized = rawText.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
      const lines = normalized.split('\n').filter((line) => line.trim() !== '');
      if (lines.length < 2) {
        alert('CSV 내용이 비어 있거나 형식이 올바르지 않습니다.');
        event.target.value = '';
        return;
      }

      const headers = parseCsvLine(lines[0]);
      const importedRows = lines.slice(1).map((line) => {
        const cols = parseCsvLine(line);
        const row = {};
        headers.forEach((header, idx) => {
          row[header] = cols[idx] ?? '';
        });
        return row;
      });

      const importedReports = importedRows.map((row, idx) => {
        const sheetTitle = row['구분'] || '먼지시료채취기록부';
        const matchedSheet = SHEET_MENU.find((item) => item.title === sheetTitle);
        return {
          id: `csv-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
          savedAt: new Date().toISOString(),
          user: activeUser,
          sheetId: matchedSheet?.id || 'dust',
          sheetTitle: matchedSheet?.title || sheetTitle,
          date: row['측정일자'] || row['측정일시'] || '',
          company: row['사업장명'] || row['사업장'] || '',
          location: row['배출구명'] || row['배출구'] || '',
          moisturePercent: row['수분량(%)'] || '',
          isokineticRate: row['등속흡인율(%)'] || '',
          dustWeight: row['먼지무게(mg)'] || '',
          actualConcentration: row['실측농도'] || '',
          correctedConcentration: row['보정농도'] || '',
          remarks: row['비고'] || '',
          gasAnalyzer: [
            { time: '', o2: '', co2: '', co: '', nox: '', sox: '' },
            { time: '', o2: '', co2: '', co: '', nox: '', sox: '' },
            { time: '', o2: '', co2: '', co: '', nox: '', sox: '' },
          ],
        };
      }).filter((item) => item.date || item.company || item.location);

      if (importedReports.length === 0) {
        alert('임포트할 유효 리포트가 없습니다. CSV 헤더를 확인해주세요.');
        event.target.value = '';
        return;
      }

      const nextReports = [...activeUserReports, ...importedReports];
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      alert(`${importedReports.length}건 CSV 리포트를 임포트했습니다.`);
    } catch (error) {
      console.error(error);
      alert('CSV 임포트 중 오류가 발생했습니다.');
    } finally {
      event.target.value = '';
    }
  };

  // '불러오기' 단추: 언제나 새 창에서 연다 (지금 떠 있는 창에 적던 내용은 그대로 둔다)
  const handleLoadSavedReport = (report) => {
    if (!report || typeof report !== 'object') return;
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 불러올 수 있습니다.');
      return;
    }
    openSheetWindow(resolveReportSheetId(report), report);
  };
  // 저장본을 이 창에 불러온다 (새로 열린 창이 넘겨받은 저장본을 열 때, '이 기록부로 복사'한 것을 열 때)
  const loadReportIntoThisWindow = (report, silent = false) => {
    if (!report || typeof report !== 'object') return;
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 불러올 수 있습니다.');
      return;
    }

    const targetSheet = resolveReportSheetId(report);
    // 메뉴(메인) 창에서는 해당 기록부 창을 열어 거기서 불러온다
    if (!IS_POPUP_WINDOW && !selectedSheet) {
      openSheetWindow(targetSheet, report);
      return;
    }
    // 기록부 창에서 다른 종류의 저장본(예: 먼지 기록부 창에서 통합시료채취기록부)을 고르면, 지금 창을 그 기록부로 바꾸지 않고
    // 그 종류의 창(이미 열려 있으면 그 창)에서 연다. 바꿔 버리면 적던 기록부가 사라지고, 같은 종류의 창이 둘이 되어
    // 통합시료채취기록부 임시본을 서로 덮어썼다
    if (selectedSheet && targetSheet !== selectedSheet) {
      openSheetWindow(targetSheet, report);
      return;
    }
    if (targetSheet === 'samplinglog') {
      setSamplingLogData(sanitizeSamplingLog(report.samplingLog));
      unsavedRef.current = false;
      if (selectedSheet !== 'samplinglog') window.location.hash = 'sheet=samplinglog&popup=1';
      if (!silent) alert('통합시료채취기록부 리포트를 불러왔습니다.');
      return;
    }
    const targetImpingerCount = getImpingerStageCount(targetSheet);

    setFormData(() => {
      // 이전 기록지 내용이 섞이지 않도록 빈 기록지에서 시작해 리포트 값을 채운다
      const nextForm = { ...createInitialFormData() };
      Object.keys(nextForm).forEach((key) => {
        if (Object.prototype.hasOwnProperty.call(report, key)) {
          if (key === 'gasMeters') {
            const pointCount = Array.isArray(report.points) && report.points.length > 0
              ? report.points.length
              : nextForm.points.length;
            nextForm.gasMeters = normalizeGasMeterRows(report.gasMeters, pointCount);
          } else {
            nextForm[key] = report[key];
          }
        }
      });
      nextForm.impingers = normalizeImpingers(nextForm.impingers, targetImpingerCount);
      return nextForm;
    });

    setRecommendations(null);
    if (selectedSheet !== targetSheet) {
      window.location.hash = `sheet=${targetSheet}${IS_POPUP_WINDOW ? '&popup=1' : ''}`;
    }

    unsavedRef.current = false;
    discardSheetDraft();
    const targetTitle = SHEET_MENU.find(item => item.id === targetSheet)?.title || report.sheetTitle || '기록부';
    if (!silent) alert(`${targetTitle} 리포트를 불러왔습니다.`);
  };

  const handleChange = (e) => {
    const { name, value } = e.target;
    setFormData(prev => {
      const newData = { ...prev, [name]: value };
      if (name === 'gasMeterFactor' || name === 'deltaHAt') newData.samplerId = '';
      if (name === 'pitotFactor') newData.pitotPresetId = '';
      if (name === 'totalStackDepth' || name === 'flangeLength') {
        const total = parseFloat(newData.totalStackDepth);
        const flange = parseFloat(newData.flangeLength) || 0; 
        if (!isNaN(total)) newData.stackDiameter = String(Number(Math.max(0, total - flange).toFixed(6))); // 2.14 - 0.24 = 1.9000000000000001 같은 컴퓨터 계산 꼬리를 떼어 낸다
      }
      return newData;
    });
  };

  const handleSamplerChange = (e) => {
    const id = e.target.value;
    if (id === '') { setFormData(prev => ({ ...prev, samplerId: '' })); return; }
    const sampler = samplers.find(s => s.id === parseInt(id, 10));
    if (sampler) setFormData(prev => ({ ...prev, samplerId: id, gasMeterFactor: sampler.yd, deltaHAt: sampler.dHAt }));
  };

  const applyPitotPresetById = (id) => {
    if (id === '' || id === null || id === undefined) {
      setFormData(prev => ({ ...prev, pitotPresetId: '' }));
      return;
    }
    const preset = pitotPresets.find(item => item.id === parseInt(id, 10));
    if (preset) {
      const nextInfo = String(preset.sn || '').trim();
      setFormData(prev => ({ ...prev, pitotPresetId: String(id), pitotFactor: preset.factor, pitotInfo: nextInfo || prev.pitotInfo }));
    }
  };

  const handlePitotPresetChange = (e) => applyPitotPresetById(e.target.value);

  // 선택된 피토관 프리셋에 유속별 Cp 표가 있으면, 예비조사 유속에 맞는 Cp를 자동 적용
  // 현재 기록부에 맞는 피토관 용도 (먼지/금속=입자, 수은, PAHs) 를 목록 앞쪽에 표시
  const isPitotUsageForSheet = (usage) => {
    const u = String(usage || '').trim();
    if (!u) return false;
    const sheetId = selectedSheet; // (activeSheet는 아래에서 정의되므로 state를 직접 사용)
    if (sheetId === 'mercury') return u.includes('수은');
    if (sheetId === 'pahs') return u.toUpperCase().includes('PAH');
    return u.includes('입자') || u.includes('먼지') || u.includes('금속');
  };
  // 이 기록부에 고를 수 있는 피토관: 용도가 맞는 것만 (수은=수은, PAHs=PAHs, 먼지·금속·유량=입자).
  // 용도를 적어 둔 피토관이 하나도 없으면(직접 등록한 경우 등) 전체를 보여 준다. 지금 골라 둔 것은 용도가 달라도 목록에 남긴다
  const sheetPitotPresets = (() => {
    const matched = pitotPresets.filter((preset) => isPitotUsageForSheet(preset.usage));
    if (matched.length === 0) return pitotPresets;
    const current = pitotPresets.find((preset) => String(preset.id) === String(formData.pitotPresetId));
    return current && !matched.includes(current) ? [...matched, current] : matched;
  })();
  const activePitotPreset = pitotPresets.find(item => String(item.id) === String(formData.pitotPresetId)) || null;
  const activePitotVelocityRows = activePitotPreset ? getPitotVelocityRows(activePitotPreset) : [];
  const isPitotCpAutoApplied = activePitotVelocityRows.length > 0;

  const handleGasAnalyzerChange = (index, field, value) => {
    setFormData(prev => {
      const newAnalyzer = prev.gasAnalyzer.map((item, i) => 
        i === index ? { ...item, [field]: value } : item
      );
      return { ...prev, gasAnalyzer: newAnalyzer };
    });
  };

  const handleMoistureChange = (index, value) => {
    setFormData(prev => {
      const newMoistures = [...prev.moistureValues];
      newMoistures[index] = value;
      return { ...prev, moistureValues: newMoistures };
    });
  };

  const handleImpingerChange = (index, field, value) => {
    setFormData(prev => {
      const stageCount = Math.max(getImpingerStageCount(selectedSheet), index + 1);
      const baseImpingers = normalizeImpingers(prev.impingers, stageCount);
      const newImpingers = baseImpingers.map((item, i) => (i === index ? { ...item, [field]: value } : item));
      return { ...prev, impingers: newImpingers };
    });
  };

  const handlePointChange = (index, field, value) => {
    setFormData(prev => {
      if (field === 'label') {
        const before = pointLabelOf(prev.points[index], index);
        const newPoints = prev.points.map((item, i) => (i === index ? { ...item, label: value } : item));
        const after = pointLabelOf(newPoints[index], index);
        // 다른 지점이 같은 번호를 쓰고 있으면 기록표는 건드리지 않는다 (어느 지점의 줄인지 가릴 수 없다)
        const shared = prev.points.some((item, i) => i !== index && pointLabelOf(item, i) === before);
        const gasMeters = before === after || shared ? prev.gasMeters
          : prev.gasMeters.map((meter, i) => (i > 0 && String(meter.pointNum ?? '').trim() === before ? { ...meter, pointNum: after } : meter));
        return { ...prev, points: newPoints, gasMeters };
      }
      const newPoints = prev.points.map((item, i) => {
        if (i !== index) return item;
        const newItem = { ...item, [field]: value };
        if (field === 'tp' || field === 'sp') {
          const tp = parseFloat(newItem.tp);
          const sp = parseFloat(newItem.sp);
          // 동압은 소수 첫째 자리까지 (기준: 0.1 mmH₂O 단위로 읽는다)
          if (!isNaN(tp) && !isNaN(sp)) newItem.dp = (tp - sp).toFixed(1);
        }
        return newItem;
      });
      return { ...prev, points: newPoints };
    });
  };

  const addPoint = () => setFormData(prev => ({ ...prev, points: [...prev.points, { id: prev.points.length + 1, tp: '', sp: '', dp: '', ts: '' }] }));
  const removePoint = (index) => {
    setFormData(prev => {
      const newPoints = [...prev.points];
      newPoints.splice(index, 1);
      return { ...prev, points: newPoints };
    });
  };

  const handleGasMeterChange = (index, field, value) => {
    setFormData(prev => {
      const newMeters = prev.gasMeters.map((item, i) => {
        if (i !== index) return item;
        const newItem = { ...item, [field]: value };
        if (field === 'dp') {
           const dpValue = parseFloat(value);
           const kVal = parseFloat(prev.kFactor);
           if (!isNaN(dpValue) && !isNaN(kVal)) newItem.pressure = roundDH(kVal * dpValue);
           else if (value === '') newItem.pressure = '';
        }
        return newItem;
      });
      return { ...prev, gasMeters: newMeters };
    });
  };
  
  const handleKFactorChange = (e) => {
      const kValStr = e.target.value;
      setFormData(prev => {
          const kNum = parseFloat(kValStr);
          const newMeters = prev.gasMeters.map((meter, idx) => {
              if (idx === 0) return meter;
              const dpValue = parseFloat(meter.dp);
              if (Number.isFinite(kNum) && !isNaN(dpValue)) return { ...meter, pressure: roundDH(kNum * dpValue) };
              return meter;
          });
          return { ...prev, kFactor: kValStr, gasMeters: newMeters };
      });
  };

  const addGasMeter = () => setFormData(prev => ({ ...prev, gasMeters: [...prev.gasMeters, { id: prev.gasMeters.length, pointNum: '', time: '', stackTemp: '', dp: '', sp: '', pressure: '', volume: '', tmIn: '', tmOut: '', vacuum: '', impingerTemp: '' }] }));
  const removeGasMeter = (index) => {
    if (index === 0) return;
    setFormData(prev => {
      const newMeters = [...prev.gasMeters];
      newMeters.splice(index, 1);
      newMeters.forEach((m, i) => m.id = i);
      return { ...prev, gasMeters: newMeters };
    });
  };

  const getSamplingPoints = () => computeSamplingPoints(formData);

  // 굴뚝 단면 측정점 그림 (논문 삽화식 흑백 선화): 등면적 원환, 지름선, 정방향 ●, 역방향 ○
  // 표 생성 계획: 지점마다 같은 시간을 쓰고, 측정점을 옮긴 직후에는 촘촘히·그 뒤는 띄엄띄엄 줄을 둔다 (buildTimedRowSchedule)
  const getTableGenerationPlan = () => {
    const spData = getSamplingPoints();
    if (!spData) return null;
    const pointCount = Math.max(plannedPointCount(spData), filledPointCount(formData.points));
    const requestedRaw = parseFloat(tableTotalMinutes);
    const planTotal = parseFloat(formData.planSamplingTime);
    const requestedTotal = Number.isFinite(requestedRaw) && requestedRaw > 0
      ? requestedRaw
      : (Number.isFinite(planTotal) && planTotal > 0 ? planTotal : DEFAULT_MEASURE_TOTAL_MINUTES);
    // 측정점을 옮긴 직후에는 촘촘히, 그 뒤는 띄엄띄엄 (기록부 종류에 따라 규칙이 다르다)
    const schedule = buildTimedRowSchedule(pointCount, requestedTotal, TIMED_ROWS_BY_SHEET[selectedSheet] || TIMED_ROWS_DEFAULT);
    return {
      pointCount,
      requestedTotal,
      measureRows: schedule.rows.length,
      adjustedTotal: schedule.total,
      perPointMinutes: schedule.perPoint,
      rowsPerPoint: schedule.rowsPerPoint,
      schedule: schedule.rows,
      denseInterval: schedule.denseInterval,
      denseCount: schedule.denseCount,
      // 화면에 보여 줄 한 줄 설명
      summary: schedule.rowsPerPoint === 1
        ? `측정점마다 한 번씩 · ${pointCount}지점 (채취 시간 없음)`
        : `지점을 옮긴 뒤 ${schedule.denseCount}줄은 ${schedule.denseInterval}분마다, 그 뒤는 띄엄띄엄 · ${pointCount}지점 × 지점당 ${schedule.rowsPerPoint}줄(${schedule.perPoint}분) = 총 ${schedule.total}분`,
    };
  };

  const applySamplingPointsToTable = ({ silent = false } = {}) => {
    const spData = getSamplingPoints();
    if (!spData) {
      if (!silent) alert('1번 섹션에서 총 측정 깊이와 플랜지 길이를 입력해 굴뚝 내경이 계산되어야 측정점 표를 만들 수 있습니다.');
      return;
    }
    const plan = getTableGenerationPlan();
    if (!plan) return;
    const { pointCount, requestedTotal, measureRows, adjustedTotal, schedule, perPointMinutes, summary } = plan;
    setFormData(prev => {
      const newPoints = Array.from({ length: pointCount }, (_, i) => prev.points[i] || { id: i + 1, tp: '', sp: '', dp: '', ts: '' });
      return { ...prev, points: newPoints, gasMeters: createGasMeterRowsBySchedule(schedule, newPoints.map(pointLabelOf)) };
    });
    if (silent) return;
    const adjusted = adjustedTotal !== requestedTotal ? `\n${requestedTotal}분을 지점마다 같은 시간(${perPointMinutes}분)이 되게 ${adjustedTotal}분으로 조정했습니다.` : '';
    alert(`${summary}\n시작행 포함 ${measureRows + 1}행을 만들었습니다.${adjusted}`);
  };

  const getGasComposition = () => {
    const getAnalyzerAvg = (field) => {
      const values = formData.gasAnalyzer
        .map((item) => parseFloat(item[field]))
        .filter((v) => Number.isFinite(v));
      if (values.length === 0) return 0;
      return values.reduce((acc, cur) => acc + cur, 0) / values.length;
    };

    const o2 = getAnalyzerAvg('o2');
    const co2 = getAnalyzerAvg('co2');
    const co = getAnalyzerAvg('co');
    const sox = getAnalyzerAvg('sox');
    const nox = getAnalyzerAvg('nox');
    
    // CO는 ppm으로 적으므로 vol% = ppm ÷ 10000, 분자량은 28 (추출하는 엑셀의 노즐산정!C28·D28과 같다.
    // 회사 양식 원본은 ÷1000과 분자량 38로 잘못 들어 있어 추출할 때 고쳐 쓰는데, 화면 계산만 옛 값을 따르고 있었다)
    const coPercent = co / 10000;
    const n2 = 100 - co2 - o2 - coPercent;

    const M_O2 = 32, M_CO2 = 44, M_CO = 28, M_N2 = 28;
    const sumMx = (M_O2 * o2) + (M_CO2 * co2) + (M_CO * coPercent) + (M_N2 * n2);

    const Md = sumMx / 100;
    const Xw = getRawPreMoisture();
    const Ms = Md * ((100 - Xw) / 100) + 18 * (Xw / 100);

    const r0 = (1 / (22.4 * 100)) * ( sumMx * ((100 - Xw) / 100) + 18 * Xw );

    return { o2, co2, co, sox, nox, n2, Md, Ms, Xw, r0 };
  };

  // 방법별 사전 수분량(%) 계산. ready=false면 입력이 부족함
  const getMoistureByMethod = (methodId, data = formData) => {
    const num = (v) => { const n = parseFloat(v); return Number.isFinite(n) ? n : NaN; };
    const Pa = num(data.atmPressure);
    if (methodId === 'auto') {
      const vals = (data.moistureValues || []).map(num).filter(Number.isFinite);
      if (vals.length === 0) return { ready: false, value: NaN, detail: '5회 측정값을 입력하세요' };
      const value = vals.reduce((a, b) => a + b, 0) / vals.length;
      return { ready: true, value, detail: `${vals.length}회 평균` };
    }
    const impMethod = MOISTURE_METHODS.find((m) => m.id === methodId);
    if (isImpingerMoistureMethod(impMethod)) {
      const pre = data.preImpinger || createEmptyPreImpinger();
      const vlc = (pre.impingers || []).slice(0, impMethod.stages).reduce((sum, imp) => {
        const a = num(imp?.initial), b = num(imp?.final);
        return Number.isFinite(a) && Number.isFinite(b) ? sum + (b - a) : sum;
      }, 0);
      const vm = num(pre.meterEnd) - num(pre.meterStart);
      const yd = getPreMoistureYd(impMethod, data);
      const pv = getPreMoisturePv(impMethod, data);
      const tm = num(pre.meterTemp);
      // 측정공에서 기압(E28), 비어 있으면 대기압
      const holeP = Number.isFinite(num(pre.pressure)) ? num(pre.pressure) : Pa;
      const orifice = Number.isFinite(num(pre.orifice)) ? num(pre.orifice) : 0;
      if (!(vlc > 0) || !(vm > 0) || !Number.isFinite(tm) || !Number.isFinite(holeP)) {
        return { ready: false, value: NaN, detail: '측정전·후 무게, 가스미터 측정전·후, 가스미터온도, 기압이 필요합니다' };
      }
      // 엑셀 수분량!H28 = 22.4/18*E24/(C28*(273/(273+D28))*((E28+G28)/760)+22.4/18*E24)*100, C28=(B28-A28)*Yd, G28=F28/13.6
      const vw = (22.4 / 18) * vlc;
      // 건식 가스미터: (Pa+Pm)/760, 습식 가스미터: (Pa+Pm−Pv)/760 (ES 01114.c 식 9·10)
      const vmStd = vm * yd * (273 / (273 + tm)) * ((holeP + orifice / 13.6 - pv) / 760);
      const value = (vw / (vmStd + vw)) * 100;
      return { ready: Number.isFinite(value), value, detail: `흡습 수분 ${vlc.toFixed(2)} g · 흡입 ${vm.toFixed(2)} L` };
    }
    return { ready: false, value: NaN, detail: '' };
  };
  const activeMoistureMethod = MOISTURE_METHODS.find((m) => m.id === formData.moistureMethod) || MOISTURE_METHODS.find((m) => m.id === 'auto');

  const getRawPreMoisture = () => {
    const result = getMoistureByMethod(activeMoistureMethod.id);
    return result.ready ? result.value : 0;
  };

  const getRawAvgTp = () => {
    const validTps = formData.points.map(p => parseFloat(p.tp)).filter(v => !isNaN(v));
    return validTps.length === 0 ? 0 : validTps.reduce((a, b) => a + b, 0) / validTps.length;
  };

  const getRawAvgSp = () => {
    const validSps = formData.points.map(p => parseFloat(p.sp)).filter(v => !isNaN(v));
    return validSps.length === 0 ? 0 : validSps.reduce((a, b) => a + b, 0) / validSps.length;
  };

  const getRawAvgDp = () => {
    const validDps = formData.points.map(p => parseFloat(p.dp)).filter(v => !isNaN(v));
    return validDps.length === 0 ? 0 : validDps.reduce((a, b) => a + b, 0) / validDps.length;
  };

  const getRawAvgTs = () => {
    const validTs = formData.points.map(p => parseFloat(p.ts)).filter(v => !isNaN(v));
    return validTs.length === 0 ? 0 : validTs.reduce((a, b) => a + b, 0) / validTs.length;
  };

  const getRawStackPressure = () => {
    const Pa = parseFloat(formData.atmPressure);
    const validSps = formData.points.map(p => parseFloat(p.sp)).filter(v => !isNaN(v));
    const avgPs = validSps.length === 0 ? 0 : validSps.reduce((a, b) => a + b, 0) / validSps.length;
    return !isNaN(Pa) ? Pa + (avgPs / 13.6) : NaN;
  };

  // 본 측정(시료채취) 중의 배출가스 정압 = 대기압 + 기록표 줄별 정압의 평균 ÷ 13.6  (엑셀 기록지 '배출가스정압' 칸과 같다)
  //  - 줄에 정압을 적지 않았으면 그 줄은 예비조사(측정점) 평균 정압으로 본다 (엑셀 보조 칸 P열과 같은 규칙)
  //  - 등속흡입계수·배출가스 밀도·유속·유량처럼 본 측정 결과를 내는 식은 이 정압(사후 정압)을 쓴다
  //  - 유량 기록부와 기록표가 비어 있을 때는 예비조사 평균 정압 그대로다
  const getRawSamplingStackPressure = () => {
    const pre = getRawStackPressure();
    if (isFlowRecordSheet) return pre;
    const Pa = parseFloat(formData.atmPressure);
    const rows = getMeterRowsWithVolume().filter((row) => row !== formData.gasMeters[0]);
    if (isNaN(Pa) || rows.length === 0) return pre;
    const preSps = formData.points.map((p) => parseFloat(p.sp)).filter((v) => !isNaN(v));
    const preAvg = preSps.length === 0 ? NaN : preSps.reduce((a, b) => a + b, 0) / preSps.length;
    const values = rows.map((row) => { const v = parseFloat(row.sp); return Number.isFinite(v) ? v : preAvg; }).filter((v) => Number.isFinite(v));
    if (values.length === 0) return pre;
    return Pa + (values.reduce((a, b) => a + b, 0) / values.length) / 13.6;
  };

  const getRawGasVelocity = (cpOverride = null) => {
    const avgTs = getRawAvgTs(), P = getRawStackPressure();
    const C = Number.isFinite(cpOverride) && cpOverride > 0 ? cpOverride : (parseFloat(formData.pitotFactor) || 0.84);
    const dpAvg = getRawAvgDp();
    if (dpAvg === 0 || isNaN(avgTs) || isNaN(P)) return 0;
    
    const gasComp = getGasComposition();
    if (isNaN(gasComp.r0) || gasComp.r0 === 0) return 0;
    
    const r = gasComp.r0 * (273 / (273 + avgTs)) * (P / 760);
    if (!Number.isFinite(r) || r <= 0) return 0;
    
    // 엑셀 수식: =D9*(2*9.81*J15/K15)^0.5
    // 각 점을 따로 계산하지 않고, '평균 동압(dpAvg)'을 식에 한 번에 넣어서 엑셀과 완전히 똑같이 계산합니다.
    return C * Math.pow((2 * 9.81 * dpAvg) / r, 0.5);
  };


  const isActiveMeterRow = (row, idx) => (
    idx === 0 || String(row?.pointNum || '').trim() !== ''
  );

  const getActiveMeterRows = () => (
    formData.gasMeters.filter((row, idx) => isActiveMeterRow(row, idx))
  );

  const getActiveMeterRowsUntil = (endIdx) => (
    formData.gasMeters
      .slice(0, endIdx + 1)
      .filter((row, idx) => isActiveMeterRow(row, idx))
  );

  // 엑셀 양식과 같이 등속·수분량·평균 계산은 시작행(0분, 17행)을 빼고 18행부터 평균
  const getSamplingRowsUntil = (endIdx) => getActiveMeterRowsUntil(endIdx).slice(1);

  const getRawOrificePressureFromRow = (row) => {
    const kVal = parseFloat(formData.kFactor);
    const dpVal = parseFloat(row?.dp);
    // 중간값은 반올림하지 않는다: 엑셀 기록지 F열 = K×동압 그대로 (최종값만 공정시험기준 자리수로 맞춤)
    if (Number.isFinite(kVal) && Number.isFinite(dpVal)) return kVal * dpVal;
    const manualPressure = parseFloat(row?.pressure);
    return Number.isFinite(manualPressure) ? manualPressure : NaN;
  };

  const getRawCorrectedDensityFromAvgTs = (avgTs) => {
    const gasComp = getGasComposition();
    const Ps = getRawSamplingStackPressure();
    if (!Number.isFinite(avgTs) || !Number.isFinite(Ps) || Ps <= 0 || !Number.isFinite(gasComp.r0) || gasComp.r0 <= 0) return NaN;
    const density = gasComp.r0 * (273 / (273 + avgTs)) * (Ps / 760);
    return Number.isFinite(density) && density > 0 ? density : NaN;
  };

  const getRawCorrectedDensityFromRows = (rows) => {
    const tsValues = rows.map((row) => parseFloat(row?.stackTemp)).filter((v) => Number.isFinite(v));
    if (tsValues.length === 0) return NaN;
    const avgTs = tsValues.reduce((a, b) => a + b, 0) / tsValues.length;
    return getRawCorrectedDensityFromAvgTs(avgTs);
  };

  const getRawAvgCorrectedDensityFromMeterRows = () => {
    // 적산유량계 기록표에서 마지막 유효행의 누적 보정밀도(N행 방식) 사용
    // = r0 * 273/(273+AVERAGE(Ts_start:Ts_last)) * (Ps/760)
    // 엑셀 계산식!K24: 평균 배출가스 온도 D28(18행부터)
    const meterRows = getMeterRowsWithVolume().filter((row) => row !== formData.gasMeters[0]);
    if (meterRows.length === 0) return NaN;
    return getRawCorrectedDensityFromRows(meterRows);
  };

  const getRawGasVelocityFactorsFromMeterRows = (cpOverride = null) => {
    // 엑셀 계산식!G35: 평균 동압 E28·평균 온도 D28 모두 18행부터 (시작행 제외)
    const meterRows = getMeterRowsWithVolume().filter((row) => row !== formData.gasMeters[0]);
    const dpValues = meterRows
      .map((row) => parseFloat(row.dp))
      .filter((v) => Number.isFinite(v) && v >= 0);
    const tsValues = meterRows
      .map((row) => parseFloat(row.stackTemp))
      .filter((v) => Number.isFinite(v));

    if (dpValues.length === 0 || tsValues.length === 0) return null;

    const avgDp = dpValues.reduce((a, b) => a + b, 0) / dpValues.length;
    const avgTs = tsValues.reduce((a, b) => a + b, 0) / tsValues.length;
    const C = Number.isFinite(cpOverride) && cpOverride > 0 ? cpOverride : (parseFloat(formData.pitotFactor) || 0.84);
    const gasComp = getGasComposition();

    if (!Number.isFinite(avgDp) || avgDp <= 0 || !Number.isFinite(avgTs) || !Number.isFinite(C) || C <= 0) return null;
    if (!Number.isFinite(gasComp.r0) || gasComp.r0 <= 0) return null;

    // Vs = Cp * sqrt((2*9.81*평균동압) / (평균 보정밀도))
    const r = getRawAvgCorrectedDensityFromMeterRows();
    if (!Number.isFinite(r) || r <= 0) return null;

    const velocity = C * Math.pow((2 * 9.81 * avgDp) / r, 0.5);
    if (!Number.isFinite(velocity) || velocity <= 0) return null;
    return { velocity, avgDp, avgTs, C, r0: gasComp.r0, r, avgDensity: r };
  };

  const getRawGasVelocityFromMeterRows = (cpOverride = null) => {
    const factors = getRawGasVelocityFactorsFromMeterRows(cpOverride);
    return factors ? factors.velocity : NaN;
  };


  const getRawGasMeterVolDiff = () => {
    const initial = parseFloat(formData.gasMeters[0]?.volume);
    if (!Number.isFinite(initial)) return 0;

    const activeSamplingRows = formData.gasMeters.filter((row, idx) => idx > 0 && String(row?.pointNum || '').trim() !== '');
    const lastValidRow = [...activeSamplingRows].reverse().find((row) => {
      const volume = parseFloat(row?.volume);
      return Number.isFinite(volume);
    });
    if (!lastValidRow) return 0;

    const final = parseFloat(lastValidRow.volume);
    if (Number.isFinite(final) && final > initial) return final - initial;
    return 0;
  };

  const getRawAvgTm = () => {
    // 엑셀 H28 = AVERAGE(H18:I27): 시작행(0분)은 평균에서 제외
    const validTemps = getActiveMeterRows().slice(1).flatMap(g => {
      const inT = parseFloat(g.tmIn);
      const outT = parseFloat(g.tmOut);
      const values = [];
      if (Number.isFinite(inT)) values.push(inT);
      if (Number.isFinite(outT)) values.push(outT);
      return values;
    });
    return validTemps.length === 0 ? NaN : validTemps.reduce((a, b) => a + b, 0) / validTemps.length;
  };

  const getRawAvgSamplingTs = () => {
    const validTemps = getMeterRowsWithVolume().filter((row) => row !== formData.gasMeters[0]).map(g => parseFloat(g.stackTemp)).filter(v => Number.isFinite(v));
    return validTemps.length === 0 ? NaN : validTemps.reduce((a, b) => a + b, 0) / validTemps.length;
  };

  const getRawAvgOrifice = () => {
    // 엑셀 F28 = AVERAGE(F18:F27): 시작행(0분)은 평균에서 제외
    const validPressures = getActiveMeterRows().slice(1).map(g => getRawOrificePressureFromRow(g)).filter(v => Number.isFinite(v));
    return validPressures.length === 0 ? NaN : validPressures.reduce((a, b) => a + b, 0) / validPressures.length;
  };

  const getTraverseMeterTempAvg = () => {
    const values = [parseFloat(formData.traverseTmIn), parseFloat(formData.traverseTmOut)].filter(v => Number.isFinite(v));
    if (values.length === 0) return NaN;
    return values.reduce((acc, cur) => acc + cur, 0) / values.length;
  };

  const getRawTotalMoistureWeight = () => {
    let total = 0;
    formData.impingers.forEach(imp => {
      const init = parseFloat(imp.initial), fin = parseFloat(imp.final);
      if (!isNaN(init) && !isNaN(fin)) total += (fin - init);
    });
    return total;
  };

  // 유량측정기록부는 적산유량계가 없으므로 동압(Δp)이 입력된 행을 "측정 행"으로 본다
  const isFlowRecordSheet = selectedSheet === 'flow';
  const isMeterRowValid = (row) => (isFlowRecordSheet
    ? Number.isFinite(parseFloat(row?.dp))
    : Number.isFinite(parseFloat(row?.volume)));

  const getMeterRowsUntilLastVolume = () => {
    let lastValidIdx = -1;
    formData.gasMeters.forEach((row, idx) => {
      if (isMeterRowValid(row)) lastValidIdx = idx;
    });
    if (lastValidIdx < 0) return [];
    return formData.gasMeters.slice(0, lastValidIdx + 1);
  };

  const getMeterRowsWithVolume = () => (
    getMeterRowsUntilLastVolume().filter((row) => isMeterRowValid(row))
  );

  const getRawPostMoistureFactors = () => {
    // 엑셀 수분량!I44 계산 경로와 동일:
    // Xw = (22.4/18*F38) / (D44*(273/(273+E44))*((F44+H44)/760) + 22.4/18*F38) * 100
    const Wm = getRawTotalMoistureWeight(); // F38
    const meterRows = getMeterRowsUntilLastVolume();
    if (meterRows.length === 0) return null;

    const startVolume = parseFloat(meterRows[0]?.volume); // B44
    const endVolume = Math.max(...meterRows
      .map((row) => parseFloat(row?.volume))
      .filter((v) => Number.isFinite(v))); // C44(MAX)
    if (!Number.isFinite(startVolume) || !Number.isFinite(endVolume) || endVolume <= startVolume) return null;

    const deltaVmL = endVolume - startVolume;
    const yd = parseFloat(formData.gasMeterFactor) || 1.0;
    const pa = parseFloat(formData.atmPressure);
    if (!Number.isFinite(yd) || yd <= 0 || !Number.isFinite(pa)) return null;

    const samplingRows = meterRows.slice(1); // 엑셀 H28/F28: 18행부터
    const tmValues = samplingRows.flatMap((row) => {
      const inT = parseFloat(row.tmIn);
      const outT = parseFloat(row.tmOut);
      const values = [];
      if (Number.isFinite(inT)) values.push(inT);
      if (Number.isFinite(outT)) values.push(outT);
      return values;
    });
    if (tmValues.length === 0) return null;
    const tmAvg = tmValues.reduce((a, b) => a + b, 0) / tmValues.length; // E44

    const pmValues = samplingRows
      .map((row) => getRawOrificePressureFromRow(row))
      .filter((v) => Number.isFinite(v));
    if (pmValues.length === 0) return null;
    const pmAvg = pmValues.reduce((a, b) => a + b, 0) / pmValues.length; // G44

    const pmAbsTerm = pa + (pmAvg / 13.6); // F44 + H44
    if (!Number.isFinite(pmAbsTerm) || pmAbsTerm <= 0) return null;

    const vmStdL = deltaVmL * yd * (273 / (273 + tmAvg)) * (pmAbsTerm / 760);
    const vwStdL = Wm * (22.4 / 18);
    if (!Number.isFinite(vmStdL) || vmStdL <= 0) return null;

    let Xw = NaN;
    const denominator = vmStdL + vwStdL;
    if (Wm > 0 && Number.isFinite(vwStdL) && denominator > 0) {
      const rawXw = (vwStdL / denominator) * 100;
      if (Number.isFinite(rawXw) && rawXw >= 0) Xw = rawXw;
    }

    return { Xw, vmStdL, vwStdL, deltaVmL, tmAvg, pmAvg, pa, yd, Wm };
  };

  const getRawPostMoisture = () => {
    const factors = getRawPostMoistureFactors();
    return factors && Number.isFinite(factors.Xw) ? factors.Xw : 0;
  };

  const getRawVmStd = () => {
    const factors = getRawPostMoistureFactors();
    // 먼지농도·표시용 표준 건조가스량: 가스미터 지시값 × 보정계수 Yd(실제 부피)를 표준상태로 환산한 값.
    // 회사 양식(기록지 채취량 = 지시값 차 × Yd)과 같다
    return factors ? factors.vmStdL : 0;
  };

  const getRawDustWeightDiff = () => {
    const initial = parseFloat(formData.filterInitial), final = parseFloat(formData.filterFinal);
    if (!isNaN(initial) && !isNaN(final)) return final - initial;
    return 0;
  };

  // -------------------------------------------------------------
  // 화면 표기(UI 표시) 전용 함수 모음
  // -------------------------------------------------------------
  const calcAvgTp = () => getRawAvgTp();
  const calcAvgSp = () => getRawAvgSp();
  const calcAvgDp = () => getRawAvgDp(); 
  const calcAvgTs = () => getRawAvgTs();
  const calcMoisture = () => getRawPreMoisture().toFixed(2);
  const calcPostMoisture = () => getRawPostMoisture().toFixed(2);
  const calcGasVelocity = () => { const v = getRawGasVelocity(); return v === 0 ? '0.00' : v.toFixed(2); };
  // 유속이 0으로 나올 때 어떤 입력이 빠졌는지 안내
  const calcFinalGasVelocity = () => {
    // 유량측정기록부: 4번 섹션 측정점(동압·온도) 기준 유속
    const v = isFlowRecordSheet ? getRawGasVelocity() : getRawGasVelocityFromMeterRows();
    if (!Number.isFinite(v) || v <= 0) return '-';
    return v.toFixed(2);
  };
  // 측정점별 유속(m/s): v_i = Cp × √(2g·Δp_i / r_i), r_i = r0 × 273/(273+Ts_i) × (Pa + Ps_i/13.6)/760
  const getRawPointGasVelocity = (point) => {
    const dp = parseFloat(point?.dp);
    const ts = parseFloat(point?.ts);
    const Pa = parseFloat(formData.atmPressure);
    const sp = parseFloat(point?.sp);
    const C = parseFloat(formData.pitotFactor) || 0.84;
    const gasComp = getGasComposition();
    if (!Number.isFinite(dp) || dp <= 0 || !Number.isFinite(ts) || !Number.isFinite(Pa)) return NaN;
    if (!Number.isFinite(gasComp.r0) || gasComp.r0 <= 0) return NaN;
    const absP = Pa + (Number.isFinite(sp) ? sp / 13.6 : 0);
    const r = gasComp.r0 * (273 / (273 + ts)) * (absP / 760);
    if (!Number.isFinite(r) || r <= 0) return NaN;
    return C * Math.sqrt((2 * 9.81 * dp) / r);
  };
  const getStackAreaM2 = () => {
    return calcStackArea(formData);
  };
  // 측정점별 실측 유량(㎥/min) = v_i × A × 60
  const getRawPointFlowRate = (point) => {
    const v = getRawPointGasVelocity(point);
    const A = getStackAreaM2();
    return Number.isFinite(v) && Number.isFinite(A) ? v * A * 60 : NaN;
  };
  const fmtOrDash = (v, digits = 2) => (Number.isFinite(v) ? v.toFixed(digits) : '-');
  const calcGasMeterVolDiff = () => { const v = getRawGasMeterVolDiff(); return v > 0 ? v.toFixed(2) : 0; };
  const getRawGasMeterVolDiffYd = () => {
    const vm = getRawGasMeterVolDiff();
    const y = parseFloat(formData.gasMeterFactor);
    if (!Number.isFinite(vm) || vm <= 0) return 0;
    if (!Number.isFinite(y) || y <= 0) return vm;
    return vm * y;
  };
  const calcGasMeterVolDiffYdL = () => {
    const v = getRawGasMeterVolDiffYd();
    return v > 0 ? v.toFixed(2) : '-';
  };
  const calcGasMeterVolDiffM3 = () => {
    const v = getRawGasMeterVolDiffYd();
    return v > 0 ? (v / 1000).toFixed(3) : '-';
  };
  const calcAvgTm = () => { const v = getRawAvgTm(); return isNaN(v) ? '-' : v.toFixed(2); };
  const calcAvgOrifice = () => { const v = getRawAvgOrifice(); return isNaN(v) ? '-' : v.toFixed(2); };
  const calcTotalMoistureWeight = () => getRawTotalMoistureWeight();
  const getVmStd = () => {
    const v = getRawVmStd();
    return v > 0 ? (v / 1000).toFixed(3) : '0.000';
  };
  const calcVmStdSL = () => {
    const v = getRawVmStd();
    return v > 0 ? v.toFixed(2) : '-';
  };
  // 표준 채취량(SL, 표준상태로 환산한 건조가스량)이 목표 채취량에 닿았는지. 계산할 값이 아직 없으면 null
  const getTargetVolumeStatus = () => {
    if (isFlowSheet) return null;
    const target = parseFloat(formData.targetVolume) || getDefaultTargetVolume(selectedSheet);
    const std = getRawVmStd();
    if (!(target > 0) || !(std > 0)) return null;
    const short = Math.max(0, target - std);
    return { target, std, reached: std >= target, short, text: std >= target
      ? `표준 채취량 ${std.toFixed(1)} SL — 목표 ${target} SL을 채웠습니다`
      : `표준 채취량 ${std.toFixed(1)} SL — 목표 ${target} SL까지 ${short.toFixed(1)} SL 부족합니다` };
  };
  const calcVmStdSm3 = () => {
    const v = getRawVmStd();
    return v > 0 ? (v / 1000).toFixed(3) : '-';
  };
  const calcDustWeightDiff = () => { const v = getRawDustWeightDiff(); return v.toFixed(4); };

  const hasMeasuredO2 = () => (formData.gasAnalyzer || []).some((item) => Number.isFinite(parseFloat(item?.o2)));
  const calcO2CorrectionFactor = () => {
    const o2_ref = parseFloat(formData.standardO2);
    const gasComp = getGasComposition();
    // 실측 산소농도는 연소가스 시트 평균 칸(AVERAGE, 반올림하지 않음)과 같은 값으로 환산한다. 자리수는 표시 형식(0.00)으로만 맞춘다
    const o2_act = gasComp.o2;
    if (isNaN(o2_ref)) return 1.0;
    // 표준산소농도는 있는데 실측 O2가 없으면 0%로 보정하지 않고 계산 불가로 둔다
    if (!hasMeasuredO2() || isNaN(o2_act) || o2_act >= 21) return NaN;
    return (21 - o2_ref) / (21 - o2_act);
  };

  const getSamplingMinutes = () => {
    // 유량은 시료를 채취하지 않으므로 채취 시간(분)이 없다
    if (isFlowRecordSheet) return 0;
    // 엑셀 B28 = MAX(B17:B27): 누적 시간의 최댓값. 미리 채워진 계획 행은 빼고 실제 측정한 행까지만 본다
    const lastMeasured = getLastMeasuredMeterIdx(formData.gasMeters);
    const times = formData.gasMeters
      .filter((meter, idx) => idx > 0 && idx <= lastMeasured && String(meter?.pointNum || '').trim() !== '')
      .map((meter) => parseFloat(meter.time))
      .filter((v) => Number.isFinite(v) && v > 0);

    if (times.length === 0) return 0;
    return Math.max(...toCumulativeMinutes(times));
  };

  const getRawGasFlowFactors = () => {
    // 표준가스 유량:
    // 정압은 본 측정 중 기록표의 평균 정압(없으면 측정점 평균 정압),
    // 유속은 적산유량계 기록표 평균 동압으로 구한 값 사용
    // 건조 유량의 수분량(Xw)은 사후 수분량(임핀저 무게법) 기준
    const pointSp = formData.points.map((p) => parseFloat(p.sp)).filter((v) => Number.isFinite(v));
    const flowRows = getMeterRowsUntilLastVolume();
    const Ts = isFlowRecordSheet ? getRawAvgTs() : getRawAvgSamplingTs();
    const Vs = isFlowRecordSheet ? getRawGasVelocity() : getRawGasVelocityFromMeterRows();
    const Pa = parseFloat(formData.atmPressure);
    const D = parseFloat(formData.stackDiameter);

    if (!Number.isFinite(Ts) || !Number.isFinite(Vs) || Vs <= 0 || pointSp.length === 0 || !Number.isFinite(Pa) || !Number.isFinite(D) || D <= 0) {
      return null;
    }

    const spAvg = pointSp.reduce((a, b) => a + b, 0) / pointSp.length;
    // 본 측정 결과(유량)는 본 측정 중 정압(사후 정압)을 쓴다. 기록표에 정압이 없으면 예비조사 평균 정압과 같다
    const samplingAbs = getRawSamplingStackPressure();
    const absPressure = Number.isFinite(samplingAbs) ? samplingAbs : Pa + spAvg / 13.6;
    const Ps = absPressure - Pa;

    if (!Number.isFinite(absPressure) || absPressure <= 0) return null;

    // 중간 계산은 반올림 없이 원시값 사용 (엑셀과 동일한 계산 경로)
    const A = calcStackArea(formData);
    if (!Number.isFinite(A)) return null;
    // 유량측정기록부는 임핀저 무게법이 없으므로 자동측정기 수분량(사전)을 사용
    const postFactors = isFlowRecordSheet ? null : getRawPostMoistureFactors();
    const postMoisture = isFlowRecordSheet
      ? getRawPreMoisture()
      : (postFactors && Number.isFinite(postFactors.Xw) ? postFactors.Xw : NaN);
    const moistureRatio = Math.min(1, Math.max(0, (Number.isFinite(postMoisture) ? postMoisture : 0) / 100));
    const tempTerm = 273 / (273 + Ts);
    const pressureTerm = absPressure / 760;
    const moistureTerm = 1 - moistureRatio;

    if (!Number.isFinite(tempTerm) || !Number.isFinite(pressureTerm) || !Number.isFinite(moistureTerm)) return null;

    return {
      Vs,
      A,
      Ts,
      Pa,
      Ps,
      XwPercent: postMoisture,
      flowRowCount: flowRows.length,
      moistureRatio,
      tempTerm,
      pressureTerm,
      moistureTerm,
      constant3600: 3600,
    };
  };

  const calcGasFlowRates = () => {
    const factors = getRawGasFlowFactors();
    if (!factors) return { dry: '-', wet: '-', dryRaw: NaN, wetRaw: NaN, factors: null };

    // Qn(건조) = v * A * 273/(273+Ts) * (Pa+Ps)/760 * (1 - Xw/100) * 3600
    const Q_wet = factors.Vs * factors.A * factors.tempTerm * factors.pressureTerm * factors.constant3600;
    // 사후 수분량(임핀저 무게)이 없으면 건조유량은 계산하지 않는다 (습식=건조로 보이지 않게)
    const Q_dry = Number.isFinite(factors.XwPercent) ? Q_wet * factors.moistureTerm : NaN;

    return {
      wet: formatFlowDisplay(Q_wet),
      dry: formatFlowDisplay(Q_dry),
      wetRaw: Q_wet,
      dryRaw: Q_dry,
      factors: {
        ...factors,
        Q_wet,
        Q_dry,
      },
    };
  };

  // 공정시험기준 식 3으로 계산한 노즐 직경(mm)과 가장 가까운 보유 노즐
  const getEq3Nozzle = () => {
    const gasComp = getGasComposition();
    // 채취 시간: 측정표의 '총 채취시간'에 적은 값이 먼저, 없으면 고른 노즐의 예상 시간, 그것도 없으면 60분
    const minutes = parseFloat(tableTotalMinutes) > 0 ? parseFloat(tableTotalMinutes) : (parseFloat(formData.planSamplingTime) > 0 ? parseFloat(formData.planSamplingTime) : DEFAULT_MEASURE_TOTAL_MINUTES);
    const targetSL = parseFloat(formData.targetVolume) || getDefaultTargetVolume(selectedSheet);
    const dn = calcEq3NozzleDiameter({
      targetSL, minutes, tm: getTraverseMeterTempAvg(), pa: parseFloat(formData.atmPressure), dHAt: parseFloat(formData.deltaHAt),
      cp: parseFloat(formData.pitotFactor) || 0.84, xw: gasComp.Xw, mw: gasComp.Ms, ts: getRawAvgTs(), pg: getRawStackPressure(), dp: getRawAvgDp(),
    });
    if (!Number.isFinite(dn)) return null;
    const nozzles = getConfiguredNozzles().filter((n) => Number.isFinite(parseFloat(n.d)));
    const nearest = nozzles.length ? nozzles.reduce((best, n) => (Math.abs(parseFloat(n.d) - dn) < Math.abs(parseFloat(best.d) - dn) ? n : best)) : null;
    return { dn, minutes, targetSL, nearest };
  };

  const generateRecommendation = (mode) => {
    const Vs = getRawGasVelocity(), dpAvg = getRawAvgDp();
    const targetVol = parseFloat(formData.targetVolume) || getDefaultTargetVolume(selectedSheet);
    const configuredNozzles = getConfiguredNozzles();
    if (configuredNozzles.length === 0) return null;

    // 엑셀 수식의 AVERAGE(F15:G16)과 동일하게, 입력된 입/출구 Tm만 평균
    const Tm = getTraverseMeterTempAvg();

    const Ts = getRawAvgTs();
    const Pm = parseFloat(formData.atmPressure); 
    if (!Number.isFinite(Tm) || !Number.isFinite(Ts) || !Number.isFinite(Pm) || Pm <= 0) return null;
    
    const validSps = formData.points.map(p => parseFloat(p.sp)).filter(v => !isNaN(v));
    const avgSp = validSps.length === 0 ? 0 : validSps.reduce((a, b) => a + b, 0) / validSps.length;
    const Ps_ratio = (Pm + avgSp / 13.6) / Pm; 

    const gasComp = getGasComposition();
    const Md = gasComp.Md, Ms = gasComp.Ms, Xw = gasComp.Xw;
    if (!Number.isFinite(Md) || !Number.isFinite(Ms) || Ms === 0 || !Number.isFinite(Xw)) return null;

    const Cp = parseFloat(formData.pitotFactor) || 0.84;
    const Yd = parseFloat(formData.gasMeterFactor) || 1.0;
    const dHAt = parseFloat(formData.deltaHAt);

    const dhLimit = getDhTargets();
    let bestNozzle = null, maxDH = 0, closestDiffStandard = Infinity, closestDiffStable = Infinity;

    for (let n of configuredNozzles) {
        const Dn = n.d;
        const tempK = orificeKfConstant(methodRev) * Math.pow(Dn, 4) * dHAt * Math.pow(Cp, 2) * Math.pow(1 - Xw / 100, 2) * (Md / Ms) * ((Tm + 273) / (Ts + 273)) * Ps_ratio;
        const expectedDHRaw = tempK * dpAvg;
        if (!Number.isFinite(expectedDHRaw)) continue;

        if (expectedDHRaw <= dhLimit.max) {
            if (mode === 'fast') {
                if (expectedDHRaw > maxDH) { maxDH = expectedDHRaw; bestNozzle = n; }
            } else if (mode === 'standard') {
                const diff = Math.abs(expectedDHRaw - dhLimit.standard);
                if (diff < closestDiffStandard) { closestDiffStandard = diff; bestNozzle = n; }
            } else if (mode === 'stable') {
                const diff = Math.abs(expectedDHRaw - dhLimit.stable);
                if (diff < closestDiffStable) { closestDiffStable = diff; bestNozzle = n; }
            }
        }
    }

    if (!bestNozzle) bestNozzle = configuredNozzles[0];

    const Dn_best = bestNozzle.d;
    const An = Math.PI * Math.pow(Dn_best / 2000, 2);
    const Ps_abs = Pm + avgSp / 13.6;
    // 표준 채취 유량(SL/min) = 노즐 단면적 × 유속 × (1 − 수분) × 273/(273+Ts) × 굴뚝 절대압/760 × Yd
    const Q_sl = Vs * An * 60 * 1000 * (1 - Xw / 100) * (273 / (Ts + 273)) * (Ps_abs / 760) * Yd;
    
    let fastestTime = Math.ceil(targetVol / Q_sl);
    if (fastestTime <= 0 || !isFinite(fastestTime)) fastestTime = DEFAULT_MEASURE_TOTAL_MINUTES;

    const K = orificeKfConstant(methodRev) * Math.pow(Dn_best, 4) * dHAt * Math.pow(Cp, 2) * Math.pow(1 - Xw / 100, 2) * (Md / Ms) * ((Tm + 273) / (Ts + 273)) * Ps_ratio;

    return { bestNozzleNum: bestNozzle.num, finalDn: Dn_best.toFixed(2), fastestTime, calculatedK: K, expectedDH: calcExpectedOrificeDH(K, dpAvg) };
  };

  const handleCalculateOptions = () => {
    const Vs = getRawGasVelocity(), Ts = getRawAvgTs(), Ps = getRawStackPressure(), dpAvg = getRawAvgDp();
    const Y = parseFloat(formData.gasMeterFactor), dHAt = parseFloat(formData.deltaHAt);
    const configuredNozzles = getConfiguredNozzles();
    const traverseTm = getTraverseMeterTempAvg();

    if (isNaN(Y) || Y <= 0 || isNaN(dHAt) || dHAt <= 0) { alert('교정 성적서의 보정계수(Yd)와 오리피스 계수(ΔH@)를 먼저 입력해주세요.'); return; }
    if (!Number.isFinite(traverseTm)) { alert('K-Factor 계산에는 미터온도(Tm) 입구/출구 값이 필요합니다.'); return; }
    if (Vs === 0 || isNaN(Vs) || isNaN(Ts) || isNaN(Ps) || isNaN(dpAvg) || dpAvg === 0) { alert('4번 섹션의 동압과 온도를 먼저 입력해야 산정할 수 있습니다.'); return; }
    if (configuredNozzles.length === 0) { alert('노즐 목록이 비어 있습니다. 노즐 설정에서 최소 1개 이상 입력해주세요.'); return; }

    const fast = generateRecommendation('fast');
    const standard = generateRecommendation('standard');
    const stable = generateRecommendation('stable');
    if (!fast || !standard || !stable) {
      alert('K-Factor 계산 입력값을 다시 확인해주세요. (Tm, Ts, 압력, 가스조성)');
      return;
    }

    setRecommendations({ fast, standard, stable });
  };

  // manual: 예측표에서 직접 고른 노즐 — 사용 노즐만 바꾼다 (화면에는 사용 노즐만 표시한다)
  const applyRecommendation = (opt, manual = false) => {
    const appliedK = parseFloat(opt.calculatedK);
    setFormData(prev => {
        const newMeters = prev.gasMeters.map((meter, idx) => {
            if (idx === 0) return meter;
            const dpValue = parseFloat(meter.dp);
            if (Number.isFinite(appliedK) && !isNaN(dpValue)) return { ...meter, pressure: roundDH(appliedK * dpValue) };
            return meter;
        });

        return { 
          ...prev, 
          usedNozzleNum: String(opt.bestNozzleNum), 
          nozzleDiameter: opt.finalDn, 
          kFactor: Number.isFinite(appliedK) ? String(opt.calculatedK) : '', 
          planSamplingTime: String(opt.fastestTime), 
          ...(manual ? {} : { recommendedNozzleNum: String(opt.bestNozzleNum), recommendedNozzleDia: opt.finalDn }),
          gasMeters: newMeters 
        };
    });
  };

  const calcRowIsokineticRate = (idx) => {
    if (idx === 0) return '-';
    if (String(formData.gasMeters[idx]?.pointNum || '').trim() === '') return '-';
    const startRow = formData.gasMeters[0];
    const currentRow = formData.gasMeters[idx];
    if (!startRow || !currentRow) return '-';

    const startVol = parseFloat(startRow.volume);
    const currentVol = parseFloat(currentRow.volume);
    if (!Number.isFinite(startVol) || !Number.isFinite(currentVol)) return '-';
    const VmCum = currentVol - startVol;
    if (!Number.isFinite(VmCum) || VmCum <= 0) return '-';

    const elapsedRows = getActiveMeterRowsUntil(idx).slice(1);
    const timeValues = elapsedRows
      .map((row) => parseFloat(row.time))
      .filter((v) => Number.isFinite(v) && v > 0);
    if (timeValues.length === 0) return '-';

    // 시료채취 시간은 누적 시간(엑셀 B열): 지금까지의 최댓값
    // 구간 시간으로 적었으면 표 전체가 구간인지 보고 더한다
    const allTimes = formData.gasMeters.slice(1).map((row) => parseFloat(row?.time)).filter((v) => Number.isFinite(v) && v > 0);
    const thetaCum = isCumulativeMinutes(allTimes) ? Math.max(...timeValues) : timeValues.reduce((a, b) => a + b, 0);
    if (!Number.isFinite(thetaCum) || thetaCum <= 0) return '-';

    const rangeRows = getSamplingRowsUntil(idx);
    const tsValues = rangeRows.map(row => parseFloat(row.stackTemp)).filter(v => Number.isFinite(v));
    if (tsValues.length === 0) return '-';
    const TsAvg = tsValues.reduce((a, b) => a + b, 0) / tsValues.length;

    // 엑셀 AVERAGE($H$18:I19)처럼 입구/출구 모두 누적 평균 (시작행 제외)
    const tmValues = rangeRows.flatMap((row) => {
      const inT = parseFloat(row.tmIn);
      const outT = parseFloat(row.tmOut);
      const vals = [];
      if (Number.isFinite(inT)) vals.push(inT);
      if (Number.isFinite(outT)) vals.push(outT);
      return vals;
    });
    if (tmValues.length === 0) return '-';
    const TmAvg = tmValues.reduce((a, b) => a + b, 0) / tmValues.length;

    // 엑셀 AVERAGE($F$18:F19)처럼 오리피스압 누적 평균 (시작행 제외)
    const pmValues = rangeRows.map(row => getRawOrificePressureFromRow(row)).filter(v => Number.isFinite(v));
    if (pmValues.length === 0) return '-';
    const PmAvg = pmValues.reduce((a, b) => a + b, 0) / pmValues.length;

    const Pa = parseFloat(formData.atmPressure);
    const Ps = getRawSamplingStackPressure();
    const Y = parseFloat(formData.gasMeterFactor) || 1.0;
    if (!Number.isFinite(Pa) || !Number.isFinite(Ps) || Ps <= 0) return '-';
    const PmAbs = Pa + (PmAvg / 13.6);

    // 엑셀 M열과 동일하게 누적 평균 동압 기반의 배출가스속도를 사용
    const Vs = getRowGasVelocityRaw(idx);
    if (!Number.isFinite(Vs) || Vs <= 0) return '-';

    const Dn = parseFloat(formData.nozzleDiameter);
    if (!Number.isFinite(Dn) || Dn <= 0) return '-';
    const DnCm = Dn / 10;

    const vicCum = getRowMoistureCaptureRaw(idx);
    if (!Number.isFinite(vicCum) || vicCum < 0) return '-';

    // 엑셀 L열 수식과 동일한 누적 순간등속 (온도·오리피스 평균은 18행부터)
    const postTerm = (0.00346 * vicCum)
      + ((VmCum * Y / 1000) / (273 + TmAvg)) * PmAbs; // 가스미터 보정계수 Yd를 곱한 실제 부피 (회사 양식과 같다)
    const rate = ((273 + TsAvg) * postTerm)
      / (Ps * thetaCum * Vs * (Math.PI / 4) * Math.pow(DnCm, 2))
      * 16670;

    if (!Number.isFinite(rate) || rate <= 0) return '-';
    // 맺지 않은 원래 값을 돌려준다. 화면에 적을 때만 showIsokinetic으로 최종값(둘째 자리까지 구해 버리고 첫째 자리 4사5입)을 만든다
    return rate;
  };

  const getRowCorrectedGasDensityRaw = (idx) => {
    if (idx < 0) return NaN;
    if (idx > 0 && String(formData.gasMeters[idx]?.pointNum || '').trim() === '') return NaN;
    const rangeRows = getActiveMeterRowsUntil(idx);
    return getRawCorrectedDensityFromRows(rangeRows);
  };

  const calcRowCorrectedGasDensity = (idx) => {
    const correctedDensity = getRowCorrectedGasDensityRaw(idx);
    if (!Number.isFinite(correctedDensity) || correctedDensity <= 0) return '-';
    return correctedDensity.toFixed(2);
  };

  const getRowGasVelocityRaw = (idx) => {
    if (idx <= 0) return NaN;
    if (String(formData.gasMeters[idx]?.pointNum || '').trim() === '') return NaN;
    const rangeRows = getActiveMeterRowsUntil(idx);
    const dpValues = rangeRows.map(row => parseFloat(row.dp)).filter(v => Number.isFinite(v) && v >= 0);
    if (dpValues.length === 0) return NaN;
    const dpAvg = dpValues.reduce((a, b) => a + b, 0) / dpValues.length;
    if (!Number.isFinite(dpAvg) || dpAvg <= 0) return NaN;

    const density = getRowCorrectedGasDensityRaw(idx);
    const C = parseFloat(formData.pitotFactor) || 0.84;
    if (!Number.isFinite(density) || density <= 0 || !Number.isFinite(C) || C <= 0) return NaN;

    const velocity = C * Math.pow((2 * 9.81 * dpAvg) / density, 0.5);
    if (!Number.isFinite(velocity) || velocity <= 0) return NaN;
    return velocity;
  };

  const calcRowGasVelocity = (idx) => {
    const velocity = getRowGasVelocityRaw(idx);
    if (!Number.isFinite(velocity) || velocity <= 0) return '-';
    return velocity.toFixed(2);
  };

  const getRowMoistureCaptureRaw = (idx) => {
    if (idx <= 0) return NaN;
    if (String(formData.gasMeters[idx]?.pointNum || '').trim() === '') return NaN;
    const startRow = formData.gasMeters[0];
    const currentRow = formData.gasMeters[idx];
    if (!startRow || !currentRow) return NaN;

    const startVol = parseFloat(startRow.volume);
    const currentVol = parseFloat(currentRow.volume);
    if (!Number.isFinite(startVol) || !Number.isFinite(currentVol)) return NaN;
    const VmCum = currentVol - startVol;
    if (!Number.isFinite(VmCum) || VmCum <= 0) return NaN;

    const rangeRows = getSamplingRowsUntil(idx);
    const tmValues = rangeRows.flatMap((row) => {
      const inT = parseFloat(row.tmIn);
      const outT = parseFloat(row.tmOut);
      const vals = [];
      if (Number.isFinite(inT)) vals.push(inT);
      if (Number.isFinite(outT)) vals.push(outT);
      return vals;
    });
    if (tmValues.length === 0) return NaN;
    const TmAvg = tmValues.reduce((a, b) => a + b, 0) / tmValues.length;

    const pmValues = rangeRows.map(row => getRawOrificePressureFromRow(row)).filter(v => Number.isFinite(v));
    if (pmValues.length === 0) return NaN;
    const PmAvg = pmValues.reduce((a, b) => a + b, 0) / pmValues.length;

    const Pa = parseFloat(formData.atmPressure);
    const Y = parseFloat(formData.gasMeterFactor) || 1.0;
    const Xw = getGasComposition().Xw;
    if (!Number.isFinite(Pa) || !Number.isFinite(TmAvg) || !Number.isFinite(PmAvg) || !Number.isFinite(Xw) || Xw <= 0 || Xw >= 100) return NaN;

    // 엑셀 O열 수식 동일: 누적 수분량(ml)
    return (((VmCum * Y * (273 / (273 + TmAvg)) * ((Pa + PmAvg / 13.6) / 760) * Xw) / (100 - Xw)) * (18 / 22.4));
  };

  const calcRowMoistureCapture = (idx) => {
    const raw = getRowMoistureCaptureRaw(idx);
    if (!Number.isFinite(raw) || raw < 0) return '-';
    return raw.toFixed(2);
  };

  const calcIsokineticRateRaw = (isPost = false) => {
    const Vm = getRawGasMeterVolDiff();
    const traverseTs = getRawAvgTs();
    const samplingTs = getRawAvgSamplingTs();
    const Ts = Number.isFinite(samplingTs) ? samplingTs : traverseTs;
    const rawTm = getRawAvgTm();
    const Tm = isNaN(rawTm) ? Ts : rawTm; 
    const Dn = parseFloat(formData.nozzleDiameter);
    // 최종 등속흡인율은 적산유량계 기록표의 평균 동압 기반 유속을 우선 사용
    const meterBasedVs = getRawGasVelocityFromMeterRows();
    const Vs = Number.isFinite(meterBasedVs) && meterBasedVs > 0 ? meterBasedVs : getRawGasVelocity();
    const theta = getSamplingMinutes();
    const Y = parseFloat(formData.gasMeterFactor) || 1.0;
    const Pa = parseFloat(formData.atmPressure);
    const dH_avg = getRawAvgOrifice();
    const Ps = getRawSamplingStackPressure();

    if (Vm > 0 && Dn > 0 && Vs > 0 && theta > 0 && !isNaN(Ts) && !isNaN(Pa) && !isNaN(dH_avg) && !isNaN(Ps)) {
      const DnCm = Dn / 10;
      const AnCm2 = (Math.PI / 4) * Math.pow(DnCm, 2);
      const Pm_abs = Pa + dH_avg / 13.6;

      if (isPost) {
        // 엑셀식 대응:
        // =(((Ts+273)*(0.00346*Vic + (Vm*Y/1000)*(Pa+Pm)/(Tm+273))) / ((Pa+Ps)*theta*Vs*(PI()/4*Dn^2))) * 16670
        const Vic = getRawTotalMoistureWeight();
        const Vm_m3 = Vm / 1000;
        const part1 = 0.00346 * Vic;
        const part2 = (Vm_m3 * Y * Pm_abs) / (Tm + 273); // 가스미터 보정계수 Yd를 곱한 실제 부피 (회사 양식과 같다)
        const I = ((Ts + 273) * (part1 + part2)) / (Ps * theta * Vs * AnCm2) * 16670;
        return I;
      } else {
        const gasComp = getGasComposition();
        const Xw = gasComp.Xw;
        if (!Number.isFinite(Xw) || Xw < 0 || Xw >= 100) return NaN;

        // 엑셀 사전수분량 기준 대응:
        // Vic_pre = ((Vm*Y*(273/(273+Tm))*((Pa+Pm)/760))*Xw/(100-Xw))*(18/22.4)
        // I_pre = (((Ts+273)*(0.00346*Vic_pre + (Vm*Y/1000)*(Pa+Pm)/(Tm+273))) / (Ps*theta*Vs*(PI()/4*Dn^2))) * 16670
        const VicPre = ((Vm * Y * (273 / (273 + Tm)) * (Pm_abs / 760) * Xw) / (100 - Xw)) * (18 / 22.4);
        const Vm_m3 = Vm / 1000;
        const part1 = 0.00346 * VicPre;
        const part2 = (Vm_m3 * Y * Pm_abs) / (Tm + 273); // 가스미터 보정계수 Yd를 곱한 실제 부피 (회사 양식과 같다)
        const I = ((Ts + 273) * (part1 + part2)) / (Ps * theta * Vs * AnCm2) * 16670;
        return I;
      }
    }
    return NaN;
  };
  // 계산값(소수 둘째 자리까지). 화면·기록부에 적는 값은 showIsokinetic(calcIsokineticRateRaw(...))로 첫째 자리까지 맺는다
  const calcIsokineticRate = (isPost = false) => { const I = calcIsokineticRateRaw(isPost); return Number.isFinite(I) ? I.toFixed(2) : '-'; };

  const calcDustConcentrations = () => {
    const Vm_std_sm3 = getRawVmStd() / 1000;
    const Wm = getRawDustWeightDiff();
    let actualC = '-', correctedC = '-';
    // 먼지농도는 '소수점 둘째 자리까지 계산하고 소수점 첫째 자리로 표기'한다 (대기오염공정시험기준 ES 01301.1 8.1).
    // actualC·correctedC = 계산값(둘째 자리), actualShown·correctedShown = 결과 표기(둘째 자리까지 구해 버리고 첫째 자리로 4사5입, 엑셀 결과보고서와 같은 값)
    let actualShown = '-', correctedShown = '-';

    // 실측농도(mg/Sm3) = 채취무게(mg) / 표준가스량(Sm3)
    if (Vm_std_sm3 > 0 && Wm > 0) {
      const C = Wm / Vm_std_sm3;
      actualC = C.toFixed(2);
      actualShown = roundFinal(C, EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show);
      const K = calcO2CorrectionFactor();
      correctedC = Number.isFinite(K) ? (C * K).toFixed(2) : '-';
      correctedShown = Number.isFinite(K) ? roundFinal(C * K, EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show) : '-';
    }
    return { actualC, correctedC, actualShown, correctedShown };
  };

  const buildReportSnapshot = (targetSheetId = (selectedSheet || 'dust')) => {
    const { actualC, correctedC, actualShown, correctedShown } = calcDustConcentrations();
    const flowRates = calcGasFlowRates();
    const isokineticRate = calcIsokineticRate(true);
    const isokineticNum = parseFloat(isokineticRate);
    const isokineticRaw = calcIsokineticRateRaw(true);
    const isokineticStatus = !isNaN(isokineticNum) && isIsokineticInRange(isokineticRaw) ? '적합' : '부적합';
    const normalizedGasMeters = normalizeGasMeterRows(formData.gasMeters, formData.points.length);
    const sheetMeta = SHEET_MENU.find((item) => item.id === targetSheetId);
    const targetImpingers = normalizeImpingers(formData.impingers, getImpingerStageCount(targetSheetId));

    return {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      savedAt: new Date().toISOString(),
      user: activeUser,
      sheetId: targetSheetId,
      sheetTitle: sheetMeta?.title || activeSheet?.title || '먼지시료채취기록부',
      ...formData,
      // 저장할 때의 개정본을 못박아 둔다 (나중에 기준이 또 바뀌어도 이 기록부는 그대로 나오게)
      methodRev: resolveMethodRev(formData),
      impingers: targetImpingers,
      gasMeters: normalizedGasMeters,
      sampler: formData.sampler || '',
      moisturePre: calcMoisture(),
      moisturePost: calcPostMoisture(),
      moisturePercent: calcTotalMoistureWeight() > 0 ? calcPostMoisture() : calcMoisture(),
      avgVelocity: calcFinalGasVelocity(),
      isokineticRate,
      isokineticRateShown: showIsokinetic(isokineticRaw),
      isokineticStatus,
      dustWeight: calcDustWeightDiff(),
      actualConcentration: actualC,
      correctedConcentration: correctedC,
      // 결과 표기값(소수 첫째 자리). 저장 목록에는 이 값을 보인다
      actualConcentrationShown: actualShown,
      correctedConcentrationShown: correctedShown,
      wetFlowRate: flowRates.wet,
      dryFlowRate: flowRates.dry,
      gasMeterVolumeRaw: calcGasMeterVolDiff(),
      gasMeterVolume: calcGasMeterVolDiffYdL(),
      gasMeterVolumeM3: calcGasMeterVolDiffM3(),
      vmStd: getVmStd(),
      vmStdSL: calcVmStdSL(),
      vmStdSm3: calcVmStdSm3(),
      totalSamplingMinutes: String(getSamplingMinutes()),
      avgTm: calcAvgTm(),
      avgOrifice: calcAvgOrifice(),
      o2CorrectionFactor: Number.isFinite(calcO2CorrectionFactor()) ? calcO2CorrectionFactor().toFixed(3) : '-',
      nozzleUsed: formData.usedNozzleNum || formData.recommendedNozzleNum || '-',
      nozzleDiameterUsed: formData.nozzleDiameter || '-',
      kFactorApplied: formData.kFactor || '-',
    };
  };

  const handleSave = async (e, { silent = false } = {}) => {
    if (e && e.preventDefault) e.preventDefault();
    if (!activeUser) {
      alert('먼저 아이디/비밀번호로 로그인해주세요.');
      return false;
    }
    if (!isUserUnlocked) {
      alert('저장하려면 먼저 로그인해주세요.');
      return false;
    }
    const result = buildReportSnapshot(selectedSheet || 'dust');

    let nextReports = [...activeUserReports, result];
    try {
      // 통합시료채취기록부 반영: 창이 열려 있으면 그 창에, 닫혀 있으면 저장된 통합기록부에 (그때는 저장 목록에 함께 넣어 한 번에 저장한다)
      const sync = await syncSamplingLogFromSavedReport(result, nextReports).catch((error) => { console.error('통합시료채취기록부 반영 실패:', error); return false; });
      const synced = sync ? sync.how : false;
      if (sync && Array.isArray(sync.reports)) nextReports = sync.reports;
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      unsavedRef.current = false;
      discardSheetDraft();
      if (!silent) {
        const volumeStatus = getTargetVolumeStatus();
        const volumeNote = volumeStatus && !volumeStatus.reached ? `\n\n※ ${volumeStatus.text}. (표준상태 환산 기준)` : '';
        const syncNote = synced === 'window' ? '\n통합시료채취기록부에도 반영했습니다.'
          : synced === 'saved' ? '\n통합시료채취기록부 창이 닫혀 있어, 저장된 통합시료채취기록부에 반영해 두었습니다.\n(저장 목록의 \'종합\' 줄에서 불러오기를 누르면 보입니다)' : '';
        alert(`[${displayUserNameWithFallback}] 기록부를 저장했습니다.${syncNote}${volumeNote}`);
        spButtonDone();
      }
      return true;
    } catch (error) {
      console.error(error);
      alert('암호화 저장 중 오류가 발생했습니다.');
      return false;
    }
  };

  const buildCopiedReportForSheet = (sourceReport, targetSheetId) => {
    const targetMeta = SHEET_MENU.find((item) => item.id === targetSheetId);
    const pointCount = Array.isArray(sourceReport?.points) && sourceReport.points.length > 0
      ? sourceReport.points.length
      : formData.points.length;
    const { _sheetId, _sheetTitle, ...baseReport } = sourceReport || {};

    return {
      ...baseReport,
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      savedAt: new Date().toISOString(),
      user: activeUser,
      sheetId: targetSheetId,
      sheetTitle: targetMeta?.title || baseReport.sheetTitle || '먼지시료채취기록부',
      impingers: normalizeImpingers(baseReport.impingers, getImpingerStageCount(targetSheetId)),
      gasMeters: normalizeGasMeterRows(baseReport.gasMeters, pointCount),
    };
  };

  // 복사해 저장한 기록부를 이 창에 바로 연다. 적던 내용이 저장되지 않았으면 먼저 묻는다
  const openCopiedReport = (copiedReport, doneText) => {
    const asked = Boolean(unsavedRef.current);
    if (asked && !window.confirm(`${doneText}\n\n복사한 기록부를 지금 이 창에 열까요?\n(지금 적던 내용 중 저장하지 않은 것은 사라집니다. '취소'를 누르면 저장 목록에만 남습니다.)`)) return;
    loadReportIntoThisWindow(copiedReport, true);
    if (!asked) alert(`${doneText}\n복사한 기록부를 열었습니다.`);
  };
  const handleCopySavedReportToCurrentSheet = async (sourceReport) => {
    if (!activeUser) {
      alert('먼저 아이디/비밀번호로 로그인해주세요.');
      return;
    }
    if (!isUserUnlocked) {
      alert('로그인 후 복사할 수 있습니다.');
      return;
    }
    const targetSheetId = selectedSheet || 'dust';
    const sourceSheetId = resolveReportSheetId(sourceReport);
    if (sourceSheetId === targetSheetId) {
      alert('이미 현재 기록부와 같은 종류의 리포트입니다.');
      return;
    }

    const copiedReport = buildCopiedReportForSheet(sourceReport, targetSheetId);
    const nextReports = [...activeUserReports, copiedReport];
    const targetTitle = SHEET_MENU.find((item) => item.id === targetSheetId)?.title || targetSheetId;
    const sourceTitle = SHEET_MENU.find((item) => item.id === sourceSheetId)?.title || sourceSheetId;

    try {
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      openCopiedReport(copiedReport, `${sourceTitle} 리포트를 ${targetTitle}로 복사 저장했습니다.`);
    } catch (error) {
      console.error(error);
      alert('리포트 복사 저장 중 오류가 발생했습니다.');
    }
  };

  const handleCopyCheckedReportsToCurrentSheet = async () => {
    if (!activeUser) {
      alert('먼저 아이디/비밀번호로 로그인해주세요.');
      return;
    }
    if (!isUserUnlocked) {
      alert('로그인 후 복사할 수 있습니다.');
      return;
    }
    if (sheetCheckedReportKeysValid.length === 0) {
      alert('복사할 리포트를 먼저 선택해주세요.');
      return;
    }

    const targetSheetId = selectedSheet || 'dust';
    const selectedSet = new Set(sheetCheckedReportKeysValid);
    const selectedReports = savedData.filter((item) => selectedSet.has(buildReportKey(item.id, item.savedAt)));
    if (selectedReports.length === 0) {
      alert('선택된 리포트를 찾지 못했습니다.');
      return;
    }

    const copyTargets = selectedReports.filter((report) => resolveReportSheetId(report) !== targetSheetId);
    if (copyTargets.length === 0) {
      alert('선택된 리포트가 모두 현재 기록부와 같은 종류입니다.');
      return;
    }

    const copiedReports = copyTargets.map((report) => buildCopiedReportForSheet(report, targetSheetId));
    const nextReports = [...activeUserReports, ...copiedReports];
    const targetTitle = SHEET_MENU.find((item) => item.id === targetSheetId)?.title || targetSheetId;

    try {
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      setSheetCheckedReportKeys([]);
      setMenuCheckedReportKeys((prev) => prev.filter((key) => !selectedSet.has(key)));
      // 한 건이면 복사한 기록부를 바로 연다. 여러 건이면 목록에서 골라 열도록 알리기만 한다
      if (copiedReports.length === 1) openCopiedReport(copiedReports[0], `선택 리포트 1건을 ${targetTitle}로 복사 저장했습니다.`);
      else alert(`선택 리포트 ${copiedReports.length}건을 ${targetTitle}로 복사 저장했습니다.\n아래 저장 목록에서 '불러오기'로 열 수 있습니다.`);
    } catch (error) {
      console.error(error);
      alert('선택 리포트 복사 저장 중 오류가 발생했습니다.');
    }
  };

  // Enter 키를 제출 대신 다음 입력 칸 이동(Tab 동작)으로 사용
  const handleFormKeyDown = (e) => {
    if (e.key !== 'Enter') return;

    const target = e.target;
    if (!target || !(target instanceof HTMLElement)) return;

    const tagName = target.tagName.toLowerCase();
    if (tagName !== 'input' && tagName !== 'select') return;
    if (target instanceof HTMLInputElement) {
      const inputType = (target.type || '').toLowerCase();
      if (inputType === 'submit' || inputType === 'button' || inputType === 'checkbox' || inputType === 'radio') {
        return;
      }
    }

    e.preventDefault();

    const form = e.currentTarget;
    if (!(form instanceof HTMLFormElement)) return;

    const focusable = Array.from(
      form.querySelectorAll('input:not([disabled]):not([type="hidden"]), select:not([disabled]), textarea:not([disabled]), button:not([disabled]), [tabindex]:not([tabindex="-1"])')
    ).filter((el) => el instanceof HTMLElement && (el.offsetParent !== null || el === document.activeElement));

    const currentIndex = focusable.indexOf(target);
    if (currentIndex === -1) return;

    const nextEl = focusable[currentIndex + 1] || focusable[0];
    if (nextEl && nextEl instanceof HTMLElement) {
      nextEl.focus();
      if (nextEl instanceof HTMLInputElement && ['text', 'number', 'search', 'email', 'tel', 'url', 'password', 'time', 'date'].includes(nextEl.type)) {
        nextEl.select?.();
      }
    }
  };

  const toNumber = (val) => {
    const n = typeof val === 'number' ? val : parseFloat(val);
    return Number.isFinite(n) ? n : null;
  };

  const toExcelDateSerial = (val) => {
    if (!val) return null;
    const dt = new Date(val);
    if (Number.isNaN(dt.getTime())) return null;
    return (Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate()) - Date.UTC(1899, 11, 30)) / 86400000;
  };

  const toExcelTimeFraction = (val) => {
    if (!val || typeof val !== 'string' || !val.includes(':')) return null;
    const [h, m] = val.split(':').map(Number);
    if (!Number.isFinite(h) || !Number.isFinite(m)) return null;
    return ((h * 60) + m) / (24 * 60);
  };

  const parseCellRef = (ref) => {
    const match = /^([A-Z]+)(\d+)$/.exec(String(ref).toUpperCase());
    if (!match) return null;

    const [, colText, rowText] = match;
    let col = 0;
    for (let i = 0; i < colText.length; i++) {
      col = (col * 26) + (colText.charCodeAt(i) - 64);
    }

    const row = parseInt(rowText, 10);
    if (!Number.isFinite(row) || row <= 0) return null;
    return { ref: `${colText}${row}`, row, col };
  };

  const getChildElementsByLocalName = (node, localName) => {
    return Array.from(node.childNodes).filter(
      child => child.nodeType === 1 && child.localName === localName
    );
  };

  const findExistingRow = (sheetData, rowNum) => {
    const rows = getChildElementsByLocalName(sheetData, 'row');
    const rowKey = String(rowNum);
    return rows.find(row => row.getAttribute('r') === rowKey) || null;
  };

  const findExistingCell = (rowEl, cellRef) => {
    const cells = getChildElementsByLocalName(rowEl, 'c');
    return cells.find(cell => (cell.getAttribute('r') || '').toUpperCase() === cellRef) || null;
  };

  const splitCellRef = (cellRef) => {
    const match = /^([A-Z]+)(\d+)$/i.exec(String(cellRef || '').toUpperCase());
    if (!match) return null;
    return { col: match[1], row: parseInt(match[2], 10) };
  };

  const shiftFormulaRowRefs = (formula, delta) => {
    if (!formula || !Number.isFinite(delta) || delta === 0) return formula;
    return String(formula).replace(/(^|[^A-Z0-9_])(\$?[A-Z]{1,3})(\$?)(\d+)/g, (full, prefix, colPart, rowAbs, rowText) => {
      if (rowAbs === '$' || prefix === '!') return full; // 절대행, 다른 시트 참조는 그대로
      const row = parseInt(rowText, 10);
      if (!Number.isFinite(row)) return full;
      const shifted = Math.max(1, row + delta);
      return `${prefix}${colPart}${shifted}`;
    });
  };

  const shiftFormulaRowRefsFromRow = (formula, fromRow, delta) => {
    if (!formula || !Number.isFinite(delta) || delta === 0) return formula;
    // 다른 시트 참조(노즐산정!C39:C56 등)는 범위의 끝까지 통째로 보호한 뒤 이동하고 되돌린다
    const protectedRefs = [];
    const masked = String(formula).replace(
      /('(?:[^']|'')+'|[^\s!(),=+\-*/&<>:^;"{}]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/g,
      (ref) => { protectedRefs.push(ref); return `\uE000${protectedRefs.length - 1}\uE000`; },
    );
    const shiftedFormula = masked.replace(/(^|[^A-Z0-9_\uE000])(\$?[A-Z]{1,3})(\$?)(\d+)/g, (full, prefix, colPart, rowAbs, rowText) => {
      if (rowAbs === '$' || prefix === '!') return full; // 절대행, 다른 시트 참조는 그대로
      const row = parseInt(rowText, 10);
      if (!Number.isFinite(row) || row < fromRow) return full;
      const shifted = Math.max(1, row + delta);
      return `${prefix}${colPart}${shifted}`;
    });
    return shiftedFormula.replace(/\uE000(\d+)\uE000/g, (_, i) => protectedRefs[Number(i)]);
  };

  const shiftCellRefRowsFrom = (refText, fromRow, delta) => {
    const cellMatch = /^([A-Z]+)(\d+)$/i.exec(String(refText || '').toUpperCase());
    if (cellMatch) {
      const rowNum = parseInt(cellMatch[2], 10);
      if (!Number.isFinite(rowNum) || rowNum < fromRow) return refText;
      return `${cellMatch[1]}${rowNum + delta}`;
    }

    const rangeMatch = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(String(refText || '').toUpperCase());
    if (rangeMatch) {
      const startRow = parseInt(rangeMatch[2], 10);
      const endRow = parseInt(rangeMatch[4], 10);
      const nextStart = Number.isFinite(startRow) && startRow >= fromRow ? startRow + delta : startRow;
      const nextEnd = Number.isFinite(endRow) && endRow >= fromRow ? endRow + delta : endRow;
      return `${rangeMatch[1]}${nextStart}:${rangeMatch[3]}${nextEnd}`;
    }

    return refText;
  };

  const shiftSheetRowsDown = (sheetData, fromRow, delta) => {
    const rows = getChildElementsByLocalName(sheetData, 'row')
      .map((rowEl) => {
        const rowNum = parseInt(rowEl.getAttribute('r'), 10);
        return { rowEl, rowNum };
      })
      .filter((item) => Number.isFinite(item.rowNum) && item.rowNum >= fromRow)
      .sort((a, b) => b.rowNum - a.rowNum);

    rows.forEach(({ rowEl, rowNum }) => {
      const nextRowNum = rowNum + delta;
      rowEl.setAttribute('r', String(nextRowNum));
      getChildElementsByLocalName(rowEl, 'c').forEach((cellEl) => {
        const parsed = splitCellRef(cellEl.getAttribute('r'));
        if (!parsed) return;
        cellEl.setAttribute('r', `${parsed.col}${nextRowNum}`);
        const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
        if (!fNode) return;
        const formulaText = String(fNode.textContent || '').trim();
        if (!formulaText) return;
        fNode.textContent = shiftFormulaRowRefsFromRow(formulaText, fromRow, delta);
      });
    });
  };

  const shiftMergedCellsRowsDown = (worksheet, fromRow, delta) => {
    const mergeCellsNode = worksheet.getElementsByTagNameNS('*', 'mergeCells')[0];
    if (!mergeCellsNode) return;
    const mergeCells = getChildElementsByLocalName(mergeCellsNode, 'mergeCell');
    mergeCells.forEach((mergeCell) => {
      const ref = mergeCell.getAttribute('ref');
      if (!ref) return;
      mergeCell.setAttribute('ref', shiftCellRefRowsFrom(ref, fromRow, delta));
    });
  };

  const buildSharedFormulaInfoMap = (sheetData) => {
    const map = new Map();
    const rows = getChildElementsByLocalName(sheetData, 'row');
    rows.forEach((rowEl) => {
      const rowNum = parseInt(rowEl.getAttribute('r'), 10);
      if (!Number.isFinite(rowNum)) return;
      getChildElementsByLocalName(rowEl, 'c').forEach((cellEl) => {
        const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
        if (!fNode) return;
        if (fNode.getAttribute('t') !== 'shared') return;
        const si = fNode.getAttribute('si');
        const text = String(fNode.textContent || '').trim();
        if (!si || !text) return;
        if (!map.has(si)) map.set(si, { formula: text, row: rowNum });
      });
    });
    return map;
  };

  const insertClonedMeterRow = (sheetData, sourceRowNum, targetRowNum, sharedFormulaMap) => {
    const sourceRow = findExistingRow(sheetData, sourceRowNum);
    if (!sourceRow) return;

    const newRow = sourceRow.cloneNode(true);
    newRow.setAttribute('r', String(targetRowNum));

    getChildElementsByLocalName(newRow, 'c').forEach((cellEl) => {
      const parsed = splitCellRef(cellEl.getAttribute('r'));
      if (parsed) {
        cellEl.setAttribute('r', `${parsed.col}${targetRowNum}`);
      }

      const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
      if (fNode) {
        const formulaType = fNode.getAttribute('t');
        const si = fNode.getAttribute('si');
        let sourceFormula = String(fNode.textContent || '').trim();

        if (formulaType === 'shared' && si && sharedFormulaMap.has(si)) {
          const master = sharedFormulaMap.get(si);
          sourceFormula = shiftFormulaRowRefs(master.formula, sourceRowNum - master.row);
        }

        if (sourceFormula) {
          const shiftedFormula = shiftFormulaRowRefs(sourceFormula, targetRowNum - sourceRowNum);
          fNode.removeAttribute('t');
          fNode.removeAttribute('si');
          fNode.removeAttribute('ref');
          fNode.textContent = shiftedFormula;
        } else {
          cellEl.removeChild(fNode);
        }

        getChildElementsByLocalName(cellEl, 'v').forEach((vNode) => cellEl.removeChild(vNode));
      }
    });

    const nextRow = getChildElementsByLocalName(sheetData, 'row').find((rowEl) => {
      const rowNum = parseInt(rowEl.getAttribute('r'), 10);
      return Number.isFinite(rowNum) && rowNum > targetRowNum;
    });
    if (nextRow) sheetData.insertBefore(newRow, nextRow);
    else sheetData.appendChild(newRow);
  };

  const expandRecordSheetMeterRows = (worksheet, requiredRowCount, layout = {}) => {
    const sheetData = worksheet.getElementsByTagNameNS('*', 'sheetData')[0];
    if (!sheetData) return;

    const meterStartRow = Number.isFinite(layout.meterStartRow) ? layout.meterStartRow : 17;
    const meterTemplateEndRow = Number.isFinite(layout.meterTemplateEndRow) ? layout.meterTemplateEndRow : 26;
    const templateCapacity = meterTemplateEndRow - meterStartRow + 1;
    if (!Number.isFinite(requiredRowCount) || requiredRowCount <= templateCapacity) return;

    const extraRows = requiredRowCount - templateCapacity;
    const sharedFormulaMap = buildSharedFormulaInfoMap(sheetData);

    for (let i = 0; i < extraRows; i += 1) {
      const insertRow = meterTemplateEndRow + 1 + i;
      const sourceRowNum = insertRow - 1;
      shiftSheetRowsDown(sheetData, insertRow, 1);
      shiftMergedCellsRowsDown(worksheet, insertRow, 1);
      insertClonedMeterRow(sheetData, sourceRowNum, insertRow, sharedFormulaMap);
    }

    const summaryRowNum = meterTemplateEndRow + 1 + extraRows;
    const meterEndRow = meterTemplateEndRow + extraRows;
    const summaryRow = findExistingRow(sheetData, summaryRowNum);
    if (summaryRow) {
      getChildElementsByLocalName(summaryRow, 'c').forEach((cellEl) => {
        const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
        if (!fNode) return;
        const formulaText = String(fNode.textContent || '').trim();
        if (!formulaText) return;
        const extended = formulaText.replace(
          new RegExp(`(\\$?[A-Z]+\\$?(?:${meterStartRow}|${meterStartRow + 1}):\\$?[A-Z]+\\$?)(\\d+)`, 'g'),
          (full, head) => `${head}${meterEndRow}`
        ).replace(
          new RegExp(`(^|[^A-Z0-9_:$])([A-Z]{1,3})${meterTemplateEndRow}(?![0-9:])`, 'g'),
          (full, prefix, col) => `${prefix}${col}${meterEndRow}`
        );
        fNode.textContent = extended;
      });
    }

    // 측정행 위쪽(헤더 영역)의 수식이 평균행 등 아래 행을 가리키면 늘어난 만큼 행 번호를 밀어줌
    getChildElementsByLocalName(sheetData, 'row').forEach((rowEl) => {
      const rowNum = parseInt(rowEl.getAttribute('r'), 10);
      if (!Number.isFinite(rowNum) || rowNum >= meterStartRow) return;
      getChildElementsByLocalName(rowEl, 'c').forEach((cellEl) => {
        const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
        if (!fNode) return;
        const formulaText = String(fNode.textContent || '').trim();
        if (!formulaText) return;
        fNode.textContent = shiftFormulaRowRefsFromRow(formulaText, meterTemplateEndRow + 1, extraRows);
      });
    });

    const dimensionNode = worksheet.getElementsByTagNameNS('*', 'dimension')[0];
    if (dimensionNode) {
      const currentRef = dimensionNode.getAttribute('ref');
      if (currentRef && currentRef.includes(':')) {
        const [startRef, endRef] = currentRef.split(':');
        const nextEndRef = shiftCellRefRowsFrom(endRef, meterTemplateEndRow + 1, extraRows);
        dimensionNode.setAttribute('ref', `${startRef}:${nextEndRef}`);
      }
    }
  };

  // 측정행이 양식보다 적으면 남는 양식 행을 지우고 아래 행(평균 등)을 끌어올림
  const shrinkRecordSheetMeterRows = (worksheet, usedRowCount, layout = {}) => {
    const sheetData = worksheet.getElementsByTagNameNS('*', 'sheetData')[0];
    if (!sheetData) return;
    const meterStartRow = Number.isFinite(layout.meterStartRow) ? layout.meterStartRow : 17;
    const meterTemplateEndRow = Number.isFinite(layout.meterTemplateEndRow) ? layout.meterTemplateEndRow : 26;
    const templateCapacity = meterTemplateEndRow - meterStartRow + 1;
    if (!Number.isFinite(usedRowCount) || usedRowCount < 1 || usedRowCount >= templateCapacity) return;
    const removeCount = templateCapacity - usedRowCount;
    const firstRemove = meterStartRow + usedRowCount;

    getChildElementsByLocalName(sheetData, 'row').forEach((rowEl) => {
      const rowNum = parseInt(rowEl.getAttribute('r'), 10);
      if (Number.isFinite(rowNum) && rowNum >= firstRemove && rowNum <= meterTemplateEndRow) sheetData.removeChild(rowEl);
    });
    const mergeCellsNode = worksheet.getElementsByTagNameNS('*', 'mergeCells')[0];
    if (mergeCellsNode) {
      getChildElementsByLocalName(mergeCellsNode, 'mergeCell').forEach((mergeCell) => {
        const m = /^[A-Z]+(\d+):[A-Z]+(\d+)$/.exec(mergeCell.getAttribute('ref') || '');
        if (!m) return;
        const r1 = parseInt(m[1], 10);
        const r2 = parseInt(m[2], 10);
        if (r1 >= firstRemove && r2 <= meterTemplateEndRow) mergeCellsNode.removeChild(mergeCell);
      });
      mergeCellsNode.setAttribute('count', String(getChildElementsByLocalName(mergeCellsNode, 'mergeCell').length));
    }
    shiftSheetRowsDown(sheetData, meterTemplateEndRow + 1, -removeCount);
    shiftMergedCellsRowsDown(worksheet, meterTemplateEndRow + 1, -removeCount);

    const meterEndRow = meterTemplateEndRow - removeCount;
    const summaryRow = findExistingRow(sheetData, meterEndRow + 1);
    if (summaryRow) {
      getChildElementsByLocalName(summaryRow, 'c').forEach((cellEl) => {
        const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
        if (!fNode) return;
        const formulaText = String(fNode.textContent || '').trim();
        if (!formulaText) return;
        fNode.textContent = formulaText.replace(
          new RegExp(`(\\$?[A-Z]+\\$?(?:${meterStartRow}|${meterStartRow + 1}):\\$?[A-Z]+\\$?)(\\d+)`, 'g'),
          (full, head, tail) => (parseInt(tail, 10) > meterEndRow ? `${head}${meterEndRow}` : full)
        ).replace(
          new RegExp(`(^|[^A-Z0-9_:$])([A-Z]{1,3})${meterTemplateEndRow}(?![0-9:])`, 'g'),
          (full, prefix, col) => `${prefix}${col}${meterEndRow}`
        );
      });
    }
    getChildElementsByLocalName(sheetData, 'row').forEach((rowEl) => {
      const rowNum = parseInt(rowEl.getAttribute('r'), 10);
      if (!Number.isFinite(rowNum) || rowNum >= meterStartRow) return;
      getChildElementsByLocalName(rowEl, 'c').forEach((cellEl) => {
        const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
        if (!fNode) return;
        const formulaText = String(fNode.textContent || '').trim();
        if (!formulaText) return;
        fNode.textContent = shiftFormulaRowRefsFromRow(formulaText, meterTemplateEndRow + 1, -removeCount);
      });
    });
    const dimensionNode = worksheet.getElementsByTagNameNS('*', 'dimension')[0];
    if (dimensionNode) {
      const currentRef = dimensionNode.getAttribute('ref');
      if (currentRef && currentRef.includes(':')) {
        const [startRef, endRef] = currentRef.split(':');
        dimensionNode.setAttribute('ref', `${startRef}:${shiftCellRefRowsFrom(endRef, meterTemplateEndRow + 1, -removeCount)}`);
      }
    }
  };

  // 측정점별 행 배경색: styles.xml에 채우기 + 셀 서식을 추가해 새 서식 번호를 돌려줌
  const METER_ROW_POINT_COLORS = ['FFF2CC', 'DDEBF7', 'E2EFDA', 'FCE4D6', 'EDE7F6', 'FFE8F0'];
  const createMeterRowStyler = (stylesXml) => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(stylesXml, 'application/xml');
    const root = doc.documentElement;
    const ns = root.namespaceURI;
    const fillsNode = root.getElementsByTagNameNS('*', 'fills')[0];
    const cellXfsNode = root.getElementsByTagNameNS('*', 'cellXfs')[0];
    if (!fillsNode || !cellXfsNode) return null;
    const fillIdByColor = new Map();
    const xfCache = new Map();
    const getFillId = (color) => {
      if (fillIdByColor.has(color)) return fillIdByColor.get(color);
      const fill = doc.createElementNS(ns, 'fill');
      const pattern = doc.createElementNS(ns, 'patternFill');
      pattern.setAttribute('patternType', 'solid');
      const fg = doc.createElementNS(ns, 'fgColor');
      fg.setAttribute('rgb', `FF${color}`);
      const bg = doc.createElementNS(ns, 'bgColor');
      bg.setAttribute('indexed', '64');
      pattern.appendChild(fg);
      pattern.appendChild(bg);
      fill.appendChild(pattern);
      fillsNode.appendChild(fill);
      const id = getChildElementsByLocalName(fillsNode, 'fill').length - 1;
      fillsNode.setAttribute('count', String(id + 1));
      fillIdByColor.set(color, id);
      return id;
    };
    const styleFor = (originalIndex, colorIdx) => {
      const color = METER_ROW_POINT_COLORS[colorIdx % METER_ROW_POINT_COLORS.length];
      const key = `${originalIndex}|${color}`;
      if (xfCache.has(key)) return xfCache.get(key);
      const xfs = getChildElementsByLocalName(cellXfsNode, 'xf');
      const source = xfs[originalIndex] || xfs[0];
      if (!source) return originalIndex;
      const clone = source.cloneNode(true);
      clone.setAttribute('fillId', String(getFillId(color)));
      clone.setAttribute('applyFill', '1');
      cellXfsNode.appendChild(clone);
      const newIndex = getChildElementsByLocalName(cellXfsNode, 'xf').length - 1;
      cellXfsNode.setAttribute('count', String(newIndex + 1));
      xfCache.set(key, newIndex);
      return newIndex;
    };
    // 같은 서식에서 가로 정렬만 가운데로 바꾼 서식 번호 (글꼴·테두리·바탕·표시 형식은 그대로)
    const centeredStyle = (originalIndex) => alignedStyle(originalIndex, 'center');
    // 같은 서식에서 가로 정렬만 바꾼 서식 번호 (center·right 등)
    const alignedStyle = (originalIndex, horizontal) => {
      const key = `${horizontal}|${originalIndex}`;
      if (xfCache.has(key)) return xfCache.get(key);
      const xfs = getChildElementsByLocalName(cellXfsNode, 'xf');
      const source = xfs[originalIndex] || xfs[0];
      if (!source) return originalIndex;
      const clone = source.cloneNode(true);
      let alignment = getChildElementsByLocalName(clone, 'alignment')[0];
      if (!alignment) {
        alignment = doc.createElementNS(ns, 'alignment');
        alignment.setAttribute('vertical', 'center');
        clone.insertBefore(alignment, clone.firstChild);
      }
      alignment.setAttribute('horizontal', horizontal);
      alignment.removeAttribute('indent');
      clone.setAttribute('applyAlignment', '1');
      cellXfsNode.appendChild(clone);
      const newIndex = getChildElementsByLocalName(cellXfsNode, 'xf').length - 1;
      cellXfsNode.setAttribute('count', String(newIndex + 1));
      xfCache.set(key, newIndex);
      return newIndex;
    };
    // 같은 서식에서 세로 정렬만 아래로 바꾼 서식 번호 (줄을 높여 제목 위에 여백을 만들 때)
    const bottomStyle = (originalIndex) => {
      const key = `bottom|${originalIndex}`;
      if (xfCache.has(key)) return xfCache.get(key);
      const xfs = getChildElementsByLocalName(cellXfsNode, 'xf');
      const source = xfs[originalIndex] || xfs[0];
      if (!source) return originalIndex;
      const clone = source.cloneNode(true);
      let alignment = getChildElementsByLocalName(clone, 'alignment')[0];
      if (!alignment) { alignment = doc.createElementNS(ns, 'alignment'); clone.insertBefore(alignment, clone.firstChild); }
      alignment.setAttribute('vertical', 'bottom');
      clone.setAttribute('applyAlignment', '1');
      cellXfsNode.appendChild(clone);
      const newIndex = getChildElementsByLocalName(cellXfsNode, 'xf').length - 1;
      cellXfsNode.setAttribute('count', String(newIndex + 1));
      xfCache.set(key, newIndex);
      return newIndex;
    };
    // 같은 서식에서 표시 형식만 바꾼 서식 번호 (예: 동압을 소수 첫째 자리로)
    const numFmtsNode = (() => {
      let node = root.getElementsByTagNameNS('*', 'numFmts')[0];
      if (!node) { node = doc.createElementNS(ns, 'numFmts'); node.setAttribute('count', '0'); root.insertBefore(node, root.firstChild); }
      return node;
    })();
    const numFmtIdFor = (code) => {
      const existing = getChildElementsByLocalName(numFmtsNode, 'numFmt').find((n) => n.getAttribute('formatCode') === code);
      if (existing) return existing.getAttribute('numFmtId');
      const used = getChildElementsByLocalName(numFmtsNode, 'numFmt').map((n) => parseInt(n.getAttribute('numFmtId'), 10));
      const id = String(Math.max(300, ...used) + 1);
      const node = doc.createElementNS(ns, 'numFmt');
      node.setAttribute('numFmtId', id); node.setAttribute('formatCode', code);
      numFmtsNode.appendChild(node);
      numFmtsNode.setAttribute('count', String(getChildElementsByLocalName(numFmtsNode, 'numFmt').length));
      return id;
    };
    const formatStyle = (originalIndex, code) => {
      const key = `fmt|${code}|${originalIndex}`;
      if (xfCache.has(key)) return xfCache.get(key);
      const xfs = getChildElementsByLocalName(cellXfsNode, 'xf');
      const source = xfs[originalIndex] || xfs[0];
      if (!source) return originalIndex;
      const clone = source.cloneNode(true);
      clone.setAttribute('numFmtId', numFmtIdFor(code));
      clone.setAttribute('applyNumberFormat', '1');
      cellXfsNode.appendChild(clone);
      const newIndex = getChildElementsByLocalName(cellXfsNode, 'xf').length - 1;
      cellXfsNode.setAttribute('count', String(newIndex + 1));
      xfCache.set(key, newIndex);
      return newIndex;
    };
    return { styleFor, centeredStyle, alignedStyle, bottomStyle, formatStyle, serialize: () => new XMLSerializer().serializeToString(doc) };
  };

  const applyMeterRowColors = (worksheet, rowColorList, styler) => {
    if (!styler || !Array.isArray(rowColorList)) return;
    const sheetData = worksheet.getElementsByTagNameNS('*', 'sheetData')[0];
    if (!sheetData) return;
    const ns = worksheet.namespaceURI || 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    rowColorList.forEach(({ row, colorIdx }) => {
      const rowEl = ensureRow(sheetData, row, ns);
      // 양식에서 원래 색이 칠해진 칸만 (F·J·L~O 수식·여백 칸은 제외)
      ['A', 'B', 'C', 'D', 'E', 'G', 'H', 'I', 'K'].forEach((col) => {
        const cell = ensureCell(rowEl, parseCellRef(`${col}${row}`), ns);
        const original = parseInt(cell.getAttribute('s') || '0', 10);
        cell.setAttribute('s', String(styler.styleFor(Number.isFinite(original) ? original : 0, colorIdx)));
      });
    });
  };

  const removeCalcChainFromZip = async (zip) => {
    if (!zip.file('xl/calcChain.xml')) return;
    zip.remove('xl/calcChain.xml');
    const relsFile = zip.file('xl/_rels/workbook.xml.rels');
    if (relsFile) {
      const relsXmlNow = await relsFile.async('string');
      zip.file('xl/_rels/workbook.xml.rels', relsXmlNow.replace(/<Relationship[^>]*calcChain\.xml"[^>]*\/>/g, ''));
    }
    const ctFile = zip.file('[Content_Types].xml');
    if (ctFile) {
      const ctXml = await ctFile.async('string');
      zip.file('[Content_Types].xml', ctXml.replace(/<Override[^>]*calcChain\.xml"[^>]*\/>/g, ''));
    }
  };

  const setXmlCellValue = (cell, value, ns) => {
    getChildElementsByLocalName(cell, 'f').forEach(node => cell.removeChild(node));
    getChildElementsByLocalName(cell, 'v').forEach(node => cell.removeChild(node));
    getChildElementsByLocalName(cell, 'is').forEach(node => cell.removeChild(node));

    if (value === null || value === undefined || value === '') {
      cell.removeAttribute('t');
      return;
    }

    if (typeof value === 'number' && Number.isFinite(value)) {
      cell.removeAttribute('t');
      const v = cell.ownerDocument.createElementNS(ns, 'v');
      v.textContent = String(value);
      cell.appendChild(v);
      return;
    }

    // 서식 있는 글자: { runs: [{ t: '글자', sub: true(아래첨자) }] }
    if (typeof value === 'object' && Array.isArray(value.runs)) {
      cell.setAttribute('t', 'inlineStr');
      const isNode = cell.ownerDocument.createElementNS(ns, 'is');
      // 조각마다 글꼴을 모두 적는다. 서식이 없는 조각은 엑셀에서 앞 조각의 서식(첨자)을 이어받아,
      // 'Sm³/hr'의 '/hr'까지 위첨자가 되었다 → 보통 글자 조각에도 글꼴·크기·굵기를 적어 첨자가 끝나게 한다
      const font = value.font || {};
      value.runs.forEach((run) => {
        const r = cell.ownerDocument.createElementNS(ns, 'r');
        {
          const el = (name, attrs = {}) => { const node = cell.ownerDocument.createElementNS(ns, name); Object.entries(attrs).forEach(([k, v]) => node.setAttribute(k, String(v))); return node; };
          const rPr = el('rPr');
          // 순서는 규격대로: rFont · charset · family · b · sz · vertAlign
          rPr.appendChild(el('rFont', { val: font.name || '맑은 고딕' }));
          rPr.appendChild(el('charset', { val: 129 }));
          rPr.appendChild(el('family', { val: 3 }));
          if (font.bold || run.bold) rPr.appendChild(el('b'));
          rPr.appendChild(el('sz', { val: run.sz || font.sz || 11 }));
          if (run.sub || run.sup) rPr.appendChild(el('vertAlign', { val: run.sup ? 'superscript' : 'subscript' }));
          r.appendChild(rPr);
        }
        const t = cell.ownerDocument.createElementNS(ns, 't');
        t.setAttribute('xml:space', 'preserve');
        t.textContent = String(run.t ?? '');
        r.appendChild(t); isNode.appendChild(r);
      });
      cell.appendChild(isNode);
      return;
    }
    if (typeof value === 'object' && typeof value.formula === 'string') {
      cell.removeAttribute('t');
      const f = cell.ownerDocument.createElementNS(ns, 'f');
      f.textContent = value.formula;
      cell.appendChild(f);
      return;
    }

    // XML에 쓸 수 없는 제어문자(붙여넣기로 섞여 들어온 것)는 빼고, 엑셀 셀 한도(32,767자)로 자른다
    // eslint-disable-next-line no-control-regex
    const text = String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').slice(0, 32767);
    cell.setAttribute('t', 'inlineStr');

    const isNode = cell.ownerDocument.createElementNS(ns, 'is');
    const tNode = cell.ownerDocument.createElementNS(ns, 't');
    if (/^\s|\s$/.test(text) || /\s{2,}/.test(text)) {
      tNode.setAttribute('xml:space', 'preserve');
    }
    tNode.textContent = text;
    isNode.appendChild(tNode);
    cell.appendChild(isNode);
  };

  const patchWorksheetXml = (sheetXml, updates, options = {}) => {
    const parser = new DOMParser();
    const doc = parser.parseFromString(sheetXml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length > 0) {
      throw new Error('시트 XML 파싱에 실패했습니다.');
    }

    const worksheet = doc.documentElement;
    const ns = worksheet.namespaceURI || 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const sheetData = worksheet.getElementsByTagNameNS('*', 'sheetData')[0];
    if (!sheetData) {
      throw new Error('시트 데이터(sheetData)를 찾지 못했습니다.');
    }

    if (Number.isFinite(options.expandMeterRowsTo)) {
      expandRecordSheetMeterRows(worksheet, options.expandMeterRowsTo, options.layout || {});
    }
    if (Number.isFinite(options.shrinkMeterRowsTo)) {
      shrinkRecordSheetMeterRows(worksheet, options.shrinkMeterRowsTo, options.layout || {});
    }
    if (Array.isArray(options.removeMerges) && options.removeMerges.length > 0) {
      const mergeCellsNode = worksheet.getElementsByTagNameNS('*', 'mergeCells')[0];
      if (mergeCellsNode) {
        getChildElementsByLocalName(mergeCellsNode, 'mergeCell').forEach((mergeCell) => {
          if (options.removeMerges.includes(mergeCell.getAttribute('ref'))) mergeCellsNode.removeChild(mergeCell);
        });
        mergeCellsNode.setAttribute('count', String(getChildElementsByLocalName(mergeCellsNode, 'mergeCell').length));
      }
    }
    // 새 병합 범위 추가 (예: 선택번호 칸을 세 줄로)
    if (Array.isArray(options.addMerges) && options.addMerges.length > 0) {
      let mergeCellsNode = worksheet.getElementsByTagNameNS('*', 'mergeCells')[0];
      if (!mergeCellsNode) {
        mergeCellsNode = doc.createElementNS(ns, 'mergeCells');
        if (sheetData.nextSibling) worksheet.insertBefore(mergeCellsNode, sheetData.nextSibling);
        else worksheet.appendChild(mergeCellsNode);
      }
      const existing = getChildElementsByLocalName(mergeCellsNode, 'mergeCell').map((node) => node.getAttribute('ref'));
      options.addMerges.forEach((ref) => {
        if (existing.includes(ref)) return;
        const node = doc.createElementNS(ns, 'mergeCell');
        node.setAttribute('ref', ref);
        mergeCellsNode.appendChild(node);
      });
      mergeCellsNode.setAttribute('count', String(getChildElementsByLocalName(mergeCellsNode, 'mergeCell').length));
    }

    if (options.shiftRefsToSheet && Number.isFinite(options.shiftRefsFromRow) && options.shiftRefsDelta) {
      shiftCrossSheetRowRefs(sheetData, options.shiftRefsToSheet, options.shiftRefsFromRow, options.shiftRefsDelta, options.extendRangeEndFrom);
    }

    updates.forEach(({ ref, value, styleFrom, styleOnly, clearStyle }) => {
      const parsed = parseCellRef(ref);
      if (!parsed) return;
      const row = ensureRow(sheetData, parsed.row, ns);
      const cell = ensureCell(row, parsed, ns);
      // styleOnly: 값·수식은 그대로 두고 서식만 바꾼다. clearStyle: 서식을 지운다(양식에 남은 색·테두리 정리)
      if (!styleOnly) setXmlCellValue(cell, value, ns);
      if (clearStyle) cell.removeAttribute('s');
      // 새로 만든 칸에 다른 칸의 서식(테두리·글꼴)을 입힌다
      if (styleFrom) {
        const src = parseCellRef(styleFrom);
        const srcRow = src ? findExistingRow(sheetData, src.row) : null;
        const srcCell = srcRow ? findExistingCell(srcRow, src.ref) : null;
        const style = srcCell ? srcCell.getAttribute('s') : null;
        if (style !== null) cell.setAttribute('s', style);
        if (srcRow && srcRow.getAttribute('ht') && !row.getAttribute('ht')) { row.setAttribute('ht', srcRow.getAttribute('ht')); row.setAttribute('customHeight', '1'); }
      }
    });

    if (options.meterRowColors && options.rowStyler) {
      applyMeterRowColors(worksheet, options.meterRowColors, options.rowStyler);
    }
    // 줄 높이를 바꾸고(제목 위 여백), 그 줄의 칸은 아래로 붙인다: { 8: 34 }
    if (options.rowGaps && options.rowStyler?.bottomStyle) {
      Object.entries(options.rowGaps).forEach(([rowText, height]) => {
        const rowEl = findExistingRow(sheetData, parseInt(rowText, 10));
        if (!rowEl) return;
        rowEl.setAttribute('ht', String(height));
        rowEl.setAttribute('customHeight', '1');
        getChildElementsByLocalName(rowEl, 'c').forEach((cell) => {
          const original = parseInt(cell.getAttribute('s') || '0', 10);
          cell.setAttribute('s', String(options.rowStyler.bottomStyle(Number.isFinite(original) ? original : 0)));
        });
      });
    }
    // 표시 형식을 바꿀 칸들: [{ range: 'E17:E30', code: '0.0' }]
    if (Array.isArray(options.numberFormats) && options.rowStyler?.formatStyle) {
      options.numberFormats.forEach(({ range, code }) => {
        const [fromRef, toRef] = String(range).split(':');
        const from = parseCellRef(fromRef); const to = parseCellRef(toRef || fromRef);
        if (!from || !to) return;
        for (let r = from.row; r <= to.row; r++) {
          const rowEl = findExistingRow(sheetData, r);
          if (!rowEl) continue;
          for (let c = from.col; c <= to.col; c++) {
            const cell = getChildElementsByLocalName(rowEl, 'c').find((el) => { const p = parseCellRef(el.getAttribute('r')); return p && p.col === c; });
            if (!cell) continue;
            const original = parseInt(cell.getAttribute('s') || '0', 10);
            cell.setAttribute('s', String(options.rowStyler.formatStyle(Number.isFinite(original) ? original : 0, code)));
          }
        }
      });
    }
    // 가운데(centerCells)·오른쪽(rightCells) 정렬로 맞출 칸들 (예: 'A5:B7', 'C19'): 양식에서 주변 칸과 정렬이 어긋나 있던 곳
    const alignRanges = [
      ...(Array.isArray(options.centerCells) ? options.centerCells.map((range) => ({ range, horizontal: 'center' })) : []),
      ...(Array.isArray(options.rightCells) ? options.rightCells.map((range) => ({ range, horizontal: 'right' })) : []),
    ];
    if (alignRanges.length > 0 && options.rowStyler?.alignedStyle) {
      alignRanges.forEach(({ range, horizontal }) => {
        const [fromRef, toRef] = String(range).split(':');
        const from = parseCellRef(fromRef);
        const to = parseCellRef(toRef || fromRef);
        if (!from || !to) return;
        for (let r = Math.min(from.row, to.row); r <= Math.max(from.row, to.row); r++) {
          const rowEl = findExistingRow(sheetData, r);
          if (!rowEl) continue;
          for (let c = Math.min(from.col, to.col); c <= Math.max(from.col, to.col); c++) {
            const cell = getChildElementsByLocalName(rowEl, 'c').find((el) => { const p = parseCellRef(el.getAttribute('r')); return p && p.col === c; });
            if (!cell) continue;
            const original = parseInt(cell.getAttribute('s') || '0', 10);
            cell.setAttribute('s', String(options.rowStyler.alignedStyle(Number.isFinite(original) ? original : 0, horizontal)));
          }
        }
      });
    }

    return new XMLSerializer().serializeToString(doc);
  };

  // 행/셀이 XML에 없으면 (빈 칸) 순서에 맞게 만들어 줌
  const ensureRow = (sheetData, rowNum, ns) => {
    const existing = findExistingRow(sheetData, rowNum);
    if (existing) return existing;
    const newRow = sheetData.ownerDocument.createElementNS(ns, 'row');
    newRow.setAttribute('r', String(rowNum));
    const nextRow = getChildElementsByLocalName(sheetData, 'row').find((rowEl) => {
      const n = parseInt(rowEl.getAttribute('r'), 10);
      return Number.isFinite(n) && n > rowNum;
    });
    if (nextRow) sheetData.insertBefore(newRow, nextRow);
    else sheetData.appendChild(newRow);
    return newRow;
  };

  const ensureCell = (rowEl, parsedRef, ns) => {
    const existing = findExistingCell(rowEl, parsedRef.ref);
    if (existing) return existing;
    const newCell = rowEl.ownerDocument.createElementNS(ns, 'c');
    newCell.setAttribute('r', parsedRef.ref);
    const nextCell = getChildElementsByLocalName(rowEl, 'c').find((cellEl) => {
      const p = parseCellRef(cellEl.getAttribute('r'));
      return p && p.col > parsedRef.col;
    });
    if (nextCell) rowEl.insertBefore(newCell, nextCell);
    else rowEl.appendChild(newCell);
    return newCell;
  };

  // 다른 시트가 기록지 행을 참조하는 수식: 늘어난 행만큼 밀고, 측정행 범위 끝은 확장
  const shiftCrossSheetRowRefs = (sheetData, targetSheetName, fromRow, delta, extendRangeEndFrom) => {
    const escaped = targetSheetName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const refPattern = new RegExp(`('${escaped}'|${escaped})!(\\$?[A-Z]{1,3}\\$?)(\\d+)(?::(\\$?[A-Z]{1,3}\\$?)(\\d+))?`, 'g');
    getChildElementsByLocalName(sheetData, 'row').forEach((rowEl) => {
      getChildElementsByLocalName(rowEl, 'c').forEach((cellEl) => {
        const fNode = getChildElementsByLocalName(cellEl, 'f')[0];
        if (!fNode) return;
        const formulaText = String(fNode.textContent || '');
        if (!formulaText.includes(targetSheetName)) return;
        fNode.textContent = formulaText.replace(refPattern, (full, sheetPart, col1, row1, col2, row2) => {
          const r1 = parseInt(row1, 10);
          const shift = (r) => (r >= fromRow ? r + delta : r);
          if (row2 === undefined) {
            const single = (Number.isFinite(extendRangeEndFrom) && r1 === extendRangeEndFrom) ? r1 + delta : shift(r1);
            return `${sheetPart}!${col1}${single}`;
          }
          const r2 = parseInt(row2, 10);
          const nextEnd = (Number.isFinite(extendRangeEndFrom) && r2 === extendRangeEndFrom) ? r2 + delta : shift(r2);
          return `${sheetPart}!${col1}${shift(r1)}:${col2}${nextEnd}`;
        });
      });
    });
  };

  const normalizeWorksheetPath = (targetPath) => {
    const cleaned = String(targetPath || '').trim();
    if (!cleaned) return null;
    if (cleaned.startsWith('/')) return cleaned.replace(/^\/+/, '');
    if (cleaned.startsWith('xl/')) return cleaned;
    return `xl/${cleaned.replace(/^\.?\//, '')}`;
  };

  const buildSheetPathMap = (workbookXml, relsXml) => {
    const parser = new DOMParser();
    const workbookDoc = parser.parseFromString(workbookXml, 'application/xml');
    const relsDoc = parser.parseFromString(relsXml, 'application/xml');

    if (workbookDoc.getElementsByTagName('parsererror').length > 0 || relsDoc.getElementsByTagName('parsererror').length > 0) {
      throw new Error('템플릿 메타데이터 파싱에 실패했습니다.');
    }

    const relMap = new Map();
    Array.from(relsDoc.getElementsByTagNameNS('*', 'Relationship')).forEach((rel) => {
      const id = rel.getAttribute('Id');
      const target = rel.getAttribute('Target');
      const normalized = normalizeWorksheetPath(target);
      if (id && normalized) relMap.set(id, normalized);
    });

    const sheetMap = new Map();
    Array.from(workbookDoc.getElementsByTagNameNS('*', 'sheet')).forEach((sheet) => {
      const name = sheet.getAttribute('name');
      const relId = sheet.getAttribute('r:id') || sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      if (!name || !relId) return;
      const path = relMap.get(relId);
      if (path) sheetMap.set(name, path);
    });

    return sheetMap;
  };

  // 내려받기 공통: 폴더(날짜_사업장명_#배출구)와 파일 이름을 알려 주고 저장 창을 띄운다
  const downloadExportFile = (buffer, mime, exportNames) => {
    const url = URL.createObjectURL(new Blob([buffer], { type: mime }));
    const link = document.createElement('a');
    link.href = url;
    try { if (window.stackpilotDesktop?.noteDownloadFolder) window.stackpilotDesktop.noteDownloadFolder(exportNames.folder); } catch (error) { console.error(error); }
    link.setAttribute('download', exportNames.file);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  // 공개 양식(회사 양식 파일 없이 프로그램이 직접 그리는 엑셀)으로 기록부 내보내기 — 배포용 빌드에서 사용
  // ※ 아래 두 함수는 엑셀 추출이 쓴다. 메뉴 화면은 이 컴포넌트의 아래쪽(if (!selectedSheet) return …)에서 먼저 끝나므로,
  //   그 뒤에 정의하면 메뉴 화면의 저장 목록에서 엑셀을 추출할 때 "Cannot access … before initialization" 오류가 난다 → 추출 함수보다 앞에 둔다
  // 같은 측정(같은 사업장·배출구, 날짜가 이어지는 것)의 첫날: 엑셀을 한 폴더에 모으려고 폴더 이름의 날짜로 쓴다.
  // 저장해 둔 기록부·통합시료채취기록부와 지금 적고 있는 통합시료채취기록부의 날짜를 모아, date가 든 묶음(사이가 CAMPAIGN_MAX_GAP_DAYS 이하로 이어지는 날짜들)의 첫날을 돌려준다
  const getMeasurementStartDate = (company, location, date, extraLog = null) => {
    const day = String(date || '').trim();
    if (!day || !Number.isFinite(Date.parse(day))) return day;
    const site = normalizeSiteName(company); const stack = normalizeSiteName(location);
    if (!site) return day;
    const sameSite = (c, l) => normalizeSiteName(c) === site && normalizeSiteName(l) === stack;
    const dates = new Set([day]);
    const addLog = (log) => { if (log && sameSite(log.company, log.stackName)) (log.days || []).forEach((d) => { if (d?.date) dates.add(String(d.date).trim()); }); };
    (activeUserReports || []).forEach((report) => {
      if (!report) return;
      if (report.samplingLog) addLog(report.samplingLog);
      else if (sameSite(report.company, report.location) && report.date) dates.add(String(report.date).trim());
    });
    addLog(samplingLogData); addLog(extraLog);
    const sorted = [...dates].filter((d) => Number.isFinite(Date.parse(d))).sort((a, b) => Date.parse(a) - Date.parse(b));
    // date에서 앞쪽으로, 사이가 벌어지지 않는 데까지 거슬러 올라간다
    let start = day;
    for (let i = sorted.indexOf(day) - 1; i >= 0; i -= 1) {
      if (daysBetween(sorted[i], start) > CAMPAIGN_MAX_GAP_DAYS) break;
      start = sorted[i];
    }
    return start;
  };
  // 이 기록부와 짝이 되는 통합시료채취기록부(사업장·배출구가 같은 것)의 시료번호. 없으면 빈 글자.
  // 지금 적고 있는 통합기록부를 먼저 보고, 없으면 저장해 둔 통합기록부를 최근 것부터 본다. 채취일이 같은 것을 먼저 고른다
  const getSamplingLogSampleNoForReport = (sheetId, data) => {
    const rowKeys = SHEET_TO_LOG_ROWS[sheetId];
    if (!rowKeys || !data) return '';
    const company = normalizeSiteName(data.company); const stack = normalizeSiteName(data.location);
    if (!company) return '';
    const saved = (activeUserReports || [])
      .filter((report) => report && report.samplingLog && resolveReportSheetId(report) === 'samplinglog')
      .sort((a, b) => String(b.savedAt || '').localeCompare(String(a.savedAt || '')))
      .map((report) => report.samplingLog);
    const matches = [samplingLogData, ...saved].map((raw) => { try { return sanitizeSamplingLog(raw); } catch { return null; } })
      .filter((log) => log && normalizeSiteName(log.company) === company && normalizeSiteName(log.stackName) === stack)
      .map((log) => {
        const sub = rowKeys.map((r) => SAMPLING_LOG_SUBSTANCES.find((item) => item.row === r)).find((item) => item && log.rows[String(item.row)]?.requested);
        return sub ? { no: buildSamplingLogSampleNo(log, sub), date: log.days[log.rows[String(sub.row)].dayIndex]?.date || '' } : null;
      }).filter((item) => item && item.no);
    const date = String(data.date || '').trim();
    return (matches.find((item) => date && item.date === date) || matches[0] || { no: '' }).no;
  };
  const exportOpenRecordExcel = async (sourceReport = null) => {
    try {
      const report = sourceReport && typeof sourceReport === 'object' ? sourceReport : buildReportSnapshot(selectedSheet || 'dust');
      const sheetId = resolveReportSheetId(report);
      const title = report.sheetTitle || SHEET_MENU.find((item) => item.id === sheetId)?.title || '시료채취기록부';
      const method = MOISTURE_METHODS.find((item) => item.id === (report.moistureMethod || 'auto'));
      const rows = Array.isArray(report.gasMeters) ? report.gasMeters : [];
      // 측정값이 들어간 행까지만 (계획만 채워 둔 빈 행은 뺀다)
      const meterRows = rows.slice(0, Math.max(1, getLastMeasuredMeterIdx(rows) + 1));
      // 흡입관(피토관) 길이: 고른 피토관 프리셋의 유효 길이(cm) → m
      const pitot = pitotPresets.find((item) => String(item.id) === String(report.pitotPresetId));
      const pitotLength = pitot ? parseFloat(pitot.length) : NaN;
      // 굴뚝단면 및 측정점 배열 그림: 굴뚝 안지름으로 그려 표 3의 가운데 칸에 넣는다
      let sectionPng = null;
      try {
        const svg = buildStackSectionSvg(parseFloat(report.stackDiameter), 520, 460);
        if (svg) sectionPng = await renderSvgToPng(svg, 1040, 920);
      } catch (error) {
        console.error('측정점 그림 만들기 실패:', error);
      }
      const sheets = buildRecordSheets(report, {
        methodRev: resolveMethodRev(report),
        title, isFlow: sheetId === 'flow', moistureLabel: method ? `${method.label.replace(/\s*\(.*\)$/, '')} (${method.standard})` : '', meterRows, sectionPng,
        // 사전 수분량을 흡습관법·임핀저법으로 잰 경우의 기록 (기준의 기구 이름으로)
        preMoisture: isImpingerMoistureMethod(method) ? {
          unitTitle: method.unitTitle,
          rows: method.items.map((label, i) => ({ label, initial: report.preImpinger?.impingers?.[i]?.initial, final: report.preImpinger?.impingers?.[i]?.final })),
          meterStart: report.preImpinger?.meterStart, meterEnd: report.preImpinger?.meterEnd, meterTemp: report.preImpinger?.meterTemp,
          pressure: String(report.preImpinger?.pressure ?? '').trim() !== '' ? report.preImpinger.pressure : report.atmPressure,
          orifice: report.preImpinger?.orifice, yd: getPreMoistureYd(method, report), pv: getPreMoisturePv(method, report),
          pressureLabel: method.id === 'impinger' ? '오리피스압 ΔH ÷ 13.6\nPm (mmHg)' : '가스미터압 Pm (mmHg)',
        } : null,
        probeLengthM: Number.isFinite(pitotLength) && pitotLength > 0 ? Math.round(pitotLength) / 100 : null,
        // 표 1의 r1~r5: 원형 굴뚝의 측정점 반경(m), 안쪽부터
        radii: (() => { const sp = computeSamplingPoints(report); const R = parseFloat(report.stackDiameter) / 2; return sp && !sp.rect && !sp.isCenterOnly && Number.isFinite(R) ? sp.coeffs.map((c) => (R * c).toFixed(3)) : []; })(),
      });
      const buffer = await buildWorkbook(sheets);
      downloadExportFile(buffer, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buildExportNames({ date: report.date, title, company: report.company, location: report.location, ext: 'xlsx', folderDate: getMeasurementStartDate(report.company, report.location, report.date) }));
    } catch (error) {
      console.error(error);
      alert('엑셀 저장 중 오류가 발생했습니다. 입력값을 확인해주세요.');
    }
  };

  const exportToTemplateExcel = async (sourceReport = null) => {
    if (IS_DESKTOP_BUILD) { await exportOpenRecordExcel(sourceReport); return; }
    try {
      const sourceData = sourceReport && typeof sourceReport === 'object' ? sourceReport : formData;
      // 적용 개정본: 1f가 아니면(1e) 개정 전의 식·상수·기록지 배열 그대로 뽑는다
      const exportRev = resolveMethodRev(sourceData); const is1f = exportRev !== '1e';
      const sourcePoints = Array.isArray(sourceData.points) ? sourceData.points : [];
      const sourceGasAnalyzer = Array.isArray(sourceData.gasAnalyzer) ? sourceData.gasAnalyzer : [];
      const sourceGasMeters = Array.isArray(sourceData.gasMeters) ? sourceData.gasMeters : [];
      const sourceMoistures = Array.isArray(sourceData.moistureValues) ? sourceData.moistureValues : [];
      const sourceImpingers = Array.isArray(sourceData.impingers) ? sourceData.impingers : [];
      const avg = (vals) => {
        const valid = vals.filter((v) => Number.isFinite(v));
        if (valid.length === 0) return NaN;
        return valid.reduce((acc, cur) => acc + cur, 0) / valid.length;
      };
      const toNumStrict = (v) => {
        const n = parseFloat(v);
        return Number.isFinite(n) ? n : NaN;
      };
      const avgSp = avg(sourcePoints.map((p) => toNumStrict(p?.sp)));
      const hasO2 = sourceGasAnalyzer.some((g) => Number.isFinite(parseFloat(g?.o2)));
      if (!hasO2) {
        alert('연소가스(가스분석기) O2 값이 없습니다. 엑셀의 배출가스 밀도·유속·유량은 앱 화면과 같이 가스 조성을 0%(나머지 질소)로 보고 계산합니다. 추출은 계속 진행합니다.');
      }
      const exportSheetId = (sourceReport && typeof sourceReport === 'object')
        ? resolveReportSheetId(sourceReport)
        : (activeSheet?.id || 'dust');
      const layout = EXPORT_TEMPLATE_LAYOUTS[exportSheetId] || EXPORT_TEMPLATE_LAYOUTS.dust;
      const response = await fetch(getTemplateUrlForSheet(exportSheetId));
      if (!response.ok) throw new Error('템플릿 파일을 불러오지 못했습니다.');

      const templateBuffer = await response.arrayBuffer();
      const zip = await JSZip.loadAsync(templateBuffer);

      const workbookFile = zip.file('xl/workbook.xml');
      const relsFile = zip.file('xl/_rels/workbook.xml.rels');
      if (!workbookFile || !relsFile) {
        throw new Error('템플릿 workbook 구조를 찾지 못했습니다.');
      }

      const workbookXml = await workbookFile.async('string');
      const workbookRelsXml = await relsFile.async('string');
      const sheetPathMap = buildSheetPathMap(workbookXml, workbookRelsXml);

      const requiredSheets = ['표지', '연소가스자료', '노즐산정', '수분량', '기록지(수분량자동측정기)'];
      requiredSheets.forEach((sheetName) => {
        if (!sheetPathMap.has(sheetName)) {
          throw new Error(`템플릿 시트 누락: ${sheetName}`);
        }
      });

      const updatesBySheet = new Map();
      const addUpdate = (sheetName, ref, value, styleFrom = null) => {
        if (!updatesBySheet.has(sheetName)) updatesBySheet.set(sheetName, []);
        updatesBySheet.get(sheetName).push({ ref, value, styleFrom });
      };
      // 값·수식은 그대로 두고 서식만: 다른 칸의 서식을 입히거나(styleFrom), 서식을 지운다
      const restyle = (sheetName, ref, styleFrom = null) => {
        if (!updatesBySheet.has(sheetName)) updatesBySheet.set(sheetName, []);
        updatesBySheet.get(sheetName).push({ ref, styleFrom, styleOnly: true, clearStyle: !styleFrom });
      };
      // 측정값이 들어간 행까지만 내보낸다 (조기 종료 시 계획만 채워진 빈 행이 엑셀 시간 MAX·평균에 섞이지 않게)
      const lastMeasuredIdx = getLastMeasuredMeterIdx(sourceGasMeters);
      const lastMeaningfulIdx = lastMeasuredIdx > 0
        ? lastMeasuredIdx
        : sourceGasMeters.reduce((lastIdx, meter, idx) => (
          String(meter?.pointNum || '').trim() !== '' || String(meter?.time || '').trim() !== '' ? idx : lastIdx
        ), 0);
      const gasMeters = sourceGasMeters.slice(0, Math.max(1, lastMeaningfulIdx + 1));
      const meterTemplateCapacity = layout.meterTemplateEndRow - layout.meterStartRow + 1;
      // 측정행 수는 입력한 행 수 그대로: 양식보다 많으면 행 추가, 적으면 남는 양식 행 삭제
      // 시작행만 남기면 평균 수식이 자기 자신을 참조하므로 측정행을 최소 1줄 둔다
      const meterRowsForTemplate = Math.max(2, gasMeters.length);
      const meterExtraRows = meterRowsForTemplate - meterTemplateCapacity; // 음수면 삭제된 행 수

      const recordSheet = '기록지(수분량자동측정기)';
      const filterNumber = String(sourceData.filterId || '').trim() || `${layout.filterPrefix}-1`;
      // 여과지 번호 칸(J13)에는 통합시료채취기록부의 시료번호를 적는다 (여과지 번호를 직접 적었으면 그 값). 측정번호 칸(C9)은 그대로
      const filterPaperNumber = String(sourceData.filterId || '').trim() || getSamplingLogSampleNoForReport(exportSheetId, sourceData) || filterNumber;
      const pitotSerial = String(sourceData.pitotInfo || '').trim();

      // 표지
      addUpdate('표지', 'D19', sourceData.company);
      addUpdate('표지', 'D20', sourceData.location);
      addUpdate('표지', 'D21', toExcelDateSerial(sourceData.date));
      // 누출시험 시트: 구분별 O/X, 가스미터 전·후(또는 비고)
      if (layout.leak) {
        const leak = sanitizeLeakTest(sourceData.leakTest);
        LEAK_TEST_PARTS.forEach((part, idx) => addUpdate('누출시험', `C${layout.leak.firstRow + idx}`, leak[part.key]));
        if (layout.leak.hasMeter) {
          addUpdate('누출시험', `D${layout.leak.firstRow}`, toNumber(leak.meterBefore));
          addUpdate('누출시험', `E${layout.leak.firstRow}`, toNumber(leak.meterAfter));
        } else if (layout.leak.noteCol && leak.note) {
          addUpdate('누출시험', `${layout.leak.noteCol}${layout.leak.firstRow}`, leak.note);
        }
      }

      // 누출시험 + 시료측정위치를 한 페이지로: 누출시험 표 아래에 측정위치 계산 방법과 측정점 표를 간략하게 적는다.
      // (그림과 원형굴뚝 기준표가 있는 '시료측정위치' 시트는 계산용으로만 남기고 숨긴다)
      let leakFooterRow = null;
      const nozzleMerges = [];
      let leakPositionCells = null;
      const leakMerges = [];
      if ((layout.leak || layout.leakAsPosition) && sheetPathMap.has('누출시험')) {
        const sp = computeSamplingPoints(sourceData);
        const rect = sourceData.stackShape === 'rect';
        const L = (ref, value, from) => addUpdate('누출시험', ref, value, from);
        const cols = ['A', 'B', 'C', 'D', 'E', 'F'];
        const blankRow = (row, from, skip = []) => cols.forEach((c) => { if (!skip.includes(c)) L(`${c}${row}`, null, from); });
        let r = 20;
        // 제목: 누출시험 기록부와 같은 모양의 제목 줄 (유량 기록부는 이 시트의 제목 자체를 바꾼다)
        if (layout.leakAsPosition) {
          L('A1', '시료측정위치 선정');
          // 유량 양식의 이 시트는 A~D열 4칸짜리라, 제목과 양식번호 줄을 A~F열 폭으로 넓힌다
          ['E1', 'F1', 'E2', 'F2'].forEach((ref) => L(ref, null, 'A1'));
          ['E17', 'F17'].forEach((ref) => L(ref, null, 'A17'));
          leakMerges.push('A1:F2', 'A17:F17');
        } else {
          L(`A${r}`, '시료측정위치 선정', 'A1'); blankRow(r, 'A1', ['A']); blankRow(r + 1, 'A1');
          leakMerges.push(`A${r}:F${r + 1}`);
        }
        r += 3;
        // 계산 방법 (원형·사각 모두): 엑셀에서 선택번호를 바꾸면 아래 표가 그 형태로 다시 계산된다
        L(`A${r}`, '원형 굴뚝: 직경에 따라 반경을 등면적으로 구분(1 m 이하 1, 2 m 이하 2, 4 m 이하 3, 4.5 m 이하 4, 초과 5)하고 r = R × 계수 위치에서 측정한다. 측정공이 수직 굴뚝에 있으면 단면의 1/4에 해당하는 반경상의 측정점으로 줄일 수 있고, 수평 굴뚝에 있으면 모든 측정점에서 측정한다.', 'A5');
        const methodFirst = r;
        blankRow(r, 'A5', ['A']); blankRow(r + 1, 'A5'); blankRow(r + 2, 'A5'); blankRow(r + 3, 'A5'); leakMerges.push(`A${r}:F${r + 3}`); r += 4;
        L(`A${r}`, '사각 굴뚝(최대 20점): 단면적에 따라 한 변의 길이 l 이하(1 ㎡ 이하 0.5 m, 1~4 ㎡ 0.667 m, 4 ㎡ 초과 1 m)의 4개 이상 등면적 사각형으로 나누고 각 중심에서 측정한다. 단면적 0.25 ㎡ 이하는 형태와 관계없이 단면 중심 1점.', 'A5');
        blankRow(r, 'A5', ['A']); blankRow(r + 1, 'A5'); blankRow(r + 2, 'A5'); leakMerges.push(`A${r}:F${r + 2}`);
        const methodLast = r + 2; r += 4;
        // 형태 선택 표: 선택번호(1 원형 수직 / 2 원형 수평 / 3 사각 수직 / 4 사각 수평)
        L(`A${r}`, '번호', 'A12'); L(`B${r}`, '굴뚝 형태', 'A12'); L(`C${r}`, '선택번호', 'A12');
        // (청) 플랜지는 프로그램에 없는 값이라 쓰지 않는다. 최종 샘플링 위치 = Sampling Location + Lnw
        L(`D${r}`, '전체길이 (m)', 'A12'); L(`E${r}`, '외벽+플랜지 (설치 포함) (cm)', 'A12'); L(`F${r}`, null, 'A12'); leakMerges.push(`E${r}:F${r}`);
        const selRow = r + 1; const S = `$C$${selRow}`;
        const totalDepth = toNumber(sourceData.totalStackDepth); const flangeM = toNumber(sourceData.flangeLength);
        const lengthValues = { D: totalDepth, E: flangeM === null ? 0 : flangeM * 100, F: null };
        [0, 1, 2, 3].forEach((k) => ['D', 'E', 'F'].forEach((c) => L(`${c}${selRow + k}`, k === 0 ? lengthValues[c] : null, 'B14')));
        leakMerges.push(`D${selRow}:D${selRow + 3}`, `E${selRow}:F${selRow + 3}`);
        [['원형 (수직)'], ['원형 (수평)'], ['사각 (수직)'], ['사각 (수평)']].forEach(([name], i) => { L(`A${selRow + i}`, i + 1, 'B14'); L(`B${selRow + i}`, name, 'B14'); L(`C${selRow + i}`, i === 0 ? (rect ? (sourceData.rectReduce === 'quarter' ? 3 : (sourceData.rectReduce === 'half' || sourceData.stackOrientation === 'horizontal') ? 4 : 3) : (sourceData.stackOrientation === 'horizontal' ? 2 : 1)) : null, 'B14'); });
        leakMerges.push(`C${selRow}:C${selRow + 3}`); r = selRow + 5;
        // 굴뚝 제원
        // 전체길이·Lnw는 위 표로 옮겼다. 앞의 두 칸은 고른 굴뚝 형태를 글자로 보여 준다
        L(`A${r}`, '굴뚝 형태', 'A12'); L(`B${r}`, null, 'A12'); leakMerges.push(`A${r}:B${r}`);
        ['D (m)', 'W (m, 사각)', '단면적 (㎡)', '측정점수'].forEach((text, i) => L(`${cols[i + 2]}${r}`, text, 'A12')); r += 1;
        const dimRow = r; const Dc = `$C$${dimRow}`; const Wc = `$D$${dimRow}`; const Ac = `$E$${dimRow}`; const Lnw = `$E$${selRow}`;
        L(`A${dimRow}`, { formula: `IF(${S}=4,"사각 (수평)",IF(${S}>=3,"사각 (수직)",IF(${S}=2,"원형 (수평)","원형 (수직)")))` }, 'B14'); L(`B${dimRow}`, null, 'B14'); leakMerges.push(`A${dimRow}:B${dimRow}`);
        {
          const appDiameter = toNumber(sourceData.stackDiameter);
          const fromLengths = totalDepth !== null ? totalDepth - (flangeM === null ? 0 : flangeM) : null;
          const sameAsLengths = fromLengths !== null && (appDiameter === null || Math.abs(fromLengths - appDiameter) < 0.0051);
          L(`C${dimRow}`, sameAsLengths ? { formula: `$D$${selRow}-$E$${selRow}/100` } : appDiameter, 'B14');
        }
        L(`D${dimRow}`, toNumber(sourceData.stackSide), 'B14');
        L(`E${dimRow}`, { formula: `IF(${S}>=3,${Dc}*N(${Wc}),PI()/4*${Dc}^2)` }, 'B14');
        // 구분 수: 원형은 반경 구분 수, 사각은 깊이 방향(n)·다른 변 방향(m) 구분 수
        const lim = `IF(${Ac}<=1,0.5,IF(${Ac}<=4,0.667,1))`;
        const nCirc = `IF(${Ac}<=0.25,1,IF(${Dc}>4.5,5,IF(${Dc}>4,4,IF(${Dc}>2,3,IF(${Dc}>1,2,1)))))`;
        const nRect = `IF(${Ac}<=0.25,1,MAX(2,-INT(-(${Dc}/${lim}-0.000001))))`;
        const mRect = `IF(${Ac}<=0.25,1,MAX(2,-INT(-(N(${Wc})/${lim}-0.000001))))`;
        const nCell = `$H$${dimRow}`; const mCell = `$I$${dimRow}`; // 인쇄 범위 밖 보조 칸
        // 최대 20점: 표 2대로 나눈 칸이 20칸을 넘으면 20칸 이하로 다시 나눈다 (화면 계산과 같은 식)
        const overRect = `(${nRect})*(${mRect})>20`;
        const nRectCap = `IF(${overRect},MAX(2,MIN(${nRect},10,INT(SQRT(20*${Dc}/N(${Wc}))+0.000001))),${nRect})`;
        const mRectCap = `IF(${overRect},MAX(2,MIN(${mRect},INT(20/$H$${dimRow}))),${mRect})`;
        L(`H${dimRow}`, { formula: `IF(${S}>=3,${nRectCap},${nCirc})` }, 'B14'); L(`I${dimRow}`, { formula: `IF(${S}>=3,${mRectCap},1)` }, 'B14');
        // 사각 굴뚝 측정점 축소 배수(1: 모든 측정점, 2: 수평 덕트 1/2, 4: 수직 1/4): 인쇄 범위 밖 보조 칸에 적어 엑셀에서 고칠 수 있게 한다
        const reduce = sourceData.rectReduce === 'quarter' ? 4 : sourceData.rectReduce === 'half' ? 2 : 1;
        // 인쇄 범위 밖 보조 칸에도 이름과 표 서식을 준다 (이름 없는 숫자만 떠 있지 않게)
        L(`H${dimRow - 1}`, '구분 수 n', 'A12'); L(`I${dimRow - 1}`, '구분 수 m', 'A12'); L(`J${dimRow - 1}`, '축소 배수', 'A12'); L(`J${dimRow}`, { formula: `IF(N($K$${dimRow})=1,IF(${S}=4,2,4),1)` }, 'B14');
        L(`K${dimRow - 1}`, '줄이기 (1 줄임, 0 모든 점)', 'A12'); L(`K${dimRow}`, reduce > 1 ? 1 : 0, 'B14');
        // 줄인 측정점 수: 측정공 m개는 모두 쓰고, 측정공마다 1/2은 올림(n÷2)점, 1/4은 올림(n÷4)점
        const rectCount = `IF(N($J$${dimRow})=4,-INT(-${nCell}/4)*${mCell},IF(N($J$${dimRow})=2,-INT(-${nCell}/2)*${mCell},${nCell}*${mCell}))`;
        // 단면적이 20 m²를 넘으면 측정점은 최대 20점 (ES 01114 2.4. ES 01301.1f 5.2.1은 측정점을 ES 01114 2.0에 따라 정한다)
        L(`F${dimRow}`, { formula: `IF(${Ac}<=0.25,1,IF(${S}>=3,IF(${Ac}>20,MIN(20,${rectCount}),${rectCount}),IF(${S}=2,${nCell}*4,${nCell})))` }, 'B14');
        r += 2;
        // 측정점 표: 번호 · 중심 거리 · Sampling Location · Lnw 포함 · 최종 샘플링 위치 · 반대편
        // 사각 굴뚝의 측정공은 옆면 한쪽에 줄지어 뚫는다 (시험법은 어느 면인지 정하지 않고 각 칸의 중심에서 재라고만 한다).
        // D열은 측정공에서 넣는 깊이, E열은 그 측정공이 모서리에서 얼마나 떨어져 있는지다 (원형일 때 E열은 반대편)
        // 머리말은 굴뚝 형태에 맞춰 바뀐다: 사각은 중심 거리·반대편이 없으므로 측정 여부·벽에서 거리·넣는 깊이·측정공 위치로 적는다
        L(`A${r}`, { formula: `IF(${S}>=3,"측정점 (측정공마다)","번호")` }, 'A12');
        L(`B${r}`, '중심 거리 (cm)', 'A12');
        L(`C${r}`, { formula: `IF(${S}>=3,"벽에서 거리 (cm)","Sampling Location (cm)")` }, 'A12');
        L(`D${r}`, { formula: `IF(${S}>=3,"넣는 깊이 (cm)","최종 샘플링 위치")` }, 'A12');
        L(`E${r}`, { formula: `IF(${S}>=3,"측정공 위치","반대편")` }, 'A12'); L(`F${r}`, null, 'A12'); leakMerges.push(`E${r}:F${r}`); r += 1;
        const rowsCount = Math.max(5, sp && sp.rect ? Math.min(12, Math.max(sp.perRadius, sp.lines || 0)) : 0);
        const pointFirstRow = r;
        // 실제 측정점보다 남는 빈 줄은 숨긴다 (테두리만 있는 빈 줄이 표 아래에 늘어서지 않게. 수식은 그대로라 숨기기를 풀면 다시 쓸 수 있다)
        const pointUsedRows = sp ? Math.min(rowsCount, sp.rect ? Math.max(sp.perRadius, sp.lines || 0) : sp.perRadius) : 0;
        for (let i = 1; i <= rowsCount; i++) {
          // 벽에서 가까운 점부터: 원형은 R - 계수×R, 사각은 (i - 0.5) × 깊이 ÷ n
          // 반경 구분 수(n)별 계수 표에서 i번째(벽에 가까운 순) 계수. 해당 없는 칸은 0
          const table = [[0.707], [0.866, 0.5], [0.913, 0.707, 0.408], [0.935, 0.791, 0.612, 0.354], [0.949, 0.837, 0.707, 0.548, 0.316]];
          const c = table.map((list) => list[i - 1] ?? 0);
          const coeff = `IF(${nCell}=1,${c[0]},IF(${nCell}=2,${c[1]},IF(${nCell}=3,${c[2]},IF(${nCell}=4,${c[3]},${c[4]}))))`;
          const wall = `IF(${i}>${nCell},"",IF(${Ac}<=0.25,${Dc}*50,IF(${S}>=3,(${i}-0.5)*${Dc}/${nCell}*100,(1-${coeff})*${Dc}*50)))`;
          L(`A${r}`, { formula: `IF(${i}>IF(${S}>=3,MAX(${nCell},${mCell}),${nCell}),"","# ${i}")` }, 'B14');
          L(`B${r}`, { formula: `IF(C${r}="","",ABS(${Dc}*50-C${r}))` }, 'B14');
          L(`C${r}`, { formula: wall }, 'B14');
          L(`D${r}`, { formula: `IF(C${r}="","",C${r}+${Lnw})` }, 'B14');
          L(`E${r}`, { formula: `IF(${S}>=3,IF(OR(${i}>${mCell},${Ac}<=0.25),"","측정공 ${i} : "&TEXT((${i}-0.5)*N(${Wc})/${mCell}*100,"0.00")),IF(OR(C${r}="",${Ac}<=0.25),"",${Dc}*100-C${r}+${Lnw}))` }, 'B14');
          L(`F${r}`, null, 'B14'); leakMerges.push(`E${r}:F${r}`);
          r += 1;
        }
        // 사각 굴뚝: 측정공 안내와 줄여서 잴 때의 범위
        r += 1;
        L(`A${r}`, { formula: `IF(${S}>=3,"측정공: 폭(W) 쪽 옆면에 "&${mCell}&"개, 간격 "&ROUND(${Wc}/${mCell}*100,1)&" cm (첫 측정공은 모서리에서 "&ROUND(${Wc}/${mCell}*50,1)&" cm) · 측정공마다 깊이 방향 "&${nCell}&"점","")` }, 'A5');
        blankRow(r, 'A5', ['A']); leakMerges.push(`A${r}:F${r}`); r += 1;
        L(`A${r}`, { formula: `IF(AND(${S}>=3,N($J$${dimRow})>1,${Ac}>0.25),"측정점 줄이기 (유속 분포가 대칭일 때): 측정공 "&${mCell}&"개 모두, 측정공마다 벽에서 가까운 "&-INT(-${nCell}/IF(N($J$${dimRow})=4,4,2))&"점만 측정","")` }, 'A5');
        blankRow(r, 'A5', ['A']); leakMerges.push(`A${r}:F${r}`); r += 1;
        leakPositionCells = { area: `E${dimRow}`, dimRow, selRow, pointFirstRow, pointRows: rowsCount, pointUsedRows, lastRow: r, methodFirst, methodLast, pointHide: pointUsedRows >= 1 && pointUsedRows < rowsCount ? [pointFirstRow + pointUsedRows, pointFirstRow + rowsCount - 1] : null };
        leakFooterRow = r + 1;
      }

      // 연소가스자료 (가스분석기 3회)
      for (let i = 0; i < 3; i++) {
        const gas = sourceGasAnalyzer[i] || {};
        const row = 8 + i;
        addUpdate('연소가스자료', `A${row}`, toExcelTimeFraction(gas.time));
        addUpdate('연소가스자료', `B${row}`, toNumber(gas.o2));
        addUpdate('연소가스자료', `C${row}`, toNumber(gas.co2));
        addUpdate('연소가스자료', `D${row}`, toNumber(gas.co));
        addUpdate('연소가스자료', `E${row}`, toNumber(gas.nox));
        addUpdate('연소가스자료', `F${row}`, toNumber(gas.sox));
      }

      // 노즐산정 밀도 표: 쓰지 않는 '몰수' 칸(모두 '-')을 없애고 성분 칸과 합친다
      nozzleMerges.push('A25:B25', 'A26:B26', 'A27:B27', 'A28:B28', 'A29:B29');
      // 밀도 계산식 설명(인쇄 범위 오른쪽 M21:T30): 한 줄 글자 → 제목·식·기호 표로 정리
      // 식은 H26 칸의 계산과 같게 적는다 (ΣMᵢxᵢ가 vol% 단위이므로 수분 항은 18 × Xw, 양식의 '18 × Xw/100'은 칸의 계산과 달랐다)
      {
        const subRuns = (parts) => ({ font: { sz: 11 }, runs: parts.map((x) => (Array.isArray(x) ? { t: x[0], sub: true } : { t: x })) });
        addUpdate('노즐산정', 'M21', '');
        addUpdate('계산식', 'B43', (is1f ? 'Vlc' : 'Vic') + ' = (채취 전후의 실리카겔 무게차, g) + (임핀저 내 물부피 차(mL) 또는 임핀저 무게차(g))');
        addUpdate('노즐산정', 'M24', '연소가스 밀도 계산식', 'A24');
        ['N', 'O', 'P', 'Q', 'R', 'S', 'T'].forEach((c) => addUpdate('노즐산정', `${c}24`, '', 'A24'));
        addUpdate('노즐산정', 'M25', subRuns(['γ', ['a'], ' = 1 / (22.4 × 100) × [ ( M', ['1'], 'x', ['1'], ' + M', ['2'], 'x', ['2'], ' + … + M', ['n'], 'x', ['n'], ' ) × (100 − X', ['w'], ') / 100 + 18 × X', ['w'], ' ]']), 'C26');
        ['M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T'].forEach((c) => { if (c !== 'M') addUpdate('노즐산정', `${c}25`, '', 'C26'); addUpdate('노즐산정', `${c}26`, '', 'C26'); });
        const legend = [
          [['γ', ['a']], '연소가스 밀도 (kg/Sm³)'],
          [['M', ['i']], '성분별 분자량 (g/mol)'],
          [['x', ['i']], '성분별 부피백분율 (vol%)'],
          [['X', ['w']], '수분 비율 (vol%)'],
        ];
        legend.forEach(([sym, text], i) => {
          const r = 27 + i;
          addUpdate('노즐산정', `M${r}`, subRuns(sym), 'A26');
          addUpdate('노즐산정', `N${r}`, text, 'C26');
          ['O', 'P', 'Q', 'R', 'S', 'T'].forEach((c) => addUpdate('노즐산정', `${c}${r}`, '', 'C26'));
          nozzleMerges.push(`N${r}:T${r}`);
        });
        nozzleMerges.push('M24:T24', 'M25:T26');
      }
      ['B25', 'B26', 'B27', 'B28', 'B29'].forEach((ref) => addUpdate('노즐산정', ref, null));
      // 노즐산정: 대기 조건, 피토관, 샘플러 계수
      addUpdate('노즐산정', 'B5', toNumber(sourceData.samplerId));
      addUpdate('노즐산정', 'A8', toNumber(sourceData.atmTemp));
      addUpdate('노즐산정', 'B8', toNumber(sourceData.atmPressure));
      // 피토관을 고르지 않았으면 양식에 들어 있던 예시 피토관 번호도 지운다
      addUpdate('노즐산정', 'C8', pitotSerial || null);
      // 숨긴 '피토계산' 시트는 피토관 일련번호(노즐산정 C8)를 E2로 받아 찾는다. 피토관을 고르지 않아 C8이 비면
      // 엑셀에서 E2가 0이 되어 유속별 Cp 찾기가 #N/A가 되므로, 비어 있으면 빈칸을 받게 한다
      addUpdate('피토계산', 'E2', { formula: 'IF(노즐산정!$C$8="","",노즐산정!$C$8)' });
      // 유효 길이(cm): 피토 표에서 피토관 번호로 찾는다. 유량 양식은 이 칸이 '-'로 박혀 있었다.
      // 표에 없는 피토관이면 프로그램에 등록된 길이를 쓴다
      {
        const preset = pitotPresets.find((item) => String(item.id) === String(sourceData.pitotPresetId));
        const presetLength = toNumber(preset?.length);
        addUpdate('노즐산정', 'D9', { formula: `IF($C$8="","",IFERROR(INDEX(피토!$C$2:$C$100,MATCH($C$8,피토!$A$2:$A$100,0)),${presetLength !== null ? presetLength : '""'}))` });
      }
      // 피토계수 자동 선택을 엑셀이 한다: 기준계수 0.84(E9)로 유속을 가계산(E10)하고, 그 유속으로 계수 적용표(피토계산 시트)에서 찾는다(C9).
      // (양식의 C9는 계수를 곱한 유속 G39를 보았는데, G39가 다시 C10을 보므로 C10을 수식으로 만들면 순환 참조가 된다)
      // 가계산 유속은 기록표에 측정값이 있으면 그 평균 동압·밀도로, 없으면 예비조사 값으로 (프로그램 화면과 같은 순서)
      {
        const recRef = `'${recordSheet}'!`;
        const mFirst = layout.meterStartRow + 1; const mLast = layout.meterStartRow + Math.max(1, gasMeters.length - 1);
        // 유량 기록부는 기록표를 쓰지 않으므로 항상 측정점 표의 값으로 가계산한다
        const hasRec = exportSheetId === 'flow' ? 'FALSE' : `COUNT(${recRef}E${mFirst}:E${mLast})>0`;
        addUpdate('노즐산정', 'E10', { formula: `IFERROR($E$9*(2*9.81*IF(${hasRec},${recRef}E${mLast + 1},$J$15)/IF(${hasRec},rr,$K$15))^0.5,"")` }, 'E9');
        // 계수 적용표(피토계산 B18:C25, 유속 오름차순 8줄)에서 '가계산 유속 이상인 첫 줄'의 계수를 고른다. 표의 끝을 넘으면 마지막 줄의 계수.
        // 배열식(AGGREGATE) 대신 줄마다 견주는 IF로 적는다: 엑셀에서 배열식이 빈칸으로 풀리는 일이 있었다
        {
          const rowsOfTable = [18, 19, 20, 21, 22, 23, 24, 25];
          const lastFilled = rowsOfTable.slice().reverse().reduce((rest, r) => `IF(N(피토계산!$B$${r})>0,피토계산!$C$${r},${rest})`, '""');
          const pick = rowsOfTable.slice().reverse().reduce((rest, r) => `IF(AND(N(피토계산!$B$${r})>0,$E$10<=N(피토계산!$B$${r})),피토계산!$C$${r},${rest})`, lastFilled);
          addUpdate('노즐산정', 'C9', { formula: `IF(OR($C$8="",N($E$10)<=0),"",IFERROR(${pick},""))` });
        }
        const typedCp = toNumber(sourceData.pitotFactor);
        // 표에서 못 찾으면(피토관을 고르지 않았거나 표에 없는 피토관) 프로그램에 적힌 계수를 쓴다
        addUpdate('노즐산정', 'C10', pitotSerial ? { formula: `IF(N($C$9)>0,$C$9,${typedCp ?? 0.84})` } : typedCp);
      }
      // 샘플러 ΔH@·Yd: 샘플러 표(M39:P43)에 프로그램의 값을 적고, 샘플러번호(B5)로 찾아 쓴다. 표에 없는 번호이면 값을 그대로 적는다
      {
        const samplerNo = toNumber(sourceData.samplerId);
        const dha = toNumber(sourceData.deltaHAt); const yd = toNumber(sourceData.gasMeterFactor);
        // 프로그램의 샘플러 프리셋을 엑셀의 샘플러 표(M39:P43, 5대)에 그대로 적는다 → 프리셋을 고치면 엑셀 표도 바뀐다
        const tableSamplers = samplers.slice(0, 5);
        if (tableSamplers.length > 0) {
          for (let i = 0; i < 5; i++) {
            const item = tableSamplers[i];
            addUpdate('노즐산정', `M${39 + i}`, item ? (toNumber(item.id) ?? item.id) : null);
            addUpdate('노즐산정', `N${39 + i}`, item ? extractSerialFromName(item.name) : null);
            addUpdate('노즐산정', `O${39 + i}`, item ? toNumber(item.dHAt) : null);
            addUpdate('노즐산정', `P${39 + i}`, item ? toNumber(item.yd) : null);
          }
        }
        const tableIndex = tableSamplers.length > 0
          ? tableSamplers.findIndex((item) => String(item.id) === String(sourceData.samplerId))
          : (samplerNo !== null && Number.isInteger(samplerNo) && samplerNo >= 1 && samplerNo <= 5 ? samplerNo - 1 : -1);
        if (tableIndex >= 0 && dha !== null && yd !== null) {
          // 이 기록부에 적용한 값(프리셋을 고른 뒤 직접 고쳤을 수 있다)을 그 샘플러 줄에 적는다
          addUpdate('노즐산정', `O${39 + tableIndex}`, dha);
          addUpdate('노즐산정', `P${39 + tableIndex}`, yd);
          addUpdate('노즐산정', 'F8', { formula: `IFERROR(INDEX($O$39:$O$43,MATCH($B$5,$M$39:$M$43,0)),${dha})` });
          addUpdate('노즐산정', 'G8', { formula: `IFERROR(INDEX($P$39:$P$43,MATCH($B$5,$M$39:$M$43,0)),${yd})` });
        } else {
          addUpdate('노즐산정', 'F8', dha);
          addUpdate('노즐산정', 'G8', yd);
        }
      }
      // 프로그램의 노즐 프리셋을 엑셀의 노즐표(B·C열 39행~)에 그대로 적는다 (이 창의 기록부 종류와 같은 때만: 노즐 세트는 종류별이다)
      if (exportSheetId === (selectedSheet || exportSheetId)) {
        const nozzleList = getConfiguredNozzles();
        if (nozzleList.length > 0) {
          for (let i = 0; i < layout.nozzleRows; i++) {
            addUpdate('노즐산정', `B${39 + i}`, nozzleList[i] ? nozzleList[i].num : null);
            addUpdate('노즐산정', `C${39 + i}`, nozzleList[i] ? nozzleList[i].d : null);
          }
        }
      }
      // 프로그램의 피토관 프리셋을 엑셀의 피토 표(숨긴 '피토' 시트)에 그대로 적는다 → 유속별 계수·유효 길이를 엑셀이 그 표에서 찾는다
      if (pitotPresets.length > 0 && sheetPathMap.has('피토')) {
        const PITOT_COLS = ['E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T'];
        for (let i = 0; i < 42; i++) {
          const preset = pitotPresets[i]; const r = 2 + i;
          const rows = preset ? getPitotVelocityRows(preset).slice(0, 8) : [];
          addUpdate('피토', `A${r}`, preset ? (String(preset.sn || '').trim() || null) : null);
          addUpdate('피토', `B${r}`, preset ? (String(preset.usage || '').trim() || null) : null);
          addUpdate('피토', `C${r}`, preset ? toNumber(preset.length) : null);
          addUpdate('피토', `D${r}`, preset && preset.calDate ? toExcelDateSerial(preset.calDate) : null);
          PITOT_COLS.forEach((col, k) => { const row = rows[Math.floor(k / 2)]; addUpdate('피토', `${col}${r}`, row ? (k % 2 === 0 ? row.v : row.cp) : null); });
        }
      }
      addUpdate('노즐산정', 'D15', toNumber(sourceData.traverseTmIn));
      addUpdate('노즐산정', 'F15', toNumber(sourceData.traverseTmOut));
      // 스택온도 평균: 측정점이 5개 이하이면 아래 표(G17:G21)의 평균을 엑셀이 계산한다 (6개 이상이면 표에 다 못 적으므로 값으로)
      // 6번째 지점부터(사각 굴뚝은 20점까지)는 양식의 5줄짜리 표(17~21행)에 다 못 적는다
      // → 추출 맨 끝에 20행 아래로 줄을 끼워 넣어 표를 늘린다 (엑셀의 '행 삽입'과 같게: 아래 줄과 모든 참조가 함께 밀린다).
      //   17~20행 = 1~4지점, 끼운 줄 = 5지점부터, 21행(표의 마지막 줄) = 마지막 지점. 평균 수식(17:21)은 끼운 줄까지 저절로 늘어난다
      const nozzlePointCount = Math.min(RECT_PLAN_MAX_POINTS, sourcePoints.length);
      const nozzleExtraPointRows = Math.max(0, nozzlePointCount - 5);
      addUpdate('노즐산정', 'G15', { formula: 'IFERROR(AVERAGE(G17:G21),"")' });
      // K factor의 온도비는 (가스미터 평균온도+273)/(굴뚝온도+273)이다. 양식은 (가스미터 출구)/(가스미터 입구)로 잘못 걸려 있어
      // K와 ΔH가 실제보다 크게 나왔다 (프로그램 화면의 계산은 원래 Tm/Ts를 쓴다)
      // 노즐별 예상 채취량: 프로그램의 노즐 예측표와 같은 식으로 계산한다.
      //  노즐로 들어오는 가스(유속×노즐 단면적)를 건조 기준으로 바꿔
      //   · (L)  가스미터가 가리킬 양 = …×(Tm+273)/(Ts+273)×(굴뚝 절대압/(대기압+ΔH/13.6))  (Yd로 나누지 않는다)
      //   · (SL) 표준 채취량      = …×273/(273+Ts)×(굴뚝 절대압/760)×Yd  (기록지의 '지시값 차 × Yd'와 같은 기준)
      //  양식은 (L)에 온도·압력 환산 없이 Yd를 곱하고, (SL)에는 굴뚝 압력 대신 가스미터 압력(대기압+ΔH)을 써서
      //  프로그램 화면의 예측표와 값이 달랐다 ((L)은 30% 안팎, (SL)·예상시간은 1% 안팎)
      const nozzleDryFlow = (dia) => `PI()/4*${dia}^2*$G$39*60/1000*(1-$C$15/100)`;
      const nozzleStdFlow = (dia) => `${nozzleDryFlow(dia)}*(273/(273+$G$15))*(($B$8+$I$15/13.6)/760)*$G$8`;
      for (let i = 0; i < layout.nozzleRows; i++) {
        const row = 39 + i;
        addUpdate('노즐산정', `D${row}`, { formula: `${orificeKfConstantExcel(exportRev)}*C${row}^4*$F$8*$C$10^2*(1-$C$15/100)^2*($H$8/$I$8)*((AVERAGE($D$15,$F$15)+273)/($G$15+273))*(($B$8+$I$15/13.6)/$B$8)` });
        if (exportSheetId !== 'flow') {
          addUpdate('노즐산정', `H${row}`, { formula: `${nozzleDryFlow(`C${row}`)}*$A$39*((AVERAGE($D$15,$F$15)+273)/($G$15+273))*(($B$8+$I$15/13.6)/($B$8+F${row}/13.6))` });
          addUpdate('노즐산정', `I${row}`, { formula: `${nozzleStdFlow(`C${row}`)}*$A$39` });
        }
      }
      if (exportSheetId !== 'flow') {
        // 사용 노즐의 분당 유량(SL/min)과 순위 표의 예상시간도 같은 식으로 (예상시간의 목표량은 프로그램의 목표 채취량)
        const targetVolume = toNumber(sourceData.targetVolume) > 0 ? toNumber(sourceData.targetVolume) : getDefaultTargetVolume(exportSheetId);
        addUpdate('노즐산정', 'O46', { formula: nozzleStdFlow('M46') });
        if (is1f) {
        // ES 01301.1f 식 3으로 계산한 노즐 직경(mm): 목표 채취량(SL)을 가스미터 조건의 흡입량 Vr(m³)로 바꿔 넣는다. 채취시간은 A39
        const eq3Tm = '(AVERAGE($D$15,$F$15)+273)'; const eq3Pm = '($B$8+$F$8/13.6)';
        const eq3Vr = `(${targetVolume}/1000*${eq3Tm}/273*760/${eq3Pm})`;
        // 자리: 노즐 표 위(배출가스 밀도 줄의 오른쪽)에 '이름 / 값' 두 줄짜리 작은 표로 따로 둔다.
        // 노즐 표 제목 줄에 붙여 두면 표의 굵은 바깥 테두리가 들쭉날쭉해진다
        addUpdate('노즐산정', 'H33', { font: { sz: 9, b: true }, runs: [{ t: '흡입노즐 직경 Dn (mm) · ES 01301.1f 5.2.7.1 식 3' }] }, 'A33');
        ['I33', 'J33', 'K33'].forEach((ref) => addUpdate('노즐산정', ref, '', 'A33'));
        ['I34', 'J34', 'K34'].forEach((ref) => addUpdate('노즐산정', ref, '', 'A34'));
        nozzleMerges.push('H33:K33', 'H34:K34');
        addUpdate('노즐산정', 'H34', { formula: `IFERROR(SQRT(${NOZZLE_EQ3_CONSTANT}*${eq3Vr}*${eq3Pm}/(${eq3Tm}*$C$10*$A$39*(1-$C$15/100))*SQRT($I$8*($G$15+273)/(($B$8+$I$15/13.6)*$J$15))),"")` }, 'A34');
        }
        for (let row = 51; row <= 58; row++) addUpdate('노즐산정', `Q${row}`, { formula: `IFERROR(CEILING(${targetVolume}/(${nozzleStdFlow(`O${row}`)}),1),"")` });
      }
      for (let i = 0; i < 5; i++) {
        const point = (nozzleExtraPointRows > 0 && i === 4 ? sourcePoints[nozzlePointCount - 1] : sourcePoints[i]) || {};
        const row = 17 + i;
        {
          const srcIndex = nozzleExtraPointRows > 0 && i === 4 ? nozzlePointCount - 1 : i;
          if (sourcePoints[srcIndex]) addUpdate('노즐산정', `K${row}`, `${pointLabelOf(sourcePoints[srcIndex], srcIndex)}지점`);
        }
        addUpdate('노즐산정', `G${row}`, toNumber(point.ts));
        addUpdate('노즐산정', `H${row}`, toNumber(point.tp));
        addUpdate('노즐산정', `I${row}`, toNumber(point.sp));
        addUpdate('노즐산정', `J${row}`, toNumber(point.dp));
      }
      addUpdate('노즐산정', 'A39', toNumber(sourceData.planSamplingTime));
      addUpdate('노즐산정', 'K39', toNumber(sourceData.usedNozzleNum) || toNumber(sourceData.recommendedNozzleNum));
      const exportNozzles = (sanitizeNozzleSet(getNozzleSetForSheet(exportSheetId)) || []).slice().sort((a, b) => Number(a.num) - Number(b.num));
      for (let i = 0; i < layout.nozzleRows; i++) {
        const row = 39 + i;
        // 수은·PAHs 양식에는 그 기록부의 노즐 세트를 쓴다
        const nozzle = exportNozzles[i];
        addUpdate('노즐산정', `B${row}`, nozzle ? toNumber(nozzle.num) : null);
        addUpdate('노즐산정', `C${row}`, nozzle ? toNumber(nozzle.d) : null);
      }

      // 시료측정위치: 전체 길이(m), 플랜지 길이(cm)
      addUpdate('시료측정위치', 'B34', toNumber(sourceData.totalStackDepth));
      const flangeCm = toNumber(sourceData.flangeLength);
      addUpdate('시료측정위치', 'B37', flangeCm === null ? null : flangeCm * 100);
      // 굴뚝 내경: 유량 양식은 A37이 고정값(1.1)이라 반드시 써 넣고, 직접 고친 내경도 그대로 반영
      const stackDiameterM = toNumber(sourceData.stackDiameter);
      if (stackDiameterM !== null && stackDiameterM > 0) addUpdate('시료측정위치', 'A37', stackDiameterM);
      // 누출시험·시료측정위치 시트가 있으면 그 시트의 칸을 따라간다 → 엑셀에서 길이·내경을 고치면 기록지의 내경·그림도 함께 바뀐다
      if (leakPositionCells) {
        const pos = `'${positionSheetNameOf(layout)}'!`;
        addUpdate('시료측정위치', 'B34', { formula: `${pos}D${leakPositionCells.selRow}` });
        addUpdate('시료측정위치', 'B37', { formula: `${pos}E${leakPositionCells.selRow}` });
        addUpdate('시료측정위치', 'A37', { formula: `${pos}C${leakPositionCells.dimRow}` });
      }

      // 수분량: 사전 수분량은 고른 방법대로, 사후는 임핀저 무게
      //  - 자동측정기: C5=1, B10~B14에 5회값
      //  - 임핀저법: C5=2, 예비 임핀저(C20~D23)·가스미터(A28~G28)
      const exportMoistureMethod = MOISTURE_METHODS.find((m) => m.id === sourceData.moistureMethod) || MOISTURE_METHODS.find((m) => m.id === 'auto');
      // 측정방법 표를 화면과 같은 1·2·3번으로 적고, 선택번호(C5)도 화면의 번호를 쓴다
      //   1 흡습관법 / 2 임핀저법 / 3 자동측정법 (기준 ES 01321.1~.3 순서). 양식 수식(노즐산정 C15)은 자동측정법일 때 자동측정기 평균, 그 밖엔 무게법 결과(H28)를 보게 바꾼다
      MOISTURE_METHODS.forEach((item, i) => {
        addUpdate('수분량', `A${5 + i}`, i + 1, 'A6');
        // 칸이 좁아 방법 이름만 적는다 (조항 번호는 아래 표 제목에)
        addUpdate('수분량', `B${5 + i}`, item.label.replace(/\s*\(.*\)$/, ''), 'B6');
      });
      addUpdate('수분량', 'C7', null, 'C5');
      addUpdate('수분량', 'A8', `▶ 자동측정법 (${MOISTURE_METHODS.find((item) => item.id === 'auto').standard})`);
      addUpdate('수분량', 'C5', MOISTURE_METHODS.indexOf(exportMoistureMethod) + 1);
      addUpdate('노즐산정', 'C15', { formula: `IF(수분량!C5=${MOISTURE_METHODS.findIndex((item) => item.id === 'auto') + 1},수분량!B15,수분량!H28)` });
      // 무게법 표의 제목·항목 이름·압력 칸 이름은 선택번호(C5)를 보는 수식으로 적는다
      // → 엑셀에서 번호를 바꿔도 이름이 같이 바뀐다 (1 흡습관법 / 2 임핀저법 / 3 자동측정법)
      {
        const tubeNo = MOISTURE_METHODS.findIndex((m) => m.id === 'imp2') + 1;
        const impNo = MOISTURE_METHODS.findIndex((m) => m.id === 'impinger') + 1;
        const tube = MOISTURE_METHODS[tubeNo - 1];
        const imp = MOISTURE_METHODS[impNo - 1];
        const q = (text) => `"${String(text).replace(/"/g, '""')}"`;
        const pick = (tubeText, impText, otherText) => ({ formula: `IF($C$5=${tubeNo},${q(tubeText)},IF($C$5=${impNo},${q(impText)},${typeof otherText === 'number' ? otherText : q(otherText)}))` });
        addUpdate('수분량', 'A18', pick(`▶ 흡습관법 (${tube.standard})`, `▶ 임핀저법 (${imp.standard})`, '▶ 흡습관법 · 임핀저법'));
        addUpdate('수분량', 'E19', '흡습 수분량(전후차)');
        for (let i = 0; i < 4; i++) addUpdate('수분량', `A${20 + i}`, pick(tube.items[i] || '-', imp.items[i] || '-', i + 1));
        addUpdate('수분량', 'A24', { font: { sz: 11 }, runs: [{ t: '흡습 수분의 질량 ( m' }, { t: 'a', sub: true }, { t: ' )' }] });
        // 임핀저법은 입자 샘플러로 흡입하므로 가스미터 게이지압 = 오리피스압. 흡습관법은 가스 샘플러의 가스미터압
        addUpdate('수분량', 'F26', pick('가스미터압', '오리피스압', '가스미터압'));
        addUpdate('수분량', 'G26', pick('가스미터압', '오리피스압', '가스미터압'));
      }
      // 사후 수분량(본 측정)은 항상 입자 샘플러: 가스미터압 칸은 평균 오리피스압이다
      // 사후 수분량 표의 이름도 위 표와 같은 말로
      for (let i = 0; i < layout.impingerRows; i++) addUpdate('수분량', `A${33 + i}`, `임핀저 ${i + 1}`);
      addUpdate('수분량', 'E32', '흡습 수분량(전후차)');
      // 본 측정 가스흡인량 표의 머리줄: 임핀저가 4개인 양식은 41행, 6개인 PAHs 양식은 43행
      const postMeterHeadRow = 41 + (layout.impingerRows - 4);
      addUpdate('수분량', `F${postMeterHeadRow}`, '오리피스압');
      addUpdate('수분량', `G${postMeterHeadRow}`, '오리피스압');
      if (exportMoistureMethod.id === 'auto') {
        for (let i = 0; i < 5; i++) addUpdate('수분량', `B${10 + i}`, toNumber(sourceMoistures[i]));
      } else {
        // 자동측정기 값이 있으면 참고로 남긴다 (선택은 C5=2라 임핀저 값이 적용됨)
        for (let i = 0; i < 5; i++) addUpdate('수분량', `B${10 + i}`, toNumber(sourceMoistures[i]));
      }
      // 노즐산정의 인쇄 범위 밖 보조 표 정리: 멀리 떨어진 칸(ED44)의 점 하나 때문에 시트가 오른쪽으로 끝없이 넓어졌다 → 지운다.
      // 샘플러 표는 첫 두 줄만 색이 칠해져 있었다 → 나머지 줄과 같게. 노즐 순위 표의 머리글은 위 표 머리글과 같은 색으로.
      addUpdate('노즐산정', 'ED44', null); restyle('노즐산정', 'ED44');
      ['O', 'P'].forEach((c) => [39, 40].forEach((r) => restyle('노즐산정', `${c}${r}`, `${c}41`)));
      if (exportSheetId !== 'flow') ['M', 'N', 'O', 'P', 'Q'].forEach((c) => restyle('노즐산정', `${c}50`, 'M45'));
      // 유량 양식의 보조 칸(L15 정압 mmHg, L16 가스미터온도 평균)에 이름을 붙인다
      if (exportSheetId === 'flow') { addUpdate('노즐산정', 'M15', '← 배출가스 정압 (mmHg)'); addUpdate('노즐산정', 'M16', '← 가스미터온도 평균 (℃)'); }
      // 자동측정 값이 하나도 없으면 평균이 #DIV/0!가 되던 것을 0으로 (화면의 수분량 0.00과 같게)
      addUpdate('수분량', 'B15', { formula: 'IF(COUNT(B10:B14)=0,0,AVERAGE(B10:B14))' });
      // 시료채취 후 표의 합계 줄에 이름을 붙인다 (양식은 빈칸)
      addUpdate('수분량', `A${33 + layout.impingerRows}`, '흡습 수분의 질량 (합계)', 'A24');
      ['B', 'C', 'D'].forEach((c) => addUpdate('수분량', `${c}${33 + layout.impingerRows}`, null, `${c}24`));
      // 양식의 가스 밀도(노즐산정 F26), 습윤 밀도(노즐산정 A34), 유량 양식의 수분량(계산식 O75)이
      // 자동측정기 평균(B15)이나 빈 칸(H29)만 보던 것을, 선택번호(C5)를 따르는 사전 수분량(노즐산정 C15)을 보게 한다
      // → 엑셀에서 1·2·3을 바꿔도 밀도·유속·노즐 계산이 같이 바뀐다
      addUpdate('노즐산정', 'F26', { formula: 'C15' });
      addUpdate('노즐산정', 'A34', { formula: '(C34*(100-$C$15)/100)+18/(22.4*100)*$C$15' });
      if (exportSheetId === 'flow') addUpdate('계산식', 'O75', { formula: '노즐산정!C15' });
      // 유량은 본 측정(임핀저)이 없다: 결과보고서의 수분량(이름 Xw = 기록지 J9)도 고른 방법의 사전 수분량을 보게 한다
      if (exportSheetId === 'flow') addUpdate(recordSheet, 'J9', { formula: '노즐산정!C15' });
      const preImp = sourceData.preImpinger || createEmptyPreImpinger();
      // 무게법(흡습관·임핀저) 입력이 있으면 지금 고른 방법과 상관없이 적어 둔다 → 엑셀에서 1·2로 바꿔도 값이 있다
      const preImpHasData = [preImp.meterStart, preImp.meterEnd, preImp.meterTemp, preImp.orifice]
        .concat((preImp.impingers || []).flatMap((imp) => [imp?.initial, imp?.final]))
        .some((value) => String(value ?? '').trim() !== '');
      {
        // 흡습관법(1)은 흡습관 2개와 가스 샘플러(보정계수·습식이면 포화수증기압), 임핀저법(2)은 임핀저 4개와 입자 샘플러(노즐산정 G8)
        const tubeMethod = MOISTURE_METHODS.find((m) => m.id === 'imp2');
        const tubeNo = MOISTURE_METHODS.indexOf(tubeMethod) + 1;
        const tubeYd = getPreMoistureYd(tubeMethod, sourceData);
        const tubePv = Math.round(getPreMoisturePv(tubeMethod, sourceData) * 100) / 100;
        addUpdate('수분량', 'E24', { formula: `IF($C$5=${tubeNo},SUM(E20:F21),SUM(E20:F23))` });
        // 흡습관법의 가스 샘플러 보정계수(J28)와 습식 가스미터 여부(K28: 1이면 습식)는 인쇄 범위 밖 보조 칸에 적는다
        addUpdate('수분량', 'J27', '가스샘플러 Yd'); addUpdate('수분량', 'K27', '습식 가스미터(1)'); addUpdate('수분량', 'L27', '포화수증기압(mmHg)');
        addUpdate('수분량', 'J28', Number.isFinite(tubeYd) ? tubeYd : 1);
        addUpdate('수분량', 'K28', tubePv > 0 ? 1 : 0);
        addUpdate('수분량', 'L28', { formula: 'IF(AND($K$28=1,ISNUMBER(D28)),4.5812*10^(7.5*D28/(237.3+D28)),0)' });
        addUpdate('수분량', 'C28', { formula: `IF($C$5=${tubeNo},(B28-A28)*$J$28,(B28-A28)*노즐산정!G8)` });
        // 자료가 없으면 0으로 (#DIV/0!이 노즐산정·계산식 전체로 번지지 않게)
        addUpdate('수분량', 'H28', { formula: `IF(OR(N(C28)=0,N(E24)=0),0,22.4/18*E24/(C28*(273/(273+D28))*((E28+G28-IF($C$5=${tubeNo},$L$28,0))/760)+22.4/18*E24)*100)` });
      }
      if (preImpHasData) {
        for (let i = 0; i < 4; i++) {
          const imp = (preImp.impingers || [])[i] || {};
          // 아래 사후 수분량 표의 무게 칸과 같은 서식(가운데 정렬)으로 적는다
          addUpdate('수분량', `C${20 + i}`, toNumber(imp.initial), 'C33');
          addUpdate('수분량', `D${20 + i}`, toNumber(imp.final), 'D33');
        }
        const preOrifice = toNumber(preImp.orifice);
        addUpdate('수분량', 'A28', toNumber(preImp.meterStart));
        addUpdate('수분량', 'B28', toNumber(preImp.meterEnd));
        addUpdate('수분량', 'D28', toNumber(preImp.meterTemp));
        addUpdate('수분량', 'E28', toNumber(preImp.pressure) ?? toNumber(sourceData.atmPressure));
        addUpdate('수분량', 'F28', preOrifice);
        addUpdate('수분량', 'G28', { formula: 'IFERROR(F28/13.6,0)' });
      } else {
        // 사전 측정 자료가 없으면 본 측정(기록지)의 가스미터 값을 따라간다 (아래 '본 측정시 가스흡인량' 줄과 같은 칸)
        {
          const recRef = `'${recordSheet}'!`;
          const mFirst = layout.meterStartRow; const mLast = layout.meterStartRow + Math.max(1, gasMeters.length - 1);
          addUpdate('수분량', 'A28', { formula: `${recRef}G${mFirst}` });
          addUpdate('수분량', 'B28', { formula: `MAX(${recRef}G${mFirst}:G${mLast})` });
          addUpdate('수분량', 'D28', { formula: `${recRef}H${mLast + 1}` });
          addUpdate('수분량', 'E28', { formula: '노즐산정!B8' });
          addUpdate('수분량', 'F28', { formula: `${recRef}F${mLast + 1}` });
        }
        addUpdate('수분량', 'G28', { formula: 'IFERROR(F28/13.6,0)' });
      }
      for (let i = 0; i < layout.impingerRows; i++) {
        const imp = sourceImpingers[i] || {};
        addUpdate('수분량', `C${33 + i}`, toNumber(imp.initial));
        addUpdate('수분량', `D${33 + i}`, toNumber(imp.final));
        addUpdate('수분량', `E${33 + i}`, { formula: `D${33 + i}-C${33 + i}` });
      }

      // 기록지: 머리글 (계산 셀은 양식 수식을 그대로 두고 입력 셀만 기록)
      addUpdate(recordSheet, 'C5', { formula: '표지!D19' });
      addUpdate(recordSheet, 'C6', { formula: '표지!D20' });
      addUpdate(recordSheet, 'C7', String(sourceData.sampler || '').trim() ? `${spaceKoreanName(sourceData.sampler)} (인)` : null);
      addUpdate(recordSheet, 'C8', { formula: '표지!D21' });
      if (is1f) {
      // ── ES 01301.1f(2026 개정) 표기 ──
      // 기록지 머리칸: 표 1 '먼지시료채취 기록지 (예)'의 항목 이름을 따른다 (흡인 → 흡입, 피토우관 → 피토관 등)
      //  - '오리피스미터 ΔH' 칸은 '오리피스미터계수(ΔH@)'로 바뀌었다 → 샘플러의 ΔH@(노즐산정 F8)를 적는다.
      //    (평균 오리피스 압차는 아래 표의 평균 줄에 그대로 있다. 이 칸을 읽는 수식은 없다)
      //  - 'K factor' → '오리피스상관계수(Kf)', '기압' → '건식가스미터 기압', '측정공 위치의 기압' → '측정공 기압'
      [['A5', ' 사업장명 :'], ['H5', ' 피토관계수 (Cp) : '], ['H7', ' 건식가스미터 기압\n (mmHg) :'], ['H8', ' 측정공 기압 (mmHg) : '],
        ['A10', ' 오리피스미터계수\n (ΔH@) :'], ['H10', ' 흡입관 길이 (m) :'], ['E11', '내경 (m)'], ['H11', ' 흡입노즐 직경 (cm) :'],
        ['A12', ' 오리피스상관계수\n (Kf) :'], ['A13', ' 등속흡입계수 (%) :']].forEach(([ref, text]) => addUpdate(recordSheet, ref, text));
      addUpdate(recordSheet, 'C10', { formula: 'IF(N(노즐산정!$F$8)>0,노즐산정!$F$8,"")' });
      // 노즐산정: 피토관·오리피스상관계수·밀도 기호
      [['C6', '피토관 선택/계수'], ['D37', 'Kf'], ['J7', 'ρo'], ['K7', 'ρ'], ['A33', '배출가스밀도 (ρo)'], ['C33', 'ρd']].forEach(([ref, text]) => addUpdate('노즐산정', ref, text));
      // 계산식: 줄 머리 기호, 등속흡입계수 식(식 5)은 흡입노즐 단면적을 mm²로, 상수는 1.667×10⁶으로 적는다
      //  (1e는 cm²와 1.667×10⁴. 값은 같다: 단면적이 100배가 되고 상수도 100배)
      [['A24', 'ρ ='], ['A35', 'v ='], ['A46', 'Vlc ='], ['A49', ' 등속흡입계수 계산 (I factor) (%)'], ['R58', '1.667×10⁶']].forEach(([ref, text]) => addUpdate('계산식', ref, text));
      if (exportSheetId !== 'flow') { // 유량 기록부는 등속흡입계수 묶음을 숨긴다
        addUpdate('계산식', 'K59', { formula: 'IFERROR(PI()/4*(Dn*10)^2,"")' });
        addUpdate('계산식', 'T58', { formula: '((B58*(0.00346*E58+G58*(K58+M58/13.6)/I58))/(E59*G59*I59*K59))*1667000' });
      }
      if (exportSheetId === 'dust') addUpdate('계산식', 'A97', 'Cd =');
      }
      // 적용한 K factor: 프로그램에서 실제로 쓴 값을 적는다 (노즐산정 표의 K는 노즐별 계산값, 여기는 현장에서 적용한 값).
      // 프로그램에 K가 없으면 양식의 수식(노즐산정 표에서 사용노즐로 찾기)을 그대로 둔다
      if (toNumber(sourceData.kFactor) !== null) addUpdate(recordSheet, 'C12', toNumber(sourceData.kFactor));
      // 유량 기록부: 배출가스 정압은 측정점 표의 평균 정압(노즐산정 I15, mmH2O)을 쓴다 → 아래 칸(mmHg)은 이것을 13.6으로 나눈 값
      if (exportSheetId === 'flow') addUpdate(recordSheet, 'J14', { formula: '노즐산정!I15' });
      // 사용한 흡인노즐 직경(cm): 프로그램에 적힌 직경(mm)을 적는다. 양식은 노즐번호로 양식의 노즐표에서 찾는데,
      // 사용자가 노즐 직경을 고쳐 쓰면 양식 표와 달라 등속흡인계수가 프로그램과 달라졌다. 직경이 없으면 양식의 수식을 둔다
      if (toNumber(sourceData.nozzleDiameter) !== null && toNumber(sourceData.nozzleDiameter) > 0) addUpdate(recordSheet, 'J11', Math.round(toNumber(sourceData.nozzleDiameter) * 1000) / 10000);
      // 유량 기록부: 유속은 측정점(예비조사 표)의 평균 동압으로 계산한다 (프로그램 화면과 같게; 양식은 기록표의 동압을 보았다)
      if (exportSheetId === 'flow') addUpdate('계산식', 'E35', { formula: '노즐산정!J15' });
      addUpdate(recordSheet, 'C9', filterNumber);
      addUpdate(recordSheet, 'J13', filterPaperNumber);
      addUpdate(recordSheet, 'B14', sourceData.standardO2 ? toNumber(sourceData.standardO2) : null);
      // 사각 굴뚝: 단면적은 깊이 × 폭 (양식은 원형 π/4·D²)
      if (leakPositionCells) addUpdate(recordSheet, 'G12', { formula: `'${positionSheetNameOf(layout)}'!${leakPositionCells.area}` });
      // 연도내경도 누출시험·시료측정위치 시트의 내경 칸을 직접 읽는다 (숨겨 두던 옛 '시료측정위치' 시트는 지운다)
      if (leakPositionCells) addUpdate(recordSheet, 'G11', { formula: `'${positionSheetNameOf(layout)}'!C${leakPositionCells.dimRow}` });
      else if (sourceData.stackShape === 'rect' && Number.isFinite(calcStackArea(sourceData))) addUpdate(recordSheet, 'G12', { formula: `G11*${toNumber(sourceData.stackSide)}` });
      if (toNumber(sourceData.filterInitial) !== null) addUpdate(recordSheet, 'D14', toNumber(sourceData.filterInitial));
      if (toNumber(sourceData.filterFinal) !== null) addUpdate(recordSheet, 'F14', toNumber(sourceData.filterFinal));

      // 기록지: 측정행 (양식 예시값을 지우고 기록)
      const meterColumns = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'K', 'P'];
      for (let i = 0; i < meterRowsForTemplate; i++) {
        const row = layout.meterStartRow + i;
        meterColumns.forEach((col) => addUpdate(recordSheet, `${col}${row}`, null));
      }
      // 기록지 B열(시료채취 시간)은 누적 분. 앱 입력이 구간(5,5,5…)이면 누적으로 변환, 이미 누적(5,10,15…)이면 그대로
      const meterTimeValues = gasMeters.slice(1).map((m) => parseFloat(m?.time)).filter((v) => Number.isFinite(v) && v > 0);
      // 같은 시간이 연달아 있어도(5,10,10,15) 누적으로 본다
      // 모두 같은 값(5,5,5…)이면 구간 시간이다
      const isCumulativeMeterTime = isCumulativeMinutes(meterTimeValues);
      let runningMinutes = 0;
      gasMeters.forEach((meter, idx) => {
        const row = layout.meterStartRow + idx;
        const rawMinutes = toNumber(meter.time);
        let cellMinutes = rawMinutes;
        if (idx > 0 && rawMinutes !== null && !isCumulativeMeterTime) {
          runningMinutes = Math.round((runningMinutes + rawMinutes) * 100) / 100;
          cellMinutes = runningMinutes;
        }
        // 채취점 번호는 숫자로 (글자로 넣으면 엑셀에서 '텍스트 형식의 숫자'로 표시된다)
        addUpdate(recordSheet, `A${row}`, /^\d+$/.test(String(meter.pointNum || '').trim()) ? Number(meter.pointNum) : (meter.pointNum || (idx === 0 ? '시작' : '')));
        // 구간 시간으로 적었으면 구간 값을 인쇄 범위 밖 Q열에 두고, 누적 시간은 엑셀이 더한다
        if (idx > 0 && rawMinutes !== null && !isCumulativeMeterTime) {
          addUpdate(recordSheet, `Q${row}`, rawMinutes);
          addUpdate(recordSheet, `B${row}`, { formula: `B${row - 1}+Q${row}` });
        } else addUpdate(recordSheet, `B${row}`, idx === 0 ? 0 : cellMinutes);
        addUpdate(recordSheet, `C${row}`, toNumber(meter.vacuum));
        addUpdate(recordSheet, `D${row}`, toNumber(meter.stackTemp));
        addUpdate(recordSheet, `E${row}`, toNumber(meter.dp));
        // 오리피스 압차: 앱 화면과 같은 값(K계수 × 동압, 없으면 직접 입력값)을 쓴다.
        // 빈칸으로 두면 양식의 F열 수식까지 지워져 등속흡인율이 #DIV/0!가 된다
        const exportK = toNumber(sourceData.kFactor);
        const exportDp = toNumber(meter.dp);
        const orifice = exportK !== null && exportDp !== null
          ? exportK * exportDp
          : toNumber(meter.pressure);
        // K factor(C12) × 동압을 엑셀이 계산한다. K가 없으면 직접 입력한 값을 적는다
        addUpdate(recordSheet, `F${row}`, idx > 0 && exportK !== null && exportDp !== null
          ? { formula: `IF(OR(E${row}="",N($C$12)=0),${orifice ?? '""'},$C$12*E${row})` }
          : orifice);
        addUpdate(recordSheet, `G${row}`, toNumber(meter.volume));
        addUpdate(recordSheet, `H${row}`, toNumber(meter.tmIn));
        addUpdate(recordSheet, `I${row}`, toNumber(meter.tmOut));
        addUpdate(recordSheet, `K${row}`, toNumber(meter.impingerTemp));
        const rowSp = toNumber(meter.sp);
        // 정압을 줄마다 적지 않았으면 예비조사 평균 정압(노즐산정 I15)을 따라간다
        addUpdate(recordSheet, `P${row}`, rowSp !== null ? rowSp : (Number.isFinite(avgSp) ? { formula: 'IFERROR(노즐산정!$I$15+0,"")' } : null));
      });
      // ── 양식 자체의 수식 오류 보정 ──
      // 1) 표준산소 환산: 표준산소농도(Os)가 있으면 보정하고, 없으면 보정하지 않는다 (실측 산소 Oa가 없으면 계산할 수 없어 빈칸)
      //    - 농도 DC: 양식에는 설명과 달리 (21-4)/(21-5)로 숫자가 박혀 있어 Os·Oa와 무관한 값이 나왔다
      //    - 유량 Q = Qa ÷ (21-Os)/(21-Oa): 양식은 Os가 비면 0%로 보고 계산해 표준산소가 없는데도 유량이 줄어들었다
      const o2Cells = layout.o2 || O2_CALC_CELLS_A;
      //    - 결과 칸은 그 줄에 보이는 칸(G: Qa·Ca, I: 21, K: Os·Oa)만으로 계산한다 → 보이는 인자를 고치면 결과가 따라 바뀐다
      const o2Block = (ref, op) => {
        const r = parseCellRef(ref).row;
        addUpdate('계산식', `K${r}`, { formula: 'IF(Os="","",Os)' });
        addUpdate('계산식', `K${r + 1}`, { formula: 'IF(Oa="","",Oa)' });
        const ratio = `((I${r}-K${r})/(I${r + 1}-K${r + 1}))`;
        addUpdate('계산식', ref, { formula: `IF(K${r}="",G${r},IF(K${r + 1}="","",G${r}${op}${ratio}))` });
      };
      o2Block(o2Cells.dcCell, '*');
      o2Cells.qCells.slice(0, 1).forEach((ref) => o2Block(ref, '/'));
      // 묶음 제목의 단위 Sm3/hr: 3을 위첨자로 (바로 위 '배출가스 유량 계산 (Sm³/hr)'과 같게)
      (o2Cells.flowBlocks || []).slice(0, 1).forEach(([titleRow]) => addUpdate('계산식', `A${titleRow}`, { font: { sz: 11, bold: true }, runs: [{ t: ' 표준산소 환산 배출가스 유량 (Sm' }, { t: '3', sup: true }, { t: '/hr)' }] }));
      if (sheetPathMap.has('먼지측정결과보고서')) {
        // 결과보고서: 표준산소가 없으면 '보정 제외'로 적고 표준산소농도는 '-' (빈 칸을 가리키면 엑셀은 0으로 보여 준다)
        addUpdate('먼지측정결과보고서', 'C10', { formula: 'IF(Oa="","-",Oa)' });
        addUpdate('먼지측정결과보고서', 'G10', { formula: 'IF(Os="","-",Os)' });
        addUpdate('먼지측정결과보고서', 'E12', { formula: 'IF(Os="","바.먼지농도(보정 제외) :","바.표준산소환산먼지농도 :")' });
        addUpdate('먼지측정결과보고서', 'A13', { formula: 'IF(Os="","사. 측정유량(표준산소 보정 제외) :","사. 표준산소환산 측정유량 :")' });
      }
      // 2) 가스분석기 O2·CO2가 없을 때: 양식은 평균(빈칸)·ROUND("")에서 #VALUE!/#DIV/0!가 나 밀도·유속·유량·노즐 계산 전체가
      //    오류가 된다 → 앱 화면과 같이 조성을 0%(나머지 N2)로 보고 계산한다. 연소가스자료의 평균 칸은 빈칸으로 둔다
      // 연소가스 시트 오른쪽(H1:K3)에 양식의 빈 색칠 칸이 남아 있었다(값도 없고 어디서도 쓰지 않는다) → 색을 지운다
      ['H', 'I', 'J', 'K'].forEach((c) => [1, 2, 3].forEach((r) => restyle('연소가스자료', `${c}${r}`)));
      // O2 평균도 다른 칸처럼 반올림하지 않는다 (양식은 ROUND(…,2)). 표시는 표시 형식(소수 둘째 자리)으로 맞추고, 계산에는 그대로 쓴다 — 맺음은 결과에서 한 번
      addUpdate('연소가스자료', 'B5', { formula: 'IF(COUNT(B8:B10)=0,"",AVERAGE(B8:B10))' });
      // C5:F5는 첫 측정값(8행)이 비면 나머지가 있어도 빈칸이 되어, 밀도 계산이 CO2 0%로 조용히 바뀌었다 → 값이 하나라도 있으면 평균.
      // 양식에서는 C5를 주인으로 한 공유 수식 묶음이므로 네 칸을 모두 직접 써서 묶음이 깨지지 않게 한다
      ['C', 'D', 'E', 'F'].forEach((col) => addUpdate('연소가스자료', `${col}5`, { formula: `IF(COUNT(${col}8:${col}10)=0,"",AVERAGE(${col}8:${col}10))` }));
      // 최대·최소도 같은 기준으로 (첫 측정값이 비면 평균만 나오고 최대·최소는 빈칸이 되지 않게)
      ['B', 'C', 'D', 'E', 'F'].forEach((col) => {
        addUpdate('연소가스자료', `${col}6`, { formula: `IF(COUNT(${col}8:${col}42)=0,"",MAX(${col}8:${col}42))` });
        addUpdate('연소가스자료', `${col}7`, { formula: `IF(COUNT(${col}8:${col}42)=0,"",MIN(${col}8:${col}42))` });
      });
      // 건조가스 분자량: 아래 조성 표(O2·CO2·CO·N2)의 합으로 계산한다 (프로그램 화면과 같은 식).
      // 양식은 둘째 자리로 반올림한 O2와 CO를 뺀 조성으로 따로 계산해 K factor가 화면과 소수 끝자리에서 달랐다
      addUpdate('노즐산정', 'H8', { formula: '$G$26/100' });
      addUpdate('노즐산정', 'D26', { formula: 'IFERROR(AVERAGE(연소가스자료!B8:B10),0)' });
      addUpdate('노즐산정', 'D27', { formula: 'IFERROR(AVERAGE(연소가스자료!C8:C10),0)' });
      // CO는 ppm으로 적으므로 vol%로는 /10000 (양식은 /1000), 분자량은 28 (양식은 38로 적혀 있었다)
      addUpdate('노즐산정', 'D28', { formula: 'IFERROR(AVERAGE(연소가스자료!D8:D10)/10000,0)' });
      addUpdate('노즐산정', 'C28', 28);
      // 2) 여과지 홀더 온도(J열)는 입력 칸이 없어 평균이 #DIV/0!로 찍힌다 → 값이 없으면 빈칸
      {
        const firstRow = layout.meterStartRow;
        const lastRow = layout.meterStartRow + Math.max(1, gasMeters.length - 1);
        addUpdate(recordSheet, `J${lastRow + 1}`, { formula: `IFERROR(AVERAGE(J${firstRow}:J${lastRow}),"")` });
        // 가스시료채취량: 회사 양식대로 가스미터 지시값 차 × 보정계수 Yd (실제 부피). 표준 채취량·등속흡입계수·먼지농도가 이 칸을 쓴다
        addUpdate(recordSheet, `G${lastRow + 1}`, { formula: `((MAX(G${firstRow}:G${lastRow})-MIN(G${firstRow}:G${lastRow}))/1000)*노즐산정!G8` });
        // 인쇄 범위 밖 줄별 계산 칸(L~Q열) 정리: 양식에는 빨간 글씨 메모('26년 추가'), 정압 열만 다른 색·빨간 글씨,
        // 이름 없는 평균 칸, 머리글 없는 색칠 칸이 남아 있었다 → 다른 열과 같은 서식으로 맞추고 이름을 붙인다
        const headRow = firstRow - 2;
        addUpdate(recordSheet, `P${headRow - 1}`, null); restyle(recordSheet, `P${headRow - 1}`);
        addUpdate(recordSheet, `P${headRow}`, '배출가스 정압\n(mmH2O)', `N${headRow}`); restyle(recordSheet, `P${headRow + 1}`, `N${headRow + 1}`);
        for (let row = firstRow; row <= lastRow; row++) restyle(recordSheet, `P${row}`, `L${row}`);
        addUpdate(recordSheet, `O${lastRow + 1}`, '평균 (mmH2O)', `M${lastRow}`); restyle(recordSheet, `P${lastRow + 1}`, `L${lastRow}`);
        addUpdate(recordSheet, `O${lastRow + 2}`, '평균 (mmHg)', `M${lastRow}`); restyle(recordSheet, `P${lastRow + 2}`, `N${lastRow}`);
        // 구간 시간 열(Q): 구간 시간으로 적은 기록에만 쓴다 → 그때만 머리글과 테두리를 두고, 아니면 양식에 남은 색을 지운다
        const intervalTimes = firstRow + 1 <= lastRow && !isCumulativeMeterTime;
        for (let row = headRow; row <= lastRow + 2; row++) restyle(recordSheet, `Q${row}`);
        if (intervalTimes) {
          addUpdate(recordSheet, `Q${headRow}`, '구간 시간\n(분)', `N${headRow}`); restyle(recordSheet, `Q${headRow + 1}`, `N${headRow + 1}`);
          for (let row = firstRow; row <= lastRow; row++) restyle(recordSheet, `Q${row}`, `M${row}`);
        }
        for (let row = firstRow + 1; row <= lastRow; row++) {
          addUpdate(recordSheet, `L${row}`, { formula: `((273+AVERAGE($D$${firstRow + 1}:D${row}))*((0.00346*O${row}+((G${row}-$G$${firstRow})*노즐산정!$G$8/1000)/(273+AVERAGE($H$${firstRow + 1}:I${row}))*(Pa+AVERAGE($F$${firstRow + 1}:F${row})/13.6)))/((Pa+Ps)*B${row}*M${row}*(PI()/4)*Dn^2))*16670` });
        }
      }
      // 3) 피토관을 고르지 않으면 흡인관 길이(J10)가 #VALUE!로 찍힌다 → 빈칸
      addUpdate(recordSheet, 'J10', { formula: 'IFERROR(노즐산정!D9/100,"")' });

      // 측정점(채취점)이 바뀔 때마다 행 배경색을 바꿔 구분
      const meterRowColors = [];
      {
        let colorIdx = -1;
        let lastPoint = null;
        gasMeters.forEach((meter, idx) => {
          if (idx === 0) return;
          const point = String(meter.pointNum || '').trim();
          if (point !== lastPoint) { colorIdx += 1; lastPoint = point; }
          meterRowColors.push({ row: layout.meterStartRow + idx, colorIdx: Math.max(0, colorIdx) });
        });
      }
      const stylesFile = zip.file('xl/styles.xml');
      const rowStyler = stylesFile ? createMeterRowStyler(await stylesFile.async('string')) : null;

      if (sheetPathMap.has('먼지측정결과보고서')) {
        addUpdate('먼지측정결과보고서', 'C5', sourceData.company);
        addUpdate('먼지측정결과보고서', 'C6', sourceData.location);
        addUpdate('먼지측정결과보고서', 'A17', sourceData.remarks);
        // 연료사용량: 양식에 견본 숫자(480, 320 L/hr)가 박혀 있어 모든 보고서에 그대로 찍혔고,
        // '최대배출가스유량'도 그 숫자로 계산되었다 → 칸을 비우고, 두 칸을 직접 적었을 때만 계산되게 한다
        addUpdate('먼지측정결과보고서', 'C7', null);
        addUpdate('먼지측정결과보고서', 'G7', null);
        addUpdate('먼지측정결과보고서', 'G14', { formula: 'IF(AND(N(C7)>0,N(G7)>0),Qa*C7/G7,"")' });
        // 기록부 종류에 맞는 보고서: 양식은 어느 기록부나 '먼지측정 결과보고서'에 먼지농도·등속계수 줄이 있어서,
        // 여과지 무게가 없는 금속·수은·PAHs는 먼지농도가 0.0으로, 시료채취가 없는 유량은 #DIV/0!로 찍혔다
        //  - 제목을 기록부 종류에 맞춘다  - 먼지농도 줄(12행)은 먼지 기록부에만 둔다(나머지는 아래 반복문에서 숨김)
        //  - 유량은 등속계수 칸도 비운다  - 줄을 뺀 만큼 항목 기호(가나다)를 당긴다
        const reportTitle = { metal: '금속 시료채취 결과보고서', mercury: '수은 시료채취 결과보고서', pahs: 'PAHs 시료채취 결과보고서', flow: '유량측정 결과보고서' }[exportSheetId];
        if (reportTitle) addUpdate('먼지측정결과보고서', 'A1', reportTitle);
        // 표지 제목: 금속은 먼지 양식을 같이 써서 '배출가스 중 먼지 측정'으로 나왔다 (수은·PAHs·유량은 각 양식에 제 이름이 있다)
        if (exportSheetId === 'metal') addUpdate('표지', 'A10', '배출가스 중 금속 측정');
        if (exportSheetId !== 'dust') {
          ['C12', 'G12'].forEach((ref) => addUpdate('먼지측정결과보고서', ref, null));
          const isFlowReport = exportSheetId === 'flow';
          if (isFlowReport) ['E11', 'G11', 'H11'].forEach((ref) => addUpdate('먼지측정결과보고서', ref, null));
          const [flowMark, maxMark] = isFlowReport ? ['라', '마'] : ['마', '바'];
          addUpdate('먼지측정결과보고서', 'A13', { formula: `IF(Os="","${flowMark}. 측정유량(표준산소 보정 제외) :","${flowMark}. 표준산소환산 측정유량 :")` });
          addUpdate('먼지측정결과보고서', 'A14', `${maxMark}. 실측치를 이용한 최대배출가스유량 :`);
        }
      }

      for (const [sheetName, updates] of updatesBySheet.entries()) {
        const sheetPath = sheetPathMap.get(sheetName);
        if (!sheetPath) continue;
        const file = zip.file(sheetPath);
        if (!file) {
          throw new Error(`시트 파일 누락: ${sheetName} (${sheetPath})`);
        }
        const xml = await file.async('string');
        const patched = patchWorksheetXml(
          xml,
          updates,
          sheetName === recordSheet
            ? {
                expandMeterRowsTo: meterExtraRows > 0 ? meterRowsForTemplate : undefined,
                shrinkMeterRowsTo: meterExtraRows < 0 ? meterRowsForTemplate : undefined,
                layout,
                meterRowColors,
                rowStyler,
                // 동압은 소수 첫째 자리로 (측정 행과 평균)
                numberFormats: [{ range: `E${layout.meterStartRow}:E${layout.meterStartRow + meterRowsForTemplate}`, code: '0.0' }],
              }
            : {
                ...(meterExtraRows !== 0
                  ? {
                      shiftRefsToSheet: recordSheet,
                      shiftRefsFromRow: layout.meterTemplateEndRow + 1,
                      shiftRefsDelta: meterExtraRows,
                      extendRangeEndFrom: layout.meterTemplateEndRow,
                    }
                  : {}),
                // 수분량 시트: 측정방법이 세 줄이 되었으므로 선택번호 칸도 세 줄로 합친다
                // 측정방법 표가 한 줄 늘어 바로 아래 제목과 붙었으므로, 제목 줄을 높여 다른 제목들처럼 위에 여백을 둔다
                ...(sheetName === '노즐산정' && nozzleMerges.length ? { addMerges: nozzleMerges, removeMerges: ['M21:T25', 'M27:T27', 'M28:T28', 'M29:T29', 'M30:T30'] } : {}),
                ...(sheetName === '누출시험' && leakMerges.length ? { addMerges: leakMerges, ...(layout.leakAsPosition ? { removeMerges: ['A1:D2', 'A17:D17'] } : {}) } : {}),
                ...(sheetName === '수분량' ? { removeMerges: ['C5:C6'], addMerges: ['C5:C7', `A${33 + layout.impingerRows}:D${33 + layout.impingerRows}`], rowGaps: { 8: 38 } } : {}),
                rowStyler,
                centerCells: EXPORT_CENTER_CELLS(layout)[sheetName] || [],
                // 결과보고서의 산소 농도 칸: 값이 없으면 '-'(글자)가 왼쪽에 붙으므로, 숫자처럼 단위 '(%)' 옆에 오게 오른쪽 정렬
                rightCells: sheetName === '먼지측정결과보고서' ? ['C10', 'G10'] : [],
                ...(sheetName === '노즐산정' ? { numberFormats: [{ range: 'J15:J21', code: '0.0' }, { range: 'A34:A34', code: '0.000' }] } : {}),
              }
        );
        // 유량 양식은 수분량 시트의 무게법 표(18~29행)를 숨겨 두었다 → 흡습관법·임핀저법을 골랐으면 그 표를 보이게 한다
        // (그 아래 '시료채취 후' 표는 유량에 해당 없으므로 숨긴 채로 둔다)
        // 모든 기록부: 고르지 않은 측정방법의 표는 숨긴다 (값이 없는 표에 0이나 본 측정 값이 보여 헷갈리지 않게).
        //  - 자동측정법: 무게법 표(18~30행)를 숨긴다  - 흡습관법·임핀저법: 자동측정 값이 하나도 없으면 자동측정법 표(8~15행)를 숨긴다
        //  숨긴 줄의 수식은 그대로라서, 엑셀에서 선택번호를 바꾸고 줄 숨기기를 풀면 다른 방법으로 볼 수 있다
        let sheetOut = patched;
        const setHidden = (from, to, hidden) => {
          sheetOut = sheetOut.replace(/<row\b[^>]*>/g, (tag) => {
            const r = Number((/\br="(\d+)"/.exec(tag) || [])[1]);
            if (!(r >= from && r <= to)) return tag;
            const bare = tag.replace(/\s*\bhidden="[^"]*"/, '');
            return hidden ? bare.replace(/(\/?>)$/, ' hidden="1"$1') : bare;
          });
        };
        // 결과보고서의 먼지농도 줄은 먼지 기록부에만 둔다
        if (sheetName === '먼지측정결과보고서' && exportSheetId !== 'dust') setHidden(12, 12, true);
        if (sheetName === '누출시험' && leakPositionCells?.pointHide) setHidden(leakPositionCells.pointHide[0], leakPositionCells.pointHide[1], true);
        // 노즐산정의 측정점별 표(17~21행, 5점까지): 쓰지 않은 지점 줄은 숨긴다
        if (sheetName === '노즐산정' && sourcePoints.length <= 5) {
          const used = sourcePoints.filter((point) => ['ts', 'tp', 'sp', 'dp'].some((k) => toNumber(point?.[k]) !== null)).length;
          if (used >= 1 && used < 5) setHidden(17 + used, 21, true);
        }
        if (sheetName === '수분량') {
          const weightMethod = exportMoistureMethod.id !== 'auto';
          const hasAutoValues = (sourceMoistures || []).some((v) => toNumber(v) !== null);
          if (weightMethod) { if (!hasAutoValues) setHidden(8, 15, true); if (exportSheetId === 'flow') setHidden(18, 29, false); } else setHidden(18, 30, true);
        }
        zip.file(sheetPath, sheetOut);
      }

      if (rowStyler) zip.file('xl/styles.xml', rowStyler.serialize());

      // 계산식의 '표준산소 환산 배출가스 유량' 묶음: 표준산소농도가 있을 때만 인쇄되게 한다 (모든 기록부 같은 방식)
      //  - 없으면 해당이 없으므로 묶음을 숨긴다 → 계산식은 보정 없는 배출가스 유량 Qa까지만 (값은 위 수식이 Q = Qa로 계산)
      //  - 있으면 먼지·중금속·수은·PAHs 양식은 묶음이 꼬리말 아래(인쇄 범위 밖)에 있으므로, 꼬리말을 묶음 아래로 옮기고
      //    인쇄 범위를 늘려 유량 양식처럼 Qa 다음에 표준산소 환산 유량까지 한 장에 나오게 한다
      let o2CalcPrintEndRow = null;
      if (sheetPathMap.has('계산식')) {
        const o2Layout = layout.o2 || O2_CALC_CELLS_A;
        const calcPath = sheetPathMap.get('계산식');
        const O2_FLOW_TITLE = '표준산소 환산 배출가스 유량';
        try {
          // 유량 양식에는 같은 묶음이 두 번 들어 있다(인쇄 범위 안과 그 아래) → 둘째는 항상 숨긴다
          // (첫 묶음을 인쇄 범위 안으로 복사해 넣고 원래 자리의 것을 지우지 않은 것으로 보인다) 숨기고, 내용도 모두 지운다
          if (o2Layout.flowBlocks.length > 1) {
            await hideRowBlocks(zip, calcPath, o2Layout.flowBlocks.slice(1), { titleIncludes: O2_FLOW_TITLE });
            await clearRowBlocks(zip, calcPath, o2Layout.flowBlocks.slice(1));
          }
          if (!String(sourceData.standardO2 ?? '').trim()) {
            await hideRowBlocks(zip, calcPath, o2Layout.flowBlocks, { titleIncludes: O2_FLOW_TITLE });
            // 표준산소 환산 먼지농도 묶음도 함께 숨긴다 (제목 줄이 맞을 때만: 먼지·수은·PAHs 104행, 유량 112행)
            await hideRowBlocks(zip, calcPath, [[104, 111], [112, 119]], { titleIncludes: '표준산소 환산 먼지농도' });
          } else if (o2Layout.footer) {
            const [blockFrom, blockTo] = o2Layout.flowBlocks[0];
            const footerText = await readSheetCellText(zip, calcPath, `A${o2Layout.footer.from}`);
            const titleText = await readSheetCellText(zip, calcPath, `A${blockFrom}`);
            if (footerText.trim().startsWith('■') && titleText.includes(O2_FLOW_TITLE) && o2Layout.footer.to === blockTo + 1
              && await moveRowCells(zip, calcPath, o2Layout.footer.from, o2Layout.footer.to)) {
              o2CalcPrintEndRow = o2Layout.footer.to;
            }
          }
        } catch (error) { console.error('표준산소 환산 유량 묶음 처리 실패:', error); }
        // 먼지 기록부: 꼬리말 아래에 있는 '먼지농도 계산'(93~103행)·'표준산소 환산 먼지농도'(104~111행)도 인쇄 범위에 넣는다
        // (결과보고서에 적는 먼지농도의 계산 과정이 화면에는 있는데 인쇄·PDF에서는 잘려 나가지 않게)
        if (exportSheetId === 'dust') {
          try {
            const dustTitle = await readSheetCellText(zip, calcPath, 'A93');
            if (dustTitle.includes('먼지농도 계산')) o2CalcPrintEndRow = String(sourceData.standardO2 ?? '').trim() ? 111 : 103;
          } catch (error) { console.error('먼지농도 계산 인쇄 범위 처리 실패:', error); }
        }
      }
      // 계산식: 수식 그림(캡처)을 엑셀 수식 개체로 바꾼다 (엑셀에서 실제 수식으로 보이고, 다른 프로그램은 원래 그림을 보여 준다)
      if (sheetPathMap.has('계산식')) {
        // 기호 설명 그림은 먼저 글상자의 실제 글자로 바꾼다 (수식 그림의 이름으로 묶음을 찾으므로 수식 개체로 바꾸기 전에)
        try { await replaceLegendPictures(zip, sheetPathMap.get('계산식'), { legacy: !is1f }); } catch (error) { console.error('계산식 기호 설명 바꾸기 실패:', error); }
        // 양식에 들어 있는 수식 그림은 개정 전(1e) 표기다 → 개정본(ES 01301.1f) 표기로 새로 그린 그림으로 바꿔 끼운다
        try { if (is1f) await swapEquationPictures(zip, sheetPathMap.get('계산식'), EQUATION_FALLBACK_PNG_BASE64); } catch (error) { console.error('계산식 수식 그림 바꾸기 실패:', error); }
        try { await replacePicturesWithEquations(zip, sheetPathMap.get('계산식'), is1f ? undefined : CALC_SHEET_EQUATIONS_1E); } catch (error) { console.error('계산식 수식 개체 바꾸기 실패:', error); }
        // 제목 앞 띄어쓰기 통일, '등속흡인계수 계산' 제목 위 띄우기, 먼지농도 수식이 숫자 줄을 덮지 않게
        try { await tidyCalcSheetLayout(zip, sheetPathMap.get('계산식')); } catch (error) { console.error('계산식 시트 다듬기 실패:', error); }
      }
      // 누출시험 시트: 양식번호 줄을 새로 넣은 시료측정위치 요약 아래로 옮긴다
      let leakPrintEnd = 18;
      if (leakFooterRow) {
        try { if (await moveRowCells(zip, sheetPathMap.get('누출시험'), layout.leakAsPosition ? 17 : 18, leakFooterRow)) leakPrintEnd = leakFooterRow; } catch (error) { console.error('누출시험 양식번호 줄 옮기기 실패:', error); }
      }
      // 측정점 표의 머리말(최종 샘플링 위치·반대편)이 들어가게 D~F열을 넓힌다
      if (leakFooterRow) {
        try {
          const leakPath = sheetPathMap.get('누출시험');
          const xml = await zip.file(leakPath).async('string');
          const widths = [16.7, 14, 21.1, 13.7, 13.7, 13.7]; // 전·후·차(D~F)는 같은 너비
          const colsXml = `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>`;
          zip.file(leakPath, /<cols>[\s\S]*?<\/cols>/.test(xml) ? xml.replace(/<cols>[\s\S]*?<\/cols>/, () => colsXml) : xml.replace(/<sheetData\b/, (w) => `${colsXml}${w}`));
        } catch (error) { console.error('측정위치 열 너비 맞추기 실패:', error); }
      }
      // 표지: 로고를 인쇄 폭 가로 가운데로 (양식에서는 오른쪽으로 3mm쯤 치우쳐 있었다)
      try { await centerSheetPictures(zip, sheetPathMap.get('표지'), { firstCol: 1, lastCol: 8 }); } catch (error) { console.error('표지 로고 가운데 맞춤 실패:', error); }

      // 기록지 행 수가 바뀐 경우, 갱신되지 않은 다른 시트(계산식 등)의 기록지 참조도 함께 보정
      if (meterExtraRows !== 0) {
        for (const [sheetName, sheetPath] of sheetPathMap.entries()) {
          if (updatesBySheet.has(sheetName) || sheetName === recordSheet) continue;
          const file = zip.file(sheetPath);
          if (!file) continue;
          const xml = await file.async('string');
          if (!xml.includes(recordSheet)) continue;
          zip.file(sheetPath, patchWorksheetXml(xml, [], {
            shiftRefsToSheet: recordSheet,
            shiftRefsFromRow: layout.meterTemplateEndRow + 1,
            shiftRefsDelta: meterExtraRows,
            extendRangeEndFrom: layout.meterTemplateEndRow,
          }));
        }
      }
      // ── 기록지 머리말을 ES 01301.1f 표 1 '먼지시료채취 기록지 (예)'와 같은 배열로 ──
      // 양식의 머리말은 예전 배열이라, 값을 다 채운 지금 칸을 옮기고 그 칸을 가리키던 수식(모든 시트)을 새 자리로 고친다 (이름 정의는 아래에서).
      //  왼쪽: 사업장명·측정대상명·작성자명·측정일·측정번호·오리피스미터계수·오리피스상관계수·산소량·등속흡입계수·내경
      //  가운데: 굴뚝단면 및 측정점 배열 그림, r1~r5 (원형 굴뚝의 측정점 반경)
      //  오른쪽: 피토관계수·기온·측정공 기압·건식가스미터 기압·수분량·흡입관 길이·플랜지 길이·흡입노즐 직경·배출가스 정압·여과지 번호
      let recordHeaderRelaid = false;
      let recordMoves = RECORD_HEADER_MOVES;
      try {
        const recPath = sheetPathMap.get(recordSheet);
        const recFile = recPath && zip.file(recPath);
        if (recFile && is1f) {
          const before = await recFile.async('string');
          // 측정 표의 맨 아래 두 줄도 표 1처럼 '합계'와 '평균'으로: 양식은 '평균' 한 줄(채취시간·채취량은 사실 합계)과 단위 줄이었다
          //  합계 줄 = 채취시간(분)과 시료채취량(m³, 가스미터 지시값 차 × Yd), 평균 줄 = 나머지 평균. 평균 칸을 한 줄 내리고 참조도 따라 고친다
          const sumRow = layout.meterStartRow + meterRowsForTemplate;
          const avgCols = ['C', 'D', 'E', 'F', 'H', 'J', 'K'];
          recordMoves = { ...RECORD_HEADER_MOVES, ...Object.fromEntries(avgCols.map((c) => [`${c}${sumRow}`, `${c}${sumRow + 1}`])) };
          let recXml = moveSheetCells(remapSheetFormulas(before, recordMoves, { ownSheet: true }), recordMoves);
          const pos = leakPositionCells ? `'${positionSheetNameOf(layout)}'!` : null;
          const sp = computeSamplingPoints(sourceData);
          // r1~r5: 중심에서 측정점까지의 거리(m). 측정위치 시트의 '중심 거리 (cm)'(벽에서 가까운 순)를 안쪽부터 읽는다. 사각·중심 1점은 빈칸
          const radius = (i) => {
            const label = `r${i} (m) : `;
            if (pos) {
              const n = `${pos}$H$${leakPositionCells.dimRow}`; const first = leakPositionCells.pointFirstRow;
              // 사각 굴뚝: 측정공 쪽 벽에서 i번째 측정점까지의 거리 x(m). 줄여서 잴 때는 재는 점까지만
              const sel = `${pos}$C$${leakPositionCells.selRow}`; const red = `N(${pos}$J$${leakPositionCells.dimRow})`;
              const keep = `-INT(-${n}/IF(${red}=4,4,IF(${red}=2,2,1)))`;
              const rectText = `"x${i} (m) : "&IF(${i}>${keep},"",TEXT(INDEX(${pos}$C$${first}:$C$${first + 4},${i})/100,"0.000"))`;
              const circText = `"${label}"&IF(OR(${pos}$E$${leakPositionCells.dimRow}<=0.25,${i}>${n}),"",TEXT(INDEX(${pos}$B$${first}:$B$${first + 4},${n}+1-${i})/100,"0.000"))`;
              return { formula: `IF(${sel}>=3,${rectText},${circText})` };
            }
            if (sp && sp.rect) {
              const nn = Math.max(1, sp.perRadius || 1); const keepN = Math.ceil(nn / (sp.reduceFactor === 4 ? 4 : sp.reduceFactor === 2 ? 2 : 1));
              const depthM = parseFloat(sourceData.stackDiameter);
              return `x${i} (m) : ${i <= keepN && depthM > 0 ? (((i - 0.5) * depthM) / nn).toFixed(3) : ''}`;
            }
            const coeff = sp && !sp.rect && !sp.isCenterOnly ? sp.coeffs[i - 1] : undefined;
            return coeff === undefined ? label : `${label}${((parseFloat(sourceData.stackDiameter) / 2) * coeff).toFixed(3)}`;
          };
          const rectNoteText = 'x : 측정공 벽에서 거리';
          const rectNote = pos
            ? { formula: `IF(${pos}$C$${leakPositionCells.selRow}>=3,"${rectNoteText}"&IF(${pos}$H$${leakPositionCells.dimRow}>5," (6번부터는 측정위치 표)",""),"")` }
            : (sp && sp.rect ? rectNoteText : '');
          const flange = pos ? { formula: `IFERROR(${pos}$E$${leakPositionCells.selRow}/100,"")` } : toNumber(sourceData.flangeLength);
          const updates = [
            { ref: 'A11', value: ' 오리피스상관계수\n (Kf) :' }, { ref: 'A12', value: ' 산소량 (%) :' },
            { ref: 'A14', value: ' 내경 (m) :', styleFrom: 'A13' }, { ref: 'B14', value: '', styleFrom: 'B13' }, { ref: 'D14', value: '', styleFrom: 'D13' },
            { ref: 'E11', value: radius(1) }, { ref: 'G11', value: radius(4), styleFrom: 'E11' },
            { ref: 'E12', value: radius(2) }, { ref: 'G12', value: radius(5), styleFrom: 'E11' },
            { ref: 'E13', value: radius(3), styleFrom: 'E12' }, { ref: 'F13', value: '', styleFrom: 'F12' }, { ref: 'G13', value: rectNote, styleFrom: 'E11' },
            { ref: 'E14', value: '굴뚝단면 및 측정점 배열', styleFrom: 'E12' }, { ref: 'F14', value: '', styleFrom: 'F12' }, { ref: 'G14', value: '', styleFrom: 'E11' },
            { ref: `A${sumRow}`, value: '합계' }, { ref: `A${sumRow + 1}`, value: '평균', styleFrom: `A${sumRow}` },
            ...avgCols.map((c) => ({ ref: `${c}${sumRow}`, value: '-' })),
            { ref: `B${sumRow + 1}`, value: '-' }, { ref: `G${sumRow + 1}`, value: '-' },
            // 측정 표의 머리말도 표 1의 낱말로 (오리피스 압차 → 차압)
            { ref: `F${layout.meterStartRow - 2}`, value: { font: { sz: 10 }, runs: [{ t: '오리피스\n차압(mmH' }, { t: '2', sub: true }, { t: 'O)' }] } },
            { ref: 'H7', value: ' 측정공 기압 (mmHg) :' }, { ref: 'H8', value: ' 건식가스미터 기압\n (mmHg) :' },
            { ref: 'H11', value: ' 플랜지 길이 (m) :' }, { ref: 'J11', value: flange, styleFrom: 'J10' },
            { ref: 'H12', value: ' 흡입노즐 직경 (cm) :' }, { ref: 'H13', value: ' 배출가스 정압 (mmH2O) :' },
            { ref: 'H14', value: ' 여과지 번호 :', styleFrom: 'H13' }, { ref: 'I14', value: '', styleFrom: 'I13' }, { ref: 'K14', value: '', styleFrom: 'K13' },
            // 표 1에 없는 값: 계산에는 쓰이므로 인쇄 범위 밖에 이름표와 함께 둔다
            ...[['L5', '면적 (m2)'], ['L6', 'CO2 (%)'], ['L7', '표준산소 Os (%)'], ['L8', '측정전무게 Ws (mg)'], ['L9', '측정후무게 We (mg)'], ['L10', '배출가스 정압 (mmHg)']]
              .map(([ref, value]) => ({ ref, value, styleFrom: 'E12' })),
          ];
          recXml = patchWorksheetXml(recXml, updates, { removeMerges: ['F13:G13'], addMerges: ['E13:F13', 'A14:B14', 'C14:D14', 'E14:G14'] });
          zip.file(recPath, recXml);
          // 옮긴 칸의 메모(표준산소·여과지 무게·기압 설명)도 새 자리로
          await moveSheetComments(zip, recPath, recordMoves);
          for (const path of new Set(sheetPathMap.values())) {
            if (path === recPath) continue;
            const file = zip.file(path);
            if (!file) continue;
            const xml = await file.async('string');
            const next = remapSheetFormulas(xml, recordMoves);
            if (next !== xml) zip.file(path, next);
          }
          recordHeaderRelaid = true;
        }
      } catch (error) { console.error('기록지 머리말 배열 바꾸기 실패:', error); }
      // ── 최종값 맺음 (대기오염공정시험기준 자리수) ──
      // 결과로 적는 값만 ROUND(TRUNC(값, 계산 자리), 표기 자리)로 맺는다 (EXPORT_RESULT_DIGITS 참고).
      // 그 값을 다음 계산에 쓰는 곳은 맺지 않은 원래 값을 쓴다: 원래 계산식을 같은 줄의 인쇄 범위 밖 칸(숨긴 열)으로 옮기고,
      // 그 칸을 가리키던 이름(Qa·Q·Ca·DC·I·Xw·Oa)과 칸 참조(수분량 결과)는 옮긴 칸을 보게 한다
      const finalMovedCells = []; // { sheetName, ref, helper }
      try {
        const RD = EXPORT_RESULT_DIGITS;
        const decodeXmlText = (t) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
        const readFormula = (xml, ref) => {
          const m = new RegExp(`<c r="${ref}"([^>]*?)(/?)>`).exec(xml);
          if (!m || m[2] === '/') return null;
          const rest = xml.slice(m.index + m[0].length);
          const f = /<f\b([^>]*)>([\s\S]*?)<\/f>/.exec(rest.slice(0, rest.indexOf('</c>')));
          // 공유·배열 수식은 옮기면 묶음이 깨지므로 그대로 둔다
          if (!f || /\bt="(shared|array)"/.test(f[1])) return null;
          return decodeXmlText(f[2]);
        };
        // 양식이 결과 칸 수식을 ROUND(…, n)로 감싸 두었으면(계산식 T75의 Qa) 벗겨 맺지 않은 원래 식으로 옮긴다
        const unwrapRound = (formula) => {
          const m = /^ROUND\(([\s\S]*),\s*-?\d+\)$/.exec(formula.trim());
          if (!m) return formula;
          let depth = 0;
          for (const ch of m[1]) { if (ch === '(') depth += 1; else if (ch === ')') { depth -= 1; if (depth < 0) return formula; } }
          return depth === 0 ? m[1] : formula;
        };
        // 식 안의 같은 시트 칸 주소에 시트 이름을 붙여 절대 주소로 (이미 시트 이름이 붙은 주소와 이름은 그대로)
        const qualifyRefs = (formula, sheetRef) => formula.replace(/(?<![A-Za-z0-9_$!.'])\$?([A-Z]{1,3})\$?(\d{1,7})(?![A-Za-z0-9_(.])/g, (w, c, r2) => `${sheetRef}$${c}$${r2}`);
        const wrapFinal = (ref) => `IF(ISNUMBER(${ref}),${finalFormula(ref, RD.calc, RD.show)},${ref})`;
        // 인쇄 범위 밖의 열을 숨긴다 (옮긴 원래 계산식이 화면에 보이지 않게). 그 열을 덮는 <col>이 있으면 나눈다
        const hideColumn = (xml, colIndex) => {
          const hiddenCol = (min, max, attrs) => `<col min="${min}" max="${max}"${attrs.replace(/\s*\bhidden="[^"]*"/, '')} hidden="1"/>`;
          if (!/<cols>/.test(xml)) return xml.replace(/<sheetData\b/, `<cols><col min="${colIndex}" max="${colIndex}" width="9" customWidth="1" hidden="1"/></cols><sheetData`);
          let covered = false;
          let out = xml.replace(/<cols>([\s\S]*?)<\/cols>/, (whole, inner) => `<cols>${inner.replace(/<col\b([^>]*?)\/>/g, (tag, attrs) => {
            const min = Number((/\bmin="(\d+)"/.exec(attrs) || [])[1]); const max = Number((/\bmax="(\d+)"/.exec(attrs) || [])[1]);
            if (!(colIndex >= min && colIndex <= max)) return tag;
            covered = true;
            const rest = attrs.replace(/\s*\bmin="\d+"/, '').replace(/\s*\bmax="\d+"/, '');
            return `${min < colIndex ? `<col min="${min}" max="${colIndex - 1}"${rest}/>` : ''}${hiddenCol(colIndex, colIndex, rest)}${max > colIndex ? `<col min="${colIndex + 1}" max="${max}"${rest}/>` : ''}`;
          })}</cols>`);
          if (!covered) {
            out = out.replace(/<cols>([\s\S]*?)<\/cols>/, (whole, inner) => {
              const tags = inner.match(/<col\b[^>]*\/>/g) || [];
              const added = `<col min="${colIndex}" max="${colIndex}" width="9" customWidth="1" hidden="1"/>`;
              const at = tags.findIndex((tag) => Number((/\bmin="(\d+)"/.exec(tag) || [])[1]) > colIndex);
              if (at < 0) tags.push(added); else tags.splice(at, 0, added);
              return `<cols>${tags.join('')}</cols>`;
            });
          }
          return out;
        };
        // inPlace: 원래 식을 숨긴 열로 옮기지 않고, 결과 칸 안에서 그대로 계산해 맺는다 (계산식 시트: 보이는 칸들만으로 값이 나오게)
        const finalizeSheet = async (sheetName, helperCol, refs, { inPlace = false } = {}) => {
          const path = sheetPathMap.get(sheetName);
          const file = path && zip.file(path);
          if (!file) return;
          const xml = await file.async('string');
          const updates = [];
          refs.forEach((ref) => {
            const read = readFormula(xml, ref);
            if (!read) return;
            const formula = unwrapRound(read);
            if (inPlace) {
              updates.push({ ref, value: { formula: `IFERROR(${finalFormula(formula, RD.calc, RD.show)},${formula})` } });
              finalMovedCells.push({ sheetName, ref, raw: formula });
              return;
            }
            const helper = `${helperCol}${parseCellRef(ref).row}`;
            updates.push({ ref: helper, value: { formula } }, { ref, value: { formula: wrapFinal(helper) } });
            finalMovedCells.push({ sheetName, ref, helper });
          });
          if (updates.length === 0) return;
          zip.file(path, inPlace ? patchWorksheetXml(xml, updates) : hideColumn(patchWorksheetXml(xml, updates), parseCellRef(`${helperCol}1`).col));
        };
        // 1) 수분량 결과 칸(계산식의 유량 식이 옮겨 적는 칸: 먼지·금속·수은 H43, PAHs H45). 유량 기록부는 사전 수분량(노즐산정)을 써서 해당 없음
        const calcPathForFinal = sheetPathMap.get('계산식');
        const calcXmlForFinal = calcPathForFinal && zip.file(calcPathForFinal) ? await zip.file(calcPathForFinal).async('string') : '';
        const moistureRef = /^'?수분량'?!\$?H\$?(\d+)$/.exec(readFormula(calcXmlForFinal, 'O75') || '');
        if (moistureRef) {
          const row = moistureRef[1];
          await finalizeSheet('수분량', 'J', [`H${row}`], { inPlace: true });
          const moistureRaw = (finalMovedCells.find((c) => c.sheetName === '수분량' && c.ref === `H${row}`) || {}).raw;
          const moistureRawXml = moistureRaw ? `(${qualifyRefs(moistureRaw, '수분량!')})`.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') : null;
          // 수분량 결과를 옮겨 적던 칸(계산식 O75, 기록지 J9)은 맺지 않은 원래 값을 그 자리에서 계산한다 (숨긴 칸 없이)
          for (const path of new Set(sheetPathMap.values())) {
            const file = zip.file(path);
            if (!file) continue;
            const xml = await file.async('string');
            const next = xml.replace(/(<f\b[^>]*>)([^<]*)(<\/f>)/g, (w, open, body, close) => `${open}${body.replace(new RegExp(`('?수분량'?!)\\$?H\\$?${row}(?!\\d)`, 'g'), (m, sh) => (moistureRawXml || `${sh}H${row}`))}${close}`);
            if (next !== xml) zip.file(path, next);
          }
        }
        // 2) 계산식: 수분량(P10)·등속흡인계수(T58)·건조 배출가스 유량 Qa(T75)·표준산소 환산 유량 Q·먼지농도 Ca(P97)·표준산소 환산 농도 DC
        const o2Final = layout.o2 || O2_CALC_CELLS_A;
        await finalizeSheet('계산식', 'X', ['P10', 'T58', 'T75', o2Final.qCells[0], 'P97', o2Final.dcCell], { inPlace: true });
        // 3) 기록지: 산소(C11)·등속흡인계수(C13)·수분량(J9), 측정점마다의 등속흡인계수(L열)
        const meterLastRow = layout.meterStartRow + meterRowsForTemplate;
        const meterLRefs = [];
        for (let r = layout.meterStartRow + 1; r < meterLastRow; r++) meterLRefs.push(`L${r}`);
        await finalizeSheet(recordSheet, 'Z', [recordHeaderRelaid ? 'C12' : 'C11', 'C13', 'J9', ...meterLRefs], { inPlace: true });
        // 4) 결과보고서: 이름(맺지 않은 원래 값)을 받아 적는 칸을 맺는다
        const reportPath = sheetPathMap.get('먼지측정결과보고서');
        if (reportPath && zip.file(reportPath)) {
          const xml = await zip.file(reportPath).async('string');
          const updates = [];
          for (const m of xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*>\s*<f>([^<]*)<\/f>/g)) {
            const formula = decodeXmlText(m[2]).trim();
            if (/^(Xw|I|Ca|DC|Q)$/.test(formula)) updates.push({ ref: m[1], value: { formula: wrapFinal(formula) } });
            else if (formula === 'IF(Oa="","-",Oa)') updates.push({ ref: m[1], value: { formula: `IF(Oa="","-",${wrapFinal('Oa')})` } });
            else if (formula.includes(',Qa*C7/G7,')) updates.push({ ref: m[1], value: { formula: formula.replace(',Qa*C7/G7,', `,${finalFormula('Qa*C7/G7', RD.calc, RD.show)},`) } });
          }
          if (updates.length) zip.file(reportPath, patchWorksheetXml(xml, updates));
        }
      } catch (error) { console.error('최종값 맺음 실패:', error); }

      // 계산 체인은 Excel이 다시 만들므로 항상 제거 (수식 칸에 값을 써도 복구 메시지가 뜨지 않게)
      await removeCalcChainFromZip(zip);

      // 열 때 전체 재계산되도록 설정 (양식의 예시 계산값이 남지 않게)
      {
        let wbXml = workbookXml;
        // 기록지 행 수가 바뀌면 인쇄 영역 끝 행도 같이 옮긴다
        if (meterExtraRows !== 0) {
          wbXml = wbXml.replace(/(<definedName\b[^>]*name="_xlnm\.Print_Area"[^>]*>)([^<]*)(<\/definedName>)/g, (full, open, body, close) => {
            if (!body.includes(recordSheet)) return full;
            const nextBody = body.replace(/(\$?[A-Z]{1,3}\$?)(\d+)(?=\s*(?:,|$))/g, (m, colPart, rowText) => {
              const rowNum = parseInt(rowText, 10);
              return rowNum > layout.meterTemplateEndRow ? `${colPart}${Math.max(layout.meterStartRow, rowNum + meterExtraRows)}` : m;
            });
            return `${open}${nextBody}${close}`;
          });
        }
        // 표준산소 환산 유량 묶음까지 인쇄할 때는 계산식 인쇄 범위의 끝 행을 옮긴 꼬리말 줄까지 늘린다
        if (o2CalcPrintEndRow) {
          wbXml = wbXml.replace(/(<definedName\b[^>]*name="_xlnm\.Print_Area"[^>]*>)([^<]*)(<\/definedName>)/g, (full, open, body, close) => {
            if (!/^'?계산식'?!/.test(body)) return full;
            return `${open}${body.replace(/(:\$?[A-Z]{1,3}\$?)(\d+)$/, (m, head) => `${head}${o2CalcPrintEndRow}`)}${close}`;
          });
        }
        // 지운 중복 묶음(유량 양식의 둘째 '표준산소 환산 유량')을 가리키던 이름(Q 등)은 남은 첫 묶음의 같은 자리를 보게 한다
        {
          const blocks = (layout.o2 || O2_CALC_CELLS_A).flowBlocks || [];
          blocks.slice(1).forEach(([from, to]) => {
            const delta = blocks[0][0] - from;
            wbXml = wbXml.replace(/(<definedName\b[^>]*>)([^<]*)(<\/definedName>)/g, (full, open, body, close) => (
              /^'?계산식'?!/.test(body)
                ? `${open}${body.replace(/(\$?[A-Z]{1,3}\$?)(\d+)/g, (m, col, row) => (Number(row) >= from && Number(row) <= to ? `${col}${Number(row) + delta}` : m))}${close}`
                : full
            ));
          });
        }
        // 이 기록부에 해당 없는 시트(유량의 누출시험)는 숨긴다
        // 시트 순서: 표지 → 누출시험(+시료측정위치) → 시료측정위치 → 연소가스자료 → 수분량 → …
        wbXml = reorderWorkbookSheets(wbXml, ['표지', '누출시험', '시료측정위치', '연소가스자료', '수분량']);
        // 옛 '시료측정위치' 시트: 측정위치 계산을 누출시험 시트로 옮겼으므로 지운다. 이 시트를 읽던 두 이름은 새 시트를 보게 한다
        //  - D(연도내경) → 내경 칸, ShowPic(측정점 그림 고르기) → 반경 구분 수 칸(1~5로 맞춤)
        if (leakFooterRow && leakPositionCells) {
          const pos = `'${positionSheetNameOf(layout)}'!`;
          wbXml = wbXml
            .replace(/(<definedName\b[^>]*\bname="D"[^>]*>)[^<]*/, (w, open) => `${open}${pos}$C$${leakPositionCells.dimRow}`)
            .replace(/(<definedName\b[^>]*\bname="ShowPic"[^>]*>)([^<]*)/, (w, open, body) => `${open}${body.replace(/'?시료측정위치'?!\$G\$38/, () => `MIN(5,MAX(1,${pos}$H$${leakPositionCells.dimRow}))`)}`);
          wbXml = await removeWorkbookSheet(zip, wbXml, '시료측정위치');
          // 사각 굴뚝·수평 원형 굴뚝의 측정점 그림: 양식에는 원형 수직 그림만 있으므로 만들어서 '지점 사진' 시트의 G1·H1 칸에 넣고,
          // 굴뚝 형태 선택번호(1 원형 수직 / 2 원형 수평 / 3 사각 수직 / 4 사각 수평)에 따라 ShowPic이 골라 보여 주게 한다
          try {
            const picSheetPath = sheetPathMap.get('지점 사진');
            if (picSheetPath) {
              const spNow = computeSamplingPoints(sourceData);
              const isRect = Boolean(spNow && spNow.rect && spNow.perRadius > 0);
              const rectPng = await svgToPngBytes(buildTraverseSvg(isRect
                ? { kind: 'rect', n: spNow.perRadius, lines: spNow.lines, depth: toNumber(sourceData.stackDiameter), side: spNow.side, reduce: spNow.reduceFactor }
                : { kind: 'rect', n: 3, lines: 3, caption: '각 칸의 중심에서 측정 (구분 수는 측정위치 표 참조)' }));
              const horizontalPng = await svgToPngBytes(buildTraverseSvg({ kind: 'horizontal', n: spNow && !spNow.rect && spNow.perRadius > 0 ? spNow.perRadius : 3 }));
              // 양식의 원형 그림 여섯 장(중심 1점, 반경당 1~5점)도 프로그램 화면과 같은 그림으로 바꾼다
              const circlePngs = [];
              for (let k = 0; k <= 5; k++) circlePngs.push(await svgToPngBytes(buildTraverseSvg(k === 0 ? { kind: 'center' } : { kind: 'vertical', n: k })));
              await replaceSourcePictures(zip, picSheetPath, circlePngs);
              const added = await addSourcePictures(zip, picSheetPath, [{ col0: 6, png: rectPng, name: '지점 사각' }, { col0: 7, png: horizontalPng, name: '지점 수평' }]);
              if (added === 2) {
                const sel = `${pos}$C$${leakPositionCells.selRow}`;
                wbXml = wbXml
                  .replace(/(<definedName\b[^>]*\bname="ShowPic"[^>]*>)([^<]*)/, (w, open, body) => `${open}IF(${sel}&gt;=3,지점사각,IF(AND(${sel}=2,${pos}$E$${leakPositionCells.dimRow}&gt;0.25),지점수평,${body}))`)
                  .replace(/(<definedName\b[^>]*\bname="지점5"[^>]*>[^<]*<\/definedName>)/, (w) => `${w}<definedName name="지점사각">'지점 사진'!$G$1</definedName><definedName name="지점수평">'지점 사진'!$H$1</definedName>`);
              }
            }
          } catch (error) { console.error('측정점 그림(사각·수평) 넣기 실패:', error); }
        }
        [...(layout.hideSheets || []), ...(leakFooterRow && !leakPositionCells ? ['시료측정위치'] : [])].forEach((name) => {
          if (name === '누출시험' && layout.leakAsPosition) return;
          wbXml = wbXml.replace(new RegExp(`<sheet\\b([^>]*\\bname="${name}"[^>]*?)\\s*/>`), (full, attrs) => (
            /\bstate="/.test(attrs) ? full : `<sheet${attrs} state="hidden"/>`
          ));
        });
        // 시료측정위치를 함께 담은 시트는 이름도 바꾼다 (다른 시트가 이 시트 이름을 참조하지 않는다)
        if (leakFooterRow) {
          const newName = positionSheetNameOf(layout);
          wbXml = wbXml.replace(/(<sheet\b[^>]*\bname=")누출시험(")/, (w, a2, b2) => `${a2}${newName}${b2}`).replace(/>누출시험!/g, () => `>'${newName}'!`);
        }
        // 최종값으로 맺은 칸을 가리키던 이름(Qa·Q·Ca·DC·I·Xw·Oa)은 옮겨 둔 원래 계산식 칸(맺지 않은 값)을 보게 한다
        // 기록지 머리말을 옮겼으면 그 칸을 가리키던 이름(Oa·Dn·Pa·Pas·Ps·A·COO·Os·Ws·We·ShowPic)도 새 자리로
        if (recordHeaderRelaid) wbXml = remapDefinedNames(wbXml, recordMoves);
        finalMovedCells.forEach(({ sheetName, ref, helper, raw }) => {
          const { row, col } = parseCellRef(ref);
          const colText = ref.replace(/\d+$/, ''); const helperCol = (helper || '').replace(/\d+$/, '');
          const base = sheetName.replace(/\(.*$/, '');
          wbXml = wbXml.replace(/(<definedName\b(?![^>]*\blocalSheetId=)[^>]*>)([^<]*)(<\/definedName>)/g, (full, open, body, close) => {
            const m = /^('?)([^'!]+)\1!\$?([A-Z]+)\$?(\d+)$/.exec(body);
            if (!m || !m[2].startsWith(base) || m[3] !== colText || Number(m[4]) !== row || !col) return full;
            // 결과 칸 안에서 맺은 경우: 이름이 맺지 않은 원래 식 자체를 뜻하게 한다 (칸 주소에 시트 이름을 붙여 절대 주소로)
            if (raw) {
              const sheetRef = `${m[1]}${m[2]}${m[1]}!`;
              const qualified = raw.replace(/(?<![A-Za-z0-9_$!.'])\$?([A-Z]{1,3})\$?(\d{1,7})(?![A-Za-z0-9_(.])/g, (w, c, r2) => `${sheetRef}$${c}$${r2}`).replace(/!\$?([A-Z]{1,3})\$?(\d{1,7})(?![A-Za-z0-9_(.])/g, (w, c, r2) => `!$${c}$${r2}`);
              return `${open}${qualified.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')}${close}`;
            }
            return `${open}${m[1]}${m[2]}${m[1]}!$${helperCol}$${row}${close}`;
          });
        });
        if (/<calcPr\b[^>]*\/>/.test(wbXml)) {
          wbXml = wbXml.replace(/<calcPr\b([^>]*?)(\s*fullCalcOnLoad="[^"]*")?([^>]*)\/>/, '<calcPr$1$3 fullCalcOnLoad="1"/>');
        } else {
          wbXml = wbXml.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
        }
        zip.file('xl/workbook.xml', wbXml);
      }

      // 계산식 결과를 파일에 미리 채워 둔다: 휴대폰 미리보기·엑셀 보호된 보기처럼 다시 계산하지 않는 화면에서도
      // 밀도·수분량 등 계산값이 바로 보이게 (엑셀은 열 때 다시 계산한다).
      // 서식 정리가 계산값(숫자인지 글자인지)을 보고 서식을 정하므로 먼저 계산한다
      try { await recalcWorkbookCaches(zip); } catch (error) { console.error('계산값 채우기 실패:', error); }
      // 서식 정리: 같은 표는 같은 행 높이, 같은 열은 같은 소수 자릿수, 숫자 서식의 꼬리 공백 제거, 한 장 너비 인쇄
      try {
        const meterFirst = layout.meterStartRow;
        const exportPalette = EXPORT_PALETTES[exportSheetId] || EXPORT_PALETTES.dust;
        const meterLast = layout.meterStartRow + meterRowsForTemplate; // 평균 행까지
        const postHead = 41 + (layout.impingerRows - 4);
        // 기록지 표 아래의 표준상태 건조가스량(Vmstd): 위아래 두 칸짜리 회색 상자 → '이름 | 값' 한 줄 (값 칸 G는 그대로라 수식 참조가 바뀌지 않는다)
        try {
          const recPath = sheetPathMap.get(recordSheet);
          const recXml = await zip.file(recPath).async('string');
          const vr = meterLast + 4;
          zip.file(recPath, patchWorksheetXml(recXml, [
            { ref: `E${vr}`, value: { font: { sz: 10, bold: true }, runs: [{ t: 'V' }, { t: 'm(std)', sub: true }, { t: ' (Sm³)' }] }, styleFrom: `G${vr - 1}` },
            { ref: `F${vr}`, value: '', styleFrom: `G${vr - 1}` },
            { ref: `G${vr - 1}`, value: '' },
          ], { addMerges: [`E${vr}:F${vr}`] }));
        } catch (error) { console.error('Vmstd 칸 정리 실패:', error); }
        await tidyWorkbook(zip, {
          // 양식의 시트는 모두 한 장짜리 서식이므로 한 장에 맞춰 인쇄한다
          onePageSheets: 'all',
          // 시트마다 인쇄 폭이 같게 (여백 같게, 가로 가운데). 475.6은 먼지·수은·PAHs·유량 양식의 모든 시트를 합쳐
          // 가장 세로로 긴 시트(시료측정위치, 그림 자리 포함)도 한 장에 들어가면서 정수 배율 반올림 뒤 장끼리 폭 차이가
          // 가장 작은 공통 폭(열 너비 어림 단위 pt) → 어느 기록부를 인쇄해도 같은 폭
          equalWidth: { width: 475.6 },
          palette: exportPalette,
          // 모든 시트의 제목·양식번호 줄(■MAMO…)을 인쇄했을 때 같은 크기로 맞추고, 쪽 전체를 두른 바깥 테두리는 없앤다
          // frame 'box': 모든 시트에 같은 굵은 전체 테두리(인쇄 범위 둘레·제목 아래·양식번호 줄 위)
          furniture: { titlePt: 18, titleHeight: 32, footerPt: 9, footerHeight: 14, frame: 'footer', footerAtBottom: true, pageFooter: true, footerPattern: /^■/ },
          rules: {
            연소가스자료: {
              rowHeights: rowsAt(4, 41, 16.5),
              // % 성분은 소수 둘째 자리, ppm 성분은 소수 첫째 자리
              numberFormats: [{ range: 'B5:C41', code: '0.00' }, { range: 'D5:F41', code: '0.0' }],
              // 색: 머리줄은 짙은 남색, 평균·최대·최소 줄은 옅은 파랑, 측정값과 빈 줄은 색 없이
              fills: [{ range: 'A4:F4', fill: exportPalette.dark }, { range: 'A5:F7', fill: exportPalette.soft }, { range: 'A8:F10', fill: null }, { range: 'A11:F41', fill: null, noBorder: true }],
              // 빈 줄을 늘려 문서번호 줄이 A4 맨 아래에 오게 한다
              fillRows: [11, 41],
            },
            시료측정위치: {
              rowHeights: { ...rowsAt(34, 38, 18), ...rowsAt(42, 48, 17.25) },
              numberFormats: [{ range: 'B34', code: '0.00' }, { range: 'A37:C37', code: '0.00' }, { range: 'B44:B48', code: '0.00' }, { range: 'F44:H48', code: '0.00' }],
            },
            수분량: {
              rowHeights: { ...rowsAt(26, 28, 20.1), ...rowsAt(postHead, postHead + 2, 20.1) },
              maxPrintCol: 8, // 인쇄는 H열까지 (J~L열은 가스샘플러 Yd 등 보조 칸)
              // 수분량 결과(%)는 소수 첫째 자리로 표기한다 (대기오염공정시험기준 ES 01321.1~.5 '소수점 둘째 자리까지 계산하고 소수점 첫째 자리로 표기').
              // 자동측정법의 횟수별 읽음값(B10:B14)은 측정값이라 그대로 두고, 결과인 평균(B15)·흡습관법(H28)·임핀저법(본 측정) 수분량만 맞춘다.
              // 기압(mmHg)은 계산식 시트와 같게 소수 첫째 자리 (규정 없음 → 같은 값은 어느 시트에서나 같은 자리수로)
              numberFormats: [{ range: 'B15', code: '0.0' }, { range: 'H28', code: '0.0' }, { range: `H${postHead + 2}`, code: '0.0' },
                { range: 'E28', code: '0.0' }, { range: `E${postHead + 2}`, code: '0.0' }],
            },
            노즐산정: {
              rowHeights: rowsAt(37, 38, 15),
              // 노즐표 줄: 양식마다 노즐 수가 달라(먼지·유량 18, 수은 15, PAHs 19) 채취시간 병합 칸(A39~)의 길이를 따른다
              rowHeightsByMerge: [{ cell: 'A39', ht: 18 }],
              // 진한 색 칸을 차분한 색으로: 흰 글씨 칸(수분·밀도 결과)은 짙은 테마색, 나머지는 옅은 테마색
              fills: [
                { range: 'F26:F29', fill: exportPalette.dark }, { range: 'H26:H29', fill: exportPalette.dark },
                { range: 'A33:C33', fill: exportPalette.header },
                { range: 'M21:T23', fill: null, noBorder: true },
                { range: `F39:F${38 + layout.nozzleRows}`, fill: exportPalette.soft }, { range: `J39:J${38 + layout.nozzleRows}`, fill: exportPalette.soft },
              ],
              // 밀도는 모두 소수 셋째 자리, 샘플러 ΔH@·Yd는 넷째 자리
              numberFormats: [{ range: 'H26', code: '0.000' }, { range: 'C34', code: '0.000' }, { range: 'A34', code: '0.000' }, { range: 'H34', code: '0.00' }, { range: 'O39:P43', code: '0.0000' },
                // 같은 값은 어느 시트에서나 같은 자리수로: 기압(B8)·스택온도 평균(G15)은 소수 첫째 자리,
                // 전압·정압(mmH2O)은 동압과 같게 소수 첫째 자리 (동압은 ES 01301.1f 5.2.4 '0.1 mmH2O의 단위까지 구한다')
                { range: 'B8', code: '0.0' }, { range: 'G15', code: '0.0' }, { range: 'H15:I21', code: '0.0' }],
            },
            [recordSheet]: {
              // 줄이 많아지면(지점·줄 수가 많은 측정) 작게 줄이지 않고 같은 폭으로 여러 쪽에 나눠 인쇄한다. 표 머리줄(두 줄)은 쪽마다 반복
              multiPage: true, printTitleRows: [layout.meterStartRow - 2, layout.meterStartRow - 1],
              // 그림 이름 줄(E14:G14)은 표 머리말이 아니다: 그 아래 E·F·G열을 같은 너비로 만들지 않는다 (r1 | r4 칸이 반반이 되게 E+F = G 유지)
              equalSkipRows: recordHeaderRelaid ? [14] : [],
              // 측정 표: 시간·진공은 정수, 온도는 모두 소수 첫째 자리 (측정 행과 평균 행을 같게)
              // 표 아래 Vmstd 두 칸은 위·아래 선만 있었다 → 네 변 모두 가는 선
              boxes: [`E${meterLast + 4}:G${meterLast + 4}`],
              fills: [
                { range: `G${meterLast + 3}`, fill: null, noBorder: true },
                { range: `E${meterLast + 4}:F${meterLast + 4}`, fill: exportPalette.header },
                { range: `G${meterLast + 4}`, fill: exportPalette.soft },
              ],
              rowHeights: { [meterLast + 3]: 8.25, [meterLast + 4]: 24, ...(recordHeaderRelaid ? { 14: 24 } : {}) },
              // '등속흡인계수 (%) :'처럼 ':'로 끝나는 한 줄 라벨은 줄 바꿈 없이 칸에 맞춘다
              shrinkText: /:\s*$|\((?:mmHg|mmH2O|cm|m|%|℃)\)\s*$/,
              // 위쪽 정보 칸에만 (측정 표의 머리말은 두 줄로 나눠 쓴다)
              shrinkRows: [1, layout.meterStartRow - 4],
              numberFormats: [
                { range: 'C8', code: EXPORT_DATE_FORMAT },
                { range: `B${meterFirst}:C${meterLast + (recordHeaderRelaid ? 1 : 0)}`, code: '0' },
                { range: `D${meterFirst}:D${meterLast + (recordHeaderRelaid ? 1 : 0)}`, code: '0.0' },
                { range: `K${meterFirst}:K${meterLast + (recordHeaderRelaid ? 1 : 0)}`, code: '0.0' },
                // 수분량(%) 결과는 소수 첫째 자리로 표기 (ES 01321). 피토계수·기압은 다른 시트(노즐산정·계산식)와 같은 자리수로
                { range: 'J9', code: '0.0' }, ...(recordHeaderRelaid ? [{ range: `G${meterLast}`, code: '0.000" m³"' }, { range: 'C14', code: '0.00' }, { range: 'J11', code: '0.00' }, { range: 'J13', code: '0.0' }] : []), { range: 'J5', code: '0.000' }, { range: 'J7:J8', code: '0.0' },
                // 줄별 배출가스 밀도(인쇄 범위 밖의 보조 칸)도 다른 곳의 밀도와 같게 소수 셋째 자리
                { range: `N${meterFirst}:N${meterLast}`, code: '0.000' },
              ],
            },
            // 계산식 시트는 수식 모양대로 칸을 붙여 놓았으므로 정렬은 건드리지 않는다
            // 계산식은 가로 구분선으로 묶음을 나누므로 제목 아래·양식번호 줄 위에도 구분선을 둔다
            // 계산식 시트의 자리수: 공정시험기준은 수분량(ES 01321)·먼지농도(ES 01301.1 8.1)·산소(ES 01314)를
            // "소수점 둘째 자리까지 계산하고 첫째 자리로 표기"하라고 한다(총칙 2.14.2도 한 자리 더 계산해 맺으라고 한다).
            // → 각 식의 결과(최종값) 칸은 ROUND(TRUNC(값,2),1)로 맺어 첫째 자리로 보이고(결과보고서·기록지와 같은 값),
            //   식 안에 옮겨 적는 값(다음 계산에 쓰는 맺지 않은 원래 값)은 둘째 자리까지 보인다.
            //   자리수 규정이 없는 유량·등속흡인계수도 총칙에 따라 같은 방식으로 맞춘다
            계산식: { numberFormats: [{ range: 'G24:G25', code: '0.0' }, { range: 'J75:J76', code: '0.0' }, { range: 'O75', code: '0.00' }, { range: 'O76', code: '0' },
              // 유량 식에 옮겨 적는 수분량(O75)은 둘째 자리까지, 수분량 결과(P10)·등속흡인계수 결과(T58)·유량 결과(T75)는 첫째 자리(최종값). 아래는 같은 값을 다른 시트와 같은 자리수로 맞춘 것:
              // 온도(평균 배출가스 온도 E25·H76, 절대온도 B58·I58)는 기록지와 같게 첫째 자리, 가스미터압(I11, mmHg)은 수분량 시트와 같게 둘째 자리,
              // 오리피스압차(M58)는 기록지와 같게 둘째 자리, 굴뚝 단면적(D75)은 기록지와 같게 셋째 자리
              { range: 'P10', code: '0.0' }, { range: 'T58', code: '0.0' }, { range: 'T75', code: '0.0' }, { range: 'E25', code: '0.0' }, { range: 'H76', code: '0.0' }, { range: 'B58', code: '0.0' }, { range: 'I58', code: '0.0' },
              { range: 'I11', code: '0.00' }, { range: 'M58', code: '0.00' }, { range: 'D75', code: '0.000' },
              // 먼지 기록부: 여과지 무게는 0.1 mg까지(ES 01301.1f 7.3.2.1) → 측정후 무게(E97)도 측정전(G97)·기록지와 같게 첫째 자리,
              // 채취 가스량 V'm(B98, Sm3 아닌 m3)은 등속흡인계수 식(G58)·기록지와 같게 셋째 자리
              ...(exportSheetId === 'dust' ? [{ range: 'E97', code: '0.0' }, { range: 'B98', code: '0.000' }] : []),
              // 표준산소 환산 식에 옮겨 적는 값(유량 Qa, 표준·실측 산소농도)은 소수 둘째 자리까지 보인다. 환산 유량 결과(Q)는 첫째 자리(최종값).
              // 먼지 기록부: 먼지농도 결과(실측 P97, 환산 결과 M)는 첫째 자리(최종값), 환산 식에 옮겨 적는 값(G)은 둘째 자리
              ...(() => {
                const o2 = layout.o2 || O2_CALC_CELLS_A; const t = o2.flowBlocks[0][0]; const d = Number(String(o2.dcCell).replace(/\D/g, ''));
                return [{ range: `G${t + 1}`, code: '0.00' }, { range: `K${t + 1}:K${t + 2}`, code: '0.00' }, { range: `K${d}:K${d + 1}`, code: '0.00' },
                  { range: o2.qCells[0], code: '0.0' },
                  ...(exportSheetId === 'dust' ? [{ range: 'P97', code: '0.0' }, { range: `G${d}`, code: '0.00' }, { range: `M${d}`, code: '0.0' }] : [])];
              })()], align: false, shrinkText: /^.{1,8}=\s*$/, furniture: { sectionRule: true, sectionBand: exportPalette.soft },
              // 더 크게 인쇄되게: 넓은 열을 줄이고(가로), 묶음 사이의 남는 빈 줄을 숨긴다(세로)
              scaleCols: { factor: 0.7, minChars: 7, floor: 6 },
              // (48행은 숨기지 않는다: '물의 총량' 계산값과 '등속흡인계수 계산' 제목 사이를 띄우는 줄)
              hideBlankRows: [16, 17, 23, 42, 45, 50, 56, 57, 67, 72, 73, 82],
              // 먼지 기록부는 먼지농도 계산까지 넣어 시트가 길다 → 이 시트만 따로 줄여서 반드시 한 장에 넣는다 (다른 시트 인쇄 크기는 그대로).
              // 그러면 혼자 좁게 인쇄되므로(다른 시트 177mm, 이 시트 156mm) 칸을 옆으로 넓혀 인쇄 폭은 다른 시트와 같게 한다
              ownScale: exportSheetId === 'dust', stretchToWidth: true },
            // 누출시험 표는 A~F열 18행으로 그리므로 인쇄 범위도 맞춘다 (수은·PAHs 양식은 A1:D17로 잘려 있었다)
            [leakFooterRow ? positionSheetNameOf(layout) : '누출시험']: { printArea: `A1:F${leakPrintEnd}`, ...(leakPositionCells ? { rowHeights: rowsAt(leakPositionCells.methodFirst, leakPositionCells.methodLast, 19), numberFormats: [...(layout.leak ? [{ range: 'A14', code: EXPORT_DATE_FORMAT }, /* 누출시험 가스미터 지시값(L)은 기록지의 가스미터 지시값과 같게 소수 둘째 자리 */ { range: 'D14:F16', code: '0.00' }] : []), { range: `C${leakPositionCells.dimRow}:E${leakPositionCells.dimRow}`, code: '0.00' }, { range: `B${leakPositionCells.dimRow + 3}:F${leakPositionCells.lastRow}`, code: '0.00' }] } : {}), ...(layout.leakAsPosition && leakFooterRow ? { hideRows: [3, 20] } : {}) },
            먼지측정결과보고서: { numberFormats: [{ range: 'G10', code: '0.0' }, { range: 'G2', code: EXPORT_DATE_FORMAT }] },
            표지: { numberFormats: [{ range: 'D21', code: EXPORT_DATE_FORMAT }], equalCols: false },
          },
        });
      } catch (error) { console.error('서식 정리 실패:', error); }
      // 노즐산정의 '식 3 계산 노즐 직경' 작은 표: 병합한 칸의 오른쪽 끝 칸까지 테두리가 닫히도록 네 변을 다시 긋는다
      // (옆의 배출가스 밀도 표와 같게 바깥은 굵은 선, 이름과 값 사이는 가는 선)
      try {
        if (is1f && exportSheetId !== 'flow' && sheetPathMap.get('노즐산정')) await boxSheetRanges(zip, [{ path: sheetPathMap.get('노즐산정'), range: 'H33:K34' }]);
      } catch (error) { console.error('식 3 표 테두리 긋기 실패:', error); }
      // 시료측정위치 선정의 세 표(형태 선택·굴뚝 제원·측정점): 모든 칸에 네 변을 긋고 바깥 둘레는 굵은 선으로 닫는다.
      // 양식 칸의 서식을 빌려 쓰다 보니 오른쪽 끝이 가는 선이었고, 남는 줄을 숨기면 표의 아래 굵은 선도 함께 숨었다
      try {
        const posPath = leakPositionCells ? sheetPathMap.get('누출시험') : null;
        if (posPath) {
          const { selRow: sr, dimRow: dr, pointFirstRow: pf, pointRows: pn, pointUsedRows: pu } = leakPositionCells;
          await boxSheetRanges(zip, [{ path: posPath, range: `A${sr - 1}:F${sr + 3}` }, { path: posPath, range: `A${dr - 1}:F${dr}` }, { path: posPath, range: `A${pf - 1}:F${pf + pn - 1}` }]);
          if (pu >= 1 && pu < pn) await boxSheetRanges(zip, [{ path: posPath, range: `A${pf - 1}:F${pf + pu - 1}` }], { outerOnly: true });
        }
      } catch (error) { console.error('측정위치 표 테두리 긋기 실패:', error); }
      // 기록지의 굵은 바깥 테두리: 인쇄 범위(A~K열)의 표 둘레 전체에 맞춘다. 양식은 오른쪽 끝(K열)이 곳곳에서 가는 선이었다
      try {
        const recFramePath = sheetPathMap.get(recordSheet);
        if (exportSheetId !== 'flow' && recFramePath) await boxSheetRanges(zip, [{ path: recFramePath, range: `A5:K${layout.meterStartRow + meterRowsForTemplate + 1}` }], { outerOnly: true });
      } catch (error) { console.error('기록지 바깥 테두리 긋기 실패:', error); }
      // 기록지의 인쇄 범위 밖 보조 칸(표 1에 없는 값 L5:M10, 줄별 등속흡입계수·유속·밀도·수분량·정압 L~P열)에도 가는 테두리를 둔다
      try {
        const recBoxPath = sheetPathMap.get(recordSheet);
        if (recordHeaderRelaid && recBoxPath) {
          const sumRowForBox = layout.meterStartRow + meterRowsForTemplate;
          await boxSheetRanges(zip, [
            { path: recBoxPath, range: 'L5:M10' },
            { path: recBoxPath, range: `L${layout.meterStartRow - 2}:P${sumRowForBox - 1}` },
            { path: recBoxPath, range: `O${sumRowForBox}:P${sumRowForBox + 1}` },
          ], { outer: 'thin' });
        }
      } catch (error) { console.error('기록지 보조 칸 테두리 긋기 실패:', error); }
      // 기록지의 측정점 그림(ShowPic 연결 그림): 서식 정리로 열 너비가 정해진 뒤에, 그림 칸(E5:G10) 안에 가운데로 맞춘다.
      // '지점 사진' 시트의 원본 칸은 정사각형(199.5 × 199.5pt)이므로 그림도 정사각형으로 놓아 찌그러지지 않게 한다
      // 그림 틀은 칸 전체를 채우고, 원본 칸('지점 사진' 시트)을 틀과 같은 비율로 넓혀 그림이 찌그러지지 않게 한다
      try {
        const fitted = await fitPictureInBox(zip, sheetPathMap.get(recordSheet), { box: 'E5:G10', pad: 2, fill: true });
        if (fitted && fitted.count && sheetPathMap.get('지점 사진')) await setPictureSourceAspect(zip, sheetPathMap.get('지점 사진'), { aspect: fitted.aspect });
        // 파일에 미리 넣어 두는 그림(엑셀이 다시 그리기 전, 휴대폰·미리보기·제한된 보기에서 보이는 그림)을
        // 이 측정의 측정점 그림으로, 틀과 같은 비율로 바꾼다. 양식의 그림은 정사각형이라 넓은 틀에 늘어나 찌그러져 보였다
        if (fitted && fitted.count) {
          const spPic = computeSamplingPoints(sourceData);
          if (spPic) {
            const picSvg = buildTraverseSvg(spPic.rect
              ? { kind: 'rect', n: Math.max(1, spPic.perRadius), lines: Math.max(1, spPic.lines || 1), depth: toNumber(sourceData.stackDiameter), side: spPic.side, reduce: spPic.reduceFactor }
              : { kind: spPic.isCenterOnly ? 'center' : (sourceData.stackOrientation === 'horizontal' ? 'horizontal' : 'vertical'), n: spPic.perRadius });
            const swapped = await swapEquationPictures(zip, sheetPathMap.get(recordSheet), { '*': await svgToWidePngBase64(picSvg, fitted.aspect) });
            // 이 측정의 그림을 넣었으니 연결 그림(열 때마다 원본 칸을 다시 찍는 방식)은 끊어 고정 그림으로 둔다:
            // 틀이 칸 모서리에 붙어 있어 항상 칸 가운데에 오고, 엑셀 화면 배율에 따라 찌그러지지 않는다
            if (swapped) await unlinkCameraPictures(zip, sheetPathMap.get(recordSheet));
          }
        }
      } catch (error) { console.error('측정점 그림 맞추기 실패:', error); }
      // 유량 양식의 중복 묶음(둘째 '표준산소 환산 유량', 비워 둔 줄)을 실제로 삭제하고 아래 줄을 당긴다.
      // 모든 처리가 끝난 뒤에 한다 (앞의 처리는 양식의 줄 번호로 찾는다)
      try {
        const extraBlocks = ((layout.o2 || O2_CALC_CELLS_A).flowBlocks || []).slice(1).sort((x, y) => y[0] - x[0]);
        for (const [from, to] of extraBlocks) await deleteSheetRows(zip, '계산식', from, to);
      } catch (error) { console.error('중복 묶음 삭제 실패:', error); }
      // 시트 이름 정리: 모든 처리가 끝난 뒤 맨 마지막에 (앞의 처리는 양식의 시트 이름으로 찾는다)
      try { await renameWorkbookSheets(zip, EXPORT_SHEET_RENAMES); } catch (error) { console.error('시트 이름 정리 실패:', error); }
      // 먼지 기록부가 아니면 계산식 시트의 인쇄 범위 아래에 남는 먼지농도 계산 묶음은 해당이 없으므로 숨긴다
      // (여과지 무게가 없어 0이나 #DIV/0!가 보인다). 유량은 위에서 중복 묶음을 지운 뒤라 92행부터, 나머지는 93행부터다
      if (exportSheetId !== 'dust') {
        try {
          const firstRow = exportSheetId === 'flow' ? 92 : 93;
          const calcPathNow = sheetPathMap.get('계산식');
          const calcNow = await zip.file(calcPathNow).async('string');
          const lastRow = Math.max(firstRow, ...[...calcNow.matchAll(/<row\b[^>]*\br="(\d+)"/g)].map((m) => Number(m[1])));
          // 줄만 숨기면 그 묶음의 수식 그림·설명 글상자가 남아 시트 맨 아래에 겹쳐서 떠 보였다 → 숨기는 줄에 놓인 그림·도형도 함께 지운다
          await hideRowBlocks(zip, calcPathNow, [[firstRow, lastRow]]);
        } catch (error) { console.error('계산식 아래 묶음 숨기기 실패:', error); }
      }
      // 먼지 기록부: 인쇄 범위를 먼지농도 계산까지 늘렸으므로, 그 사이에 낀 양식번호 줄(■…)은 숨긴다 (양식번호는 쪽 바닥글에 나온다)
      if (exportSheetId === 'dust' && sheetPathMap.get('계산식')) {
        try {
          const calcPathNow = sheetPathMap.get('계산식');
          const footerRows = [];
          for (let r = 80; r <= 95; r++) if ((await readSheetCellText(zip, calcPathNow, `A${r}`)).trim().startsWith('■')) footerRows.push(r);
          if (footerRows.length) {
            const calcNow = await zip.file(calcPathNow).async('string');
            zip.file(calcPathNow, calcNow.replace(/<row\b[^>]*>/g, (tag) => {
              const r = Number((/\br="(\d+)"/.exec(tag) || [])[1]);
              return footerRows.includes(r) ? tag.replace(/\s*\bhidden="[^"]*"/, '').replace(/(\/?>)$/, ' hidden="1"$1') : tag;
            }));
          }
        } catch (error) { console.error('계산식 양식번호 줄 숨기기 실패:', error); }
      }
      // 계산식: 숨긴 묶음(유량 기록부의 수분량·등속흡인계수, 해당 없는 표준산소 환산 등)에 놓였던 수식·설명 글상자가 남아 있으면 지운다
      // (남겨 두면 접힌 자리에서 다음 묶음 위에 겹쳐 보인다)
      if (sheetPathMap.get('계산식')) {
        try { await removeDrawingsOnHiddenRows(zip, sheetPathMap.get('계산식')); } catch (error) { console.error('계산식 숨긴 줄의 그림 지우기 실패:', error); }
      }
      // 연소가스 시트의 그래프 정리: 굵은 검은 점선 눈금·검은 테두리를 연한 회색 실선으로, 가로축 시각이 0으로만 나오던
      // 표시 형식(#,##0)을 시:분으로, 120칸마다 하나만 보이던 가로축 눈금을 측정값마다 보이게 한다. 자료 선의 색은 그대로 둔다
      try {
        for (const path of Object.keys(zip.files).filter((name) => /^xl\/charts\/chart\d+\.xml$/.test(name))) {
          const chartXml = await zip.file(path).async('string');
          const tidy = chartXml
            .replace(/<c:majorGridlines>[\s\S]*?<\/c:majorGridlines>/g, () => '<c:majorGridlines><c:spPr><a:ln w="3175"><a:solidFill><a:srgbClr val="E3E3E3"/></a:solidFill><a:prstDash val="solid"/></a:ln></c:spPr></c:majorGridlines>')
            .replace(/<a:ln w="3175"><a:solidFill><a:srgbClr val="000000"\/>/g, () => '<a:ln w="3175"><a:solidFill><a:srgbClr val="BFBFBF"/>')
            .replace(/<a:ln w="12700"><a:solidFill><a:srgbClr val="808080"\/>/g, () => '<a:ln w="3175"><a:solidFill><a:srgbClr val="BFBFBF"/>')
            .replace(/<c:numFmt formatCode="#,##0_\);\[Red\]\\\(#,##0\\\)" sourceLinked="0"\/>/g, () => '<c:numFmt formatCode="h:mm" sourceLinked="0"/>')
            .replace(/<c:(tickLblSkip|tickMarkSkip) val="120"\/>/g, (w, tag) => `<c:${tag} val="1"/>`)
            // 가로축 이름: 축에는 측정 시각이 나오는데 이름은 'time (min)'이었다 → '측정 시각'
            .replace(/<a:t>time \(min\)<\/a:t>/g, () => '<a:t>측정 시각</a:t>')
            .replace(/<a:t>time<\/a:t>/g, () => '<a:t>측정 시각</a:t>').replace(/<a:t>(?: \(|min|\))<\/a:t>/g, () => '<a:t></a:t>');
          if (tidy !== chartXml) zip.file(path, tidy);
        }
      } catch (error) { console.error('그래프 정리 실패:', error); }
      // 시트 보기 정리: 양식은 시트마다 배율(70~100%)·보기 방식(일반/페이지 나누기 미리 보기)·선택 칸·스크롤 위치가 제각각이라
      // 파일을 열면 시트마다 모양이 달랐다 → 모든 시트를 일반 보기, 같은 배율, 눈금선 없이, 맨 위 A1에서 열리게 맞춘다
      try {
        let first = true;
        for (const path of sheetPathMap.values()) {
          const sheetFile = zip.file(path);
          if (!sheetFile) continue;
          const xml = await sheetFile.async('string');
          const view = `<sheetViews><sheetView${first ? ' tabSelected="1"' : ''} showGridLines="0" zoomScale="85" zoomScaleNormal="85" zoomScaleSheetLayoutView="85" workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>`;
          first = false;
          if (/<sheetViews>[\s\S]*?<\/sheetViews>/.test(xml)) zip.file(path, xml.replace(/<sheetViews>[\s\S]*?<\/sheetViews>/, () => view));
        }
      } catch (error) { console.error('시트 보기 정리 실패:', error); }
      // 노즐산정의 지점 표 늘리기 (주소로 칸을 찾는 다른 처리가 모두 끝난 뒤에 한다)
      if (nozzleExtraPointRows > 0) {
        try {
          await insertSheetRows(zip, '노즐산정', 20, nozzleExtraPointRows, (i) => {
            const point = sourcePoints[4 + i] || {};
            return { G: toNumber(point.ts), H: toNumber(point.tp), I: toNumber(point.sp), J: toNumber(point.dp), K: `${pointLabelOf(point, 4 + i)}지점` };
          });
        } catch (error) { console.error('노즐산정 지점 표 늘리기 실패:', error); }
      }
      // 노즐산정의 지점 표: 칸마다 네 변을 모두 긋는다 (양식은 옆 칸의 선에 기댄 칸이 있어, 엑셀에서 일부 선이 비어 보였다).
      // 바깥 둘레는 굵은 선, 위쪽은 평균 줄과 이어지므로 가는 선
      try {
        const nozzlePath = sheetPathMap.get('노즐산정');
        if (nozzlePath) await boxSheetRanges(zip, [{ path: nozzlePath, range: `G17:K${21 + Math.max(0, nozzleExtraPointRows)}` }], { top: 'thin' });
      } catch (error) { console.error('노즐산정 지점 표 테두리 긋기 실패:', error); }
      // 유량 기록부: 기록지 시트를 공정시험기준 ES 01114의 '배출가스 유량 측정표'(표 3) 꼴로 바꾼다 (노즐산정 지점 표를 늘린 뒤라 줄 번호가 확정되어 있다)
      if (exportSheetId === 'flow') {
        try {
          await reshapeFlowRecordSheet(zip, sheetPathMap.get(recordSheet), sourcePoints.slice(0, Math.max(1, nozzlePointCount)).map((point, index) => pointLabelOf(point, index)), is1f);
        } catch (error) { console.error('유량 측정표 만들기 실패:', error); }
      }
      await dotDateFormats(zip); // 모든 날짜 칸을 "26. 10. 21." 꼴로
      const output = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
      const blob = new Blob([output], { type: 'application/vnd.ms-excel.sheet.macroEnabled.12' });
      const url = URL.createObjectURL(blob);

      const link = document.createElement('a');
      link.href = url;
      const targetSheetTitle = sourceData.sheetTitle || activeSheet?.title || '먼지시료채취기록부';
      const exportNames = buildExportNames({ date: sourceData.date, title: targetSheetTitle, company: sourceData.company, location: sourceData.location, ext: 'xlsm', folderDate: getMeasurementStartDate(sourceData.company, sourceData.location, sourceData.date) });
      try { if (window.stackpilotDesktop?.noteDownloadFolder) window.stackpilotDesktop.noteDownloadFolder(exportNames.folder); } catch (error) { console.error(error); }
      link.setAttribute('download', exportNames.file);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
      spToast('엑셀 파일을 만들었습니다');
      spButtonDone();
    } catch (error) {
      console.error(error);
      alert(`템플릿 엑셀 저장 중 오류가 발생했습니다. 템플릿 파일 또는 입력값을 확인해주세요.\n\n(오류 내용: ${String(error?.message || error).slice(0, 300)})`);
    }
  };

  // ===== 통합시료채취기록부 =====
  const updateSamplingLogField = (key, value) => setSamplingLogData(prev => ({ ...prev, [key]: value }));
  // 시료채취자 명단: 프로그램에 한 번 등록해 두고 기록부마다 일차별로 고른다
  const [staffList, setStaffList] = useState(() => {
    try { return sanitizeStaffList(JSON.parse(localStorage.getItem(SAMPLING_LOG_STAFF_STORAGE_KEY) || '[]')); } catch (error) { console.error(error); return []; }
  });
  const [staffDraft, setStaffDraft] = useState({ name: '', rank: '' });
  const saveStaffList = (next) => {
    const clean = sanitizeStaffList(next);
    setStaffList(clean);
    try { localStorage.setItem(SAMPLING_LOG_STAFF_STORAGE_KEY, JSON.stringify(clean)); } catch (error) { console.error(error); }
  };
  const addStaffMember = () => {
    const name = staffDraft.name.trim();
    if (!name) return;
    const member = { name, rank: staffDraft.rank.trim() };
    saveStaffList([...staffList.filter((item) => item.name !== name), member]);
    setStaffDraft({ name: '', rank: staffDraft.rank });
    // 새로 추가한 사람은 쓰고 있는 일차(1일차와 날짜가 적힌 일차)에 바로 넣는다 → 따로 누르지 않아도 엑셀에 나온다
    setSamplingLogData((prev) => {
      const lists = Array.from({ length: 4 }, (_, i) => (Array.isArray(prev.staffByDay?.[i]) ? prev.staffByDay[i] : []));
      const next = lists.map((list, i) => ((i === 0 || prev.days?.[i]?.date) && !list.some((item) => item.name === name) && list.length < SAMPLING_LOG_STAFF_MAX ? [...list, member] : list));
      return { ...prev, staffByDay: next };
    });
  };
  const toggleSamplingLogStaff = (dayIdx, member) => setSamplingLogData((prev) => {
    const lists = Array.from({ length: 4 }, (_, i) => (Array.isArray(prev.staffByDay?.[i]) ? prev.staffByDay[i] : []));
    const has = lists[dayIdx].some((item) => item.name === member.name);
    if (!has && lists[dayIdx].length >= SAMPLING_LOG_STAFF_MAX) return prev;
    lists[dayIdx] = has ? lists[dayIdx].filter((item) => item.name !== member.name) : [...lists[dayIdx], { name: member.name, rank: member.rank }];
    return { ...prev, staffByDay: lists };
  });

  // ── 샘플러 프리셋의 Yd·ΔH@를 고치면, 그 샘플러를 골라 둔 열린 기록부와 통합시료채취기록부 칸도 따라 바꾼다 ──
  // (다른 창에서 고친 프리셋도 storage 동기화로 들어와 같은 규칙이 적용됨. 저장된 기록은 그대로)
  const prevSamplersRef = useRef(null);
  useEffect(() => {
    const prev = prevSamplersRef.current;
    prevSamplersRef.current = samplers;
    if (!prev || prev === samplers) return;
    const changed = samplers
      .map((cur) => ({ cur, old: prev.find((p) => String(p.id) === String(cur.id)) }))
      .filter(({ cur, old }) => old && (String(old.yd) !== String(cur.yd) || String(old.dHAt) !== String(cur.dHAt)));
    if (changed.length === 0) return;
    setFormData((form) => {
      const hit = changed.find(({ cur }) => String(cur.id) === String(form.samplerId));
      if (!hit) return form;
      return { ...form, gasMeterFactor: String(hit.cur.yd ?? ''), deltaHAt: String(hit.cur.dHAt ?? '') };
    });
  }, [samplers]);
  // 통합시료채취기록부 Yd는 통합시료채취기록부 창에서만 맞춘다 (여러 창이 임시본을 동시에 쓰면 서로 덮어쓰므로).
  // 직접 고친 칸(…YdManual)이 아니면 고른 샘플러 프리셋의 Yd를 늘 따라간다.
  const isSamplingLogWindow = selectedSheet === 'samplinglog';
  // 통합시료채취기록부 창이 열려 있다는 표시를 몇 초마다 남긴다: 다른 창에서 기록부를 저장하면 열린 이 창에만 바로 반영한다
  useEffect(() => {
    // 따로 연 창(solo)은 '열려 있는 통합시료채취기록부'로 치지 않는다. 창의 방식이 정해지기 전에도 표시하지 않는다
    if (!isSamplingLogWindow || samplingLogSolo || !samplingLogModeReady) return undefined;
    const id = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
    const beat = () => {
      try { localStorage.setItem(STORAGE_KEYS.samplingLogOpen, JSON.stringify({ id, at: Date.now() })); } catch (error) { console.error(error); }
    };
    const stop = () => {
      try {
        const current = JSON.parse(localStorage.getItem(STORAGE_KEYS.samplingLogOpen) || 'null');
        if (current && current.id === id) localStorage.removeItem(STORAGE_KEYS.samplingLogOpen);
      } catch (error) { console.error(error); }
    };
    beat();
    const timer = window.setInterval(beat, 4000);
    window.addEventListener('pagehide', stop);
    // 창이 열려 있는 동안 잠금을 잡고 있는다 (같이 열린 통합시료채취기록부 창이 둘이어도 되게 shared)
    let releaseLock = null;
    let closed = false;
    try {
      if (navigator.locks && typeof navigator.locks.request === 'function') {
        navigator.locks.request(SAMPLING_LOG_WINDOW_LOCK, { mode: 'shared' }, () => (closed ? undefined : new Promise((resolve) => { releaseLock = resolve; })))
          .catch((error) => console.error('통합시료채취기록부 창 잠금 실패:', error));
      }
    } catch (error) { console.error(error); }
    return () => {
      closed = true;
      if (releaseLock) releaseLock();
      window.clearInterval(timer); window.removeEventListener('pagehide', stop); stop();
    };
  }, [isSamplingLogWindow, samplingLogSolo, samplingLogModeReady]);
  useEffect(() => {
    if (!isSamplingLogWindow) return;
    setSamplingLogData((log) => {
      let next = log;
      const pick = (list, idKey, ydKey, manualKey) => {
        if (log[manualKey] === true) return;
        const found = list.find((item) => String(item.id) === String(log[idKey]));
        if (!found) return;
        const yd = String(found.yd ?? '');
        if (String(log[ydKey] ?? '') === yd) return;
        next = { ...next, [ydKey]: yd };
      };
      pick(samplers, 'particleSamplerId', 'particleSamplerYd', 'particleSamplerYdManual');
      pick(gasSamplers, 'gasSamplerId', 'gasSamplerYd', 'gasSamplerYdManual');
      return next;
    });
  }, [isSamplingLogWindow, samplers, gasSamplers, samplingLogData.particleSamplerId, samplingLogData.gasSamplerId, samplingLogData.particleSamplerYd, samplingLogData.gasSamplerYd, samplingLogData.particleSamplerYdManual, samplingLogData.gasSamplerYdManual]);

  // 기록부 한 건에서 통합시료채취기록부 일차 칸에 옮길 현장 값: 날씨, 기온(대기 온도), 기압(대기압). 빈 값은 빼서 통합시료채취기록부 값을 지우지 않는다
  const pickSiteWeatherFromReport = (report) => {
    const patch = {};
    const text = (v) => String(v ?? '').trim();
    if (text(report?.weather)) patch.weather = text(report.weather);
    if (text(report?.atmTemp)) patch.temp = text(report.atmTemp);
    if (text(report?.atmPressure)) patch.pressure = text(report.atmPressure);
    // 기록부에서 기상청 자료를 받아 두었으면 습도·풍향·풍속도 함께
    if (text(report?.weatherHumidity)) patch.humidity = text(report.weatherHumidity);
    if (text(report?.weatherWindDir)) patch.windDir = text(report.weatherWindDir);
    if (text(report?.weatherWindSpeed)) patch.windSpeed = text(report.weatherWindSpeed);
    return patch;
  };
  // 사업장·배출구(스택)·날짜가 모두 같은 저장 기록부 가운데 가장 최근 것의 현장 값
  const findSiteWeatherFromSavedReports = (date) => {
    const logCompany = normalizeSiteName(samplingLogData.company);
    const logStack = normalizeSiteName(samplingLogData.stackName);
    if (!logCompany || !logStack || !date) return {};
    const candidates = savedData.filter((report) => LOG_SOURCE_SHEETS.includes(resolveReportSheetId(report))
      && String(report?.date || '').trim() === date
      && normalizeSiteName(report?.company) === logCompany
      && normalizeSiteName(report?.location) === logStack);
    const merged = {};
    // savedData는 최근 저장 순이므로, 앞의 것(최근)이 우선
    candidates.forEach((report) => { Object.entries(pickSiteWeatherFromReport(report)).forEach(([key, value]) => { if (!(key in merged)) merged[key] = value; }); });
    return merged;
  };

  // 기록부 묶음(같은 사업장·배출구·날짜)을 통합시료채취기록부에 옮겨 적기: 사업장 정보, 입자 샘플러, 물질별 시각·가스미터 값
  // 기록부 묶음(group)의 값을 통합시료채취기록부(prev)에 옮겨 적은 새 통합기록부를 돌려준다 (prev는 바꾸지 않는다)
  const mergeSheetGroupIntoSamplingLog = (prev, group) => {
    const reports = Object.entries(group.bySheet);
    const next = { ...prev, rows: { ...prev.rows }, days: prev.days.map((d) => ({ ...d })) };
    if (group.company) next.company = group.company;
    if (group.location) next.stackName = group.location;
    // 측정일자별 일차 배정: 이미 같은 날짜의 일차가 있으면 그 칸, 없으면 빈 일차에 날짜를 채움 (최대 4일)
    const dayIndexFor = (date) => {
      if (!date) return 0;
      const found = next.days.findIndex((d) => d.date === date);
      if (found >= 0) return found;
      const empty = next.days.findIndex((d) => !d.date);
      if (empty >= 0) { next.days[empty] = { ...next.days[empty], date }; return empty; }
      return -1; // 일차 칸이 모두 찼음
    };
    // 그 기록부의 물질 줄 가운데 통합기록부에서 이미 의뢰해 둔 줄
    const requestedRowsOf = (sheetId) => (SHEET_TO_LOG_ROWS[sheetId] || []).map(String).filter((key) => prev.rows[key]?.requested);
    // 날짜를 일차에 미리 배정한다. 이미 의뢰해 둔 줄만 있는 기록부는 그 줄의 일차를 따르므로 새 일차를 만들지 않는다
    const datesToPlace = new Set(reports.filter(([sheetId]) => requestedRowsOf(sheetId).length === 0).map(([, r]) => String(r?.date || '').trim()).filter(Boolean));
    (group.dates || [group.date]).filter((d) => d && datesToPlace.has(d)).forEach((d) => dayIndexFor(d));
    const samplerSource = reports.map(([, r]) => r).find((r) => String(r?.samplerId || '').trim() !== '');
    if (samplerSource) {
      const found = samplers.find((item) => String(item.id) === String(samplerSource.samplerId));
      if (found) {
        next.particleSamplerId = String(found.id);
        next.particleSamplerYd = String(samplerSource.gasMeterFactor || found.yd || '');
        // 기록부에서 Yd를 프리셋과 다르게 적었으면 그 값을 직접 고친 값으로 지킨다
        next.particleSamplerYdManual = String(next.particleSamplerYd) !== String(found.yd ?? '');
      } else if (samplerSource.gasMeterFactor) {
        next.particleSamplerYd = String(samplerSource.gasMeterFactor);
        next.particleSamplerYdManual = true;
      }
    }
    reports.forEach(([sheetId, report]) => {
      const values = buildSamplingLogValuesFromReport(report);
      // 기록부에 없는 값(빈칸)으로 통합시료채취기록부에 직접 적은 값을 지우지 않는다
      const filledValues = Object.fromEntries(Object.entries(values).filter(([, v]) => v !== null && v !== undefined && String(v).trim() !== ''));
      const date = String(report?.date || '').trim();
      // 통합기록부에서 이미 의뢰해 둔 줄이 있으면 그 줄들만 채우고, 일차도 통합기록부에서 정해 둔 그대로 둔다.
      // (예전에는 기록부의 측정일자로 줄의 일차를 바꿔서, 'N일차만 보기'로 보던 줄이 다른 일차로 옮겨 가 안 보였고,
      //  금속 기록부를 저장하면 의뢰하지 않은 금속 줄까지 모두 체크됐다)
      const alreadyRequested = requestedRowsOf(sheetId);
      const dayIndex = alreadyRequested.length > 0 ? Number(prev.rows[alreadyRequested[0]].dayIndex) || 0 : dayIndexFor(date);
      if (dayIndex < 0) return;
      // 기록부에 적은 날씨·대기 온도·대기압을 그 일차의 현장기상에 옮긴다 (기록부에 값이 있는 것만).
      // 그 일차의 날짜가 기록부의 측정일자와 다르면(다른 날의 기상) 옮기지 않는다
      const dayDate = String(next.days[dayIndex]?.date || '').trim();
      if (!date || !dayDate || dayDate === date) {
        next.days[dayIndex] = { ...next.days[dayIndex], ...(dayDate || !date ? {} : { date }), ...pickSiteWeatherFromReport(report) };
      }
      const targetRows = new Set();
      (alreadyRequested.length > 0 ? alreadyRequested : (SHEET_TO_LOG_ROWS[sheetId] || [])).forEach((rowNum) => {
        targetRows.add(String(rowNum));
        // 같은 종으로 묶인 행(비소 입자상·가스상 등)은 의뢰 표시만 함께
        const sub = SAMPLING_LOG_SUBSTANCES.find((item) => String(item.row) === String(rowNum));
        if (sub) getSamplingLogRowsOfSpecies(sub).forEach((item) => {
          const pairKey = String(item.row);
          if (!targetRows.has(pairKey)) next.rows[pairKey] = { ...next.rows[pairKey], requested: true };
        });
      });
      targetRows.forEach((key) => {
        // 이미 의뢰해 둔 줄은 제 일차 그대로 ('따로' 둔 줄도 그대로)
        const keepDay = prev.rows[key]?.requested ? Number(prev.rows[key].dayIndex) || 0 : dayIndex;
        next.rows[key] = { ...next.rows[key], requested: true, dayIndex: keepDay, ...filledValues };
      });
    });
    next.rows = syncSamplingLogLinkedRows(next.rows);
    return next;
  };
  const applySheetGroupToSamplingLog = (group, { silent = false } = {}) => {
    if (!group) return;
    const reports = Object.entries(group.bySheet);
    if (reports.length === 0) return;
    // 일차 칸이 넘치는 날짜는 미리 계산 (상태 갱신 함수 안에서 모으면 실행 시점이 보장되지 않음)
    const overflowDates = (() => {
      const known = (samplingLogData.days || []).map((d) => d.date).filter(Boolean);
      const freeSlots = (samplingLogData.days || []).filter((d) => !d.date).length;
      const incoming = [...new Set([...(group.dates || [group.date]), ...reports.map(([, r]) => String(r?.date || '').trim())].filter(Boolean))];
      const fresh = incoming.filter((d) => !known.includes(d));
      return fresh.slice(freeSlots);
    })();
    setSamplingLogData(prev => mergeSheetGroupIntoSamplingLog(prev, group));
    if (overflowDates.length > 0) {
      alert(`통합시료채취기록부 일차 칸(${SAMPLING_LOG_DAY_SLOTS}일)이 모두 차서 ${overflowDates.join(', ')} 기록은 옮기지 못했습니다.\n새 통합시료채취기록부에서 옮겨 주세요.`);
    }
    if (!silent && overflowDates.length === 0) {
      const names = reports.map(([sheetId]) => SHEET_MENU.find((m) => m.id === sheetId)?.title || sheetId).join(', ');
      alert(`${group.company || '사업장'} 기록(${names})을 통합시료채취기록부에 옮겨 적었습니다.`);
    }
  };

  // 기록부 저장 시: 통합시료채취기록부가 비어 있거나 같은 사업장·배출구면 그 물질 행을 자동으로 채운다.
  //  - 통합시료채취기록부 창이 열려 있으면 그 창에 바로 반영한다 → 'window'
  //  - 닫혀 있으면 저장해 둔 통합시료채취기록부(같은 사업장·배출구, 같은 회차)에 반영해 새로 저장한다. 저장본이 없으면
  //    닫기 전에 적던 임시본(같은 사업장일 때) 또는 빈 기록부에서 새로 만든다 → 'saved'
  // savedReports: 방금 저장한 기록부까지 들어 있는 저장 목록 (닫혀 있을 때 이 목록 뒤에 통합기록부를 붙여 저장한다)
  const samplingLogAcceptsReport = (log, report) => {
    const company = String(report?.company || '').trim();
    const location = String(report?.location || '').trim();
    const logCompany = String(log?.company || '').trim();
    const logStack = String(log?.stackName || '').trim();
    const sameSite = normalizeSiteName(logCompany) === normalizeSiteName(company)
      && (!logStack || !location || normalizeSiteName(logStack) === normalizeSiteName(location));
    if (logCompany && !sameSite) return false;
    const date = String(report?.date || '').trim();
    // 같은 사업장이라도 그 통합시료채취기록부의 측정일과 멀리 떨어진 날(다른 회차)이면 섞지 않는다
    const logDates = (log?.days || []).map((d) => d.date).filter(Boolean);
    if (date && logDates.length > 0 && !logDates.includes(date)) {
      const nearest = Math.min(...logDates.map((d) => Math.abs(daysBetween(d, date))));
      if (!Number.isFinite(nearest) || nearest > CAMPAIGN_MAX_GAP_DAYS) return false;
      if (logDates.length >= SAMPLING_LOG_DAY_SLOTS) return false;
    }
    return true;
  };
  const syncSamplingLogFromSavedReport = async (report, savedReports = null) => {
    const sheetId = resolveReportSheetId(report);
    if (!LOG_SOURCE_SHEETS.includes(sheetId)) return false;
    const company = String(report?.company || '').trim();
    const location = String(report?.location || '').trim();
    const date = String(report?.date || '').trim();
    const group = { company, location, date, dates: date ? [date] : [], bySheet: { [sheetId]: report } };
    if (await isSamplingLogWindowOpen()) {
      if (!samplingLogAcceptsReport(samplingLogData, report)) return false;
      applySheetGroupToSamplingLog(group, { silent: true });
      return { how: 'window', reports: null };
    }
    // 창이 닫혀 있다: 사업장을 모르면 어느 통합기록부인지 정할 수 없다
    if (!company || !Array.isArray(savedReports) || !activeUser) return false;
    const savedLogs = savedReports
      .filter((item) => item && item.samplingLog && resolveReportSheetId(item) === 'samplinglog')
      .sort((a, b) => String(b.savedAt || '').localeCompare(String(a.savedAt || '')));
    const hasSite = (log) => normalizeSiteName(log?.company) === normalizeSiteName(company);
    const target = savedLogs.find((item) => hasSite(item.samplingLog) && samplingLogAcceptsReport(sanitizeSamplingLog(item.samplingLog), report));
    let base = target ? sanitizeSamplingLog(target.samplingLog) : null;
    if (!base) {
      // 저장본이 없으면: 닫기 전에 적던 임시본이 같은 사업장이면 그것을 잇는다
      try {
        const raw = samplingLogDraftKey ? localStorage.getItem(samplingLogDraftKey) : '';
        const draft = raw ? sanitizeSamplingLog(JSON.parse(raw)) : null;
        if (draft && hasSite(draft) && samplingLogAcceptsReport(draft, report)) base = draft;
      } catch (error) { console.error('통합시료채취기록부 임시본 읽기 실패:', error); }
    }
    if (!base) base = createEmptySamplingLog();
    const merged = resolveSamplingLogYds(sanitizeSamplingLog(mergeSheetGroupIntoSamplingLog(base, group)));
    if (JSON.stringify(merged) === JSON.stringify(resolveSamplingLogYds(base)) && target) return { how: 'saved', reports: null };
    const logReport = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      savedAt: new Date().toISOString(),
      user: activeUser,
      sheetId: 'samplinglog',
      sheetTitle: '통합시료채취기록부',
      date: merged.days.find((day) => day.date)?.date || '',
      company: merged.company,
      location: merged.stackName,
      sampler: '',
      isokineticStatus: '-',
      actualConcentration: '-',
      samplingLog: merged,
      // 기록부를 저장하면서 자동으로 만든 저장본 (다음 자동 반영 때는 새 줄을 늘리지 않고 이 저장본을 바꾼다)
      autoSynced: true,
    };
    const keep = target && target.autoSynced
      ? savedReports.filter((item) => !(item.id === target.id && item.savedAt === target.savedAt))
      : savedReports;
    // 저장은 부른 쪽(기록부 저장)이 한 번에 한다: 여기서 따로 저장하면 연달아 두 번 저장하게 된다
    return { how: 'saved', reports: [...keep, logReport] };
  };
  const updateSamplingLogDay = (idx, key, value) => setSamplingLogData(prev => ({
    ...prev,
    days: prev.days.map((day, i) => (i === idx ? { ...day, [key]: value } : day)),
  }));
  const updateSamplingLogRow = (rowKey, key, value) => setSamplingLogData(prev => {
    if (key === 'requested' || key === 'speciesSel') {
      // 같은 종의 행(암모니아 흡수액 2종, 비소 입자·가스상, 알데히드 3회차)은 의뢰 여부·종 선택을 함께 바꾼다
      const sub = SAMPLING_LOG_SUBSTANCES.find((item) => String(item.row) === String(rowKey));
      const keys = sub ? getSamplingLogRowsOfSpecies(sub).map((item) => String(item.row)) : [String(rowKey)];
      const rows = { ...prev.rows };
      keys.forEach((k) => { rows[k] = { ...rows[k], [key]: value }; });
      // 새로 의뢰 표시한 줄은, 일차를 같이 쓰는 묶음에 이미 의뢰한 줄이 있으면 그 일차를 따른다 ('따로' 둔 줄은 기준으로 삼지 않는다)
      if (key === 'requested' && value) {
        const dayGroup = getSamplingLogDayGroup(rowKey);
        const mate = dayGroup ? dayGroup.map(String).find((k) => !keys.includes(k) && prev.rows[k]?.requested && !prev.rows[k]?.dayAlone) : null;
        keys.forEach((k) => { rows[k] = { ...rows[k], dayAlone: false, ...(mate ? { dayIndex: prev.rows[mate].dayIndex } : {}) }; });
        // VOCs: 이미 의뢰한 줄과 같은 백이면 그 줄의 시각·가스미터 값을 이어받는다
        keys.forEach((k) => { rows[k] = adoptSamplingLogSharedSample(rows, k); });
      }
      return { ...prev, rows };
    }
    if (key === 'collector') {
      const sub = SAMPLING_LOG_SUBSTANCES.find((item) => String(item.row) === String(rowKey));
      const current = prev.rows[rowKey] || {};
      const before = getSamplingLogCollectorPlan(sub, current.collector);
      const after = getSamplingLogCollectorPlan(sub, value);
      const next = { ...current, collector: value };
      ['suctionRate', 'targetVolume'].forEach((field) => {
        const now = String(current[field] ?? '').trim();
        if (now === '' || now === before[field]) next[field] = after[field];
      });
      // VOCs: 바꾼 채취 기구로 이미 채취하는 줄이 있으면 그 줄의 시각·가스미터 값을 이어받는다
      const rowsAfter = { ...prev.rows, [rowKey]: next };
      return { ...prev, rows: { ...rowsAfter, [rowKey]: adoptSamplingLogSharedSample(rowsAfter, rowKey) } };
    }
    if (key === 'dayAlone') {
      if (!canSamplingLogDayAlone(rowKey)) return prev;
      // 이 줄만 다른 일차로 두기 / 다시 묶음을 따르기 (다시 따를 때는 묶음의 일차로 돌아간다)
      const rows = { ...prev.rows, [rowKey]: { ...prev.rows[rowKey], dayAlone: Boolean(value) } };
      if (!value) {
        const dayGroup = getSamplingLogDayGroup(rowKey);
        const mate = dayGroup ? dayGroup.map(String).find((k) => k !== String(rowKey) && prev.rows[k]?.requested && !prev.rows[k]?.dayAlone) : null;
        if (mate) rows[rowKey] = { ...rows[rowKey], dayIndex: prev.rows[mate].dayIndex };
        // VOCs: 다시 묶음을 따르면 같은 백의 시각·가스미터 값도 이어받는다
        rows[rowKey] = adoptSamplingLogSharedSample(rows, rowKey);
      }
      return { ...prev, rows };
    }
    if (SAMPLING_LOG_LINKED_FIELDS.includes(key)) {
      // 한 번에 채취하는 줄(비소 입자상·가스상)은 일차·시각·가스미터 값·온도·압력을 함께 바꾼다
      const rows = { ...prev.rows };
      getSamplingLogLinkedRowKeys(rowKey).forEach((k) => { rows[k] = { ...rows[k], [key]: value }; });
      // VOCs: 같은 백에 함께 채취하는 줄은 시각·가스미터 값을 같이 바꾼다
      if (SAMPLING_LOG_SHARED_SAMPLE_FIELDS.includes(key)) getSamplingLogSharedSampleMates(prev.rows, rowKey).forEach((k) => { rows[k] = { ...rows[k], [key]: value }; });
      // 일차를 같이 쓰는 묶음(중금속, 암모니아, 알데하이드, VOCs): 의뢰 표시한 줄은 모두 같은 일차로.
      // '따로' 둔 줄은 제 일차만 바뀌고, 묶음이 바뀔 때도 따라가지 않는다
      if (key === 'dayIndex' && !prev.rows[rowKey]?.dayAlone) {
        const dayGroup = getSamplingLogDayGroup(rowKey);
        if (dayGroup) dayGroup.map(String).forEach((k) => { if (rows[k]?.requested && !rows[k]?.dayAlone) rows[k] = { ...rows[k], dayIndex: value }; });
      }
      return { ...prev, rows };
    }
    return { ...prev, rows: { ...prev.rows, [rowKey]: { ...prev.rows[rowKey], [key]: value } } };
  });
  const handleSamplingLogParticleSampler = (id) => {
    const found = samplers.find((item) => String(item.id) === String(id));
    setSamplingLogData(prev => ({ ...prev, particleSamplerId: id, particleSamplerYd: found ? String(found.yd) : prev.particleSamplerYd, particleSamplerYdManual: false }));
  };
  const handleSamplingLogGasSampler = (id) => {
    const found = gasSamplers.find((item) => String(item.id) === String(id));
    setSamplingLogData(prev => ({ ...prev, gasSamplerId: id, gasSamplerYd: found ? String(found.yd) : prev.gasSamplerYd, gasSamplerYdManual: false }));
  };
  const resetSamplingLogForm = () => {
    if (!window.confirm('입력 중인 통합시료채취기록부 내용을 모두 지울까요?')) return;
    setSamplingLogData(createEmptySamplingLog());
    unsavedRef.current = false;
  };

  // Yd 칸이 비어 있으면 선택한 샘플러 프리셋의 Yd를 사용
  const resolveSamplingLogYds = (log) => {
    const next = { ...log };
    if (!String(next.particleSamplerYd || '').trim()) {
      const found = samplers.find((item) => String(item.id) === String(next.particleSamplerId));
      if (found) next.particleSamplerYd = String(found.yd);
    }
    if (!String(next.gasSamplerYd || '').trim()) {
      const found = gasSamplers.find((item) => String(item.id) === String(next.gasSamplerId));
      if (found) next.gasSamplerYd = String(found.yd);
    }
    return next;
  };

  const buildSamplingLogReport = () => {
    const log = resolveSamplingLogYds(sanitizeSamplingLog(samplingLogData));
    const firstDay = log.days.find((day) => day.date)?.date || '';
    return {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      savedAt: new Date().toISOString(),
      user: activeUser,
      sheetId: 'samplinglog',
      sheetTitle: '통합시료채취기록부',
      date: firstDay,
      company: log.company,
      location: log.stackName,
      sampler: '',
      isokineticStatus: '-',
      actualConcentration: '-',
      samplingLog: log,
    };
  };

  const handleSaveSamplingLog = async ({ silent = false } = {}) => {
    if (!activeUser || !isUserUnlocked) {
      alert('저장하려면 먼저 로그인해주세요.');
      return false;
    }
    const nextReports = [...activeUserReports, buildSamplingLogReport()];
    try {
      await persistReportsEncrypted(activeUser, nextReports);
      setActiveUserReports(nextReports);
      unsavedRef.current = false;
      if (!silent) { alert(`[${displayUserNameWithFallback}] 통합시료채취기록부가 저장되었습니다.`); spButtonDone(); }
      return true;
    } catch (error) {
      console.error(error);
      alert('암호화 저장 중 오류가 발생했습니다.');
      return false;
    }
  };

  // ── 저장하지 않은 입력 확인: 창을 닫거나 새 기록지를 열기 전에 묻는다 ──
  useEffect(() => {
    const markDirty = (event) => {
      const target = event.target;
      if (target && target.closest && target.closest('.ds-page')) unsavedRef.current = true;
    };
    document.addEventListener('input', markDirty, true);
    document.addEventListener('change', markDirty, true);
    // 웹 브라우저에서는 기본 확인창으로 막는다 (데스크톱 앱은 메인 프로세스가 저장 여부를 묻는다)
    const onBeforeUnload = (event) => {
      if (window.stackpilotDesktop || !unsavedRef.current) return;
      event.preventDefault();
      event.returnValue = '';
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => {
      document.removeEventListener('input', markDirty, true);
      document.removeEventListener('change', markDirty, true);
      window.removeEventListener('beforeunload', onBeforeUnload);
    };
  }, []);
  useEffect(() => {
    window.__stackpilotHasUnsaved = () => Boolean(unsavedRef.current && selectedSheet && activeUser && isUserUnlocked);
    window.__stackpilotSaveBeforeClose = () => (selectedSheet === 'samplinglog'
      ? handleSaveSamplingLog({ silent: true })
      : handleSave(null, { silent: true }));
  });
  // ── 자동 임시 저장 (통합시료채취기록부는 따로 임시본을 둔다) ──
  const sheetDraftKey = activeUser && isUserUnlocked && selectedSheet && selectedSheet !== 'samplinglog'
    ? getSheetDraftStorageKey(activeUser, selectedSheet) : '';
  const sheetDraftKeyRef = useRef('');
  sheetDraftKeyRef.current = sheetDraftKey;
  const sheetDraftAskedRef = useRef('');
  const sheetDraftHoldRef = useRef(false);
  const discardSheetDraft = () => {
    try { if (sheetDraftKeyRef.current) localStorage.removeItem(sheetDraftKeyRef.current); } catch (error) { console.error(error); }
  };
  // 적는 대로 잠깐 뒤에 남긴다. 저장했거나 불러온 직후처럼 고친 것이 없을 때는 남기지 않는다
  useEffect(() => {
    if (!sheetDraftKey || !unsavedRef.current || sheetDraftHoldRef.current) return undefined;
    const timer = window.setTimeout(() => {
      if (!unsavedRef.current || sheetDraftHoldRef.current) return;
      try {
        localStorage.setItem(sheetDraftKey, JSON.stringify({ t: new Date().toISOString(), sheetId: selectedSheet, form: formData }));
      } catch (error) { console.error('임시 저장 실패:', error); }
    }, 700);
    return () => window.clearTimeout(timer);
  }, [formData, sheetDraftKey]);
  // 기록부를 열었을 때 남아 있는 임시본이 있으면 이어서 열지 묻는다 (저장본을 불러오며 연 창에서는 묻지 않는다)
  useEffect(() => {
    if (!sheetDraftKey || !isStorageHydrated || sheetDraftAskedRef.current === sheetDraftKey) return;
    sheetDraftAskedRef.current = sheetDraftKey;
    if (/[#&]load=/.test(window.location.hash)) return;
    let draft = null;
    try { draft = JSON.parse(localStorage.getItem(sheetDraftKey) || 'null'); } catch { draft = null; }
    if (!draft || !draft.form || typeof draft.form !== 'object') return;
    sheetDraftHoldRef.current = true;
    const form = draft.form;
    const what = [form.company, form.location, form.date ? dotDate(form.date) : ''].map((v) => String(v || '').trim()).filter(Boolean).join(' · ') || '(사업장명·날짜를 적기 전)';
    const key = sheetDraftKey;
    const sheetId = selectedSheet;
    window.setTimeout(async () => {
      const answer = await spChoice({
        title: '저장하지 않고 작성하던 내용이 있습니다',
        lines: [what, `마지막으로 적은 때: ${formatSavedDateTime(draft.t)}`],
        primary: '이어서 열기',
        secondary: '지우고 새로 시작',
      });
      sheetDraftHoldRef.current = false;
      if (answer === 'secondary') {
        try { localStorage.removeItem(key); } catch (error) { console.error(error); }
        return;
      }
      setFormData(() => {
        const nextForm = { ...createInitialFormData() };
        Object.keys(nextForm).forEach((field) => {
          if (!Object.prototype.hasOwnProperty.call(form, field)) return;
          if (field === 'gasMeters') {
            const pointCount = Array.isArray(form.points) && form.points.length > 0 ? form.points.length : nextForm.points.length;
            nextForm.gasMeters = normalizeGasMeterRows(form.gasMeters, pointCount);
          } else {
            nextForm[field] = form[field];
          }
        });
        nextForm.impingers = normalizeImpingers(nextForm.impingers, getImpingerStageCount(sheetId));
        return nextForm;
      });
      // 아직 저장한 것이 아니므로 "저장하지 않은 내용"으로 둔다
      unsavedRef.current = true;
    }, 1400);
  }, [sheetDraftKey, isStorageHydrated]);
  useEffect(() => { window.__stackpilotDiscardDraft = discardSheetDraft; });
  // 사업장명·배출구가 같은 지난 저장본(가장 최근 것)의 굴뚝 제원. 굴뚝 치수 칸이 아직 비어 있을 때만 가져올지 묻는다.
  // 피토관 계수는 교정할 때마다 달라지므로 가져오지 않는다 (프리셋에서 고른다)
  const STACK_SPEC_FIELDS = ['totalStackDepth', 'flangeLength', 'stackDiameter', 'stackShape', 'stackSide', 'stackOrientation', 'rectReduce', 'standardO2'];
  const specOfferKey = `${normalizeSiteName(formData.company)}|${normalizeSiteName(formData.location)}`;
  const specOffer = (() => {
    if (!selectedSheet || selectedSheet === 'samplinglog') return null;
    if (!String(formData.company || '').trim() || !String(formData.location || '').trim()) return null;
    if (specOfferClosed === specOfferKey) return null;
    const filled = (value) => String(value ?? '').trim() !== '';
    if (filled(formData.totalStackDepth) || filled(formData.flangeLength) || filled(formData.stackDiameter)) return null;
    const source = savedData.find((report) => resolveReportSheetId(report) !== 'samplinglog'
      && `${normalizeSiteName(report.company)}|${normalizeSiteName(report.location)}` === specOfferKey
      && (filled(report.totalStackDepth) || filled(report.stackDiameter)));
    if (!source) return null;
    const rect = source.stackShape === 'rect';
    const parts = [
      rect ? '사각' : '원형',
      filled(source.totalStackDepth) ? `총 측정 깊이 ${source.totalStackDepth} m` : '',
      filled(source.flangeLength) ? `플랜지 ${source.flangeLength} m` : '',
      filled(source.stackDiameter) ? `${rect ? '깊이' : '내경'} ${source.stackDiameter} m` : '',
      rect && filled(source.stackSide) ? `폭 ${source.stackSide} m` : '',
      source.stackOrientation === 'horizontal' ? '수평' : '수직',
      filled(source.standardO2) ? `표준산소 ${source.standardO2} %` : '',
    ].filter(Boolean);
    const sheetLabel = SHEET_SHORT_LABELS[resolveReportSheetId(source)] || '';
    return { source, text: parts.join(' · '), from: [source.date ? dotDate(source.date) : '', sheetLabel].filter(Boolean).join(' ') };
  })();
  const applySpecOffer = () => {
    if (!specOffer) return;
    const source = specOffer.source;
    setFormData((prev) => {
      const next = { ...prev };
      STACK_SPEC_FIELDS.forEach((field) => {
        if (source[field] !== undefined && source[field] !== null && String(source[field]) !== '') next[field] = source[field];
      });
      return next;
    });
    unsavedRef.current = true;
    spToast('지난 기록의 굴뚝 제원을 채웠습니다');
  };
  const startNewRecord = () => {
    if (unsavedRef.current && !window.confirm('저장하지 않은 내용이 있습니다.\n저장하지 않고 새 기록지를 열까요?')) return;
    unsavedRef.current = false;
    discardSheetDraft();
    window.location.reload();
  };

  const extractSerialFromName = (name) => {
    const text = String(name || '').trim();
    const match = /\(([^)]+)\)\s*$/.exec(text);
    return match ? match[1].trim() : text;
  };

  // '시료채취 작성' 시트를 채우면 날짜별 시트는 양식 수식으로 자동 완성됨
  // 공개 양식으로 통합시료채취기록부 내보내기 — 배포용 빌드에서 사용. 의뢰 표시한 항목만 적는다
  const exportOpenSamplingLogExcel = async (sourceReport = null) => {
    try {
      const log = resolveSamplingLogYds(sanitizeSamplingLog(sourceReport && sourceReport.samplingLog ? sourceReport.samplingLog : samplingLogData));
      const samplerName = (list, id) => {
        const found = list.find((item) => String(item.id) === String(id));
        return found ? [found.name, found.sn].filter(Boolean).join(' ') : '';
      };
      const rows = SAMPLING_LOG_SUBSTANCES.filter((sub) => log.rows[String(sub.row)]?.requested).map((sub) => {
        const row = log.rows[String(sub.row)];
        const volume = calcSamplingLogVolume(log, sub);
        const species = Array.isArray(sub.options) && Array.isArray(row.speciesSel) && row.speciesSel.length > 0 ? ` (${row.speciesSel.join(', ')})` : '';
        const notes = [];
        if (Array.isArray(sub.collectors)) notes.push(SAMPLING_LOG_COLLECTOR_LABEL[row.collector] || row.collector || sub.collectorDefault || sub.collectors[0]);
        if (String(row.targetVolume || '').trim()) notes.push(`목표 ${row.targetVolume} L`);
        if (String(row.testPeriod || '').trim()) notes.push(/^\d+$/.test(String(row.testPeriod).trim()) ? `시험기한 ${row.testPeriod}일` : String(row.testPeriod));
        return {
          sampleNo: buildSamplingLogSampleNo(log, sub),
          name: Array.isArray(sub.options) ? samplingLogSpeciesName(sub, row) : `${sub.name}${species}`,
          date: log.days[row.dayIndex]?.date || '',
          start: row.start, end: row.end, meterStart: row.meterStart, meterEnd: row.meterEnd,
          volume: Number.isFinite(volume) ? Number(roundFinal(volume, samplingLogVolumeDigits(sub).calc, samplingLogVolumeDigits(sub).show)) : null,
          temp: row.temp, pressure: row.pressureH2O, suctionRate: row.suctionRate,
          note: notes.join(' · '),
        };
      });
      const sheets = buildSamplingLogSheets({
        company: log.company, industry: log.industry, facility: log.facility, stackName: log.stackName,
        requestedCount: getSamplingLogStats(log).requestedCount,
        samplers: [
          { label: '입자 시료채취기', name: samplerName(samplers, log.particleSamplerId), yd: log.particleSamplerYd },
          { label: '가스 시료채취기', name: samplerName(gasSamplers, log.gasSamplerId), yd: log.gasSamplerYd },
        ],
        days: log.days, rows,
      });
      const buffer = await buildWorkbook(sheets);
      const firstDay = log.days.find((day) => day.date)?.date || new Date().toISOString().slice(0, 10);
      downloadExportFile(buffer, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buildExportNames({ date: firstDay, title: '통합시료채취기록부', company: log.company, location: log.stackName, ext: 'xlsx', folderDate: getMeasurementStartDate(log.company, log.stackName, firstDay, log) }));
    } catch (error) {
      console.error(error);
      alert('통합시료채취기록부 엑셀 저장 중 오류가 발생했습니다. 입력값을 확인해주세요.');
    }
  };

  const exportSamplingLogExcel = async (sourceReport = null) => {
    if (IS_DESKTOP_BUILD) { await exportOpenSamplingLogExcel(sourceReport); return; }
    try {
      const log = resolveSamplingLogYds(sanitizeSamplingLog(sourceReport && sourceReport.samplingLog ? sourceReport.samplingLog : samplingLogData));
      const response = await fetch(`${import.meta.env.BASE_URL}templates/${SAMPLING_LOG_TEMPLATE_FILE}`);
      if (!response.ok) throw new Error('템플릿 파일을 불러오지 못했습니다.');
      const zip = await JSZip.loadAsync(await response.arrayBuffer());
      const workbookFile = zip.file('xl/workbook.xml');
      const relsFile = zip.file('xl/_rels/workbook.xml.rels');
      if (!workbookFile || !relsFile) throw new Error('템플릿 workbook 구조를 찾지 못했습니다.');
      let workbookXml = await workbookFile.async('string');
      const sheetPathMap = buildSheetPathMap(workbookXml, await relsFile.async('string'));
      const inputSheet = '시료채취 작성';
      if (!sheetPathMap.has(inputSheet)) throw new Error(`템플릿 시트 누락: ${inputSheet}`);

      const updates = [];
      const add = (ref, value) => updates.push({ ref, value });
      const textOrNull = (v) => { const t = String(v ?? '').trim(); return t ? t : null; };
      const numOrText = (v) => {
        const t = String(v ?? '').trim();
        if (!t) return null;
        return /^-?\d+(\.\d+)?$/.test(t) ? parseFloat(t) : t;
      };

      const gasSampler = gasSamplers.find((item) => String(item.id) === String(log.gasSamplerId));
      add('P2', textOrNull(log.siteAbbr));
      const particleIndex = samplers.findIndex((item) => String(item.id) === String(log.particleSamplerId));
      add('P3', particleIndex >= 0 ? `입자샘플러${particleIndex + 1}` : null);
      add('R3', gasSampler ? `가스샘플러${gasSampler.id}` : null);
      add('C4', textOrNull(log.company));
      add('F4', textOrNull(log.industry));
      add('J4', textOrNull(log.facility));
      add('M4', textOrNull(log.stackName));

      log.days.forEach((day, idx) => {
        const r = 6 + idx;
        add(`C${r}`, toExcelDateSerial(day.date));
        add(`D${r}`, textOrNull(day.weather));
        add(`E${r}`, toNumber(day.temp));
        add(`G${r}`, toNumber(day.humidity));
        add(`I${r}`, toNumber(day.pressure));
        add(`K${r}`, textOrNull(day.windDir));
        add(`M${r}`, toNumber(day.windSpeed));
      });
      for (let i = 0; i < 5; i++) {
        const r = 6 + i;
        const ps = samplers[i];
        add(`O${r}`, ps ? `#${i + 1}` : null);
        add(`P${r}`, ps ? extractSerialFromName(ps.name) : null);
        add(`Q${r}`, ps ? toNumber(ps.yd) : null);
        const gs = gasSamplers[i];
        add(`R${r}`, gs ? `#${gs.id}` : null);
        // 가스 샘플러 일련번호가 숫자뿐이면 숫자로 (엑셀의 '텍스트 형식 숫자' 표시 방지)
        add(`S${r}`, gs ? (/^\d+$/.test(String(gs.sn || '').trim()) ? Number(gs.sn) : gs.sn) : null);
        add(`T${r}`, gs ? toNumber(gs.yd) : null);
      }

      // 고른 샘플러가 표(6~10행)에 들어 있을 때 표에 적히는 Yd (없으면 NaN)
      const particleTableYd = particleIndex >= 0 && particleIndex < 5 ? toNumber(samplers[particleIndex].yd) : NaN;
      const gasIndex = gasSamplers.findIndex((item) => String(item.id) === String(log.gasSamplerId));
      const gasTableYd = gasIndex >= 0 && gasIndex < 5 ? toNumber(gasSamplers[gasIndex].yd) : NaN;

      // sampler No.: 제 줄의 의뢰 칸을 보고, 샘플러를 고르지 않았으면 0이 아니라 빈칸으로 (양식은 알데히드 2·3회차가 1회차 줄을 보았다)
      Object.entries(SAMPLING_LOG_SAMPLER_NAME_ROWS).forEach(([col, list]) => list.forEach((r) => {
        // 의뢰 칸이 윗줄과 병합된 줄(비소 가스상)은 윗줄의 의뢰 칸을 본다
        const checkRow = SAMPLING_LOG_SUBSTANCES.find((item) => item.row === r)?.sameAs || r;
        add(`E${r}`, { formula: `IF(OR(C${checkRow}="",$${col}$3=""),"",$${col}$3)` });
      }));
      const longNameRows = new Map(); // 행 → 줄 수 (물질명을 여러 줄로 적은 행)
      SAMPLING_LOG_SUBSTANCES.forEach((sub) => {
        const r = sub.row;
        const row = log.rows[String(r)];
        const on = Boolean(row && row.requested);
        const day = on ? log.days[row.dayIndex] : null;
        if (!SAMPLING_LOG_MERGED_CHECK_ROWS.has(r)) add(`C${r}`, on ? 'O' : null);
        if (Array.isArray(sub.options)) {
          // 알데히드: 한 종만 의뢰하면 그 종의 이름, 둘 다이면 묶음 이름
          add(`B${r}`, samplingLogSpeciesName(sub, row));
        }
        add(`D${r}`, on ? buildSamplingLogSampleNo(log, sub) : null);
        // 채취 기구를 고르는 물질(이황화탄소·이황화메틸): sampler No. 칸에 고른 기구(흡착관/테들러백)를 적는다
        // (흡수액은 가스 샘플러로 채취하므로 양식의 가스 샘플러 번호 수식을 그대로 둔다)
        if (Array.isArray(sub.collectors) && row.collector !== '흡수액') add(`E${r}`, on ? (SAMPLING_LOG_COLLECTOR_EXCEL[row.collector || sub.collectorDefault || sub.collectors[0]] || row.collector || sub.collectorDefault || sub.collectors[0]) : null);
        add(`F${r}`, on ? toExcelDateSerial(day?.date) : null);
        add(`G${r}`, on ? toExcelTimeFraction(row.start) : null);
        add(`H${r}`, on ? toExcelTimeFraction(row.end) : null);
        // 양식에서 회색인 칸에는 적지 않는다 (화면에서도 빈 회색 칸): 분석기 줄의 가스미터 값·흡입속도·목표, 가스 샘플러를 쓰지 않는 줄의 온도·압력
        const meterRow = samplingLogUsesMeter(sub);
        const gasMeterRow = samplingLogUsesGasMeter(sub, row);
        add(`I${r}`, on && meterRow ? toNumber(row.meterStart) : null);
        add(`J${r}`, on && meterRow ? toNumber(row.meterEnd) : null);
        // 채취유량(K): 숫자를 박지 않고 수식으로 둔다 → 엑셀에서 시작·종료값을 고치면 따라 바뀐다.
        // 양식은 고른 샘플러와 상관없이 입자 4번(Q9)·가스 1번(T6)의 Yd만 곱했다 → 고른 샘플러의 Yd를 곱한다.
        // 고른 샘플러가 표(O6:T10)에 있고 그 Yd를 그대로 쓰면 양식 원본의 '표에서 찾는' 수식을 두고,
        // Yd를 직접 적었거나 표 밖의 샘플러면 그 값을 수식 안에 적는다. 화면과 같은 자리수로 맺는다(아래).
        const kKind = sub.kind === 'particle' ? 'particle' : (sub.kind === 'gas' || row?.collector === '흡수액') ? 'gas' : (sub.kind === 'box' || sub.kind === 'plain') ? 'diff' : '';
        // 채취유량은 최종값: 셋째 자리까지 구해 버리고 둘째 자리로 4사5입. 표준 채취량(V)은 맺지 않은 원래 양으로 계산한다
        let rawVolumeExpr = '';
        if (kKind === 'diff') rawVolumeExpr = `(J${r}-I${r})`;
        else if (kKind) {
          const used = parseFloat(kKind === 'particle' ? log.particleSamplerYd : log.gasSamplerYd);
          const yd = Number.isFinite(used) && used > 0 ? used : 1;
          const lookup = kKind === 'particle' ? SAMPLING_LOG_YD_LOOKUP.particle : SAMPLING_LOG_YD_LOOKUP.gas;
          const tableYd = kKind === 'particle' ? particleTableYd : gasTableYd;
          rawVolumeExpr = `(J${r}-I${r})*${tableYd === yd ? lookup : yd}`;
        }
        const volDigits = samplingLogVolumeDigits(sub);
        if (rawVolumeExpr) add(`K${r}`, { formula: `IF(OR(I${r}="",J${r}=""),"",${finalFormula(rawVolumeExpr, volDigits.calc, volDigits.show)})` });
        add(`L${r}`, on && gasMeterRow ? toNumber(row.temp) : null);
        add(`M${r}`, on && gasMeterRow ? toNumber(row.pressureH2O) : null);
        // 흡입속도·목표 칸이 구리 줄과 병합된 줄(카드뮴 ~ 아연)에는 적지 않는다 (구리 줄의 값이 병합 칸 전체에 보인다)
        if (!SAMPLING_LOG_MERGED_PLAN_ROWS.has(r)) {
          add(`O${r}`, meterRow ? numOrText(row.suctionRate) : null);
          add(`P${r}`, meterRow ? numOrText(row.targetVolume) : null);
        }
        add(`Q${r}`, numOrText(row.duration));
        add(`S${r}`, numOrText(row.testPeriod));
        // 표준 채취량(V): 게이지압(N)이 비면 양식 수식이 #VALUE!를 내므로 빈 압력은 0으로 본다
        if (r >= 14) {
          // 게이지압(N): 양식은 가스 샘플러 줄에만 수식이 있어서, 다른 줄(금속·수은·이황화탄소·VOCs 등)은 압력을 적어도
          // 표준 채취량에 반영되지 않았다 → 모든 줄에 같은 수식을 둔다
          add(`N${r}`, { formula: `IF(M${r}="","",M${r}/13.6)` });
          // 대기압: 그 줄을 채취한 날의 대기압을 쓴다 (그날 값이 비면 1일차). 양식 원본도 날짜(F)로 그날 기압을 찾도록 고쳐 두었다
          const dayRow = on && String(day?.pressure ?? '').trim() ? 6 + row.dayIndex : 6;
          // 온도(L)를 적지 않은 줄은 0 ℃로 계산하지 않고 비워 둔다
          add(`V${r}`, { formula: rawVolumeExpr
            ? `IF(OR(K${r}="",$L${r}=""),"",${finalFormula(`${rawVolumeExpr}*(273/(273+$L${r}))*($I$${dayRow}+N($N${r}))/760`, volDigits.calc, volDigits.show)})`
            : `IF(OR(K${r}="",$L${r}=""),"",K${r}*(273/(273+$L${r}))*($I$${dayRow}+N($N${r}))/760)` });
        }
      });

      // 시료채취자: 1일차는 59·60행(직급·이름), 2일차는 61·62행. 3·4일차는 양식에 자리가 없어 일차별 시트에 글자로 적는다
      // (일차별 시트가 이 칸들을 읽는다). 고르지 않은 자리는 비운다 → 양식에 적혀 있던 예시 이름이 남지 않는다
      const STAFF_ROWS = [59, 61];
      const STAFF_COLS = ['E', 'F', 'G', 'H', 'I', 'K', 'L', 'M', 'N'];
      const staffDayInUse = (dayIdx) => Boolean(log.days[dayIdx]?.date) || SAMPLING_LOG_SUBSTANCES.some((sub) => { const row = log.rows[String(sub.row)]; return row && row.requested && Number(row.dayIndex) === dayIdx; });
      // 그 일차에 고른 사람. 아무도 고르지 않았으면, 쓰는 일차에는 프로그램에 등록된 명단을 그대로 쓴다
      const staffOfDay = (dayIdx) => {
        const list = Array.isArray(log.staffByDay?.[dayIdx]) ? log.staffByDay[dayIdx] : [];
        if (list.length > 0) return list;
        return staffDayInUse(dayIdx) || dayIdx === 0 ? staffList.slice(0, SAMPLING_LOG_STAFF_MAX) : [];
      };
      STAFF_ROWS.forEach((rankRow, dayIdx) => {
        const list = staffOfDay(dayIdx);
        STAFF_COLS.forEach((col, i) => {
          add(`${col}${rankRow}`, textOrNull(list[i]?.rank));
          add(`${col}${rankRow + 1}`, textOrNull(list[i]?.name));
        });
      });
      add('C59', { formula: 'IF(C6="","",C6)' }); // 양식은 MIN(C6:C8)이라 1일차 날짜가 비면 2일차 날짜가 나왔다
      // 의뢰 개수: 줄 수가 아니라 화면과 같은 종 수 (포름알데하이드·아세트알데하이드는 각각 1종, 알데히드 3회차·암모니아 2줄은 한 번만)
      add('C63', { formula: buildSamplingLogCountFormula(log) });
      const inputPath = sheetPathMap.get(inputSheet);
      const inputXml = await zip.file(inputPath).async('string');
      zip.file(inputPath, repairOrphanSharedFormulas(inputXml, patchWorksheetXml(inputXml, updates, { removeMerges: SAMPLING_LOG_UNMERGE_ON_EXPORT }))
        // 틀 고정: 머리줄(11~12행) 바로 아래에서 고정한다 (양식은 첫 물질인 먼지 줄까지 고정돼 있어 먼지 줄이 머리줄처럼 붙어 다녔다)
        .replace(/<pane\b([^>]*)\bySplit="13"([^>]*)\btopLeftCell="C14"/, (w, a, b) => `<pane${a}ySplit="12"${b}topLeftCell="C13"`));

      // 날짜별 시트: 양식에는 1·2일차 시트만 있으므로, 완전한 1일차 시트를 복사해
      // 각 일차가 입력 시트의 자기 날짜 행(6행=1일차 … 9행=4일차)을 읽도록 만든다.
      // 2일차 시트도 다시 만든다 (양식의 2일차 시트는 B15 수식이 빠져 있음)
      {
        const templateDaySheets = Array.from(workbookXml.matchAll(/<sheet\b[^>]*\bname="([^"]+)"/g))
          .map((m) => m[1]).filter((name) => name !== inputSheet);
        const firstDayPath = sheetPathMap.get(templateDaySheets[0]);
        const firstDayXml = firstDayPath ? await zip.file(firstDayPath).async('string') : '';
        const inputRef = inputSheet.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const buildDaySheetXml = (dayIdx) => firstDayXml
          // 입력 시트의 날짜 행 참조 6 → 6+일차
          .replace(new RegExp(`('${inputRef}'!\\$?[A-Z]{1,3}\\$?)6(?!\\d)`, 'g'), `$1${6 + dayIdx}`)
          // 복사본에 남은 1일차 계산값은 지운다 (열 때 다시 계산)
          .replace(/(<c\b[^>]*?)\s+t="(?:str|e|n|b)"([^>]*>(?:<f\b[^>]*>[^<]*<\/f>|<f\b[^>]*\/>))<v>[^<]*<\/v>/g, '$1$2')
          .replace(/(<c\b[^>]*>(?:<f\b[^>]*>[^<]*<\/f>|<f\b[^>]*\/>))<v>[^<]*<\/v>/g, '$1')
          .replace(/\s+tabSelected="1"/g, '')
          .replace(/\s+xr:uid="[^"]*"/g, '')
          // 양식의 깨진 참조 바로잡기: 날짜 시트 각 칸은 입력 시트의 같은 물질 행(F열 날짜와 같은 행)을 읽어야 함
          // (양식 C40이 E42를, C41이 #REF!를 보던 것)
          .replace(
            new RegExp(`(<c r="([B-K])\\d+"[^>]*><f>IF\\(\\$J\\$7='${inputRef}'!\\$?F(\\d+),'${inputRef}'!)(?:\\$?[A-Z]{1,3}\\$?\\d+|#REF!)(,"")`, 'g'),
            (full, head, col, srcRow, tail) => `${head}${DAY_SHEET_INPUT_COLUMNS[col]}${srcRow}${tail}`,
          );
        // 일차별 시트의 시료채취자 줄(58·59행): 직급 4칸·이름 5칸으로 어긋나 있고 이름 두 칸은 글자로 박혀 있었다
        // → 다섯 자리(D·F·H·J·K) 모두 입력 시트의 그 일차 직급·이름을 읽게 한다
        const withDayStaff = (xml, dayIdx) => {
          const src = (col, row) => `'${inputSheet}'!${col}${row}`;
          const slotUpdates = [];
          const rankRow = STAFF_ROWS[dayIdx]; const nameRow = rankRow === undefined ? undefined : rankRow + 1;
          const dayStaff = staffOfDay(dayIdx);
          // 입력 시트에 자리가 있는 1·2일차는 그 칸을 읽는 수식으로, 자리가 없는 3·4일차는 글자로 적는다
          const rankValue = (inCol, i) => (rankRow !== undefined ? { formula: `IF(${src(inCol, rankRow)}="","",${src(inCol, rankRow)})` } : (dayStaff[i]?.rank || ''));
          const nameValue = (inCol, i) => (rankRow !== undefined ? { formula: `IF(${src(inCol, nameRow)}="","",${src(inCol, nameRow)}&" (인)")` } : (dayStaff[i]?.name ? `${dayStaff[i].name} (인)` : ''));
          // 서명 자리(D~K열, 같은 너비 8칸)는 언제나 같은 너비로 나눈다:
          //  - 네 명 이하: 두 칸씩 묶은 네 자리 (D:E, F:G, H:I, J:K)
          //  - 다섯 명 이상: 한 칸씩 여덟 자리 (D ~ K)  ← 예전에는 다섯 명일 때 마지막 자리만 반으로 쪼개서 너비가 달랐다
          // (위의 표가 같은 너비 8칸이라 병합만으로는 정확히 다섯 등분이 되지 않는다)
          const wideSlots = dayStaff.length <= 4;
          const daySlots = wideSlots ? [['D', 'E'], ['F', 'G'], ['H', 'I'], ['J', 'K']] : ['D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'].map((col) => [col, col]);
          daySlots.forEach(([first, last], i) => {
            const inCol = STAFF_COLS[i]; // 입력 시트에서 i번째 사람의 칸
            slotUpdates.push({ ref: `${first}58`, value: rankValue(inCol, i), styleFrom: 'H58' });
            // 이름과 (인)을 한 칸에 적는다 (직급 칸과 같은 폭, 가운데에 '이름 (인)')
            slotUpdates.push({ ref: `${first}59`, value: nameValue(inCol, i), styleFrom: 'H59' });
            if (last !== first) {
              slotUpdates.push({ ref: `${last}58`, value: '', styleFrom: 'H58' });
              slotUpdates.push({ ref: `${last}59`, value: '', styleFrom: 'H59' });
            }
          });
          // 알데히드 이름은 입력 시트의 물질명(한 종만 의뢰하면 그 종의 이름)을 따라간다. 일차별 시트의 물질 줄 = 입력 시트 줄 - 1
          SAMPLING_LOG_SUBSTANCES.filter((sub) => Array.isArray(sub.options)).forEach((sub) => slotUpdates.push({ ref: `A${sub.row - 1}`, value: { formula: src('B', sub.row) } }));
          const pairMerges = (row) => ['D', 'F', 'H', 'J'].map((col) => `${col}${row}:${String.fromCharCode(col.charCodeAt(0) + 1)}${row}`);
          return patchWorksheetXml(xml, slotUpdates, wideSlots
            ? { removeMerges: [...pairMerges(58), ...pairMerges(59)], addMerges: [...pairMerges(58), ...pairMerges(59)] }
            : { removeMerges: [...pairMerges(58), ...pairMerges(59)] });
        };
        const dayInUse = (dayIdx) => Boolean(log.days[dayIdx]?.date)
          || SAMPLING_LOG_SUBSTANCES.some((sub) => {
            const row = log.rows[String(sub.row)];
            return row && row.requested && Number(row.dayIndex) === dayIdx;
          });
        if (firstDayXml) {
          // 1·2일차: 기존 시트 파일도 1일차 기반으로 다시 만든다 (양식의 깨진 참조 수정 포함)
          zip.file(firstDayPath, withDayStaff(buildDaySheetXml(0), 0));
          const secondDayPath = sheetPathMap.get(templateDaySheets[1]);
          if (secondDayPath) zip.file(secondDayPath, withDayStaff(buildDaySheetXml(1), 1));
          let relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
          const ctFile = zip.file('[Content_Types].xml');
          let ctXml = ctFile ? await ctFile.async('string') : '';
          const firstDayRelsPath = firstDayPath.replace(/worksheets\/([^/]+)$/, 'worksheets/_rels/$1.rels');
          const firstDayRels = zip.file(firstDayRelsPath) ? await zip.file(firstDayRelsPath).async('string') : null;
          for (let dayIdx = templateDaySheets.length; dayIdx < log.days.length; dayIdx += 1) {
            if (!dayInUse(dayIdx)) continue;
            const existingFiles = Object.keys(zip.files).filter((f) => /^xl\/worksheets\/sheet\d+\.xml$/.test(f));
            const nextNum = Math.max(0, ...existingFiles.map((f) => parseInt(f.match(/(\d+)\.xml$/)[1], 10))) + 1;
            const partPath = `xl/worksheets/sheet${nextNum}.xml`;
            zip.file(partPath, withDayStaff(buildDaySheetXml(dayIdx), dayIdx));
            if (firstDayRels) zip.file(`xl/worksheets/_rels/sheet${nextNum}.xml.rels`, firstDayRels);
            const relIds = Array.from(relsXml.matchAll(/Id="rId(\d+)"/g)).map((m) => parseInt(m[1], 10));
            const relId = `rId${Math.max(0, ...relIds) + 1}`;
            relsXml = relsXml.replace('</Relationships>', `<Relationship Id="${relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${nextNum}.xml"/></Relationships>`);
            if (ctXml) ctXml = ctXml.replace('</Types>', `<Override PartName="/${partPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
            const sheetIds = Array.from(workbookXml.matchAll(/<sheet\b[^>]*\bsheetId="(\d+)"/g)).map((m) => parseInt(m[1], 10));
            const position = Array.from(workbookXml.matchAll(/<sheet\b/g)).length;
            const tempName = `${dayIdx + 1}일차`;
            workbookXml = workbookXml.replace('</sheets>', `<sheet name="${tempName}" sheetId="${Math.max(0, ...sheetIds) + 1}" r:id="${relId}"/></sheets>`);
            const printArea = `<definedName name="_xlnm.Print_Area" localSheetId="${position}">'${tempName}'!$A$2:$K$60</definedName>`;
            workbookXml = workbookXml.includes('</definedNames>')
              // 인쇄 범위 글에 '$'가 들어 있어 함수로 넘긴다 (문자열이면 '$' 기호가 특수하게 해석될 수 있다)
              ? workbookXml.replace('</definedNames>', () => `${printArea}</definedNames>`)
              : workbookXml.replace('</sheets>', () => `</sheets><definedNames>${printArea}</definedNames>`);
          }
          zip.file('xl/_rels/workbook.xml.rels', relsXml);
          if (ctFile) zip.file('[Content_Types].xml', ctXml);
        }
      }

      // 쓰지 않는 2일차 시트는 지운다 (양식에 들어 있던 예시 날짜 이름의 시트가 그대로 남지 않게)
      const templateDayNames = Array.from(workbookXml.matchAll(/<sheet\b[^>]*\bname="([^"]+)"/g)).map((m) => m[1]).filter((name) => name !== inputSheet);
      const isDayUsed = (dayIdx) => Boolean(log.days[dayIdx]?.date)
        || SAMPLING_LOG_SUBSTANCES.some((sub) => { const row = log.rows[String(sub.row)]; return row && row.requested && Number(row.dayIndex) === dayIdx; });
      // 시트 이름 → 일차 번호: 양식의 두 시트는 1·2일차, 새로 만든 시트는 "N일차"
      const dayIndexOfSheet = (name) => {
        const added = /^(\d+)일차$/.exec(name);
        if (added) return parseInt(added[1], 10) - 1;
        return templateDayNames.indexOf(name);
      };
      if (templateDayNames.length >= 2 && !isDayUsed(1)) {
        const unusedName = templateDayNames[1];
        const sheetTags = Array.from(workbookXml.matchAll(/<sheet\b[^>]*\/>/g)).map((m) => m[0]);
        const position = sheetTags.findIndex((tag) => tag.includes(`name="${unusedName}"`));
        const relId = position >= 0 ? (/r:id="([^"]+)"/.exec(sheetTags[position]) || [])[1] : '';
        if (position >= 0 && relId) {
          workbookXml = workbookXml.replace(sheetTags[position], '');
          // 그 시트의 인쇄 영역 등 이름 정의를 지우고, 뒤 시트들의 번호를 하나씩 당긴다
          workbookXml = workbookXml.replace(/<definedName\b[^>]*\blocalSheetId="(\d+)"[^>]*>[^<]*<\/definedName>/g, (full, idText) => {
            const id = parseInt(idText, 10);
            if (id === position) return '';
            return id > position ? full.replace(`localSheetId="${id}"`, `localSheetId="${id - 1}"`) : full;
          });
          workbookXml = workbookXml.replace(/(<workbookView\b[^>]*\bactiveTab=")(\d+)(")/, (full, head, tab, tail) => `${head}${parseInt(tab, 10) >= position ? 0 : tab}${tail}`);
          let relsNow = await zip.file('xl/_rels/workbook.xml.rels').async('string');
          const relTag = new RegExp(`<Relationship\\b[^>]*\\bId="${relId}"[^>]*/>`).exec(relsNow);
          const target = relTag ? (/Target="([^"]+)"/.exec(relTag[0]) || [])[1] : '';
          if (relTag) relsNow = relsNow.replace(relTag[0], '');
          zip.file('xl/_rels/workbook.xml.rels', relsNow);
          if (target) {
            const partPath = `xl/${target.replace(/^\//, '').replace(/^xl\//, '')}`;
            zip.remove(partPath);
            zip.remove(partPath.replace(/worksheets\/([^/]+)$/, 'worksheets/_rels/$1.rels'));
            const ctNow = zip.file('[Content_Types].xml');
            if (ctNow) zip.file('[Content_Types].xml', (await ctNow.async('string')).replace(new RegExp(`<Override\\b[^>]*PartName="/${partPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`), ''));
          }
        }
      }

      // 날짜별 시트 이름을 실제 채취일(yyyymmdd)로 변경 (인쇄 영역 이름도 함께)
      const sheetNames = Array.from(workbookXml.matchAll(/<sheet\b[^>]*\bname="([^"]+)"/g)).map((m) => m[1]);
      const dayNames = log.days.map((day) => {
        const dt = day.date ? new Date(day.date) : null;
        return dt && !Number.isNaN(dt.getTime())
          ? `${dt.getFullYear()}${String(dt.getMonth() + 1).padStart(2, '0')}${String(dt.getDate()).padStart(2, '0')}`
          : '';
      });
      const used = new Set(sheetNames);
      sheetNames.filter((name) => name !== inputSheet).forEach((oldName) => {
        // 순서가 아니라 그 시트가 맡은 일차의 날짜로 이름을 붙인다 (중간 일차를 건너뛴 경우에도 맞게)
        const nextName = dayNames[dayIndexOfSheet(oldName)];
        if (!nextName || nextName === oldName || used.has(nextName)) return;
        used.add(nextName);
        workbookXml = workbookXml
          .split(`name="${oldName}"`).join(`name="${nextName}"`)
          .split(`'${oldName}'!`).join(`'${nextName}'!`);
      });
      if (/<calcPr\b[^>]*\/>/.test(workbookXml)) {
        workbookXml = workbookXml.replace(/<calcPr\b([^>]*?)(\s*fullCalcOnLoad="[^"]*")?([^>]*)\/>/, '<calcPr$1$3 fullCalcOnLoad="1"/>');
      } else {
        workbookXml = workbookXml.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
      }
      zip.file('xl/workbook.xml', workbookXml);
      await removeCalcChainFromZip(zip);

      // 계산식 결과를 파일에 미리 채워 둔다: 휴대폰 미리보기·엑셀 보호된 보기처럼 다시 계산하지 않는 화면에서도
      // 밀도·수분량 등 계산값이 바로 보이게 (엑셀은 열 때 다시 계산한다).
      // 서식 정리가 계산값(숫자인지 글자인지)을 보고 서식을 정하므로 먼저 계산한다
      try { await recalcWorkbookCaches(zip); } catch (error) { console.error('계산값 채우기 실패:', error); }
      // 서식 정리: 날짜별 시트는 한 장에, 입력 시트의 기상 숫자는 가운데, 샘플러 Yd 자릿수 통일, 물질 행 높이 통일
      try {
        await tidyWorkbook(zip, {
          onePageSheets: 'all',
          // 숫자 열은 자릿수를 하나로: 가스미터·채취유량 소수 둘째, 온도·게이지압(mmH2O) 소수 첫째, 압력(mmHg) 소수 둘째
          // 테두리는 양식에 그어 둔 그대로 둔다 (borders: false). 표 테두리 정리는 맞닿은 표를 한 덩어리로 보아서,
          // 본표와 오른쪽 표(시설약자·사용 샘플러·공정시험기준)가 붙어 있는 이 양식에서는 굵은 선
          // (사용 샘플러 칸 아래, 본표 오른쪽 가장자리, 가스·중금속 묶음 사이, 머리줄 위)을 가는 선으로 바꿔 버렸다
          rules: (name) => (name === inputSheet
            ? {
                borders: false,
                rowHeights: { ...rowsAt(13, 58, 17.25), ...Object.fromEntries([...longNameRows].map(([r, lines]) => [r, lines * 14 + 6])) },
                wrap: [...longNameRows.keys()].map((r) => `B${r}`),
                // 시료번호는 길어서 칸에 다 보이게 글자를 줄인다
                fontSizes: [{ range: 'D13:D58', sz: 9 }],
                numberFormats: [
                  { range: 'Q6:Q10', code: '0.0000' }, { range: 'T6:T10', code: '0.0000' },
                  // 입자 샘플러 줄의 채취유량은 첫째 자리로 맺으므로 표시도 첫째 자리 (가스미터 0.1 L까지 읽음).
                  // 먼저 적은 범위가 이기므로 넓은 범위(I13:K58)보다 앞에 둔다
                  ...SAMPLING_LOG_SUBSTANCES.filter((sub) => sub.kind === 'particle').map((sub) => ({ range: `K${sub.row}`, code: '0.0' })),
                  { range: 'I13:K58', code: '0.00' }, { range: 'L13:M58', code: '0.0' }, { range: 'N13:N58', code: '0.00' },
                ],
                center: ['E6:M9'],
              }
            : {
                borders: false,
                // 일차별 시트의 채취유량(H): 입자 샘플러 줄(입력 시트보다 한 줄 위)은 첫째 자리. 넓은 범위보다 앞에 둔다
                numberFormats: [...SAMPLING_LOG_SUBSTANCES.filter((sub) => sub.kind === 'particle').map((sub) => ({ range: `H${sub.row - 1}`, code: '0.0' })),
                  { range: 'F12:H57', code: '0.00' }, { range: 'I12:J57', code: '0.0' }, { range: 'K12:K57', code: '0.00' }],
              }),
        });
      } catch (error) { console.error('서식 정리 실패:', error); }
      // 시료채취자 칸의 테두리: 입력 시트 B59:N62, 일차별 시트 A58:K59 (가는 선 + 굵은 둘레)
      try {
        const relsNow = await zip.file('xl/_rels/workbook.xml.rels').async('string');
        const staffBoxes = Array.from(workbookXml.matchAll(/<sheet\b[^>]*\bname="([^"]+)"[^>]*\br:id="([^"]+)"/g)).map((m) => {
          const target = (new RegExp(`Id="${m[2]}"[^>]*Target="([^"]+)"`).exec(relsNow) || new RegExp(`Target="([^"]+)"[^>]*Id="${m[2]}"`).exec(relsNow) || [])[1];
          return target ? { path: `xl/${target.replace(/^\/?xl\//, '')}`, range: m[1] === inputSheet ? 'B59:N62' : 'A58:K59' } : null;
        }).filter(Boolean);
        await boxSheetRanges(zip, staffBoxes);
        // 병합을 푼 의뢰 칸(암모니아·비소·알데히드)은 줄 사이에 선이 없다 → 가는 선으로 칸을 나눈다
        const inputBox = staffBoxes.find((box) => box.range === 'B59:N62');
        if (inputBox) await boxSheetRanges(zip, SAMPLING_LOG_UNMERGE_ON_EXPORT.map((range) => ({ path: inputBox.path, range })), { outer: 'thin' });
      } catch (error) { console.error('시료채취자 테두리 정리 실패:', error); }
      await dotDateFormats(zip); // 모든 날짜 칸을 "26. 10. 21." 꼴로
      const output = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
      const blob = new Blob([output], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      const firstDay = log.days.find((day) => day.date)?.date || new Date().toISOString().slice(0, 10);
      const exportNames = buildExportNames({ date: firstDay, title: '통합시료채취기록부', company: log.company, location: log.stackName, ext: 'xlsx', folderDate: getMeasurementStartDate(log.company, log.stackName, firstDay, log) });
      try { if (window.stackpilotDesktop?.noteDownloadFolder) window.stackpilotDesktop.noteDownloadFolder(exportNames.folder); } catch (error) { console.error(error); }
      link.setAttribute('download', exportNames.file);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
      spToast('엑셀 파일을 만들었습니다');
      spButtonDone();
    } catch (error) {
      console.error(error);
      alert(`통합시료채취기록부 엑셀 저장 중 오류가 발생했습니다. 템플릿 파일 또는 입력값을 확인해주세요.\n\n(오류 내용: ${String(error?.message || error).slice(0, 300)})`);
    }
  };

  if (import.meta.env.VITE_E2E === '1' && typeof window !== 'undefined') {
    window.__stackpilotExportForTest = exportToTemplateExcel;
    window.__stackpilotExportOpenForTest = exportOpenRecordExcel;
    window.__stackpilotExportOpenSamplingLogForTest = exportOpenSamplingLogExcel;
    window.__stackpilotBuildReportForTest = () => buildReportSnapshot(selectedSheet || 'dust');
    // 시험용: 저장본을 화면에 불러온다 (화면 계산값과 엑셀 수식 결과를 비교하는 검사에서 쓴다)
    // 시험용: 화면이 계산하는 값을 한꺼번에 내준다 (엑셀 수식 결과와 항목별로 대조한다)
    window.__stackpilotDerivedForTest = () => {
      const num = (v) => { const x = typeof v === 'number' ? v : parseFloat(v); return Number.isFinite(x) ? x : null; };
      const gas = getGasComposition(); const flows = calcGasFlowRates(); const conc = calcDustConcentrations();
      const sp = getSamplingPoints();
      const rows = formData.gasMeters.map((_, idx) => ({ velocity: num(getRowGasVelocityRaw(idx)), isokinetic: num(calcRowIsokineticRate(idx)), moisture: num(getRowMoistureCaptureRaw(idx)) }));
      return {
        gas: { o2: num(gas.o2), co2: num(gas.co2), co: num(gas.co), n2: num(gas.n2), Md: num(gas.Md), Ms: num(gas.Ms), Xw: num(gas.Xw), r0: num(gas.r0) },
        area: num(calcStackArea(formData)), diameter: num(formData.stackDiameter),
        points: sp ? { rect: Boolean(sp.rect), perRadius: sp.perRadius, lines: sp.lines || null, total: sp.total ?? null, reduced: sp.reduced ?? null, isCenterOnly: Boolean(sp.isCenterOnly), near: (sp.nearInsertion || []).map(num), far: (sp.farInsertion || []).map(num), wall: (sp.wallDistances || []).map(num), ports: (sp.portPositions || []).map(num) } : null,
        traverse: { avgDp: num(getRawAvgDp()), avgTs: num(getRawAvgTs()), stackPressure: num(getRawStackPressure()), velocity: num(getRawGasVelocity()), density: num(getRawCorrectedDensityFromAvgTs(getRawAvgTs())) },
        meter: { volumeL: num(getRawGasMeterVolDiff()), avgTm: num(getRawAvgTm()), avgTs: num(getRawAvgSamplingTs()), avgOrifice: num(getRawAvgOrifice()), minutes: num(getSamplingMinutes()), velocity: num(getRawGasVelocityFromMeterRows()), stackPressure: num(getRawSamplingStackPressure()), density: num(getRawAvgCorrectedDensityFromMeterRows()), vmStdL: num(getRawVmStd()) },
        moisture: { pre: num(calcMoisture()), post: num(calcPostMoisture()), water: num(getRawTotalMoistureWeight()) },
        isokinetic: num(calcIsokineticRate(true)), flowWet: num(flows.wetRaw), flowDry: num(flows.dryRaw),
        o2Factor: num(calcO2CorrectionFactor()), dustWeight: num(getRawDustWeightDiff()), concActual: num(conc.actualC), concCorrected: num(conc.correctedC),
        pitotFactor: num(formData.pitotFactor), kFactor: num(formData.kFactor), nozzleDiameter: num(formData.nozzleDiameter), rows,
        // 전체 대조용: 엑셀의 계산 칸마다 짝이 되는 화면 계산값 (반올림 전 값)
        full: (() => {
          const avg = (list) => { const v = list.map((x) => parseFloat(x)).filter(Number.isFinite); return v.length ? v.reduce((x, y) => x + y, 0) / v.length : null; };
          const Pa = parseFloat(formData.atmPressure);
          const preAbs = getRawStackPressure();
          const tsPre = getRawAvgTs(); const dpPre = getRawAvgDp(); const vsPre = getRawGasVelocity();
          const tmPre = getTraverseMeterTempAvg();
          const cp = parseFloat(formData.pitotFactor) || 0.84; const yd = parseFloat(formData.gasMeterFactor) || 1.0; const dHAt = parseFloat(formData.deltaHAt);
          const psRatio = preAbs / Pa;
          const nozzles = getConfiguredNozzles().map((n) => {
            const d = parseFloat(n.d);
            const k = orificeKfConstant(methodRev) * Math.pow(d, 4) * dHAt * Math.pow(cp, 2) * Math.pow(1 - gas.Xw / 100, 2) * (gas.Md / gas.Ms) * ((tmPre + 273) / (tsPre + 273)) * psRatio;
            const an = Math.PI * Math.pow(d / 2000, 2);
            const qbase = vsPre * an * 60000 * (1 - gas.Xw / 100) * (273 / (tsPre + 273)) * (preAbs / 760);
            const qm = qbase * ((tmPre + 273) / 273) * (760 / (Pa + (k * dpPre) / 13.6));
            const qsl = qbase * yd;
            return { num: num(n.num), d: num(d), k: num(k), dH: num(k * dpPre), qm: num(qm), qsl: num(qsl), time: num(Math.ceil((parseFloat(formData.targetVolume) || getDefaultTargetVolume(selectedSheet)) / qsl)) };
          });
          const sampling = formData.gasMeters.map((row, idx) => ({ row, idx })).filter(({ row, idx }) => isActiveMeterRow(row, idx) && idx > 0);
          const post = getRawPostMoistureFactors();
          const pre = formData.preImpinger || {};
          return {
            pre: { avgTp: num(getRawAvgTp()), avgSp: num(getRawAvgSp()), avgDp: num(dpPre), avgTs: num(tsPre), absPressure: num(preAbs), density: num(gas.r0 * (273 / (273 + tsPre)) * (preAbs / 760)), velocity: num(vsPre), tm: num(tmPre) },
            nozzles,
            methodRev,
            nozzleEq3: methodRev === '1e' ? null : num(calcEq3NozzleDiameter({ targetSL: parseFloat(formData.targetVolume) || getDefaultTargetVolume(selectedSheet), minutes: parseFloat(tableTotalMinutes) > 0 ? parseFloat(tableTotalMinutes) : (parseFloat(formData.planSamplingTime) > 0 ? parseFloat(formData.planSamplingTime) : DEFAULT_MEASURE_TOTAL_MINUTES), tm: tmPre, pa: Pa, dHAt, cp, xw: gas.Xw, mw: gas.Ms, ts: tsPre, pg: preAbs, dp: dpPre })),
            meterAvg: {
              minutes: num(getSamplingMinutes()), vacuum: avg(sampling.map(({ row }) => row.vacuum)), ts: avg(sampling.map(({ row }) => row.stackTemp)), dp: avg(sampling.map(({ row }) => row.dp)),
              orifice: num(getRawAvgOrifice()), volumeM3: num((getRawGasMeterVolDiff() / 1000) * yd), tm: num(getRawAvgTm()), impingerTemp: avg(sampling.map(({ row }) => row.impingerTemp)),
              spAbs: num(getRawSamplingStackPressure()), vmStdM3: num(getRawVmStd() / 1000),
            },
            rowOrifice: formData.gasMeters.map((row) => num(getRawOrificePressureFromRow(row))),
            moisture: {
              method: formData.moistureMethod, pre: num(getRawPreMoisture()), post: num(getRawPostMoisture()), water: num(getRawTotalMoistureWeight()),
              postVmStdL: post ? num(post.vmStdL) : null, postDeltaVmL: post ? num(post.deltaVmL) : null,
              preWater: (pre.impingers || []).reduce((sum, imp) => { const x = parseFloat(imp?.initial), y = parseFloat(imp?.final); return Number.isFinite(x) && Number.isFinite(y) ? sum + (y - x) : sum; }, 0),
            },
            result: {
              xwReport: num(isFlowRecordSheet ? getRawPreMoisture() : getRawPostMoisture()),
              density: num(isFlowRecordSheet ? gas.r0 * (273 / (273 + tsPre)) * (preAbs / 760) : getRawAvgCorrectedDensityFromMeterRows()),
              velocity: num(isFlowRecordSheet ? vsPre : getRawGasVelocityFromMeterRows()),
              isokinetic: num(calcIsokineticRate(true)), isokineticRaw: num(calcIsokineticRateRaw(true)), qa: num(flows.dryRaw), qWet: num(flows.wetRaw), o2Factor: num(calcO2CorrectionFactor()),
              o2: num(gas.o2),
              ca: (() => { const v = getRawVmStd() / 1000, w = getRawDustWeightDiff(); return v > 0 && w > 0 ? w / v : null; })(),
              dc: (() => { const v = getRawVmStd() / 1000, w = getRawDustWeightDiff(), k = calcO2CorrectionFactor(); return v > 0 && w > 0 && Number.isFinite(k) ? (w / v) * k : null; })(),
              dustMg: num(getRawDustWeightDiff()),
            },
            // 화면에 적는 최종값(글자 그대로): 엑셀의 최종값 칸과 같아야 한다
            shown: {
              isokinetic: showIsokinetic(calcIsokineticRateRaw(true)), flowDry: flows.dry, flowWet: flows.wet,
              ca: conc.actualShown, dc: conc.correctedShown,
              moisturePre: roundFinal(getRawPreMoisture(), EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show),
              moisturePost: roundFinal(getRawPostMoisture(), EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show),
              rows: formData.gasMeters.map((_, idx) => showIsokinetic(calcRowIsokineticRate(idx))),
            },
          };
        })(),
      };
    };
    window.__stackpilotLoadForTest = (report) => setFormData(() => {
      const nextForm = { ...createInitialFormData() };
      Object.keys(nextForm).forEach((key) => { if (Object.prototype.hasOwnProperty.call(report, key)) nextForm[key] = report[key]; });
      nextForm.gasMeters = normalizeGasMeterRows(report.gasMeters, (report.points || nextForm.points).length);
      nextForm.impingers = normalizeImpingers(nextForm.impingers, getImpingerStageCount(selectedSheet || 'dust'));
      return nextForm;
    });
    window.__stackpilotExportSamplingLogForTest = exportSamplingLogExcel;
    window.__stackpilotSetSamplingLogForTest = (value) => setSamplingLogData(sanitizeSamplingLog(value));
    window.__stackpilotSamplingLogStatsForTest = () => getSamplingLogStats(sanitizeSamplingLog(samplingLogData));
  }

  // 화면의 '현재 내용 엑셀로 추출': 빠진 칸이 있으면 먼저 알려 주고, 그래도 뽑을지 묻는다
  const exportCurrentWithCheck = async () => {
    const missing = findMissingForExport(formData, selectedSheet || 'dust');
    if (missing.length) {
      const answer = await spChoice({ title: '비어 있는 칸이 있습니다', lines: missing, primary: '빈 칸 채우러 가기', secondary: '그대로 엑셀로 추출' });
      if (answer === 'primary') { spJumpToField(missing.firstKey); return; }
      if (answer !== 'secondary') return;
    }
    exportToTemplateExcel(null);
  };

  const handleExportSelectedTemplateExcel = async (checkedKeys = null) => {
    if (!activeUser || !isUserUnlocked) {
      alert('로그인 후 추출할 수 있습니다.');
      return;
    }
    // 첫 화면의 목록에서 부르면 그 목록에서 체크한 것을, 기록부 창에서 부르면 그 창의 목록에서 체크한 것을 추출한다
    const keys = Array.isArray(checkedKeys) ? checkedKeys : sheetCheckedReportKeysValid;
    if (keys.length === 0) {
      alert('템플릿으로 추출할 리포트를 먼저 선택해주세요.');
      return;
    }

    const selectedSet = new Set(keys);
    // 첫 화면의 목록은 모든 기록부의 저장본(profileCombinedReports)을 보여 준다 → 거기서 찾는다
    const targetReports = Array.isArray(checkedKeys)
      ? profileCombinedReports.filter((item) => selectedSet.has(getReportKey(item)))
      : savedData.filter((item) => selectedSet.has(buildReportKey(item.id, item.savedAt)));
    if (targetReports.length === 0) {
      alert('선택된 리포트를 찾지 못했습니다.');
      return;
    }

    // 설치형 프로그램: 여러 건이면 저장할 폴더를 한 번만 묻고, 파일마다 저장 창을 띄우지 않는다
    const desktop = typeof window !== 'undefined' ? window.stackpilotDesktop : null;
    const batch = Boolean(targetReports.length > 1 && desktop?.beginExportBatch);
    if (batch) {
      let dir = '';
      try { dir = await desktop.beginExportBatch(targetReports.length); } catch (error) { console.error(error); }
      if (!dir) return; // 폴더 고르기를 취소함
    }
    try {
      for (const report of targetReports) {
        // 선택된 리포트 내용을 기반으로 템플릿 파일을 순차 추출합니다.
        // 파일명은 각 리포트의 기록부명+측정일자로 생성됩니다.
        if (resolveReportSheetId(report) === 'samplinglog') await exportSamplingLogExcel(report);
        else await exportToTemplateExcel(report);
      }
    } finally {
      if (batch) { try { desktop.endExportBatch(); } catch (error) { console.error(error); } }
    }
  };

  // ── 피토계수 AI 자동 선정 (모든 계산 함수 정의 이후) ──
  // ① 기준계수 0.84로 유속을 가계산 → ② 피토관의 유속별 Cp 표에서 그 유속이 속한 구간(행의 유속 = 구간 상한)의 Cp를 선정
  // → ③ 선정한 Cp로 유속을 다시 계산하고, Cp가 더 이상 바뀌지 않을 때까지 반복(수렴)
  // 유속 출처: 기록표(적산유량 행)에 동압이 있으면 기록표, 없으면 예비조사(4번 섹션)
  const buildPitotAutoSelection = () => {
    if (!isPitotCpAutoApplied || !activePitotPreset) return null;
    // 유량측정기록부에는 시료 채취 기록표가 없다 → 측정점(예비조사) 유속만 본다
    const meterV = isFlowRecordSheet ? NaN : getRawGasVelocityFromMeterRows(PITOT_BASE_CP);
    const useMeter = Number.isFinite(meterV) && meterV > 0;
    const baseVelocity = useMeter ? meterV : getRawGasVelocity(PITOT_BASE_CP);
    const source = useMeter ? '기록표' : '예비조사';
    if (!Number.isFinite(baseVelocity) || baseVelocity <= 0) return { ready: false, source, steps: [] };
    const kFactor = baseVelocity / PITOT_BASE_CP; // 유속 = Cp × K (K는 동압·밀도만의 함수)
    const steps = [{ cp: PITOT_BASE_CP, velocity: baseVelocity, note: '기준계수 가계산' }];
    let cp = resolvePitotCpByVelocity(activePitotPreset, baseVelocity);
    let velocity = baseVelocity;
    let converged = false;
    // 공정시험기준: 기준계수 0.84로 유속을 가계산하고, 그 유속에 해당하는 피토계수를 적용해 유속을 다시 계산한다 (엑셀 노즐산정 E10 → C9 → C10과 같은 순서, 한 번만)
    steps.push({ cp, velocity: cp * kFactor, note: '표에서 선정한' });
    converged = true;
    velocity = cp * kFactor;
    const rows = activePitotVelocityRows;
    const minV = 0;
    const maxV = rows[rows.length - 1].v;
    const inRange = velocity <= maxV;
    const coversVelocity = (preset) => {
      const presetRows = getPitotVelocityRows(preset);
      return presetRows.length > 0 && velocity <= presetRows[presetRows.length - 1].v;
    };
    const alternative = inRange
      ? null
      // 다른 피토관을 권할 때도 이 기록부 용도의 피토관 중에서만
      : (sheetPitotPresets.find((preset) => preset.id !== activePitotPreset.id && coversVelocity(preset)) || null);
    return { ready: true, source, steps, finalCp: cp, finalVelocity: velocity, converged, inRange, minV, maxV, alternative };
  };
  const pitotAutoSelection = buildPitotAutoSelection();
  const appliedPitotVelocity = pitotAutoSelection?.ready ? pitotAutoSelection.finalVelocity : NaN;
  const appliedPitotVelocitySource = pitotAutoSelection?.source || '예비조사';
  const autoSelectedPitotCp = pitotAutoSelection?.ready
    ? pitotAutoSelection.finalCp
    : (isPitotCpAutoApplied ? resolvePitotCpByVelocity(activePitotPreset, NaN) : NaN);
  useEffect(() => {
    if (!isPitotCpAutoApplied || !Number.isFinite(autoSelectedPitotCp)) return;
    const current = parseFloat(formData.pitotFactor);
    if (Number.isFinite(current) && Math.abs(current - autoSelectedPitotCp) < 0.00005) return;
    setFormData(prev => ({ ...prev, pitotFactor: formatPitotCp(autoSelectedPitotCp) }));
  }, [isPitotCpAutoApplied, autoSelectedPitotCp, formData.pitotFactor]);

  const appGasComp = getGasComposition();
  const o2 = appGasComp.o2, co2 = appGasComp.co2, co = appGasComp.co, sox = appGasComp.sox, nox = appGasComp.nox, n2 = appGasComp.n2, Md = appGasComp.Md, Ms = appGasComp.Ms, r0 = appGasComp.r0;
  
  const currentTs = getRawAvgTs();
  const currentPs = getRawStackPressure();
  const r = (!isNaN(r0) && !isNaN(currentTs) && !isNaN(currentPs)) ? r0 * (273 / (273 + currentTs)) * (currentPs / 760) : NaN;
  const samplingPointsData = getSamplingPoints();
  // 4번 섹션 측정점 행 수를 굴뚝 내경으로 정해진 측정점 수(반경당 1~5점)에 맞춤
  const samplingPointCount = samplingPointsData && samplingPointsData.perRadius ? plannedPointCount(samplingPointsData) : 0;
  useEffect(() => {
    if (!samplingPointCount) return;
    setFormData(prev => {
      // 적어 둔 값이 있는 지점은 지우지 않는다
      const keep = Math.max(samplingPointCount, filledPointCount(prev.points));
      if (prev.points.length === keep) return prev;
      const nextPoints = Array.from({ length: keep }, (_, i) => ({
        ...(prev.points[i] || { tp: '', sp: '', dp: '', ts: '' }),
        id: i + 1,
      }));
      return { ...prev, points: nextPoints };
    });
  }, [samplingPointCount]);
  // 기록표에 아직 입력한 값이 없으면 측정점 수·채취시간에 맞춰 표를 자동으로 만들어 둔다
  const meterTableHasEntries = formData.gasMeters.some((row, idx) => (
    [row?.dp, row?.sp, row?.pressure, row?.volume, row?.stackTemp, row?.tmIn, row?.tmOut, row?.vacuum, row?.impingerTemp]
      .some((v) => String(v ?? '').trim() !== '') && (idx > 0 || String(row?.volume ?? '').trim() !== '')
  ));
  const autoTablePlanKey = samplingPointCount
    ? `${samplingPointCount}|${tableTotalMinutes}|${formData.planSamplingTime}`
    : '';
  useEffect(() => {
    if (!autoTablePlanKey || meterTableHasEntries) return;
    applySamplingPointsToTable({ silent: true });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [autoTablePlanKey]);
  const configuredNozzles = getConfiguredNozzles();
  const gasFlowRates = calcGasFlowRates();
  
  const getExpectedValues = () => {
    const d = parseFloat(formData.nozzleDiameter), k = parseFloat(formData.kFactor), dp = getRawAvgDp(), Vs = getRawGasVelocity();

    let dH = '-', L = '-', SL = '-', Sm3 = '-', reqTime = '-';
    if (!isNaN(k) && !isNaN(dp)) dH = calcExpectedOrificeDH(k, dp);

    const Ts = getRawAvgTs(), Ps = getRawStackPressure(), Pm = parseFloat(formData.atmPressure);
    const Tm = getTraverseMeterTempAvg();

    const gasComp = getGasComposition();
    const Xw = gasComp.Xw;
    const Yd = parseFloat(formData.gasMeterFactor) || 1.0;
    const targetVol = parseFloat(formData.targetVolume) || getDefaultTargetVolume(selectedSheet);

    if (!isNaN(d) && !isNaN(Vs) && Vs > 0 && !isNaN(Ts) && !isNaN(Tm) && !isNaN(Ps) && Pm > 0 && !isNaN(Xw)) {
        const An = Math.PI * Math.pow(d / 2000, 2);
        // (SL) 표준상태 건조 유량 = 노즐 단면적 × 유속 × (1 − 수분) × 273/(273+Ts) × 굴뚝 절대압/760
        // (L)  가스미터가 가리킬 유량 = (SL) × (273+Tm)/273 × 760/(대기압 + ΔH/13.6) ÷ Yd
        const dhRaw = !isNaN(k) && !isNaN(dp) ? k * dp : 0;
        // (L): 가스미터 지시값으로 본 양이라 Yd로 나누지 않는다. Yd는 표준 채취량 (SL)에만 한 번 곱한다 (회사 양식과 같다)
        const Q_base = Vs * An * 60 * 1000 * (1 - Xw / 100) * (273 / (273 + Ts)) * (Ps / 760);
        const Q_m = Q_base * ((273 + Tm) / 273) * (760 / (Pm + dhRaw / 13.6));
        const Q_sl = Q_base * Yd;
        
        const calcTime = Math.ceil(targetVol / Q_sl);
        if (isFinite(calcTime) && calcTime > 0) {
            reqTime = calcTime;
            const Vm_val = Q_m * reqTime;
            L = Vm_val.toFixed(2);
            const Vsl_val = Q_sl * reqTime;
            SL = Vsl_val.toFixed(2);
            Sm3 = (Vsl_val / 1000).toFixed(3);
        }
    }
    return { dH, L, SL, Sm3, reqTime };
  };

  const getMeterTableAverages = () => {
    const activeRowsWithIndex = formData.gasMeters
      .map((row, idx) => ({ row, idx }))
      .filter(({ row, idx }) => isActiveMeterRow(row, idx));
    const samplingRowsWithIndex = activeRowsWithIndex.filter(({ idx }) => idx > 0);

    const avgOf = (values) => {
      const valid = values.filter((v) => Number.isFinite(v));
      if (valid.length === 0) return NaN;
      return valid.reduce((acc, cur) => acc + cur, 0) / valid.length;
    };

    const fmt = (value, digits) => (Number.isFinite(value) ? roundFixed(value, digits) : '-');

    // 엑셀 평균 행(C·D·E·F·H·K·P 28행)과 같이 시작행(0분)은 빼고 평균
    const avgRows = isFlowRecordSheet ? activeRowsWithIndex : samplingRowsWithIndex;
    const tsAvg = avgOf(avgRows.map(({ row }) => parseFloat(row.stackTemp)));
    const dpAvg = avgOf(avgRows.map(({ row }) => parseFloat(row.dp)));
    const spAvg = avgOf(avgRows.map(({ row }) => parseFloat(row.sp)));
    const pressureAvg = avgOf(avgRows.map(({ row }) => getRawOrificePressureFromRow(row)));
    const tmInAvg = avgOf(avgRows.map(({ row }) => parseFloat(row.tmIn)));
    const tmOutAvg = avgOf(avgRows.map(({ row }) => parseFloat(row.tmOut)));
    const vacuumAvg = avgOf(avgRows.map(({ row }) => parseFloat(row.vacuum)));
    const impingerTempAvg = avgOf(avgRows.map(({ row }) => parseFloat(row.impingerTemp)));
    const velocityAvg = avgOf(samplingRowsWithIndex.map(({ idx }) => getRowGasVelocityRaw(idx)));
    const densityAvg = avgOf(samplingRowsWithIndex.map(({ idx }) => getRowCorrectedGasDensityRaw(idx)));
    const lastSamplingIdx = samplingRowsWithIndex.length > 0
      ? samplingRowsWithIndex[samplingRowsWithIndex.length - 1].idx
      : -1;
    const totalTime = getSamplingMinutes();
    const totalVolume = getRawGasMeterVolDiff();
    const finalMoisture = lastSamplingIdx > 0 ? getRowMoistureCaptureRaw(lastSamplingIdx) : NaN;
    const finalRate = lastSamplingIdx > 0 ? parseFloat(calcRowIsokineticRate(lastSamplingIdx)) : NaN;

    const tmPair = (Number.isFinite(tmInAvg) || Number.isFinite(tmOutAvg))
      ? `${fmt(tmInAvg, 1)} / ${fmt(tmOutAvg, 1)}`
      : '-';

    return {
      time: fmt(totalTime, 1),
      stackTemp: fmt(tsAvg, 1),
      dp: fmt(dpAvg, 1),
      sp: fmt(spAvg, 2),
      pressure: fmt(pressureAvg, 2),
      volume: fmt(totalVolume, 2),
      tmPair,
      vacuum: fmt(vacuumAvg, 1),
      impingerTemp: fmt(impingerTempAvg, 1),
      velocity: fmt(velocityAvg, 2),
      density: fmt(densityAvg, 2),
      moisture: fmt(finalMoisture, 2),
      rate: showIsokinetic(finalRate), // 최종값: 둘째 자리까지 구해 버리고 첫째 자리 4사5입 (기록지 L열과 같은 값)
    };
  };

  const expData = getExpectedValues();
  const meterTableAverages = getMeterTableAverages();
  const activeSheet = SHEET_MENU.find(item => item.id === selectedSheet);
  const activeTheme = SHEET_THEMES[selectedSheet] || SHEET_THEMES.dust;
  const isDustSheet = selectedSheet === 'dust';
  const isFlowSheet = selectedSheet === 'flow';
  const impingerStageCount = getImpingerStageCount(selectedSheet || 'dust');
  const visibleImpingers = normalizeImpingers(formData.impingers, impingerStageCount);
  const resolvedSkyMode = skyPreviewMode === 'auto' ? skyPhase : skyPreviewMode;
  const skySeason = skySeasonMode === 'auto' ? getSeasonByDate() : skySeasonMode;
  const skyTheme = getSceneTheme(skyThemeId, resolvedSkyMode);
  const isNightSky = Boolean(skyTheme.stars);
  const isMorningSky = skyTheme.orb === 'bigsun';
  const skyOrbClass = skyTheme.orb === 'moon' ? 'skyline-moon' : (skyTheme.orb === 'sun' ? 'skyline-sun' : '');
  const skyOrbStyle = { background: skyTheme.orbColor };
  const skyBgStyle = { background: `linear-gradient(to bottom, ${skyTheme.sky[0]}, ${skyTheme.sky[1]})` };
  const sceneCloudColor = skyTheme.cloud[0];
  const sceneCloudShade = skyTheme.cloud[1];
  const sceneClouds = isMobileViewport ? SKYLINE_CLOUDS.slice(0, 2) : SKYLINE_CLOUDS.slice(0, 4);
  // 하늘 장식: 구름, (밤) 달무리·별똥별 — 메뉴와 기록부 화면이 공용으로 사용
  const renderSkyDecor = (scope, cloudCount = sceneClouds.length) => (
    <>
      <div className="skyline-grain" style={{ '--grain-opacity': skyTheme.grain }} />
      {isMorningSky && <div className={scope === 'menu' ? 'skyline-sunrise-mountain' : 'skyline-sunrise-mountain-sheet'} style={skyOrbStyle} />}
      {scope === 'menu' && skySeason === 'autumn' && (
        <div className="skyline-geese">
          {SCENE_GEESE.map((goose, i) => (
            <div key={`goose-${i}`} className="skyline-crane" style={{ left: goose.left, top: goose.top, width: '15%', '--crane-delay': `${goose.delay}s` }}>
              {renderSceneGoose(skyTheme.pal)}
            </div>
          ))}
        </div>
      )}
      {scope === 'menu' && skySeason === 'winter' && (
        <div className="skyline-cranes">
          {SCENE_CRANES.map((crane, i) => (
            <div key={`crane-${i}`} className="skyline-crane" style={{ left: crane.left, top: crane.top, width: crane.width, '--crane-delay': `${crane.delay}s` }}>
              {renderSceneCrane(skyTheme.pal)}
            </div>
          ))}
        </div>
      )}
      {sceneClouds.slice(0, cloudCount).map((cloud) => (
        <div
          key={`${scope}-${cloud.id}`}
          className="skyline-cloud"
          style={{
            top: cloud.top,
            opacity: cloud.opacity,
            '--cloud-scale': cloud.scale,
            '--cloud-duration': `${cloud.duration}s`,
            '--cloud-delay': `${cloud.delay}s`,
          }}
        >
          <svg viewBox="0 0 200 56" aria-hidden="true">
            <path d="M14,50 C1,50 2,36 16,35 C15,22 36,15 50,24 C56,7 86,3 100,18 C112,7 139,10 142,26 C158,19 177,28 172,38 C189,36 199,50 184,50 Z" fill={sceneCloudColor} />
            <path d="M44,50 C66,43 92,47 120,42 C148,37 170,43 190,46 C191,48 188,50 184,50 Z" fill={sceneCloudShade} />
          </svg>
        </div>
      ))}
    </>
  );
  const isMobileLightMode = isMobileViewport;
  const sceneStarsMenu = isMobileLightMode ? makeSparseLayout(SKYLINE_STARS, 3) : SKYLINE_STARS;
  const sceneStarsSheet = isMobileLightMode ? makeSparseLayout(SKYLINE_STARS.slice(0, 30), 3) : SKYLINE_STARS.slice(0, 30);
  const navigateToMenu = () => {
    if (IS_POPUP_WINDOW) {
      // 데스크톱 앱: 창의 닫기 경로로 보내 저장 확인을 받는다. 웹: 저장 안 한 내용이 있으면 먼저 묻는다
      if (window.stackpilotDesktop && window.stackpilotDesktop.closeWindow) {
        window.stackpilotDesktop.closeWindow();
        return;
      }
      if (unsavedRef.current && !window.confirm('저장하지 않은 내용이 있습니다.\n저장하지 않고 창을 닫을까요?')) return;
      // 닫히는 움직임을 잠깐 보여 준 뒤 닫는다
      window.__stackpilotPlayClose().then(() => {
        window.close();
        // 브라우저가 닫기를 막았을 때 화면이 사라진 채로 남지 않게 되돌린다
        window.setTimeout(() => document.documentElement.classList.remove('sp-closing'), 500);
      });
      return;
    }
    setSelectedSheet('');
    if (window.location.hash) {
      window.location.hash = '';
    }
  };
  const navigateToSheet = (sheetId) => {
    if (!activeUser || !isUserUnlocked) {
      alert('첫 화면에서 로그인한 뒤 이용해주세요.');
      return;
    }
    if (selectedSheet === sheetId) return;
    if (!IS_POPUP_WINDOW) {
      openSheetWindow(sheetId);
      return;
    }
    window.location.hash = `sheet=${sheetId}`;
  };

  useEffect(() => {
    const applyHashRoute = () => {
      const rawHash = window.location.hash.startsWith('#') ? window.location.hash.slice(1) : '';
      const params = new URLSearchParams(rawHash);
      const hashSheet = params.get('sheet');
      if (!hashSheet || !SHEET_MENU.some(sheet => sheet.id === hashSheet)) {
        setSelectedSheet('');
        return;
      }
      if (!activeUser || !isUserUnlocked) {
        setSelectedSheet('');
        return;
      }
      setSelectedSheet(hashSheet);
    };

    applyHashRoute();
    window.addEventListener('hashchange', applyHashRoute);
    return () => window.removeEventListener('hashchange', applyHashRoute);
  }, [activeUser, isUserUnlocked]);

  useEffect(() => {
    if (!selectedSheet) return;
    window.requestAnimationFrame(() => {
      window.scrollTo({ top: 0, left: 0, behavior: 'auto' });
    });
  }, [selectedSheet]);

  useEffect(() => {
    if (!selectedSheet) return;
    setFormData((prev) => {
      const nextImpingers = normalizeImpingers(prev.impingers, getImpingerStageCount(selectedSheet));
      return { ...prev, impingers: nextImpingers };
    });
  }, [selectedSheet]);

  useEffect(() => {
    const refreshSkyPhase = () => {
      setSkyPhase(getSkyPhaseByHour());
    };
    refreshSkyPhase();
    const timer = window.setInterval(refreshSkyPhase, 60 * 1000);
    return () => window.clearInterval(timer);
  }, []);

  useEffect(() => {
    const updateViewportState = () => {
      setIsMobileViewport(isMobileViewportWidth());
    };
    updateViewportState();
    window.addEventListener('resize', updateViewportState);
    window.addEventListener('orientationchange', updateViewportState);
    return () => {
      window.removeEventListener('resize', updateViewportState);
      window.removeEventListener('orientationchange', updateViewportState);
    };
  }, []);

  // 계산값이 바뀌면 그 칸이 잠깐 반짝인다 (숫자만 적힌 칸의 글자가 바뀔 때. 칸에 값을 적어서 바뀐 경우만: 기록부를 불러올 때는 반짝이지 않는다)
  useEffect(() => {
    if (!selectedSheet || typeof MutationObserver === 'undefined') return undefined;
    const numeric = (t) => /^-?[\d,]+(\.\d+)?\s*%?$/.test(String(t || '').trim());
    let typedAt = 0;
    const onTyped = () => { typedAt = Date.now(); };
    document.addEventListener('input', onTyped, true);
    const observer = new MutationObserver((records) => {
      if (Date.now() - typedAt > 800) return;
      const targets = new Set();
      records.forEach((record) => {
        if (record.type !== 'characterData') return;
        const el = record.target.parentElement;
        if (!el || el.closest('.sp-toast, button, select, textarea, [contenteditable]')) return;
        const now = record.target.nodeValue; const before = record.oldValue;
        if (!numeric(now) || now === before || !(numeric(before) || String(before || '').trim() === '-')) return;
        targets.add(el);
      });
      if (!targets.size || targets.size > 400) return;
      targets.forEach((el) => {
        el.classList.remove('sp-value-flash');
        void el.offsetWidth;
        el.classList.add('sp-value-flash');
        window.setTimeout(() => el.classList.remove('sp-value-flash'), 1000);
      });
    });
    observer.observe(document.body, { subtree: true, characterData: true, characterDataOldValue: true });
    return () => { observer.disconnect(); document.removeEventListener('input', onTyped, true); };
  }, [selectedSheet]);

  // 기록부가 준비되면 첫 화면을 걷는다. 로그인을 이어받지 못해 로그인 화면을 보여야 할 때는 바로 치운다
  useEffect(() => {
    if (!spSplash) return;
    if (selectedSheet) spSplash.leave();
    else if (isStorageHydrated && !(activeUser && isUserUnlocked)) spSplash.remove();
  }, [selectedSheet, isStorageHydrated, activeUser, isUserUnlocked]);

  // 기록부 창을 막 띄웠을 때: 본 창의 로그인을 이어받는 동안 로그인 화면이 잠깐 비치지 않게 빈 화면을 둔다
  if (!selectedSheet && IS_POPUP_WINDOW && (!isStorageHydrated || (activeUser && isUserUnlocked))
    && SHEET_MENU.some((sheet) => sheet.id === new URLSearchParams(window.location.hash.replace(/^#/, '')).get('sheet'))) {
    return <div className="sp-opening-under" />;
  }

  if (!selectedSheet) {
    return (
      <div className="sp-menu relative min-h-screen overflow-hidden p-6 md:p-10 font-sans text-slate-800" style={{ ...skyBgStyle, '--sp-accent': skyTheme.wm.accent }}>
        <style>{SKYLINE_FLYER_CSS}</style>
      <div className="pointer-events-none absolute inset-0 z-0">
        {skyOrbClass && <div className={skyOrbClass} style={skyOrbStyle} />}
        {renderSkyDecor('menu')}
          {isNightSky && (
            <div className="absolute inset-0">
              {sceneStarsMenu.map((star) => (
                <span
                  key={star.id}
                  className="skyline-star"
                  style={{
                    left: star.left,
                    top: star.top,
                    width: `${star.size}px`,
                    height: `${star.size}px`,
                    '--twinkle-duration': `${star.duration}s`,
                    '--twinkle-delay': `-${star.delay}s`,
                  }}
                />
              ))}
            </div>
          )}
          <div className="absolute bottom-0 left-0 right-0 h-[22rem] md:h-[32rem]">
            {renderSkylineSvg({ pal: skyTheme.pal, scope: 'menu', season: skySeason })}
          </div>
        </div>

        <div className="relative z-30 max-w-6xl mx-auto">
          <div className="mb-6 p-2 text-center">
            <h1 className="text-slate-900 tracking-tight flex justify-center">
              <StackpilotWordmark tone={skyTheme.wm} className="h-[3.8rem] md:h-[6.4rem] w-auto select-none" />
            </h1>
          </div>
          <div className="mb-6 relative">
            {!isUserUnlocked ? (
              <div className="sp-panel mx-auto max-w-xl p-8 text-center">
                <p className="sp-title text-lg">굴뚝 시료채취 기록부</p>
                <p className="sp-kicker mt-1">회원가입 없이 기본 계정(user)으로 바로 시작합니다.</p>
                <p className="sp-kicker mt-1" data-app-version>{APP_VERSION_LABEL}</p>
                <div className="mt-4 flex flex-wrap items-center justify-center gap-3">
                  <button
                    type="button"
                    onClick={handleBetaQuickLogin}
                    className="sp-btn sp-btn-fill sp-btn-lg"
                  >
                    사용자 로그인
                  </button>
                  <button
                    type="button"
                    onClick={openAdminLoginModal}
                    className="sp-btn sp-btn-lg"
                  >
                    관리자 로그인
                  </button>
                </div>

                {authModal === 'admin' && typeof document !== 'undefined' && createPortal(
                  <div className="fixed inset-0 z-[9999] bg-black/40 p-4 flex items-center justify-center" onClick={() => setAuthModal('')}>
                    <div className="w-full max-w-md max-h-[85vh] overflow-y-auto sp-modal bg-white rounded-2xl border border-slate-200 shadow-xl p-5" onClick={(e) => e.stopPropagation()}>
                      <div className="flex items-center justify-between mb-4">
                        <h3 className="text-base font-black text-slate-900">관리자 로그인</h3>
                        <button type="button" onClick={() => setAuthModal('')} className="px-2 py-1 rounded hover:bg-slate-100 text-slate-600 text-xs font-bold">
                          닫기
                        </button>
                      </div>
                      <div className="space-y-2">
                        <input
                          type="text"
                          value={loginUserId}
                          onChange={(e) => setLoginUserId(e.target.value)}
                          className="w-full p-2 border border-slate-300 rounded-lg bg-white outline-none focus:ring-2 focus:ring-emerald-500"
                          placeholder="아이디"
                        />
                        <input
                          type="password"
                          value={loginPassword}
                          onChange={(e) => setLoginPassword(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              handleLoginUser();
                            }
                          }}
                          className="w-full p-2 border border-slate-300 rounded-lg bg-white outline-none focus:ring-2 focus:ring-emerald-500"
                          placeholder="비밀번호"
                        />
                        <button
                          type="button"
                          onClick={handleLoginUser}
                          className="w-full py-2 bg-slate-800 text-white rounded-lg font-bold text-sm hover:bg-slate-900"
                        >
                          로그인
                        </button>
                      </div>
                    </div>
                  </div>,
                  document.body
                )}
              </div>
            ) : (
              <div className="space-y-4 flex flex-col items-center">
                <div className="sp-panel w-full px-5 py-3 relative">
                  <button
                    type="button"
                    aria-label="설정 열기"
                    onClick={() => setAuthModal('settings')}
                    className="sp-btn absolute right-4 top-3 md:top-1/2 md:-translate-y-1/2 z-10"
                  >
                    설정
                  </button>
                  <div className="flex flex-col items-center md:flex-row md:items-center gap-3 md:gap-4 justify-center">
                    <div className="shrink-0 flex flex-col items-center gap-2">
                      <input ref={avatarFileInputRef} type="file" accept="image/*" className="hidden" onChange={handleProfileAvatarFile} />
                      <button
                        type="button"
                        onClick={() => avatarFileInputRef.current && avatarFileInputRef.current.click()}
                        title="프로필 사진 바꾸기"
                        aria-label="프로필 사진 바꾸기"
                        className="sp-avatar group relative w-14 h-14 bg-white overflow-hidden flex items-center justify-center cursor-pointer p-0"
                      >
                        {profileAvatarUrl ? (
                          <img src={profileAvatarUrl} alt={`${displayUserNameWithFallback} 프로필`} className="w-full h-full object-cover" />
                        ) : (
                          <span className="menu-avatar-fallback w-full h-full flex items-center justify-center bg-emerald-600 text-white text-2xl font-black select-none">
                            {String(displayUserNameWithFallback || '').trim().charAt(0).toUpperCase() || '?'}
                          </span>
                        )}
                        <span className="absolute inset-x-0 bottom-0 bg-black/55 text-white text-[9px] font-bold py-0.5 opacity-0 group-hover:opacity-100 group-focus-visible:opacity-100 transition-opacity">사진 바꾸기</span>
                      </button>
                    </div>
                    <div className="flex-1 text-center md:text-left md:flex md:items-center md:justify-between md:gap-4 md:pr-24">
                      <div>
                        <p className="sp-title text-xl leading-tight">{displayUserNameWithFallback}</p>
                        <p className="sp-kicker">
                          저장한 기록 <span className="font-black" style={{ color: 'var(--sp-ink)' }}>{savedData.length}</span>건
                        </p>
                      </div>
                      <div className="mt-3 md:mt-0 flex flex-wrap items-center justify-center md:justify-end gap-2">
                        <button
                          type="button"
                          onClick={() => setAuthModal('nickname')}
                          className="sp-btn"
                        >
                          별명 설정
                        </button>
                        <button
                          type="button"
                          onClick={() => avatarFileInputRef.current && avatarFileInputRef.current.click()}
                          className="sp-btn"
                        >
                          사진 변경
                        </button>
                        {profileAvatarUrl && (
                          <button
                            type="button"
                            onClick={handleRemoveProfileAvatar}
                            className="sp-btn"
                          >
                            사진 지우기
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={handleLockActiveUser}
                          className="sp-btn sp-btn-fill"
                        >
                          로그아웃
                        </button>
                      </div>
                    </div>
                  </div>
                </div>

                {authModal === 'nickname' && typeof document !== 'undefined' && createPortal(
                  <div className="fixed inset-0 z-[9999] bg-black/40 p-4 flex items-center justify-center" onClick={() => setAuthModal('')}>
                    <div className="w-full max-w-lg max-h-[85vh] overflow-y-auto sp-modal bg-white rounded-2xl border border-slate-200 shadow-xl p-5" onClick={(e) => e.stopPropagation()}>
                      <div className="flex items-center justify-between mb-4">
                        <h3 className="text-base font-black text-slate-900">별명 설정</h3>
                        <button type="button" onClick={() => setAuthModal('')} className="px-2 py-1 rounded hover:bg-slate-100 text-slate-600 text-xs font-bold">
                          닫기
                        </button>
                      </div>
                      <div className="flex gap-2">
                        <input
                          type="text"
                          value={profileNickname}
                          onChange={(e) => setProfileNickname(e.target.value)}
                          className="flex-1 p-2 border border-slate-300 rounded-lg bg-white outline-none focus:ring-2 focus:ring-emerald-500"
                          placeholder="별명 입력 (최대 24자)"
                          maxLength={24}
                        />
                        <button
                          type="button"
                          onClick={() => {
                            const saved = handleSaveProfileNickname();
                            if (saved) setAuthModal('');
                          }}
                          className="px-4 py-2 bg-emerald-600 text-white rounded-lg font-bold text-sm hover:bg-emerald-700"
                        >
                          저장
                        </button>
                      </div>
                    </div>
                  </div>,
                  document.body
                )}

                {authModal === 'settings' && typeof document !== 'undefined' && createPortal(
                  <div className="fixed inset-0 z-[9999] bg-black/40 p-4 flex items-center justify-center" onClick={() => setAuthModal('')}>
                    <div className="w-full max-w-lg max-h-[85vh] overflow-y-auto sp-modal bg-white rounded-2xl border border-slate-200 shadow-xl p-5" onClick={(e) => e.stopPropagation()}>
                      <div className="flex items-center justify-between mb-4">
                        <h3 className="text-base font-black text-slate-900">설정</h3>
                        <button type="button" onClick={() => setAuthModal('')} className="px-2 py-1 rounded hover:bg-slate-100 text-slate-600 text-xs font-bold">
                          닫기
                        </button>
                      </div>
                      <div className="mb-3 p-3 rounded-lg border border-slate-200 bg-slate-50">
                        <p className="text-xs font-black text-slate-800">테마</p>
                        <p className="text-[11px] text-slate-600 mt-1">화면 배경과 기록부 색이 함께 바뀝니다. 열려 있는 모든 창에 바로 적용됩니다.</p>
                        <div className="mt-2 grid grid-cols-2 gap-2">
                          {SKY_THEME_OPTIONS.map((opt) => {
                            const day = getSceneTheme(opt.id, 'day');
                            const selected = skyThemeId === opt.id;
                            return (
                              <button
                                key={`settings-theme-${opt.id}`}
                                type="button"
                                aria-pressed={selected}
                                onClick={() => changeAppTheme(opt.id)}
                                className={`sp-theme-card px-3 py-2 rounded border text-left text-xs font-bold ${selected ? 'border-slate-800 bg-white text-slate-900 ring-2 ring-slate-800' : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-100'}`}
                              >
                                <span className="flex items-center gap-1 mb-1">
                                  {[day.sky[0], day.pal.ink, day.wm.accent].map((color, i) => (
                                    <span key={i} className="palette-swatch inline-block w-4 h-4 rounded-full border border-black/10" style={{ backgroundColor: color }} />
                                  ))}
                                </span>
                                {opt.label}{selected ? ' ✓' : ''}
                              </button>
                            );
                          })}
                        </div>
                        <p className="text-[11px] text-slate-600 mt-3">시간대 (자동은 시각에 따라 아침·낮·노을·밤으로 바뀝니다)</p>
                        <div className="mt-1 flex flex-wrap items-center gap-2">
                          {SKY_PREVIEW_OPTIONS.map((opt) => {
                            const selected = skyPreviewMode === opt.id;
                            return (
                              <button
                                key={`settings-sky-${opt.id}`}
                                type="button"
                                aria-pressed={selected}
                                onClick={() => setSkyPreviewMode(opt.id)}
                                className={`px-2.5 py-1 rounded border text-[11px] font-bold transition-colors ${
                                  selected
                                    ? 'border-slate-800 bg-slate-800 text-white'
                                    : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-100'
                                }`}
                              >
                                {opt.label}
                              </button>
                            );
                          })}
                        </div>
                        <p className="text-[11px] text-slate-600 mt-3">계절 (자동은 달력을 따릅니다 · 봄 나비·개구리, 여름 개구리·잠자리, 가을 잠자리·기러기, 겨울 학)</p>
                        <div className="mt-1 flex flex-wrap items-center gap-2">
                          {SKY_SEASON_OPTIONS.map((opt) => {
                            const selected = skySeasonMode === opt.id;
                            return (
                              <button
                                key={`settings-season-${opt.id}`}
                                type="button"
                                aria-pressed={selected}
                                onClick={() => changeSkySeason(opt.id)}
                                className={`px-2.5 py-1 rounded border text-[11px] font-bold transition-colors ${
                                  selected
                                    ? 'border-slate-800 bg-slate-800 text-white'
                                    : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-100'
                                }`}
                              >
                                {opt.label}
                              </button>
                            );
                          })}
                        </div>
                      </div>
                      {canSetExportBase && (
                        <div className="mb-3 p-3 rounded-lg border border-slate-200 bg-slate-50">
                          <p className="text-xs font-black text-slate-800">엑셀 저장 위치</p>
                          <p className="text-[11px] text-slate-600 mt-1">이 폴더 아래에 "날짜_사업장명_#배출구" 폴더를 만들어 엑셀을 저장합니다. 같은 측정(같은 사업장·배출구, 이어지는 날짜)의 기록부는 한 폴더에 모읍니다. 기본 위치는 문서 › StackPilot › 시료채취기록부입니다.</p>
                          <p className="mt-2 px-2 py-1.5 rounded border border-slate-300 bg-white text-[11px] text-slate-800 break-all" title={exportBase}>{exportBase || '불러오는 중…'}</p>
                          <div className="mt-2 flex gap-2">
                            <button type="button" onClick={chooseExportBase} className="flex-1 px-3 py-2 rounded border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 font-bold text-xs">폴더 선택</button>
                            <button type="button" onClick={resetExportBase} className="flex-1 px-3 py-2 rounded border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 font-bold text-xs">기본 위치로 되돌리기</button>
                          </div>
                        </div>
                      )}
                      <div className="space-y-2">
                        <button
                          type="button"
                          onClick={clearActiveUserReports}
                          className="w-full px-3 py-2 rounded border border-red-300 text-red-700 hover:bg-red-50 font-bold text-sm"
                        >
                          리포트 전체 삭제
                        </button>
                        <button
                          type="button"
                          onClick={handleDeleteActiveUser}
                          className="w-full px-3 py-2 rounded bg-red-600 text-white hover:bg-red-700 font-bold text-sm"
                        >
                          현재 계정 삭제
                        </button>
                        <div className="mt-3 p-3 rounded-lg border border-slate-200 bg-slate-50">
                          <p className="text-xs font-black text-slate-800">장비 프리셋</p>
                          <p className="text-[11px] text-slate-600 mt-1">노즐·샘플러·가스 샘플러·피토관 프리셋을 엑셀 파일로 뽑거나, 이 PC에 저장된 프리셋을 모두 지웁니다.</p>
                          <button
                            type="button"
                            onClick={resetAllEquipmentPresets}
                            className="mt-2 w-full px-3 py-2 rounded border border-amber-400 bg-amber-50 text-amber-800 hover:bg-amber-100 font-bold text-sm"
                          >
                            장비 프리셋 초기화
                          </button>
                          <button type="button" onClick={exportPresetsExcel} className="mt-2 w-full px-3 py-2 rounded border border-emerald-300 bg-white text-emerald-700 hover:bg-emerald-50 font-bold text-sm">프리셋 엑셀 추출</button>
                          <details className="mt-2">
                            <summary className="cursor-pointer text-[11px] font-bold text-slate-700">프리셋 변경 연혁 {presetHistory.length}건</summary>
                            <p className="text-[11px] text-slate-500 mt-1">샘플러·가스 샘플러·피토관(길이 포함)의 값이나 노즐 직경을 바꾸면 한 줄씩 남습니다. 달라진 부분만 보이고, 마우스를 올리면 전체 값이 보입니다. 엑셀 추출 파일의 "교정 이력" 시트에도 들어갑니다.</p>
                            {presetHistory.length > 0 && (
                              <div className="mt-2 max-h-56 overflow-auto border border-slate-200 rounded bg-white">
                                <table className="w-full text-[11px] text-center">
                                  <thead className="bg-slate-100 text-slate-700 sticky top-0"><tr><th className="p-1">저장일</th><th className="p-1">구분</th><th className="p-1">장비</th><th className="p-1">교정일</th><th className="p-1 text-left">바뀐 내용</th></tr></thead>
                                  <tbody>
                                    {withPresetHistoryPrev(presetHistory).reverse().map((row, i) => (
                                      <tr key={i} className="border-t border-slate-100">
                                        <td className="p-1 whitespace-nowrap">{dotDate(String(row.at || '').slice(0, 10))}</td>
                                        <td className="p-1 whitespace-nowrap">{PRESET_HISTORY_KINDS[row.kind]?.label || row.kind}</td>
                                        <td className="p-1 whitespace-nowrap">{row.name}</td>
                                        <td className="p-1 whitespace-nowrap">{dotDate(row.calDate) || '-'}</td>
                                        <td className="p-1 text-left" title={dotDatesIn(row.prevDetail ? `바꾼 뒤: ${row.detail}\n바꾸기 전: ${row.prevDetail}` : row.detail)}>
                                          <div className="font-bold text-slate-800">{dotDatesIn(row.changedText || row.detail)}{row.note ? ` (${dotDatesIn(row.note)})` : ''}</div>
                                          {row.prevChangedText && <div className="text-slate-500">이전: {dotDatesIn(row.prevChangedText)}</div>}
                                        </td>
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            )}
                          </details>
                        </div>
                        <div className="mt-3 p-3 rounded-lg border border-red-200 bg-red-50">
                          <p className="text-xs font-black text-red-800">전체 초기화</p>
                          <p className="text-[11px] text-red-700 mt-1">이 PC에 저장된 모든 계정, 리포트, 프리셋, 설정을 지우고 처음 상태로 되돌립니다.</p>
                          <button
                            type="button"
                            onClick={resetAllAppData}
                            className="mt-2 w-full px-3 py-2 rounded bg-red-700 text-white hover:bg-red-800 font-bold text-sm"
                          >
                            전체 초기화 (모든 데이터 삭제)
                          </button>
                        </div>
                        {!isDesktopApp && (
                          <div className="mt-3 p-3 rounded-lg border border-slate-200 bg-slate-50">
                            <p className="text-xs font-black text-slate-800">날씨 중계 주소 (모바일)</p>
                            <p className="text-[11px] text-slate-600 mt-1">모바일에서 기상청 자료 가져오기·장소 검색을 쓰려면 중계 주소가 필요합니다. 만드는 방법은 저장소의 relay/README.md에 있습니다.</p>
                            <div className="mt-2 flex gap-2">
                              <input
                                type="url"
                                value={weatherRelayDraft === null ? weatherRelay : weatherRelayDraft}
                                onChange={(e) => setWeatherRelayDraft(e.target.value)}
                                placeholder="https://stackpilot-weather.○○○.workers.dev"
                                className="flex-1 min-w-0 p-2 border border-slate-300 rounded-lg bg-white outline-none text-xs"
                              />
                              <button type="button" onClick={() => saveWeatherRelay(weatherRelayDraft === null ? weatherRelay : weatherRelayDraft)} className="px-3 py-2 rounded border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 font-bold text-[11px]">저장</button>
                            </div>
                            <p className="text-[11px] mt-1 text-slate-500">{weatherRelay ? '저장됨 · 날씨 가져오기를 쓸 수 있습니다' : '아직 설정하지 않았습니다'}</p>
                          </div>
                        )}
                        <div className="mt-3 p-3 rounded-lg border border-slate-200 bg-slate-50">
                          <p className="text-xs font-black text-slate-800">움직임 효과</p>
                          <p className="text-[11px] text-slate-600 mt-1">창이 열리고 닫힐 때의 움직임, 값이 바뀔 때의 반짝임, 배경의 동물 같은 효과를 모두 끕니다. 느린 컴퓨터에서 쓰거나 효과가 거슬릴 때 끄세요.</p>
                          <label className="mt-2 flex items-center gap-2 text-xs font-bold text-slate-800 cursor-pointer">
                            <input type="checkbox" name="no-motion" checked={noMotion} onChange={(event) => toggleNoMotion(event.target.checked)} className="h-4 w-4" />
                            움직임 끄기
                          </label>
                        </div>
                        <div className="mt-3 p-3 rounded-lg border border-slate-200 bg-slate-50">
                          <p className="text-xs font-black text-slate-800">백업 파일</p>
                          <p className="text-[11px] text-slate-600 mt-1">기록과 장비 프리셋을 파일 하나로 저장합니다. 휴대폰에서는 '파일' 앱(iCloud Drive)에 저장해 두면, 사파리 데이터를 지워도 불러와서 되살릴 수 있습니다.</p>
                          <input ref={backupFileInputRef} type="file" accept="application/json,.json" className="hidden" onChange={importBackupFile} />
                          <div className="mt-2 grid grid-cols-2 gap-2">
                            <button type="button" onClick={exportBackupFile} className="px-2 py-2 rounded border border-emerald-300 text-emerald-700 hover:bg-emerald-50 font-bold text-[11px]">백업 파일 저장</button>
                            <button type="button" onClick={() => backupFileInputRef.current && backupFileInputRef.current.click()} className="px-2 py-2 rounded border border-blue-300 text-blue-700 hover:bg-blue-50 font-bold text-[11px]">백업 파일 불러오기</button>
                          </div>
                        </div>
                        <div className="mt-3 p-3 rounded-lg border border-slate-200 bg-slate-50">
                          <p className="text-xs font-black text-slate-800">클라우드 동기화 (GitHub Gist) · 자동 백업</p>
                          <p className="text-[11px] text-slate-600 mt-1">한 번 설정하면 저장할 때마다 자동으로 깃허브에 백업됩니다. 데이터를 지운 뒤에는 같은 PAT와 Gist ID를 다시 넣고 "클라우드 복원"을 누르세요. Gist ID는 따로 적어 두세요.</p>
                          <div className="mt-2 space-y-2">
                            <input
                              type="password"
                              value={cloudSyncConfig.token}
                              onChange={(e) => setCloudSyncConfig((prev) => ({ ...prev, token: e.target.value }))}
                              className="w-full p-2 border border-slate-300 rounded-lg bg-white outline-none focus:ring-2 focus:ring-emerald-500 text-xs"
                              placeholder="GitHub PAT (gist 권한)"
                            />
                            <input
                              type="text"
                              value={cloudSyncConfig.gistId}
                              onChange={(e) => setCloudSyncConfig((prev) => ({ ...prev, gistId: e.target.value }))}
                              className="w-full p-2 border border-slate-300 rounded-lg bg-white outline-none focus:ring-2 focus:ring-emerald-500 text-xs"
                              placeholder="Gist ID (처음 업로드 시 자동 생성)"
                            />
                            <div className="grid grid-cols-3 gap-2">
                              <button
                                type="button"
                                onClick={handleSaveCloudSyncConfig}
                                disabled={cloudSyncBusy}
                                className="px-2 py-2 rounded border border-slate-300 text-slate-700 hover:bg-slate-100 font-bold text-[11px] disabled:opacity-60"
                              >
                                설정 저장
                              </button>
                              <button
                                type="button"
                                onClick={handleCloudUploadToGist}
                                disabled={cloudSyncBusy}
                                className="px-2 py-2 rounded border border-emerald-300 text-emerald-700 hover:bg-emerald-50 font-bold text-[11px] disabled:opacity-60"
                              >
                                {cloudSyncBusy ? '진행 중' : '클라우드 업로드'}
                              </button>
                              <button
                                type="button"
                                onClick={handleCloudRestoreFromGist}
                                disabled={cloudSyncBusy}
                                className="px-2 py-2 rounded border border-blue-300 text-blue-700 hover:bg-blue-50 font-bold text-[11px] disabled:opacity-60"
                              >
                                {cloudSyncBusy ? '진행 중' : '클라우드 복원'}
                              </button>
                            </div>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>,
                  document.body
                )}
              </div>
            )}
          </div>
          {isUserUnlocked && (
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-5">
              {SHEET_MENU.map((sheet) => {
                return (
                  <button
                    key={sheet.id}
                    type="button"
                    onClick={() => navigateToSheet(sheet.id)}
                    className="sp-card"
                    style={{ '--sp-card-color': SHEET_CARD_INKS[sheet.id] }}
                  >
                    <h2 className="sp-title text-base">{sheet.title}</h2>
                    <span className="sp-card-mark" />
                    <p className="sp-kicker">{sheet.desc}</p>
                    <span className="sp-card-open">
                      <span>새 창으로 열기</span>
                      <span>저장 {profileSheetCounts[sheet.id] || 0}건</span>
                    </span>
                  </button>
                );
              })}
            </div>
          )}

          {isUserUnlocked && (
            <div className="sp-panel mt-7 p-5">
              <div className="flex items-baseline justify-between gap-2 mb-3">
                <h3 className="sp-title text-base">저장한 기록</h3>
                <span className="sp-kicker">모두 {profileCombinedReportsAll}건</span>
              </div>

              {profileCombinedReportsAll === 0 ? (
                <div className="sp-empty">
                  아직 저장한 기록이 없습니다. 위에서 기록부를 열어 작성한 뒤 저장하면 여기에 모입니다.
                </div>
              ) : (
                <div>
                  {renderReportSearch(profileCombinedReportsAll, profileCombinedReports.length)}
                  <div className="flex flex-wrap items-center justify-between gap-2 mb-3 p-2 rounded-lg border border-slate-200 bg-slate-50">
                    <p className="text-[11px] font-bold text-slate-700">
                      체크 선택: {menuCheckedReportKeysValid.length}건
                    </p>
                    <div className="flex flex-wrap gap-2">
                      {/* 전에는 이 단추가 CSV 불러오기 칸에 잘못 이어져 있어 '파일 열기' 창만 떴다 → 체크한 기록을 차례로 추출한다 */}
                      <button
                        type="button"
                        onClick={() => handleExportSelectedTemplateExcel(menuCheckedReportKeysValid)}
                        className="px-2 py-1 rounded border border-emerald-300 text-emerald-700 hover:bg-emerald-50 font-bold text-[11px]"
                      >
                        선택 항목 엑셀로 추출
                      </button>
                      <input
                        id="profile-csv-import"
                        ref={csvImportInputRef}
                        type="file"
                        accept=".csv,text/csv"
                        onChange={handleImportCsvReports}
                        className="hidden"
                      />
                      <button
                        type="button"
                        onClick={handleDeleteCheckedMenuReports}
                        className="px-2 py-1 rounded border border-red-300 text-red-700 hover:bg-red-50 font-bold text-[11px]"
                      >
                        선택 삭제
                      </button>
                      <button
                        type="button"
                        onClick={() => setMenuCheckedReportKeys([])}
                        className="px-2 py-1 rounded border border-slate-300 text-slate-700 hover:bg-slate-100 font-bold text-[11px]"
                      >
                        선택 해제
                      </button>
                    </div>
                  </div>
                  {renderReportGroupTable({
                    groups: profileReportGroups,
                    checkedSet: menuCheckedReportKeySet,
                    toggleCheck: toggleMenuReportCheck,
                    allChecked: isAllMenuReportsChecked,
                    toggleAll: toggleMenuAllReportChecks,
                    emptyText: reportSearchWords.length ? '찾는 말에 맞는 기록이 없습니다.' : '저장된 리포트가 없습니다.',
                  })}
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    );
  }

  // 통합 시료채취기록부 본문 (전체 화면과 기록부 위 패널에서 공용)
  const renderSamplingLogBody = () => {
    const log = samplingLogData;
    const logForCalc = resolveSamplingLogYds(log);
    const logStats = getSamplingLogStats(log);
    const setGroupRequested = (group, requested) => setSamplingLogData(prev => ({
      ...prev,
      rows: Object.fromEntries(Object.entries(prev.rows).map(([key, row]) => {
        const sub = SAMPLING_LOG_SUBSTANCES.find((item) => String(item.row) === key);
        return [key, sub && group.kinds.includes(sub.kind) ? { ...row, requested } : row];
      })),
    }));
    const logInput = 'p-1.5 border border-slate-300 rounded-lg bg-white text-sm outline-none focus:ring-2 focus:ring-orange-500';
    const cellInput = 'w-full p-1 border border-slate-200 rounded text-xs text-center outline-none focus:ring-2 focus:ring-orange-400 bg-white disabled:bg-slate-50 disabled:text-slate-400';
    return (
      <>
          {samplingLogSolo && (
            <div role="status" className="sp-volume-note" data-state="short" style={{ marginBottom: 8 }}>
              <strong>따로 연 창</strong>
              <span>다른 통합시료채취기록부 창이 떠 있어서, 불러온 저장본을 이 창에 따로 열었습니다. 이 창에 적는 내용은 다른 창과 섞이지 않습니다. (기록부를 저장할 때의 자동 반영은 먼저 떠 있던 창으로 갑니다)</span>
            </div>
          )}

          <div className="bg-white p-3 rounded-xl shadow-sm border border-slate-200 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-600">
              <span>사용자 <span className="font-black text-slate-900">{displayUserNameWithFallback}</span></span>
              <span className={`px-2 py-0.5 rounded-full border text-[11px] font-bold ${isUserUnlocked ? 'bg-orange-50 border-orange-200 text-orange-700' : 'bg-red-50 border-red-200 text-red-700'}`}>{isUserUnlocked ? '로그인됨' : '로그인 필요'}</span>
              <span className="px-2 py-0.5 rounded-full bg-slate-100 border border-slate-200 text-[11px] font-bold text-slate-700">의뢰 {logStats.requestedCount}종 / {logStats.speciesTotal}종</span>
              <span className={`px-2 py-0.5 rounded-full border text-[11px] font-bold ${logStats.requestedRows > 0 && logStats.filledCount === logStats.requestedRows ? 'bg-emerald-50 border-emerald-200 text-emerald-700' : 'bg-amber-50 border-amber-200 text-amber-800'}`}>시각 입력 {logStats.filledCount}/{logStats.requestedRows}</span>
              {log.company && <span className="px-2 py-0.5 rounded-full bg-slate-100 border border-slate-200 text-[11px] font-bold text-slate-700">{log.company}{log.stackName ? ` · ${log.stackName}` : ''}</span>}
            </div>
          </div>
          <SheetSectionNav scope="samplinglog" />

          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <h2 className="ds-sec-title">
              <span className="ds-sec-num">1</span>
              사업장 및 장비
            </h2>
            <div className="grid grid-cols-1 md:grid-cols-5 gap-3">
              <label className="text-xs font-bold text-slate-700 md:col-span-2">사업장명
                <input type="text" name="log-company" value={log.company} onChange={(e) => updateSamplingLogField('company', e.target.value)} className={`${logInput} w-full mt-1`} />
              </label>
              <label className="text-xs font-bold text-slate-700">업종
                <input type="text" name="log-industry" value={log.industry} onChange={(e) => updateSamplingLogField('industry', e.target.value)} className={`${logInput} w-full mt-1`} placeholder="예: 화력발전업(35113)" />
              </label>
              <label className="text-xs font-bold text-slate-700">배출시설
                <input type="text" name="log-facility" value={log.facility} onChange={(e) => updateSamplingLogField('facility', e.target.value)} className={`${logInput} w-full mt-1`} />
              </label>
              <label className="text-xs font-bold text-slate-700">굴뚝명
                <input type="text" name="log-stack" value={log.stackName} onChange={(e) => updateSamplingLogField('stackName', e.target.value)} className={`${logInput} w-full mt-1`} placeholder="예: #A-1" />
              </label>
              <label className="text-xs font-bold text-slate-700">시설약자 (시료번호용)
                <input type="text" name="log-abbr" value={log.siteAbbr} onChange={(e) => updateSamplingLogField('siteAbbr', e.target.value)} className={`${logInput} w-full mt-1`} placeholder="예: GSP" />
              </label>
              <label className="text-xs font-bold text-slate-700 md:col-span-2">입자 샘플러
                <div className="flex gap-2 mt-1">
                  <select name="log-particle-sampler" value={log.particleSamplerId} onChange={(e) => handleSamplingLogParticleSampler(e.target.value)} className={`${logInput} flex-1`}>
                    <option value="">선택</option>
                    {samplers.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}
                  </select>
                  <input type="number" step="0.0001" value={log.particleSamplerYd} onChange={(e) => setSamplingLogData(prev => ({ ...prev, particleSamplerYd: e.target.value, particleSamplerYdManual: e.target.value.trim() !== '' }))} className={`${logInput} w-24`} placeholder="Yd" title="입자 샘플러 Yd" />
                </div>
              </label>
              <label className="text-xs font-bold text-slate-700 md:col-span-2">가스 샘플러
                <div className="flex gap-2 mt-1">
                  <select name="log-gas-sampler" value={log.gasSamplerId} onChange={(e) => handleSamplingLogGasSampler(e.target.value)} className={`${logInput} flex-1`}>
                    <option value="">선택</option>
                    {gasSamplers.map((item) => <option key={item.id} value={item.id}>{`가스샘플러${item.id}${item.sn ? ` (S/N ${item.sn})` : ''}`}</option>)}
                  </select>
                  <input type="number" step="0.0001" value={log.gasSamplerYd} onChange={(e) => setSamplingLogData(prev => ({ ...prev, gasSamplerYd: e.target.value, gasSamplerYdManual: e.target.value.trim() !== '' }))} className={`${logInput} w-24`} placeholder="Yd" title="가스 샘플러 Yd" />
                </div>
              </label>
              <details className="md:col-span-4 border border-slate-200 rounded-lg p-2 bg-slate-50/60">
                <summary className="cursor-pointer text-[11px] font-bold text-slate-700">
                  가스 샘플러 프리셋 편집 (번호 · S/N · Yd)
                </summary>
                <div className="mt-2 flex items-center gap-2">
                  <button type="button" onClick={saveGasSamplerPresets} className="px-2 py-1 text-[11px] font-bold bg-orange-600 text-white rounded border border-orange-700 inline-flex items-center gap-1">
                    <PresetSaveIcon />
                    가스 샘플러 저장
                  </button>
                  <button type="button" onClick={addGasSamplerPreset} className="px-2 py-1 text-[11px] font-bold bg-white text-slate-700 rounded border border-slate-300">행 추가</button>
                  <button type="button" onClick={resetGasSamplerDefaults} className="px-2 py-1 text-[11px] font-bold bg-slate-100 text-slate-700 rounded border border-slate-300">{IS_DESKTOP_BUILD ? '비우기' : '초기값 복원'}</button>
                  <span className="text-[10px] text-slate-500">양식에는 앞의 5대가 들어갑니다</span>
                </div>
                <div className="mt-2 overflow-x-auto border border-slate-200 rounded-lg bg-white">
                  <table className="w-full text-[11px] text-center">
                    <thead className="bg-slate-100 text-slate-700">
                      <tr>
                        <th className="p-1 w-16">번호</th>
                        <th className="p-1">S/N</th>
                        <th className="p-1 w-32">Yd</th>
                        <th className="p-1 w-36">교정일</th>
                        <th className="p-1 w-14">삭제</th>
                      </tr>
                    </thead>
                    <tbody>
                      {gasSamplers.length === 0 && (
                        <tr><td colSpan="5" className="p-3 text-slate-400">가스 샘플러가 없습니다. 행 추가로 입력하세요.</td></tr>
                      )}
                      {gasSamplers.map((item, idx) => (
                        <tr key={`${item.id}-${idx}`}>
                          <td className="p-1 font-bold text-slate-700">#{item.id}</td>
                          <td className="p-1"><input type="text" value={item.sn} onChange={(e) => handleGasSamplerPresetChange(idx, 'sn', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center" placeholder="S/N" /></td>
                          <td className="p-1"><input type="number" step="0.0001" value={item.yd} onChange={(e) => handleGasSamplerPresetChange(idx, 'yd', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center" placeholder="Yd" /></td>
                          <td className="p-1"><input type="date" value={item.calDate || ''} onChange={(e) => handleGasSamplerPresetChange(idx, 'calDate', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center" title="검교정일" /></td>
                          <td className="p-1"><button type="button" onClick={() => removeGasSamplerPreset(idx)} className="text-red-600 font-bold text-[11px]">삭제</button></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </details>
            </div>
          </div>

          {(() => {
            const groups = groupSheetReportsForLog(activeUserReports, resolveReportSheetId);
            if (groups.length === 0) return null;
            const SHEET_SHORT = { dust: '먼지', metal: '중금속', mercury: '수은', pahs: 'PAHs', flow: '유량' };
            // 옮길 때 들어갈 일차 미리보기: 옮기기(applySheetGroupToSamplingLog)와 같은 순서로 일차를 배정해 본다
            // (이미 같은 날짜의 일차가 있으면 그 칸, 없으면 빈 일차에 날짜를 채움)
            const previewDays = (group) => {
              const days = (samplingLogData.days || []).map((d) => String(d?.date || ''));
              const assign = (date) => {
                if (!date) return 0;
                let idx = days.indexOf(date);
                if (idx < 0) { idx = days.indexOf(''); if (idx >= 0) days[idx] = date; }
                return idx;
              };
              (group.dates || [group.date]).filter(Boolean).forEach((d) => assign(d));
              const byDay = new Map();
              LOG_SOURCE_SHEETS.forEach((sheetId) => {
                const report = group.bySheet[sheetId];
                if (!report) return;
                const date = String(report?.date || '').trim();
                const day = assign(date);
                const key = `${day}|${date}`;
                if (!byDay.has(key)) byDay.set(key, { day, date, names: [] });
                byDay.get(key).names.push(SHEET_SHORT[sheetId] || sheetId);
              });
              return [...byDay.values()].sort((a, b) => (a.day < 0 ? 99 : a.day) - (b.day < 0 ? 99 : b.day) || a.date.localeCompare(b.date));
            };
            return (
              <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
                <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                  <h3 className="text-sm font-bold text-slate-800">저장된 기록부에서 가져오기 <span className="text-xs font-normal text-slate-500">같은 사업장·스택, 3일 이내 날짜끼리 한 묶음 · 날짜가 다른 기록부는 그 날짜의 일차로 들어갑니다 (예: 1일차 먼지, 2일차 수은)</span></h3>
                </div>
                <div className="overflow-x-auto border border-slate-200 rounded-lg">
                  <table className="w-full text-xs text-left">
                    <thead className="bg-slate-100 text-slate-700">
                      <tr>
                        <th className="p-2">측정일자</th>
                        <th className="p-2">사업장</th>
                        <th className="p-2">배출구(스택)</th>
                        <th className="p-2">저장된 기록부</th>
                        <th className="p-2 w-28"></th>
                      </tr>
                    </thead>
                    <tbody>
                      {groups.slice(0, 12).map((group) => (
                        <tr key={group.key}>
                          <td className="p-2 whitespace-nowrap">{group.dateLabel}</td>
                          <td className="p-2 font-bold text-slate-900">{group.company || '-'}</td>
                          <td className="p-2">{group.location || '-'}</td>
                          <td className="p-2">
                            {LOG_SOURCE_SHEETS.map((sheetId) => (
                              <span key={sheetId} className={`inline-block mr-1 px-1.5 py-0.5 rounded border text-[10px] font-bold ${group.bySheet[sheetId] ? 'border-orange-300 bg-orange-50 text-orange-800' : 'border-slate-200 text-slate-300'}`}>
                                {SHEET_SHORT[sheetId]}
                              </span>
                            ))}
                            <div className="mt-1 flex flex-wrap gap-x-3 gap-y-0.5 text-[11px] text-slate-600">
                              {previewDays(group).map((item) => (
                                <span key={`${item.day}|${item.date}`} className="whitespace-nowrap">
                                  <span className={`font-bold ${item.day < 0 ? 'text-red-600' : 'text-slate-800'}`}>{item.day < 0 ? '일차 칸 부족' : `${item.day + 1}일차`}</span>
                                  {item.date ? ` (${dotMonthDay(item.date)})` : ''} {item.names.join('·')}
                                </span>
                              ))}
                            </div>
                          </td>
                          <td className="p-2 text-right">
                            <button type="button" onClick={() => applySheetGroupToSamplingLog(group)} className="px-2.5 py-1 text-[11px] font-bold rounded bg-orange-600 text-white border border-orange-700 hover:bg-orange-700">통합시료채취기록부에 옮기기</button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })()}

          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <h2 className="ds-sec-title">
              <span className="ds-sec-num">2</span>
              채취일 및 현장기상 <span className="text-xs font-normal text-slate-500">(최대 4일)</span>
            </h2>
            <div className="mb-2 flex flex-wrap items-center gap-2 text-xs text-slate-600">
              <span className="font-bold">날씨 위치</span>
              {weatherStationSelect}
              <span className="text-slate-500">채취일을 적고 오른쪽 "가져오기"를 누르면 기상·습도·풍향·풍속을 채웁니다 (기온·기압은 현장 측정값)</span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-xs text-center border-collapse">
                <thead>
                  <tr className="bg-orange-50 text-slate-700">
                    <th className="p-2 border border-slate-200">일차</th><th className="p-2 border border-slate-200">채취일</th><th className="p-2 border border-slate-200">기상</th>
                    <th className="p-2 border border-slate-200">기온(℃)</th><th className="p-2 border border-slate-200">습도(%)</th><th className="p-2 border border-slate-200">기압(mmHg)</th>
                    <th className="p-2 border border-slate-200">풍향</th><th className="p-2 border border-slate-200">풍속(m/s)</th>
                    <th className="p-2 border border-slate-200">기상청</th>
                  </tr>
                </thead>
                <tbody>
                  {log.days.map((day, idx) => (
                    <tr key={`log-day-${idx}`}>
                      <td className="p-1 border border-slate-200 font-bold">{idx + 1}일차</td>
                      <td className="p-1 border border-slate-200"><input type="date" name={`log-day-${idx}-date`} value={day.date} onChange={(e) => updateSamplingLogDay(idx, 'date', e.target.value)} className={cellInput} /></td>
                      <td className="p-1 border border-slate-200"><input type="text" value={day.weather} onChange={(e) => updateSamplingLogDay(idx, 'weather', e.target.value)} className={cellInput} placeholder="맑음" /></td>
                      <td className="p-1 border border-slate-200"><input type="number" step="0.1" value={day.temp} onChange={(e) => updateSamplingLogDay(idx, 'temp', e.target.value)} className={cellInput} /></td>
                      <td className="p-1 border border-slate-200"><input type="number" step="1" value={day.humidity} onChange={(e) => updateSamplingLogDay(idx, 'humidity', e.target.value)} className={cellInput} /></td>
                      <td className="p-1 border border-slate-200"><input type="number" step="1" value={day.pressure} onChange={(e) => updateSamplingLogDay(idx, 'pressure', e.target.value)} className={cellInput} /></td>
                      <td className="p-1 border border-slate-200"><input type="text" value={day.windDir} onChange={(e) => updateSamplingLogDay(idx, 'windDir', e.target.value)} className={cellInput} placeholder="북서" /></td>
                      <td className="p-1 border border-slate-200"><input type="number" step="0.1" value={day.windSpeed} onChange={(e) => updateSamplingLogDay(idx, 'windSpeed', e.target.value)} className={cellInput} /></td>
                      <td className="p-1 border border-slate-200">
                        <button type="button" onClick={() => applyKmaWeatherToLogDay(idx)} disabled={weatherBusy || !day.date} className="px-2 py-1 rounded border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 font-bold text-[11px] whitespace-nowrap disabled:opacity-40">가져오기</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <h2 className="ds-sec-title">
              <span className="ds-sec-num">3</span>
              시료채취자
            </h2>
                <div className="flex flex-wrap items-center gap-2 mb-2">
                  <span className="text-[10px] text-slate-500">명단은 프로그램에 저장됩니다. 일차마다 참여한 사람을 눌러 고르세요 (일차당 {SAMPLING_LOG_STAFF_MAX}명까지, 일차별 시트에는 앞의 5명).</span>
                </div>
                <div className="flex flex-wrap items-center gap-2 mb-3">
                  <input type="text" name="staff-rank" value={staffDraft.rank} onChange={(e) => setStaffDraft((prev) => ({ ...prev, rank: e.target.value }))} className={`${logInput} w-32`} placeholder="직급 (예: 전문위원)" />
                  <input type="text" name="staff-name" value={staffDraft.name} onChange={(e) => setStaffDraft((prev) => ({ ...prev, name: e.target.value }))} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); addStaffMember(); } }} className={`${logInput} w-32`} placeholder="이름" />
                  <button type="button" onClick={addStaffMember} className="px-3 py-1.5 text-[11px] font-bold bg-orange-600 text-white rounded border border-orange-700">명단에 추가</button>
                  {staffList.length === 0 && <span className="text-[11px] text-slate-400">등록된 사람이 없습니다.</span>}
                  {staffList.map((member) => (
                    <span key={`staff-${member.name}`} className="inline-flex items-center gap-1 px-2 py-1 rounded-full border border-slate-300 bg-slate-50 text-[11px] text-slate-700">
                      {member.rank && <span className="text-slate-500">{member.rank}</span>}
                      <span className="font-bold">{member.name}</span>
                      <button type="button" onClick={() => saveStaffList(staffList.filter((item) => item.name !== member.name))} className="text-red-500 font-bold" title="명단에서 삭제" aria-label={`${member.name} 명단에서 삭제`}>×</button>
                    </span>
                  ))}
                </div>
                <div className="space-y-1.5">
                  {log.days.map((day, dayIdx) => {
                    const picked = Array.isArray(log.staffByDay?.[dayIdx]) ? log.staffByDay[dayIdx] : [];
                    if (dayIdx > 0 && !day.date && picked.length === 0) return null;
                    // 명단에서 지운 사람도 이 기록부에 골라 둔 것은 보여 준다
                    const members = [...staffList, ...picked.filter((item) => !staffList.some((m) => m.name === item.name))];
                    return (
                      <div key={`staff-day-${dayIdx}`} className="flex flex-wrap items-center gap-1.5">
                        <span className="w-28 text-[11px] font-bold text-slate-700">{dayIdx + 1}일차{day.date ? ` (${dotMonthDay(day.date)})` : ''}</span>
                        {members.length === 0 && <span className="text-[11px] text-slate-400">위에서 명단을 먼저 추가하세요.</span>}
                        {members.map((member) => {
                          const on = picked.some((item) => item.name === member.name);
                          return (
                            <button key={`staff-day-${dayIdx}-${member.name}`} type="button" onClick={() => toggleSamplingLogStaff(dayIdx, member)} aria-pressed={on}
                              className={`px-2 py-1 rounded-full border text-[11px] font-bold ${on ? 'bg-orange-600 text-white border-orange-700' : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'}`}>
                              {member.rank ? `${member.rank} ` : ''}{member.name}
                            </button>
                          );
                        })}
                        <span className="text-[10px] text-slate-400">{picked.length}명</span>
                      </div>
                    );
                  })}
                </div>
          </div>

          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <h2 className="ds-sec-title">
              <span className="ds-sec-num">4</span>
              물질별 채취 기록 <span className="text-xs font-normal text-slate-500">(의뢰 표시한 물질만 추출)</span>
              <span className="ml-auto flex items-center gap-1">
                {(() => {
                  const pill = (active) => `px-2.5 py-1 rounded-full text-[11px] font-bold border ${active ? 'bg-orange-600 text-white border-orange-700' : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'}`;
                  // 그 일차에 의뢰한 물질 수 (비소 가스상처럼 다른 줄과 한 번에 채취하는 줄은 따로 세지 않는다)
                  const requestedOfDay = (dayIdx) => SAMPLING_LOG_SUBSTANCES.filter((sub) => !sub.sameAs && log.rows[String(sub.row)]?.requested && Number(log.rows[String(sub.row)].dayIndex) === dayIdx);
                  // 쓰는 일차(날짜를 적었거나 그 일차에 의뢰한 줄이 있는 일차)가 둘 이상일 때만 일차별 단추를 보여 준다
                  const usedDays = log.days.map((day, dayIdx) => dayIdx).filter((dayIdx) => log.days[dayIdx]?.date || requestedOfDay(dayIdx).length > 0);
                  const dayButtons = log.days.map((day, dayIdx) => dayIdx).filter((dayIdx) => (usedDays.length >= 2 && usedDays.includes(dayIdx)) || samplingLogDayOnly === dayIdx);
                  return (
                    <>
                      <button type="button" onClick={() => { setSamplingLogRequestedOnly(false); setSamplingLogDayOnly(null); }} className={pill(!samplingLogRequestedOnly && samplingLogDayOnly === null)}>전체</button>
                      <button type="button" onClick={() => { setSamplingLogRequestedOnly(true); setSamplingLogDayOnly(null); }} className={pill(samplingLogRequestedOnly && samplingLogDayOnly === null)}>의뢰만 보기 ({logStats.requestedCount})</button>
                      {dayButtons.map((dayIdx) => (
                        <button key={`day-only-${dayIdx}`} type="button" onClick={() => setSamplingLogDayOnly(dayIdx)} className={pill(samplingLogDayOnly === dayIdx)} title={`${dayIdx + 1}일차에 의뢰한 물질만 봅니다`}>{dayIdx + 1}일차만 보기 ({countSpecies(requestedOfDay(dayIdx), log)})</button>
                      ))}
                    </>
                  );
                })()}
              </span>
            </h2>
            {/* 약어 색(채취 방법)·회색 칸의 뜻은 표 위에 따로 적지 않고, 약어나 회색 칸에 마우스를 올리면 보인다 */}
            <StickyScrollX className="overflow-x-auto max-h-[70vh] overflow-y-auto rounded-lg border border-slate-200">
              {/* 칸 너비는 기본 창 크기(1280)에서 옆으로 밀지 않고도 다 보이게 맞췄다 */}
              <table className="sp-pin-table sp-log-table w-full text-[11px] text-center border-collapse min-w-[1000px]">
                <thead className="sticky z-10" style={{ top: 'var(--sp-pin-top, 0px)' }}>
                  <tr className="bg-slate-800 text-white">
                    <th className="sp-pin-0 bg-slate-800 p-2 border border-slate-700 w-10">의뢰</th>
                    <th className="sp-pin-1 bg-slate-800 p-2 border border-slate-700 text-left min-w-[120px]">물질명</th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[100px]">일차</th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[106px]">시작</th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[106px]">종료</th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[64px]">시작값</th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[64px]">종료값</th>
                    <th className="px-1 py-2 border border-slate-700 bg-orange-700 min-w-[50px]">채취유량<span className="sp-th-unit">(L)</span></th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[44px]">온도<span className="sp-th-unit">(℃)</span></th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[50px]">압력<span className="sp-th-unit">(mmH2O)</span></th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[62px]">흡입<span className="sp-th-unit">속도</span></th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[46px]">목표<span className="sp-th-unit">(L)</span></th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[68px]">소요<span className="sp-th-unit">(min)</span></th>
                    <th className="px-1 py-2 border border-slate-700 min-w-[52px]">검사<span className="sp-th-unit">기간</span></th>
                    <th className="px-1 py-2 border border-slate-700">시료번호</th>
                  </tr>
                </thead>
                <tbody>
                  {SAMPLING_LOG_GROUPS.map((group) => {
                    const members = SAMPLING_LOG_SUBSTANCES.filter((sub) => group.kinds.includes(sub.kind));
                    const visible = samplingLogDayOnly !== null
                      ? members.filter((sub) => log.rows[String(sub.row)]?.requested && Number(log.rows[String(sub.row)].dayIndex) === samplingLogDayOnly)
                      : samplingLogRequestedOnly ? members.filter((sub) => log.rows[String(sub.row)]?.requested) : members;
                    // 줄 수가 아니라 물질 수로 센다 (비소 입자상·가스상은 한 물질)
                    const requestedInGroup = countSpecies(members.filter((sub) => log.rows[String(sub.row)]?.requested), log);
                    const speciesInGroup = countSpecies(members);
                    if ((samplingLogRequestedOnly || samplingLogDayOnly !== null) && visible.length === 0) return null;
                    return (
                      <React.Fragment key={`log-group-${group.id}`}>
                        <tr className={`${SAMPLING_LOG_GROUP_HEADER[group.color]} border-y`}>
                          <td colSpan={15} className="p-1.5 text-left">
                            <div className="sp-pin-group flex flex-wrap items-center gap-2">
                              <span className="font-black text-xs">{group.title}</span>
                              <span className="text-[10px] opacity-70">{group.note}</span>
                              <span className="px-1.5 py-0.5 rounded-full bg-white/80 border border-current/20 text-[10px] font-bold">{requestedInGroup}/{speciesInGroup} 의뢰</span>
                              <span className="flex gap-1">
                                <button type="button" onClick={() => setGroupRequested(group, true)} className="px-2 py-0.5 rounded border border-current/30 bg-white/70 text-[10px] font-bold hover:bg-white">전체 의뢰</button>
                                <button type="button" onClick={() => setGroupRequested(group, false)} className="px-2 py-0.5 rounded border border-current/30 bg-white/70 text-[10px] font-bold hover:bg-white">해제</button>
                              </span>
                            </div>
                          </td>
                        </tr>
                        {visible.map((sub) => {
                          const row = log.rows[String(sub.row)];
                          const on = row.requested;
                          const volume = calcSamplingLogVolume(logForCalc, sub);
                          const isMeter = samplingLogUsesMeter(sub);
                          // 엑셀 양식에서 회색으로 칠해 둔 칸 = 적지 않는 칸 → 화면에서도 아무것도 없는 회색 칸으로 둔다 (엑셀에도 적지 않는다)
                          //  - 가스미터 온도·압력: 가스 샘플러(흡수액)로 채취하는 줄만 적는다. 먼지·금속·수은·VOCs·분석기 줄은 회색
                          //  - 분석기로 현장측정하는 줄(황산화물·질소산화물·일산화탄소·총탄화수소): 가스미터 값·채취유량·흡입속도·목표도 회색
                          const usesGasMeter = samplingLogUsesGasMeter(sub, row);
                          const grayTd = <td className="p-1 border border-slate-200 sp-skip" title="엑셀 양식에서 회색인 칸입니다. 적지 않습니다." />;
                          const timeDone = on && row.start && row.end;
                          return (
                            <tr key={`log-row-${sub.row}`} className={`sp-log-row ${on ? 'bg-orange-50/60' : 'text-slate-500'}`}>
                              <td className={`sp-pin-0 p-1 border border-slate-200 ${on ? 'bg-orange-50' : 'bg-white'}`}>
                                <input type="checkbox" name={`log-row-${sub.row}-requested`} checked={on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'requested', e.target.checked)} className="w-4 h-4" />
                              </td>
                              <td className={`sp-pin-1 p-1 border border-slate-200 text-left ${on ? 'bg-orange-50' : 'bg-white'}`}>
                                {/* 이름 칸은 어느 줄이나 두 줄 안에 들어가게 짠다 (줄 높이를 모두 같게 하려고):
                                    윗줄 = 이름·완료 표시, 아랫줄 = 약어와 고르는 것(채취 기구·알데하이드 종). 고를 것이 없는 줄은 약어도 윗줄에 둔다 */}
                                {(() => {
                                  // 알데하이드 세 줄(1·2·3회차)은 모양을 같게: 윗줄 = 이름·회차, 아랫줄 = 약어 + 종.
                                  // 종은 1회차 줄에서 고르고(세 줄이 함께 바뀐다), 2·3회차 줄에는 고른 종을 글자로 보여 준다
                                  const isAldehyde = Array.isArray(sub.options);
                                  const firstOfSpecies = isAldehyde && getSamplingLogRowsOfSpecies(sub)[0].row === sub.row;
                                  const pickedSpecies = isAldehyde ? sub.options.filter((opt) => !Array.isArray(row.speciesSel) || row.speciesSel.includes(opt)) : [];
                                  const hasPick = Array.isArray(sub.collectors) || isAldehyde || String(sub.part || '').length > 4;
                                  // 알데히드 줄의 약어는 회차 번호를 뺀 'ALD'만 보인다 (회차는 이름 옆에 적혀 있다. 이름 칸이 두 줄을 넘지 않게)
                                  const badge = (
                                    <span className={`px-1.5 py-0.5 rounded border text-[10px] font-bold ${SAMPLING_LOG_KIND_BADGE[sub.kind]}`} title={SAMPLING_LOG_BADGE_LEGEND.find((item) => item.kind === (sub.kind === 'thc' ? 'analyzer' : sub.kind))?.text || ''}>{Array.isArray(sub.options) ? sub.code.replace(/-\d+$/, '') : sub.code}</span>
                                  );
                                  return (
                                    <div className="sp-log-name">
                                      <div className="sp-log-name-line">
                                        <span className={`font-bold ${on ? 'text-slate-900' : 'text-slate-500'}`}>{isAldehyde ? (on && pickedSpecies.length === 1 ? pickedSpecies[0] : '알데하이드') : (sub.species || sub.name)}</span>
                                        {sub.part && <span className="text-[10px] text-slate-500">{sub.part}</span>}
                                        {!hasPick && badge}
                                        {on && (
                                    <span className="sp-done-mark" data-done={timeDone ? '1' : '0'} title={timeDone ? '시각 입력 완료' : '시작/종료 시각 미입력'} aria-label={timeDone ? '시각 입력 완료' : '시작/종료 시각 미입력'}>{timeDone ? '✓' : ''}</span>
                                  )}
                                      </div>
                                      {hasPick && (
                                        <div className="sp-log-name-line">
                                          {badge}
                                          {Array.isArray(sub.collectors) && (
                                    <select
                                      value={row.collector || sub.collectorDefault || sub.collectors[0]}
                                      disabled={!on}
                                      onChange={(e) => updateSamplingLogRow(String(sub.row), 'collector', e.target.value)}
                                      title="채취 기구"
                                      aria-label={`${sub.name} 채취 기구`}
                                      className="px-1 py-0.5 border border-slate-300 rounded text-[10px] font-semibold bg-white disabled:bg-slate-50 disabled:text-slate-400"
                                    >
                                      {/* 단추 크기를 물질마다 같게 하려고 짧은 이름을 쓴다 (흡수액은 가스 샘플러로 채취한다는 설명을 마우스를 올리면 보이게) */}
                                      {sub.collectors.map((name) => <option key={name} value={name} title={SAMPLING_LOG_COLLECTOR_LABEL[name] || name}>{name === '흡수액' ? '흡수액' : (SAMPLING_LOG_COLLECTOR_LABEL[name] || name)}</option>)}
                                    </select>
                                  )}
                                          {isAldehyde && !firstOfSpecies && (
                                            <span className={`text-[10px] font-semibold ${on ? 'text-slate-600' : 'text-slate-400'}`} title="종은 1회차 줄에서 고릅니다">{pickedSpecies.map((opt) => SAMPLING_LOG_SPECIES_SHORT[opt] || opt).join(' · ')}</span>
                                          )}
                                          {firstOfSpecies && (
                                    <span className="flex items-center gap-1.5">
                                      {sub.options.map((opt) => {
                                        const picked = Array.isArray(row.speciesSel) ? row.speciesSel.includes(opt) : true;
                                        return (
                                          <label key={opt} title={opt} className={`inline-flex items-center gap-1 text-[10px] font-semibold ${on ? 'text-slate-700' : 'text-slate-400'}`}>
                                            <input
                                              type="checkbox"
                                              checked={on && picked}
                                              disabled={!on}
                                              onChange={(e) => {
                                                const current = Array.isArray(row.speciesSel) ? row.speciesSel : [...sub.options];
                                                const next = e.target.checked ? sub.options.filter((o) => o === opt || current.includes(o)) : current.filter((o) => o !== opt);
                                                updateSamplingLogRow(String(sub.row), 'speciesSel', next.length > 0 ? next : [opt]);
                                              }}
                                              className="w-3.5 h-3.5"
                                            />
                                            {SAMPLING_LOG_SPECIES_SHORT[opt] || opt}
                                          </label>
                                        );
                                      })}
                                    </span>
                                )}
                                        </div>
                                      )}
                                    </div>
                                  );
                                })()}
                              </td>
                              <td className="p-1 border border-slate-200">
                                <div className="flex items-center gap-1">
                                  <select value={row.dayIndex} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'dayIndex', parseInt(e.target.value, 10))} className={`${cellInput} min-w-0 sp-day`}
                                    title={log.days[row.dayIndex]?.date ? `${Number(row.dayIndex) + 1}일차 (${dotDate(log.days[row.dayIndex].date)})` : `${Number(row.dayIndex) + 1}일차`}>
                                    {log.days.map((day, idx) => <option key={idx} value={idx} title={day.date || undefined}>{idx + 1}일차</option>)}
                                  </select>
                                  {/* 중금속·VOCs 묶음의 줄: 이 줄만 다른 일차로 둘 수 있다 (암모니아·알데하이드는 언제나 같은 일차라 단추가 없다) */}
                                  {on && canSamplingLogDayAlone(sub.row) && (
                                    <button type="button" onClick={() => updateSamplingLogRow(String(sub.row), 'dayAlone', !row.dayAlone)} aria-pressed={Boolean(row.dayAlone)}
                                      title={row.dayAlone ? '이 줄만 다른 일차로 두는 중입니다. 다시 누르면 묶음의 일차를 따릅니다.' : '누르면 이 줄만 다른 일차로 둘 수 있습니다. (누르지 않으면 묶음의 의뢰한 줄이 모두 같이 바뀝니다)'}
                                      className={`sp-alone shrink-0 px-1.5 py-1 rounded border text-[10px] font-bold whitespace-nowrap ${row.dayAlone ? 'bg-orange-600 text-white border-orange-700' : 'bg-white text-slate-500 border-slate-300 hover:bg-slate-50'}`}>따로</button>
                                  )}
                                </div>
                              </td>
                              <td className="p-1 border border-slate-200">
                                <div className="flex items-center gap-1">
                                  <input type="time" value={row.start} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'start', e.target.value)} className={`${cellInput} min-w-0 sp-time`} style={{ width: '80px', minWidth: '80px', paddingLeft: '1px', paddingRight: '1px', fontSize: '12.5px' }} />
                                  <button type="button" disabled={!on} className={`${NOW_BUTTON_CLASS} sp-now`} title="지금 시각 넣기" onClick={() => { unsavedRef.current = true; updateSamplingLogRow(String(sub.row), 'start', nowClock()); }}>지금</button>
                                </div>
                              </td>
                              <td className="p-1 border border-slate-200">
                                <div className="flex items-center gap-1">
                                  <input type="time" value={row.end} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'end', e.target.value)} className={`${cellInput} min-w-0 sp-time`} style={{ width: '80px', minWidth: '80px', paddingLeft: '1px', paddingRight: '1px', fontSize: '12.5px' }} />
                                  <button type="button" disabled={!on} className={`${NOW_BUTTON_CLASS} sp-now`} title="지금 시각 넣기" onClick={() => { unsavedRef.current = true; updateSamplingLogRow(String(sub.row), 'end', nowClock()); }}>지금</button>
                                </div>
                              </td>
                              {isMeter ? <td className="p-1 border border-slate-200"><input type="number" step="0.01" value={row.meterStart} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'meterStart', e.target.value)} className={cellInput} /></td> : grayTd}
                              {isMeter ? <td className="p-1 border border-slate-200"><input type="number" step="0.01" value={row.meterEnd} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'meterEnd', e.target.value)} className={cellInput} /></td> : grayTd}
                              {isMeter ? <td className={`p-1 border border-slate-200 font-black ${on && Number.isFinite(volume) ? 'text-orange-800 bg-orange-100/70' : ''}`}>{on && Number.isFinite(volume) ? roundFinal(volume, samplingLogVolumeDigits(sub).calc, samplingLogVolumeDigits(sub).show) : '-'}</td> : grayTd}
                              {usesGasMeter ? <td className="p-1 border border-slate-200"><input type="number" step="0.1" value={row.temp} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'temp', e.target.value)} className={cellInput} /></td> : grayTd}
                              {usesGasMeter ? <td className="p-1 border border-slate-200"><input type="number" step="0.1" value={row.pressureH2O} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'pressureH2O', e.target.value)} className={cellInput} /></td> : grayTd}
                              {isMeter ? <td className="p-1 border border-slate-200"><input type="text" value={row.suctionRate} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'suctionRate', e.target.value)} className={`${cellInput} sp-plan`} title={row.suctionRate || undefined} /></td> : grayTd}
                              {isMeter ? <td className="p-1 border border-slate-200"><input type="text" value={row.targetVolume} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'targetVolume', e.target.value)} className={`${cellInput} sp-plan`} title={row.targetVolume || undefined} /></td> : grayTd}
                              <td className="p-1 border border-slate-200"><input type="text" value={row.duration} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'duration', e.target.value)} className={`${cellInput} sp-plan`} title={row.duration || undefined} /></td>
                              <td className="p-1 border border-slate-200"><input type="text" value={row.testPeriod} disabled={!on} onChange={(e) => updateSamplingLogRow(String(sub.row), 'testPeriod', e.target.value)} className={`${cellInput} sp-plan`} title={row.testPeriod || undefined} /></td>
                              <td className="sp-log-no p-1 border border-slate-200 text-[10px] font-mono text-slate-600 whitespace-nowrap">{on ? buildSamplingLogSampleNo(log, sub) : ''}</td>
                            </tr>
                          );
                        })}
                      </React.Fragment>
                    );
                  })}
                  {(samplingLogRequestedOnly || samplingLogDayOnly !== null) && !SAMPLING_LOG_SUBSTANCES.some((sub) => log.rows[String(sub.row)]?.requested && (samplingLogDayOnly === null || Number(log.rows[String(sub.row)].dayIndex) === samplingLogDayOnly)) && (
                    <tr><td colSpan={15} className="p-6 text-center text-xs text-slate-500">{samplingLogDayOnly !== null ? `${samplingLogDayOnly + 1}일차에 의뢰한 물질이 없습니다.` : '의뢰 표시한 물질이 없습니다.'}</td></tr>
                  )}
                </tbody>
              </table>
            </StickyScrollX>
          </div>

          {/* 저장·새 기록지 버튼 줄: 화면 아래에 붙어 스크롤해도 따라온다 */}
          <div className="ds-actionbar flex items-center justify-center gap-4 mt-8 pb-8 border-b-2 border-slate-200 border-dashed">
            <button type="button" onClick={resetSamplingLogForm} className="px-8 py-3.5 bg-white border border-slate-300 text-slate-700 font-bold rounded-xl hover:bg-slate-50 transition-colors shadow-sm">
              새 기록지 작성
            </button>
            <button type="button" onClick={() => exportSamplingLogExcel(null)} className="px-8 py-3.5 bg-white border border-orange-300 text-orange-800 font-bold rounded-xl hover:bg-orange-50 transition-colors shadow-sm">
              현재 내용 엑셀로 추출
            </button>
            <button type="button" onClick={handleSaveSamplingLog} className="px-8 py-3.5 text-white font-bold rounded-xl transition-colors shadow-md bg-orange-600 hover:bg-orange-700">
              기록부 데이터 저장
            </button>
          </div>

          <div className="bg-white p-6 rounded-2xl shadow-sm mt-8 text-slate-800 border border-slate-200">
            <div className="flex flex-col md:flex-row justify-between items-center mb-6 gap-4 border-b border-slate-200 pb-4">
              <h2 className="text-lg font-bold text-slate-900">저장된 종합 리포트 ({displayUserNameWithFallback})</h2>
              <div className="flex items-center gap-2">
                <span className="text-[11px] text-slate-500 font-bold">선택 {sheetCheckedReportKeysValid.length}건</span>
                <button onClick={handleDeleteCheckedSheetReports} className="px-3 py-1.5 border border-red-300 text-red-600 bg-white hover:bg-red-50 font-bold rounded-lg text-xs">선택 삭제</button>
                <button onClick={handleExportSelectedTemplateExcel} className="px-3 py-1.5 text-white font-bold rounded-lg text-xs bg-orange-600 hover:bg-orange-700">선택 항목 엑셀로 추출</button>
              </div>
            </div>
            {/* 다른 기록부 창처럼 저장된 것을 모두 보여 준다 (통합시료채취기록부만이 아니라 먼지·금속·수은·PAHs·유량도) */}
            {savedData.length > 0 && renderReportSearch(savedData.length, savedDataShown.length)}
            {renderReportGroupTable({
              groups: groupSheetReportsForLog(savedDataShown, resolveReportSheetId, null, { includeBlank: true }),
              checkedSet: sheetCheckedReportKeySet,
              toggleCheck: toggleSheetReportCheck,
              allChecked: isAllSheetReportsChecked,
              toggleAll: toggleSheetAllReportChecks,
              emptyText: reportSearchWords.length ? '찾는 말에 맞는 리포트가 없습니다.' : '저장된 리포트가 없습니다.',
            })}
          </div>
      </>
    );
  };

  // 통합시료채취기록부(다른 창에서 적고 있는 것 포함)에 적어 둔 값을 지금 기록부로 옮긴다
  const importSamplingLogToSheet = (pickedDayIndex = null) => {
    const sheetId = selectedSheet || 'dust';
    const hasText = (v) => String(v ?? '').trim() !== '';
    let log = sanitizeSamplingLog(samplingLogData);
    // 지금 적고 있는 통합시료채취기록부에 날짜를 적은 일차가 없으면, 같은 사업장으로 저장해 둔 통합시료채취기록부(가장 최근 것)를 쓴다
    if (!log.days.some((day) => hasText(day?.date)) && hasText(formData.company)) {
      const saved = [...savedData].sort((x, y) => String(y?.savedAt || '').localeCompare(String(x?.savedAt || '')))
        .find((item) => item?.samplingLog && resolveReportSheetId(item) === 'samplinglog' && normalizeSiteName(item.samplingLog.company) === normalizeSiteName(formData.company)
          && (item.samplingLog.days || []).some((day) => hasText(day?.date)));
      if (saved) log = sanitizeSamplingLog(saved.samplingLog);
    }
    // 채취일이 이틀 이상이면 며칠차 값을 가져올지 먼저 묻는다 (하루뿐이면 묻지 않고 그 일차)
    const datedDays = log.days.map((day, index) => ({ ...day, index })).filter((day) => hasText(day.date));
    const picked = Number.isInteger(pickedDayIndex) ? pickedDayIndex : null;
    if (picked === null && datedDays.length >= 2) { setLogDayPicker({ days: datedDays }); return; }
    const forcedDay = picked !== null ? picked : (datedDays.length === 1 ? datedDays[0].index : null);
    const { patch, rowKey, dayIndex } = buildReportValuesFromSamplingLog(log, sheetId, formData.date, forcedDay);
    // 샘플러(장비 프리셋)는 프리셋에 있는 것만 (보정계수·오리피스 계수도 함께 바뀐다). 유량 기록부에도 장비 프리셋 칸이 있다
    const sampler = patch.samplerId ? samplers.find((item) => String(item.id) === String(patch.samplerId)) : null;
    if (!sampler) delete patch.samplerId;
    // 대기 온도·대기압이 지금 적고 있는 통합시료채취기록부에 없으면, 저장해 둔 것에서 찾는다 (날짜별로 다를 수 있으므로 같은 날짜 것만):
    //  ① 같은 사업장의 저장된 통합시료채취기록부에서 그 날짜의 일차  ② 같은 사업장·배출구·날짜로 저장한 다른 기록부(먼지·금속·수은·PAHs·유량)
    const siteWeatherFrom = {};
    {
      const text = (v) => String(v ?? '').trim();
      const date = text(patch.date || formData.date);
      const company = normalizeSiteName(patch.company || formData.company);
      const location = normalizeSiteName(patch.location || formData.location);
      const fill = (field, value, from) => { if (!patch[field] && !text(formData[field]) && text(value)) { patch[field] = text(value); siteWeatherFrom[field] = from; } };
      if (date && company && (!patch.atmTemp || !patch.atmPressure)) {
        const recent = [...savedData].sort((x, y) => String(y?.savedAt || '').localeCompare(String(x?.savedAt || '')));
        recent.filter((item) => item?.samplingLog && resolveReportSheetId(item) === 'samplinglog' && normalizeSiteName(item.samplingLog.company) === company).forEach((item) => {
          const day = (item.samplingLog.days || []).find((d) => text(d?.date) === date);
          if (day) { fill('atmTemp', day.temp, '저장된 통합시료채취기록부'); fill('atmPressure', day.pressure, '저장된 통합시료채취기록부'); }
        });
        recent.filter((item) => LOG_SOURCE_SHEETS.includes(resolveReportSheetId(item)) && text(item?.date) === date && normalizeSiteName(item?.company) === company
          && (!location || !normalizeSiteName(item?.location) || normalizeSiteName(item.location) === location)).forEach((item) => {
          const from = `저장된 ${item.sheetTitle || '기록부'}`;
          fill('atmTemp', item.atmTemp, from); fill('atmPressure', item.atmPressure, from);
        });
      }
    }
    const labels = {
      company: '사업장명', location: '배출구명', date: '측정 일자', samplingStartTime: '채취 시작', samplingEndTime: '채취 종료',
      atmTemp: '대기 온도', atmPressure: '대기압', samplerId: '장비 프리셋(샘플러)',
    };
    const changed = Object.keys(patch).filter((field) => String(formData[field] ?? '') !== patch[field]);
    if (Object.keys(patch).length === 0) {
      alert('통합시료채취기록부에 옮길 값이 없습니다.\n통합시료채취기록부에서 사업장명·채취일·현장기상·시각을 먼저 적어 주세요.');
      return;
    }
    if (changed.length === 0) {
      alert('통합시료채취기록부의 값과 이미 같습니다. 바뀐 것이 없습니다.');
      return;
    }
    // 이미 적어 둔 값이 바뀌는 칸은 먼저 알려 주고 묻는다
    const overwritten = changed.filter((field) => labels[field] && String(formData[field] ?? '').trim() !== '');
    if (overwritten.length > 0) {
      const lines = overwritten.map((field) => `· ${labels[field]}: ${field === 'samplerId' ? '(지금 고른 것)' : formData[field]} → ${field === 'samplerId' ? sampler.name : patch[field]}`);
      if (!window.confirm(`이미 적어 둔 값이 통합시료채취기록부의 값으로 바뀝니다.\n${lines.join('\n')}\n\n바꿀까요?`)) return;
    }
    setFormData(prev => ({
      ...prev,
      ...patch,
      ...(sampler ? { gasMeterFactor: sampler.yd, deltaHAt: sampler.dHAt } : {}),
    }));
    unsavedRef.current = true;
    const shown = changed.filter((field) => labels[field]).map((field) => `· ${labels[field]}: ${field === 'samplerId' ? sampler.name : patch[field]}`);
    const substance = rowKey ? SAMPLING_LOG_SUBSTANCES.find((item) => String(item.row) === rowKey) : null;
    const source = [
      substance ? `물질 줄: ${substance.species || substance.name}` : '물질 줄: 의뢰한 줄이 없어 시각은 옮기지 않았습니다',
      dayIndex >= 0 ? `${dayIndex + 1}일차의 날짜·현장기상` : '날짜를 적은 일차가 없어 날짜·현장기상은 옮기지 않았습니다',
    ];
    // 그 일차의 기온·기압 칸이 통합시료채취기록부에서 비어 있으면 넘어오지 않는다 → 왜 안 넘어왔는지 알려 준다
    const logDay = dayIndex >= 0 ? log.days[dayIndex] : null;
    const missing = [patch.atmTemp || String(formData.atmTemp ?? '').trim() ? '' : '대기 온도', patch.atmPressure || String(formData.atmPressure ?? '').trim() ? '' : '대기압'].filter(Boolean);
    const foundNote = Object.keys(siteWeatherFrom).length
      ? `\n\n※ ${[...new Set(Object.values(siteWeatherFrom))].map((from) => `${Object.keys(siteWeatherFrom).filter((field) => siteWeatherFrom[field] === from).map((field) => labels[field]).join('·')}: ${from}`).join(', ')}에서 가져왔습니다 (같은 사업장·같은 날짜).` : '';
    const missingNote = foundNote + (missing.length ? `\n\n※ ${missing.join('·')}은 옮기지 못했습니다. 통합시료채취기록부${logDay ? ` ${dayIndex + 1}일차` : ''}의 기온·기압 칸이 비어 있고, 같은 사업장·같은 날짜로 저장한 기록부에도 없습니다.` : '');
    alert(`통합시료채취기록부의 값을 옮겼습니다.\n${shown.join('\n')}\n\n(${source.join(' / ')})${missingNote}`);
  };

  const importSheetInfoToSamplingLog = () => {
    let source = { company: formData.company || '', location: formData.location || '', date: formData.date || '' };
    if (IS_POPUP_WINDOW || selectedSheet === 'samplinglog') {
      try {
        const raw = localStorage.getItem(STORAGE_KEYS.sheetContext);
        const parsed = raw ? JSON.parse(raw) : null;
        if (parsed && typeof parsed === 'object') {
          source = { company: String(parsed.company || ''), location: String(parsed.location || ''), date: String(parsed.date || '') };
        }
      } catch (error) {
        console.error('기록부 정보 읽기 실패:', error);
      }
    }
    if (!source.company && !source.location && !source.date) {
      alert('가져올 기록부 정보가 없습니다. 다른 창에서 기록부를 열고 사업장명·배출구·측정일자를 먼저 입력해주세요.');
      return;
    }
    setSamplingLogData(prev => ({
      ...prev,
      company: prev.company || source.company,
      stackName: prev.stackName || source.location,
      days: prev.days.map((day, idx) => (idx === 0 && !day.date && source.date ? { ...day, date: source.date } : day)),
    }));
  };

  // 기록부 화면 공통 배경(하늘·굴뚝 풍경): 화면에 고정되어 스크롤해도 끊기지 않음
  const renderSheetSkyScene = () => (
      <div className="pointer-events-none fixed inset-0 z-0 overflow-hidden opacity-[0.45]">
        {skyOrbClass && <div className={skyOrbClass} style={skyOrbStyle} />}
        {renderSkyDecor('sheet', 5)}
        {isNightSky && sceneStarsSheet.map((star) => (
          <span
            key={`sheet-${star.id}`}
            className="skyline-star"
            style={{
              left: star.left,
              top: star.top,
              width: `${star.size}px`,
              height: `${star.size}px`,
              '--twinkle-duration': `${star.duration}s`,
              '--twinkle-delay': `-${star.delay}s`,
            }}
          />
        ))}
        <div className="absolute bottom-0 left-0 right-0 h-[16rem] md:h-[19rem]">
          {renderSkylineSvg({ pal: skyTheme.pal, scope: 'sheet', compact: true, season: skySeason })}
        </div>
      </div>
  );

  if (selectedSheet === 'samplinglog') {
    return (
      <div className={`theme-samplinglog relative min-h-screen p-4 md:p-8 font-sans text-slate-800 ${activeTheme.selection}`} style={skyBgStyle}>
        <style>{SKYLINE_FLYER_CSS}</style>
        {activeTheme.pageTint && <div className={`pointer-events-none fixed inset-0 z-0 ${activeTheme.pageTint}`} />}
        {renderSheetSkyScene()}
        <div className="relative z-10 max-w-[1400px] mx-auto space-y-6 ds-page">
          <div className={`relative bg-white p-6 rounded-xl shadow-sm border-t-4 ${activeTheme.headerBorder} text-center`}>
            <h1 className="text-2xl font-black text-slate-900">
              <StackpilotWordmark className="h-[3rem] md:h-[4.2rem] w-auto select-none mx-auto" />
            </h1>
            <p className="ds-sheet-title">
              <span>통합시료채취기록부</span>
              <span className="ds-sheet-title-sub">사업장별 채취 물질과 가스미터 지시값 · 날짜별 시트로 추출</span>
            </p>
            <div className="mt-3 md:mt-0 md:absolute md:right-4 md:top-4 flex flex-wrap justify-center gap-2">
              <button type="button" onClick={importSheetInfoToSamplingLog} className="px-3 py-2 text-xs font-bold rounded-lg border border-orange-300 bg-orange-50 text-orange-800 hover:bg-orange-100" title="다른 창에서 열어 둔 기록부의 사업장명·배출구·측정일자를 비어 있는 칸에 채웁니다">
                현재 기록부 정보 가져오기
              </button>
              <button type="button" onClick={navigateToMenu} className="px-3 py-2 text-xs font-bold rounded-lg border border-slate-300 bg-white hover:bg-slate-50">
                {IS_POPUP_WINDOW ? '창 닫기' : '기록부 선택'}
              </button>
            </div>
          </div>
          {renderSamplingLogBody()}
        </div>
      </div>
    );
  }

  return (
    <div className={`theme-${selectedSheet} relative min-h-screen p-4 md:p-8 font-sans text-slate-800 ${activeTheme.selection}`} style={skyBgStyle}>
      <style>{SKYLINE_FLYER_CSS}</style>
      {selectedSheet !== 'dust' && <style>{THEME_OVERRIDE_CSS}</style>}
      {activeTheme.pageTint && <div className={`pointer-events-none fixed inset-0 z-0 ${activeTheme.pageTint}`} />}
      {renderSheetSkyScene()}
      <div className="max-w-7xl mx-auto space-y-6 relative z-10 ds-page">
        
        {/* 헤더 섹션 */}
        <div className={`bg-white p-6 rounded-xl shadow-md border-t-4 relative ${activeTheme.headerBorder}`}>
          <div className="flex flex-col items-center text-center">
            <h1 className="text-2xl font-black text-slate-900">
              <StackpilotWordmark className="h-[3rem] md:h-[4.2rem] w-auto select-none" />
            </h1>
            <p className="ds-sheet-title">
              <span>{activeSheet?.title || '먼지시료채취기록부'}</span>
              <span className="ds-sheet-title-sub">대기오염공정시험기준</span>
            </p>
          </div>
          <div className="mt-3 md:mt-0 md:absolute md:right-4 md:top-4 flex flex-wrap justify-center gap-2">
            {logDayPicker && typeof document !== 'undefined' && createPortal(
              <div className="fixed inset-0 z-[9999] bg-black/40 p-4 flex items-center justify-center" onClick={() => setLogDayPicker(null)}>
                <div className="w-full max-w-md rounded-2xl bg-white p-5 shadow-xl text-slate-800" onClick={(e) => e.stopPropagation()}>
                  <h3 className="text-base font-bold text-slate-900">며칠차 값을 가져올까요?</h3>
                  <p className="mt-1 text-xs text-slate-500">통합시료채취기록부에 채취일이 여러 날 적혀 있습니다. 이 기록부를 측정한 날을 고르세요.</p>
                  <div className="mt-3 flex flex-col gap-2">
                    {logDayPicker.days.map((day) => (
                      <button key={`pick-log-day-${day.index}`} type="button" onClick={() => { setLogDayPicker(null); importSamplingLogToSheet(day.index); }}
                        className="rounded-lg border border-orange-300 bg-orange-50 px-3 py-2 text-left text-sm hover:bg-orange-100">
                        <span className="font-bold text-orange-900">{day.index + 1}일차 · {dotDate(day.date)}</span>
                        <span className="ml-2 text-xs text-slate-600">{[day.weather, String(day.temp ?? '').trim() ? `${day.temp} ℃` : '기온 없음', String(day.pressure ?? '').trim() ? `${day.pressure} mmHg` : '기압 없음'].filter(Boolean).join(' · ')}</span>
                      </button>
                    ))}
                  </div>
                  <div className="mt-4 text-right"><button type="button" onClick={() => setLogDayPicker(null)} className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-sm font-bold text-slate-700 hover:bg-slate-50">취소</button></div>
                </div>
              </div>,
              document.body,
            )}
            <button type="button" onClick={() => importSamplingLogToSheet()} className="px-3 py-2 text-xs font-bold rounded-lg border border-orange-300 bg-orange-50 text-orange-800 hover:bg-orange-100" title="통합시료채취기록부에 적어 둔 사업장명·배출구명·채취일·시작/종료 시각·대기 온도·대기압·입자 샘플러를 이 기록부로 옮깁니다">
              통합기록부 값 가져오기
            </button>
            <button
              type="button"
              onClick={navigateToMenu}
              className="px-3 py-2 text-xs font-bold rounded-lg border border-slate-300 bg-white hover:bg-slate-50"
            >
              {IS_POPUP_WINDOW ? '창 닫기' : '기록부 선택'}
            </button>
          </div>
        </div>

        <div className="bg-white p-3 rounded-xl shadow-sm border border-slate-200 flex flex-col md:flex-row md:items-center md:justify-between gap-2">
          <p className="text-xs text-slate-600 ds-meta">
            <span className="ds-meta-user">{displayUserNameWithFallback}</span>
            <span className={isUserUnlocked ? 'ds-meta-ok' : 'ds-meta-warn'}>{isUserUnlocked ? '로그인됨' : '로그인 필요'}</span>
            <span className="ds-meta-dim">계정 설정은 첫 화면에서</span>
            <span className="ds-meta-dim" data-app-version>{APP_VERSION_LABEL}</span>
          </p>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <span className="text-[11px] font-bold text-slate-500">장비 프리셋 (노즐/샘플러/피토관)</span>
            <button
              type="button"
              onClick={saveAllEquipmentPresets}
              className="px-3 py-1.5 text-xs font-bold bg-emerald-600 text-white rounded-lg border border-emerald-700 hover:bg-emerald-700 inline-flex items-center gap-1"
            >
              <PresetSaveIcon />
              프리셋 저장하기
            </button>
          </div>
        </div>
        <SheetSectionNav scope={selectedSheet || 'sheet'} />

        <form onSubmit={handleSave} onKeyDown={handleFormKeyDown} className="space-y-6 ds-paper">
          
          {/* 섹션 1: 일반 사항 및 배출구 제원 */}
          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <h2 className="ds-sec-title">
              <span className="ds-sec-num">1</span>
              일반 사항 및 배출구 제원
            </h2>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div><label className="block text-xs font-bold text-slate-600 mb-1">측정 일자</label>
                <input type="date" name="date" value={formData.date} onChange={handleChange} className="date-input-fixed w-full h-10 p-2 bg-emerald-50/50 border border-emerald-200 rounded focus:ring-2 focus:ring-emerald-500 outline-none transition-colors" /></div>
              <div><label className="block text-xs font-bold text-slate-600 mb-1">사업장명</label>
                <input type="text" name="company" value={formData.company} onChange={handleChange} className="w-full h-10 p-2 bg-emerald-50/50 border border-emerald-200 rounded focus:ring-2 focus:ring-emerald-500 outline-none transition-colors" /></div>
              <div><label className="block text-xs font-bold text-slate-600 mb-1">배출구명 (위치)</label>
                <input type="text" name="location" value={formData.location} onChange={handleChange} className="w-full h-10 p-2 bg-emerald-50/50 border border-emerald-200 rounded focus:ring-2 focus:ring-emerald-500 outline-none transition-colors" /></div>
              <div><label className="block text-xs font-bold text-slate-600 mb-1">작성자</label>
                <input type="text" name="sampler" value={formData.sampler} onChange={handleChange} placeholder="예: 오설록" className="w-full h-10 p-2 bg-emerald-50/50 border border-emerald-200 rounded focus:ring-2 focus:ring-emerald-500 outline-none transition-colors" /></div>
            </div>
            {specOffer && (
              <div data-spec-offer className="mb-4 flex flex-col gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 md:flex-row md:items-center">
                <p className="flex-1 text-xs text-slate-800">
                  <span className="font-black">같은 사업장·배출구의 지난 기록({specOffer.from})에 굴뚝 제원이 있습니다.</span>{' '}
                  {specOffer.text}
                </p>
                <div className="flex shrink-0 gap-2">
                  <button type="button" onClick={applySpecOffer} className="px-3 py-1.5 rounded border font-bold text-xs" style={{ background: '#1e293b', borderColor: '#1e293b', color: '#fff' }}>제원 가져오기</button>
                  <button type="button" onClick={() => setSpecOfferClosed(specOfferKey)} className="px-3 py-1.5 rounded border border-slate-300 bg-white text-slate-700 font-bold text-xs">닫기</button>
                </div>
              </div>
            )}
            <div className="mb-4 flex flex-col gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 md:flex-row md:items-center">
              <label htmlFor="methodRev" className="shrink-0 text-xs font-bold text-slate-600">채취법 (먼지)</label>
              <select id="methodRev" name="methodRev" value={formData.methodRev || ''} onChange={handleChange} className="h-9 rounded border border-slate-300 bg-white px-2 text-sm md:w-72">
                <option value="">측정일 기준 자동 → {METHOD_REVISIONS.find((rev) => rev.id === methodRev)?.label}</option>
                {METHOD_REVISIONS.map((rev) => <option key={rev.id} value={rev.id}>{rev.label}</option>)}
              </select>
              <span className="text-[11px] leading-snug text-slate-500">{METHOD_REVISIONS.find((rev) => rev.id === methodRev)?.summary}. 화면 계산과 엑셀이 이 기준으로 나옵니다.</span>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 bg-emerald-50/30 p-4 rounded-lg border border-emerald-100">
              <div className="md:col-span-2"><label className="block text-xs font-bold text-slate-600 mb-1">대기 온도 (측정공 주변, ℃)</label>
                <input type="number" step="0.1" name="atmTemp" value={formData.atmTemp} onChange={handleChange} className="w-full p-2 border border-slate-300 rounded focus:ring-2 focus:ring-emerald-500 outline-none" /></div>
              <div className="md:col-span-2"><label className="block text-xs font-bold text-slate-600 mb-1">대기압 (측정공 주변, mmHg)</label>
                <input type="number" step="1" name="atmPressure" value={formData.atmPressure} onChange={handleChange} className="w-full p-2 border border-slate-300 rounded focus:ring-2 focus:ring-emerald-500 outline-none" /></div>
            </div>

            {/* 굴뚝 제원 (직경 산출) */}
            <div className="mt-4 grid grid-cols-1 md:grid-cols-4 gap-4 bg-emerald-50 p-4 rounded-lg border border-emerald-200">
              <div>
                <label className="block text-xs font-bold text-emerald-800 mb-1">총 측정 깊이 (m)</label>
                <input type="number" step="0.0001" name="totalStackDepth" value={formData.totalStackDepth} onChange={handleChange} placeholder="전체길이 (끝벽까지)"className="w-full p-2 border border-emerald-300 rounded focus:ring-2 focus:ring-emerald-500 bg-white outline-none" />
              </div>
              <div>
                <label className="block text-xs font-bold text-emerald-800 mb-1">플랜지 길이 (m)</label>
                <input type="number" step="0.0001" name="flangeLength" value={formData.flangeLength} onChange={handleChange} placeholder="외벽+플랜지 (설치 포함)"className="w-full p-2 border border-emerald-300 rounded focus:ring-2 focus:ring-emerald-500 bg-white outline-none" />
              </div>
              <div>
                <label className="block text-xs font-bold text-emerald-900 mb-1">{formData.stackShape === 'rect' ? '굴뚝 깊이 (삽입 방향 안치수, m)' : '순수 굴뚝 내경 (D, m)'}</label>
                <input type="number" step="0.0001" name="stackDiameter" value={formData.stackDiameter} onChange={handleChange} className="w-full p-2 border border-emerald-400 rounded focus:ring-2 focus:ring-emerald-500 bg-emerald-100 font-black text-emerald-900 outline-none" placeholder="자동계산 (총 깊이 - 플랜지)" />
              </div>
              <div>
                <label className="block text-xs font-bold text-emerald-900 mb-1">굴뚝 형태</label>
                <select name="stackShape" value={formData.stackShape || 'circle'} onChange={handleChange} className="w-full p-2 border border-emerald-400 rounded bg-white font-bold text-emerald-900 outline-none">
                  <option value="circle">원형</option>
                  <option value="rect">사각</option>
                </select>
              </div>
              {formData.stackShape !== 'rect' && (
                <div>
                  <label className="block text-xs font-bold text-emerald-900 mb-1">굴뚝 방향</label>
                  <select name="stackOrientation" value={formData.stackOrientation || 'vertical'} onChange={handleChange} className="w-full p-2 border border-emerald-400 rounded bg-white font-bold text-emerald-900 outline-none" title="측정공이 수직 굴뚝에 있으면 단면의 1/4(반경 하나)로 줄일 수 있고, 수평 굴뚝에 있으면 모든 측정점에서 측정합니다">
                    <option value="vertical">수직 (1/4 측정)</option>
                    <option value="horizontal">수평 (모든 측정점)</option>
                  </select>
                </div>
              )}
              {formData.stackShape === 'rect' && (
                <div>
                  <label className="block text-xs font-bold text-emerald-900 mb-1">측정점 줄이기</label>
                  <select name="rectReduce" value={formData.rectReduce || 'all'} onChange={handleChange} className="w-full p-2 border border-emerald-400 rounded bg-white font-bold text-emerald-900 outline-none" title="유속 분포가 비교적 대칭일 때만 줄일 수 있습니다. 수평 굴뚝에 측정공이 있으면 모든 측정점에서 측정합니다">
                    <option value="all">모든 측정점</option>
                    <option value="quarter">수직 굴뚝 (1/4)</option>
                    <option value="half">수평 덕트 (1/2)</option>
                  </select>
                </div>
              )}
              {formData.stackShape === 'rect' && (
                <div>
                  <label className="block text-xs font-bold text-emerald-900 mb-1">다른 변 길이 (측정공 쪽 벽 폭, m)</label>
                  <input type="number" step="0.0001" name="stackSide" value={formData.stackSide || ''} onChange={handleChange} className="w-full p-2 border border-emerald-400 rounded bg-white font-black text-emerald-900 outline-none" placeholder="예: 1.5" />
                </div>
              )}
              <div>
                <label className="block text-xs font-bold text-emerald-900 mb-1">단면적 (A, ㎡)</label>
                <input type="text" readOnly value={samplingPointsData ? samplingPointsData.area : ''} className="w-full p-2 border border-emerald-400 rounded bg-emerald-100 font-black text-emerald-900 outline-none" placeholder="자동계산" />
              </div>
            </div>

            {/* 굴뚝 내경에 따른 측정점 산출 패널 */}
            {samplingPointsData && (
              <div className="mt-4 bg-white p-4 rounded-lg border border-slate-200 shadow-sm">
                <div className="flex justify-between items-start mb-3">
                  <h3 className="text-sm font-bold text-slate-800">
                    측정점 위치 ({samplingPointsData.rect ? `사각 ${samplingPointsData.diameterLabel} · 측정공 ${samplingPointsData.lines}개 × ${samplingPointsData.perRadius}점 = ${samplingPointsData.total}점${samplingPointsData.cappedFrom ? ` (표 2대로는 ${samplingPointsData.cappedFrom}점 → 최대 20점에 맞춰 다시 나눔)` : ''}${samplingPointsData.reduced && samplingPointsData.reduced !== samplingPointsData.total ? ` → 줄여서 ${samplingPointsData.reduced}점` : ''}` : `내경 ${formData.stackDiameter} m · ${formData.stackOrientation === 'horizontal' ? `수평: 모든 측정점 ${samplingPointsData.isCenterOnly ? 1 : samplingPointsData.perRadius * 4}점 (직경 둘)` : `수직: 반경 하나 ${samplingPointsData.perRadius}점`}`})
                  </h3>
                  {samplingPointsData.isCenterOnly && (
                    <span className="bg-red-50 text-red-600 px-2 py-1 rounded text-xs font-bold animate-pulse border border-red-200">
                      단면적 0.25㎡ 이하 (단면중심 1점 측정)
                    </span>
                  )}
                </div>
                
                <div className="flex flex-col md:flex-row gap-4 items-start">
                  <figure className="shrink-0 flex flex-col items-center gap-1 m-0 px-1 md:w-60">
                    {/* 측정점 그림: 엑셀의 측정점 그림(ShowPic)과 같은 그림 */}
                    <img
                      src={traverseSvgDataUrl(samplingPointsData.rect
                        ? { kind: 'rect', n: samplingPointsData.perRadius, lines: samplingPointsData.lines, depth: parseFloat(formData.stackDiameter), side: samplingPointsData.side, reduce: samplingPointsData.reduceFactor, animate: !spMotionOff() }
                        : { kind: samplingPointsData.isCenterOnly ? 'center' : (formData.stackOrientation === 'horizontal' ? 'horizontal' : 'vertical'), n: samplingPointsData.perRadius, animate: !spMotionOff() })}
                      width="240" height="240" alt="측정점 위치 그림"
                    />
                    <figcaption className="mt-1 text-[11px] text-slate-700 text-center leading-snug">
                      {samplingPointsData.rect ? (
                        <>그림. 옆면 측정공 {samplingPointsData.lines}개 · 측정공마다 {samplingPointsData.perRadius}점<br />
                          <span className="text-slate-500"><span className="text-[#0a84ff]">●</span> 측정점 <span className="text-slate-400">○</span> 생략점</span></>
                      ) : (
                        <>그림. 측정공 1개당 측정점 위치 (반경당 {samplingPointsData.perRadius}점)<br />
                          <span className="text-slate-500"><span className="text-[#0a84ff]">●</span> 정방향 측정점 1~{samplingPointsData.perRadius} <span className="text-[#d70015]">○</span> 역방향(반대편) 1′~{samplingPointsData.perRadius}′</span></>
                      )}
                    </figcaption>
                  </figure>
                  <div className="flex-1 w-full overflow-x-auto bg-white rounded border border-slate-200">
                    <table className="w-full text-xs text-center border-collapse">
                      <thead>
                        <tr className="bg-slate-50 text-slate-700">
                          <th className="border-r border-b border-slate-200 p-2 whitespace-nowrap" rowSpan="2">삽입 깊이 (마킹 위치, cm)</th>
                          <th className="border-b border-slate-200 p-2 whitespace-nowrap" colSpan={Math.max(samplingPointsData.nearInsertion.length, samplingPointsData.farInsertion.length, 1)}>측정 포인트</th>
                        </tr>
                        <tr className="bg-slate-50 text-slate-700">
                          {Array.from({ length: Math.max(samplingPointsData.nearInsertion.length, samplingPointsData.farInsertion.length, 1) }, (_, i) => (
                            <th key={i} className="border-b border-l border-slate-200 p-1">{i + 1}번</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        <tr>
                          <td className="border-r border-b border-slate-200 p-2 font-bold text-slate-800 whitespace-nowrap bg-slate-50/50">
                            {samplingPointsData.rect ? '삽입 깊이' : '가까운 쪽 (정방향)'}<br/><span className="text-[9px] font-normal text-slate-600">{samplingPointsData.rect ? (samplingPointsData.keepDepth < samplingPointsData.perRadius ? (samplingPointsData.keepDepth === 1 ? '줄여서 1번만' : `줄여서 1~${samplingPointsData.keepDepth}번만`) : '옆면 측정공에서') : '기본 측정'}</span>
                          </td>
                          {Array.from({ length: Math.max(samplingPointsData.nearInsertion.length, samplingPointsData.farInsertion.length, 1) }, (_, i) => (
                            <td key={i} className="border-l border-b border-slate-200 p-2 font-black text-emerald-700 bg-white">
                              {samplingPointsData.nearInsertion[i] !== undefined ? `${samplingPointsData.nearInsertion[i]} cm` : ''}
                            </td>
                          ))}
                        </tr>
                        {!samplingPointsData.isCenterOnly && (
                          <tr>
                            <td className="border-r border-slate-200 p-2 font-bold text-red-700 whitespace-nowrap bg-red-50">
                              {samplingPointsData.rect ? '측정공 위치' : '깊은 쪽 (역방향)'}<br/><span className="text-[9px] font-normal text-red-500">{samplingPointsData.rect ? (samplingPointsData.keepPorts < samplingPointsData.lines ? (samplingPointsData.keepPorts === 1 ? '모서리에서 · 줄여서 1번만' : `모서리에서 · 줄여서 1~${samplingPointsData.keepPorts}번만`) : '모서리에서 (플랜지 제외)') : '반대편 측정공 대신 쓸 때'}</span>
                            </td>
                            {Array.from({ length: Math.max(samplingPointsData.nearInsertion.length, samplingPointsData.farInsertion.length, 1) }, (_, i) => (
                              <td key={i} className="border-l border-slate-200 p-2 font-black text-red-600 bg-red-50/50">
                                {samplingPointsData.farInsertion[i] !== undefined ? `${samplingPointsData.farInsertion[i]} cm` : ''}
                              </td>
                            ))}
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
                
              </div>
            )}

            {/* 누출시험 (양식 '누출시험' 시트). 유량측정기록부에는 없음 */}
            {!isFlowSheet && (() => {
              const leak = sanitizeLeakTest(formData.leakTest);
              const setLeak = (key, value) => setFormData(prev => ({ ...prev, leakTest: { ...sanitizeLeakTest(prev.leakTest), [key]: value } }));
              const diff = parseFloat(leak.meterAfter) - parseFloat(leak.meterBefore);
              return (
                <div className="mt-4 border border-slate-200 rounded-lg p-3">
                  <div className="flex flex-wrap items-center gap-x-4 gap-y-2">
                    <span className="text-sm font-bold text-slate-800 shrink-0">누출시험</span>
                    <span className="text-[11px] text-slate-500">진공 380 mmHg에서 5초간 유량계가 멈추면 O</span>
                    {LEAK_TEST_PARTS.map((part) => (
                      <label key={part.key} className="flex items-center gap-1.5 text-xs font-semibold text-slate-700">
                        {part.label}
                        <select value={leak[part.key]} onChange={(e) => setLeak(part.key, e.target.value)} className={`p-1 border rounded text-xs font-bold outline-none ${leak[part.key] === 'O' ? 'border-slate-300 text-emerald-700' : 'border-red-300 text-red-600'}`}>
                          <option value="O">O</option>
                          <option value="X">X</option>
                        </select>
                      </label>
                    ))}
                    {!isFlowSheet ? (
                      <label className="flex items-center gap-1.5 text-xs font-semibold text-slate-700">
                        가스미터(L) 전
                        <input type="number" step="0.1" value={leak.meterBefore} onChange={(e) => setLeak('meterBefore', e.target.value)} className="w-24 p-1 border border-slate-300 rounded text-center text-xs outline-none" />
                        후
                        <input type="number" step="0.1" value={leak.meterAfter} onChange={(e) => setLeak('meterAfter', e.target.value)} className="w-24 p-1 border border-slate-300 rounded text-center text-xs outline-none" />
                        <span className="text-slate-500 font-normal">차 {Number.isFinite(diff) ? diff.toFixed(2) : '-'}</span>
                      </label>
                    ) : (
                      <label className="flex items-center gap-1.5 text-xs font-semibold text-slate-700 flex-1 min-w-[200px]">
                        비고
                        <input type="text" value={leak.note} onChange={(e) => setLeak('note', e.target.value)} className="flex-1 p-1 border border-slate-300 rounded text-xs outline-none" />
                      </label>
                    )}
                  </div>
                </div>
              );
            })()}
          </div>

          {/* 섹션 2: 배출가스 조성 및 분자량 (가스분석기 자료) */}
          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <div className="flex flex-col md:flex-row md:items-center justify-between mb-4 border-b border-slate-200 pb-2">
              <h2 className="ds-sec-title is-inline">
                <span className="ds-sec-num">2</span>
                배출가스 조성 및 밀도
              </h2>
            </div>
            
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
               <div className="lg:col-span-2 overflow-x-auto">
                  <table className="w-full text-sm text-center border-collapse">
                    <thead>
                      <tr className="bg-teal-50 text-teal-800 border-b border-teal-200">
                        <th className="p-2 border-r border-teal-100 font-bold whitespace-nowrap">회차 (시간)</th>
                        <th className="p-2 border-r border-teal-100 font-bold">O₂ (%)</th>
                        <th className="p-2 border-r border-teal-100 font-bold">CO₂ (%)</th>
                        <th className="p-2 border-r border-teal-100 font-bold">CO (ppm)</th>
                        {/* NOx, SOx 위치 변경 적용됨 */}
                        <th className="p-2 border-r border-teal-100 font-bold">NOx (ppm)</th>
                        <th className="p-2 font-bold">SOx (ppm)</th>
                      </tr>
                    </thead>
                    <tbody>
                      {formData.gasAnalyzer.map((gas, idx) => (
                        <tr key={idx} className="hover:bg-slate-50 border-b border-slate-100">
                          <td className="p-2 border-r border-slate-100 font-medium text-slate-700 flex justify-center items-center gap-2">
                            <span className="whitespace-nowrap">{idx + 1}회차</span>
                            <input
                              type="time"
                              name={`gas-time-${idx}`}
                              autoComplete="off"
                              value={gas.time || ''}
                              onChange={(e) => handleGasAnalyzerChange(idx, 'time', e.target.value)}
                              className="w-24 p-1 border border-slate-300 rounded text-center text-xs outline-none focus:ring-2 focus:ring-teal-500"
                            />
                          </td>
                          <td className="p-1 border-r border-slate-100">
                            <input type="number" step="0.01" value={gas.o2} onChange={(e) => handleGasAnalyzerChange(idx, 'o2', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center outline-none focus:ring-2 focus:ring-teal-500" />
                          </td>
                          <td className="p-1 border-r border-slate-100">
                            <input type="number" step="0.01" value={gas.co2} onChange={(e) => handleGasAnalyzerChange(idx, 'co2', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center outline-none focus:ring-2 focus:ring-teal-500" />
                          </td>
                          <td className="p-1 border-r border-slate-100">
                            <input type="number" step="0.01" value={gas.co} onChange={(e) => handleGasAnalyzerChange(idx, 'co', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center outline-none focus:ring-2 focus:ring-teal-500" />
                          </td>
                          <td className="p-1 border-r border-slate-100">
                            <input type="number" step="0.01" value={gas.nox} onChange={(e) => handleGasAnalyzerChange(idx, 'nox', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center outline-none focus:ring-2 focus:ring-teal-500" />
                          </td>
                          <td className="p-1">
                            <input type="number" step="0.01" value={gas.sox} onChange={(e) => handleGasAnalyzerChange(idx, 'sox', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center outline-none focus:ring-2 focus:ring-teal-500" />
                          </td>
                        </tr>
                      ))}
                      <tr className="bg-slate-50 font-bold text-slate-800">
                        <td className="p-2 border-r border-slate-200">평균</td>
                        <td className="p-2 border-r border-slate-200 text-teal-600">{o2.toFixed(2)}</td>
                        <td className="p-2 border-r border-slate-200">{co2.toFixed(2)}</td>
                        <td className="p-2 border-r border-slate-200">{co.toFixed(2)}</td>
                        <td className="p-2 border-r border-slate-200">{nox.toFixed(2)}</td>
                        <td className="p-2">{sox.toFixed(2)}</td>
                      </tr>
                    </tbody>
                  </table>
               </div>
               
               <div className="lg:col-span-1 flex flex-col gap-4">
                 {/* O2 보정 계수 패널 */}
                 <div className="bg-white p-4 rounded-lg border border-teal-200 shadow-sm relative overflow-hidden">
                    <div className="absolute top-0 left-0 w-1.5 h-full bg-teal-500"></div>
                    <h3 className="text-xs font-bold text-teal-800 mb-3 border-b border-teal-100 pb-2">
                      산소(O₂) 보정 계수 산출
                    </h3>
                    <div className="flex justify-between items-center mb-2">
                       <div className="flex flex-col">
                         <span className="text-xs font-bold text-slate-700">표준 산소 농도 (O<sub>s</sub>, %)</span>
                         <span className="text-[9px] text-slate-500">보정 대상이 아니면 비워두세요</span>
                       </div>
                       <input type="number" step="0.1" name="standardO2" value={formData.standardO2} onChange={handleChange} className="w-20 p-1 border border-teal-300 rounded text-center text-sm font-black text-teal-700 bg-teal-50 focus:ring-2 focus:ring-teal-400 outline-none" placeholder="공란" />
                    </div>
                    <div className="flex justify-between items-center mb-2">
                       <span className="text-xs font-bold text-slate-700">실측 산소 농도 (O<sub>a</sub>, %)</span>
                       <span className="font-bold text-slate-800">{o2.toFixed(2)} %</span>
                    </div>
                    <div className="flex justify-between items-center pt-2 mt-1 border-t border-teal-100">
                       <span className="text-xs font-bold text-teal-700" title="(21 - 표준O2) / (21 - 실측O2)">산소 보정 계수 (K)</span>
                       <span className="font-black text-lg text-teal-600">{Number.isFinite(calcO2CorrectionFactor()) ? calcO2CorrectionFactor().toFixed(2) : '-'}</span>
                    </div>
                 </div>

                 {/* 분자량/밀도 패널 */}
                 <div className="bg-slate-50 p-4 rounded-lg border border-slate-200">
                    <div className="flex justify-between items-center mb-1">
                       <span className="text-[11px] font-bold text-slate-600" title="100 - O₂(%) - CO₂(%) - CO(%)">평균 N₂ (%)</span>
                       <span className="text-xs font-bold text-slate-700">{n2.toFixed(2)}</span>
                    </div>
                    <div className="flex justify-between items-center mb-1">
                       <span className="text-[11px] font-bold text-slate-600" title="Σ(M_i * x_i) / 100">건조가스분자량 (M<sub>d</sub>)</span>
                       <span className="text-xs font-black text-slate-700">{Md.toFixed(2)}</span>
                    </div>
                    <div className="flex justify-between items-center mb-1 pt-1 border-t border-slate-200/50">
                       <span className="text-[11px] font-bold text-slate-600" title="사전 수분량 반영됨">습가스분자량 (M<sub>s</sub>)</span>
                       <span className="text-sm font-black text-slate-700">{Ms.toFixed(2)}</span>
                    </div>
                    <div className="flex justify-between items-center pt-1 mt-1 border-t border-slate-200/50">
                       <span className="text-[11px] font-bold text-slate-600" title="1 / (22.4 * 100) * [ Σ(M_i*x_i) * (100 - Xw)/100 + 18 * Xw ]">배출가스밀도 (γ<sub>a</sub>)</span>
                       <span className="text-sm font-black text-teal-600">{r0.toFixed(2)}</span>
                    </div>
                    <div className="flex justify-between items-center pt-1 mt-1 border-t border-slate-200/50">
                       <span className="text-[11px] font-bold text-slate-600" title="온도·압력 보정 밀도">배출가스밀도 (r)</span>
                       <span className="text-sm font-black text-teal-600">{isNaN(r) ? '-' : r.toFixed(2)}</span>
                    </div>
                 </div>
               </div>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            {/* 섹션 3: 배출가스 수분량 */}
            <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
              <h2 className="ds-sec-title">
                <span className="ds-sec-num">3</span>
                배출가스 수분량
              </h2>
              <div className="space-y-4">
                <div>
                  <label className="block text-xs font-bold text-slate-600 mb-2">측정방법</label>
                  <div className="ds-segment" role="tablist">
                    {MOISTURE_METHODS.map((method) => (
                      <button
                        key={method.id}
                        type="button"
                        role="tab"
                        aria-selected={activeMoistureMethod.id === method.id}
                        onClick={() => setFormData((prev) => ({ ...prev, moistureMethod: method.id }))}
                        className={`ds-segment-item${activeMoistureMethod.id === method.id ? ' is-on' : ''}`}
                      >
                        {MOISTURE_METHODS.indexOf(method) + 1}. {method.label}
                      </button>
                    ))}
                  </div>
                </div>

                {activeMoistureMethod.id === 'auto' && (
                  <div>
                    <p className="text-[11px] text-slate-600 mb-3"><b>{activeMoistureMethod.standard} {activeMoistureMethod.label}</b> · {activeMoistureMethod.guide}</p>
                    <label className="block text-xs font-bold text-slate-600 mb-2">수분량 자동측정기 (%)</label>
                    <div className="grid grid-cols-5 gap-2">
                      {formData.moistureValues.map((val, idx) => (
                        <div key={idx}>
                          <label className="block text-[10px] text-slate-500 text-center mb-1">{idx + 1}회</label>
                          <input
                            type="number" step="0.01" value={val}
                            onChange={(e) => handleMoistureChange(idx, e.target.value)}
                            className="w-full p-2 border border-slate-300 rounded focus:ring-2 focus:ring-cyan-500 bg-slate-50 text-center text-sm outline-none"
                          />
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {isImpingerMoistureMethod(activeMoistureMethod) && (() => {
                  const pre = formData.preImpinger || createEmptyPreImpinger();
                  const setPre = (patch) => setFormData((prev) => ({ ...prev, preImpinger: { ...(prev.preImpinger || createEmptyPreImpinger()), ...patch } }));
                  const setImp = (idx, key, value) => setPre({ impingers: (pre.impingers || []).map((imp, i) => (i === idx ? { ...imp, [key]: value } : imp)) });
                  const n = (v) => { const x = parseFloat(v); return Number.isFinite(x) ? x : NaN; };
                  const stages = activeMoistureMethod.stages;
                  const vlc = (pre.impingers || []).slice(0, stages).reduce((sum, imp) => { const d = n(imp.final) - n(imp.initial); return Number.isFinite(d) ? sum + d : sum; }, 0);
                  const yd = getPreMoistureYd(activeMoistureMethod, formData);
                  const pv = getPreMoisturePv(activeMoistureMethod, formData);
                  const vol = (n(pre.meterEnd) - n(pre.meterStart)) * yd;
                  const gaugeMmHg = n(pre.orifice) / 13.6;
                  const result = getMoistureByMethod(activeMoistureMethod.id);
                  const cellInput = (value, onChange, placeholder = '') => (
                    <input type="number" step="0.01" value={value} placeholder={placeholder} onChange={(e) => onChange(e.target.value)} className="w-full p-1.5 text-center outline-none" />
                  );
                  return (
                    <div className="space-y-3">
                      <p className="text-[11px] text-slate-600"><b>{activeMoistureMethod.standard} {activeMoistureMethod.label.replace(/\s*\(.*\)$/, '')}</b> · {activeMoistureMethod.guide}</p>
                      {activeMoistureMethod.id === 'imp2' && (
                        <div className="flex flex-wrap items-center gap-2 text-xs text-slate-700">
                          <span className="font-bold">가스 샘플러</span>
                          <select
                            value={pre.gasSamplerId || ''}
                            onChange={(e) => {
                              const found = gasSamplers.find((item) => String(item.id) === String(e.target.value));
                              setPre({ gasSamplerId: e.target.value, ...(found ? { yd: String(found.yd) } : {}) });
                            }}
                            className="p-1.5 border border-slate-300 rounded bg-white outline-none"
                            title="흡습관법에 쓴 가스 샘플러"
                          >
                            <option value="">직접 입력</option>
                            {gasSamplers.map((item) => <option key={item.id} value={item.id}>{`가스샘플러 ${item.id}${item.sn ? ` (${item.sn})` : ''}`}</option>)}
                          </select>
                          <span className="font-bold">보정계수 Y<sub>d</sub></span>
                          <input type="number" step="0.0001" value={pre.yd || ''} onChange={(e) => setPre({ yd: e.target.value, gasSamplerId: '' })} placeholder="1" title="가스 샘플러 보정계수" className="w-24 p-1.5 border border-slate-300 rounded text-center outline-none" />
                          <label className="inline-flex items-center gap-1">
                            <input type="checkbox" checked={Boolean(pre.wetMeter)} onChange={(e) => setPre({ wetMeter: e.target.checked })} className="w-3.5 h-3.5" />
                            습식 가스미터 (포화수증기압 P<sub>v</sub> 차감)
                          </label>
                          {pv > 0 && <span className="text-slate-500">P<sub>v</sub> = {pv.toFixed(1)} mmHg</span>}
                        </div>
                      )}
                      <table className="w-full text-sm text-center border-collapse">
                        <thead>
                          <tr className="bg-slate-100 text-slate-700">
                            <th className="p-2 border border-slate-200 font-bold">{activeMoistureMethod.unitTitle}</th>
                            <th className="p-2 border border-slate-200 font-bold">측정전 무게 m<sub>a1</sub> (g)</th>
                            <th className="p-2 border border-slate-200 font-bold">측정후 무게 m<sub>a2</sub> (g)</th>
                            <th className="p-2 border border-slate-200 font-bold">흡습 수분량 (g)</th>
                          </tr>
                        </thead>
                        <tbody>
                          {(pre.impingers || []).slice(0, stages).map((imp, idx) => {
                            const gain = n(imp.final) - n(imp.initial);
                            return (
                              <tr key={imp.id || idx}>
                                <td className="p-1.5 border border-slate-200 font-bold text-slate-600 whitespace-nowrap">{activeMoistureMethod.items[idx]}</td>
                                <td className="p-1 border border-slate-200">{cellInput(imp.initial, (v) => setImp(idx, 'initial', v))}</td>
                                <td className="p-1 border border-slate-200">{cellInput(imp.final, (v) => setImp(idx, 'final', v))}</td>
                                <td className="p-1.5 border border-slate-200 font-bold text-slate-700">{Number.isFinite(gain) ? gain.toFixed(2) : '-'}</td>
                              </tr>
                            );
                          })}
                          <tr className="bg-slate-100 font-bold">
                            <td className="p-1.5 border border-slate-200">흡습 수분의 질량 m<sub>a</sub></td>
                            <td className="p-1.5 border border-slate-200" colSpan="2"></td>
                            <td className="p-1.5 border border-slate-200">{vlc > 0 ? vlc.toFixed(2) : '-'}</td>
                          </tr>
                        </tbody>
                      </table>
                      <div className="overflow-x-auto">
                        <table className="w-full text-sm text-center border-collapse min-w-[640px]">
                          <thead>
                            <tr className="bg-slate-100 text-slate-700">
                              <th className="p-2 border border-slate-200 font-bold" colSpan="2">가스미터(L)</th>
                              <th className="p-2 border border-slate-200 font-bold">가스채취량<br /><span className="text-[10px] font-normal">(L)</span></th>
                              <th className="p-2 border border-slate-200 font-bold">가스미터온도<br /><span className="text-[10px] font-normal">(℃)</span></th>
                              <th className="p-2 border border-slate-200 font-bold">측정공에서 기압<br /><span className="text-[10px] font-normal">(mm Hg)</span></th>
                              {/* 임핀저법은 입자 샘플러로 흡입하므로 가스미터 게이지압 = 오리피스압(ΔH). 흡습관법은 가스 샘플러의 가스미터압 */}
                              <th className="p-2 border border-slate-200 font-bold">{activeMoistureMethod.id === 'impinger' ? '오리피스압 ΔH' : '가스미터압'}<br /><span className="text-[10px] font-normal">(mm H₂O)</span></th>
                              <th className="p-2 border border-slate-200 font-bold">{activeMoistureMethod.id === 'impinger' ? 'ΔH ÷ 13.6' : '가스미터압'}<br /><span className="text-[10px] font-normal">P<sub>m</sub> (mm Hg)</span></th>
                              <th className="p-2 border border-slate-200 font-bold">수분량<br /><span className="text-[10px] font-normal">(%)</span></th>
                            </tr>
                            <tr className="bg-slate-50 text-slate-600">
                              <th className="p-1 border border-slate-200 font-bold text-xs">측정전</th>
                              <th className="p-1 border border-slate-200 font-bold text-xs">측정후</th>
                              <th className="border border-slate-200" colSpan="6"></th>
                            </tr>
                          </thead>
                          <tbody>
                            <tr>
                              <td className="p-1 border border-slate-200">{cellInput(pre.meterStart, (v) => setPre({ meterStart: v }))}</td>
                              <td className="p-1 border border-slate-200">{cellInput(pre.meterEnd, (v) => setPre({ meterEnd: v }))}</td>
                              <td className="p-1.5 border border-slate-200 font-bold">{Number.isFinite(vol) && vol > 0 ? vol.toFixed(2) : '-'}</td>
                              <td className="p-1 border border-slate-200">{cellInput(pre.meterTemp, (v) => setPre({ meterTemp: v }))}</td>
                              <td className="p-1 border border-slate-200">{cellInput(pre.pressure, (v) => setPre({ pressure: v }), formData.atmPressure || '')}</td>
                              <td className="p-1 border border-slate-200">{cellInput(pre.orifice, (v) => setPre({ orifice: v }))}</td>
                              <td className="p-1.5 border border-slate-200 font-bold">{Number.isFinite(gaugeMmHg) ? gaugeMmHg.toFixed(2) : '-'}</td>
                              <td className="p-1.5 border border-slate-200 font-bold">{result.ready ? result.value.toFixed(2) : '-'}</td>
                            </tr>
                          </tbody>
                        </table>
                      </div>
                      {activeMoistureMethod.maRange && vlc > 0 && (vlc < activeMoistureMethod.maRange[0] || vlc > activeMoistureMethod.maRange[1]) && (
                        <p className="text-[11px] font-bold text-red-600">흡습 수분의 질량이 {vlc.toFixed(2)} g입니다. 기준은 {activeMoistureMethod.maRange[0]} g~{activeMoistureMethod.maRange[1].toFixed(1)} g이 되도록 흡입하라고 정하고 있습니다.</p>
                      )}
                      <p className="text-[11px] text-slate-500">X<sub>w</sub> = (22.4/18 × m<sub>a</sub>) ÷ [V<sub>m</sub> × 273/(273+θ<sub>m</sub>) × (P<sub>a</sub>+P<sub>m</sub>)/760 + 22.4/18 × m<sub>a</sub>] × 100. 가스채취량 V<sub>m</sub> = (측정후 − 측정전) × {activeMoistureMethod.id === 'imp2' ? '가스 샘플러 보정계수' : '입자 샘플러 보정계수'}(Y<sub>d</sub> = {yd}), P<sub>m</sub> = {activeMoistureMethod.id === 'impinger' ? '오리피스압 ΔH' : '가스미터압'}(mmH₂O) ÷ 13.6.{pv > 0 ? ' 습식 가스미터라 (Pa+Pm−Pv)로 계산합니다.' : ''} 측정공에서 기압을 비워 두면 대기압을 씁니다.{result.ready ? ` 결과 표기(소수 첫째 자리): ${result.value.toFixed(1)} %` : ''}</p>
                    </div>
                  );
                })()}

                <div className="bg-cyan-50 p-4 rounded-lg flex justify-between items-center border border-cyan-100 mt-4 shadow-sm">
                  <div className="text-slate-800">
                    <span className="font-bold">사전 적용 수분량</span>
                    <span className="block text-[11px] text-slate-500">{activeMoistureMethod.label}</span>
                  </div>
                  <div className="text-2xl font-black text-cyan-700">{getMoistureByMethod(activeMoistureMethod.id).ready ? `${roundFinal(getRawPreMoisture(), EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show)}%` : '-'}</div>
                </div>
                
                {!isFlowSheet && (
                <div className="mt-6 pt-4 border-t border-slate-200">
                  <label className="block text-sm font-bold text-slate-800 mb-2 flex items-center gap-1">
                    사후 수분량 (임핀저 무게법)
                  </label>
                  <div className="overflow-x-auto">
                    <table className="w-full text-sm text-center border-collapse">
                      <thead>
                        <tr className="bg-slate-100 text-slate-700">
                          <th className="p-2 border border-slate-200 font-bold rounded-tl-lg">임핀저</th>
                          <th className="p-2 border border-slate-200 font-bold">채취 전 (g)</th>
                          <th className="p-2 border border-slate-200 font-bold">채취 후 (g)</th>
                          <th className="p-2 border border-slate-200 font-bold rounded-tr-lg">증가량 (g)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {visibleImpingers.map((imp, idx) => (
                          <tr key={imp.id} className="hover:bg-slate-50">
                            <td className="p-2 border border-slate-200 text-slate-700 font-bold">{imp.id}단{imp.id === impingerStageCount ? '(실리카겔)' : ''}</td>
                            <td className="p-1 border border-slate-200">
                              <input type="number" step="0.01" value={imp.initial} onChange={(e) => handleImpingerChange(idx, 'initial', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                            </td>
                            <td className="p-1 border border-slate-200">
                              <input type="number" step="0.01" value={imp.final} onChange={(e) => handleImpingerChange(idx, 'final', e.target.value)} className="w-full p-1 border border-slate-300 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                            </td>
                            <td className="p-2 border border-slate-200 font-black text-slate-800 bg-slate-50/50">
                              {!isNaN(parseFloat(imp.initial)) && !isNaN(parseFloat(imp.final)) ? (parseFloat(imp.final) - parseFloat(imp.initial)).toFixed(2) : '-'}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  <div className="flex flex-col gap-2 mt-3">
                    <div className="flex justify-between items-center bg-slate-50 p-3 rounded-lg border border-slate-200">
                      <span className="text-sm font-bold text-slate-700">포집된 수분 총량 (V<sub>lc</sub>)</span>
                      <span className="font-black text-slate-800">{calcTotalMoistureWeight().toFixed(2)} ml</span>
                    </div>
                    <div className="flex justify-between items-center bg-emerald-600 p-3 rounded-lg shadow-sm text-white">
                      <span className="text-sm font-bold">사후 수분량 (X<sub>w</sub>)</span>
                      <span className="font-black text-xl text-emerald-100">{roundFinal(getRawPostMoisture(), EXPORT_RESULT_DIGITS.calc, EXPORT_RESULT_DIGITS.show)}%</span>
                    </div>
                  </div>
                </div>
                )}
              </div>
            </div>

            {/* ✅ 4번 섹션 동정압 측정 시의 미터온도(Tm) 입력칸 추가 */}
            <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200 flex flex-col h-full">
              <div className="flex flex-col mb-4 border-b border-slate-200 pb-3 gap-2">
                <h2 className="ds-sec-title is-inline whitespace-nowrap">
                  <span className="ds-sec-num">4</span>
                  측정점별 동압 및 온도
                </h2>
                <div className="flex flex-wrap items-center gap-2">
                  <div className="flex flex-wrap items-center gap-1.5 max-w-full bg-emerald-50 px-2 py-1.5 rounded-lg border border-emerald-200 shadow-sm">
                    <label className="text-[11px] font-bold text-emerald-800 whitespace-nowrap">피토계수</label>
                    <input
                      type="number"
                      step="0.01"
                      name="pitotFactor"
                      value={formData.pitotFactor}
                      onChange={handleChange}
                      readOnly={isPitotCpAutoApplied}
                      title={isPitotCpAutoApplied ? '유속별 Cp 표에서 자동으로 정합니다. 직접 입력하려면 피토 프리셋을 해제하세요.' : undefined}
                      className={`w-20 p-1 border border-emerald-300 rounded text-xs text-center outline-none focus:ring-2 focus:ring-emerald-500 ${isPitotCpAutoApplied ? 'bg-emerald-100 font-black text-emerald-900' : ''}`}
                    />
                    {isPitotCpAutoApplied && (
                      <span className="text-[10px] text-emerald-700 font-bold whitespace-nowrap">
                        {Number.isFinite(appliedPitotVelocity) && appliedPitotVelocity > 0
                          ? `${appliedPitotVelocitySource} 유속 ${appliedPitotVelocity.toFixed(2)} m/s 기준으로 자동 선정`
                          : '동압 입력 시 자동 선정'}
                      </span>
                    )}
                    <select
                      value={formData.pitotPresetId}
                      onChange={handlePitotPresetChange}
                      className="p-1 border border-emerald-300 rounded text-[11px] font-bold text-emerald-800 bg-white outline-none focus:ring-2 focus:ring-emerald-500 cursor-pointer max-w-full min-w-0"
                      title="피토 프리셋 선택"
                    >
                      <option value="">피토 프리셋</option>
                      {sheetPitotPresets
                        .map((preset) => (
                          <option key={preset.id} value={preset.id}>
                            {(preset.sn ? `S/N ${preset.sn}` : `S/N 미입력 (${preset.id})`)
                              + (preset.usage || preset.length ? ` · ${[preset.usage, preset.length ? `${preset.length}cm` : ''].filter(Boolean).join(' ')}` : '')}
                          </option>
                        ))}
                    </select>
                  </div>
                  {/* 유량측정기록부: 시료 채취 기록(5번) 묶음이 없으므로 장비 프리셋(샘플러)을 피토계수 줄 바로 아래에서 고른다 → 엑셀 노즐산정의 샘플러번호·ΔH@·Yd */}
                  {isFlowSheet && (
                    <div className="basis-full flex flex-wrap items-center gap-2">
                      <div className="flex items-center gap-1.5 bg-emerald-50 px-2 py-1.5 rounded-lg border border-emerald-200 shadow-sm max-w-full">
                        <label className="text-[11px] font-bold text-emerald-800 whitespace-nowrap">장비 프리셋</label>
                        <select
                          value={formData.samplerId}
                          onChange={handleSamplerChange}
                          aria-label="장비 프리셋 선택"
                          className="p-1 border border-emerald-300 rounded text-[11px] font-bold text-emerald-800 bg-white outline-none focus:ring-2 focus:ring-emerald-500 cursor-pointer max-w-full min-w-0"
                        >
                          <option value="">선택 안 함</option>
                          {samplers.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}
                        </select>
                        {formData.samplerId && (
                          <span className="text-[11px] text-slate-600 whitespace-nowrap">Yd <b className="text-slate-900">{formData.gasMeterFactor || '-'}</b> · ΔH@ <b className="text-slate-900">{formData.deltaHAt || '-'}</b></span>
                        )}
                      </div>
                    </div>
                  )}
                  <div className="flex items-center gap-1.5 bg-emerald-50 px-2 py-1.5 rounded-lg border border-emerald-200 shadow-sm">
                    <label className="text-[11px] font-bold text-emerald-800">미터온도(T<sub>m</sub>)</label>
                    <input type="number" step="0.1" name="traverseTmIn" value={formData.traverseTmIn} onChange={handleChange} placeholder="입구" className="w-14 p-1 border border-emerald-300 rounded text-xs text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                    <span className="text-slate-400 font-black">/</span>
                    <input type="number" step="0.1" name="traverseTmOut" value={formData.traverseTmOut} onChange={handleChange} placeholder="출구" className="w-14 p-1 border border-emerald-300 rounded text-xs text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                  </div>
                </div>
              </div>

              {isPitotCpAutoApplied && (() => {
                const sel = pitotAutoSelection;
                const fmtV = (v) => `${v.toFixed(2)} m/s`;
                return (
                  <div className="mb-3 border-l-2 border-emerald-600 pl-3 text-[11px] text-slate-700 leading-5">
                    <div>
                      <span className="font-black text-slate-900">피토계수 자동 선정</span>
                      <span className="text-slate-500"> · {activePitotPreset?.sn ? `S/N ${activePitotPreset.sn}` : '선택 피토관'}</span>
                      {sel?.ready && (
                        <span className="text-slate-500"> · {sel.source} 유속 기준</span>
                      )}
                    </div>
                    {sel?.ready ? (
                      <div>
                        {sel.steps.map((step, idx) => (
                          <span key={idx}>
                            {idx > 0 && <span className="text-slate-400"> → </span>}
                            {idx === 0
                              ? <>기준계수 {PITOT_BASE_CP} → 유속 {fmtV(step.velocity)}</>
                              : <>{step.note} C<sub>p</sub> <b className="text-slate-900">{formatPitotCp(step.cp)}</b> → 유속 {fmtV(step.velocity)}</>}
                          </span>
                        ))}
                        <span className="font-black text-emerald-800"> · {sel.converged ? '수렴' : '반복 한도 도달'}, C<sub>p</sub> {formatPitotCp(sel.finalCp)} 적용</span>
                      </div>
                    ) : (
                      <div className="text-slate-600">동압·온도·대기압·가스 조성을 입력하면 기준계수 {PITOT_BASE_CP}로 유속을 먼저 구하고, 그 유속 구간의 C<sub>p</sub>를 고릅니다. 지금은 공칭값 {formData.pitotFactor}을 씁니다.</div>
                    )}
                    {sel?.ready && !sel.inRange && (
                      <div className="font-bold text-amber-800">
                        유속 {fmtV(sel.finalVelocity)}는 이 피토관 표의 최대 유속({sel.maxV} m/s)을 넘어 마지막 구간의 값을 적용했습니다.
                        {sel.alternative ? (
                          <>
                            {' '}범위에 맞는 피토관: S/N {sel.alternative.sn || sel.alternative.id}{sel.alternative.usage ? ` (${sel.alternative.usage})` : ''}
                            {' '}<button type="button" onClick={() => applyPitotPresetById(sel.alternative.id)} className="underline text-amber-900 hover:text-amber-700">이 피토관으로 변경</button>
                          </>
                        ) : ' 범위에 맞는 다른 피토관 프리셋이 없습니다.'}
                      </div>
                    )}
                  </div>
                );
              })()}
              <details className="mb-3 bg-emerald-50 border border-emerald-200 rounded-lg p-2 shadow-sm">
                <summary className="cursor-pointer text-[11px] font-bold text-emerald-800">
                  피토 프리셋 직접 편집 (C<sub>p</sub>)
                </summary>
                <div className="mt-2 flex items-center gap-2">
                  <button type="button" onClick={savePitotPresets} className="px-2 py-1 text-[11px] font-bold bg-emerald-600 text-white rounded border border-emerald-700 inline-flex items-center gap-1">
                    <PresetSaveIcon />
                    저장
                  </button>
                  <button type="button" onClick={addPitotPreset} className="px-2 py-1 text-[11px] font-bold bg-emerald-100 text-emerald-800 rounded border border-emerald-300">행 추가</button>
                  <button type="button" onClick={resetPitotDefaults} className="px-2 py-1 text-[11px] font-bold bg-slate-100 text-slate-700 rounded border border-slate-300">{IS_DESKTOP_BUILD ? '비우기' : '초기값 복원'}</button>
                </div>
                <div className="mt-2 overflow-x-auto">
                  <table className="w-full text-[11px] text-center border border-emerald-200">
                    <thead className="bg-emerald-100 text-slate-800">
                      <tr>
                        <th className="border border-emerald-200 p-1">S/N</th>
                        <th className="border border-emerald-200 p-1">기본 C<sub>p</sub></th>
                        <th className="border border-emerald-200 p-1">유속별 C<sub>p</sub> (교정 성적서)</th>
                        <th className="border border-emerald-200 p-1">삭제</th>
                      </tr>
                    </thead>
                    <tbody>
                      {pitotPresets.map((preset, idx) => (
                        <tr key={preset.id} className="bg-white">
                          <td className="border border-emerald-200 p-1">
                            <input
                              type="text"
                              value={preset.sn}
                              onChange={(e) => handlePitotPresetConfigChange(idx, 'sn', e.target.value)}
                              className="w-full p-1 border border-emerald-300 rounded text-center"
                              placeholder="피토관 S/N"
                            />
                            <div className="mt-1 flex items-center gap-1">
                              <input
                                type="text"
                                value={preset.usage || ''}
                                onChange={(e) => handlePitotPresetConfigChange(idx, 'usage', e.target.value)}
                                className="w-14 p-1 border border-emerald-200 rounded text-center text-[10px]"
                                placeholder="용도"
                                title="용도 (입자 / 수은 / PAHs)"
                              />
                              <input
                                type="number"
                                step="1"
                                value={preset.length || ''}
                                onChange={(e) => handlePitotPresetConfigChange(idx, 'length', e.target.value)}
                                className="w-14 p-1 border border-emerald-200 rounded text-center text-[10px]"
                                placeholder="cm"
                                title="유효 길이 (cm)"
                              />
                              <input
                                type="date"
                                value={preset.calDate || ''}
                                onChange={(e) => handlePitotPresetConfigChange(idx, 'calDate', e.target.value)}
                                className="p-1 border border-emerald-200 rounded text-center text-[10px]"
                                title="검교정일"
                              />
                            </div>
                          </td>
                          <td className="border border-emerald-200 p-1">
                            <input
                              type="number"
                              step="0.01"
                              value={preset.factor}
                              onChange={(e) => handlePitotPresetConfigChange(idx, 'factor', e.target.value)}
                              className="w-16 min-w-[4.5rem] p-1 border border-emerald-300 rounded text-center"
                            />
                          </td>
                          <td className="border border-emerald-200 p-1 text-left">
                            <div className="flex flex-col gap-1">
                              {(Array.isArray(preset.cpByVelocity) ? preset.cpByVelocity : []).map((row, rowIdx) => (
                                <div key={`${preset.id}-cp-${rowIdx}`} className="flex items-center gap-1">
                                  <input
                                    type="number"
                                    step="0.1"
                                    value={row.v}
                                    onChange={(e) => handlePitotCpRowChange(idx, rowIdx, 'v', e.target.value)}
                                    className="w-16 p-1 border border-emerald-300 rounded text-center"
                                    placeholder="m/s"
                                  />
                                  <span className="text-slate-500">m/s →</span>
                                  <input
                                    type="number"
                                    step="0.001"
                                    value={row.cp}
                                    onChange={(e) => handlePitotCpRowChange(idx, rowIdx, 'cp', e.target.value)}
                                    className="w-16 p-1 border border-emerald-300 rounded text-center"
                                    placeholder="Cp"
                                  />
                                  <button type="button" onClick={() => removePitotCpRow(idx, rowIdx)} className="text-red-500 hover:text-red-700 font-bold px-1" title="구간 삭제">×</button>
                                </div>
                              ))}
                              <button type="button" onClick={() => addPitotCpRow(idx)} className="self-start px-2 py-0.5 bg-emerald-100 text-emerald-800 rounded border border-emerald-300 font-bold">
                                + 유속 구간 추가
                              </button>
                              <span className="text-[10px] text-slate-500">유속 값은 구간 상한 (4.95 → 0~4.95 m/s). 표 범위를 넘으면 마지막 Cp, 표가 비면 기본 Cp.</span>
                            </div>
                          </td>
                          <td className="border border-emerald-200 p-1">
                            <button type="button" onClick={() => removePitotPreset(idx)} className="text-red-500 hover:text-red-700 text-[11px] font-bold p-1">
                              삭제
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </details>
              
              <div className="flex-1 overflow-auto bg-slate-50/50 p-2 rounded border border-slate-200 mb-4">
                <table className="fill-drag-table w-full text-sm text-center">
                  <thead>
                    <tr className="text-slate-700 border-b border-slate-300 bg-slate-100/50">
                      <th className="pb-2 pt-2 rounded-tl-lg font-bold">측정점</th>
                      <th className="pb-2 pt-2 text-xs font-bold">전압<br/>(mmH2O)</th>
                      <th className="pb-2 pt-2 text-xs font-bold">정압<br/>(mmH2O)</th>
                      <th className="pb-2 pt-2 text-xs font-bold">동압<br/>(mmH2O)</th>
                      <th className="pb-2 pt-2 text-xs font-bold">온도(℃)</th>
                      <th className="pb-2 pt-2 text-xs font-bold">유속<br/>(m/s)</th>
                      <th className="pb-2 pt-2 text-xs font-bold">유량<br/>(㎥/min, 실측)</th>
                      <th className="pb-2 pt-2 rounded-tr-lg"></th>
                    </tr>
                  </thead>
                  <tbody>
                    {formData.points.map((point, idx) => (
                      <tr key={point.id} className="hover:bg-slate-100/30">
                        <td className="py-1 font-bold text-slate-700"><input type="text" value={point.label ?? ''} placeholder={String(idx + 1)} onChange={(e) => handlePointChange(idx, 'label', e.target.value)} title="측정점 번호를 고쳐 적을 수 있습니다. 비워 두면 순서대로 번호가 붙습니다" className="w-12 p-1 border border-slate-300 rounded text-center text-sm font-bold outline-none focus:ring-2 focus:ring-emerald-500 placeholder:text-slate-700" />{rectPointLabel(samplingPointsData, idx) && <span className="block text-[9px] font-normal text-slate-500 whitespace-nowrap">{rectPointLabel(samplingPointsData, idx)}</span>}</td>
                        <td className="py-1"><input type="number" step="0.1" value={point.tp !== undefined ? point.tp : ''} onChange={(e) => handlePointChange(idx, 'tp', e.target.value)} className="w-16 p-1 border border-slate-300 rounded text-center text-sm outline-none focus:ring-2 focus:ring-emerald-500" /></td>
                        <td className="py-1"><input type="number" step="0.1" value={point.sp !== undefined ? point.sp : ''} onChange={(e) => handlePointChange(idx, 'sp', e.target.value)} className="w-16 p-1 border border-slate-300 rounded text-center text-sm outline-none focus:ring-2 focus:ring-emerald-500" /></td>
                        <td className="py-1"><input type="number" step="0.1" value={point.dp} onChange={(e) => handlePointChange(idx, 'dp', e.target.value)} className="w-16 p-1 border border-emerald-300 bg-emerald-50 rounded text-center font-black text-emerald-700 text-sm outline-none focus:ring-2 focus:ring-emerald-500" /></td>
                        <td className="py-1"><input type="number" step="0.1" value={point.ts} onChange={(e) => handlePointChange(idx, 'ts', e.target.value)} className="w-16 p-1 border border-slate-300 rounded text-center text-sm outline-none focus:ring-2 focus:ring-emerald-500" /></td>
                        <td className="py-1 font-bold text-slate-900">{fmtOrDash(getRawPointGasVelocity(point))}</td>
                        <td className="py-1 font-bold text-slate-900">{fmtOrDash(getRawPointFlowRate(point))}</td>
                        <td className="py-1">
                          <button type="button" onClick={() => removePoint(idx)} className="text-red-500 hover:text-red-700 text-xs font-bold p-1 transition-colors">삭제</button>
                        </td>
                      </tr>
                    ))}
                    {/* 전압/정압/동압/온도 평균 행 표시 */}
                    <tr className="bg-emerald-50/50 border-t-2 border-emerald-200 text-emerald-900 font-bold">
                        <td className="py-1.5">평균</td>
                        <td className="py-1.5">{calcAvgTp() !== 0 ? calcAvgTp().toFixed(2) : '-'}</td>
                        <td className="py-1.5">{calcAvgSp() !== 0 ? calcAvgSp().toFixed(2) : '-'}</td>
                        <td className="py-1.5 text-emerald-700">{calcAvgDp() !== 0 ? calcAvgDp().toFixed(1) : '-'}</td>
                        <td className="py-1.5">{calcAvgTs() !== 0 ? calcAvgTs().toFixed(2) : '-'}</td>
                        <td className="py-1.5 text-emerald-700">{getRawGasVelocity() > 0 ? getRawGasVelocity().toFixed(2) : '-'}</td>
                        <td className="py-1.5 text-emerald-700">{getRawGasVelocity() > 0 && Number.isFinite(getStackAreaM2()) ? (getRawGasVelocity() * getStackAreaM2() * 60).toFixed(2) : '-'}</td>
                        <td className="py-1.5"></td>
                    </tr>
                  </tbody>
                </table>
                <button type="button" onClick={addPoint} className="w-full mt-2 py-1.5 text-emerald-700 bg-emerald-100 hover:bg-emerald-200 rounded text-xs font-bold border border-emerald-300 transition-colors shadow-sm">
                  측정점 추가
                </button>
              </div>

              <div className="bg-emerald-50 p-4 rounded-lg flex justify-between items-center border border-emerald-200 shadow-sm">
                <div className="text-slate-800">
                  <span className="font-bold">평균 유속 (Vs)</span>
                </div>
                <div className="text-right">
                  <div className="text-2xl font-black text-emerald-700">{calcGasVelocity()} <span className="text-sm font-bold text-slate-700">m/s</span></div>
                </div>
              </div>
            </div>
          </div>

          {/* 섹션 5: 시료채취 및 등속흡인 (유량측정기록부에서는 사용하지 않음) */}
          {!isFlowSheet && (
          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <h2 className="ds-sec-title">
              <span className="ds-sec-num">5</span>
              시료 채취 기록
            </h2>

            {!isFlowSheet && (<>
            {/* 1단계: 자동 산정 및 예측 결과 통합 패널 */}
            <div className="bg-emerald-50 border border-emerald-200 p-5 rounded-lg mb-6 shadow-sm">
               <div className="flex flex-col md:flex-row md:justify-between md:items-end mb-4 gap-2">
                 <h3 className="font-bold text-emerald-800">
                    1단계 채취 조건
                 </h3>
                 <div className="flex items-center gap-2 bg-white px-3 py-1.5 rounded-lg border border-emerald-200 shadow-sm">
                    <label className="text-xs font-bold text-slate-700">장비 프리셋 선택</label>
                    <select 
                       value={formData.samplerId} 
                       onChange={handleSamplerChange}
                       className="p-1 border border-emerald-300 rounded text-sm font-bold text-emerald-800 bg-emerald-50 focus:ring-2 focus:ring-emerald-500 outline-none cursor-pointer"
                    >
                       <option value="">직접 입력</option>
                       {samplers.map(s => (
                          <option key={s.id} value={s.id}>{s.name}</option>
                       ))}
                    </select>
                 </div>
               </div>

               <details className="mb-3 bg-emerald-50 border border-emerald-200 rounded-lg p-2 shadow-sm">
                 <summary className="cursor-pointer text-[11px] font-bold text-emerald-800">
                   샘플러 프리셋 직접 편집 (Yd / ΔH@)
                 </summary>
                 <div className="mt-2 flex items-center gap-2">
                   <button type="button" onClick={saveSamplerPresets} className="px-2 py-1 text-[11px] font-bold bg-emerald-600 text-white rounded border border-emerald-700 inline-flex items-center gap-1">
                     <PresetSaveIcon />
                     저장
                   </button>
                   <button type="button" onClick={addSamplerPreset} className="px-2 py-1 text-[11px] font-bold bg-emerald-100 text-emerald-800 rounded border border-emerald-300">행 추가</button>
                   <button type="button" onClick={resetSamplerDefaults} className="px-2 py-1 text-[11px] font-bold bg-slate-100 text-slate-700 rounded border border-slate-300">{IS_DESKTOP_BUILD ? '비우기' : '초기값 복원'}</button>
                 </div>
                 <div className="mt-2 overflow-x-auto">
                   <table className="w-full text-[11px] text-center border border-emerald-200">
                     <thead className="bg-emerald-100 text-slate-800">
                       <tr>
                         <th className="border border-emerald-200 p-1">샘플러명</th>
                         <th className="border border-emerald-200 p-1">Yd</th>
                         <th className="border border-emerald-200 p-1">ΔH@</th>
                         <th className="border border-emerald-200 p-1">교정일</th>
                         <th className="border border-emerald-200 p-1">삭제</th>
                       </tr>
                     </thead>
                     <tbody>
                       {samplers.map((s, idx) => (
                         <tr key={s.id} className="bg-white">
                           <td className="border border-emerald-200 p-1">
                             <input
                               type="text"
                               value={s.name}
                               onChange={(e) => handleSamplerPresetChange(idx, 'name', e.target.value)}
                               className="w-full p-1 border border-emerald-300 rounded text-center"
                             />
                           </td>
                           <td className="border border-emerald-200 p-1">
                             <input
                               type="number"
                               step="0.001"
                               value={s.yd}
                               onChange={(e) => handleSamplerPresetChange(idx, 'yd', e.target.value)}
                               className="w-full p-1 border border-emerald-300 rounded text-center"
                             />
                           </td>
                           <td className="border border-emerald-200 p-1">
                             <input
                               type="number"
                               step="0.0001"
                               value={s.dHAt}
                               onChange={(e) => handleSamplerPresetChange(idx, 'dHAt', e.target.value)}
                               className="w-full p-1 border border-emerald-300 rounded text-center"
                             />
                           </td>
                           <td className="border border-emerald-200 p-1">
                             <input
                               type="date"
                               value={s.calDate || ''}
                               onChange={(e) => handleSamplerPresetChange(idx, 'calDate', e.target.value)}
                               className="w-full p-1 border border-emerald-300 rounded text-center"
                               title="검교정일"
                             />
                           </td>
                           <td className="border border-emerald-200 p-1">
                             <button type="button" onClick={() => removeSamplerPreset(idx)} className="text-red-500 hover:text-red-700 text-[11px] font-bold p-1">
                               삭제
                             </button>
                           </td>
                         </tr>
                       ))}
                     </tbody>
                   </table>
                 </div>
               </details>
               
               <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-3 items-end">
                 <div>
                    <label className="block text-xs font-bold text-emerald-800 mb-1">목표 채취량 (SL)</label>
                    <input type="number" step="1" name="targetVolume" value={formData.targetVolume} onChange={handleChange} className="w-full p-2 border border-emerald-300 rounded text-sm bg-white font-bold outline-none focus:ring-2 focus:ring-emerald-500" />
                    {selectedSheet === 'pahs' && (
                      <p className="mt-1 text-[10px] text-slate-500 leading-snug">공정시험기준 ES 01525.1a: 4시간 이상 또는 3 Sm³(3 000 SL) 이상</p>
                    )}
                    {IS_DESKTOP_BUILD && selectedSheet === 'dust' && (
                      <div className="mt-1 flex items-center gap-1" role="group" aria-label="목표 채취량 고르기">
                        {['400', '1000'].map((volume) => (
                          <button
                            key={volume}
                            type="button"
                            aria-pressed={String(formData.targetVolume) === volume}
                            onClick={() => { setFormData((prev) => ({ ...prev, targetVolume: volume })); unsavedRef.current = true; }}
                            className={`flex-1 px-2 py-1 rounded border text-xs font-bold ${String(formData.targetVolume) === volume ? 'bg-emerald-600 text-white border-emerald-700' : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'}`}
                          >
                            {volume} L
                          </button>
                        ))}
                      </div>
                    )}
                 </div>
                 <div>
                    <label className="block text-xs font-bold text-emerald-800 mb-1" title="가스미터 보정계수">보정계수 (Y<sub>d</sub>)</label>
                    <input type="number" step="0.001" name="gasMeterFactor" value={formData.gasMeterFactor} onChange={handleChange} placeholder="Yd" className="w-full p-2 border border-emerald-300 rounded text-sm bg-white outline-none focus:ring-2 focus:ring-emerald-500 font-bold text-emerald-700" />
                 </div>
                 <div>
                    <label className="block text-xs font-bold text-emerald-800 mb-1" title="오리피스 계수">오리피스 계수 (ΔH<sub>@</sub>)</label>
                    <input type="number" step="0.0001" name="deltaHAt" value={formData.deltaHAt} onChange={handleChange} placeholder="ΔH@" className="w-full p-2 border border-emerald-300 rounded text-sm bg-white outline-none focus:ring-2 focus:ring-emerald-500 font-bold text-emerald-700" />
                 </div>
               </div>

               <div className="mb-4">
                  <button type="button" onClick={handleCalculateOptions} className="ds-btn-primary w-full text-center">
                    K-Factor와 예상 채취시간 계산
                  </button>
                  <div className="mt-2 flex flex-wrap items-center gap-x-4 gap-y-2 text-[11px] font-bold text-slate-600">
                    <span>노즐 선정 기준 오리피스압 ΔH (mmH₂O)</span>
                    {[['max', '빠른 채취 상한'], ['standard', '표준 채취 목표'], ['stable', '안정/장시간 목표']].map(([key, label]) => (
                      <label key={key} className="inline-flex items-center gap-1">
                        {label}
                        <input type="number" step="1" min="1" value={dhTargets[key]} onChange={(e) => changeDhTarget(key, e.target.value)} placeholder={String(DEFAULT_DH_TARGETS[key])} className="w-16 p-1 border border-emerald-300 rounded text-center text-xs bg-white outline-none focus:ring-2 focus:ring-emerald-500" />
                      </label>
                    ))}
                  </div>
               </div>
               
               {recommendations && (
                 <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-5">
                    <div className="bg-white border-2 border-emerald-300 p-4 rounded-lg shadow-sm hover:border-emerald-500 transition-colors">
                       <h4 className="font-bold text-emerald-800 mb-3 flex items-center gap-1 border-b border-emerald-100 pb-2">빠른 채취 <span className="text-[10px] font-bold text-emerald-600 ml-auto">(최대치, {getDhTargets().max} 이하)</span></h4>
                       <ul className="text-sm text-slate-700 space-y-2 mb-4">
                          <li className="flex justify-between font-bold"><span>사용 노즐:</span> <span className="font-black text-lg text-slate-900">No.{recommendations.fast.bestNozzleNum} <span className="text-sm font-medium">({recommendations.fast.finalDn}mm)</span></span></li>
                          <li className="flex justify-between font-bold"><span>예상 시간:</span> <span className="font-black text-emerald-700">{recommendations.fast.fastestTime} 분</span></li>
                          <li className="flex justify-between font-bold"><span>K-Factor:</span> <span className="font-black">{formatKFactorDisplay(recommendations.fast.calculatedK)}</span></li>
                          <li className="flex justify-between items-center bg-emerald-50 p-1 rounded border border-emerald-100 font-bold"><span>예상 ΔH:</span> <span className="font-black text-emerald-700 text-lg">{recommendations.fast.expectedDH}</span></li>
                       </ul>
                       <button type="button" onClick={() => applyRecommendation(recommendations.fast)} className="w-full py-2 bg-emerald-600 text-white rounded-lg text-sm font-bold hover:bg-emerald-700 shadow-sm">적용하기</button>
                    </div>
                    <div className="bg-teal-50 border-2 border-teal-400 p-4 rounded-lg shadow-sm hover:border-teal-500 transition-colors">
                       <h4 className="font-bold text-teal-900 mb-3 flex items-center gap-1 border-b border-teal-200 pb-2">표준 채취 <span className="text-[10px] font-bold text-teal-600 ml-auto">(ΔH {getDhTargets().standard} 내외)</span></h4>
                       <ul className="text-sm text-slate-700 space-y-2 mb-4">
                          <li className="flex justify-between font-bold"><span>사용 노즐:</span> <span className="font-black text-lg text-slate-900">No.{recommendations.standard.bestNozzleNum} <span className="text-sm font-medium">({recommendations.standard.finalDn}mm)</span></span></li>
                          <li className="flex justify-between font-bold"><span>예상 시간:</span> <span className="font-black text-teal-700">{recommendations.standard.fastestTime} 분</span></li>
                          <li className="flex justify-between font-bold"><span>K-Factor:</span> <span className="font-black">{formatKFactorDisplay(recommendations.standard.calculatedK)}</span></li>
                          <li className="flex justify-between items-center bg-white p-1 rounded border border-teal-200 font-bold"><span>예상 ΔH:</span> <span className="font-black text-teal-700 text-lg">{recommendations.standard.expectedDH}</span></li>
                       </ul>
                       <button type="button" onClick={() => applyRecommendation(recommendations.standard)} className="w-full py-2 bg-teal-600 text-white rounded-lg text-sm font-bold hover:bg-teal-700 shadow-sm">적용하기</button>
                    </div>
                    <div className="bg-cyan-50 border-2 border-cyan-300 p-4 rounded-lg shadow-sm hover:border-cyan-500 transition-colors">
                       <h4 className="font-bold text-cyan-900 mb-3 flex items-center gap-1 border-b border-cyan-200 pb-2">안정/장시간 <span className="text-[10px] font-bold text-cyan-600 ml-auto">(ΔH {getDhTargets().stable} 내외)</span></h4>
                       <ul className="text-sm text-slate-700 space-y-2 mb-4">
                          <li className="flex justify-between font-bold"><span>사용 노즐:</span> <span className="font-black text-lg text-slate-900">No.{recommendations.stable.bestNozzleNum} <span className="text-sm font-medium">({recommendations.stable.finalDn}mm)</span></span></li>
                          <li className="flex justify-between font-bold"><span>예상 시간:</span> <span className="font-black text-cyan-700">{recommendations.stable.fastestTime} 분</span></li>
                          <li className="flex justify-between font-bold"><span>K-Factor:</span> <span className="font-black">{formatKFactorDisplay(recommendations.stable.calculatedK)}</span></li>
                          <li className="flex justify-between items-center bg-white p-1 rounded border border-cyan-200 font-bold"><span>예상 ΔH:</span> <span className="font-black text-cyan-700 text-lg">{recommendations.stable.expectedDH}</span></li>
                       </ul>
                       <button type="button" onClick={() => applyRecommendation(recommendations.stable)} className="w-full py-2 bg-cyan-600 text-white rounded-lg text-sm font-bold hover:bg-cyan-700 shadow-sm">적용하기</button>
                    </div>
                 </div>
               )}
               
               

               {(() => {
                 const eq3 = methodRev === '1e' ? null : getEq3Nozzle();
                 if (!eq3) return null;
                 return (
                   <div className="mb-4 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-600">
                     <span className="font-bold text-slate-800">흡입노즐 직경 Dn (ES 01301.1f 5.2.7.1 식 3): {eq3.dn.toFixed(2)} mm</span>
                     <span className="ml-2">(목표 {eq3.targetSL} SL · {eq3.minutes}분 기준{eq3.nearest ? `, 가장 가까운 보유 노즐 No.${eq3.nearest.num} · ${parseFloat(eq3.nearest.d).toFixed(2)} mm` : ''})</span>
                     <div className="mt-0.5 text-[11px] text-slate-500">참고용 근거 값입니다. 노즐 추천은 위의 ΔH 목표 기준 그대로입니다 (ES 01301.1f 5.2.7.1: 가장 근접하거나 한 단계 높은 것, 또는 시험자 판단).</div>
                   </div>
                 );
               })()}
               {/* 접기/펴기 엑셀 전체 리스트 */}
               <details className="mt-4 mb-4 bg-emerald-50 border border-emerald-200 rounded-lg p-2 shadow-sm">
                  <summary className="cursor-pointer text-xs font-bold text-emerald-700 hover:text-emerald-900 flex items-center justify-between gap-2">
                     <span>노즐 예측표</span>
                     <span className="text-[10px] text-slate-500">원하는 노즐 직접 선택 · 번호와 직경 편집</span>
                  </summary>
                  <div className="mt-2 flex items-center gap-2">
                    <span className="text-[11px] font-bold text-emerald-800 bg-emerald-50 border border-emerald-200 rounded px-2 py-1">{NOZZLE_GROUP_LABELS[activeNozzleGroup]} 노즐 세트</span>
                    <button type="button" onClick={saveNozzlePresets} className="px-2 py-1 text-[11px] font-bold bg-emerald-600 text-white rounded border border-emerald-700 inline-flex items-center gap-1">
                      <PresetSaveIcon />
                      저장
                    </button>
                    <button type="button" onClick={addNozzleConfig} className="px-2 py-1 text-[11px] font-bold bg-emerald-100 text-emerald-800 rounded border border-emerald-300">행 추가</button>
                    <button type="button" onClick={resetNozzleDefaults} className="px-2 py-1 text-[11px] font-bold bg-slate-100 text-slate-700 rounded border border-slate-300">{IS_DESKTOP_BUILD ? '비우기' : '초기값 복원'}</button>
                  </div>
                  <div className="mt-3 overflow-x-auto">
                     <table className="w-full text-xs text-center border-collapse border border-emerald-300">
                       <thead className="bg-emerald-100 text-slate-800">
                          <tr>
                             <th className="border border-emerald-200 p-1 font-bold">노즐번호</th>
                             <th className="border border-emerald-200 p-1 font-bold">노즐직경(mm)</th>
                             <th className="border border-emerald-200 p-1 font-bold">K-factor</th>
                             <th className="border border-emerald-200 p-1 font-bold">ΔH</th>
                             <th className="border border-emerald-200 p-1 font-bold text-emerald-800">예상시간(분)</th>
                             <th className="border border-emerald-200 p-1 font-bold">(L)</th>
                             <th className="border border-emerald-200 p-1 font-bold">(SL)</th>
                             <th className="border border-emerald-200 p-1 font-bold">(Sm³)</th>
                             <th className="border border-emerald-200 p-1 font-bold">사용</th>
                             <th className="border border-emerald-200 p-1 font-bold">삭제</th>
                          </tr>
                       </thead>
                       <tbody className="bg-white">
                          {activeNozzleSet.map((n, idx) => {
                             let k='-', dh='-', vl='-', vsl='-', vsm='-', reqTime='-', choice=null;
                             const nozzleNum = parseInt(n.num, 10);
                             const Dn = parseFloat(n.d);
                             const vs = getRawGasVelocity(), cP = parseFloat(formData.pitotFactor)||0.84, ts = getRawAvgTs(), pm = parseFloat(formData.atmPressure), ps = getRawStackPressure();
                             const tm = getTraverseMeterTempAvg();
                             
                             const validSps = formData.points.map(p => parseFloat(p.sp)).filter(v => !isNaN(v));
                             const avgSp = validSps.length === 0 ? 0 : validSps.reduce((a, b) => a + b, 0) / validSps.length;
                             const ps_ratio = (pm + avgSp / 13.6) / pm;

                             const gasComp = getGasComposition();
                             const Md = gasComp.Md, Ms = gasComp.Ms, Xw = gasComp.Xw;
                             const y = parseFloat(formData.gasMeterFactor)||1.0;
                             const dHAt = parseFloat(formData.deltaHAt);

                             if(!isNaN(nozzleNum) && !isNaN(Dn) && Dn > 0 && vs > 0 && Number.isFinite(ts) && Number.isFinite(tm) && Number.isFinite(ps) && Number.isFinite(pm) && pm > 0 && Number.isFinite(Md) && Number.isFinite(Ms) && Ms !== 0 && Number.isFinite(Xw)) {
                                const k_val = orificeKfConstant(methodRev) * Math.pow(Dn, 4) * dHAt * Math.pow(cP, 2) * Math.pow(1 - Xw / 100, 2) * (Md / Ms) * ((tm + 273) / (ts + 273)) * ps_ratio;
                                k = formatKFactorDisplay(k_val);
                                dh = calcExpectedOrificeDH(k_val, getRawAvgDp());
                                const an = Math.PI * Math.pow(Dn/2000, 2);
                                const q_base = vs * an * 60000 * (1-Xw/100) * (273/(ts+273)) * (ps/760);
                                const q_m = q_base * ((tm+273)/273) * (760/(pm + (k_val * getRawAvgDp())/13.6));
                                const q_sl = q_base * y;
                                
                                let time = Math.ceil((parseFloat(formData.targetVolume) || 1000) / q_sl);
                                if (!isFinite(time) || time <= 0) time = 0;
                                reqTime = time;
                                if (Number.isFinite(k_val) && time > 0) choice = { bestNozzleNum: nozzleNum, finalDn: Dn.toFixed(2), fastestTime: time, calculatedK: k_val };
                                
                                const v_val = q_m * time;
                                vl = v_val.toFixed(2);
                                vsl = (q_sl * time).toFixed(2);
                                vsm = ((q_sl * time) / 1000).toFixed(3);
                             }
                             const isSelected = !isNaN(nozzleNum) && formData.usedNozzleNum === String(nozzleNum);
                             return (
                               <tr key={`${idx}-${n.num}-${n.d}`} className={isSelected ? "bg-emerald-100 font-bold" : "hover:bg-emerald-50"}>
                                 <td className="border border-emerald-200 p-1 font-bold text-slate-800">
                                   <div className="flex items-center justify-center gap-1">
                                     <input
                                       type="number"
                                       step="1"
                                       value={n.num}
                                       onChange={(e) => handleNozzleConfigChange(idx, 'num', e.target.value)}
                                       className="w-16 p-1 border border-emerald-300 rounded text-center font-bold"
                                       placeholder="번호"
                                     />
                                   </div>
                                   {isSelected && (
                                     <span className="ml-1 text-[10px] bg-teal-600 text-white px-1.5 py-0.5 rounded-full shadow-sm">사용</span>
                                   )}
                                 </td>
                                 <td className="border border-emerald-200 p-1 font-bold">
                                   <input
                                     type="number"
                                     step="0.01"
                                     value={n.d}
                                     onChange={(e) => handleNozzleConfigChange(idx, 'd', e.target.value)}
                                     className="w-20 p-1 border border-emerald-300 rounded text-center font-bold"
                                     placeholder="직경"
                                   />
                                 </td>
                                 <td className="border border-emerald-200 p-1 font-black text-slate-700">{k}</td>
                                 <td className="border border-emerald-200 p-1 font-black text-emerald-700">{dh}</td>
                                 <td className="border border-emerald-200 p-1 font-black text-teal-800 bg-teal-50/50">{reqTime}</td>
                                 <td className="border border-emerald-200 p-1">{vl}</td>
                                 <td className="border border-emerald-200 p-1">{vsl}</td>
                                 <td className="border border-emerald-200 p-1">{vsm}</td>
                                 <td className="border border-emerald-200 p-1">
                                   {isSelected
                                     ? <span className="text-[11px] font-black text-emerald-700">사용 중</span>
                                     : <button type="button" disabled={!choice} onClick={() => applyRecommendation(choice, true)} className="px-2 py-1 text-[11px] font-bold rounded border border-emerald-600 bg-emerald-600 text-white hover:bg-emerald-700 disabled:opacity-40 disabled:cursor-not-allowed">선택</button>}
                                 </td>
                                 <td className="border border-emerald-200 p-1">
                                   <button type="button" onClick={() => removeNozzleConfig(idx)} className="text-red-500 hover:text-red-700 text-[11px] font-bold p-1">
                                     삭제
                                   </button>
                                 </td>
                               </tr>
                             )
                          })}
                          {activeNozzleSet.length === 0 && (
                            <tr>
                              <td className="border border-emerald-200 p-2 text-slate-500" colSpan={10}>
                                노즐이 없습니다. "행 추가"로 입력하세요.
                              </td>
                            </tr>
                          )}
                       </tbody>
                     </table>
                  </div>
               </details>

               {/* 산정 결과 요약창 */}
               <div className="bg-white p-4 border border-emerald-200 rounded-lg shadow-inner">
                  {(formData.usedNozzleNum || formData.recommendedNozzleNum) && (
                    <div className="mb-4 p-3 bg-teal-50 border border-teal-200 rounded-lg flex items-center justify-between shadow-sm">
                      <div className="flex items-center gap-2">
                        <span className="font-black text-teal-900">사용 노즐:</span>
                        <span className="text-lg font-black text-emerald-900 bg-emerald-200 px-3 py-1 border border-emerald-300 rounded-lg">
                          {/* 직접 고른 노즐이 있으면 그 노즐과 그 지름을, 없으면 적용한 노즐을 보여 준다 */}
                          No.{formData.usedNozzleNum || formData.recommendedNozzleNum}{(() => {
                            const dia = formData.usedNozzleNum ? formData.nozzleDiameter : formData.recommendedNozzleDia;
                            return dia ? ` (${dia} mm)` : '';
                          })()}
                        </span>
                      </div>
                    </div>
                  )}
                  
                  <h4 className="text-sm font-bold text-slate-800 mb-3 border-b border-slate-200 pb-2">노즐 선정 결과</h4>
                  <div className="ds-stats">
                      <div className="ds-stat">
                          <div className="ds-stat-label">가스유속(V<sub>s</sub>)</div>
                          <div className="ds-stat-value">{calcGasVelocity()}</div>
                      </div>
                      <div className="ds-stat">
                          <div className="ds-stat-label">노즐경(D<sub>n</sub>)</div>
                          <div className="ds-stat-value">{formData.nozzleDiameter || '-'}</div>
                      </div>
                      <div className="ds-stat">
                          <div className="ds-stat-label">K-Factor</div>
                          <div className="ds-stat-value">{formatKFactorDisplay(formData.kFactor)}</div>
                      </div>
                      <div className="ds-stat">
                          <div className="ds-stat-label">예상 ΔH</div>
                          <div className="ds-stat-value">{expData.dH}</div>
                      </div>
                      <div className="ds-stat">
                          <div className="ds-stat-label">예상시간(분)</div>
                          <div className="ds-stat-value">{expData.reqTime}</div>
                      </div>
                      <div className="ds-stat">
                          <div className="ds-stat-label">건조채취량(V<sub>m</sub>)</div>
                          <div className="ds-stat-value">{expData.L}</div>
                      </div>
                      <div className="ds-stat">
                          <div className="ds-stat-label">표준채취량(SL)</div>
                          <div className="ds-stat-value">{expData.SL}</div>
                      </div>
                      <div className="ds-stat">
                          <div className="ds-stat-label">표준채취량(Sm³)</div>
                          <div className="ds-stat-value">{expData.Sm3}</div>
                      </div>
                  </div>
               </div>
            </div>
            
            {/* 기본 채취 조건 */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-6 bg-slate-50 p-4 rounded-xl border border-slate-200">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">사용 노즐경 (mm)</label>
                <input 
                  type="number" step="0.01" list="nozzle-list" name="nozzleDiameter" 
                  value={formData.nozzleDiameter} onChange={handleChange} 
                  placeholder="목록 선택 또는 입력"
                  className="w-full p-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 bg-white outline-none" 
                />
                <datalist id="nozzle-list">
                  {configuredNozzles.map(n => <option key={n.num} value={n.d.toFixed(2)}>No.{n.num} ({n.d}mm)</option>)}
                </datalist>
              </div>
              <div><label className="block text-xs font-bold text-slate-700 mb-1">적용 K-Factor</label>
                <input
                  type="number"
                  step="any"
                  name="kFactor"
                  value={isKFactorEditing ? formData.kFactor : (formData.kFactor === '' ? '' : formatKFactorDisplay(formData.kFactor))}
                  onFocus={() => setIsKFactorEditing(true)}
                  onBlur={() => setIsKFactorEditing(false)}
                  onChange={handleKFactorChange}
                  className="w-full p-2 border border-slate-300 bg-white rounded-lg focus:ring-2 focus:ring-emerald-500 font-black outline-none text-slate-800"
                />
              </div>
            </div>

            </>)}

            {/* 적산유량계 기록표 */}
            <div className="mb-6">
              <div className="flex flex-col md:flex-row md:justify-between md:items-center gap-2 mb-2">
                <h3 className="text-sm font-bold text-slate-800 whitespace-nowrap shrink-0">{isFlowSheet ? '측정점별 동압·온도 기록표' : '2단계 적산유량계 기록표'}</h3>
                <div className="flex flex-wrap items-center gap-2 justify-end">
                    <label className="flex items-center gap-1 text-[11px] font-bold text-slate-700 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1" title="통합시료채취기록부의 시작 시각에 쓰입니다">
                      채취 시작
                      <input
                        type="time"
                        name="samplingStartTime"
                        value={formData.samplingStartTime || ''}
                        onChange={handleChange}
                        className="p-1 border border-slate-300 rounded text-center text-xs outline-none focus:ring-2 focus:ring-emerald-500 bg-white"
                      />
                      <button type="button" className={NOW_BUTTON_CLASS} title="지금 시각을 채취 시작에 넣습니다" onClick={(e) => { e.preventDefault(); unsavedRef.current = true; handleChange({ target: { name: 'samplingStartTime', value: nowClock() } }); }}>지금</button>
                    </label>
                    <label className="flex items-center gap-1 text-[11px] font-bold text-slate-700 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1" title="통합시료채취기록부의 종료 시각에 쓰입니다">
                      {isFlowSheet ? '측정 종료' : '채취 종료'}
                      <input
                        type="time"
                        name="samplingEndTime"
                        value={formData.samplingEndTime || ''}
                        onChange={handleChange}
                        className="p-1 border border-slate-300 rounded text-center text-xs outline-none focus:ring-2 focus:ring-emerald-500 bg-white"
                      />
                      <button type="button" className={NOW_BUTTON_CLASS} title="지금 시각을 종료에 넣습니다" onClick={(e) => { e.preventDefault(); unsavedRef.current = true; handleChange({ target: { name: 'samplingEndTime', value: nowClock() } }); }}>지금</button>
                    </label>
                    <label className="flex items-center gap-1 text-[11px] font-bold text-slate-700 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1">
                      {isFlowSheet ? '총 측정시간' : '총 채취시간'}
                      <input
                        type="number"
                        step="1"
                        min="1"
                        value={tableTotalMinutes}
                        onChange={(e) => setTableTotalMinutes(e.target.value)}
                        placeholder={String(parseFloat(formData.planSamplingTime) > 0 ? formData.planSamplingTime : DEFAULT_MEASURE_TOTAL_MINUTES)}
                        className="w-16 p-1 border border-slate-300 rounded text-center text-xs outline-none focus:ring-2 focus:ring-emerald-500 bg-white"
                        title="비워 두면 1단계의 예상 채취시간을 쓰고, 없으면 60분으로 봅니다"
                      />
                      분
                    </label>
                    <button type="button" onClick={applySamplingPointsToTable} className="py-2 px-5 bg-emerald-600 text-white rounded-lg font-bold text-sm hover:bg-emerald-700 shadow-sm transition-colors border border-emerald-700">
                      표 다시 만들기
                    </button>
                    {(() => {
                      const plan = getTableGenerationPlan();
                      if (!plan) return <span className="w-full text-right text-[11px] text-amber-700 font-bold">굴뚝 내경(1번 섹션)을 입력하면 표가 만들어집니다</span>;
                      const changed = plan.adjustedTotal !== plan.requestedTotal;
                      return (
                        <span className={`w-full text-right text-[11px] font-bold ${changed ? 'text-amber-700' : 'text-emerald-700'}`}>
                          {plan.summary}
                          {changed ? ` · ${plan.requestedTotal}분을 지점마다 같은 시간이 되게 ${plan.adjustedTotal}분으로 조정` : ''}
                        </span>
                      );
                    })()}
                  </div>
              </div>
              
              {(() => {
                const st = getTargetVolumeStatus();
                if (!st) return null;
                return (
                  <div role="status" className="sp-volume-note mb-2" data-state={st.reached ? 'ok' : 'short'}>
                    <strong>{st.reached ? '목표 채취량 채움' : '목표 채취량 부족'}</strong>
                    <span>{st.text} (표준상태 환산 기준)</span>
                  </div>
                );
              })()}
              <StickyScrollX className="overflow-x-auto border border-slate-300 rounded-xl shadow-sm">
                <table className={`sp-pin-table fill-drag-table w-full text-xs text-center ${isFlowSheet ? 'min-w-[560px]' : 'min-w-[900px]'}`} style={{ '--sp-pin-w': '44px' }}>
                  <thead className="bg-slate-100 text-slate-700 border-b border-slate-300 sticky z-10" style={{ top: 'var(--sp-pin-top, 0px)' }}>
                    <tr>
                      <th className="sp-pin-0 p-1 font-bold whitespace-nowrap">순번</th>
                      <th className="sp-pin-1 p-1 font-bold whitespace-nowrap">채취점</th>
                      <th className="p-1 font-bold whitespace-nowrap">누적 시간<br/>(분)</th>
                      <th className="p-1 font-bold whitespace-nowrap">배출가스<br/>온도(T<sub>s</sub>, ℃)</th>
                      <th className="p-1 font-bold text-emerald-700 whitespace-nowrap">동압<br/>(Δp)</th>
                      <th className="p-1 font-bold whitespace-nowrap">정압<br/>(mmH₂O)</th>
                      {!isFlowSheet && <th className="p-1 font-bold text-teal-700 whitespace-nowrap">오리피스압<br/>(ΔH)</th>}
                      {!isFlowSheet && <th className="p-1 font-bold whitespace-nowrap">적산유량<br/>(V<sub>m</sub>, L)</th>}
                      {!isFlowSheet && <th className="p-1 font-bold whitespace-nowrap">미터온도(T<sub>m</sub>, ℃)<br/><span className="text-[10px] text-slate-500">입구 | 출구</span></th>}
                      {!isFlowSheet && <th className="p-1 font-bold whitespace-nowrap">진공압<br/>(mmHg)</th>}
                      {!isFlowSheet && <th className="p-1 font-bold whitespace-nowrap">임핀저<br/>온도(℃)</th>}
                      <th className="p-1 font-bold whitespace-nowrap">배출가스<br/>속도(m/s)</th>
                      <th className="p-1 font-bold whitespace-nowrap">배출가스보정<br/>밀도(kg/m³)</th>
                      {!isFlowSheet && <th className="p-1 font-bold whitespace-nowrap">수분량<br/>(ml)</th>}
                      {!isFlowSheet && <th className="p-1 font-black text-emerald-600 border-l border-slate-300 whitespace-nowrap">순간 등속<br/>(I%)</th>}
                      <th className="p-1"></th>
                    </tr>
                  </thead>
                  <tbody className="bg-white">
                    {formData.gasMeters.map((meter, idx) => {
                      const isStartRow = idx === 0;
                      const rowRate = calcRowIsokineticRate(idx);
                      const rowVelocity = calcRowGasVelocity(idx);
                      const rowDensity = calcRowCorrectedGasDensity(idx);
                      const rowMoisture = calcRowMoistureCapture(idx);
                      const isRateValid = rowRate !== '-' && isIsokineticInRange(parseFloat(rowRate));
                      
                      return (
                        <tr key={`meter-row-${idx}`} className={`border-b border-slate-100 last:border-0 hover:bg-slate-50 transition-colors`}>
                          <td className="sp-pin-0 p-1 font-bold text-slate-500 w-8">{isStartRow ? '초기' : idx}</td>
                          <td className="sp-pin-1 p-1 w-12">
                            {isStartRow ? (
                              <span className="font-bold text-slate-400">시작</span>
                            ) : (
                              <input type="text" value={meter.pointNum} onChange={(e) => handleGasMeterChange(idx, 'pointNum', e.target.value)} placeholder="입력" className="w-full p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                            )}
                          </td>
                          <td className="p-1 w-12">
                            {isStartRow ? (
                              <span className="font-bold text-slate-400">0</span>
                            ) : (
                              <input type="number" step="0.1" value={meter.time} onChange={(e) => handleGasMeterChange(idx, 'time', e.target.value)} placeholder="5" className="w-full p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                            )}
                          </td>
                          <td className="p-1 w-14">
                            <input type="number" step="0.1" value={meter.stackTemp} onChange={(e) => handleGasMeterChange(idx, 'stackTemp', e.target.value)} placeholder="Ts" className={`w-full p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500 ${isStartRow ? 'bg-slate-50' : ''}`} />
                          </td>
                          
                          <td className="p-1 w-14">
                            <input type="number" step="0.1" value={meter.dp} onChange={(e) => handleGasMeterChange(idx, 'dp', e.target.value)} placeholder="Δp" className="w-full p-1 border border-emerald-300 bg-emerald-50 rounded text-center font-bold outline-none focus:ring-2 focus:ring-emerald-500" />
                          </td>
                          <td className="p-1 w-14">
                            <input type="number" step="0.1" value={meter.sp || ''} onChange={(e) => handleGasMeterChange(idx, 'sp', e.target.value)} placeholder="Ps" className={`w-full p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500 ${isStartRow ? 'bg-slate-50' : ''}`} />
                          </td>
                          {!isFlowSheet && (
                          <td className="p-1 w-14">
                            <input type="number" step="0.1" value={meter.pressure} onChange={(e) => handleGasMeterChange(idx, 'pressure', e.target.value)} placeholder="ΔH" className="w-full p-1 border border-teal-300 bg-teal-50 rounded text-center font-black text-teal-800 outline-none focus:ring-2 focus:ring-teal-500" />
                          </td>
                          )}
                          {!isFlowSheet && (
                          <td className="p-1 w-20">
                            <input type="number" step="0.1" value={meter.volume} onChange={(e) => handleGasMeterChange(idx, 'volume', e.target.value)} className={`w-full p-1 border ${isStartRow ? 'border-slate-300 bg-slate-100 text-slate-900 font-bold' : 'border-slate-200 bg-white font-medium'} rounded text-center outline-none focus:ring-2 focus:ring-emerald-500`} placeholder={isStartRow ? '초기유량' : 'Vm'} />
                          </td>
                          )}
                          
                          {!isFlowSheet && (
                          <td className="p-1 w-28">
                            <div className="flex items-center gap-1">
                              <input type="number" step="0.1" value={meter.tmIn} onChange={(e) => handleGasMeterChange(idx, 'tmIn', e.target.value)} placeholder="입구" className="w-1/2 p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                              <input type="number" step="0.1" value={meter.tmOut} onChange={(e) => handleGasMeterChange(idx, 'tmOut', e.target.value)} placeholder="출구" className="w-1/2 p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500" />
                            </div>
                          </td>
                          )}
                          
                          {!isFlowSheet && (
                          <td className="p-1 w-14">
                            <input type="number" step="0.1" value={meter.vacuum} onChange={(e) => handleGasMeterChange(idx, 'vacuum', e.target.value)} placeholder="압" className={`w-full p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500 ${isStartRow ? 'bg-slate-50' : ''}`} />
                          </td>
                          )}
                          {!isFlowSheet && (
                          <td className="p-1 w-14">
                            <input type="number" step="0.1" value={meter.impingerTemp} onChange={(e) => handleGasMeterChange(idx, 'impingerTemp', e.target.value)} placeholder="온도" className={`w-full p-1 border border-slate-200 rounded text-center outline-none focus:ring-2 focus:ring-emerald-500 ${isStartRow ? 'bg-slate-50' : ''}`} />
                          </td>
                          )}
                          <td className="p-1 w-16">
                            <span className={`inline-block w-full py-1 rounded-lg font-bold ${rowVelocity === '-' ? 'text-slate-400 bg-slate-100' : 'text-slate-900 bg-slate-50 border border-slate-200'}`}>
                              {rowVelocity}
                            </span>
                          </td>
                          <td className="p-1 w-16">
                            <span className={`inline-block w-full py-1 rounded-lg font-bold ${rowDensity === '-' ? 'text-slate-400 bg-slate-100' : 'text-slate-900 bg-slate-50 border border-slate-200'}`}>
                              {rowDensity}
                            </span>
                          </td>
                          {!isFlowSheet && (
                          <td className="p-1 w-20">
                            <span className={`inline-block w-full py-1 rounded-lg font-bold ${rowMoisture === '-' ? 'text-slate-400 bg-slate-100' : 'text-slate-900 bg-slate-50 border border-slate-200'}`}>
                              {rowMoisture}
                            </span>
                          </td>
                          )}
                          
                          {!isFlowSheet && (
                          <td className="p-1 border-l border-slate-200 w-20 ds-iso-cell">
                            {rowRate === '-' ? (
                              <span className="ds-iso-empty">-</span>
                            ) : (
                              <span className={`ds-iso-value ${isRateValid ? 'is-ok' : 'is-out sp-shake'}`} title={isRateValid ? '등속 범위(90~110%) 안' : '등속 범위(90~110%) 밖'}>{showIsokinetic(parseFloat(rowRate))}%</span>
                            )}
                          </td>
                          )}
                          <td className="p-1 w-8">
                            {!isStartRow && <button type="button" onClick={() => removeGasMeter(idx)} className="text-red-500 hover:text-red-700 text-xs font-bold p-1 transition-colors">삭제</button>}
                          </td>
                        </tr>
                      );
                    })}
                    <tr className="bg-slate-100 border-t-2 border-slate-300 font-bold text-slate-800">
                      <td className="sp-pin-0 p-1">평균</td>
                      <td className="sp-pin-1 p-1">-</td>
                      <td className="p-1">{meterTableAverages.time}</td>
                      <td className="p-1">{meterTableAverages.stackTemp}</td>
                      <td className="p-1">{meterTableAverages.dp}</td>
                      <td className="p-1">{meterTableAverages.sp}</td>
                      {!isFlowSheet && <td className="p-1">{meterTableAverages.pressure}</td>}
                      {!isFlowSheet && <td className="p-1">{meterTableAverages.volume}</td>}
                      {!isFlowSheet && <td className="p-1">{meterTableAverages.tmPair}</td>}
                      {!isFlowSheet && <td className="p-1">{meterTableAverages.vacuum}</td>}
                      {!isFlowSheet && <td className="p-1">{meterTableAverages.impingerTemp}</td>}
                      <td className="p-1">{meterTableAverages.velocity}</td>
                      <td className="p-1">{meterTableAverages.density}</td>
                      {!isFlowSheet && <td className="p-1">{meterTableAverages.moisture}</td>}
                      {!isFlowSheet && <td className="p-1 text-emerald-700">{meterTableAverages.rate === '-' ? '-' : `${meterTableAverages.rate}%`}</td>}
                      <td className="p-1"></td>
                    </tr>
                  </tbody>
                </table>
              </StickyScrollX>
              <p className="mt-2 text-[11px] text-slate-500">표 채우기: 칸에서 <b>Ctrl+D</b> 윗칸 값 복사 · <b>Ctrl+Shift+D</b> 지금 값을 아래 끝까지 채우기 · 칸 오른쪽 아래 <b>작은 네모</b>를 끌면 지나간 칸에 같은 값</p>
              <button type="button" onClick={addGasMeter} className="w-full mt-2 py-2 text-emerald-700 bg-emerald-100 hover:bg-emerald-200 rounded-lg text-sm font-bold border border-emerald-300 transition-colors shadow-sm">
                측정 기록 칸 추가
              </button>
            </div>

            {/* 유량계 기록 요약표 */}
            <div className={`grid grid-cols-1 ${isFlowSheet ? 'md:grid-cols-3' : 'md:grid-cols-6'} gap-4 mb-6`}>
              <div className="ds-stat">
                <span className="ds-stat-label">{isFlowSheet ? '총 측정 시간 (분)' : '총 채취 시간 (분)'}</span>
                <span className="ds-stat-value">{getSamplingMinutes()}</span>
              </div>
              {isFlowSheet && (
                <>
                  <div className="ds-stat">
                    <span className="ds-stat-label">평균 유속 (V<sub>s</sub>, m/s)</span>
                    <span className="ds-stat-value">{calcFinalGasVelocity()}</span>
                  </div>
                  <div className="ds-stat">
                    <span className="ds-stat-label">측정 행 수</span>
                    <span className="ds-stat-value">{getMeterRowsWithVolume().filter((_, i) => i > 0 || !isFlowSheet).length}</span>
                  </div>
                </>
              )}
              {!isFlowSheet && (<>
              <div className="ds-stat">
                <span className="ds-stat-label">총 시료채취량 (m³, Yd 적용)</span>
                <span className="ds-stat-value">{calcGasMeterVolDiffM3()}</span>
              </div>
              <div className="ds-stat">
                <span className="ds-stat-label">표준 채취량 (SL)</span>
                <span className="ds-stat-value">{calcVmStdSL()}</span>
              </div>
              <div className="ds-stat">
                <span className="ds-stat-label">표준 채취량 (Sm³)</span>
                <span className="ds-stat-value">{calcVmStdSm3()}</span>
              </div>
              <div className="ds-stat">
                <span className="ds-stat-label">평균 온도 (T<sub>m</sub>, ℃)</span>
                <span className="ds-stat-value">{calcAvgTm()}</span>
              </div>
              <div className="ds-stat">
                <span className="ds-stat-label">평균 오리피스압 (ΔH)</span>
                <span className="ds-stat-value">{calcAvgOrifice()}</span>
              </div>
              </>)}
            </div>

            {!isFlowSheet && (
            <div className="bg-white p-5 rounded-2xl flex flex-col justify-between shadow-lg border-2 border-slate-300">
              <div className="mb-4">
                <div>
                  <h3 className="font-black text-lg text-slate-900 tracking-tight">등속흡인율</h3>
                  <p className="text-xs text-slate-600 mt-1">적합 범위 90~110%</p>
                </div>
              </div>
              
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mt-2">
                <div className="bg-slate-100 p-4 rounded-xl border border-slate-300 flex flex-col items-center justify-center">
                  <span className="text-xs text-slate-700 mb-1 font-bold">사전 수분량 기준 (전체)</span>
                  <div className="text-3xl font-black text-slate-900">{(() => { const v = showIsokinetic(calcIsokineticRateRaw(false)); return Number.isFinite(parseFloat(v)) ? <>{v}<span className="text-base ml-1 text-slate-600">%</span></> : '-'; })()}</div>
                </div>
                <div className="bg-slate-900 p-4 rounded-xl border border-slate-800 flex flex-col items-center justify-center shadow-md relative overflow-hidden">
                  <div className="absolute top-0 left-0 w-full h-1 bg-white/50"></div>
                  <span className="text-xs text-slate-200 mb-1 font-bold">사후 수분량 기준 (최종)</span>
                  <div className="text-4xl font-black text-white">{(() => { const v = showIsokinetic(calcIsokineticRateRaw(true)); return Number.isFinite(parseFloat(v)) ? <>{v}<span className="text-xl ml-1 text-slate-200">%</span></> : <span className="text-2xl text-slate-200">사후 수분량 입력 전</span>; })()}</div>
                </div>
              </div>

              <div className="mt-5 flex justify-end">
                {calcIsokineticRate(true) !== '-' && (
                  <div>
                    {isIsokineticInRange(calcIsokineticRateRaw(true)) ? 
                      <span className="flex items-center text-white text-sm font-bold bg-green-700 px-4 py-2 rounded-full shadow-sm">적합</span> : 
                      <span className="sp-shake flex items-center text-white text-sm font-bold bg-red-600 px-4 py-2 rounded-full shadow-sm">부적합 (재측정 필요)</span>
                    }
                  </div>
                )}
              </div>
            </div>
            )}
          </div>
          )}

          {/* 섹션 6: 시료 분석 및 비고 */}
          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200">
            <h2 className="ds-sec-title">
              <span className="ds-sec-num">{isFlowSheet ? 5 : 6}</span>
              {isDustSheet ? '먼지 시료 무게 및 최종 결과' : (isFlowSheet ? '유량 산출 결과 및 비고' : '최종 결과 및 비고')}
            </h2>
            
            {isDustSheet && (
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 mb-6">
                <div className="lg:col-span-2 grid grid-cols-3 gap-4 border border-slate-200 p-4 rounded-xl bg-slate-50 h-fit">
                  <div><label className="block text-xs font-bold text-slate-700 mb-1">여과지 번호</label>
                    <input type="text" name="filterId" value={formData.filterId} onChange={handleChange} placeholder={getSamplingLogSampleNoForReport(selectedSheet || 'dust', formData)} className="w-full p-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-teal-500 outline-none" />
                    <p className="mt-1 text-[10px] text-slate-500 leading-snug">비워 두면 엑셀의 여과지 번호 칸에 통합시료채취기록부의 시료번호가 들어갑니다.</p></div>
                  <div><label className="block text-xs font-bold text-slate-700 mb-1">채취 전 무게 (mg)</label>
                    <input type="number" step="0.0001" name="filterInitial" value={formData.filterInitial} onChange={handleChange} placeholder="0.0000" className="w-full p-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-teal-500 outline-none" /></div>
                  <div><label className="block text-xs font-bold text-slate-700 mb-1">채취 후 무게 (mg)</label>
                    <input type="number" step="0.0001" name="filterFinal" value={formData.filterFinal} onChange={handleChange} placeholder="0.0000" className="w-full p-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-teal-500 outline-none" /></div>
                </div>
                <div className="lg:col-span-1 bg-teal-50 p-4 rounded-xl border border-teal-200 flex flex-col justify-center items-center text-teal-900 shadow-inner">
                  <span className="text-xs font-bold mb-1">포집된 먼지 무게 (W<sub>d</sub>)</span>
                  <span className="text-3xl font-black text-teal-700">{calcDustWeightDiff()} <span className="text-sm font-normal">mg</span></span>
                </div>
              </div>
            )}

            {/* 최종 농도 산출 결과 패널 */}
            {(() => {
              const finalRateRaw = calcIsokineticRateRaw(true);
              const finalRate = showIsokinetic(finalRateRaw);
              const finalRateNum = parseFloat(finalRate);
              const rateState = !Number.isFinite(finalRateNum) ? 'none' : (isIsokineticInRange(finalRateRaw) ? 'ok' : 'out');
              const volumeStatus = getTargetVolumeStatus();
              const items = [
                { label: '표준 습가스 유량', sym: 'Qsw', value: gasFlowRates.wet, unit: 'Sm³/hr' },
                { label: '표준 건조가스 유량', sym: 'Qs', value: gasFlowRates.dry, unit: 'Sm³/hr' },
                { label: '배출가스 유속', sym: 'Vs', value: calcFinalGasVelocity(), unit: 'm/s' },
                ...(isDustSheet ? [
                  { label: '실측 먼지 농도', sym: 'C', value: calcDustConcentrations().actualShown, unit: 'mg/Sm³' },
                  // 표준산소농도를 적지 않았으면 보정하지 않으므로 보정 농도 칸을 두지 않는다 (예전에는 '보정 제외'라고 적고 실측과 같은 값을 보였다)
                  ...(String(formData.standardO2 ?? '').trim() ? [{ label: 'O₂ 보정 농도', sym: 'Cc', value: calcDustConcentrations().correctedShown, unit: 'mg/Sm³', strong: true }] : []),
                ] : []),
              ];
              return (
                <section className="ds-ledger mb-6" aria-label="최종 산출 결과">
                  <div className="ds-ledger-head">
                    <span className="ds-ledger-title">최종 산출 결과</span>
                    {!isFlowSheet && (
                      <span className={`ds-ledger-status is-${rateState}${rateState === 'out' ? ' sp-shake' : ''}`}>
                        등속흡인율 <strong>{Number.isFinite(finalRateNum) ? `${finalRate}%` : '-'}</strong>
                        <span className="ds-ledger-status-note">{rateState === 'ok' ? '90~110% 적합' : rateState === 'out' ? '90~110% 밖' : '기록표 입력 전'}</span>
                      </span>
                    )}
                    {volumeStatus && (
                      <span className={`ds-ledger-status is-${volumeStatus.reached ? 'ok' : 'out'}`}>
                        표준 채취량 <strong>{volumeStatus.std.toFixed(1)} SL</strong>
                        <span className="ds-ledger-status-note">{volumeStatus.reached ? `목표 ${volumeStatus.target} SL 채움` : `목표 ${volumeStatus.target} SL까지 ${volumeStatus.short.toFixed(1)} SL 부족`}</span>
                      </span>
                    )}
                  </div>
                  <dl className="ds-ledger-row">
                    {items.map((item) => (
                      <div key={item.sym} className={`ds-ledger-item${item.strong ? ' is-strong' : ''}`}>
                        <dt>{item.label} <span className="ds-sym">{item.sym}</span></dt>
                        <dd><span className="ds-num">{item.value}</span><span className="ds-unit">{item.unit}</span></dd>
                      </div>
                    ))}
                  </dl>
                </section>
              );
            })()}

            <div className="mt-2">
              <label className="block text-xs font-bold text-slate-700 mb-1">현장 특이사항 및 비고</label>
              <textarea name="remarks" value={formData.remarks} onChange={handleChange} rows="2" className="w-full p-3 border border-slate-300 rounded-xl focus:ring-2 focus:ring-emerald-500 outline-none bg-slate-50/50" placeholder="측정공 상태, 장비 특이점 등"></textarea>
            </div>
          </div>

          {/* 저장·새 기록지 버튼 줄: 화면 아래에 붙어 스크롤해도 따라온다 */}
          <div className="ds-actionbar flex items-center justify-center gap-4 mt-8 pb-8 border-b-2 border-slate-200 border-dashed">
            <button type="button" onClick={startNewRecord} className="px-8 py-3.5 bg-white border border-slate-300 text-slate-700 font-bold rounded-xl hover:bg-slate-50 transition-colors shadow-sm">
              새 기록지 작성
            </button>
            <button type="button" onClick={exportCurrentWithCheck} className="px-8 py-3.5 bg-white border border-slate-300 text-slate-700 font-bold rounded-xl hover:bg-slate-50 transition-colors shadow-sm">
              현재 내용 엑셀로 추출
            </button>
            <button type="submit" className={`px-8 py-3.5 text-white font-bold rounded-xl transition-colors shadow-md ${activeTheme.primaryButton}`}>
              기록부 데이터 저장
            </button>
          </div>
        </form>

        <div className="bg-white p-6 rounded-2xl shadow-sm mt-8 text-slate-800 border border-slate-200">
          <div className="flex flex-col md:flex-row justify-between items-center mb-6 gap-4 border-b border-slate-200 pb-4">
            <h2 className="text-lg font-bold text-slate-900">
              저장된 종합 리포트 ({displayUserNameWithFallback})
            </h2>
            <div className="flex items-center gap-2">
              <span className="text-[11px] text-slate-500 font-bold">선택 {sheetCheckedReportKeysValid.length}건</span>
              <button
                onClick={handleDeleteCheckedSheetReports}
                className="px-3 py-1.5 border border-red-300 text-red-600 bg-white hover:bg-red-50 font-bold rounded-lg text-xs"
              >
                선택 삭제
              </button>
              <button
                onClick={handleCopyCheckedReportsToCurrentSheet}
                className={`px-3 py-1.5 text-white font-bold rounded-lg text-xs ${activeTheme.primaryButton}`}
              >
                선택 항목을 이 기록부로 복사
              </button>
              <button
                onClick={handleExportSelectedTemplateExcel}
                className={`px-3 py-1.5 text-white font-bold rounded-lg text-xs ${activeTheme.primaryButton}`}
              >
                선택 항목 엑셀로 추출
              </button>
            </div>
          </div>

          <div className={`grid grid-cols-1 ${isFlowSheet ? 'md:grid-cols-1' : isDustSheet ? 'md:grid-cols-4' : 'md:grid-cols-3'} gap-3 mb-4`}>
            <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 text-center">
              <p className="text-[11px] text-slate-500 font-bold">저장 건수</p>
              <p className="text-2xl font-black text-slate-900">{savedData.length}</p>
            </div>
            {!isFlowSheet && (<>
            <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 text-center">
              <p className={`text-[11px] font-bold ${activeTheme.accentText}`}>등속 적합</p>
              <p className={`text-2xl font-black ${activeTheme.accentText}`}>{savedFitCount}</p>
            </div>
            <div className="bg-red-50 border border-red-200 rounded-lg p-3 text-center">
              <p className="text-[11px] text-red-600 font-bold">등속 부적합</p>
              <p className="text-2xl font-black text-red-600">{savedFailCount}</p>
            </div>
            {isDustSheet && (
            <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 text-center">
              <p className="text-[11px] text-slate-500 font-bold">평균 실측농도</p>
              <p className="text-2xl font-black text-slate-900">{savedAvgActualC}</p>
            </div>
            )}
            </>)}
          </div>

          {savedData.length > 0 && renderReportSearch(savedData.length, savedDataShown.length)}
          {renderReportGroupTable({
            groups: groupSheetReportsForLog(savedDataShown, resolveReportSheetId, null, { includeBlank: true }),
            checkedSet: sheetCheckedReportKeySet,
            toggleCheck: toggleSheetReportCheck,
            allChecked: isAllSheetReportsChecked,
            toggleAll: toggleSheetAllReportChecks,
            allowCopy: true,
            emptyText: reportSearchWords.length ? '찾는 말에 맞는 리포트가 없습니다.' : activeUser
              ? (isUserUnlocked ? '현재 사용자의 저장 리포트가 없습니다.' : '로그인하면 저장 리포트가 표시됩니다.')
              : '로그인하거나 새 계정을 만들어주세요.',
          })}
        </div>

      </div>
    </div>
  );
}
