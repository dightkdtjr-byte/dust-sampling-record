# 계산 엔진 (시험기록부 프로그램 안에서 엑셀 수식 계산)

`build_program.py` 가 `recalc.bundle.js` 를 프로그램의 `<script id="recalcSrc">` 자리에 그대로 넣는다.
페이지에 `window.LabRecalc = { recalcWorkbookCaches, computeCells, version }` 가 생긴다.
빌드할 때 인터넷은 쓰지 않는다 (미리 만든 묶음을 저장소에 둠).

| 파일 | 내용 |
|---|---|
| `xlsxRecalc.mjs` | 엔진. 기록부 19종에 맞춰 고친 사본 (원본 `src/xlsxRecalc.js`). `compat:'excel'` 이 기본 |
| `entry.mjs` | 묶음 입구: `window.LabRecalc`, `computeCells(zip, {cells, inputs, today, compat, write})` |
| `recalc.bundle.js` | 위 두 파일 + fast-formula-parser 를 한 파일로 묶은 것 (369,108 바이트, md5 는 아래) |
| `LICENSES.txt` | 묶음에 들어간 외부 라이브러리의 사용 허가 글 |

## 묶음 다시 만들기 (인터넷 없이)

저장소 맨 위에서 `npm ci` 를 한 번 해 둔 상태(이미 `node_modules/` 에 `fast-formula-parser` 와 `esbuild` 가 있음)에서:

```bash
cd tools/labform
../../node_modules/@esbuild/linux-x64/bin/esbuild vendor/entry.mjs --bundle --format=iife --platform=browser \
  --minify --target=es2019 --outfile=vendor/recalc.bundle.js
md5sum vendor/recalc.bundle.js
```

- esbuild 0.27.3, fast-formula-parser 1.0.19 (chevrotain 7.1.2, jstat 1.9.6, bessel 1.0.2, bahttext 1.1.0,
  regexp-to-ast 0.5.0) 로 만들면 지금 파일과 바이트까지 같다:
  `recalc.bundle.js` md5 `3c826f53985e6326338daefa03c0da78`, `xlsxRecalc.mjs` md5 `2dc7a7e3c99c898dfae19c16ae21ace4`.
- macOS·Windows 는 `@esbuild/<플랫폼>/bin/esbuild` 경로만 다르다.
- 엔진을 고치면 묶음을 다시 만들고 `entry.mjs` 의 `version` 을 올린다. 이 값은 값 넣기 상태 해시(`entryHash`)에 들어가
  화면 결과를 다시 계산하게 한다.

## 확인

`verify_js/recalc_lo.cjs` (golden 19종의 모든 수식 칸을 브라우저에서 계산해 리브레오피스 값과 견줌)와
`검증결과.md` 의 "계산 엔진" 절.

## 사용 허가

- fast-formula-parser — MIT License, Copyright (c) 2019 Dishu(Lester) Lyu
- jstat — MIT License, Copyright (c) 2013 jStat
- bahttext — MIT License, Copyright (c) 2017 Nathachai Thongniran
- regexp-to-ast — MIT License, Copyright (c) 2018 Shahar Soel
- bessel — Apache License 2.0, Copyright (C) 2013-present SheetJS
- chevrotain — Apache License 2.0

전문은 `LICENSES.txt`. 프로그램 HTML 에 넣을 때 `build_program.py` 가 묶음 앞에 위 이름·허가 한 줄(`/*! … */`)을 붙인다.
