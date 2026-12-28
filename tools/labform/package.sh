#!/bin/bash
# 묶기: work/rounds/final/시험기록부.html (+ 기록부 폴더) → work/시험기록부_v3.0.0.zip, 통합 work/LABVAULT.html, work/LABVAULT_실행.zip
#   bash tools/labform/package.sh
set -e; cd "$(dirname "$0")"; W=work/rounds/final; P=work/pkg
rm -rf $P; mkdir -p $P/기록부; cp "$W/시험기록부.html" 사용법.txt $P/; [ -f "$W/검증결과.md" ] && cp "$W/검증결과.md" $P/
python3 -I form_files.py "$W/시험기록부.html" $P/기록부   # 프로그램에 든 양식과 같은 파일
rm -f work/시험기록부_v3.0.0.zip; (cd $P && zip -q -r ../시험기록부_v3.0.0.zip .)
cp "$W/시험기록부.html" ../suite/apps/시험기록부.html
python3 -I ../suite/build_suite.py ../suite/suite.json work/LABVAULT.html
L=work/lz; rm -rf $L; mkdir -p $L; cp ../suite/launcher/* $L/; cp work/LABVAULT.html $L/; rm -f work/LABVAULT_실행.zip; (cd $L && zip -q -r ../LABVAULT_실행.zip .)
ls -la work/*.zip work/LABVAULT.html
