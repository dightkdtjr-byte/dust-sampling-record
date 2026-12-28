#!/bin/bash
# 묶기: work/rounds/final/시험기록부.html (+ 기록부 폴더) → work/시험기록부_v3.0.0.zip, 통합 work/LABVAULT.html, work/LABVAULT_실행.zip
#   bash tools/labform/package.sh [기록부 폴더(없으면 work/rounds/final/golden)]
set -e; cd "$(dirname "$0")"; W=work/rounds/final; G="${1:-$W/golden}"; P=work/pkg
rm -rf $P; mkdir -p $P/기록부; cp "$W/시험기록부.html" 사용법.txt $P/; [ -f "$W/검증결과.md" ] && cp "$W/검증결과.md" $P/
cp "$G"/*.xls* $P/기록부/
python3 -I -c "import sys; sys.path.insert(0, '.'); import hg_cond, glob; p, = glob.glob('$P/기록부/*수은*'); d = hg_cond.fix(open(p, 'rb').read()); open(p, 'wb').write(d)"   # 수은 조작조건: 그림 → 글자
rm -f work/시험기록부_v3.0.0.zip; (cd $P && zip -q -r ../시험기록부_v3.0.0.zip .)
cp "$W/시험기록부.html" ../suite/apps/시험기록부.html
python3 -I ../suite/build_suite.py ../suite/suite.json work/LABVAULT.html
L=work/lz; rm -rf $L; mkdir -p $L; cp ../suite/launcher/* $L/; cp work/LABVAULT.html $L/; rm -f work/LABVAULT_실행.zip; (cd $L && zip -q -r ../LABVAULT_실행.zip .)
ls -la work/*.zip work/LABVAULT.html
