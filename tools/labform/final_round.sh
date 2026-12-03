#!/bin/bash
# 최종 회차: 최종 코드로 처음부터 + 방식 3(무작위)·5(정적 감사·다른 엔진)·6(인쇄)·7(프로그램↔엑셀)·9(극단값)·10(프로그램 계산)
#  … 17(기기 자료 시트 원본 유지)·18(기기 값 "-"·글자·음수)·19(인쇄 쪽: 표 갈라짐·잘린 병합·실제 PDF 쪽수)·20(계산식 그림)
#  … 21(로우데이터 붙여넣기)·22(측정값 유효숫자)·23(파일 내부 연결)·24(재검증 결함 회귀)·25(기기 조작조건 파장)·26(기기 자료 위치 어긋남)·27(독립 점검 결함 회귀)
cd "$(dirname "$0")"
W=work/rounds/final
./verify_round.sh final > /dev/null 2>&1
log(){ echo "[$(date +%H:%M:%S)] $*" | tee -a $W/summary.txt; }
python3 -I random_test.py $W/golden $W/master.json $W/rand 8 99 > $W/random.log 2>&1; log "방식3 무작위: $(head -1 $W/random.log)"
python3 -I audit_round.py $W/golden $W/master.json $W/audit > $W/audit.log 2>&1; log "방식5 정적 감사: $(head -1 $W/audit.log)"
(cd /tmp/claude-0/-home-user-dust-sampling-record/1c05a7b3-347e-5a3c-9019-6431ab941f16/scratchpad/ffp && node engine_eval.js $OLDPWD/$W/audit 2>&1 | grep -v "^ *at \|^#ERROR") > $W/engine.log; log "방식5 다른 엔진: $(head -1 $W/engine.log)"
python3 -I visual_round.py $W/golden $W/master.json $W/visual > $W/visual.log 2>&1; log "방식6 인쇄: $(tail -1 $W/visual.log)"
mkdir -p $W/p7 && (cd /tmp/claude-0/-home-user-dust-sampling-record/1c05a7b3-347e-5a3c-9019-6431ab941f16/scratchpad && node e2e2.js "$OLDPWD/$W/시험기록부.html" "$OLDPWD/$W/p7") > $W/p7.log 2>&1
python3 -I program_vs_excel.py $W/p7 > $W/p7compare.log 2>&1; log "방식7 프로그램↔엑셀: $(head -1 $W/p7compare.log)"
python3 -I edge_test.py $W/golden $W/master.json $W/edge > $W/edge.log 2>&1; log "방식9 극단값: $(head -1 $W/edge.log)"
python3 -I prop_test.py "$W/시험기록부.html" $W/prop > $W/prop.log 2>&1; log "방식10 프로그램 계산: $(head -1 $W/prop.log)"
python3 -I fix_test.py $W/golden $W/fixt > $W/fixt.log 2>&1; log "방식11 원본 수식 고친 것: $(tail -1 $W/fixt.log)"
python3 -I sig_test.py $W/golden $W/sigt > $W/sigt.log 2>&1; log "방식12 유효숫자 표시: $(tail -1 $W/sigt.log)"
python3 -I blank_scan.py $W/golden $W/bscan > $W/bscan.log 2>&1; log "방식13 엑셀 오류 찾기: $(tail -1 $W/bscan.log)"
for d in $(find $W/fixt -type d -name lo); do python3 -I errs.py $d; done | grep -v "오류 칸 0" > $W/fixt_errs.log; log "방식13 일부만 입력: 오류 칸 있는 파일 $(wc -l < $W/fixt_errs.log)개"
python3 -I link_audit.py work/all_zip $W/golden $W/link > $W/link.log 2>&1; log "방식14 $(tail -1 $W/link.log)"
python3 -I chain_audit.py $W/golden $W/master.json > $W/chain.log 2>&1; log "방식15 $(tail -1 $W/chain.log)"
python3 -I e2e_model_test.py $W/golden $W/master.json $W/e2e16 12 > $W/e2e16.log 2>&1; log "방식16 $(tail -1 $W/e2e16.log)"
python3 -I raw_untouched.py work/all_zip $W/golden > $W/raw.log 2>&1; log "방식17 $(tail -1 $W/raw.log)"
python3 -I text_raw_test.py $W/golden $W/textraw > $W/textraw.log 2>&1; log "방식18 $(tail -1 $W/textraw.log)"
python3 -I sheet_pages.py $W/golden $W/sheetpages > /dev/null 2>&1; python3 -I page_audit.py $W/golden $W/sheetpages/pages.json > $W/pages.log 2>&1; log "방식19 $(tail -1 $W/pages.log)"
python3 -I eq_audit.py $W/golden > $W/eq.log 2>&1; log "방식20 $(tail -1 $W/eq.log)"
python3 -I raw_paste_test.py work/all_zip $W/golden $W/paste > $W/paste.log 2>&1; log "방식21 $(tail -1 $W/paste.log)"
python3 -I value_sig_test.py $W/golden $W/vsig > $W/vsig.log 2>&1; log "방식22 $(tail -1 $W/vsig.log)"
python3 -I pkg_check.py $W/golden > $W/pkg.log 2>&1; log "방식23 $(tail -1 $W/pkg.log)"
python3 -I audit_case_test.py $W/golden $W/acase > $W/acase.log 2>&1; log "방식24 $(tail -1 $W/acase.log)"
python3 -I cond_check.py $W/golden > $W/cond.log 2>&1; log "방식25 $(tail -1 $W/cond.log)"
python3 -I rawfind_test.py $W/golden $W/rft > $W/rft.log 2>&1; log "방식26 $(tail -1 $W/rft.log)"
python3 -I indep_case_test.py $W/golden $W/icase > $W/icase.log 2>&1; log "방식27 $(tail -1 $W/icase.log)"
mkdir -p $W/p28 && (cd /tmp/claude-0/-home-user-dust-sampling-record/1c05a7b3-347e-5a3c-9019-6431ab941f16/scratchpad && cp "$OLDPWD/verify_js/prefill.js" prefill.js && node prefill.js "$OLDPWD/$W/시험기록부.html" "$OLDPWD/$W/p28") > $W/p28.log 2>&1
python3 -I prefill_test.py $W/golden $W/master_checked.json $W/p28 > $W/p28test.log 2>&1; log "방식28 $(tail -1 $W/p28test.log)"
log "최종 회차 끝"
