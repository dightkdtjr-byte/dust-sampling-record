#!/bin/bash
# 견본 파일 없이 도는 검사 묶음 (화면 검사). 묶음 하나씩: bash verify_js/run_quick.sh a|b|c|d|e|f|g|h|i|j|k|l|m|n|o|p|q|r|s|t|u … P
#   먼저 package.sh 로 work/rounds/final/시험기록부.html · work/LABVAULT.html 을 만들어 둘 것
cd "$(dirname "$0")/.."; H="$PWD/work/rounds/final/시험기록부.html"; LV="$PWD/work/LABVAULT.html"; R="$PWD/../suite/apps/성적서발급시스템.html"; T=${TMPDIR:-/tmp}/lvq; mkdir -p $T
run(){ local n=$1; shift; local o; o=$(timeout 240 node verify_js/$n.cjs "$@" 2>&1); local c=$?; echo "$o" | grep -a "✕\|✖\|^ERR" ; echo "$o" | grep -aq "^ERR\|[^0-9]0/0" && [ $c = 0 ] && c=9;   # 도중에 멈춘 시험(ERR)·한 건도 확인하지 못한 시험(0/0)은 실패로 셈
  echo "$n: $(echo "$o" | grep -a "통과\|[0-9]/[0-9]" | tail -1) (exit $c)"; }
runx(){ NODE_OPTIONS="--require $PWD/verify_js/_keepxl.cjs" run "$@"; }   # 폴더에 기록부 엑셀이 있는 상태로 (엑셀 맞추기·덮지 않기 시험)
case "${1:-a}" in
 a) run ck_step "$H"; run file_no "$H"; run folder_read "$H"; run tms_skip "$H"; runx round_share "$H"; run quick "$H"; run permit_pages "$H" $T;;
 b) run round_report "$H" "$R"; run preview "$H" "$LV"; run report_page3 "$R"; run rep_days "$R"; run home_sched "$LV"; run calendar "$LV"; run lv_pane "$LV"; run qa_qc "$LV"; run std "$LV";;
 c) run migrate "$LV"; run rep_split "$LV"; run rep_sync "$LV"; run fw_ops "$LV" $T/fw; run get_all "$LV" $T/ga;;
 d) for n in qa_owner qa_blank qa_merge; do runx $n "$(mktemp -d "$T/$n.XXXXXX")"; done;;   # QA/QC: PC 여럿 (d·e) · 표준물질: 배출구 여럿·PC 여럿 (f)
 e) for n in qa_delete qa_typing qa_refresh; do runx $n "$(mktemp -d "$T/$n.XXXXXX")"; done;;
 f) runx std_all "$LV"; runx std_merge "$LV";;
 g) run qc_dash "$H"; run folder_guard "$H"; runx switch_race "$H"; runx save_retry "$H" "$(mktemp -d "$T/sr.XXXXXX")";;   # 폴더의 시험기록부 읽기 · 저장 중 배출구 전환 · 낡은 화면·막힌 파일·지워진 폴더
 h) for n in head_day flow_no flow_repno flow_make flow_same_no flow_date flow_core flow_dup; do run $n "$LV"; done;;   # 측정 흐름: 폴더 번호·채취일 고침·「만들기」 전 폴더·같은 측정 이어서 열기·공유 폴더 공통 코드
 i) for n in flow_del_other flow_del_moved flow_del_report flow_skip flow_skip_dir flow_limit flow_permit2 flow_edge; do run $n "$LV"; done;;   # 측정 흐름: 삭제(내 폴더만·성적서 초안)·제외·기준 고침·다시 측정·검증
 j) run flow_raw "$R"; run raw_frame "$LV"; run tms_report "$R"; run tms_none "$R"; run calc_rule "$H" "$R"; run no_dl "$H" "$R"; run flow_round "$R" "$(mktemp -d "$T/fr.XXXXXX")";;   # 계산·표기 규칙: 기록부와 성적서의 판정(표기값 기준)·음수·실측산소·없어진 결과 비우기 · 검출한계 없는 항목(가스분석기·총탄화수소)
 k) run rep_first "$LV"; run rep_first_split "$LV"; run rep_dirty "$LV"; run rep_delete "$LV"; run rep_hold "$R"; run rep_xlsx_fit "$R" "$(mktemp -d "$T/rx.XXXXXX")";;   # 성적서 공유: 먼저 만든 쪽 남김·겹친 수정 물음·삭제 표식·발급 취소 엑셀 / 발급된 쪽 알림·없는 항목 알림 / 엑셀 한 장 맞춤
 l) run flow_permit_src "$LV"; run flow_permit_rep "$LV"; run fw_pick "$LV" "$(mktemp -d "$T/fp.XXXXXX")"; runx fb_ops "$H" "$(mktemp -d "$T/fo.XXXXXX")";;   # 홈 파일 브라우저·왼쪽 폴더 칸: 같은 이름 파일 고르기·두 번 누름·프로그램 폴더 지킴·덮기 전 물음·대소문자만 다른 이름
 m) runx std_unread "$H"; runx open_other_stack "$H" "$(mktemp -d "$T/os.XXXXXX")"; runx std_offline "$(mktemp -d "$T/so.XXXXXX")";;   # 읽지 않은 엑셀을 덮지 않음(표준물질·QA 변경) · 편집 중 표시가 남은 다른 배출구 읽기 · 끊긴 채 고친 표준물질
 n) for n in qa_noexp qa_reopen; do runx $n "$(mktemp -d "$T/$n.XXXXXX")"; done;;   # QA/QC: 실험자 없는 PC가 넣은 기록부 · 넣은 사람을 지운 뒤
 o) for n in qa_clock qa_offline; do runx $n "$(mktemp -d "$T/$n.XXXXXX")"; done;;   # QA/QC: PC 시계가 다를 때 지움 · 끊긴 채 고치고 닫은 값
 p) run flow_dup_vals "$LV"; run flow_del_open "$LV"; run rep_issued_first "$LV"; run rep_issue_ask "$LV"; run rep_stale_copy "$LV";;   # 값 바로 넣기 값이 있으면 저절로 이어 열지 않음 · 다른 PC가 삭제한 측정 · 성적서: 발급완료 먼저·발급완료 때도 물음·옛 사본은 묻지 않음
 q) runx std_history "$(mktemp -d "$T/sh.XXXXXX")"; runx std_history2 "$(mktemp -d "$T/sh2.XXXXXX")";;   # 표준물질 연혁: 한 건·묶기·따라가기·두 PC 합치기·끊김 뒤 복구·연혁 화면·엑셀 / 묶음 파일·발급완료 고정 표시
 r) run home_browser "$LV"; run auto_take "$LV"; run folder_apply "$LV";;   # 첫 화면 = 파일 브라우저: 연결 전·3분할·폴더/파일 미리보기·뒤로 앞으로·경로 복사·엑셀 받기·왼쪽 칸 접기·보기 방식·좁은 화면·끌어 넣기
 s) run work_design "$LV"; run day_limit "$LV"; run drop_zone "$LV"; run new_screen "$LV"; run logo_load "$LV"; run save_switch "$LV";;   # 작업 화면 새 틀: 단계마다 큰 제목·채운 단추 하나·항목 줄 맨 오른쪽 「받기」 · 기록부 미리보기는 옆에서 밀려 나오는 패널(저절로 안 열림·덮음·Esc·바깥 누름) · 성적서 틀 같은 단추 · QA/QC·표준물질 · 1920
 t) run wording;;   # 화면 글 지킴이(원본만 읽음): 「서버」·느낌표 없음 · 이어서 하기/고르기/읽기/삭제/자동으로 한 가지 말 · 성적서 알림 글 · 사용법.txt
 u) run flow_fix "$LV"; runx std_history3 "$(mktemp -d "$T/sh3.XXXXXX")"; run home_state "$LV";;   # 표준물질 연혁: 두 PC가 같은 줄을 번갈아 고치면 세 건 · 첫 화면 상태 글: 배출구마다 한 줄·바로 넣은 값도 셈·결과 n/m·발급완료 날짜·1280 폭 이름·단계마다 같은 제목 위치
 v) run folder_loss "$LV"; run folder_multi "$LV"; run folder_why "$LV"; run speed_drop "$LV"; run busy_del "$LV"; run busy_more "$LV";;   # 폴더에 넣은 사람의 파일을 잃지 않음(채취일·사업장명·항목 제외·엑셀로 열어 둠·확인 필요) · 뒤에서 읽기: 기기 자료·성적서 결과·다시 읽기·여는 사이·다른 PC
 w) run step_keys "$LV"; run rep_use "$R"; run rep_fix "$R";;   # 단계 화면: 다음 칸·배출구끼리 같은 기본정보·항목 순서·실측산소·검증에서 그 칸으로 · 성적서: 초과·산소 어긋남·발급 전 묻기·알림 거두기·저장 시각
 x) run repno_late "$LV"; run repno_home "$LV";;   # 성적서 번호가 나중에 정해짐: 기본정보·성적서·첫 화면 어디서 넣어도 세 곳이 같은 번호 · 다른 PC·발급완료·열린 파일·끊김
 z) run skip_entry "$LV"; run flow_skip "$LV"; run limit_text "$LV";;   # 제외한 항목은 채취기록부를 넣어도 안 살아남 · 프로그램에서 입력과 최종값 입력을 오감
 P) run permit_shape "$R"; run permit_scan "$H"; run limit_all "$LV"; run flow_permit_bare "$LV";;   # 허가증 읽기: 「#」 없는 배출구 번호·단위 열 없는 표·쪽을 넘어간 표(스캔 흉내)·요즘 물질 이름 · 스캔본(진짜 글자 인식)의 넘어간 쪽 금속 · 허가증에서 받은 엑셀까지 19종 모든 물질의 기준 · 「A1호」 허가증으로 측정 만들기
 y) run nd_raw "$H"; run day_forms "$H"; run due_day "$H" "$R"; run when_step "$LV"; run flow_compare "$LV"; run flow_day_dir "$LV"; run meta_back "$LV"; run folder_live "$LV"; run del_permit "$LV"; run site_info "$LV";;   # 첫 화면 자동 새로고침: 밖에서 만들고 넣고 고치고 지운 것 · 「폴더 연결」이 경로를 복사
 F) for n in 1 2 3; do run drop_dir "$LV" $n; done; run permit_print "$LV"; run rep_digits "$LV"; run raw_dir "$LV"; run keep_item_dir "$LV"; run skip_home "$LV"; run tree_keep "$LV"; run inert_click "$LV";;   # 창에 넣기와 끌어 옮기기 · 허가증 복사와 인쇄 · 성적서 자릿수 · 로우데이터 폴더
 G) for n in 1 2 3; do run keep_files "$LV" $n; done; for n in permit digits after; do run permit_more "$LV" $n; done;;   # 사람의 파일을 잃지 않음 · 허가증 쪽과 자릿수의 드문 경우
 A) run flow_truth "$LV"; run frame "$LV"; run flow_del_cur "$LV"; run flow_holiday "$LV"; run flow_motion "$LV"; run flow_details "$LV";; B) run flow_reload "$LV"; run flow_back "$LV"; run flow_anim "$LV"; run flow_conv "$LV"; run flow_switch "$LV"; run dilution "$LV"; run print_all "$LV"; run raw_print "$LV"; run volume "$LV"; run lag "$H";;   # 넣지 않은 결과는 성적서에 안 감 · 이틀 채취 · 하고 있는 측정의 폴더 삭제
 C) run cal_layout "$LV"; run cal_kind "$LV"; run cal_rule "$LV"; run cal_flow "$LV"; run cal_now "$LV"; run conv_keep "$LV"; run conv_home "$LV"; run conv_rep "$LV"; run conv_go "$LV"; run conv_rev "$LV"; run home_due "$LV"; run cal_speed "$LV"; run word_new "$LV"; run word_old "$LV";;   # 달력: 업체명 전체·채취일이 정해진 측정만·느린 드라이브에서 속도 · 「분석 전」(예전 「채취 전 …」 폴더도)
 D) run fw_perf "$LV"; run lag_shell "$LV"; run fw_multi "$LV"; run nav_click "$LV"; run nav_hist "$LV"; run nav_work "$LV"; run fw_keys "$LV"; run fw_names "$LV"; run work_speed "$LV"; run names_two "$LV"; run forms_print "$LV"; run del_trace "$LV"; run home_fix "$LV"; run fb_many "$LV";;   # 폴더 화면: 측정 260개 + 느린 드라이브에서 속도·들어가기·뒤로·글쇠·탐색기에서 만든 이름
 H) run limit_map "$LV"; run limit_cell "$LV"; run form_curve "$LV"; run limit_follow "$LV"; run limit_sum "$LV"; run limit_real "$LV"; run as_gas_curve "$LV"; run frame_sel "$LV";;   # 양식: 허가배출기준이 물질마다 제 자리·기준 없으면 빈칸 · 기준 한 칸 · 넣은 값이 없으면 허가증 값을 따름 · 요약표가 물질 장의 기준을 따라감 · 비소 가스상 검정곡선 · 고른 물질에 따라 테두리 · limit_real: 지어낸 허가증 PDF를 화면으로 읽어 받은 엑셀까지(배출구 번호에 글자·배출구 여럿·예전 측정이 남은 폴더·다른 PC)
 M) for n in 1 2 3 4 5; do runx co_edit "$H" "$(mktemp -d "$T/ce.XXXXXX")" $n; done; for n in 1 2 3 4 5 6; do runx co_edge "$H" "$(mktemp -d "$T/cg.XXXXXX")" $n; done;;   # 측정 하나를 두 PC가 같이 고침: 칸마다 합침·저절로 들어옴·동시에 저장·덮인 값 되찾기·채취일과 번호 바꾸기·삭제
 I) for n in 1 2 3 4; do run del_wipe "$LV" $n; done;;   # 삭제하면 저장 자리마다 0: 배출구 하나·측정 하나·사업장의 측정 모두(허가증까지) · 폴더 화면 오른쪽 단추·여러 개 고르기·아래 단추·첫 화면·왼쪽 목록 · 다른 PC의 삭제 표식·탐색기에서 지운 폴더 · 허가증을 다시 읽은 뒤 예전 측정을 열면 새 기준
 J) run del_all "$LV"; run qa_follow "$LV"; run edit_issued "$LV"; run del_all_bad "$LV"; run edit_stale "$LV"; run due_item "$LV"; run std_rest "$H"; run std_edit "$LV";;   # 전체 삭제(설정)·취소·다른 PC에서 되살아나지 않음 · QA/QC 실험자가 이 PC 사용자 이름을 따라감·사업장의 큰 단추 · 「수정하기」로 발급완료한 성적서의 잠금이 풀림
 E) run tms_read "$R"; run tms_pages "$H" "$(mktemp -d "$T/tp.XXXXXX")"; run permit_metal "$R";;   # TMS 표시: 표 모양 64가지·고르지 않은 쪽·추측하지 않음 · 허가증 중금속: 물질마다 제 기준(납·카드뮴·베릴륨), 이름 조각·한 칸에 이름 여럿·물질 열 나란히
 W) run lag_drive "$LV"; run lag_same "$LV";;   # 렉: 폴더 읽기·저장·엑셀 넣기가 공유 폴더를 부르는 횟수(다시 늘면 실패)·칸마다 저장하지 않음 · 같은 조작의 결과(폴더의 파일·받는 엑셀·계산값)가 달라지지 않음. 고치기 전 판과 견주려면 LAG_BASE=<예전 LABVAULT.html>
esac
