#!/bin/bash
# 더블클릭용. 폴더나 파일을 이 파일 위로 드래그해서 열면 그것을, 그냥 실행하면 database/ 아래 '(작성중)' 폴더와 최신 하반기 예산안 폴더를 검사한다.
cd "$(dirname "$0")"
if [ $# -gt 0 ]; then TARGETS=("$@"); else
  TARGETS=(); for d in database/감사원\ 제출\ 자료/*작성중* database/총학생회\ 제출\ 자료/*하반기\ 예산안*; do [ -e "$d" ] && TARGETS+=("$d"); done
fi
[ ${#TARGETS[@]} -eq 0 ] && { echo "검사할 폴더가 없습니다. 폴더를 이 파일 위로 드래그하세요."; read -p "엔터를 누르면 닫힙니다."; exit 1; }
OUT="reviews/check_$(date +%Y%m%d_%H%M).html"; mkdir -p reviews
python3 tools/check.py "${TARGETS[@]}" --html "$OUT"
open "$OUT"
read -p "결과 창을 열었습니다. 엔터를 누르면 닫힙니다."
