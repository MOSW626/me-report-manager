#!/bin/bash
# 더블클릭용. 감사원 제출 폴더를 이 파일 위로 드래그해서 열거나, 그냥 실행하면 '(작성중)' 폴더를 자동으로 찾는다.
cd "$(dirname "$0")"
FOLDER="$1"
if [ -z "$FOLDER" ]; then FOLDER=$(ls -d database/감사원\ 제출\ 자료/*작성중* 2>/dev/null | tail -1); fi
[ -z "$FOLDER" ] && { echo "감사원 제출 폴더를 찾지 못했습니다. database/감사원 제출 자료/ 아래에 '(작성중)' 폴더를 두거나 폴더를 이 파일에 드래그하세요."; read -p "엔터를 누르면 닫힙니다."; exit 1; }
H2=$(ls -d database/총학생회\ 제출\ 자료/*하반기\ 예산안* 2>/dev/null | tail -1)
OUT="reviews/check_$(date +%Y%m%d_%H%M).html"
mkdir -p reviews
echo "검사 폴더: $FOLDER"
if [ -n "$H2" ]; then python3 tools/check.py "$FOLDER" --budget-h2 "$H2" --html "$OUT"; else python3 tools/check.py "$FOLDER" --html "$OUT"; fi
open "$OUT"
read -p "결과 창을 열었습니다. 엔터를 누르면 닫힙니다."
