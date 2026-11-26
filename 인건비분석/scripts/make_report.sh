#!/usr/bin/env bash
# ------------------------------------------------------------------
# 실제 데이터가 입력된 엑셀로 PPT 보고서를 다시 만드는 스크립트
#   작성·수정: 김도권 (SSLM 경영지원) | Copyright (c) 2026 김도권. All rights reserved.
#
# 사용법:
#   bash scripts/make_report.sh "<입력 완료된 엑셀.xlsx>" "<출력 PPT.pptx>"
# 필요 도구: python3(openpyxl), LibreOffice(재계산), node + pptxgenjs/react-icons/react/react-dom/sharp
#   (NODE_PATH 에 위 패키지가 설치된 node_modules 경로를 지정)
# 원본 엑셀은 수정하지 않고, 재계산용 사본을 만들어 사용한다(원본 보존).
# ------------------------------------------------------------------
set -euo pipefail
SRC="$1"
OUT="$2"
HERE="$(cd "$(dirname "$0")" && pwd)"
WORK="$(mktemp -d)"
cp "$SRC" "$WORK/recalc.xlsx"
RECALC="${RECALC:-recalc.py}"          # xlsx 스킬의 recalc.py 경로 (LibreOffice 재계산)
python3 "$RECALC" "$WORK/recalc.xlsx" 300
python3 "$HERE/extract_data.py" "$WORK/recalc.xlsx" "$WORK/ppt_data.json"
sed -i "s/\"source\": \"recalc.xlsx\"/\"source\": \"$(basename "$SRC")\"/" "$WORK/ppt_data.json"
node "$HERE/build_ppt.js" "$WORK/ppt_data.json" "$OUT" ${APPLY_THEME:-}
echo "완료: $OUT"
