#!/usr/bin/env bash
# Rebuild the SAA rule-of-three grid: ./scripts/build_grid.sh <SAA_Grids.xlsx> <SYZ template .pptx>
set -euo pipefail
SAA=$1; TPL=$2; HERE=$(cd "$(dirname "$0")" && pwd); OUT="$HERE/../output"; TMP=$(mktemp -d)
python3 "$HERE/mopo_saa.py" "$SAA" "$TMP/saa_model.json"
python3 "$HERE/build_grid_excel.py" "$TMP/saa_model.json" "$OUT/ADV_MOPO_Grid_SAA.xlsx"
python3 "$HERE/build_grid_saa_format.py" "$SAA" "$TMP/saa_model.json" "$OUT/ADV_MOPO_Grids.xlsx"
python3 "$HERE/build_grid_pptx.py" "$TPL" "$TMP/saa_model.json" "$OUT/ADV_MOPO_Grid_SAA.pptx"
(cd "$OUT" && soffice --headless --convert-to pdf ADV_MOPO_Grid_SAA.pptx >/dev/null)
# 3Y performance (Bloomberg workbook + slides added to the deck edited by the team), optional 3rd/4th args:
#   ./scripts/build_grid.sh <SAA_Grids.xlsx> <template.pptx> <edited deck .pptx> [refreshed BBG .xlsx]
if [ $# -ge 3 ]; then
  python3 "$HERE/build_perf_bbg.py" "$TMP/saa_model.json" "$3" "$OUT/ADV_MOPO_Balanced_3Y_BBG.xlsx" \
    "$OUT/ADV_MOPO_Grid_SAA_3Y.pptx" ${4:-}
  (cd "$OUT" && soffice --headless --convert-to pdf ADV_MOPO_Grid_SAA_3Y.pptx >/dev/null)
fi
python3 "$HERE/build_perf_simple.py" "$TMP/saa_model.json" "$OUT/ADV_MOPO_Balanced_Returns_BBG.xlsx"
