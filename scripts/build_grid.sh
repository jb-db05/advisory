#!/usr/bin/env bash
# Rebuild the SAA rule-of-three grid: ./scripts/build_grid.sh <SAA_Grids.xlsx> <SYZ template .pptx>
set -euo pipefail
SAA=$1; TPL=$2; HERE=$(cd "$(dirname "$0")" && pwd); OUT="$HERE/../output"; TMP=$(mktemp -d)
python3 "$HERE/mopo_saa.py" "$SAA" "$TMP/saa_model.json"
python3 "$HERE/build_grid_excel.py" "$TMP/saa_model.json" "$OUT/ADV_MOPO_Grid_SAA.xlsx"
python3 "$HERE/build_grid_saa_format.py" "$SAA" "$TMP/saa_model.json" "$OUT/ADV_MOPO_Grids.xlsx"
python3 "$HERE/build_grid_pptx.py" "$TPL" "$TMP/saa_model.json" "$OUT/ADV_MOPO_Grid_SAA.pptx"
(cd "$OUT" && soffice --headless --convert-to pdf ADV_MOPO_Grid_SAA.pptx >/dev/null)
