#!/usr/bin/env bash
# Rebuild everything: ./scripts/build_all.sh <dir with SYZ_TAA_*.PDF> <SYZ template .pptx>
set -euo pipefail
SRC=$1; TPL=$2; HERE=$(cd "$(dirname "$0")" && pwd); OUT="$HERE/../output"; TMP=$(mktemp -d)
f() { ls "$SRC"/*"$1" | head -1; }
python3 "$HERE/parse_taa.py" "$TMP/taa_lib.json" EUR="$(f SYZ_TAA_EUR.PDF)" GBP="$(f SYZ_TAA_GBP.PDF)" \
  CHF-GLOBAL="$(f SYZ_TAA_CHF_GLOBAL.PDF)" CHF-DOMESTIC="$(f SYZ_TAA_CHF_DOMESTIC.PDF)"
python3 "$HERE/mopo_model.py" "$TMP/taa_lib.json" "$TMP/model.json"
python3 "$HERE/build_excel.py" "$TMP/taa_lib.json" "$TMP/model.json" "$OUT/ADV_MOPO_Balanced_Multi-Currency.xlsx"
python3 "$HERE/build_pptx.py" "$TPL" "$TMP/model.json" "$OUT/ADV_MOPO_Balanced_Multi-Currency.pptx"
(cd "$OUT" && soffice --headless --convert-to pdf ADV_MOPO_Balanced_Multi-Currency.pptx >/dev/null)
