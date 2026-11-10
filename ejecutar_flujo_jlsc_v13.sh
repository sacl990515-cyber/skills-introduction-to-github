#!/usr/bin/env bash
set -euo pipefail

mkdir -p data output scripts logs

# Copia estos scripts a scripts/ si aún no están ahí.
if [[ -f "generar_sistema_jlsc_v13.py" && ! -f "scripts/generar_sistema_jlsc.py" ]]; then
  cp generar_sistema_jlsc_v13.py scripts/generar_sistema_jlsc.py
fi
if [[ -f "auditar_sistema_jlsc_v13.py" && ! -f "scripts/auditar_sistema_jlsc.py" ]]; then
  cp auditar_sistema_jlsc_v13.py scripts/auditar_sistema_jlsc.py
fi

BASE="data/Reporte procedimientos 1782160789503.xlsx"
OUTPUT="output/Sistema_Avanzado_JLSC_Go_NoGo_v13.xlsx"
AUDIT="logs/auditoria_jlsc_v13.json"

python scripts/generar_sistema_jlsc.py --base "$BASE" --output "$OUTPUT" --audit-json "$AUDIT"
python scripts/auditar_sistema_jlsc.py "$OUTPUT" --json "$AUDIT"

echo "✅ Flujo JLSC completado"
echo "📊 Excel: $OUTPUT"
echo "🧾 Auditoría: $AUDIT"
