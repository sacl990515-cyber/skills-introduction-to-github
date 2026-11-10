"""Auditor JLSC v13: valida hojas, fórmulas y estructura básica del workbook."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import openpyxl

REQUIRED_SHEETS = [
    "JLSC_COTIZAR",
    "JLSC_RIESGO",
    "JLSC_PROBABILIDAD",
    "JLSC_DECISION",
    "AUDITORIA_SISTEMA",
    "COMANDOS",
]
ERROR_TOKENS = ["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A"]
EXPECTED_FORMULAS = {
    "JLSC_COTIZAR!F5": '=IF(B13/B14>=F4,"VIABLE","AJUSTAR PRECIO")',
    "JLSC_RIESGO!C15": "=SUMPRODUCT(B4:B11,C4:C11)",
    "JLSC_PROBABILIDAD!C8": "=SUMPRODUCT(B4:B5,C4:C5)",
    "JLSC_DECISION!D16": '=IF(JLSC_COTIZAR!F5="AJUSTAR PRECIO","ANALIZAR",IF(AND(C13>=4,C14<=3),"PROCEDER",IF(AND(C13>=3,C14<=4),"ANALIZAR","DESCARTAR")))',
}


def read_cell(wb, ref: str):
    sheet, cell = ref.split("!")
    return wb[sheet][cell].value


def audit(path: Path) -> dict:
    wb = openpyxl.load_workbook(path, data_only=False)
    missing = [s for s in REQUIRED_SHEETS if s not in wb.sheetnames]
    formula_errors = []
    formula_count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_count += 1
                    if any(tok in cell.value for tok in ERROR_TOKENS):
                        formula_errors.append(f"{ws.title}!{cell.coordinate}:{cell.value}")

    formula_mismatches = {}
    for ref, expected in EXPECTED_FORMULAS.items():
        actual = None if missing else read_cell(wb, ref)
        if actual != expected:
            formula_mismatches[ref] = {"expected": expected, "actual": actual}

    result = {
        "archivo": str(path),
        "status": "OK" if not missing and not formula_errors and not formula_mismatches else "REVISAR",
        "sheet_count": len(wb.sheetnames),
        "sheets": wb.sheetnames,
        "missing_sheets": missing,
        "formula_count": formula_count,
        "formula_errors": formula_errors,
        "formula_mismatches": formula_mismatches,
    }
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description="Auditor del sistema JLSC")
    parser.add_argument("workbook", help="Ruta del Excel a auditar")
    parser.add_argument("--json", default="logs/auditoria_jlsc.json")
    args = parser.parse_args()

    result = audit(Path(args.workbook))
    out = Path(args.json)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
