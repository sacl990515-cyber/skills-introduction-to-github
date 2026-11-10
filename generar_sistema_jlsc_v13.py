"""JLSC Enterprise v13 - Generador maestro de sistema Go/No-Go.

Genera un Excel operativo con módulos:
- JLSC_COTIZAR
- JLSC_RIESGO
- JLSC_PROBABILIDAD
- JLSC_DECISION
- AUDITORIA_SISTEMA
- COMANDOS

Uso:
    python generar_sistema_jlsc_v13.py \
        --base "data/Reporte procedimientos 1782160789503.xlsx" \
        --output "output/Sistema_Avanzado_JLSC_Go_NoGo_v13.xlsx"
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
from typing import Iterable

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


AZUL_OSCURO = "1F4E78"
AZUL_CLARO = "2C5282"
GRIS = "F8FAFC"
AMARILLO = "FFF2CC"
BLANCO = "FFFFFF"
BORDE = "CBD5E1"


def _styles():
    side = Side(border_style="thin", color=BORDE)
    return {
        "titulo": Font(name="Calibri", size=15, bold=True, color=AZUL_OSCURO),
        "header": Font(name="Calibri", size=11, bold=True, color=BLANCO),
        "datos": Font(name="Calibri", size=11),
        "total": Font(name="Calibri", size=11, bold=True),
        "dictamen": Font(name="Calibri", size=13, bold=True, color=BLANCO),
        "fill_header": PatternFill(start_color=AZUL_OSCURO, end_color=AZUL_OSCURO, fill_type="solid"),
        "fill_result": PatternFill(start_color=AZUL_CLARO, end_color=AZUL_CLARO, fill_type="solid"),
        "fill_input": PatternFill(start_color=AMARILLO, end_color=AMARILLO, fill_type="solid"),
        "fill_total": PatternFill(start_color=GRIS, end_color=GRIS, fill_type="solid"),
        "border": Border(left=side, right=side, top=side, bottom=side),
        "center": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "left": Alignment(horizontal="left", vertical="center", wrap_text=True),
        "right": Alignment(horizontal="right", vertical="center", wrap_text=True),
    }


def _setup_sheet(ws, title: str, headers: Iterable[str] | None = None) -> None:
    s = _styles()
    ws.merge_cells("A1:F1")
    ws["A1"] = title
    ws["A1"].font = s["titulo"]
    ws["A1"].alignment = s["left"]
    ws.row_dimensions[1].height = 24
    ws.sheet_view.showGridLines = False

    if headers:
        for col, h in enumerate(headers, start=1):
            cell = ws.cell(row=3, column=col, value=h)
            cell.font = s["header"]
            cell.fill = s["fill_header"]
            cell.alignment = s["center"]
            cell.border = s["border"]
        ws.row_dimensions[3].height = 24


def _format_range(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    s = _styles()
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.border = s["border"]
            cell.alignment = s["left"]
            cell.font = s["datos"]


def _finalize(ws) -> None:
    widths = {"A": 32, "B": 18, "C": 20, "D": 48, "E": 24, "F": 24}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for r in range(1, ws.max_row + 1):
        ws.row_dimensions[r].height = 22
    ws.freeze_panes = "A4"


def build_workbook() -> Workbook:
    s = _styles()
    wb = Workbook()
    wb.remove(wb.active)

    # README
    ws = wb.create_sheet("README_FLUJO")
    _setup_sheet(ws, "JLSC ENTERPRISE v13 - FLUJO AUTOMATIZADO DE LICITACIONES", ["Orden", "Fase", "Acción", "Entrada", "Salida", "Control"])
    rows = [
        [1, "Ingesta", "Colocar reporte en data/", "Reporte procedimientos .xlsx", "Base disponible", "Existe archivo"],
        [2, "Cotización", "Capturar costos base y parámetros", "Materiales, MO, equipo, indirectos", "Precio final y margen", "VIABLE / AJUSTAR PRECIO"],
        [3, "Riesgo", "Calificar riesgos 1 a 5", "Inflación, materiales, cobranza, contrato", "Riesgo total", "BAJO / MEDIO / ALTO / CRÍTICO"],
        [4, "Probabilidad", "Calcular FCP y FCT", "Precio competitivo y capacidad técnica", "Probabilidad %", "BAJA / VIABLE / ALTA"],
        [5, "Decisión", "Cruzar score, riesgo y probabilidad", "Score integral", "PROCEDER / ANALIZAR / DESCARTAR", "Fórmula auditada"],
        [6, "Comprobación", "Auditar libro", "Workbook generado", "Reporte JSON", "Sin errores críticos"],
        [7, "Entrega", "Guardar entregables", "Excel + scripts + log", "Output final", "Evidencia documental"],
    ]
    for r, row in enumerate(rows, start=4):
        for c, value in enumerate(row, start=1):
            ws.cell(r, c, value)
    _format_range(ws, 4, 10, 1, 6)
    _finalize(ws)

    # COTIZAR
    cot = wb.create_sheet("JLSC_COTIZAR")
    _setup_sheet(cot, "JLSC_COTIZAR - ESTRUCTURA DE COSTEO FINO", ["Concepto", "Monto", "Parámetro"])
    cost_rows = [
        ["Materiales", 250000, ""], ["Mano de Obra", 180000, ""], ["Equipo / Herramienta", 45000, ""], ["Subcontratos", 0, ""],
        ["Costo Directo", "=SUM(B4:B7)", ""], ["Indirectos", "=B8*C9", 0.15], ["Financiamiento", "=B8*C10", 0.03],
        ["Reserva de Riesgo", "=B8*C11", 0.05], ["Subtotal", "=SUM(B8:B11)", ""], ["Utilidad", "=B12*C13", 0.18],
        ["Precio antes de IVA", "=B12+B13", ""], ["IVA", "=B14*16%", 0.16], ["PRECIO FINAL", "=B14+B15", ""],
    ]
    for r, row in enumerate(cost_rows, start=4):
        for c, value in enumerate(row, start=1):
            cell = cot.cell(r, c, value)
            cell.border = s["border"]
            cell.alignment = s["right"] if c == 2 else s["left"]
            if r in [8, 12, 14, 16]:
                cell.font = s["total"]
                cell.fill = s["fill_total"]
        cot.cell(r, 2).number_format = "$#,##0.00"
        if isinstance(row[2], float):
            cot.cell(r, 3).number_format = "0%"
            cot.cell(r, 3).alignment = s["center"]
    cot["E4"], cot["F4"] = "Margen objetivo", 0.18
    cot["E5"] = "Dictamen"
    cot["F5"] = '=IF(B13/B14>=F4,"VIABLE","AJUSTAR PRECIO")'
    for cell in ["E4", "E5"]:
        cot[cell].font = s["total"]
    cot["F4"].number_format = "0%"
    cot["F5"].font = s["dictamen"]
    cot["F5"].fill = s["fill_result"]
    cot["F5"].alignment = s["center"]
    _finalize(cot)

    # RIESGO
    risk = wb.create_sheet("JLSC_RIESGO")
    _setup_sheet(risk, "JLSC_RIESGO - MATRIZ PONDERADA 5x5", ["Riesgo Identificado", "Peso", "Puntaje (1-5)", "Descripción"])
    risk_rows = [
        ["Inflación", 0.15, 2.5, "Volatilidad macroeconómica y escalamiento de precios"],
        ["Materiales", 0.15, 3.0, "Escasez, alza o retraso de proveedores"],
        ["Cobranza", 0.20, 2.0, "Tiempos de pago y presión de capital de trabajo"],
        ["Contractual", 0.15, 3.5, "Penalizaciones, SLAs y alcance ambiguo"],
        ["Jurídico", 0.10, 1.0, "Poderes, firmas, consorcios y documentación legal"],
        ["Normativo", 0.10, 2.0, "STPS, protección civil, ambiental y cumplimiento técnico"],
        ["Logística", 0.10, 2.5, "Accesos, rutas, horarios y zonas de entrega"],
        ["Mano de obra", 0.05, 3.0, "Disponibilidad de técnicos y productividad esperada"],
    ]
    for r, row in enumerate(risk_rows, start=4):
        for c, value in enumerate(row, start=1):
            risk.cell(r, c, value).border = s["border"]
            risk.cell(r, c).alignment = s["center"] if c in [2, 3] else s["left"]
        risk.cell(r, 2).number_format = "0%"
        risk.cell(r, 3).number_format = "0.00"
    risk["A15"], risk["B15"], risk["C15"], risk["E15"], risk["F15"] = "RIESGO TOTAL CALCULADO", "=SUM(B4:B11)", "=SUMPRODUCT(B4:B11,C4:C11)", "DICTAMEN RIESGO", '=IF(C15<=2,"BAJO",IF(C15<=3,"MEDIO",IF(C15<=4,"ALTO","CRÍTICO")))'
    for cell in ["A15", "B15", "C15", "E15", "F15"]:
        risk[cell].font = s["total"]
        risk[cell].fill = s["fill_total"]
        risk[cell].border = s["border"]
        risk[cell].alignment = s["center"]
    risk["B15"].number_format = "0%"
    risk["C15"].number_format = "0.00"
    _finalize(risk)

    # PROBABILIDAD
    prob = wb.create_sheet("JLSC_PROBABILIDAD")
    _setup_sheet(prob, "JLSC_PROBABILIDAD - MODELO HÍBRIDO / TEORÍA DE JUEGOS", ["Criterio Estratégico", "Peso", "Puntaje (1-5)", "Nota de Campo"])
    prob_rows = [
        ["Factor Competitividad Precio (FCP)", 0.60, 4.0, "Distancia óptima vs presupuesto o competidor agresivo"],
        ["Factor Técnico y Relacional (FCT)", 0.40, 4.5, "Capacidad técnica, evidencia y relación con cliente"],
    ]
    for r, row in enumerate(prob_rows, start=4):
        for c, value in enumerate(row, start=1):
            prob.cell(r, c, value).border = s["border"]
            prob.cell(r, c).alignment = s["center"] if c in [2, 3] else s["left"]
        prob.cell(r, 2).number_format = "0%"
    prob["A8"], prob["B8"], prob["C8"] = "SCORE DE PROBABILIDAD (1-5)", "=SUM(B4:B5)", "=SUMPRODUCT(B4:B5,C4:C5)"
    prob["A10"], prob["C10"], prob["E10"], prob["F10"] = "PROBABILIDAD MATEMÁTICA DE ADJUDICACIÓN", "=C8/5", "DICTAMEN PROBABILIDAD", '=IF(C10>=0.71,"ALTA",IF(C10>=0.41,"VIABLE","BAJA"))'
    for cell in ["A8", "B8", "C8", "A10", "C10", "E10", "F10"]:
        prob[cell].font = s["total"]
        prob[cell].border = s["border"]
        prob[cell].alignment = s["center"]
    prob["B8"].number_format = "0%"
    prob["C8"].number_format = "0.00"
    prob["C10"].number_format = "0.0%"
    prob["C10"].fill = s["fill_result"]
    prob["C10"].font = s["dictamen"]
    _finalize(prob)

    # DECISION
    dec = wb.create_sheet("JLSC_DECISION")
    _setup_sheet(dec, "CUADRO DE MANDO ESTRATÉGICO INTEGRADO - JLSC_DECISION", ["Módulos del Pipeline", "Ponderación", "Puntaje (1-5)", "Estado de Validación"])
    pipeline = [
        ["↓ Finanzas", 0.15, 4.5, "Márgenes y viabilidad de cash flow"],
        ["↓ Contrato", 0.15, 4.0, "Términos, penalizaciones y SLA"],
        ["↓ Jurídico", 0.15, 5.0, "Cumplimiento legal y poderes"],
        ["↓ Normativa", 0.15, 4.0, "Requisitos técnicos obligatorios"],
        ["↓ Mercado", 0.10, 3.5, "Competencia y entorno externo"],
        ["↓ Cotización", 0.15, '=IF(JLSC_COTIZAR!F5="VIABLE",4.5,3)', "Vinculado automáticamente a JLSC_COTIZAR"],
        ["↓ Probabilidad", 0.15, "=JLSC_PROBABILIDAD!C8", "Vinculado a JLSC_PROBABILIDAD"],
    ]
    for r, row in enumerate(pipeline, start=4):
        pass
    for r, row in enumerate(pipeline, start=4):
        # offset one row after header: actual starts row 4? Header is row 3; start at 4 is correct.
        for c, value in enumerate(row, start=1):
            dec.cell(r, c, value).border = s["border"]
            dec.cell(r, c).alignment = s["center"] if c in [2, 3] else s["left"]
        dec.cell(r, 2).number_format = "0%"
        if r in [9, 10]:
            dec.cell(r, 3).fill = s["fill_input"]
    dec["A13"], dec["B13"], dec["C13"] = "SCORE INTEGRAL (score_integral)", "=SUM(B4:B10)", "=SUMPRODUCT(B4:B10,C4:C10)"
    dec["A14"], dec["C14"], dec["D14"] = "RIESGO TOTAL (riesgo_total)", "=JLSC_RIESGO!C15", "Filtro de seguridad dinámico"
    dec.merge_cells("A16:C16")
    dec["A16"] = "⇒ OUTPUT EJECUTIVO (JLSC_DECISION):"
    dec["D16"] = '=IF(JLSC_COTIZAR!F5="AJUSTAR PRECIO","ANALIZAR",IF(AND(C13>=4,C14<=3),"PROCEDER",IF(AND(C13>=3,C14<=4),"ANALIZAR","DESCARTAR")))'
    dec["D16"].font = s["dictamen"]
    dec["D16"].fill = s["fill_result"]
    dec["D16"].alignment = s["center"]
    for cell in ["A13", "B13", "C13", "A14", "C14", "D14"]:
        dec[cell].font = s["total"]
        dec[cell].fill = s["fill_total"]
        dec[cell].border = s["border"]
        dec[cell].alignment = s["center"]
    dec["B13"].number_format = "0%"
    dec["C13"].number_format = "0.00"
    dec["C14"].number_format = "0.00"
    _finalize(dec)

    # AUDITORIA
    aud = wb.create_sheet("AUDITORIA_SISTEMA")
    _setup_sheet(aud, "AUDITORÍA TÉCNICA DEL PIPELINE JLSC", ["ID", "Hallazgo", "Severidad", "Corrección aplicada", "Estatus", "Referencia"])
    audit_rows = [
        ["A-001", "Imports sin saltos: import osimport openpyxl", "Crítico", "Separar imports", "CORREGIDO", "Pasted text(7)"],
        ["A-002", "Condición incompleta: if c in:", "Crítico", "Reemplazar por if c in [2, 3]", "CORREGIDO", "Pasted text(7)"],
        ["A-003", "Punto de entrada: if name == 'main'", "Crítico", "Usar if __name__ == '__main__'", "CORREGIDO", "Pasted text(7)"],
        ["A-004", "row_dimensions.height incorrecto", "Medio", "Usar row_dimensions[fila].height", "CORREGIDO", "Pasted text(7)"],
        ["A-005", "Typos: Viculado / Vincualdo", "Bajo", "Normalizar a Vinculado", "CORREGIDO", "Pasted text(7)"],
        ["A-006", "Decisión debe cruzar score y riesgo", "Crítico", "Cotización viable + AND(C13>=4,C14<=3) / AND(C13>=3,C14<=4)", "CORREGIDO", "Pasted text(7)"],
    ]
    for r, row in enumerate(audit_rows, start=4):
        for c, value in enumerate(row, start=1):
            aud.cell(r, c, value).border = s["border"]
            aud.cell(r, c).alignment = s["left"]
    _finalize(aud)

    # COMANDOS
    cmd = wb.create_sheet("COMANDOS")
    _setup_sheet(cmd, "COMANDOS DE ACCIÓN - ORDEN DE TRABAJO / COMPROBACIÓN / ENTREGA", ["Paso", "Comando", "Propósito", "Salida"])
    cmds = [
        [1, "mkdir -p data output scripts logs", "Crear estructura de trabajo", "Carpetas base"],
        [2, 'cp "Reporte procedimientos 1782160789503.xlsx" data/', "Cargar reporte fuente", "Archivo en data/"],
        [3, "python scripts/generar_sistema_jlsc.py", "Generar Excel maestro", "Sistema_Avanzado_JLSC_Go_NoGo.xlsx"],
        [4, "python scripts/auditar_sistema_jlsc.py output/Sistema_Avanzado_JLSC_Go_NoGo.xlsx", "Auditar fórmulas y dictamen", "logs/auditoria_jlsc.json"],
        [5, "bash ejecutar_flujo_jlsc.sh", "Ejecutar flujo completo", "Excel + auditoría + log"],
    ]
    for r, row in enumerate(cmds, start=4):
        for c, value in enumerate(row, start=1):
            cmd.cell(r, c, value).border = s["border"]
            cmd.cell(r, c).alignment = s["left"]
    _finalize(cmd)

    return wb


def audit_workbook(path: Path) -> dict:
    wb = openpyxl.load_workbook(path, data_only=False)
    required = ["JLSC_COTIZAR", "JLSC_RIESGO", "JLSC_PROBABILIDAD", "JLSC_DECISION", "AUDITORIA_SISTEMA", "COMANDOS"]
    missing = [s for s in required if s not in wb.sheetnames]
    formulas = []
    bad_tokens = ["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A"]
    formula_errors = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas.append(f"{ws.title}!{cell.coordinate}:{cell.value}")
                    if any(t in cell.value for t in bad_tokens):
                        formula_errors.append(f"{ws.title}!{cell.coordinate}:{cell.value}")
    return {
        "archivo": str(path),
        "hojas": wb.sheetnames,
        "hojas_requeridas_faltantes": missing,
        "formulas_detectadas": len(formulas),
        "formula_errors": formula_errors,
        "dictamen_formula": wb["JLSC_DECISION"]["D16"].value if "JLSC_DECISION" in wb.sheetnames else None,
        "status": "OK" if not missing and not formula_errors else "REVISAR",
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Generador maestro JLSC v13")
    parser.add_argument("--base", default="data/Reporte procedimientos 1782160789503.xlsx")
    parser.add_argument("--output", default="output/Sistema_Avanzado_JLSC_Go_NoGo_v13.xlsx")
    parser.add_argument("--audit-json", default="logs/auditoria_jlsc_v13.json")
    args = parser.parse_args()

    base = Path(args.base)
    output = Path(args.output)
    audit_json = Path(args.audit_json)
    output.parent.mkdir(parents=True, exist_ok=True)
    audit_json.parent.mkdir(parents=True, exist_ok=True)

    if not base.exists():
        print(f"⚠️ Aviso: archivo base no detectado: {base}. Se generará plantilla maestra de todos modos.")

    wb = build_workbook()
    wb.save(output)
    audit = audit_workbook(output)
    audit_json.write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"🚀 [JLSC_V13] Excel generado: {output}")
    print(f"🧾 [JLSC_AUDIT] Auditoría: {audit_json}")
    print(f"✅ Estado: {audit['status']}")


if __name__ == "__main__":
    main()
