# -*- coding: utf-8 -*-
"""Exportacion multi-hoja a Excel (.xlsx) para los 5 modulos de Valor Presente y Futuro."""

from __future__ import annotations

from pathlib import Path
from typing import Any


def export_tvm_excel(
    out_path: str | Path,
    results: dict[str, dict[str, Any]],
) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws0 = wb.active
    ws0.title = "RESUMEN_GENERAL"

    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(color="FFFFFF", bold=True)
    money_fmt = "$#,##0.00"
    pct_fmt = "0.0000%"

    ws0["A1"] = "VALOR PRESENTE Y VALOR FUTURO PRO (VALE_MIA_FINANCIERO)"
    ws0["A1"].font = Font(size=14, bold=True, color="1F4E79")
    ws0.append([])
    ws0.append(["Módulo", "Modo / Objetivo", "N° Períodos (N)", "Tasa Periódica", "Valor Presente / P", "Valor Futuro / F", "Cuota / A1"])
    for c in range(1, 8):
        cell = ws0.cell(3, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center")

    for mod_name, res in results.items():
        if not res:
            continue
        mode_lbl = res.get("modo") or res.get("objetivo") or ""
        if "modalidad" in res:
            mode_lbl = f"{mode_lbl} ({res['modalidad']})"
        vp_val = res.get("vp", res.get("capital_inicial", 0.0))
        vf_val = res.get("vf", res.get("valor_futuro", 0.0))
        cuota_val = res.get("cuota", res.get("a1", 0.0))
        ws0.append([mod_name, mode_lbl, res.get("n_periodos", 0.0), res.get("tasa_periodica", 0.0), vp_val, vf_val, cuota_val])
        r_idx = ws0.max_row
        ws0.cell(r_idx, 3).number_format = "0.00"
        ws0.cell(r_idx, 4).number_format = pct_fmt
        for mc in (5, 6, 7):
            ws0.cell(r_idx, mc).number_format = money_fmt

        # Schedule sheet per module
        sched = res.get("schedule", [])
        if sched:
            safe_title = mod_name.upper().replace(" ", "_")[:28]
            ws = wb.create_sheet(safe_title)
            keys = list(sched[0].keys())
            labels = {
                "periodo": "PERÍODO",
                "saldo_inicial": "SALDO INICIAL",
                "flujo": "PAGO / APORTE",
                "interes": "INTERÉS",
                "amortizacion": "AMORTIZACIÓN / INCR.",
                "saldo": "SALDO FINAL",
                "vp_flujo": "VP DEL FLUJO",
                "saldo_simple": "REF. SIMPLE",
            }
            ws.append([labels.get(k, k.upper()) for k in keys])
            for ci in range(1, len(keys) + 1):
                cell = ws.cell(1, ci)
                cell.fill = hdr_fill
                cell.font = hdr_font
            for row in sched:
                ws.append([row[k] for k in keys])
                cr = ws.max_row
                for ci in range(2, len(keys) + 1):
                    ws.cell(cr, ci).number_format = money_fmt

    for sheet in wb.worksheets:
        for col in sheet.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            sheet.column_dimensions[col[0].column_letter].width = min(40, max(12, max_len + 3))

    out = Path(out_path)
    wb.save(out)
    return out
