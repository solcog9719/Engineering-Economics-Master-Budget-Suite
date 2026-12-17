# -*- coding: utf-8 -*-
"""Persistencia JSON de escenarios CAUE/VAE, presets de FLUJOS_CAJA.xlsm y exportacion Excel (.xlsx)."""

from __future__ import annotations

from copy import deepcopy
import json
from pathlib import Path
from typing import Any

from engine.caue_vae import compare_alternatives, compute_mcm_replacement_chain


def default_presets() -> dict[str, dict[str, Any]]:
    """Escenarios precargados incluyendo el caso real de FLUJOS_CAJA.xlsm y comparaciones VAE."""
    return {
        "Comparación Maquinaria (FLUJOS_CAJA.xlsm)": {
            "mode": "CAUE",
            "global_tea": 0.35,
            "alternatives": [
                {
                    "id": "alt_epson",
                    "nombre": "Impresora Epson",
                    "vida_util": 5,
                    "inversion_inicial": 7_850_000.0,
                    "valor_salvamento": 0.0,
                    "tea": 0.35,
                    "usar_tea_global": True,
                    "flujos": [
                        {"concepto": "Energía eléctrica", "tipo_flujo": "Costo Operativo", "importe": 55_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Mantenimiento", "tipo_flujo": "Costo Operativo", "importe": 95_000.0, "unidad": "Trimestral", "dias_custom": 90, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Repuestos mayores", "tipo_flujo": "Costo Operativo", "importe": 250_000.0, "unidad": "Otro (días)", "dias_custom": 550, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                    ],
                },
                {
                    "id": "alt_calibradora",
                    "nombre": "Calibradora Doble",
                    "vida_util": 10,
                    "inversion_inicial": 25_000_000.0,
                    "valor_salvamento": 0.0,
                    "tea": 0.35,
                    "usar_tea_global": True,
                    "flujos": [
                        {"concepto": "Mantenimiento", "tipo_flujo": "Costo Operativo", "importe": 100_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Repuesto especializado", "tipo_flujo": "Costo Operativo", "importe": 1_000_000.0, "unidad": "Otro (días)", "dias_custom": 720, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Energía eléctrica", "tipo_flujo": "Costo Operativo", "importe": 25_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                    ],
                },
                {
                    "id": "alt_camion",
                    "nombre": "Camión Industrial",
                    "vida_util": 15,
                    "inversion_inicial": 350_000_000.0,
                    "valor_salvamento": 35_000_000.0,
                    "tea": 0.35,
                    "usar_tea_global": True,
                    "flujos": [
                        {"concepto": "Combustible", "tipo_flujo": "Costo Operativo", "importe": 25_000.0, "unidad": "Semanal", "dias_custom": 7, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Repuestos", "tipo_flujo": "Costo Operativo", "importe": 1_000_000.0, "unidad": "Otro (días)", "dias_custom": 500, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Mantenimiento", "tipo_flujo": "Costo Operativo", "importe": 2_500_000.0, "unidad": "Trimestral", "dias_custom": 90, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Operario", "tipo_flujo": "Costo Operativo", "importe": 2_500_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Reinversión Overhaul", "tipo_flujo": "Reinversión", "importe": 120_000_000.0, "unidad": "Puntual (Año)", "dias_custom": 360, "anio_puntual": 8, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                    ],
                },
            ],
        },
        "Alternativas Distinta Vida Útil (CAUE)": {
            "mode": "CAUE",
            "global_tea": 0.15,
            "alternatives": [
                {
                    "id": "alt_a",
                    "nombre": "Equipo Estándar (4 años)",
                    "vida_util": 4,
                    "inversion_inicial": 45_000_000.0,
                    "valor_salvamento": 5_000_000.0,
                    "tea": 0.15,
                    "usar_tea_global": True,
                    "flujos": [
                        {"concepto": "Operación y energía", "tipo_flujo": "Costo Operativo", "importe": 950_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Mantenimiento anual", "tipo_flujo": "Costo Operativo", "importe": 3_200_000.0, "unidad": "Anual", "dias_custom": 360, "anio_puntual": 1, "gradiente_tipo": "Aritmético ($)", "gradiente_val": 400_000.0},
                    ],
                },
                {
                    "id": "alt_b",
                    "nombre": "Equipo Automatizado (6 años)",
                    "vida_util": 6,
                    "inversion_inicial": 78_000_000.0,
                    "valor_salvamento": 14_000_000.0,
                    "tea": 0.15,
                    "usar_tea_global": True,
                    "flujos": [
                        {"concepto": "Operación y energía", "tipo_flujo": "Costo Operativo", "importe": 520_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Mantenimiento anual", "tipo_flujo": "Costo Operativo", "importe": 2_100_000.0, "unidad": "Anual", "dias_custom": 360, "anio_puntual": 1, "gradiente_tipo": "Geométrico (%)", "gradiente_val": 0.04},
                    ],
                },
            ],
        },
        "Proyectos de Inversión con Ingresos (VAE)": {
            "mode": "VAE",
            "global_tea": 0.14,
            "alternatives": [
                {
                    "id": "proj_1",
                    "nombre": "Línea Express (3 años)",
                    "vida_util": 3,
                    "inversion_inicial": 80_000_000.0,
                    "valor_salvamento": 12_000_000.0,
                    "tea": 0.14,
                    "usar_tea_global": True,
                    "flujos": [
                        {"concepto": "Ventas netas proyectadas", "tipo_flujo": "Ingreso", "importe": 6_800_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                        {"concepto": "Costos operativos mensuales", "tipo_flujo": "Costo Operativo", "importe": 2_900_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                    ],
                },
                {
                    "id": "proj_2",
                    "nombre": "Planta Industrial (6 años)",
                    "vida_util": 6,
                    "inversion_inicial": 165_000_000.0,
                    "valor_salvamento": 35_000_000.0,
                    "tea": 0.14,
                    "usar_tea_global": True,
                    "flujos": [
                        {"concepto": "Ventas netas proyectadas", "tipo_flujo": "Ingreso", "importe": 7_400_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Geométrico (%)", "gradiente_val": 0.01},
                        {"concepto": "Costos operativos mensuales", "tipo_flujo": "Costo Operativo", "importe": 2_500_000.0, "unidad": "Mensual", "dias_custom": 30, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                    ],
                },
            ],
        },
    }


def load_workspace(base_dir: Path) -> dict[str, Any]:
    path = base_dir / "data" / "escenarios_caue.json"
    if path.is_file():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict) and "alternatives" in data:
                return data
        except Exception:
            pass
    first = next(iter(default_presets().values()))
    save_workspace(base_dir, first)
    return deepcopy(first)


def save_workspace(base_dir: Path, state: dict[str, Any]) -> None:
    path = base_dir / "data" / "escenarios_caue.json"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")


def export_comparison_excel(
    out_path: str | Path,
    state: dict[str, Any],
    sliders: dict[str, float] | None = None,
    slider_scope: str = "ALL",
) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "RESUMEN_CAUE_VAE"

    comp = compare_alternatives(
        state["alternatives"],
        mode=state.get("mode", "CAUE"),
        global_tea=float(state.get("global_tea", 0.12)),
        sliders=sliders,
        slider_scope=slider_scope,
    )
    mcm = compute_mcm_replacement_chain(
        state["alternatives"],
        mode=state.get("mode", "CAUE"),
        global_tea=float(state.get("global_tea", 0.12)),
        sliders=sliders,
        slider_scope=slider_scope,
    )

    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(color="FFFFFF", bold=True)
    money_fmt = "$#,##0.00"
    pct_fmt = "0.00%"

    ws["A1"] = f"COMPARACION DE ALTERNATIVAS ({comp['mode']})"
    ws["A1"].font = Font(size=14, bold=True, color="1F4E79")
    ws["A2"] = f"TEA Global Aplicada: {comp['global_tea']*100:.2f}%"

    headers = [
        "Alternativa",
        "Vida Útil (años)",
        "TEA Efectiva",
        "Inversión Inicial",
        "VP Costos Op.",
        "VP Reinversión",
        "VP Ingresos",
        "VP Salvamento",
        "VAC / VPN",
        "Factor (A/P)",
        f"{comp['mode']} Anual",
        "Equivalente Mensual",
        "Ranking",
    ]
    ws.append([])
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(4, col_idx)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center")

    winner_name = comp["winner"]["nombre"] if comp["winner"] else ""
    rank_map = {r["nombre"]: idx + 1 for idx, r in enumerate(comp["ranked"])}
    for r in comp["results"]:
        monthly = r["anual_equiv"] / 12.0
        row_vals = [
            r["nombre"] + (" ★ GANADORA" if r["nombre"] == winner_name else ""),
            r["vida_util"],
            r["tea"],
            r["inversion_inicial"],
            r["vp_costos_op"],
            r["vp_reinversion"],
            r["vp_ingresos"],
            r["vp_salvamento"],
            r["valor_actual"],
            r["crf"],
            r["anual_equiv"],
            monthly,
            rank_map.get(r["nombre"], 0),
        ]
        ws.append(row_vals)
        cur_row = ws.max_row
        ws.cell(cur_row, 3).number_format = pct_fmt
        ws.cell(cur_row, 10).number_format = "0.000000"
        for mc in (4, 5, 6, 7, 8, 9, 11, 12):
            ws.cell(cur_row, mc).number_format = money_fmt

    # Sheet 2: Detail flows & 8-frequency breakdown
    ws2 = wb.create_sheet("DETALLE_FLUJOS")
    ws2.append(["Alternativa", "Concepto", "Tipo Flujo", "Importe", "Frecuencia", "Días", "N° Pagos", "Tasa Periódica", "Factor P/A", "Valor Presente"])
    for col_idx in range(1, 11):
        c = ws2.cell(1, col_idx)
        c.fill = hdr_fill
        c.font = hdr_font
    for r in comp["results"]:
        for f in r["flow_rows"]:
            ws2.append([
                r["nombre"],
                f["concepto"],
                f["tipo_flujo"],
                f["importe"],
                f["unidad"],
                f["dias"],
                f["num_pagos"],
                f["tasa_periodica"],
                f["factor"],
                f["vp"],
            ])
            cr = ws2.max_row
            ws2.cell(cr, 4).number_format = money_fmt
            ws2.cell(cr, 8).number_format = "0.0000%"
            ws2.cell(cr, 9).number_format = "0.0000"
            ws2.cell(cr, 10).number_format = money_fmt

    # Sheet 3: MCM Replacement Chain
    ws3 = wb.create_sheet("CADENA_REEMPLAZO_MCM")
    ws3.append([f"Horizonte Común (MCM): {mcm['horizon']} años (real: {mcm['lcm_raw']} años)"])
    ws3.append(["Alternativa", "Vida Útil", "Ciclos en MCM", "VAC/VPN 1 Ciclo", f"VAC/VPN {mcm['horizon']} años", f"{comp['mode']} 1 Ciclo", f"{comp['mode']} vía MCM"])
    for col_idx in range(1, 8):
        c = ws3.cell(2, col_idx)
        c.fill = hdr_fill
        c.font = hdr_font
    for row in mcm["rows"]:
        ws3.append([
            row["nombre"],
            row["vida_util"],
            row["ciclos"],
            row["va_1_ciclo"],
            row["va_mcm"],
            row["equiv_1_ciclo"],
            row["equiv_mcm"],
        ])
        cr = ws3.max_row
        for mc in (4, 5, 6, 7):
            ws3.cell(cr, mc).number_format = money_fmt

    for sheet in (ws, ws2, ws3):
        for col in sheet.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            sheet.column_dimensions[col[0].column_letter].width = min(42, max(12, max_len + 3))

    out = Path(out_path)
    wb.save(out)
    return out
