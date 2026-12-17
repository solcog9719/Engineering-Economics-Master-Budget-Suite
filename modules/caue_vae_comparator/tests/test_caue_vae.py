# -*- coding: utf-8 -*-
import math
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine.caue_vae import (
    calc_crf,
    calc_flow_line_pv,
    compare_alternatives,
    compute_mcm_replacement_chain,
    compute_tea_sensitivity_curves,
    evaluate_alternative,
    tea_to_periodic_rate,
)
from engine.storage import default_presets, export_comparison_excel


class TestCaueVaeEngine(unittest.TestCase):
    def test_rate_and_crf_edge_cases(self):
        self.assertAlmostEqual(tea_to_periodic_rate(0.21, 180), 0.10, places=6)
        self.assertAlmostEqual(calc_crf(0.0, 5), 0.2, places=9)
        crf_10_5 = calc_crf(0.10, 5)
        self.assertAlmostEqual(crf_10_5, 0.10 / (1.0 - 1.10 ** (-5)), places=9)

    def test_caue_and_vae_symmetry_and_salvage(self):
        alt = {
            "id": "a1",
            "nombre": "Máquina Test",
            "vida_util": 5,
            "inversion_inicial": 100_000.0,
            "valor_salvamento": 20_000.0,
            "tea": 0.12,
            "usar_tea_global": True,
            "flujos": [
                {"concepto": "Opex", "tipo_flujo": "Costo Operativo", "importe": 10_000.0, "unidad": "Anual", "dias_custom": 360, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
                {"concepto": "Ventas", "tipo_flujo": "Ingreso", "importe": 50_000.0, "unidad": "Anual", "dias_custom": 360, "anio_puntual": 1, "gradiente_tipo": "Ninguno", "gradiente_val": 0.0},
            ],
        }
        caue_res = evaluate_alternative(alt, mode="CAUE", global_tea=0.12)
        vae_res = evaluate_alternative(alt, mode="VAE", global_tea=0.12)
        self.assertAlmostEqual(caue_res["valor_actual"], -vae_res["valor_actual"], places=6)
        self.assertAlmostEqual(caue_res["anual_equiv"], -vae_res["anual_equiv"], places=6)
        # Salvage discounted to year 5
        self.assertAlmostEqual(caue_res["vp_salvamento"], 20_000.0 / (1.12 ** 5), places=4)

    def test_gradients_and_punctual_flow(self):
        # Arithmetic gradient P/A + P/G
        pv_arith = calc_flow_line_pv(
            {"concepto": "Mant", "tipo_flujo": "Costo Operativo", "importe": 1000.0, "unidad": "Anual", "gradiente_tipo": "Aritmético ($)", "gradiente_val": 200.0},
            vida_util=4,
            tea=0.10,
        )["vp"]
        expected = sum((1000.0 + 200.0 * k) / (1.10 ** (k + 1)) for k in range(4))
        self.assertAlmostEqual(pv_arith, expected, places=5)

        # Geometric gradient
        pv_geo = calc_flow_line_pv(
            {"concepto": "Mant", "tipo_flujo": "Costo Operativo", "importe": 1000.0, "unidad": "Anual", "gradiente_tipo": "Geométrico (%)", "gradiente_val": 0.05},
            vida_util=4,
            tea=0.10,
        )["vp"]
        expected_geo = sum((1000.0 * (1.05 ** k)) / (1.10 ** (k + 1)) for k in range(4))
        self.assertAlmostEqual(pv_geo, expected_geo, places=5)

        # Punctual year flow
        pv_pt = calc_flow_line_pv(
            {"concepto": "Overhaul", "tipo_flujo": "Reinversión", "importe": 50_000.0, "unidad": "Puntual (Año)", "anio_puntual": 3},
            vida_util=6,
            tea=0.12,
        )["vp"]
        self.assertAlmostEqual(pv_pt, 50_000.0 / (1.12 ** 3), places=5)

    def test_mcm_replacement_chain_and_fisher_crossover(self):
        # Alt A: Low CapEx, high OpEx, 3 years
        # Alt B: High CapEx, low OpEx, 6 years
        alts = [
            {
                "id": "A",
                "nombre": "Manual (3a)",
                "vida_util": 3,
                "inversion_inicial": 20_000.0,
                "valor_salvamento": 0.0,
                "tea": 0.12,
                "usar_tea_global": True,
                "flujos": [{"concepto": "Opex", "tipo_flujo": "Costo Operativo", "importe": 18_000.0, "unidad": "Anual"}],
            },
            {
                "id": "B",
                "nombre": "Auto (6a)",
                "vida_util": 6,
                "inversion_inicial": 55_000.0,
                "valor_salvamento": 5_000.0,
                "tea": 0.12,
                "usar_tea_global": True,
                "flujos": [{"concepto": "Opex", "tipo_flujo": "Costo Operativo", "importe": 6_000.0, "unidad": "Anual"}],
            },
        ]
        mcm = compute_mcm_replacement_chain(alts, mode="CAUE", global_tea=0.12)
        self.assertEqual(mcm["lcm_raw"], 6)
        for row in mcm["rows"]:
            self.assertAlmostEqual(row["equiv_1_ciclo"], row["equiv_mcm"], places=4)

        sens = compute_tea_sensitivity_curves(alts, mode="CAUE", tea_min=0.02, tea_max=0.50, steps=25)
        self.assertTrue(len(sens["crossovers"]) >= 1)
        cr = sens["crossovers"][0]
        va = evaluate_alternative(alts[0], mode="CAUE", global_tea=cr["tea"])["anual_equiv"]
        vb = evaluate_alternative(alts[1], mode="CAUE", global_tea=cr["tea"])["anual_equiv"]
        self.assertAlmostEqual(va, vb, places=1)

    def test_sliders_and_excel_export(self):
        preset = next(iter(default_presets().values()))
        base = compare_alternatives(preset["alternatives"], mode="CAUE", global_tea=0.35)
        scaled = compare_alternatives(
            preset["alternatives"],
            mode="CAUE",
            global_tea=0.35,
            sliders={"tea_pct": 35.0, "inv_pct": 120.0, "opex_pct": 100.0, "ing_pct": 100.0, "salv_pct": 100.0, "life_delta": 0.0},
            slider_scope="ALL",
        )
        self.assertGreater(scaled["winner"]["anual_equiv"], base["winner"]["anual_equiv"])

        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = Path(tmp) / "test_caue.xlsx"
            export_comparison_excel(out_xlsx, preset, sliders={"tea_pct": 25.0, "inv_pct": 100.0, "opex_pct": 100.0, "ing_pct": 100.0, "salv_pct": 100.0, "life_delta": 0.0})
            self.assertTrue(out_xlsx.is_file() and out_xlsx.stat().st_size > 4000)


if __name__ == "__main__":
    unittest.main(verbosity=2)
