# -*- coding: utf-8 -*-
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine.database import TvmHistoryRepository
from engine.storage import export_tvm_excel
from engine.tvm_engine import (
    AMORT_SYSTEMS,
    build_custom_amort_cap_table,
    calc_annuity,
    calc_arithmetic_gradient,
    calc_compound_interest,
    calc_geometric_gradient,
    calc_simple_interest,
    convert_interest_rate_table,
)


class TestTvmEngine(unittest.TestCase):
    def test_simple_interest_matches_vale_mia_excel(self):
        # Exact values from VALE_MIA_FINANCIERO.xlsm -> INTERES_SIMPLE
        r_vf = calc_simple_interest("VF", 1000.0, 0.01, 10.0, "Semestral", "Trimestral")
        self.assertEqual(r_vf["frecuencia"], 2.0)
        self.assertEqual(r_vf["n_periodos"], 20.0)
        self.assertAlmostEqual(r_vf["tasa_periodica"], 0.005, places=8)
        self.assertAlmostEqual(r_vf["resultado"], 1100.0, places=6)

        r_vp = calc_simple_interest("VP", 1000.0, 0.15, 10.0, "Anual", "Trimestral")
        self.assertEqual(r_vp["n_periodos"], 40.0)
        self.assertAlmostEqual(r_vp["tasa_periodica"], 0.0375, places=8)
        self.assertAlmostEqual(r_vp["resultado"], 400.0, places=6)

    def test_compound_interest_matches_vale_mia_and_solvers(self):
        # Exact values from VALE_MIA_FINANCIERO.xlsm -> INTERES_COMPUESTO
        r_vf = calc_compound_interest("VF", 1000.0, 0.30, 10.0, "Anual", "Semestral", "Nominal")
        self.assertEqual(r_vf["n_periodos"], 20.0)
        self.assertAlmostEqual(r_vf["tasa_periodica"], 0.15, places=8)
        self.assertAlmostEqual(r_vf["resultado"], 16366.537393, places=4)

        r_vp = calc_compound_interest("VP", 1000.0, 0.15, 10.0, "Anual", "Trimestral", "Nominal")
        self.assertAlmostEqual(r_vp["resultado"], 229.337875, places=4)

        # Solve N & solve I inverse check
        r_n = calc_compound_interest("DESPEJAR_N", 1000.0, 0.30, 10.0, "Anual", "Semestral", "Nominal", vf_objetivo=r_vf["resultado"])
        self.assertAlmostEqual(r_n["n_periodos"], 20.0, places=5)

    def test_annuities_round_trip(self):
        vp_res = calc_annuity("VP", 500_000.0, 0.18, 5.0, "Anual", "Mensual", "Nominal", "Vencida")
        a_res = calc_annuity("A_DESDE_VP", vp_res["vp"], 0.18, 5.0, "Anual", "Mensual", "Nominal", "Vencida")
        self.assertAlmostEqual(a_res["cuota"], 500_000.0, places=4)

        # Anticipada > Vencida for same cuota VF
        vf_venc = calc_annuity("VF", 100_000.0, 0.12, 3.0, "Anual", "Mensual", "Nominal", "Vencida")["vf"]
        vf_ant = calc_annuity("VF", 100_000.0, 0.12, 3.0, "Anual", "Mensual", "Nominal", "Anticipada")["vf"]
        self.assertAlmostEqual(vf_ant, vf_venc * 1.01, places=4)

        i_res = calc_annuity("I_DESDE_VP", vp_res["vp"], 0.18, 5.0, "Anual", "Mensual", "Nominal", "Vencida", cuota_para_despeje=500_000.0)
        self.assertAlmostEqual(i_res["tasa_periodica"], 0.015, places=5)

    def test_gradients_arithmetic_and_geometric(self):
        ga_vp = calc_arithmetic_gradient("VP", 200_000.0, 25_000.0, 0.15, 5.0, "Anual", "Trimestral", "Nominal", "Vencida")
        ga_a1 = calc_arithmetic_gradient("A1_DESDE_VP", ga_vp["vp"], 25_000.0, 0.15, 5.0, "Anual", "Trimestral", "Nominal", "Vencida")
        self.assertAlmostEqual(ga_a1["a1"], 200_000.0, places=4)

        # Special case i_p == g in geometric gradient (12% Nominal Mensual = 1% monthly, g = 1%)
        gg_eq = calc_geometric_gradient("VP", 100_000.0, 0.01, 0.12, 2.0, "Anual", "Mensual", "Nominal", "Vencida")
        expected_vp = 100_000.0 * 24.0 / 1.01
        self.assertAlmostEqual(gg_eq["vp"], expected_vp, places=4)

    def test_rate_converter_and_excel_export(self):
        tb = convert_interest_rate_table(0.24, "Mensual", "Nominal", "Vencida")
        # 24% NMV = 2% EM -> (1.02)^12 - 1 = 0.26824179
        self.assertAlmostEqual(tb["tea"], (1.02 ** 12) - 1.0, places=7)

        r1 = calc_simple_interest("VF", 1000.0, 0.10, 5.0)
        r2 = calc_compound_interest("VF", 1000.0, 0.15, 5.0)
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "tvm.xlsx"
            export_tvm_excel(p, {"Simple": r1, "Compuesto": r2})
            self.assertTrue(p.is_file() and p.stat().st_size > 4000)

    def test_amortization_and_capitalization_tables(self):
        # Francesa closes at 0
        fr = build_custom_amort_cap_table(AMORT_SYSTEMS[0], 12_000_000.0, 0.18, 1.0, "Anual", "Mensual")
        self.assertEqual(fr["tabla_tipo"], "Amortización")
        self.assertAlmostEqual(fr["schedule"][-1]["saldo"], 0.0, places=4)

        # Alemana constant principal payment = VP / 12
        al = build_custom_amort_cap_table(AMORT_SYSTEMS[1], 12_000_000.0, 0.18, 1.0, "Anual", "Mensual")
        self.assertAlmostEqual(al["schedule"][0]["amortizacion"], 1_000_000.0, places=4)
        self.assertAlmostEqual(al["schedule"][-1]["saldo"], 0.0, places=4)

        # Americana interest-only until final period
        am = build_custom_amort_cap_table(AMORT_SYSTEMS[2], 12_000_000.0, 0.12, 1.0, "Anual", "Mensual")
        self.assertAlmostEqual(am["schedule"][0]["amortizacion"], 0.0, places=4)
        self.assertAlmostEqual(am["schedule"][-1]["saldo"], 0.0, places=4)

        # Capitalizacion target VF
        cap = build_custom_amort_cap_table(AMORT_SYSTEMS[3], 50_000_000.0, 0.12, 2.0, "Anual", "Mensual")
        self.assertEqual(cap["tabla_tipo"], "Capitalización")
        self.assertAlmostEqual(cap["schedule"][-1]["saldo"], 50_000_000.0, places=3)

        # Gradient VP schedule closes at 0
        ga = calc_arithmetic_gradient("VP", 200_000.0, 25_000.0, 0.15, 3.0, "Anual", "Trimestral", "Nominal", "Vencida")
        self.assertEqual(ga["tabla_tipo"], "Amortización")
        self.assertAlmostEqual(ga["schedule"][-1]["saldo"], 0.0, places=3)

    def test_sqlite_history_database_and_export(self):
        from PIL import Image

        with tempfile.TemporaryDirectory() as tmp:
            tmp_p = Path(tmp)
            img_src = tmp_p / "ejercicio.png"
            Image.new("RGB", (240, 140), "#1F4E79").save(img_src)

            repo = TvmHistoryRepository(tmp_p)
            rel_pic = repo.save_exercise_photo(img_src)
            self.assertIsNotNone(repo.resolve_media_path(rel_pic))

            res = build_custom_amort_cap_table(AMORT_SYSTEMS[0], 10_000_000.0, 0.12, 1.0, "Anual", "Mensual")
            cid = repo.save_calculation(
                label="Préstamo Prueba",
                module_key="amort_cap",
                module_name="Tablas Amort./Cap.",
                objective=AMORT_SYSTEMS[0],
                tabla_tipo=res["tabla_tipo"],
                n_periodos=res["n_periodos"],
                tasa_periodica=res["tasa_periodica"],
                vp=res["vp"],
                vf=res["vf"],
                cuota=res["cuota"],
                resultado_texto="$ 888,487.89",
                inputs={"tb_monto": "10000000"},
                schedule=res["schedule"],
                photo_rel_path=rel_pic,
            )
            self.assertGreater(cid, 0)
            rows = repo.list_calculations(search="prueba")
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["photo_rel_path"], rel_pic)
            self.assertEqual(len(rows[0]["schedule"]), 12)

            out_x = tmp_p / "hist.xlsx"
            repo.export_history_excel(out_x)
            self.assertTrue(out_x.is_file() and out_x.stat().st_size > 4000)

            repo.update_calculation_photo(cid, "")
            self.assertEqual(repo.get_calculation(cid)["photo_rel_path"], "")
            repo.delete_calculation(cid)
            self.assertEqual(len(repo.list_calculations()), 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
