# -*- coding: utf-8 -*-
"""
Presupuesto Maestro Pro a 5 Años — Modelo Financiero, Valoracion y Monte Carlo.

Incluye:
- Proyeccion contable cuadrada a 5 años (ER, Flujo de Caja, Balance General)
- Metas de venta por periodo (Anual, Mensual, Quincenal, Semanal, Diaria)
- Analisis Horizontal, Vertical, Ratios (Liquidez, Solvencia, Actividad, Rentabilidad)
- Valoracion (VAN, TIR, B/C, Payback) + version con liquidacion Año 5 + Punto de Equilibrio
- Monte Carlo (3 escenarios en segundo plano) con P(VAN > 0) e histograma
- Graficas 2x2 integradas y exportacion completa multi-hoja a Excel (.xlsx)
"""

from dataclasses import asdict, dataclass, replace
from datetime import datetime
import json
from pathlib import Path
import queue
import random
import statistics
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Dict, List, Tuple

from presupuesto_maestro_i18n import (
    UI_LANGUAGES,
    load_ui_lang_pref,
    save_ui_lang_pref,
    tr_pm,
    translate_widget_tree,
)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:
    Workbook = None

try:
    import matplotlib

    matplotlib.use("TkAgg")
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.figure import Figure
except ImportError:
    Figure = None
    FigureCanvasTkAgg = None


RUTA_PRESUPUESTOS_GUARDADOS = Path(__file__).with_name("presupuestos_guardados.json")

# Tema corporativo (Menu Maestro Pro)
BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
CARD_HI = "#273449"
TEXT = "#E5E7EB"
MUTED = "#9CA3AF"
ACCENT = "#2563EB"
ACCENT_HI = "#1D4ED8"
OK = "#10B981"
WARN = "#F59E0B"
ERR = "#EF4444"
BORDER = "#334155"
SECTION_BG = "#1E3A5F"


@dataclass
class ParametrosPresupuesto5Anios:
    demanda_mensual: float
    margen_pct: float
    modo_margen: str  # "sobre_costo" o "sobre_precio"
    items_cv: List[Tuple[str, float]]  # (concepto, valor_unitario_anio1)
    items_cf: List[Tuple[str, float]]  # (concepto, valor_anual_anio1)

    crec_demanda_pct: float
    crec_precio_pct: float
    crec_cv_pct: float
    crec_cf_pct: float

    capital_trabajo_inicial: float
    inversion_activos_fijos: float
    vida_util_anios: int
    valor_residual: float

    tasa_impuesto_pct: float
    dias_anio_comercial: int = 360
    pct_venta_contado: float = 100.0
    pct_compra_contado: float = 100.0
    tasa_descuento_pct: float = 12.0


def _num(x):
    return isinstance(x, (int, float))


def _safe_div_global(a, b):
    return a / b if _num(a) and _num(b) and b != 0 else None


def _npv(rate, flows):
    return sum(cf / ((1.0 + rate) ** i) for i, cf in enumerate(flows))


def _irr(flows, low=-0.9999, high=10.0, iters=200):
    if not flows or all(cf >= 0 for cf in flows) or all(cf <= 0 for cf in flows):
        return None
    f_low = _npv(low, flows)
    f_high = _npv(high, flows)
    if f_low * f_high > 0:
        return None
    for _ in range(iters):
        mid = (low + high) / 2.0
        f_mid = _npv(mid, flows)
        if abs(f_mid) < 1e-7:
            return mid
        if f_low * f_mid <= 0:
            high = mid
            f_high = f_mid
        else:
            low = mid
            f_low = f_mid
    return (low + high) / 2.0


def _payback(flows):
    acc = 0.0
    for i, cf in enumerate(flows[1:], start=1):
        prev_acc = acc
        acc += cf
        if acc >= 0:
            need = -prev_acc
            step = cf if cf != 0 else 1
            return (i - 1) + (need / step if step else 0)
    return None


def calcular_presupuesto_5_anios(p: ParametrosPresupuesto5Anios) -> Dict[str, object]:
    if p.demanda_mensual <= 0:
        raise ValueError("La demanda mensual debe ser mayor que cero.")
    if p.vida_util_anios <= 0:
        raise ValueError("La vida util de los activos fijos debe ser mayor a 0 años.")
    if p.dias_anio_comercial <= 0 or p.dias_anio_comercial > 366:
        raise ValueError("Los dias laborales al año deben estar entre 1 y 366.")
    if p.valor_residual < 0 or p.valor_residual > p.inversion_activos_fijos:
        raise ValueError("El valor residual debe estar entre 0 y la inversion en activos fijos.")
    if not (0 <= p.tasa_impuesto_pct < 100):
        raise ValueError("La tasa de impuestos debe estar entre 0% y 99.9%.")
    if not (0 <= p.pct_venta_contado <= 100) or not (0 <= p.pct_compra_contado <= 100):
        raise ValueError("Los porcentajes de contado deben estar entre 0% y 100%.")

    cv_unit_base = sum(val for _, val in p.items_cv)
    cf_anual_base = sum(val for _, val in p.items_cf)

    if cv_unit_base <= 0:
        raise ValueError("Agrega al menos un costo variable unitario mayor a 0.")

    m = p.margen_pct / 100.0
    if p.modo_margen == "sobre_costo":
        precio_base = cv_unit_base * (1.0 + m)
    else:
        if m >= 1.0:
            raise ValueError("El margen sobre el precio debe ser menor al 100%.")
        precio_base = cv_unit_base / (1.0 - m)

    dep_anual_base = (p.inversion_activos_fijos - p.valor_residual) / p.vida_util_anios

    g_dem = p.crec_demanda_pct / 100.0
    g_pre = p.crec_precio_pct / 100.0
    g_cv = p.crec_cv_pct / 100.0
    g_cf = p.crec_cf_pct / 100.0
    t_imp = p.tasa_impuesto_pct / 100.0
    p_vta_cont = p.pct_venta_contado / 100.0
    p_cmp_cont = p.pct_compra_contado / 100.0

    # Saldos iniciales (Año 0)
    caja_prev = p.capital_trabajo_inicial
    cxc_prev = 0.0
    cxp_prev = 0.0
    af_bruto = p.inversion_activos_fijos
    dep_acum_prev = 0.0
    capital_social = p.capital_trabajo_inicial + p.inversion_activos_fijos
    util_retenidas_prev = 0.0

    proyeccion_operativa = []
    metas_ventas = []
    estado_resultados = []
    flujo_caja = []
    balance_general = []

    semanas_anio = p.dias_anio_comercial / 7.0
    demanda_anio1 = p.demanda_mensual * 12.0

    for t in range(5):
        anio = f"Año {t + 1}"
        demanda = demanda_anio1 * ((1.0 + g_dem) ** t)
        precio = precio_base * ((1.0 + g_pre) ** t)
        cv_unit = cv_unit_base * ((1.0 + g_cv) ** t)
        cf_total = cf_anual_base * ((1.0 + g_cf) ** t)
        dep = dep_anual_base if (t + 1) <= p.vida_util_anios else 0.0

        # 1. Estado de Resultados
        ingresos = demanda * precio
        costo_var_total = demanda * cv_unit
        margen_contribucion = ingresos - costo_var_total
        ebitda = margen_contribucion - cf_total
        utilidad_operativa = ebitda - dep
        impuestos = max(0.0, utilidad_operativa * t_imp)
        utilidad_neta = utilidad_operativa - impuestos

        proyeccion_operativa.append({
            "periodo": anio,
            "demanda": demanda,
            "precio": precio,
            "cv_unit": cv_unit,
            "cf_total": cf_total,
            "dep": dep,
        })

        metas_ventas.append({
            "periodo": anio,
            "precio": precio,
            "vta_anual_usd": ingresos,
            "vta_mensual_usd": ingresos / 12.0,
            "vta_quincenal_usd": ingresos / 24.0,
            "vta_semanal_usd": ingresos / semanas_anio,
            "vta_diaria_usd": ingresos / p.dias_anio_comercial,
            "und_anual": demanda,
            "und_mensual": demanda / 12.0,
            "und_quincenal": demanda / 24.0,
            "und_semanal": demanda / semanas_anio,
            "und_diaria": demanda / p.dias_anio_comercial,
        })

        estado_resultados.append({
            "periodo": anio,
            "ingresos": ingresos,
            "costo_variable": costo_var_total,
            "margen_contribucion": margen_contribucion,
            "costos_fijos": cf_total,
            "ebitda": ebitda,
            "depreciacion": dep,
            "utilidad_operativa": utilidad_operativa,
            "impuestos": impuestos,
            "utilidad_neta": utilidad_neta,
        })

        # 2. Flujo de Caja
        cobros_contado = ingresos * p_vta_cont
        entradas_efectivo = cobros_contado + cxc_prev
        cxc_fin = ingresos * (1.0 - p_vta_cont)

        pagos_var_contado = costo_var_total * p_cmp_cont
        cxp_fin = costo_var_total * (1.0 - p_cmp_cont)

        salidas_efectivo = pagos_var_contado + cxp_prev + cf_total + impuestos
        flujo_neto = entradas_efectivo - salidas_efectivo
        caja_fin = caja_prev + flujo_neto

        flujo_caja.append({
            "periodo": anio,
            "saldo_inicial": caja_prev,
            "entradas": entradas_efectivo,
            "salidas": salidas_efectivo,
            "flujo_neto": flujo_neto,
            "saldo_final": caja_fin,
        })

        # 3. Balance General
        dep_acum_fin = dep_acum_prev + dep
        af_neto_fin = af_bruto - dep_acum_fin

        total_activos = caja_fin + cxc_fin + af_neto_fin
        total_pasivos = cxp_fin
        util_retenidas_fin = util_retenidas_prev + utilidad_neta
        total_patrimonio = capital_social + util_retenidas_fin
        pasivo_mas_pat = total_pasivos + total_patrimonio

        balance_general.append({
            "periodo": anio,
            "caja": caja_fin,
            "cxc": cxc_fin,
            "af_neto": af_neto_fin,
            "total_activos": total_activos,
            "cxp": cxp_fin,
            "capital_social": capital_social,
            "util_retenidas": util_retenidas_fin,
            "total_patrimonio": total_patrimonio,
            "pasivo_mas_pat": pasivo_mas_pat,
            "diferencia": total_activos - pasivo_mas_pat,
        })

        caja_prev = caja_fin
        cxc_prev = cxc_fin
        cxp_prev = cxp_fin
        dep_acum_prev = dep_acum_fin
        util_retenidas_prev = util_retenidas_fin

    mc_unit_base = precio_base - cv_unit_base
    pe_ebitda_und = (cf_anual_base / mc_unit_base) if mc_unit_base > 0 else None
    pe_ebit_und = ((cf_anual_base + dep_anual_base) / mc_unit_base) if mc_unit_base > 0 else None

    return {
        "resumen_base": {
            "cv_unit_base": cv_unit_base,
            "cf_anual_base": cf_anual_base,
            "precio_base": precio_base,
            "dep_anual_base": dep_anual_base,
            "mc_unit_base": mc_unit_base,
            "pe_ebitda_und": pe_ebitda_und,
            "pe_ebitda_usd": (pe_ebitda_und * precio_base) if pe_ebitda_und is not None else None,
            "pe_ebit_und": pe_ebit_und,
            "pe_ebit_usd": (pe_ebit_und * precio_base) if pe_ebit_und is not None else None,
        },
        "proyeccion_operativa": proyeccion_operativa,
        "metas_ventas": metas_ventas,
        "estado_resultados": estado_resultados,
        "flujo_caja": flujo_caja,
        "balance_general": balance_general,
    }


def valoracion_proyecto(params: ParametrosPresupuesto5Anios, tasa_descuento_pct: float) -> Dict[str, float | None]:
    res = calcular_presupuesto_5_anios(params)
    fc = res["flujo_caja"]
    bg = res["balance_general"]
    inversion_inicial = (params.capital_trabajo_inicial or 0.0) + (params.inversion_activos_fijos or 0.0)
    flujos_periodo = [f.get("flujo_neto") or 0.0 for f in fc]
    flujos_proyecto = [-inversion_inicial] + flujos_periodo
    rate = (tasa_descuento_pct or 0.0) / 100.0

    van = _npv(rate, flujos_proyecto)
    tir = _irr(flujos_proyecto)
    pb = _payback(flujos_proyecto)

    beneficios = [max(cf, 0.0) for cf in flujos_periodo]
    costos = [0.0] + [-min(cf, 0.0) for cf in flujos_periodo]
    costos[0] += inversion_inicial
    vp_beneficios = _npv(rate, [0.0] + beneficios)
    vp_costos = _npv(rate, costos)
    bc = _safe_div_global(vp_beneficios, vp_costos)

    # Flujo con liquidacion al Año 5: recupera capital de trabajo inicial + CxC - CxP + valor residual
    ultimo_bg = bg[-1] if bg else {}
    recup_liq = (
        (params.capital_trabajo_inicial or 0.0)
        + float(ultimo_bg.get("cxc") or 0.0)
        - float(ultimo_bg.get("cxp") or 0.0)
        + (params.valor_residual or 0.0)
    )
    flujos_liq = list(flujos_proyecto)
    if len(flujos_liq) > 1:
        flujos_liq[-1] += recup_liq
    van_liq = _npv(rate, flujos_liq)
    tir_liq = _irr(flujos_liq)

    return {
        "VAN": van,
        "TIR": tir,
        "BC": bc,
        "PAYBACK": pb,
        "VAN_LIQ": van_liq,
        "TIR_LIQ": tir_liq,
        "RECUP_LIQ": recup_liq,
    }


MC_OPCIONES = [
    (
        "Precio / margen / costo variable",
        [
            ("costo_variable", "Costo variable unit. ($)"),
            ("margen_pct", "Margen de contribucion (%)"),
        ],
    ),
    ("Demanda mensual", [("demanda_mensual", "Demanda mensual (und)")]),
    ("Costo fijo", [("costo_fijo", "Costo fijo anual ($)")]),
]


def _clonar_params(params: ParametrosPresupuesto5Anios) -> ParametrosPresupuesto5Anios:
    return replace(
        params,
        items_cv=[(c, v) for c, v in params.items_cv],
        items_cf=[(c, v) for c, v in params.items_cf],
    )


def _aplicar_variable_mc(params: ParametrosPresupuesto5Anios, variable: str, valor: float) -> ParametrosPresupuesto5Anios:
    p = _clonar_params(params)
    variable = variable.strip().lower()
    valor = float(valor)
    valor_no_neg = max(1e-9, valor)

    if variable in {"demanda", "demanda_mensual", "demanda_anio1"}:
        p.demanda_mensual = valor_no_neg
    elif variable in {"precio", "precio_venta", "margen_pct", "margen", "precio_de_venta"}:
        cv = sum(v for _, v in p.items_cv)
        if variable in {"margen", "margen_pct"}:
            p.margen_pct = max(-99.0, min(99.0, valor))
            p.modo_margen = "sobre_costo"
        elif cv > 0:
            p.margen_pct = max(0.0, ((valor_no_neg / cv) - 1.0) * 100.0)
            p.modo_margen = "sobre_costo"
    elif variable in {"costo_variable", "costo_variable_unit", "cv", "costo_var_unit"}:
        cv = sum(v for _, v in p.items_cv)
        if cv > 0:
            factor = valor_no_neg / cv
            p.items_cv = [(c, v * factor) for c, v in p.items_cv]
        elif p.items_cv:
            p.items_cv = [(c, valor_no_neg / len(p.items_cv)) for c, _ in p.items_cv]
        else:
            p.items_cv = [("Costo variable", valor_no_neg)]
    elif variable in {"costo_fijo", "costos_fijos", "cf", "costo_fijo_anual", "costos_fijos_operativos"}:
        cf = sum(v for _, v in p.items_cf)
        if cf > 0:
            factor = valor_no_neg / cf
            p.items_cf = [(c, v * factor) for c, v in p.items_cf]
        elif p.items_cf:
            p.items_cf = [(c, valor_no_neg / len(p.items_cf)) for c, _ in p.items_cf]
        else:
            p.items_cf = [("Costo fijo", valor_no_neg)]
    else:
        raise ValueError(f"Variable Monte Carlo no soportada: {variable}")
    return p


def simular_montecarlo_escenarios(
    params_base: ParametrosPresupuesto5Anios,
    iteraciones: int,
    tasa_descuento_pct: float,
    escenarios: List[Dict[str, object]],
    seed: int | None = None,
) -> List[Dict[str, object]]:
    """Monte Carlo con 3 escenarios ponderados; incluye P(VAN > 0) y muestras para grafico."""
    if iteraciones <= 0:
        raise ValueError("Iteraciones por escenario debe ser mayor a 0.")
    if not escenarios:
        raise ValueError("Agrega al menos un escenario.")

    total_prob = 0.0
    for esc in escenarios:
        prob = float(esc.get("probabilidad", 0.0))
        if prob < 0:
            raise ValueError(f"La probabilidad de {esc.get('nombre', '?')} no puede ser negativa.")
        total_prob += prob
    if abs(total_prob - 1.0) > 1e-9:
        raise ValueError(f"Las probabilidades deben sumar 1. Suma actual: {total_prob:.6f}.")

    rng = random.Random(seed)
    outputs: List[Dict[str, object]] = []
    for esc in escenarios:
        nombre = str(esc.get("nombre", "Escenario"))
        probabilidad = float(esc.get("probabilidad", 0.0))
        variables = esc.get("variables") or []
        if not variables:
            raise ValueError(f"El escenario {nombre} no tiene variables.")

        vals = {"VAN": [], "TIR": [], "BC": [], "PAYBACK": []}
        for _ in range(iteraciones):
            p_mod = params_base
            for var in variables:
                var_key = str(var["variable"])
                media = float(var["media"])
                sd = float(var["sd"])
                if sd < 0:
                    raise ValueError(f"La desviacion de {var_key} en {nombre} no puede ser negativa.")
                x = rng.gauss(media, sd)
                p_mod = _aplicar_variable_mc(p_mod, var_key, x)
            v = valoracion_proyecto(p_mod, tasa_descuento_pct)
            for k in vals:
                if _num(v.get(k)):
                    vals[k].append(float(v[k]))

        van_serie = vals["VAN"]
        prob_pos = (sum(1 for x in van_serie if x > 0) / len(van_serie)) if van_serie else None

        fila: Dict[str, object] = {
            "scenario": nombre,
            "probabilidad": probabilidad,
            "variable": ", ".join(str(v["variable"]) for v in variables),
            "detalle_inputs": " · ".join(
                f"{v['variable']}: media {float(v['media']):,.2f} / sd {float(v['sd']):,.2f}"
                for v in variables
            ),
            "iteraciones": iteraciones,
            "VAN_prob_pos": prob_pos,
            "VAN_samples": van_serie,
        }
        for k, serie in vals.items():
            if serie:
                fila[f"{k}_media"] = statistics.mean(serie)
                fila[f"{k}_sd"] = statistics.pstdev(serie) if len(serie) > 1 else 0.0
                fila[f"{k}_n"] = len(serie)
                fila[f"{k}_p50"] = statistics.median(serie)
            else:
                fila[f"{k}_media"] = None
                fila[f"{k}_sd"] = None
                fila[f"{k}_n"] = 0
                fila[f"{k}_p50"] = None
        outputs.append(fila)
    return outputs


class DialogoCosto(tk.Toplevel):
    """Dialogo unico para crear o editar un costo variable o fijo."""

    def __init__(self, parent, titulo: str, concepto_ini: str = "", valor_ini: str = ""):
        super().__init__(parent)
        self.title(titulo)
        self.geometry("380x190")
        self.resizable(False, False)
        self.configure(bg=BG)
        self.transient(parent)
        self.grab_set()
        self.resultado = None

        box = tk.Frame(self, bg=CARD, padx=16, pady=14, highlightbackground=BORDER, highlightthickness=1)
        box.pack(fill="both", expand=True, padx=12, pady=12)

        tk.Label(box, text="Concepto:", bg=CARD, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.var_c = tk.StringVar(value=concepto_ini)
        ent_c = tk.Entry(
            box, textvariable=self.var_c, bg=PANEL, fg=TEXT, insertbackground=TEXT,
            relief="flat", highlightbackground=BORDER, highlightthickness=1, font=("Segoe UI", 9),
        )
        ent_c.pack(fill="x", pady=(2, 8), ipady=3)
        ent_c.focus_set()

        tk.Label(box, text="Valor ($):", bg=CARD, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.var_v = tk.StringVar(value=valor_ini)
        ent_v = tk.Entry(
            box, textvariable=self.var_v, bg=PANEL, fg=TEXT, insertbackground=TEXT,
            relief="flat", highlightbackground=BORDER, highlightthickness=1, font=("Consolas", 9),
        )
        ent_v.pack(fill="x", pady=(2, 10), ipady=3)
        ent_v.bind("<Return>", lambda _e: self._aceptar())

        btns = tk.Frame(box, bg=CARD)
        btns.pack(fill="x")
        tk.Button(
            btns, text="Cancelar", command=self.destroy, bg=PANEL, fg=MUTED,
            relief="flat", padx=10, pady=4, cursor="hand2",
        ).pack(side="right", padx=(6, 0))
        tk.Button(
            btns, text="Guardar", command=self._aceptar, bg=ACCENT, fg="white",
            activebackground=ACCENT_HI, activeforeground="white",
            relief="flat", font=("Segoe UI", 9, "bold"), padx=12, pady=4, cursor="hand2",
        ).pack(side="right")

        self.wait_window()

    def _aceptar(self):
        concepto = self.var_c.get().strip()
        if not concepto:
            messagebox.showwarning("Dato requerido", "Ingresa el nombre del concepto.", parent=self)
            return
        try:
            val = float(self.var_v.get().strip().replace(",", ""))
            if val < 0:
                raise ValueError()
        except ValueError:
            messagebox.showerror("Valor invalido", "Ingresa un numero mayor o igual a 0.", parent=self)
            return
        self.resultado = (concepto, val)
        self.destroy()


class AppPresupuestoMaestro5Anios:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.lang_name = load_ui_lang_pref()
        self.lang_var = tk.StringVar(value=self.lang_name)

        self.root.title(tr_pm(self.lang_name, "Presupuesto Maestro Pro — Modelo Financiero a 5 Años"))
        self.root.geometry("1400x860")
        self.root.minsize(1100, 680)
        self.root.configure(bg=BG)

        self._cola_ui = queue.Queue()
        self._ultimo_res = None
        self._ultimo_params = None
        self._ultimo_mc = None
        self._charts_canvas = None
        self._mc_canvas = None
        self._mc_corriendo = False

        self.items_cv: List[Tuple[str, float]] = [
            ("Materia prima directa", 14000.0),
            ("Mano de obra directa", 5500.0),
            ("Empaque y logistica unitaria", 2500.0),
        ]
        self.items_cf: List[Tuple[str, float]] = [
            ("Arriendo y servicios operativos", 24000000.0),
            ("Nomina administrativa y ventas", 36000000.0),
            ("Software, seguros y mantenimiento", 8000000.0),
        ]

        self._configurar_estilo()
        self._construir_ui()
        translate_widget_tree(self.root, self.lang_name)
        self._refrescar_listas_costos()
        self._refrescar_presupuestos_guardados()
        self.calcular()
        self.root.after(120, self._procesar_cola_ui)

    def _tr(self, text: str) -> str:
        return tr_pm(self.lang_name, text)

    def _on_language_change(self, _event=None):
        chosen = self.lang_var.get()
        if chosen not in UI_LANGUAGES or chosen == self.lang_name:
            return
        tab_idx = 0
        try:
            tab_idx = self.notebook.index(self.notebook.select())
        except Exception:
            pass
        saved_vars = {k: v.get() for k, v in getattr(self, "vars", {}).items()}
        saved_modo = self.var_modo_margen.get() if hasattr(self, "var_modo_margen") else "sobre_costo"
        saved_mc_var = self.var_mc_variable.get() if hasattr(self, "var_mc_variable") else MC_OPCIONES[0][0]
        saved_mc_iter = self.var_mc_iteraciones.get() if hasattr(self, "var_mc_iteraciones") else "1000"
        saved_pres = self.var_presupuesto_guardado.get() if hasattr(self, "var_presupuesto_guardado") else ""

        self.lang_name = chosen
        save_ui_lang_pref(chosen)
        self.root.title(self._tr("Presupuesto Maestro Pro — Modelo Financiero a 5 Años"))
        for child in self.root.winfo_children():
            child.destroy()
        self._charts_canvas = None
        self._mc_canvas = None
        self._construir_ui()

        for k, val in saved_vars.items():
            if k in self.vars:
                self.vars[k].set(val)
        self.var_modo_margen.set(saved_modo)
        self.var_mc_variable.set(saved_mc_var)
        self.var_mc_iteraciones.set(saved_mc_iter)
        self.var_presupuesto_guardado.set(saved_pres)

        translate_widget_tree(self.root, self.lang_name)
        self._refrescar_listas_costos()
        self._refrescar_presupuestos_guardados()
        self.calcular()
        try:
            self.notebook.select(tab_idx)
        except Exception:
            pass

    def _configurar_estilo(self):
        self.style = ttk.Style()
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass
        self.style.configure(".", background=BG, foreground=TEXT, font=("Segoe UI", 9))
        self.style.configure("TFrame", background=BG)
        self.style.configure(
            "TCombobox",
            fieldbackground=PANEL,
            background=CARD,
            foreground=TEXT,
            arrowcolor=TEXT,
            bordercolor=BORDER,
        )
        self.style.map(
            "TCombobox",
            fieldbackground=[("readonly", PANEL)],
            selectbackground=[("readonly", ACCENT)],
            selectforeground=[("readonly", "white")],
        )
        self.root.option_add("*TCombobox*Listbox.background", CARD)
        self.root.option_add("*TCombobox*Listbox.foreground", TEXT)
        self.root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
        self.root.option_add("*TCombobox*Listbox.selectForeground", "white")

        self.style.configure(
            "Treeview",
            background=PANEL,
            fieldbackground=PANEL,
            foreground=TEXT,
            rowheight=25,
            bordercolor=BORDER,
            font=("Segoe UI", 9),
        )
        self.style.configure(
            "Treeview.Heading",
            background=CARD,
            foreground=TEXT,
            bordercolor=BORDER,
            font=("Segoe UI", 9, "bold"),
        )
        self.style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "white")])
        self.style.map("Treeview.Heading", background=[("active", CARD_HI)])

        self.style.configure("TNotebook", background=BG, borderwidth=0)
        self.style.configure("TNotebook.Tab", background=CARD, foreground=MUTED, font=("Segoe UI", 9, "bold"), padding=[10, 5])
        self.style.map("TNotebook.Tab", background=[("selected", ACCENT)], foreground=[("selected", "white")])

    def _construir_ui(self):
        header = tk.Frame(self.root, bg=PANEL, padx=16, pady=10)
        header.pack(fill=tk.X)

        tit = tk.Frame(header, bg=PANEL)
        tit.pack(side=tk.LEFT)
        tk.Label(
            tit,
            text="PRESUPUESTO MAESTRO PRO (5 AÑOS)",
            font=("Segoe UI", 15, "bold"),
            bg=PANEL,
            fg=TEXT,
        ).pack(anchor="w")
        tk.Label(
            tit,
            text="Proyeccion financiera, punto de equilibrio, ratios, graficas y Monte Carlo",
            font=("Segoe UI", 9),
            bg=PANEL,
            fg=MUTED,
        ).pack(anchor="w")

        hdr_btns = tk.Frame(header, bg=PANEL)
        hdr_btns.pack(side=tk.RIGHT)

        tk.Label(
            hdr_btns,
            text=self._tr("Idioma:"),
            font=("Segoe UI", 9, "bold"),
            bg=PANEL,
            fg=MUTED,
        ).pack(side=tk.LEFT, padx=(0, 4))
        cb_lang = ttk.Combobox(
            hdr_btns,
            textvariable=self.lang_var,
            values=list(UI_LANGUAGES.keys()),
            state="readonly",
            width=10,
        )
        cb_lang.pack(side=tk.LEFT, padx=(0, 10))
        cb_lang.bind("<<ComboboxSelected>>", self._on_language_change)

        tk.Button(
            hdr_btns,
            text="Copiar pestaña",
            command=self._copiar_tabla_activa,
            bg=CARD,
            fg=TEXT,
            activebackground=CARD_HI,
            activeforeground=TEXT,
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT,
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            hdr_btns,
            text="Exportar Excel",
            command=self._exportar_excel,
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT,
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(
            hdr_btns,
            text="CALCULAR PROYECCION",
            bg=OK,
            fg="#052E16",
            activebackground="#059669",
            activeforeground="white",
            font=("Segoe UI", 10, "bold"),
            relief=tk.FLAT,
            padx=16,
            pady=5,
            cursor="hand2",
            command=self.calcular,
        ).pack(side=tk.LEFT)

        tk.Frame(self.root, bg=BORDER, height=1).pack(fill=tk.X)

        paned = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, bg=BG, sashwidth=6, sashrelief=tk.FLAT)
        paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        # --- PANEL IZQUIERDO CON SCROLL Y RUEDA DEL MOUSE ---
        izq_outer = tk.Frame(paned, bg=BG, width=530)
        paned.add(izq_outer, minsize=480)

        self.canvas_izq = tk.Canvas(izq_outer, bg=BG, highlightthickness=0)
        sb_izq = ttk.Scrollbar(izq_outer, orient=tk.VERTICAL, command=self.canvas_izq.yview)
        self.panel_entradas = tk.Frame(self.canvas_izq, bg=BG)

        self.panel_entradas.bind(
            "<Configure>",
            lambda _e: self.canvas_izq.configure(scrollregion=self.canvas_izq.bbox("all")),
        )
        win_id = self.canvas_izq.create_window((0, 0), window=self.panel_entradas, anchor="nw")
        self.canvas_izq.bind("<Configure>", lambda e: self.canvas_izq.itemconfig(win_id, width=e.width))
        self.canvas_izq.configure(yscrollcommand=sb_izq.set)

        sb_izq.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas_izq.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Scroll con rueda del mouse solo cuando el cursor esta dentro del panel izquierdo
        def _on_mousewheel(event):
            widget = self.root.winfo_containing(event.x_root, event.y_root)
            cur = widget
            dentro_izq = False
            while cur is not None:
                if cur == izq_outer:
                    dentro_izq = True
                    break
                cur = cur.master
            if dentro_izq and event.delta:
                self.canvas_izq.yview_scroll(int(-event.delta / 120), "units")

        self.root.bind_all("<MouseWheel>", _on_mousewheel)

        self.vars: Dict[str, tk.StringVar] = {}

        # TARJETA 0: PRESUPUESTOS GUARDADOS
        c0 = self._crear_tarjeta(self.panel_entradas, "Presupuestos guardados")
        sg = tk.Frame(c0, bg=CARD)
        sg.pack(fill=tk.X)
        self.var_presupuesto_guardado = tk.StringVar()
        self.combo_presupuestos_guardados = ttk.Combobox(sg, textvariable=self.var_presupuesto_guardado, state="readonly")
        self.combo_presupuestos_guardados.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))
        for txt, cmd, bgc in [
            ("Cargar", self._cargar_presupuesto_guardado, CARD_HI),
            ("Guardar", self._guardar_presupuesto_actual, ACCENT),
            ("Eliminar", self._eliminar_presupuesto_guardado, ERR),
        ]:
            tk.Button(
                sg, text=txt, command=cmd, bg=bgc, fg="white", relief=tk.FLAT,
                font=("Segoe UI", 8, "bold"), padx=8, pady=4, cursor="hand2",
            ).pack(side=tk.LEFT, padx=2)

        # TARJETA 1: OPERACION BASE
        c1 = self._crear_tarjeta(self.panel_entradas, "1. Operacion Base (Año 1), Impuestos y Credito")
        grid1 = tk.Frame(c1, bg=CARD)
        grid1.pack(fill=tk.X)

        self._campo_grid(grid1, 0, 0, "Demanda Mensual (und):", "demanda_mensual", "300")
        self._campo_grid(grid1, 0, 1, "Margen de rentabilidad (%):", "margen_pct", "45")
        self._campo_grid(grid1, 1, 0, "Tasa de impuestos (%):", "tasa_impuesto_pct", "35")
        self._campo_grid(grid1, 1, 1, "Tasa de descuento / WACC (%):", "tasa_descuento_pct", "12")
        self._campo_grid(grid1, 2, 0, "% Ventas de contado:", "pct_venta_contado", "85")
        self._campo_grid(grid1, 2, 1, "% Compras de contado:", "pct_compra_contado", "100")
        self._campo_grid(grid1, 3, 0, "Dias laborales al año (360/365):", "dias_anio_comercial", "360")

        fila_modo = tk.Frame(c1, bg=CARD)
        fila_modo.pack(fill=tk.X, pady=(6, 2))
        tk.Label(fila_modo, text="Calculo del precio:", bg=CARD, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_modo_margen = tk.StringVar(value="sobre_costo")
        for txt, val in [("Sobre costo (Mark-up)", "sobre_costo"), ("Sobre precio", "sobre_precio")]:
            tk.Radiobutton(
                fila_modo, text=txt, variable=self.var_modo_margen, value=val,
                bg=CARD, fg=TEXT, selectcolor=PANEL, activebackground=CARD, activeforeground=TEXT,
                font=("Segoe UI", 9), command=self.calcular,
            ).pack(side=tk.LEFT, padx=(8, 4))

        self.lbl_precio_calc = tk.Label(
            c1, text="Precio Año 1: $0", bg=PANEL, fg=OK,
            font=("Segoe UI", 9, "bold"), padx=8, pady=5, anchor="w",
        )
        self.lbl_precio_calc.pack(fill=tk.X, pady=(6, 0))

        # TARJETA 2: COSTOS VARIABLES
        c2 = self._crear_tarjeta(self.panel_entradas, "2. Costos Variables Unitarios (Año 1)")
        self.tree_cv, self.lbl_total_cv = self._crear_lista_costos(
            c2, "Costo Unit. ($)", self._agregar_cv, self._editar_cv, self._eliminar_cv
        )

        # TARJETA 3: COSTOS FIJOS
        c3 = self._crear_tarjeta(self.panel_entradas, "3. Costos y Gastos Fijos Anuales (Año 1)")
        self.tree_cf, self.lbl_total_cf = self._crear_lista_costos(
            c3, "Costo Anual ($)", self._agregar_cf, self._editar_cf, self._eliminar_cf
        )

        # TARJETA 4: INVERSION Y DEPRECIACION
        c4 = self._crear_tarjeta(self.panel_entradas, "4. Inversion Inicial y Depreciacion")
        grid4 = tk.Frame(c4, bg=CARD)
        grid4.pack(fill=tk.X)

        self._campo_grid(grid4, 0, 0, "Capital de trabajo inicial ($):", "capital_trabajo_inicial", "25000000")
        self._campo_grid(grid4, 0, 1, "Inversion Activos Fijos ($):", "inversion_activos_fijos", "60000000")
        self._campo_grid(grid4, 1, 0, "Vida util Activos Fijos (años):", "vida_util_anios", "5")
        self._campo_grid(grid4, 1, 1, "Valor residual ($):", "valor_residual", "0")

        self.lbl_dep_calc = tk.Label(
            c4, text="Depreciacion lineal anual: $0", bg=PANEL, fg="#38BDF8",
            font=("Segoe UI", 9, "bold"), padx=8, pady=5, anchor="w",
        )
        self.lbl_dep_calc.pack(fill=tk.X, pady=(6, 0))

        # TARJETA 5: CRECIMIENTO
        c5 = self._crear_tarjeta(self.panel_entradas, "5. Tasas de Crecimiento Anual (% Años 2 a 5)")
        grid5 = tk.Frame(c5, bg=CARD)
        grid5.pack(fill=tk.X)

        self._campo_grid(grid5, 0, 0, "Crecimiento Demanda (%):", "crec_demanda_pct", "8.0")
        self._campo_grid(grid5, 0, 1, "Crecimiento Precio Venta (%):", "crec_precio_pct", "5.0")
        self._campo_grid(grid5, 1, 0, "Crecimiento Costo Variable (%):", "crec_cv_pct", "4.5")
        self._campo_grid(grid5, 1, 1, "Crecimiento Costo Fijo (%):", "crec_cf_pct", "4.0")

        # TARJETA 6: MONTE CARLO
        c6 = self._crear_tarjeta(self.panel_entradas, "6. Monte Carlo · 3 escenarios")
        mc = tk.Frame(c6, bg=CARD)
        mc.pack(fill=tk.X)
        self.var_mc_variable = tk.StringVar(value=MC_OPCIONES[0][0])
        self.var_mc_iteraciones = tk.StringVar(value="1000")

        tk.Label(mc, text="Variable:", bg=CARD, fg=MUTED).grid(row=0, column=0, sticky="w")
        self.combo_mc_variable = ttk.Combobox(
            mc, textvariable=self.var_mc_variable, state="readonly",
            values=[etiqueta for etiqueta, _specs in MC_OPCIONES], width=32,
        )
        self.combo_mc_variable.grid(row=0, column=1, sticky="ew", padx=4, pady=3, columnspan=2)

        tk.Label(mc, text="Iteraciones / escenario:", bg=CARD, fg=MUTED).grid(row=1, column=0, sticky="w")
        tk.Entry(
            mc, textvariable=self.var_mc_iteraciones, width=12, bg=PANEL, fg=TEXT,
            insertbackground=TEXT, relief="flat", highlightbackground=BORDER, highlightthickness=1,
        ).grid(row=1, column=1, sticky="w", padx=4, pady=3)

        self.mc_holder = tk.Frame(mc, bg=CARD)
        self.mc_holder.grid(row=2, column=0, columnspan=3, sticky="nsew", pady=(4, 0))

        factores = [
            {"costo_variable": 0.85, "costo_fijo": 0.85, "demanda_mensual": 1.15, "margen_pct": 1.10},
            {"costo_variable": 1.00, "costo_fijo": 1.00, "demanda_mensual": 1.00, "margen_pct": 1.00},
            {"costo_variable": 1.20, "costo_fijo": 1.20, "demanda_mensual": 0.85, "margen_pct": 0.90},
        ]
        self.mc_scenario_boxes = []
        for col, (nombre, p_def) in enumerate([("Optimista", "0.20"), ("Conservador", "0.60"), ("Pesimista", "0.20")]):
            box = tk.LabelFrame(self.mc_holder, text=nombre, bg=CARD, fg=TEXT, font=("Segoe UI", 8, "bold"))
            box.grid(row=0, column=col, sticky="nsew", padx=3, pady=2)
            self.mc_holder.columnconfigure(col, weight=1)
            cont = tk.Frame(box, bg=CARD)
            cont.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)
            v_prob = tk.StringVar(value=p_def)
            v_prob.trace_add("write", lambda *_: self._actualizar_suma_prob())
            self.mc_scenario_boxes.append({
                "nombre": nombre, "contenedor": cont, "prob": v_prob,
                "factores": factores[col], "fields": {}, "specs": [],
            })

        self.lbl_mc_prob_total = tk.Label(mc, text="Suma probabilidades: 1.000000", bg=CARD, fg=OK, font=("Segoe UI", 8, "bold"))
        self.lbl_mc_prob_total.grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 0))

        self.var_mc_variable.trace_add("write", lambda *_: self._rebuild_mc_scenarios())
        self._rebuild_mc_scenarios()

        self.btn_mc = tk.Button(
            c6, text="Correr Monte Carlo (3 escenarios)", command=self._ejecutar_montecarlo,
            bg=ACCENT, fg="white", activebackground=ACCENT_HI, activeforeground="white",
            relief=tk.FLAT, font=("Segoe UI", 9, "bold"), pady=6, cursor="hand2",
        )
        self.btn_mc.pack(fill=tk.X, pady=(8, 0))

        # --- PANEL DERECHO ---
        der_frame = tk.Frame(paned, bg=BG)
        paned.add(der_frame, minsize=560)

        self.lbl_status = tk.Label(
            der_frame, text="Proyeccion lista.", bg=PANEL, fg=OK,
            font=("Segoe UI", 9, "bold"), anchor="w", padx=10, pady=6,
            highlightbackground=BORDER, highlightthickness=1,
        )
        self.lbl_status.pack(fill=tk.X, pady=(0, 6))

        self.notebook = ttk.Notebook(der_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        tab_er = tk.Frame(self.notebook, bg=BG)
        tab_fc = tk.Frame(self.notebook, bg=BG)
        tab_bg = tk.Frame(self.notebook, bg=BG)
        tab_metas = tk.Frame(self.notebook, bg=BG)
        tab_op = tk.Frame(self.notebook, bg=BG)
        tab_horizontal = tk.Frame(self.notebook, bg=BG)
        tab_vertical = tk.Frame(self.notebook, bg=BG)
        tab_ratios = tk.Frame(self.notebook, bg=BG)
        tab_valoracion = tk.Frame(self.notebook, bg=BG)
        self.tab_graficas = tk.Frame(self.notebook, bg=BG)
        self.tab_montecarlo = tk.Frame(self.notebook, bg=BG)

        self.notebook.add(tab_er, text="Estado de Resultados")
        self.notebook.add(tab_fc, text="Flujo de Caja")
        self.notebook.add(tab_bg, text="Balance General")
        self.notebook.add(tab_metas, text="Metas de Ventas")
        self.notebook.add(tab_op, text="Supuestos")
        self.notebook.add(tab_horizontal, text="Horizontal")
        self.notebook.add(tab_vertical, text="Vertical")
        self.notebook.add(tab_ratios, text="Ratios")
        self.notebook.add(tab_valoracion, text="Valoracion")
        self.notebook.add(self.tab_graficas, text="Graficas")
        self.notebook.add(self.tab_montecarlo, text="Monte Carlo")

        self.tree_er = self._crear_tabla_resultados(tab_er, ["Concepto"])
        self.tree_fc = self._crear_tabla_resultados(tab_fc, ["Concepto"])
        self.tree_bg = self._crear_tabla_resultados(tab_bg, ["Concepto"])

        tk.Label(
            tab_metas, text="PROYECCION DE VENTAS EN DINERO ($)", bg=CARD, fg=TEXT,
            font=("Segoe UI", 9, "bold"), anchor="w", padx=10, pady=4,
        ).pack(fill=tk.X, padx=8, pady=(8, 0))
        self.tree_ventas_usd = self._crear_tabla_resultados(
            tab_metas, ["Periodo", "Precio Unit.", "Anual ($)", "Mensual ($)", "Quincenal ($)", "Semanal ($)", "Diaria ($)"], height=6
        )

        tk.Label(
            tab_metas, text="PROYECCION DE VENTAS EN UNIDADES (VOLUMEN)", bg=CARD, fg=TEXT,
            font=("Segoe UI", 9, "bold"), anchor="w", padx=10, pady=4,
        ).pack(fill=tk.X, padx=8, pady=(6, 0))
        self.tree_ventas_und = self._crear_tabla_resultados(
            tab_metas, ["Periodo", "Anual (Und)", "Mensual (Und)", "Quincenal (Und)", "Semanal (Und)", "Diaria (Und)"], height=6
        )

        self.tree_op = self._crear_tabla_resultados(
            tab_op, ["Periodo", "Demanda (Und)", "Precio Venta Unit.", "Costo Var. Unit.", "Costos Fijos Anual", "Depreciacion"]
        )
        self.tree_horizontal = self._crear_tabla_resultados(tab_horizontal, ["Concepto"])
        self.tree_vertical = self._crear_tabla_resultados(tab_vertical, ["Concepto"])
        self.tree_ratios = self._crear_tabla_resultados(tab_ratios, ["Concepto", "Seccion"])
        self.tree_valoracion = self._crear_tabla_resultados(tab_valoracion, ["Indicador", "Valor", "Nota"])

        self.graficas_frame = tk.Frame(self.tab_graficas, bg=BG)
        self.graficas_frame.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

        self.tree_montecarlo = self._crear_tabla_resultados(
            self.tab_montecarlo, ["Escenario", "Prob.", "VAN media", "P(VAN>0)", "TIR media", "BC media", "Payback"], height=6
        )
        self.mc_chart_frame = tk.Frame(self.tab_montecarlo, bg=BG)
        self.mc_chart_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 6))

        self._tab_trees = {
            "Estado de Resultados": self.tree_er,
            "Flujo de Caja": self.tree_fc,
            "Balance General": self.tree_bg,
            "Metas de Ventas": self.tree_ventas_usd,
            "Supuestos": self.tree_op,
            "Horizontal": self.tree_horizontal,
            "Vertical": self.tree_vertical,
            "Ratios": self.tree_ratios,
            "Valoracion": self.tree_valoracion,
            "Monte Carlo": self.tree_montecarlo,
        }

    def _crear_tarjeta(self, parent: tk.Frame, titulo: str) -> tk.Frame:
        card = tk.LabelFrame(
            parent, text=f"  {titulo}  ", bg=CARD, fg=ACCENT,
            font=("Segoe UI", 9, "bold"), padx=10, pady=8,
            highlightbackground=BORDER, highlightthickness=1, relief=tk.FLAT,
        )
        card.pack(fill=tk.X, padx=(2, 8), pady=5)
        return card

    def _campo_grid(self, parent: tk.Frame, row: int, col: int, label: str, key: str, default: str):
        parent.columnconfigure(col, weight=1)
        box = tk.Frame(parent, bg=CARD)
        box.grid(row=row, column=col, sticky="ew", padx=4, pady=3)
        tk.Label(box, text=label, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        var = tk.StringVar(value=default)
        entry = tk.Entry(
            box, textvariable=var, bg=PANEL, fg=TEXT, insertbackground=TEXT,
            font=("Consolas", 9), relief=tk.FLAT, highlightbackground=BORDER, highlightthickness=1,
        )
        entry.pack(fill=tk.X, ipady=3)
        entry.bind("<Return>", lambda _e: self.calcular())
        self.vars[key] = var

    def _crear_lista_costos(self, parent: tk.Frame, columna_valor: str, on_add, on_edit, on_del):
        top_btns = tk.Frame(parent, bg=CARD)
        top_btns.pack(fill=tk.X, pady=(0, 4))

        for txt, bgc, cmd in [
            ("+ Agregar", ACCENT, on_add),
            ("Editar", CARD_HI, on_edit),
            ("Eliminar", ERR, on_del),
        ]:
            tk.Button(
                top_btns, text=txt, bg=bgc, fg="white", font=("Segoe UI", 8, "bold"),
                relief=tk.FLAT, padx=8, pady=3, cursor="hand2", command=cmd,
            ).pack(side=tk.LEFT, padx=(0, 4))

        lbl_total = tk.Label(top_btns, text="Total: $0", bg=CARD, fg=TEXT, font=("Segoe UI", 9, "bold"))
        lbl_total.pack(side=tk.RIGHT)

        tree = ttk.Treeview(parent, columns=("Concepto", columna_valor), show="headings", height=4)
        tree.heading("Concepto", text="Concepto")
        tree.heading(columna_valor, text=columna_valor)
        tree.column("Concepto", width=260, anchor="w")
        tree.column(columna_valor, width=130, anchor="e")
        tree.pack(fill=tk.X)
        tree.bind("<Double-1>", lambda _e: on_edit())
        return tree, lbl_total

    def _agregar_cv(self):
        dlg = DialogoCosto(self.root, "Agregar Costo Variable Unitario")
        if dlg.resultado:
            self.items_cv.append(dlg.resultado)
            self._refrescar_listas_costos()
            self.calcular()

    def _editar_cv(self):
        sel = self.tree_cv.selection()
        if not sel:
            return
        idx = self.tree_cv.index(sel[0])
        c_act, v_act = self.items_cv[idx]
        dlg = DialogoCosto(self.root, "Editar Costo Variable Unitario", c_act, f"{v_act:g}")
        if dlg.resultado:
            self.items_cv[idx] = dlg.resultado
            self._refrescar_listas_costos()
            self.calcular()

    def _eliminar_cv(self):
        sel = self.tree_cv.selection()
        if not sel:
            return
        self.items_cv.pop(self.tree_cv.index(sel[0]))
        self._refrescar_listas_costos()
        self.calcular()

    def _agregar_cf(self):
        dlg = DialogoCosto(self.root, "Agregar Costo Fijo Anual")
        if dlg.resultado:
            self.items_cf.append(dlg.resultado)
            self._refrescar_listas_costos()
            self.calcular()

    def _editar_cf(self):
        sel = self.tree_cf.selection()
        if not sel:
            return
        idx = self.tree_cf.index(sel[0])
        c_act, v_act = self.items_cf[idx]
        dlg = DialogoCosto(self.root, "Editar Costo Fijo Anual", c_act, f"{v_act:g}")
        if dlg.resultado:
            self.items_cf[idx] = dlg.resultado
            self._refrescar_listas_costos()
            self.calcular()

    def _eliminar_cf(self):
        sel = self.tree_cf.selection()
        if not sel:
            return
        self.items_cf.pop(self.tree_cf.index(sel[0]))
        self._refrescar_listas_costos()
        self.calcular()

    def _refrescar_listas_costos(self):
        for item in self.tree_cv.get_children():
            self.tree_cv.delete(item)
        for concepto, val in self.items_cv:
            self.tree_cv.insert("", tk.END, values=(concepto, f"${val:,.0f}"))
        self.lbl_total_cv.config(text=f"Total Unitario: ${sum(v for _, v in self.items_cv):,.0f}")

        for item in self.tree_cf.get_children():
            self.tree_cf.delete(item)
        for concepto, val in self.items_cf:
            self.tree_cf.insert("", tk.END, values=(concepto, f"${val:,.0f}"))
        self.lbl_total_cf.config(text=f"Total Anual: ${sum(v for _, v in self.items_cf):,.0f}")

    def _crear_tabla_resultados(self, parent: tk.Frame, columnas: List[str], height: int | None = None) -> ttk.Treeview:
        cont = tk.Frame(parent, bg=BG)
        cont.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)

        sb_y = ttk.Scrollbar(cont, orient=tk.VERTICAL)
        sb_x = ttk.Scrollbar(cont, orient=tk.HORIZONTAL)
        kwargs = {"columns": columnas, "show": "headings", "xscrollcommand": sb_x.set, "yscrollcommand": sb_y.set}
        if height is not None:
            kwargs["height"] = height
        tree = ttk.Treeview(cont, **kwargs)
        sb_y.config(command=tree.yview)
        sb_x.config(command=tree.xview)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        for col in columnas:
            tree.heading(col, text=col)
            tree.column(col, width=160 if col in ("Concepto", "Indicador", "Escenario") else 120, minwidth=80, anchor="w" if col == "Concepto" else "e")
        return tree

    def _poblar_tabla_transpuesta(self, tree: ttk.Treeview, filas, claves, fmt, etiquetas=None):
        etiquetas = etiquetas or {}
        periodos = [str(f.get("periodo", "")) for f in filas]
        columnas = ["Concepto"] + periodos + ["Media 5"]
        tree["columns"] = columnas
        for c in columnas:
            tree.heading(c, text=self._tr(c))
            tree.column(c, width=175 if c == "Concepto" else 118, minwidth=85, anchor="w" if c == "Concepto" else "e", stretch=tk.FALSE)
        for item in tree.get_children():
            tree.delete(item)

        def fmt_val(v, k):
            tipo = fmt.get(k, "moneda")
            if tipo == "texto":
                return str(v)
            if tipo == "und":
                return f"{v:,.0f}"
            if tipo == "und_dec":
                return f"{v:,.2f}"
            return f"${v:,.0f}"

        for k in claves:
            valores = [f.get(k, 0) if isinstance(f.get(k, 0), (int, float)) else 0.0 for f in filas]
            media = sum(valores) / len(valores) if valores else None
            celdas = [etiquetas.get(k, k)] + [fmt_val(v, k) for v in valores]
            celdas.append(fmt_val(media, k) if isinstance(media, (int, float)) else "N/D")
            tree.insert("", tk.END, values=celdas)

    def _poblar_tabla(self, tree: ttk.Treeview, filas, claves, fmt):
        for item in tree.get_children():
            tree.delete(item)
        for f in filas:
            vals = []
            for k in claves:
                v = f[k]
                tipo = fmt.get(k, "moneda")
                if tipo == "texto":
                    vals.append(str(v))
                elif tipo == "und":
                    vals.append(f"{v:,.0f}")
                elif tipo == "und_dec":
                    vals.append(f"{v:,.2f}")
                else:
                    vals.append(f"${v:,.0f}")
            tree.insert("", tk.END, values=vals)

    def _leer_float(self, key: str) -> float:
        raw = self.vars[key].get().strip().replace(",", "")
        if not raw:
            raise ValueError(f"El campo '{key}' no puede estar vacio.")
        return float(raw)

    # ---------- Monte Carlo ----------
    def _mc_valores_base(self) -> Dict[str, float]:
        try:
            params = self._leer_params()
            return {
                "demanda_mensual": params.demanda_mensual,
                "costo_variable": sum(v for _, v in params.items_cv),
                "costo_fijo": sum(v for _, v in params.items_cf),
                "margen_pct": params.margen_pct,
            }
        except Exception:
            return {"demanda_mensual": 300.0, "costo_variable": 22000.0, "costo_fijo": 68000000.0, "margen_pct": 45.0}

    def _specs_mc(self):
        etiqueta_actual = self.var_mc_variable.get()
        for etiqueta, specs in MC_OPCIONES:
            if etiqueta == etiqueta_actual:
                return specs
        return MC_OPCIONES[0][1]

    def _rebuild_mc_scenarios(self):
        if not hasattr(self, "mc_scenario_boxes"):
            return
        base = self._mc_valores_base()
        specs = self._specs_mc()
        for box in self.mc_scenario_boxes:
            cont = box["contenedor"]
            for w in cont.winfo_children():
                w.destroy()
            box["fields"] = {}
            box["specs"] = specs
            fila = 0
            for var_key, etiqueta in specs:
                valor = base.get(var_key, 0.0) * box["factores"].get(var_key, 1.0)
                tk.Label(cont, text=etiqueta, bg=CARD, fg=TEXT, font=("Segoe UI", 8, "bold")).grid(
                    row=fila, column=0, columnspan=2, sticky="w", pady=(2, 0)
                )
                fila += 1
                tk.Label(cont, text="Media", bg=CARD, fg=MUTED, font=("Segoe UI", 7)).grid(row=fila, column=0, sticky="w")
                tk.Label(cont, text="Desv.", bg=CARD, fg=MUTED, font=("Segoe UI", 7)).grid(row=fila, column=1, sticky="w")
                fila += 1
                v_media = tk.StringVar(value=f"{valor:,.2f}")
                v_sd = tk.StringVar(value=f"{abs(valor) * 0.10:,.2f}")
                for col_i, tv in enumerate((v_media, v_sd)):
                    tk.Entry(
                        cont, textvariable=tv, width=10, bg=PANEL, fg=TEXT, insertbackground=TEXT,
                        relief="flat", highlightbackground=BORDER, highlightthickness=1, font=("Consolas", 8),
                    ).grid(row=fila, column=col_i, sticky="ew", padx=(0 if col_i == 0 else 2, 0))
                fila += 1
                box["fields"][var_key] = {"media": v_media, "sd": v_sd, "etiqueta": etiqueta}
            cont.columnconfigure(0, weight=1)
            cont.columnconfigure(1, weight=1)
            tk.Label(cont, text="Probabilidad", bg=CARD, fg=MUTED, font=("Segoe UI", 7, "bold")).grid(
                row=fila, column=0, columnspan=2, sticky="w", pady=(5, 0)
            )
            fila += 1
            tk.Entry(
                cont, textvariable=box["prob"], width=10, bg=PANEL, fg=TEXT, insertbackground=TEXT,
                relief="flat", highlightbackground=BORDER, highlightthickness=1, font=("Consolas", 8),
            ).grid(row=fila, column=0, columnspan=2, sticky="ew")
        self._actualizar_suma_prob()

    def _actualizar_suma_prob(self):
        if not hasattr(self, "lbl_mc_prob_total") or not hasattr(self, "mc_scenario_boxes"):
            return
        try:
            total = sum(float(b["prob"].get().strip().replace(",", "") or 0.0) for b in self.mc_scenario_boxes)
        except Exception:
            self.lbl_mc_prob_total.config(text="Suma probabilidades: (dato invalido)", fg=ERR)
            return
        self.lbl_mc_prob_total.config(text=f"Suma probabilidades: {total:.6f}", fg=OK if abs(total - 1.0) < 1e-9 else ERR)

    def _ejecutar_montecarlo(self):
        if self._mc_corriendo:
            return
        try:
            params = self._leer_params()
            iteraciones = int(float(self.var_mc_iteraciones.get().strip().replace(",", "")))
            tasa = self._leer_float("tasa_descuento_pct")

            def read_entry(var, etiqueta):
                raw = var.get().strip().replace(",", "")
                if not raw:
                    raise ValueError(f"Falta el dato: {etiqueta}.")
                return float(raw)

            escenarios = []
            for box in self.mc_scenario_boxes:
                nombre = box["nombre"]
                variables = [
                    {
                        "variable": var_key,
                        "media": read_entry(box["fields"][var_key]["media"], f"media de {etiqueta} ({nombre})"),
                        "sd": read_entry(box["fields"][var_key]["sd"], f"desviacion de {etiqueta} ({nombre})"),
                    }
                    for var_key, etiqueta in box["specs"]
                ]
                escenarios.append({
                    "nombre": nombre,
                    "probabilidad": read_entry(box["prob"], f"probabilidad ({nombre})"),
                    "variables": variables,
                })
            self._actualizar_suma_prob()
        except Exception as exc:
            messagebox.showerror("Monte Carlo", str(exc), parent=self.root)
            return

        self._mc_corriendo = True
        self.btn_mc.configure(state=tk.DISABLED, text="Simulando escenarios...")
        self.lbl_status.config(text=f"Ejecutando Monte Carlo ({iteraciones * len(escenarios):,} iteraciones)...", fg="#38BDF8")

        def worker():
            try:
                resultados = simular_montecarlo_escenarios(
                    params_base=params, iteraciones=iteraciones, tasa_descuento_pct=tasa, escenarios=escenarios
                )
                self._cola_ui.put(lambda: self._mc_completado(params, escenarios, resultados))
            except Exception as exc:
                msg = str(exc)
                self._cola_ui.put(lambda: self._mc_error(msg))

        threading.Thread(target=worker, daemon=True).start()

    def _mc_error(self, msg):
        self._mc_corriendo = False
        self.btn_mc.configure(state=tk.NORMAL, text="Correr Monte Carlo (3 escenarios)")
        self.lbl_status.config(text="Error en Monte Carlo.", fg=ERR)
        messagebox.showerror("Monte Carlo", msg, parent=self.root)

    def _mc_completado(self, params, escenarios, resultados):
        self._mc_corriendo = False
        self.btn_mc.configure(state=tk.NORMAL, text="Correr Monte Carlo (3 escenarios)")
        self._ultimo_mc = resultados

        cols = [
            "Escenario", "Prob.", "Precio Año 1", "Datos usados",
            "VAN media", "VAN SD", "VAN P50", "P(VAN > 0)", "TIR media", "BC media", "Payback",
        ]
        tree = self.tree_montecarlo
        tree["columns"] = cols
        for c in cols:
            tree.heading(c, text=c)
            ancho = {"Escenario": 135, "Datos usados": 270}.get(c, 108)
            tree.column(c, width=ancho, anchor="w" if c in ("Escenario", "Datos usados") else "e")
        for item in tree.get_children():
            tree.delete(item)

        def money(v):
            if not _num(v):
                return "N/D"
            return f"-${abs(v):,.0f}" if v < 0 else f"${v:,.0f}"

        def pct(v):
            return f"{v:.2%}" if _num(v) else "N/D"

        def precio_escenario(esc):
            p_esc = params
            for var in esc["variables"]:
                p_esc = _aplicar_variable_mc(p_esc, var["variable"], var["media"])
            try:
                return calcular_presupuesto_5_anios(p_esc)["resumen_base"].get("precio_base")
            except Exception:
                return None

        for r, esc in zip(resultados, escenarios):
            precio = precio_escenario(esc)
            tree.insert("", tk.END, values=[
                r.get("scenario"),
                f"{float(r.get('probabilidad') or 0):.2f}",
                money(precio) if _num(precio) else "N/D",
                r.get("detalle_inputs") or "",
                money(r.get("VAN_media")),
                money(r.get("VAN_sd")),
                money(r.get("VAN_p50")),
                pct(r.get("VAN_prob_pos")),
                pct(r.get("TIR_media")),
                f"{r.get('BC_media'):,.2f}x" if _num(r.get("BC_media")) else "N/D",
                f"{r.get('PAYBACK_media'):,.2f} a" if _num(r.get("PAYBACK_media")) else "N/D",
            ])

        van_esp = sum(float(r.get("probabilidad") or 0) * float(r["VAN_media"]) for r in resultados if _num(r.get("VAN_media")))
        prob_esp = sum(float(r.get("probabilidad") or 0) * float(r["VAN_prob_pos"]) for r in resultados if _num(r.get("VAN_prob_pos")))
        bc_esp = sum(float(r.get("probabilidad") or 0) * float(r["BC_media"]) for r in resultados if _num(r.get("BC_media")))
        tree.insert("", tk.END, values=[
            "Esperado (ponderado)", "1.00", "", "", money(van_esp), "", "",
            pct(prob_esp), "", f"{bc_esp:,.2f}x" if _num(bc_esp) else "N/D", "",
        ])

        self._graficar_montecarlo(resultados)
        self.lbl_status.config(
            text=f"Monte Carlo listo | VAN esperado: {money(van_esp)} | P(VAN > 0): {pct(prob_esp)}",
            fg=OK,
        )
        self.notebook.select(self.tab_montecarlo)

    def _graficar_montecarlo(self, resultados):
        if Figure is None or FigureCanvasTkAgg is None:
            return
        if self._mc_canvas is not None:
            try:
                self._mc_canvas.get_tk_widget().destroy()
            except Exception:
                pass
            self._mc_canvas = None

        fig = Figure(figsize=(8.5, 3.3), dpi=95, facecolor=BG)
        ax = fig.add_subplot(111)
        ax.set_facecolor(PANEL)
        for spine in ax.spines.values():
            spine.set_color(BORDER)

        colores = {"Optimista": OK, "Conservador": "#38BDF8", "Pesimista": ERR}
        for r in resultados:
            samples = [x / 1e6 for x in (r.get("VAN_samples") or [])]
            if not samples:
                continue
            nom = r.get("scenario", "")
            ax.hist(samples, bins=28, alpha=0.45, density=True, color=colores.get(nom, ACCENT), label=f"{nom} (p={r.get('probabilidad'):.0%})")

        ax.axvline(0.0, color=WARN, linestyle="--", linewidth=1.3, label="VAN = $0")
        ax.set_title("Distribucion del VAN por escenario (en millones $)", color=TEXT, fontsize=10, fontweight="bold")
        ax.set_xlabel("VAN (Millones $)", color=MUTED, fontsize=8)
        ax.tick_params(colors=MUTED, labelsize=8)
        ax.grid(True, color=BORDER, alpha=0.4)
        leg = ax.legend(fontsize=8, facecolor=CARD, edgecolor=BORDER)
        for txt in leg.get_texts():
            txt.set_color(TEXT)
        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=self.mc_chart_frame)
        canvas.draw()
        canvas.get_tk_widget().configure(bg=BG, highlightthickness=0)
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        self._mc_canvas = canvas

    def _procesar_cola_ui(self):
        while True:
            try:
                fn = self._cola_ui.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except tk.TclError:
                return
        self.root.after(120, self._procesar_cola_ui)

    # ---------- Analisis + Graficas ----------
    def _render_analisis(self, params: ParametrosPresupuesto5Anios, res: Dict[str, object], tasa_descuento_pct: float):
        er = res["estado_resultados"]
        bg = res["balance_general"]
        fc = res["flujo_caja"]
        base = res["resumen_base"]
        n = len(er)
        dias_anio = float(params.dias_anio_comercial or 360)

        def avg(xs):
            xs = [x for x in xs if _num(x)]
            return sum(xs) / len(xs) if xs else None

        def pct(x):
            return f"{x:.2%}" if _num(x) else "N/D"

        def money(x):
            return f"${x:,.2f}" if _num(x) else "N/D"

        def number(x, d=2):
            return f"{x:,.{d}f}" if _num(x) else "N/D"

        def sb(label, i):
            vals = [b.get(label) for b in bg]
            if i > 0 and _num(vals[i]) and _num(vals[i - 1]):
                return (vals[i] + vals[i - 1]) / 2.0
            return None

        periodos = [str(f.get("periodo", "")) for f in er]
        cols = ["Concepto"] + periodos + ["Media 5"]

        # ---------- HORIZONTAL ----------
        horizontal_rows = []
        for origen, fuente, metricas in [
            ("ER", er, ["ingresos", "costo_variable", "margen_contribucion", "costos_fijos", "ebitda", "utilidad_operativa", "utilidad_neta"]),
            ("FC", fc, ["entradas", "salidas", "flujo_neto", "saldo_final"]),
            ("BG", bg, ["caja", "cxc", "af_neto", "total_activos", "cxp", "total_patrimonio"]),
        ]:
            for k in metricas:
                vals = [f.get(k) for f in fuente]
                row = {"periodo": f"{origen} · {k}"}
                for i in range(n):
                    cur = vals[i] if i < len(vals) else None
                    prev = vals[i - 1] if i > 0 and i - 1 < len(vals) else None
                    row[f"__p{i}"] = (cur / prev - 1) if i > 0 and _num(cur) and _num(prev) and prev != 0 else None
                horizontal_rows.append(row)

        tree = self.tree_horizontal
        tree["columns"] = cols
        for c in cols:
            tree.heading(c, text=self._tr(c))
            tree.column(c, width=175 if c == "Concepto" else 110, anchor="w" if c == "Concepto" else "e")
        for item in tree.get_children():
            tree.delete(item)
        for row in horizontal_rows:
            vals_i = [row.get(f"__p{i}") for i in range(n)]
            media = avg(vals_i[1:] if n > 1 else vals_i)
            tree.insert("", tk.END, values=[row["periodo"]] + [pct(v) for v in vals_i] + [pct(media)])

        # ---------- VERTICAL ----------
        tree = self.tree_vertical
        tree["columns"] = cols
        for c in cols:
            tree.heading(c, text=self._tr(c))
            tree.column(c, width=175 if c == "Concepto" else 110, anchor="w" if c == "Concepto" else "e")
        for item in tree.get_children():
            tree.delete(item)

        for base_name, fuente, labels in [
            ("Activo total", bg, ["caja", "cxc", "af_neto", "total_activos", "cxp", "total_patrimonio"]),
            ("Ingresos operativos", er, ["costo_variable", "margen_contribucion", "costos_fijos", "ebitda", "utilidad_operativa", "impuestos", "utilidad_neta"]),
        ]:
            base_serie = [f.get("total_activos" if base_name == "Activo total" else "ingresos") for f in fuente]
            for k in labels:
                vals = [f.get(k) for f in fuente]
                pcts = [_safe_div_global(vals[i], base_serie[i]) for i in range(n)]
                tree.insert("", tk.END, values=[f"{base_name} · {k}"] + [pct(v) for v in pcts] + [pct(avg(pcts))])

        # ---------- RATIOS (usa dias_anio_comercial reales) ----------
        ratio_names = []
        ratio_sections = {}
        ratio_units = {}
        ratio_cells = {}

        for i, periodo in enumerate(periodos):
            assets = bg[i].get("total_activos")
            equity = bg[i].get("total_patrimonio")
            total_liab = (bg[i].get("pasivo_mas_pat") - equity) if _num(bg[i].get("pasivo_mas_pat")) and _num(equity) else None
            current_assets = (bg[i].get("caja") + bg[i].get("cxc")) if _num(bg[i].get("caja")) and _num(bg[i].get("cxc")) else None
            revenue = er[i].get("ingresos")
            op_income = er[i].get("utilidad_operativa")
            ebitda = er[i].get("ebitda")
            net_income = er[i].get("utilidad_neta")

            avg_assets = sb("total_activos", i)
            avg_equity = sb("total_patrimonio", i)
            avg_receivables = sb("cxc", i)
            avg_payables = sb("cxp", i)
            invested = (equity + total_liab) if _num(equity) and _num(total_liab) else None
            rot_cxc = _safe_div_global(revenue, avg_receivables)
            rot_cxp = _safe_div_global(er[i].get("costo_variable"), avg_payables)

            secciones = [
                ("Liquidez", [
                    ("Liquidez corriente", _safe_div_global(current_assets, total_liab), "x"),
                    ("Razon efectiva (caja / CxP)", _safe_div_global(bg[i].get("caja"), total_liab), "x"),
                    ("Capital de trabajo (caja + CxC - CxP)", (current_assets - total_liab) if _num(current_assets) and _num(total_liab) else None, "$"),
                ]),
                ("Solvencia", [
                    ("Solvencia (activos / pasivos)", _safe_div_global(assets, total_liab), "x"),
                    ("Endeudamiento (pasivos / activos)", _safe_div_global(total_liab, assets), "%"),
                    ("D/E (deuda / patrimonio)", _safe_div_global(total_liab, equity), "x"),
                    ("Multiplicador de capital", _safe_div_global(assets, equity), "x"),
                ]),
                ("Actividad", [
                    ("Rotacion de activos", _safe_div_global(revenue, avg_assets), "x"),
                    ("Rotacion de CxC", rot_cxc, "x"),
                    (f"Dias de CxC (base {int(dias_anio)})", _safe_div_global(dias_anio, rot_cxc), "dias"),
                    ("Rotacion CxP", rot_cxp, "x"),
                    (f"Dias CxP (base {int(dias_anio)})", _safe_div_global(dias_anio, rot_cxp), "dias"),
                ]),
                ("Rentabilidad", [
                    ("Margen de contribucion", _safe_div_global(er[i].get("margen_contribucion"), revenue), "%"),
                    ("Margen EBITDA", _safe_div_global(ebitda, revenue), "%"),
                    ("Margen operativo", _safe_div_global(op_income, revenue), "%"),
                    ("Margen neto", _safe_div_global(net_income, revenue), "%"),
                    ("ROA", _safe_div_global(net_income, avg_assets), "%"),
                    ("ROE", _safe_div_global(net_income, avg_equity), "%"),
                    ("ROI", _safe_div_global(op_income, invested), "%"),
                ]),
            ]
            for seccion, items in secciones:
                for label, valor, unit in items:
                    if label not in ratio_cells:
                        ratio_names.append(label)
                        ratio_sections[label] = seccion
                        ratio_units[label] = unit
                        ratio_cells[label] = {}
                    ratio_cells[label][periodo] = valor

        tree = self.tree_ratios
        cols_ratio = ["Concepto", "Seccion"] + periodos + ["Media"]
        tree["columns"] = cols_ratio
        for c in cols_ratio:
            tree.heading(c, text=self._tr(c))
            tree.column(c, width=185 if c in ("Concepto", "Seccion") else 110, anchor="w" if c in ("Concepto", "Seccion") else "e")
        for item in tree.get_children():
            tree.delete(item)

        for label in ratio_names:
            por_periodo = [ratio_cells[label].get(per) for per in periodos]
            media = avg(por_periodo)
            unit = ratio_units[label]

            def fmt_ratio(v, u=unit):
                if not _num(v):
                    return "N/D"
                if u == "%":
                    return pct(v)
                if u == "$":
                    return money(v)
                if u == "dias":
                    return number(v, 1)
                return number(v) + "x"

            tree.insert("", tk.END, values=[label, ratio_sections[label]] + [fmt_ratio(v) for v in por_periodo] + [fmt_ratio(media)])

        # ---------- VALORACION + PUNTO DE EQUILIBRIO ----------
        val = valoracion_proyecto(params, tasa_descuento_pct)
        pe_ebitda_u = base.get("pe_ebitda_und")
        pe_ebitda_m = base.get("pe_ebitda_usd")
        pe_ebit_u = base.get("pe_ebit_und")
        pe_ebit_m = base.get("pe_ebit_usd")

        valoracion_rows = [
            ("VAN (flujos puros 5 años)", money(val["VAN"]), f"Tasa {tasa_descuento_pct:.2f}%. Flujo 0 = -inversion inicial."),
            ("TIR (flujos puros 5 años)", pct(val["TIR"]), "Requiere cambio de signo."),
            ("VAN (con liquidacion Año 5)", money(val["VAN_LIQ"]), f"Recupera CT + CxC - CxP + residual (+${val['RECUP_LIQ']:,.0f})."),
            ("TIR (con liquidacion Año 5)", pct(val["TIR_LIQ"]), "Retorno total incluyendo liquidacion final."),
            ("Relacion B/C", number(val["BC"]) + "x" if _num(val["BC"]) else "N/D", "VP beneficios / VP costos."),
            ("Payback simple", (number(val["PAYBACK"], 2) + " años") if _num(val["PAYBACK"]) else "N/D", "Recuperacion acumulada sin descontar."),
            ("Punto de equilibrio EBITDA (Año 1)", f"{pe_ebitda_u:,.0f} und / {money(pe_ebitda_m)}" if _num(pe_ebitda_u) else "N/D", "Unidades anuales para cubrir costos fijos."),
            ("Punto de equilibrio Operativo (Año 1)", f"{pe_ebit_u:,.0f} und / {money(pe_ebit_m)}" if _num(pe_ebit_u) else "N/D", "Unidades anuales para cubrir fijos + depreciacion."),
        ]
        tree = self.tree_valoracion
        tree["columns"] = ["Indicador", "Valor", "Nota"]
        for c in tree["columns"]:
            tree.heading(c, text=self._tr(c))
            tree.column(c, width=210 if c == "Indicador" else (190 if c == "Valor" else 340), anchor="w" if c != "Valor" else "e")
        for item in tree.get_children():
            tree.delete(item)
        for a, b, c in valoracion_rows:
            tree.insert("", tk.END, values=[a, b, c])

        self._render_graficas(params, res)

    def _render_graficas(self, params: ParametrosPresupuesto5Anios, res: Dict[str, object]):
        if Figure is None or FigureCanvasTkAgg is None:
            return
        if self._charts_canvas is not None:
            try:
                self._charts_canvas.get_tk_widget().destroy()
            except Exception:
                pass
            self._charts_canvas = None

        er = res["estado_resultados"]
        fc = res["flujo_caja"]
        bg = res["balance_general"]
        base = res["resumen_base"]
        periodos = [f["periodo"] for f in er]

        fig = Figure(figsize=(9.5, 6.2), dpi=95, facecolor=BG)
        axes = fig.subplots(2, 2).ravel()
        for ax in axes:
            ax.set_facecolor(PANEL)
            for spine in ax.spines.values():
                spine.set_color(BORDER)
            ax.tick_params(colors=MUTED, labelsize=8)
            ax.grid(True, color=BORDER, alpha=0.4)

        # 1. Ingresos, Costos totales y Utilidad Neta (Millones $)
        ax = axes[0]
        ing = [f["ingresos"] / 1e6 for f in er]
        cto = [(f["costo_variable"] + f["costos_fijos"]) / 1e6 for f in er]
        uti = [f["utilidad_neta"] / 1e6 for f in er]
        ax.plot(periodos, ing, marker="o", lw=2, color="#38BDF8", label="Ingresos")
        ax.plot(periodos, cto, marker="o", lw=2, color=WARN, label="Costos tot.")
        ax.plot(periodos, uti, marker="o", lw=2, color=OK, label="Util. neta")
        ax.set_title(self._tr("Resultados 5 años (Millones $)"), color=TEXT, fontsize=9, fontweight="bold")
        leg = ax.legend(fontsize=7, facecolor=CARD, edgecolor=BORDER)
        for t in leg.get_texts():
            t.set_color(TEXT)

        # 2. EBITDA y Saldo Final Caja
        ax = axes[1]
        ebitda = [f["ebitda"] / 1e6 for f in er]
        caja = [f["saldo_final"] / 1e6 for f in fc]
        x = list(range(len(periodos)))
        ax.bar([i - 0.18 for i in x], ebitda, width=0.35, color=ACCENT, label="EBITDA")
        ax.bar([i + 0.18 for i in x], caja, width=0.35, color=OK, label="Caja final")
        ax.set_xticks(x)
        ax.set_xticklabels(periodos)
        ax.set_title(self._tr("EBITDA vs Caja Final (Millones $)"), color=TEXT, fontsize=9, fontweight="bold")
        leg = ax.legend(fontsize=7, facecolor=CARD, edgecolor=BORDER)
        for t in leg.get_texts():
            t.set_color(TEXT)

        # 3. Balance General (Activos vs Patrimonio + Pasivos)
        ax = axes[2]
        act = [b["total_activos"] / 1e6 for b in bg]
        pat = [b["total_patrimonio"] / 1e6 for b in bg]
        pas = [b["cxp"] / 1e6 for b in bg]
        ax.bar([i - 0.18 for i in x], act, width=0.35, color="#38BDF8", label="Activos")
        ax.bar([i + 0.18 for i in x], pat, width=0.35, color="#A78BFA", label="Patrimonio")
        ax.bar([i + 0.18 for i in x], pas, width=0.35, bottom=pat, color=ERR, label="Pasivos")
        ax.set_xticks(x)
        ax.set_xticklabels(periodos)
        ax.set_title(self._tr("Balance General (Millones $)"), color=TEXT, fontsize=9, fontweight="bold")
        leg = ax.legend(fontsize=7, facecolor=CARD, edgecolor=BORDER)
        for t in leg.get_texts():
            t.set_color(TEXT)

        # 4. Punto de Equilibrio Año 1
        ax = axes[3]
        dem_a1 = params.demanda_mensual * 12.0
        pe_u = base.get("pe_ebit_und") or dem_a1
        max_u = max(dem_a1 * 1.4, pe_u * 1.4, 10.0)
        xs = [0.0, max_u]
        p_u = base["precio_base"]
        cv_u = base["cv_unit_base"]
        cf_tot = base["cf_anual_base"] + base["dep_anual_base"]
        ax.plot(xs, [0.0, (max_u * p_u) / 1e6], lw=2, color=OK, label="Ingresos")
        ax.plot(xs, [cf_tot / 1e6, (cf_tot + max_u * cv_u) / 1e6], lw=2, color=ERR, label="Costo total")
        if base.get("pe_ebit_und") is not None:
            ax.scatter([pe_u], [(pe_u * p_u) / 1e6], color=WARN, zorder=5, s=40, label=f"P.E. ({pe_u:,.0f} und)")
        ax.axvline(dem_a1, color="#38BDF8", linestyle=":", lw=1.2, label=f"Demanda ({dem_a1:,.0f})")
        ax.set_title(self._tr("Punto de Equilibrio Año 1 (Millones $)"), color=TEXT, fontsize=9, fontweight="bold")
        leg = ax.legend(fontsize=7, facecolor=CARD, edgecolor=BORDER)
        for t in leg.get_texts():
            t.set_color(TEXT)

        fig.tight_layout(pad=1.3)
        canvas = FigureCanvasTkAgg(fig, master=self.graficas_frame)
        canvas.draw()
        canvas.get_tk_widget().configure(bg=BG, highlightthickness=0)
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        self._charts_canvas = canvas

    # ---------- Lectura / Guardado / Exportacion ----------
    def _leer_params(self) -> ParametrosPresupuesto5Anios:
        return ParametrosPresupuesto5Anios(
            demanda_mensual=self._leer_float("demanda_mensual"),
            margen_pct=self._leer_float("margen_pct"),
            modo_margen=self.var_modo_margen.get(),
            items_cv=list(self.items_cv),
            items_cf=list(self.items_cf),
            crec_demanda_pct=self._leer_float("crec_demanda_pct"),
            crec_precio_pct=self._leer_float("crec_precio_pct"),
            crec_cv_pct=self._leer_float("crec_cv_pct"),
            crec_cf_pct=self._leer_float("crec_cf_pct"),
            capital_trabajo_inicial=self._leer_float("capital_trabajo_inicial"),
            inversion_activos_fijos=self._leer_float("inversion_activos_fijos"),
            vida_util_anios=int(self._leer_float("vida_util_anios")),
            valor_residual=self._leer_float("valor_residual"),
            tasa_impuesto_pct=self._leer_float("tasa_impuesto_pct"),
            dias_anio_comercial=int(self._leer_float("dias_anio_comercial")),
            pct_venta_contado=self._leer_float("pct_venta_contado"),
            pct_compra_contado=self._leer_float("pct_compra_contado"),
            tasa_descuento_pct=self._leer_float("tasa_descuento_pct"),
        )

    def _leer_presupuestos_guardados(self) -> List[Dict[str, object]]:
        try:
            if not RUTA_PRESUPUESTOS_GUARDADOS.exists():
                return []
            data = json.loads(RUTA_PRESUPUESTOS_GUARDADOS.read_text(encoding="utf-8"))
            return data if isinstance(data, list) else []
        except Exception:
            return []

    def _escribir_presupuestos_guardados(self, registros: List[Dict[str, object]]):
        RUTA_PRESUPUESTOS_GUARDADOS.write_text(json.dumps(registros, ensure_ascii=False, indent=2), encoding="utf-8")

    def _refrescar_presupuestos_guardados(self):
        nombres = [str(r.get("nombre", "")) for r in self._leer_presupuestos_guardados() if r.get("nombre")]
        self.combo_presupuestos_guardados["values"] = sorted(nombres)
        if self.var_presupuesto_guardado.get() not in nombres:
            self.var_presupuesto_guardado.set("")

    def _aplicar_params(self, params: ParametrosPresupuesto5Anios):
        campos = [
            "demanda_mensual", "margen_pct", "crec_demanda_pct", "crec_precio_pct",
            "crec_cv_pct", "crec_cf_pct", "capital_trabajo_inicial", "inversion_activos_fijos",
            "valor_residual", "tasa_impuesto_pct", "vida_util_anios", "dias_anio_comercial",
            "pct_venta_contado", "pct_compra_contado", "tasa_descuento_pct",
        ]
        for key in campos:
            self.vars[key].set(f"{getattr(params, key):g}")
        self.var_modo_margen.set(params.modo_margen)
        self.items_cv = [(str(c), float(v)) for c, v in params.items_cv]
        self.items_cf = [(str(c), float(v)) for c, v in params.items_cf]
        self._refrescar_listas_costos()

    def _leer_config_mc(self) -> Dict[str, object]:
        escenarios = []
        if hasattr(self, "mc_scenario_boxes"):
            for box in self.mc_scenario_boxes:
                campos = {
                    var_key: {"media": datos["media"].get(), "sd": datos["sd"].get()}
                    for var_key, datos in box["fields"].items()
                }
                escenarios.append({"nombre": box["nombre"], "prob": box["prob"].get(), "campos": campos})
        columnas = [str(c) for c in self.tree_montecarlo["columns"]] if hasattr(self, "tree_montecarlo") else []
        resultados = [
            [str(v) for v in self.tree_montecarlo.item(item, "values")]
            for item in self.tree_montecarlo.get_children()
        ] if hasattr(self, "tree_montecarlo") else []
        return {
            "opcion": self.var_mc_variable.get(),
            "iteraciones": self.var_mc_iteraciones.get(),
            "escenarios": escenarios,
            "columnas": columnas,
            "resultados": resultados,
        }

    def _aplicar_config_mc(self, cfg):
        if not isinstance(cfg, dict):
            return
        if cfg.get("opcion"):
            self.var_mc_variable.set(str(cfg["opcion"]))
            self._rebuild_mc_scenarios()
        if cfg.get("iteraciones") not in (None, ""):
            self.var_mc_iteraciones.set(str(cfg["iteraciones"]))
        for box, guardado in zip(self.mc_scenario_boxes, cfg.get("escenarios") or []):
            if guardado.get("prob") not in (None, ""):
                box["prob"].set(str(guardado["prob"]))
            for var_key, datos in (guardado.get("campos") or {}).items():
                campos = box["fields"].get(var_key)
                if campos:
                    if datos.get("media") not in (None, ""):
                        campos["media"].set(str(datos["media"]))
                    if datos.get("sd") not in (None, ""):
                        campos["sd"].set(str(datos["sd"]))
        self._actualizar_suma_prob()

        columnas = [str(c) for c in (cfg.get("columnas") or [])]
        resultados = cfg.get("resultados") or []
        if columnas:
            tree = self.tree_montecarlo
            tree["columns"] = columnas
            for c in columnas:
                tree.heading(c, text=c)
                tree.column(c, width=140 if c == "Escenario" else 112, anchor="w" if c in ("Escenario", "Datos usados") else "e")
            for item in tree.get_children():
                tree.delete(item)
            for fila in resultados:
                tree.insert("", tk.END, values=fila)

    def _guardar_presupuesto_actual(self):
        try:
            params = self._leer_params()
            res = calcular_presupuesto_5_anios(params)
        except Exception as exc:
            messagebox.showerror("No se puede guardar", str(exc), parent=self.root)
            return

        nombre = simpledialog.askstring("Guardar presupuesto", "Nombre del proyecto:", parent=self.root)
        if not nombre or not nombre.strip():
            return
        nombre = nombre.strip()

        registros = [r for r in self._leer_presupuestos_guardados() if str(r.get("nombre", "")).lower() != nombre.lower()]
        registros.append({
            "nombre": nombre,
            "actualizado": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "params": asdict(params),
            "resultado": res,
            "montecarlo": self._leer_config_mc(),
        })
        self._escribir_presupuestos_guardados(registros)
        self._refrescar_presupuestos_guardados()
        self.var_presupuesto_guardado.set(nombre)
        self.lbl_status.config(text=f"Presupuesto guardado: {nombre}", fg=OK)

    def _cargar_presupuesto_guardado(self):
        nombre = self.var_presupuesto_guardado.get().strip()
        if not nombre:
            messagebox.showinfo("Cargar presupuesto", "Selecciona un presupuesto guardado.", parent=self.root)
            return
        for registro in self._leer_presupuestos_guardados():
            if str(registro.get("nombre", "")) == nombre:
                raw = dict(registro.get("params", {}))
                raw["items_cv"] = [tuple(x) for x in raw.get("items_cv", [])]
                raw["items_cf"] = [tuple(x) for x in raw.get("items_cf", [])]
                params = ParametrosPresupuesto5Anios(**raw)
                self._aplicar_params(params)
                self._aplicar_config_mc(registro.get("montecarlo"))
                self.calcular()
                self.lbl_status.config(text=f"Presupuesto cargado: {nombre}", fg=OK)
                return
        messagebox.showwarning("Cargar presupuesto", f"No encontre: {nombre}", parent=self.root)

    def _eliminar_presupuesto_guardado(self):
        nombre = self.var_presupuesto_guardado.get().strip()
        if not nombre or not messagebox.askyesno("Eliminar presupuesto", f"¿Eliminar '{nombre}'?", parent=self.root):
            return
        registros = [r for r in self._leer_presupuestos_guardados() if str(r.get("nombre", "")) != nombre]
        self._escribir_presupuestos_guardados(registros)
        self.var_presupuesto_guardado.set("")
        self._refrescar_presupuestos_guardados()
        self.lbl_status.config(text=f"Presupuesto eliminado: {nombre}", fg=ERR)

    def _copiar_tabla_activa(self):
        tab_idx = self.notebook.index(self.notebook.select())
        tab_txt = self.notebook.tab(self.notebook.select(), "text")
        idx_map = {
            0: self.tree_er, 1: self.tree_fc, 2: self.tree_bg, 3: self.tree_ventas_usd,
            4: self.tree_op, 5: self.tree_horizontal, 6: self.tree_vertical,
            7: self.tree_ratios, 8: self.tree_valoracion, 10: self.tree_montecarlo,
        }
        tree = idx_map.get(tab_idx) or self._tab_trees.get(tab_txt)
        if tree is None:
            messagebox.showinfo("Copiar", "Esta pestaña es grafica; selecciona una tabla para copiar.")
            return
        cols = list(tree["columns"])
        lines = ["\t".join(cols)]
        for item in tree.get_children():
            lines.append("\t".join(str(v) for v in tree.item(item, "values")))
        self.root.clipboard_clear()
        self.root.clipboard_append("\n".join(lines))
        self.lbl_status.config(text=f"Tabla '{tab_txt}' copiada al portapapeles.", fg=OK)

    def _exportar_excel(self):
        if Workbook is None:
            messagebox.showerror("Dependencia", "Instala openpyxl: pip install openpyxl")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Presupuesto_Maestro_{datetime.now():%Y%m%d_%H%M}.xlsx",
        )
        if not path:
            return

        wb = Workbook()
        primera = True

        def volcar_tree(nombre_hoja, tree):
            nonlocal primera
            ws = wb.active if primera else wb.create_sheet(nombre_hoja[:31])
            if primera:
                ws.title = nombre_hoja[:31]
                primera = False
            cols = list(tree["columns"])
            ws.append(cols)
            for item in tree.get_children():
                ws.append(list(tree.item(item, "values")))
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1E3A5F")
                cell.alignment = Alignment(horizontal="center")
            ws.freeze_panes = "B2"
            for col in ws.columns:
                w = min(max(max(len(str(c.value or "")) for c in col) + 2, 12), 40)
                ws.column_dimensions[col[0].column_letter].width = w

        for nombre, tree in [
            ("Estado Resultados", self.tree_er),
            ("Flujo Caja", self.tree_fc),
            ("Balance General", self.tree_bg),
            ("Ventas Dinero", self.tree_ventas_usd),
            ("Ventas Unidades", self.tree_ventas_und),
            ("Supuestos", self.tree_op),
            ("Horizontal", self.tree_horizontal),
            ("Vertical", self.tree_vertical),
            ("Ratios", self.tree_ratios),
            ("Valoracion", self.tree_valoracion),
        ]:
            volcar_tree(nombre, tree)

        if self.tree_montecarlo.get_children():
            volcar_tree("Monte Carlo", self.tree_montecarlo)

        wb.save(path)
        self.lbl_status.config(text=f"Excel exportado: {path}", fg=OK)
        messagebox.showinfo("Exportacion", f"Presupuesto exportado correctamente:\n{path}")

    def calcular(self):
        try:
            params = self._leer_params()
            res = calcular_presupuesto_5_anios(params)
            self._ultimo_params = params
            self._ultimo_res = res

            self._render_analisis(params, res, self._leer_float("tasa_descuento_pct"))
            base = res["resumen_base"]
            pe_txt = f" | P.E. Op.: {base['pe_ebit_und']:,.0f} und/año" if _num(base.get("pe_ebit_und")) else ""

            self.lbl_precio_calc.config(
                text=f"Precio Año 1: ${base['precio_base']:,.0f}  (CV Unit: ${base['cv_unit_base']:,.0f}){pe_txt}"
            )
            self.lbl_dep_calc.config(text=f"Depreciacion lineal anual: ${base['dep_anual_base']:,.0f} / año")

            self._poblar_tabla_transpuesta(
                self.tree_er,
                res["estado_resultados"],
                ["ingresos", "costo_variable", "margen_contribucion", "costos_fijos", "ebitda", "depreciacion", "utilidad_operativa", "impuestos", "utilidad_neta"],
                {"periodo": "texto"},
            )
            self._poblar_tabla_transpuesta(
                self.tree_fc,
                res["flujo_caja"],
                ["saldo_inicial", "entradas", "salidas", "flujo_neto", "saldo_final"],
                {"periodo": "texto"},
            )
            self._poblar_tabla_transpuesta(
                self.tree_bg,
                res["balance_general"],
                ["caja", "cxc", "af_neto", "total_activos", "cxp", "capital_social", "util_retenidas", "total_patrimonio", "pasivo_mas_pat", "diferencia"],
                {"periodo": "texto"},
            )
            self._poblar_tabla(
                self.tree_ventas_usd,
                res["metas_ventas"],
                ["periodo", "precio", "vta_anual_usd", "vta_mensual_usd", "vta_quincenal_usd", "vta_semanal_usd", "vta_diaria_usd"],
                {"periodo": "texto"},
            )
            self._poblar_tabla(
                self.tree_ventas_und,
                res["metas_ventas"],
                ["periodo", "und_anual", "und_mensual", "und_quincenal", "und_semanal", "und_diaria"],
                {"periodo": "texto", "und_anual": "und", "und_mensual": "und_dec", "und_quincenal": "und_dec", "und_semanal": "und_dec", "und_diaria": "und_dec"},
            )
            self._poblar_tabla(
                self.tree_op,
                res["proyeccion_operativa"],
                ["periodo", "demanda", "precio", "cv_unit", "cf_total", "dep"],
                {"periodo": "texto", "demanda": "und"},
            )

            max_dif = max(abs(b["diferencia"]) for b in res["balance_general"])
            if max_dif < 1e-6:
                self.lbl_status.config(
                    text=self._tr("Proyeccion 5 años actualizada | Balance General cuadrado en los 5 años (Dif. = $0)."),
                    fg=OK,
                )
            else:
                self.lbl_status.config(text=f"Advertencia: diferencia de cuadre (${max_dif:,.2f}).", fg=ERR)
        except Exception as exc:
            messagebox.showerror("Revisar datos de entrada", str(exc))


if __name__ == "__main__":
    root = tk.Tk()
    app = AppPresupuestoMaestro5Anios(root)
    root.mainloop()
