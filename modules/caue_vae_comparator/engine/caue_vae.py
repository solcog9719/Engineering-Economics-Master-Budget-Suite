# -*- coding: utf-8 -*-
"""
Motor matematico de Ingenieria Economica:
- Comparacion de alternativas con distinta vida util (CAUE y VAE)
- Flujos multi-frecuencia (Anual, Semestral, Cuatrimestral, Trimestral, Bimestral, Mensual, Quincenal, Semanal, Otro, Puntual)
- Gradientes aritmeticos y geometricos (migrado y corregido desde FLUJOS_CAJA.xlsm -> COMPARACION_MAQUINAS)
- Analisis de sensibilidad dinamico para barras de desplazamiento (sliders), puntos de cruce (Fisher/indiferencia) y Cadena de Reemplazo (MCM).
"""

from __future__ import annotations

from copy import deepcopy
import math
from typing import Any

FREQUENCY_DAYS: dict[str, int] = {
    "Anual": 360,
    "Semestral": 180,
    "Cuatrimestral": 120,
    "Trimestral": 90,
    "Bimestral": 60,
    "Mensual": 30,
    "Quincenal": 15,
    "Semanal": 7,
}

FREQUENCY_OPTIONS: list[str] = list(FREQUENCY_DAYS.keys()) + ["Otro (días)", "Puntual (Año)"]

EQUIV_DIVISORS: list[tuple[str, int]] = [
    ("Anual", 1),
    ("Semestral", 2),
    ("Cuatrimestral", 3),
    ("Trimestral", 4),
    ("Bimestral", 6),
    ("Mensual", 12),
    ("Quincenal", 24),
    ("Semanal", 52),
]

FLOW_TYPES: list[str] = ["Costo Operativo", "Reinversión", "Ingreso"]
GRADIENT_TYPES: list[str] = ["Ninguno", "Aritmético ($)", "Geométrico (%)"]


def frequency_to_days(unidad: str, custom_days: float = 30.0) -> float:
    u = str(unidad or "Mensual").strip()
    if u in FREQUENCY_DAYS:
        return float(FREQUENCY_DAYS[u])
    return max(1.0, float(custom_days or 1.0))


def tea_to_periodic_rate(tea: float, days: float) -> float:
    """Convierte TEA (base 360 dias) a tasa efectiva equivalente para `days` dias."""
    if tea <= -1.0:
        raise ValueError("La TEA debe ser mayor a -100%.")
    return ((1.0 + float(tea)) ** (float(days) / 360.0)) - 1.0


def calc_crf(tea: float, vida_util: float) -> float:
    """Factor de recuperacion de capital (A/P, TEA, n)."""
    n = float(vida_util)
    if n <= 0:
        raise ValueError("La vida util debe ser mayor a 0.")
    i = float(tea)
    if abs(i) < 1e-12:
        return 1.0 / n
    return i / (1.0 - (1.0 + i) ** (-n))


def calc_flow_line_pv(line: dict[str, Any], vida_util: float, tea: float) -> dict[str, Any]:
    """Calcula dias, numero de pagos, tasa periodica, factor P/A y Valor Presente de una linea de flujo."""
    concepto = str(line.get("concepto", "")).strip() or "Concepto"
    tipo_flujo = str(line.get("tipo_flujo", "Costo Operativo"))
    importe = float(line.get("importe", 0.0) or 0.0)
    unidad = str(line.get("unidad", "Mensual"))
    custom_days = float(line.get("dias_custom", 30.0) or 30.0)
    puntual_anio = float(line.get("anio_puntual", 1.0) or 1.0)
    grad_tipo = str(line.get("gradiente_tipo", "Ninguno"))
    grad_val = float(line.get("gradiente_val", 0.0) or 0.0)

    n_years = max(0.01, float(vida_util))

    if unidad == "Puntual (Año)":
        t_yr = max(0.0, puntual_anio)
        days = t_yr * 360.0
        num_pagos = 1
        g_i = float(tea)
        factor = 1.0 / ((1.0 + float(tea)) ** t_yr) if abs(tea) > 1e-12 else 1.0
        vp = importe * factor
    else:
        days = frequency_to_days(unidad, custom_days)
        num_pagos = max(1, int(math.ceil((n_years * 360.0) / days)))
        g_i = tea_to_periodic_rate(tea, days)

        if grad_tipo == "Aritmético ($)":
            if abs(g_i) < 1e-12:
                p_a = float(num_pagos)
                p_g = float(num_pagos * (num_pagos - 1)) / 2.0
            else:
                p_a = (1.0 - (1.0 + g_i) ** (-num_pagos)) / g_i
                p_g = (p_a - num_pagos / ((1.0 + g_i) ** num_pagos)) / g_i
            vp = importe * p_a + grad_val * p_g
            factor = vp / importe if abs(importe) > 1e-12 else p_a
        elif grad_tipo == "Geométrico (%)":
            g_pct = grad_val / 100.0 if abs(grad_val) > 1.0 else grad_val
            if abs(g_i - g_pct) < 1e-12:
                factor = num_pagos / (1.0 + g_i)
            else:
                factor = (1.0 - ((1.0 + g_pct) / (1.0 + g_i)) ** num_pagos) / (g_i - g_pct)
            vp = importe * factor
        else:
            if abs(g_i) < 1e-12:
                factor = float(num_pagos)
            else:
                factor = (1.0 - (1.0 + g_i) ** (-num_pagos)) / g_i
            vp = importe * factor

    return {
        "concepto": concepto,
        "tipo_flujo": tipo_flujo,
        "importe": importe,
        "unidad": unidad,
        "dias": days,
        "num_pagos": num_pagos,
        "tasa_periodica": g_i,
        "factor": factor,
        "vp": vp,
        "gradiente_tipo": grad_tipo,
        "gradiente_val": grad_val,
    }


def evaluate_alternative(
    alt: dict[str, Any],
    mode: str = "CAUE",
    global_tea: float | None = None,
) -> dict[str, Any]:
    """Evalua una alternativa financiera calculando VAC/VPN, CRF, CAUE/VAE y tabla por periodicidad."""
    vida_util = max(1, int(round(float(alt.get("vida_util", 5) or 5))))
    inv_inicial = float(alt.get("inversion_inicial", 0.0) or 0.0)
    salvamento = float(alt.get("valor_salvamento", 0.0) or 0.0)
    use_global = bool(alt.get("usar_tea_global", True))
    tea_eff = float(global_tea if (use_global and global_tea is not None) else alt.get("tea", 0.12))

    flow_rows: list[dict[str, Any]] = []
    vp_costos_op = 0.0
    vp_reinversion = 0.0
    vp_ingresos = 0.0

    for line in alt.get("flujos", []):
        res = calc_flow_line_pv(line, vida_util=vida_util, tea=tea_eff)
        flow_rows.append(res)
        if res["tipo_flujo"] == "Ingreso":
            vp_ingresos += res["vp"]
        elif res["tipo_flujo"] == "Reinversión":
            vp_reinversion += res["vp"]
        else:
            vp_costos_op += res["vp"]

    vp_salvamento = salvamento / ((1.0 + tea_eff) ** vida_util) if abs(tea_eff) > 1e-12 else salvamento
    crf = calc_crf(tea_eff, vida_util)

    if mode.upper() == "VAE":
        valor_actual = -inv_inicial + vp_ingresos + vp_salvamento - vp_costos_op - vp_reinversion
    else:
        valor_actual = inv_inicial + vp_costos_op + vp_reinversion - vp_salvamento - vp_ingresos

    anual_equiv = valor_actual * crf
    equiv_table = [{"periodo": lbl, "divisor": div, "valor": anual_equiv / div} for lbl, div in EQUIV_DIVISORS]

    return {
        "id": alt.get("id", ""),
        "nombre": str(alt.get("nombre", "Alternativa")),
        "vida_util": vida_util,
        "tea": tea_eff,
        "inversion_inicial": inv_inicial,
        "valor_salvamento": salvamento,
        "vp_costos_op": vp_costos_op,
        "vp_reinversion": vp_reinversion,
        "vp_ingresos": vp_ingresos,
        "vp_salvamento": vp_salvamento,
        "valor_actual": valor_actual,  # VAC en CAUE | VPN en VAE
        "crf": crf,
        "anual_equiv": anual_equiv,    # CAUE en CAUE | VAE en VAE
        "equiv_table": equiv_table,
        "flow_rows": flow_rows,
    }


def apply_sliders_to_alternative(
    alt: dict[str, Any],
    sliders: dict[str, float],
    target_alt_id: str | None = None,
) -> dict[str, Any]:
    """Aplica variaciones de las barras de desplazamiento (sliders) sin mutar el original."""
    out = deepcopy(alt)
    if target_alt_id and str(out.get("id")) != str(target_alt_id):
        return out

    inv_mult = float(sliders.get("inv_pct", 100.0)) / 100.0
    opex_mult = float(sliders.get("opex_pct", 100.0)) / 100.0
    ing_mult = float(sliders.get("ing_pct", 100.0)) / 100.0
    salv_mult = float(sliders.get("salv_pct", 100.0)) / 100.0
    life_delta = int(round(float(sliders.get("life_delta", 0.0))))

    out["inversion_inicial"] = max(0.0, float(out.get("inversion_inicial", 0.0)) * inv_mult)
    out["valor_salvamento"] = max(0.0, float(out.get("valor_salvamento", 0.0)) * salv_mult)
    out["vida_util"] = max(1, int(round(float(out.get("vida_util", 5)))) + life_delta)

    for ln in out.get("flujos", []):
        tp = ln.get("tipo_flujo", "Costo Operativo")
        if tp == "Ingreso":
            ln["importe"] = float(ln.get("importe", 0.0)) * ing_mult
        elif tp == "Costo Operativo":
            ln["importe"] = float(ln.get("importe", 0.0)) * opex_mult
        elif tp == "Reinversión":
            ln["importe"] = float(ln.get("importe", 0.0)) * inv_mult

    return out


def compare_alternatives(
    alternatives: list[dict[str, Any]],
    mode: str = "CAUE",
    global_tea: float = 0.12,
    sliders: dict[str, float] | None = None,
    slider_scope: str = "ALL",
) -> dict[str, Any]:
    """Compara todas las alternativas aplicando sliders opcionales y determina el ganador."""
    sl = sliders or {}
    target_id = None if slider_scope == "ALL" else slider_scope
    tea_slider = sl.get("tea_pct")
    effective_global_tea = float(tea_slider) / 100.0 if tea_slider is not None else float(global_tea)

    evaluated: list[dict[str, Any]] = []
    for alt in alternatives:
        alt_adj = apply_sliders_to_alternative(alt, sl, target_alt_id=target_id)
        # If slider is targeting a specific alternative with individual TEA, adjust its TEA too when tea_pct is moved
        if target_id and str(alt.get("id")) == str(target_id) and tea_slider is not None:
            alt_adj["usar_tea_global"] = True
        ev = evaluate_alternative(alt_adj, mode=mode, global_tea=effective_global_tea)
        evaluated.append(ev)

    is_vae = mode.upper() == "VAE"
    if evaluated:
        if is_vae:
            ranked = sorted(evaluated, key=lambda x: x["anual_equiv"], reverse=True)
        else:
            ranked = sorted(evaluated, key=lambda x: x["anual_equiv"])
        winner = ranked[0]
        runner_up = ranked[1] if len(ranked) > 1 else None
        advantage = abs(winner["anual_equiv"] - runner_up["anual_equiv"]) if runner_up else 0.0
    else:
        ranked = []
        winner = None
        runner_up = None
        advantage = 0.0

    return {
        "mode": "VAE" if is_vae else "CAUE",
        "global_tea": effective_global_tea,
        "results": evaluated,
        "ranked": ranked,
        "winner": winner,
        "runner_up": runner_up,
        "annual_advantage": advantage,
    }


def compute_tea_sensitivity_curves(
    alternatives: list[dict[str, Any]],
    mode: str = "CAUE",
    sliders: dict[str, float] | None = None,
    slider_scope: str = "ALL",
    tea_min: float = 0.02,
    tea_max: float = 0.50,
    steps: int = 25,
) -> dict[str, Any]:
    """Calcula la curva CAUE/VAE en funcion de la TEA y detecta puntos de cruce (indiferencia)."""
    teas = [tea_min + (tea_max - tea_min) * k / max(1, steps - 1) for k in range(steps)]
    sl = dict(sliders or {})
    target_id = None if slider_scope == "ALL" else slider_scope
    adj_alts = [apply_sliders_to_alternative(a, sl, target_alt_id=target_id) for a in alternatives]

    series: dict[str, list[float]] = {str(a["nombre"]): [] for a in adj_alts}
    for t in teas:
        for a in adj_alts:
            ev = evaluate_alternative({**a, "usar_tea_global": True}, mode=mode, global_tea=t)
            series[str(a["nombre"])].append(ev["anual_equiv"])

    # Detect pairwise TEA crossovers via linear sign change + bisection
    crossovers: list[dict[str, Any]] = []
    names = list(series.keys())
    for idx_i in range(len(names)):
        for idx_j in range(idx_i + 1, len(names)):
            ni, nj = names[idx_i], names[idx_j]
            yi, yj = series[ni], series[nj]
            for k in range(len(teas) - 1):
                d1 = yi[k] - yj[k]
                d2 = yi[k + 1] - yj[k + 1]
                if d1 == 0 or (d1 * d2 < 0):
                    lo, hi = teas[k], teas[k + 1]
                    a_i = {**adj_alts[idx_i], "usar_tea_global": True}
                    a_j = {**adj_alts[idx_j], "usar_tea_global": True}
                    for _ in range(28):
                        mid = 0.5 * (lo + hi)
                        vm_i = evaluate_alternative(a_i, mode=mode, global_tea=mid)["anual_equiv"]
                        vm_j = evaluate_alternative(a_j, mode=mode, global_tea=mid)["anual_equiv"]
                        dm = vm_i - vm_j
                        if (dm >= 0) == (d1 >= 0):
                            lo = mid
                        else:
                            hi = mid
                    t_star = 0.5 * (lo + hi)
                    val_star = evaluate_alternative(a_i, mode=mode, global_tea=t_star)["anual_equiv"]
                    crossovers.append({"alt_a": ni, "alt_b": nj, "tea": t_star, "value": val_star})
                    break

    return {"teas": teas, "series": series, "crossovers": crossovers}


def compute_mcm_replacement_chain(
    alternatives: list[dict[str, Any]],
    mode: str = "CAUE",
    global_tea: float = 0.12,
    sliders: dict[str, float] | None = None,
    slider_scope: str = "ALL",
    max_horizon: int = 60,
) -> dict[str, Any]:
    """Comprueba equivalencia por Cadena de Reemplazo (Minimo Comun Multiplo de vidas utiles)."""
    comp = compare_alternatives(alternatives, mode=mode, global_tea=global_tea, sliders=sliders, slider_scope=slider_scope)
    res_list = comp["results"]
    if not res_list:
        return {"lcm": 0, "rows": [], "capped": False}

    lives = [max(1, int(r["vida_util"])) for r in res_list]
    lcm_raw = math.lcm(*lives)
    capped = lcm_raw > max_horizon
    horizon = lcm_raw if not capped else max_horizon

    rows: list[dict[str, Any]] = []
    for r in res_list:
        n = r["vida_util"]
        tea = r["tea"]
        va_ciclo = r["valor_actual"]
        anual = r["anual_equiv"]

        # Exact cycle chain PV across k cycles (if horizon is an exact multiple of n)
        cycles = horizon / n
        if abs(cycles - round(cycles)) < 1e-9:
            k_cycles = int(round(cycles))
            vp_mcm = sum(va_ciclo / ((1.0 + tea) ** (c * n)) for c in range(k_cycles))
            crf_mcm = calc_crf(tea, horizon)
            equiv_from_mcm = vp_mcm * crf_mcm
        else:
            # Horizon was capped; exact theoretical chain equivalence still uses CRF over infinite/LCM cycles
            k_cycles = cycles
            vp_mcm = anual / calc_crf(tea, horizon)
            equiv_from_mcm = anual

        rows.append(
            {
                "nombre": r["nombre"],
                "vida_util": n,
                "ciclos": k_cycles,
                "va_1_ciclo": va_ciclo,
                "va_mcm": vp_mcm,
                "equiv_1_ciclo": anual,
                "equiv_mcm": equiv_from_mcm,
            }
        )

    return {"lcm_raw": lcm_raw, "horizon": horizon, "capped": capped, "rows": rows}
