# -*- coding: utf-8 -*-
"""
Motor matematico completo de Valor del Dinero en el Tiempo (TVM):
- Interes Simple (VF, VP, i, n + tabla cronologica)
- Interes Compuesto (VF, VP, i, n + Nominal/Efectiva + Vencida/Anticipada + tabla)
- Anualidades Vencidas y Anticipadas (VP, VF, A dado VP, A dado VF, n, i + tabla)
- Gradiente Aritmetico Vencido y Anticipado (VP, VF, despeje A1 + P/A, P/G, F/A, F/G + tabla)
- Gradiente Geometrico Vencido y Anticipado (VP, VF, despeje A1 + caso i==g + tabla)
- Conversor universal de tasas de interes (Nominal <-> Efectiva <-> Periodica, Vencida <-> Anticipada).
"""

from __future__ import annotations

import math
from typing import Any

TIME_UNITS: dict[str, int] = {
    "Anual": 360,
    "Semestral": 180,
    "Cuatrimestral": 120,
    "Trimestral": 90,
    "Bimestral": 60,
    "Mensual": 30,
    "Quincenal": 15,
    "Semanal": 7,
}

UNIT_OPTIONS: list[str] = list(TIME_UNITS.keys()) + ["Otro"]


def unit_to_days(unit: str, custom_days: float = 30.0) -> float:
    u = str(unit or "Mensual").strip()
    if u in TIME_UNITS:
        return float(TIME_UNITS[u])
    val = float(custom_days or 1.0)
    if val <= 0:
        raise ValueError("Los días personalizados deben ser mayores a 0.")
    return val


def convert_time_and_rate(
    tasa_input: float,
    tiempo_n: float,
    unidad_tiempo: str,
    unidad_tasa: str,
    tipo_tasa: str = "Nominal",
    modalidad_pago: str = "Vencida",
    efectiva_base: str = "En unidad de la tasa (r)",
    dias_tiempo_custom: float = 360.0,
    dias_tasa_custom: float = 30.0,
    is_simple: bool = False,
) -> dict[str, Any]:
    """
    Replica y unifica la SECCION DE CONVERSIONES de VALE_MIA_FINANCIERO.xlsm y PLANTILLAS.
    - d_m: dias de unidad de tiempo
    - d_r: dias de unidad de la tasa / pago
    - freq = d_m / d_r
    - N = freq * n
    - tasa_periodica: tasa efectiva vencida por periodo d_r
    """
    d_m = unit_to_days(unidad_tiempo, dias_tiempo_custom)
    d_r = unit_to_days(unidad_tasa, dias_tasa_custom)
    freq = d_m / d_r
    n_periodos = freq * float(tiempo_n)

    i_in = float(tasa_input)
    is_anticipada = str(modalidad_pago).lower().startswith("ant")

    if is_simple:
        i_per = i_in / freq if freq > 0 else i_in
    elif str(tipo_tasa).lower().startswith("nom"):
        i_base = i_in / freq if freq > 0 else i_in
        if is_anticipada:
            if i_base >= 1.0:
                raise ValueError("La tasa periódica anticipada debe ser menor al 100%.")
            i_per = i_base / (1.0 - i_base)
        else:
            i_per = i_base
    else:
        # Efectiva
        i_v = (i_in / (1.0 - i_in)) if is_anticipada else i_in
        if i_v <= -1.0:
            raise ValueError("La tasa efectiva debe ser mayor a -100%.")
        if "tiempo" in efectiva_base.lower():
            # Tasa efectiva expresada en unidad_tiempo (m), convertir a unidad_tasa (r)
            i_per = ((1.0 + i_v) ** (d_r / d_m)) - 1.0
        else:
            # Tasa efectiva ya expresada en unidad_tasa (r), igual que VALE_MIA_FINANCIERO.xlsm
            i_per = i_v

    return {
        "dias_m": d_m,
        "dias_r": d_r,
        "frecuencia": freq,
        "n_periodos": n_periodos,
        "tasa_periodica": i_per,
    }


def build_cashflow_schedule(
    flows: list[float],
    i_p: float,
    *,
    is_amortization: bool,
    initial_balance: float,
    is_ant: bool = False,
) -> list[dict[str, Any]]:
    """Genera tabla completa de Amortizacion (hacia 0) o Capitalizacion (hacia VF)."""
    rows: list[dict[str, Any]] = []
    saldo = float(initial_balance)
    for idx, pago in enumerate(flows, start=1):
        si = saldo
        if is_amortization:
            base_int = (si - pago) if is_ant else si
            inter = base_int * i_p
            amort = pago - inter
            sf = si + inter - pago
            if abs(sf) < 1e-6:
                sf = 0.0
        else:
            inter = ((si + pago) * i_p) if is_ant else (si * i_p)
            amort = pago + inter  # incremento neto del capital
            sf = si + amort
        saldo = sf
        vp_k = pago / ((1.0 + i_p) ** ((idx - 1) if is_ant else idx)) if abs(i_p) > 1e-12 else pago
        rows.append(
            {
                "periodo": idx,
                "saldo_inicial": si,
                "flujo": pago,
                "interes": inter,
                "amortizacion": amort,
                "saldo": sf,
                "vp_flujo": vp_k,
            }
        )
    return rows


# =====================================================================
# 1. INTERES SIMPLE
# =====================================================================
def calc_simple_interest(
    modo: str,
    monto_base: float,
    tasa_input: float,
    tiempo_n: float,
    unidad_tiempo: str = "Anual",
    unidad_tasa: str = "Trimestral",
    dias_m_custom: float = 360.0,
    dias_r_custom: float = 30.0,
) -> dict[str, Any]:
    """
    Calcula Valor Futuro (VF), Valor Presente (VP), Tasa (i) o Tiempo (n) en Interes Simple.
    modo: 'VF', 'VP', 'I_SOLVE' (monto_base=P, extra?), manejamos VF y VP + despejes directos.
    """
    conv = convert_time_and_rate(
        tasa_input=tasa_input,
        tiempo_n=tiempo_n,
        unidad_tiempo=unidad_tiempo,
        unidad_tasa=unidad_tasa,
        is_simple=True,
        dias_tiempo_custom=dias_m_custom,
        dias_tasa_custom=dias_r_custom,
    )
    n_p = conv["n_periodos"]
    i_p = conv["tasa_periodica"]
    m_up = modo.upper()

    if m_up == "VP":
        denom = 1.0 + i_p * n_p
        if abs(denom) < 1e-12:
            raise ValueError("Denominador cero en Valor Presente simple.")
        factor = 1.0 / denom
        resultado = float(monto_base) * factor
        p_init = resultado
        f_end = float(monto_base)
    else:
        factor = 1.0 + i_p * n_p
        resultado = float(monto_base) * factor
        p_init = float(monto_base)
        f_end = resultado

    interes_total = f_end - p_init

    # Schedule period by period (linear accumulation from p_init to f_end)
    n_steps = max(1, min(600, int(round(n_p))))
    schedule: list[dict[str, Any]] = [
        {"periodo": 0, "saldo_inicial": 0.0, "flujo": p_init, "interes": 0.0, "amortizacion": p_init, "saldo": p_init}
    ]
    int_per = p_init * i_p
    saldo = p_init
    for k in range(1, n_steps + 1):
        si = saldo
        saldo += int_per
        schedule.append(
            {"periodo": k, "saldo_inicial": si, "flujo": 0.0, "interes": int_per, "amortizacion": int_per, "saldo": saldo}
        )

    return {
        **conv,
        "modo": m_up,
        "tabla_tipo": "Capitalización",
        "capital_inicial": p_init,
        "valor_futuro": f_end,
        "factor": factor,
        "resultado": resultado,
        "interes_total": interes_total,
        "schedule": schedule,
    }


# =====================================================================
# 2. INTERES COMPUESTO (PAGO UNICO)
# =====================================================================
def calc_compound_interest(
    modo: str,
    monto_base: float,
    tasa_input: float,
    tiempo_n: float,
    unidad_tiempo: str = "Anual",
    unidad_tasa: str = "Semestral",
    tipo_tasa: str = "Nominal",
    modalidad_pago: str = "Vencida",
    efectiva_base: str = "En unidad de la tasa (r)",
    dias_m_custom: float = 360.0,
    dias_r_custom: float = 30.0,
    vf_objetivo: float = 0.0,
) -> dict[str, Any]:
    """
    modo:
      - 'VF': dado P (monto_base), halla F
      - 'VP': dado F (monto_base), halla P
      - 'DESPEJAR_N': dado P (monto_base) y F (vf_objetivo), halla N periodos y n en unidad_tiempo
      - 'DESPEJAR_I': dado P (monto_base) y F (vf_objetivo), halla i_p periodica y equivalente
    """
    conv = convert_time_and_rate(
        tasa_input=tasa_input,
        tiempo_n=tiempo_n,
        unidad_tiempo=unidad_tiempo,
        unidad_tasa=unidad_tasa,
        tipo_tasa=tipo_tasa,
        modalidad_pago=modalidad_pago,
        efectiva_base=efectiva_base,
        dias_tiempo_custom=dias_m_custom,
        dias_tasa_custom=dias_r_custom,
        is_simple=False,
    )
    n_p = conv["n_periodos"]
    i_p = conv["tasa_periodica"]
    m_up = modo.upper()

    if m_up == "VP":
        factor = 1.0 / ((1.0 + i_p) ** n_p)
        resultado = float(monto_base) * factor
        p_init = resultado
        f_end = float(monto_base)
    elif m_up == "DESPEJAR_N":
        p_init = float(monto_base)
        f_end = float(vf_objetivo)
        if p_init <= 0 or f_end <= 0 or i_p <= 0:
            raise ValueError("Para despejar n, P, F e i deben ser mayores a 0.")
        n_solved = math.log(f_end / p_init) / math.log(1.0 + i_p)
        conv["n_periodos"] = n_solved
        n_p = n_solved
        factor = n_solved / conv["frecuencia"] if conv["frecuencia"] > 0 else n_solved
        resultado = factor
    elif m_up == "DESPEJAR_I":
        p_init = float(monto_base)
        f_end = float(vf_objetivo)
        if p_init <= 0 or f_end <= 0 or n_p <= 0:
            raise ValueError("Para despejar i, P, F y n deben ser mayores a 0.")
        i_solved = ((f_end / p_init) ** (1.0 / n_p)) - 1.0
        conv["tasa_periodica"] = i_solved
        i_p = i_solved
        factor = ((1.0 + i_solved) ** conv["frecuencia"]) - 1.0
        resultado = i_solved
    else:
        factor = (1.0 + i_p) ** n_p
        resultado = float(monto_base) * factor
        p_init = float(monto_base)
        f_end = resultado

    interes_total = f_end - p_init
    n_steps = max(1, min(600, int(round(n_p))))
    schedule: list[dict[str, Any]] = [
        {"periodo": 0, "saldo_inicial": 0.0, "flujo": p_init, "interes": 0.0, "amortizacion": p_init, "saldo": p_init, "saldo_simple": p_init}
    ]
    saldo = p_init
    saldo_simple = p_init
    for k in range(1, n_steps + 1):
        si = saldo
        inter = saldo * i_p
        saldo += inter
        saldo_simple += p_init * i_p
        schedule.append(
            {"periodo": k, "saldo_inicial": si, "flujo": 0.0, "interes": inter, "amortizacion": inter, "saldo": saldo, "saldo_simple": saldo_simple}
        )

    return {
        **conv,
        "modo": m_up,
        "tabla_tipo": "Capitalización",
        "capital_inicial": p_init,
        "valor_futuro": f_end,
        "factor": factor,
        "resultado": resultado,
        "interes_total": interes_total,
        "schedule": schedule,
    }


# =====================================================================
# 3. ANUALIDADES (VENCIDA Y ANTICIPADA)
# =====================================================================
def calc_annuity(
    objetivo: str,
    monto_input: float,
    tasa_input: float,
    tiempo_n: float,
    unidad_tiempo: str = "Anual",
    unidad_tasa: str = "Mensual",
    tipo_tasa: str = "Nominal",
    modalidad_pago: str = "Vencida",
    efectiva_base: str = "En unidad de la tasa (r)",
    dias_m_custom: float = 360.0,
    dias_r_custom: float = 30.0,
    cuota_para_despeje: float = 0.0,
    modalidad_tasa: str = "Vencida",
) -> dict[str, Any]:
    """
    objetivo:
      - 'VP': dado A (monto_input), halla VP
      - 'VF': dado A (monto_input), halla VF
      - 'A_DESDE_VP': dado VP (monto_input), halla cuota A
      - 'A_DESDE_VF': dado VF (monto_input), halla cuota A
      - 'N_DESDE_VP': dado VP (monto_input) y cuota A (cuota_para_despeje), halla N
      - 'N_DESDE_VF': dado VF (monto_input) y cuota A (cuota_para_despeje), halla N
      - 'I_DESDE_VP': dado VP (monto_input) y cuota A (cuota_para_despeje), halla i_p por biseccion
    """
    conv = convert_time_and_rate(
        tasa_input=tasa_input,
        tiempo_n=tiempo_n,
        unidad_tiempo=unidad_tiempo,
        unidad_tasa=unidad_tasa,
        tipo_tasa=tipo_tasa,
        modalidad_pago=modalidad_tasa,
        efectiva_base=efectiva_base,
        dias_tiempo_custom=dias_m_custom,
        dias_tasa_custom=dias_r_custom,
        is_simple=False,
    )
    n_p = conv["n_periodos"]
    i_p = conv["tasa_periodica"]
    is_ant = str(modalidad_pago).lower().startswith("ant")
    due_mult = (1.0 + i_p) if is_ant else 1.0

    def pa_factor(i_val: float, n_val: float) -> float:
        if abs(i_val) < 1e-12:
            return n_val
        dm = (1.0 + i_val) if is_ant else 1.0
        return dm * (1.0 - (1.0 + i_val) ** (-n_val)) / i_val

    def fa_factor(i_val: float, n_val: float) -> float:
        if abs(i_val) < 1e-12:
            return n_val
        dm = (1.0 + i_val) if is_ant else 1.0
        return dm * (((1.0 + i_val) ** n_val) - 1.0) / i_val

    obj = objetivo.upper()
    if obj == "VP":
        cuota = float(monto_input)
        factor = pa_factor(i_p, n_p)
        vp = cuota * factor
        vf = vp * ((1.0 + i_p) ** n_p)
        resultado = vp
    elif obj == "VF":
        cuota = float(monto_input)
        factor = fa_factor(i_p, n_p)
        vf = cuota * factor
        vp = vf / ((1.0 + i_p) ** n_p)
        resultado = vf
    elif obj == "A_DESDE_VP":
        vp = float(monto_input)
        f_pa = pa_factor(i_p, n_p)
        factor = 1.0 / f_pa if f_pa != 0 else 0.0
        cuota = vp * factor
        vf = vp * ((1.0 + i_p) ** n_p)
        resultado = cuota
    elif obj == "A_DESDE_VF":
        vf = float(monto_input)
        f_fa = fa_factor(i_p, n_p)
        factor = 1.0 / f_fa if f_fa != 0 else 0.0
        cuota = vf * factor
        vp = vf / ((1.0 + i_p) ** n_p)
        resultado = cuota
    elif obj == "N_DESDE_VP":
        vp = float(monto_input)
        cuota = float(cuota_para_despeje)
        if cuota <= 0 or vp <= 0 or i_p <= 0:
            raise ValueError("VP, cuota A y tasa deben ser mayores a 0.")
        arg = 1.0 - (vp * i_p) / (cuota * due_mult)
        if arg <= 0:
            raise ValueError("La cuota es menor que el interés del período; nunca amortiza.")
        n_solved = -math.log(arg) / math.log(1.0 + i_p)
        conv["n_periodos"] = n_solved
        n_p = n_solved
        factor = n_solved / conv["frecuencia"] if conv["frecuencia"] > 0 else n_solved
        vf = cuota * fa_factor(i_p, n_p)
        resultado = n_solved
    elif obj == "N_DESDE_VF":
        vf = float(monto_input)
        cuota = float(cuota_para_despeje)
        if cuota <= 0 or vf <= 0 or i_p <= 0:
            raise ValueError("VF, cuota A y tasa deben ser mayores a 0.")
        arg = ((vf * i_p) / (cuota * due_mult)) + 1.0
        n_solved = math.log(arg) / math.log(1.0 + i_p)
        conv["n_periodos"] = n_solved
        n_p = n_solved
        factor = n_solved / conv["frecuencia"] if conv["frecuencia"] > 0 else n_solved
        vp = cuota * pa_factor(i_p, n_p)
        resultado = n_solved
    elif obj == "I_DESDE_VP":
        vp = float(monto_input)
        cuota = float(cuota_para_despeje)
        if cuota <= 0 or vp <= 0 or n_p <= 0:
            raise ValueError("VP, cuota A y n deben ser mayores a 0.")
        lo, hi = 1e-7, 2.0
        for _ in range(60):
            mid = 0.5 * (lo + hi)
            if pa_factor(mid, n_p) * cuota > vp:
                lo = mid
            else:
                hi = mid
        i_solved = 0.5 * (lo + hi)
        conv["tasa_periodica"] = i_solved
        i_p = i_solved
        factor = ((1.0 + i_solved) ** conv["frecuencia"]) - 1.0
        vf = cuota * fa_factor(i_p, n_p)
        resultado = i_solved
    else:
        raise ValueError(f"Objetivo desconocido: {objetivo}")

    # Build period-by-period amortization / capitalization schedule
    n_steps = max(1, min(600, int(round(n_p))))
    is_cap = "VF" in obj
    flows = [cuota] * n_steps
    schedule = build_cashflow_schedule(
        flows,
        i_p,
        is_amortization=not is_cap,
        initial_balance=0.0 if is_cap else vp,
        is_ant=is_ant,
    )

    return {
        **conv,
        "objetivo": obj,
        "modalidad": "Anticipada" if is_ant else "Vencida",
        "tabla_tipo": "Capitalización" if is_cap else "Amortización",
        "cuota": cuota,
        "vp": vp,
        "vf": vf,
        "factor": factor,
        "resultado": resultado,
        "schedule": schedule,
    }


# =====================================================================
# 4. GRADIENTE ARITMETICO (VENCIDO Y ANTICIPADO)
# =====================================================================
def calc_arithmetic_gradient(
    objetivo: str,
    a1_o_objetivo: float,
    gradiente_g: float,
    tasa_input: float,
    tiempo_n: float,
    unidad_tiempo: str = "Anual",
    unidad_tasa: str = "Mensual",
    tipo_tasa: str = "Nominal",
    modalidad_pago: str = "Vencida",
    efectiva_base: str = "En unidad de la tasa (r)",
    dias_m_custom: float = 360.0,
    dias_r_custom: float = 30.0,
    modalidad_tasa: str = "Vencida",
) -> dict[str, Any]:
    """
    objetivo:
      - 'VP': dado Primer Pago A1 y G, halla VP y VF
      - 'VF': dado Primer Pago A1 y G, halla VF y VP
      - 'A1_DESDE_VP': dado VP objetivo y G, despeja A1
      - 'A1_DESDE_VF': dado VF objetivo y G, despeja A1
    """
    conv = convert_time_and_rate(
        tasa_input=tasa_input,
        tiempo_n=tiempo_n,
        unidad_tiempo=unidad_tiempo,
        unidad_tasa=unidad_tasa,
        tipo_tasa=tipo_tasa,
        modalidad_pago=modalidad_tasa,
        efectiva_base=efectiva_base,
        dias_tiempo_custom=dias_m_custom,
        dias_tasa_custom=dias_r_custom,
        is_simple=False,
    )
    n_p = conv["n_periodos"]
    i_p = conv["tasa_periodica"]
    is_ant = str(modalidad_pago).lower().startswith("ant")
    due_mult = (1.0 + i_p) if is_ant else 1.0
    g_val = float(gradiente_g)

    if abs(i_p) < 1e-12:
        p_a = n_p
        p_g = n_p * (n_p - 1.0) / 2.0
        f_a = n_p
        f_g = n_p * (n_p - 1.0) / 2.0
    else:
        p_a_ord = (1.0 - (1.0 + i_p) ** (-n_p)) / i_p
        p_g_ord = (p_a_ord - n_p / ((1.0 + i_p) ** n_p)) / i_p
        f_a_ord = (((1.0 + i_p) ** n_p) - 1.0) / i_p
        f_g_ord = (f_a_ord - n_p) / i_p

        p_a = due_mult * p_a_ord
        p_g = due_mult * p_g_ord
        f_a = due_mult * f_a_ord
        f_g = due_mult * f_g_ord

    obj = objetivo.upper()
    if obj == "A1_DESDE_VP":
        vp = float(a1_o_objetivo)
        a1 = (vp - g_val * p_g) / p_a if p_a != 0 else 0.0
        vf = a1 * f_a + g_val * f_g
        resultado = a1
    elif obj == "A1_DESDE_VF":
        vf = float(a1_o_objetivo)
        a1 = (vf - g_val * f_g) / f_a if f_a != 0 else 0.0
        vp = a1 * p_a + g_val * p_g
        resultado = a1
    elif obj == "VF":
        a1 = float(a1_o_objetivo)
        vf = a1 * f_a + g_val * f_g
        vp = a1 * p_a + g_val * p_g
        resultado = vf
    else:  # VP
        a1 = float(a1_o_objetivo)
        vp = a1 * p_a + g_val * p_g
        vf = a1 * f_a + g_val * f_g
        resultado = vp

    n_steps = max(1, min(600, int(round(n_p))))
    is_cap = "VF" in obj
    flows = [a1 + (k - 1) * g_val for k in range(1, n_steps + 1)]
    schedule = build_cashflow_schedule(
        flows,
        i_p,
        is_amortization=not is_cap,
        initial_balance=0.0 if is_cap else vp,
        is_ant=is_ant,
    )

    return {
        **conv,
        "objetivo": obj,
        "modalidad": "Anticipada" if is_ant else "Vencida",
        "tabla_tipo": "Capitalización" if is_cap else "Amortización",
        "a1": a1,
        "gradiente_g": g_val,
        "p_a": p_a,
        "p_g": p_g,
        "f_a": f_a,
        "f_g": f_g,
        "vp": vp,
        "vf": vf,
        "resultado": resultado,
        "schedule": schedule,
    }


# =====================================================================
# 5. GRADIENTE GEOMETRICO (VENCIDO Y ANTICIPADO)
# =====================================================================
def calc_geometric_gradient(
    objetivo: str,
    a1_o_objetivo: float,
    gradiente_pct: float,
    tasa_input: float,
    tiempo_n: float,
    unidad_tiempo: str = "Anual",
    unidad_tasa: str = "Mensual",
    tipo_tasa: str = "Nominal",
    modalidad_pago: str = "Vencida",
    efectiva_base: str = "En unidad de la tasa (r)",
    dias_m_custom: float = 360.0,
    dias_r_custom: float = 30.0,
    modalidad_tasa: str = "Vencida",
) -> dict[str, Any]:
    """
    Gradiente Geometrico Vencido / Anticipado:
      - Si i != g: VP = due_mult * A1 * [1 - ((1+g)/(1+i))^N] / (i - g)
      - Si i == g: VP = due_mult * A1 * N / (1 + i)
      - VF = VP * (1 + i)^N
    """
    conv = convert_time_and_rate(
        tasa_input=tasa_input,
        tiempo_n=tiempo_n,
        unidad_tiempo=unidad_tiempo,
        unidad_tasa=unidad_tasa,
        tipo_tasa=tipo_tasa,
        modalidad_pago=modalidad_tasa,
        efectiva_base=efectiva_base,
        dias_tiempo_custom=dias_m_custom,
        dias_tasa_custom=dias_r_custom,
        is_simple=False,
    )
    n_p = conv["n_periodos"]
    i_p = conv["tasa_periodica"]
    is_ant = str(modalidad_pago).lower().startswith("ant")
    due_mult = (1.0 + i_p) if is_ant else 1.0
    g_pct = float(gradiente_pct)

    if abs(i_p - g_pct) < 1e-10:
        p_geo = due_mult * (n_p / (1.0 + i_p))
    else:
        p_geo = due_mult * ((1.0 - ((1.0 + g_pct) / (1.0 + i_p)) ** n_p) / (i_p - g_pct))
    f_geo = p_geo * ((1.0 + i_p) ** n_p)

    obj = objetivo.upper()
    if obj == "A1_DESDE_VP":
        vp = float(a1_o_objetivo)
        a1 = vp / p_geo if p_geo != 0 else 0.0
        vf = a1 * f_geo
        resultado = a1
    elif obj == "A1_DESDE_VF":
        vf = float(a1_o_objetivo)
        a1 = vf / f_geo if f_geo != 0 else 0.0
        vp = a1 * p_geo
        resultado = a1
    elif obj == "VF":
        a1 = float(a1_o_objetivo)
        vp = a1 * p_geo
        vf = a1 * f_geo
        resultado = vf
    else:  # VP
        a1 = float(a1_o_objetivo)
        vp = a1 * p_geo
        vf = a1 * f_geo
        resultado = vp

    n_steps = max(1, min(600, int(round(n_p))))
    is_cap = "VF" in obj
    flows = [a1 * ((1.0 + g_pct) ** (k - 1)) for k in range(1, n_steps + 1)]
    schedule = build_cashflow_schedule(
        flows,
        i_p,
        is_amortization=not is_cap,
        initial_balance=0.0 if is_cap else vp,
        is_ant=is_ant,
    )

    return {
        **conv,
        "objetivo": obj,
        "modalidad": "Anticipada" if is_ant else "Vencida",
        "tabla_tipo": "Capitalización" if is_cap else "Amortización",
        "a1": a1,
        "gradiente_pct": g_pct,
        "p_geo": p_geo,
        "f_geo": f_geo,
        "vp": vp,
        "vf": vf,
        "resultado": resultado,
        "schedule": schedule,
    }


# =====================================================================
# 6. CONVERSOR UNIVERSAL DE TASAS
# =====================================================================
def convert_interest_rate_table(
    tasa_in: float,
    unidad_origen: str,
    tipo_origen: str = "Efectiva",
    modalidad_origen: str = "Vencida",
    dias_origen_custom: float = 360.0,
) -> dict[str, Any]:
    """Convierte cualquier tasa origen a EA y tabla equivalente en las 8 periodicidades."""
    d_orig = unit_to_days(unidad_origen, dias_origen_custom)
    m_orig = 360.0 / d_orig
    i_in = float(tasa_in)
    is_ant = str(modalidad_origen).lower().startswith("ant")

    if str(tipo_origen).lower().startswith("nom"):
        i_per_raw = i_in / m_orig
        i_per_venc = (i_per_raw / (1.0 - i_per_raw)) if is_ant else i_per_raw
        tea = ((1.0 + i_per_venc) ** m_orig) - 1.0
    else:
        i_venc = (i_in / (1.0 - i_in)) if is_ant else i_in
        tea = ((1.0 + i_venc) ** m_orig) - 1.0

    rows: list[dict[str, Any]] = []
    for u_name, u_days in TIME_UNITS.items():
        m = 360.0 / u_days
        ev = ((1.0 + tea) ** (u_days / 360.0)) - 1.0
        ea_ant = ev / (1.0 + ev)
        nom_venc = ev * m
        nom_ant = ea_ant * m
        rows.append(
            {
                "unidad": u_name,
                "dias": u_days,
                "m": m,
                "efectiva_vencida": ev,
                "efectiva_anticipada": ea_ant,
                "nominal_vencida": nom_venc,
                "nominal_anticipada": nom_ant,
            }
        )

    return {"tea": tea, "rows": rows}


# =====================================================================
# 7. TABLAS DEDICADAS DE AMORTIZACION Y CAPITALIZACION
# =====================================================================
AMORT_SYSTEMS: list[str] = [
    "Amortización Francesa (Cuota Fija)",
    "Amortización Alemana (Abono Constante a Capital)",
    "Amortización Americana (Solo Interés + Capital Final)",
    "Capitalización (Fondo hacia Meta VF)",
    "Capitalización (Aporte Periódico A)",
]


def build_custom_amort_cap_table(
    sistema: str,
    monto: float,
    tasa_input: float,
    tiempo_n: float,
    unidad_tiempo: str = "Anual",
    unidad_tasa: str = "Mensual",
    tipo_tasa: str = "Nominal",
    modalidad_pago: str = "Vencida",
    efectiva_base: str = "En unidad de la tasa (r)",
    dias_m_custom: float = 360.0,
    dias_r_custom: float = 30.0,
) -> dict[str, Any]:
    """Construye tabla contable de Amortizacion (Frances/Aleman/Americano) o Capitalizacion."""
    conv = convert_time_and_rate(
        tasa_input=tasa_input,
        tiempo_n=tiempo_n,
        unidad_tiempo=unidad_tiempo,
        unidad_tasa=unidad_tasa,
        tipo_tasa=tipo_tasa,
        modalidad_pago="Vencida",
        efectiva_base=efectiva_base,
        dias_tiempo_custom=dias_m_custom,
        dias_tasa_custom=dias_r_custom,
        is_simple=False,
    )
    n_p = max(1, min(600, int(round(conv["n_periodos"]))))
    i_p = conv["tasa_periodica"]
    is_ant = str(modalidad_pago).lower().startswith("ant")
    sys_low = sistema.lower()

    if "francesa" in sys_low:
        res = calc_annuity("A_DESDE_VP", monto, tasa_input, tiempo_n, unidad_tiempo, unidad_tasa, tipo_tasa, modalidad_pago, efectiva_base, dias_m_custom, dias_r_custom)
        rows = res["schedule"]
        tabla_tipo = "Amortización"
        vp, vf, cuota = res["vp"], res["vf"], res["cuota"]
    elif "alemana" in sys_low:
        vp = float(monto)
        amort_const = vp / n_p
        rows = []
        saldo = vp
        for k in range(1, n_p + 1):
            si = saldo
            inter = si * i_p
            pago = amort_const + inter
            sf = max(0.0, si - amort_const)
            if k == n_p and abs(sf) < 1e-4:
                sf = 0.0
            rows.append({"periodo": k, "saldo_inicial": si, "flujo": pago, "interes": inter, "amortizacion": amort_const, "saldo": sf})
            saldo = sf
        tabla_tipo = "Amortización"
        cuota = rows[0]["flujo"] if rows else 0.0
        vf = vp * ((1.0 + i_p) ** n_p)
    elif "americana" in sys_low:
        vp = float(monto)
        rows = []
        saldo = vp
        for k in range(1, n_p + 1):
            si = saldo
            inter = si * i_p
            amort = vp if k == n_p else 0.0
            pago = inter + amort
            sf = 0.0 if k == n_p else si
            rows.append({"periodo": k, "saldo_inicial": si, "flujo": pago, "interes": inter, "amortizacion": amort, "saldo": sf})
            saldo = sf
        tabla_tipo = "Amortización"
        cuota = rows[0]["flujo"] if rows else 0.0
        vf = vp * ((1.0 + i_p) ** n_p)
    elif "meta vf" in sys_low:
        res = calc_annuity("A_DESDE_VF", monto, tasa_input, tiempo_n, unidad_tiempo, unidad_tasa, tipo_tasa, modalidad_pago, efectiva_base, dias_m_custom, dias_r_custom)
        rows = res["schedule"]
        tabla_tipo = "Capitalización"
        vp, vf, cuota = res["vp"], res["vf"], res["cuota"]
    else:
        res = calc_annuity("VF", monto, tasa_input, tiempo_n, unidad_tiempo, unidad_tasa, tipo_tasa, modalidad_pago, efectiva_base, dias_m_custom, dias_r_custom)
        rows = res["schedule"]
        tabla_tipo = "Capitalización"
        vp, vf, cuota = res["vp"], res["vf"], res["cuota"]

    total_pagos = sum(r["flujo"] for r in rows)
    total_intereses = sum(r["interes"] for r in rows)
    total_amort = sum(r["amortizacion"] for r in rows)

    return {
        **conv,
        "sistema": sistema,
        "objetivo": sistema,
        "modalidad": "Anticipada" if is_ant else "Vencida",
        "tabla_tipo": tabla_tipo,
        "vp": vp,
        "vf": vf,
        "cuota": cuota,
        "total_pagos": total_pagos,
        "total_intereses": total_intereses,
        "total_amortizacion": total_amort,
        "schedule": rows,
    }
