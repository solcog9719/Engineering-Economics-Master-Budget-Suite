# -*- coding: utf-8 -*-
"""
Presupuesto Maestro Restaurante Pro — Aplicación Desktop Python + Tkinter + Matplotlib.

Migración completa del modelo Excel + VBA (PLANTILLA_2.xlsm · Restaurante La Palenquera,
Cartagena) con 8 módulos interactivos, 5 KPIs ejecutivos, soporte en 8 idiomas,
persistencia JSON y exportación profesional a Excel (.xlsx).
"""

from __future__ import annotations

import copy
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Dict, List, Optional, Tuple

import matplotlib

matplotlib.use("TkAgg")
matplotlib.rcParams["font.sans-serif"] = ["Microsoft YaHei", "Yu Gothic", "Segoe UI", "DejaVu Sans"]
matplotlib.rcParams["axes.unicode_minus"] = False
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import numpy as np

from restaurant_engine import (
    FullRestaurantModel,
    assign_ingredient_to_recipe,
    export_restaurant_excel,
    load_default_project,
    load_project_json,
    register_ingredient,
    register_product,
    run_full_model,
    save_project_json,
    sync_payroll_and_permits_to_fixed_items,
)
from restaurant_i18n import UI_LANGUAGES, load_ui_lang_pref, save_ui_lang_pref, tr


BASE_DIR = Path(__file__).resolve().parent

# Paleta visual corporativa (tema oscuro moderno)
BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
CARD_ALT = "#162032"
TEXT = "#F8FAFC"
MUTED = "#94A3B8"
BORDER = "#334155"
ACCENT = "#2563EB"
ACCENT_HI = "#1D4ED8"
CYAN = "#38BDF8"
OK = "#10B981"
WARN = "#F59E0B"
GOLD = "#FACC15"
CORAL = "#FB7185"
PURPLE = "#A78BFA"
ERR = "#EF4444"


def _fmt_m(val: float, decimals: int = 1) -> str:
    if abs(val) >= 1e9:
        return f"$ {val / 1e9:,.{decimals + 1}f} B"
    if abs(val) >= 1e6:
        return f"$ {val / 1e6:,.{decimals}f} M"
    return f"$ {val:,.0f}"


def _fmt_cop(val: float) -> str:
    return f"$ {val:,.0f}"


def _fmt_pct(val: float, decimals: int = 2) -> str:
    return f"{val * 100:,.{decimals}f}%"


def _style_ax(ax: Any, title: str = "", xlabel: str = "", ylabel: str = "") -> None:
    ax.set_facecolor(CARD)
    ax.tick_params(colors=MUTED, labelsize=8)
    for spine in ax.spines.values():
        spine.set_color(BORDER)
    ax.grid(color=BORDER, linestyle="--", linewidth=0.5, alpha=0.55)
    if title:
        ax.set_title(title, color=TEXT, fontsize=9.5, fontweight="bold", pad=8)
    if xlabel:
        ax.set_xlabel(xlabel, color=MUTED, fontsize=8)
    if ylabel:
        ax.set_ylabel(ylabel, color=MUTED, fontsize=8)


def _make_tree(parent: tk.Widget, height: int = 10) -> ttk.Treeview:
    wrap = tk.Frame(parent, bg=CARD)
    wrap.pack(fill="both", expand=True, padx=4, pady=4)
    tree = ttk.Treeview(wrap, show="headings", height=height)
    vsb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(wrap, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    wrap.rowconfigure(0, weight=1)
    wrap.columnconfigure(0, weight=1)
    return tree


def _set_tree_data(
    tree: ttk.Treeview,
    cols: List[str],
    rows: List[Tuple[Any, ...]],
    widths: Optional[Dict[str, int]] = None,
    left_cols: Optional[set] = None,
) -> None:
    tree.delete(*tree.get_children())
    tree["columns"] = cols
    left_set = left_cols or {"Nombre", "Producto", "Insumo", "Concepto", "Categoría", "Horario", "Departamento", "Cargo", "Escenario", "Tipo"}
    for c in cols:
        tree.heading(c, text=c)
        w = widths.get(c, 95) if widths else 95
        anc = "w" if c in left_set else "e"
        tree.column(c, width=w, minwidth=55, anchor=anc)
    for idx, row in enumerate(rows):
        tree.insert("", "end", iid=str(idx), values=row)


class RestaurantMasterApp(tk.Tk):
    """Aplicación de escritorio completa para Presupuesto Maestro Restaurante."""

    def __init__(self) -> None:
        super().__init__()
        self.lang_name = load_ui_lang_pref(BASE_DIR)
        self.project: Dict[str, Any] = load_default_project()
        self.model: FullRestaurantModel = run_full_model(self.project)

        self.geometry("1460x880")
        self.minsize(1180, 740)
        self.configure(bg=BG)

        self.lang_var = tk.StringVar(value=self.lang_name)
        self.status_var = tk.StringVar(value="")
        self._kpi_cards: Dict[str, Tuple[tk.Label, tk.Label]] = {}

        # Variables de control para Pestaña 1 (Productos / Insumos / Recetas)
        self.prod_filter_var = tk.StringVar(value="Todas")
        self.prod_name_var = tk.StringVar()
        self.prod_cat_var = tk.StringVar()
        self.prod_price_var = tk.StringVar(value="35000")
        self.prod_weight_var = tk.StringVar(value="0.10")
        self.ing_name_var = tk.StringVar()
        self.ing_type_var = tk.StringVar(value="directo")
        self.ing_lot_price_var = tk.StringVar(value="10000")
        self.ing_lot_units_var = tk.StringVar(value="1000")
        self.ing_unit_var = tk.StringVar(value="gramos")
        self.rec_ing_var = tk.StringVar()
        self.rec_qty_var = tk.StringVar(value="100")

        # Pestaña 2 (Demanda)
        self.dem_power_var = tk.StringVar()
        self.dem_seafood_var = tk.StringVar()
        self.dem_prob_var = tk.StringVar()
        self.dem_freq_var = tk.StringVar()
        self.dem_inf_var = tk.StringVar()
        self.dem_quota1_var = tk.StringVar()
        self.dem_quota23_var = tk.StringVar()
        self.dem_quota45_var = tk.StringVar()

        # Pestaña 3 (Nómina)
        self.pay_role_var = tk.StringVar()
        self.pay_dept_var = tk.StringVar(value="produccion")
        self.pay_sal_var = tk.StringVar(value="2000000")
        self.pay_qty_var = tk.StringVar(value="1")
        self.pay_ben_var = tk.BooleanVar(value=True)

        # Pestaña 4 (Inversiones)
        self.inv_type_var = tk.StringVar(value="activo fijo")
        self.inv_concept_var = tk.StringVar()
        self.inv_amount_var = tk.StringVar(value="10000000")
        self.inv_life_var = tk.StringVar(value="10")
        self.inv_vm_var = tk.StringVar(value="1000000")

        # Pestaña 5 (Financiamiento)
        self.fin_loan_var = tk.StringVar()
        self.fin_rate_var = tk.StringVar()
        self.fin_years_var = tk.StringVar()
        self.fin_rtype_var = tk.StringVar()
        self.fin_timing_var = tk.StringVar()

        # Pestaña 6 (COK / Impuestos)
        self.cok_var = tk.StringVar()
        self.tax_var = tk.StringVar()

        # Pestaña 8 (Escenarios)
        self.sc_name_var = tk.StringVar(value="Optimista")
        self.sc_prob_var = tk.StringVar(value="70")
        self.sc_q1_var = tk.StringVar(value="13")
        self.sc_q2_var = tk.StringVar(value="13")
        self.sc_q3_var = tk.StringVar(value="15")
        self.sc_q4_var = tk.StringVar(value="15")
        self.sc_q5_var = tk.StringVar(value="16")
        self.sc_tg_var = tk.StringVar(value="4.0")

        self._configure_styles()
        self._build_ui()
        self._sync_forms_from_project()
        self.recalculate_all()

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background=BG)
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background=CARD,
            foreground=MUTED,
            padding=[12, 7],
            font=("Segoe UI", 9, "bold"),
            borderwidth=0,
        )
        style.map("TNotebook.Tab", background=[("selected", ACCENT)], foreground=[("selected", TEXT)])
        style.configure(
            "Treeview",
            background=CARD,
            fieldbackground=CARD,
            foreground=TEXT,
            rowheight=23,
            borderwidth=0,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background=PANEL,
            foreground=CYAN,
            font=("Segoe UI", 9, "bold"),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", TEXT)])

    # -----------------------------------------------------------------------
    # Construcción de interfaz principal
    # -----------------------------------------------------------------------
    def _build_ui(self) -> None:
        for child in self.winfo_children():
            child.destroy()

        self.title(tr(self.lang_name, "win_title"))

        # Encabezado superior
        hdr = tk.Frame(self, bg=PANEL, padx=16, pady=10)
        hdr.pack(fill="x")

        left_h = tk.Frame(hdr, bg=PANEL)
        left_h.pack(side="left")
        tk.Label(left_h, text=tr(self.lang_name, "app_title"), bg=PANEL, fg=TEXT, font=("Segoe UI", 15, "bold")).pack(anchor="w")
        meta = self.project.get("meta", {})
        tk.Label(
            left_h,
            text=f"{meta.get('restaurant_name', 'RESTAURANTE')} · {meta.get('city', 'Cartagena')} · {meta.get('horizon_years', 5)} Años",
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        right_h = tk.Frame(hdr, bg=PANEL)
        right_h.pack(side="right")
        for key, col, cmd in [
            ("btn_load", ACCENT, self._on_load_json),
            ("btn_save", "#0EA5E9", self._on_save_json),
            ("btn_reset", "#334155", self._on_reset_default),
            ("btn_export", OK, self._on_export_excel),
            ("btn_recalc", WARN, self._on_recalc_button),
        ]:
            fg_col = "#0F172A" if col in (OK, WARN) else "#FFFFFF"
            tk.Button(
                right_h,
                text=tr(self.lang_name, key),
                bg=col,
                fg=fg_col,
                relief="flat",
                padx=10,
                pady=6,
                font=("Segoe UI", 9, "bold"),
                cursor="hand2",
                command=cmd,
            ).pack(side="left", padx=3)

        tk.Label(right_h, text=tr(self.lang_name, "lbl_lang"), bg=PANEL, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(10, 4))
        lang_cb = ttk.Combobox(right_h, textvariable=self.lang_var, values=list(UI_LANGUAGES.keys()), state="readonly", width=11)
        lang_cb.pack(side="left")
        lang_cb.bind("<<ComboboxSelected>>", self._on_language_change)

        # Strip de 5 KPIs ejecutivos
        kpi_strip = tk.Frame(self, bg=BG, padx=16, pady=8)
        kpi_strip.pack(fill="x")
        self._kpi_cards.clear()
        kpi_specs = [
            ("vpn", tr(self.lang_name, "kpi_vpn"), OK),
            ("tir", tr(self.lang_name, "kpi_tir"), GOLD),
            ("sales", tr(self.lang_name, "kpi_sales"), CYAN),
            ("inv", tr(self.lang_name, "kpi_inv"), WARN),
            ("pe", tr(self.lang_name, "kpi_pe"), CORAL),
        ]
        for idx, (k, title_t, accent_c) in enumerate(kpi_specs):
            kpi_strip.columnconfigure(idx, weight=1, uniform="rest_kpis")
            card = tk.Frame(kpi_strip, bg=CARD, padx=12, pady=8, highlightbackground=BORDER, highlightthickness=1)
            card.grid(row=0, column=idx, sticky="nsew", padx=(0 if idx == 0 else 5, 0 if idx == 4 else 5))
            tk.Frame(card, bg=accent_c, height=3).pack(fill="x", pady=(0, 5))
            tk.Label(card, text=title_t, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
            lbl_v = tk.Label(card, text="--", bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"))
            lbl_v.pack(anchor="w", pady=(2, 1))
            lbl_s = tk.Label(card, text="--", bg=CARD, fg=accent_c, font=("Consolas", 8))
            lbl_s.pack(anchor="w")
            self._kpi_cards[k] = (lbl_v, lbl_s)

        # Notebook de 8 módulos
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=16, pady=(2, 6))
        t_names = tr(self.lang_name, "tabs")

        self.tab_cat = tk.Frame(self.notebook, bg=BG)
        self.tab_sales = tk.Frame(self.notebook, bg=BG)
        self.tab_fixed = tk.Frame(self.notebook, bg=BG)
        self.tab_inv = tk.Frame(self.notebook, bg=BG)
        self.tab_fin = tk.Frame(self.notebook, bg=BG)
        self.tab_eeff = tk.Frame(self.notebook, bg=BG)
        self.tab_pe = tk.Frame(self.notebook, bg=BG)
        self.tab_scen = tk.Frame(self.notebook, bg=BG)

        for tab, nm in zip(
            [self.tab_cat, self.tab_sales, self.tab_fixed, self.tab_inv, self.tab_fin, self.tab_eeff, self.tab_pe, self.tab_scen],
            t_names,
        ):
            self.notebook.add(tab, text=nm)

        self._build_tab_catalog()
        self._build_tab_sales()
        self._build_tab_fixed()
        self._build_tab_investments()
        self._build_tab_financing()
        self._build_tab_statements()
        self._build_tab_breakeven()
        self._build_tab_scenarios()

        footer = tk.Frame(self, bg=PANEL, padx=16, pady=6)
        footer.pack(fill="x", side="bottom")
        tk.Label(footer, textvariable=self.status_var, bg=PANEL, fg=CYAN, font=("Segoe UI", 9, "bold")).pack(side="left")

    # -----------------------------------------------------------------------
    # Pestaña 1: Productos, Insumos & Recetas
    # -----------------------------------------------------------------------
    def _build_tab_catalog(self) -> None:
        top_forms = tk.Frame(self.tab_cat, bg=CARD_ALT, padx=10, pady=8, highlightbackground=BORDER, highlightthickness=1)
        top_forms.pack(fill="x", pady=(6, 6))

        # Filtro + Producto
        r1 = tk.Frame(top_forms, bg=CARD_ALT)
        r1.pack(fill="x", pady=2)
        tk.Label(r1, text="Categoría:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        cats = ["Todas"] + [c["name"] for c in self.project.get("categories", [])]
        self._cb_cat_filter = ttk.Combobox(r1, textvariable=self.prod_filter_var, values=cats, state="readonly", width=22)
        self._cb_cat_filter.pack(side="left", padx=(4, 12))
        self._cb_cat_filter.bind("<<ComboboxSelected>>", lambda _e: self._refresh_catalog_tables())

        tk.Label(r1, text="Plato:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Entry(r1, textvariable=self.prod_name_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=26).pack(side="left", padx=4, ipady=2)
        tk.Label(r1, text="Tipo:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        ttk.Combobox(r1, textvariable=self.prod_cat_var, values=[c["name"] for c in self.project.get("categories", [])], state="readonly", width=18).pack(side="left", padx=4)
        tk.Label(r1, text="Precio:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Entry(r1, textvariable=self.prod_price_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=9, justify="right").pack(side="left", padx=4, ipady=2)
        tk.Label(r1, text="Peso %:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Entry(r1, textvariable=self.prod_weight_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=6, justify="right").pack(side="left", padx=4, ipady=2)
        tk.Button(r1, text="Registrar / Editar Plato", bg=ACCENT, fg="#FFFFFF", relief="flat", padx=9, pady=3, font=("Segoe UI", 8, "bold"), cursor="hand2", command=self._on_register_product).pack(side="left", padx=6)

        # Insumo + Asignar a Receta
        r2 = tk.Frame(top_forms, bg=CARD_ALT)
        r2.pack(fill="x", pady=(6, 2))
        tk.Label(r2, text="Insumo:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Entry(r2, textvariable=self.ing_name_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=20).pack(side="left", padx=4, ipady=2)
        ttk.Combobox(r2, textvariable=self.ing_type_var, values=["directo", "indirecto"], state="readonly", width=9).pack(side="left", padx=3)
        tk.Label(r2, text="Lote $:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Entry(r2, textvariable=self.ing_lot_price_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=8, justify="right").pack(side="left", padx=3, ipady=2)
        tk.Label(r2, text="Uds:", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Entry(r2, textvariable=self.ing_lot_units_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=6, justify="right").pack(side="left", padx=3, ipady=2)
        tk.Entry(r2, textvariable=self.ing_unit_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=8).pack(side="left", padx=3, ipady=2)
        tk.Button(r2, text="Guardar Insumo", bg="#0EA5E9", fg="#FFFFFF", relief="flat", padx=8, pady=3, font=("Segoe UI", 8, "bold"), cursor="hand2", command=self._on_register_ingredient).pack(side="left", padx=(4, 12))

        tk.Label(r2, text="Asignar a receta:", bg=CARD_ALT, fg=GOLD, font=("Segoe UI", 8, "bold")).pack(side="left")
        self._cb_rec_ing = ttk.Combobox(r2, textvariable=self.rec_ing_var, values=sorted(i["name"] for i in self.project.get("ingredients", [])), width=18)
        self._cb_rec_ing.pack(side="left", padx=4)
        tk.Entry(r2, textvariable=self.rec_qty_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=6, justify="right").pack(side="left", padx=3, ipady=2)
        tk.Button(r2, text="+ Asignar", bg=OK, fg="#0F172A", relief="flat", padx=8, pady=3, font=("Segoe UI", 8, "bold"), cursor="hand2", command=self._on_assign_recipe).pack(side="left", padx=3)

        body = tk.Frame(self.tab_cat, bg=BG)
        body.pack(fill="both", expand=True)

        left = tk.Frame(body, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))
        tk.Label(left, text="Catálogo de Productos y Costeo Variable", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_prods = _make_tree(left, height=16)
        self.tree_prods.bind("<<TreeviewSelect>>", self._on_product_selected)

        right = tk.Frame(body, bg=BG, width=540)
        right.pack(side="right", fill="both")
        right.pack_propagate(False)

        rec_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        rec_box.pack(fill="x", pady=(0, 6))
        rec_hdr = tk.Frame(rec_box, bg=PANEL, padx=10, pady=5)
        rec_hdr.pack(fill="x")
        self.lbl_recipe_title = tk.Label(rec_hdr, text="Receta del Plato Seleccionado", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"))
        self.lbl_recipe_title.pack(side="left")
        tk.Button(rec_hdr, text="Quitar insumo", bg=ERR, fg="#FFFFFF", relief="flat", padx=7, pady=2, font=("Segoe UI", 8, "bold"), cursor="hand2", command=self._on_remove_recipe_item).pack(side="right")
        self.tree_recipe = _make_tree(rec_box, height=6)

        chart_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        chart_box.pack(fill="both", expand=True)
        self.fig_cat = Figure(figsize=(5.2, 3.0), dpi=96, facecolor=CARD)
        self.ax_cat = self.fig_cat.add_subplot(111)
        self.canvas_cat = FigureCanvasTkAgg(self.fig_cat, master=chart_box)
        self.canvas_cat.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

    # -----------------------------------------------------------------------
    # Pestaña 2: Demanda Turística & Ventas
    # -----------------------------------------------------------------------
    def _build_tab_sales(self) -> None:
        left = tk.Frame(self.tab_sales, bg=CARD, width=370, highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="y", padx=(0, 8), pady=6)
        left.pack_propagate(False)

        tk.Label(left, text="Variables de Demanda Turística (Cartagena)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=7, anchor="w").pack(fill="x")
        frm = tk.Frame(left, bg=CARD, padx=12, pady=10)
        frm.pack(fill="x")

        fields = [
            ("Capacidad adquisitiva (%):", self.dem_power_var),
            ("Consumen comida de mar (%):", self.dem_seafood_var),
            ("Probabilidad usar servicio (%):", self.dem_prob_var),
            ("Cuota mercado Año 1 (%):", self.dem_quota1_var),
            ("Cuota mercado Años 2-3 (%):", self.dem_quota23_var),
            ("Cuota mercado Años 4-5 (%):", self.dem_quota45_var),
            ("Frecuencia consumo / año:", self.dem_freq_var),
            ("Inflación anual esperada (%):", self.dem_inf_var),
        ]
        for idx, (lbl_t, var) in enumerate(fields):
            tk.Label(frm, text=lbl_t, bg=CARD, fg=MUTED, font=("Segoe UI", 9)).grid(row=idx, column=0, sticky="w", pady=4)
            tk.Entry(frm, textvariable=var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right", font=("Consolas", 9)).grid(row=idx, column=1, sticky="e", padx=(8, 0), pady=4, ipady=2)
        frm.columnconfigure(0, weight=1)

        tk.Button(left, text="Aplicar y Proyectar Ventas", bg=OK, fg="#0F172A", relief="flat", padx=12, pady=7, font=("Segoe UI", 9, "bold"), cursor="hand2", command=self._on_apply_sales_params).pack(fill="x", padx=12, pady=8)

        tk.Label(left, text="Precios Ponderados por Categoría", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x", pady=(6, 0))
        self.tree_cat_pricing = _make_tree(left, height=10)

        right = tk.Frame(self.tab_sales, bg=BG)
        right.pack(side="right", fill="both", expand=True, pady=6)

        ch_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        ch_box.pack(fill="both", expand=True, pady=(0, 8))
        self.fig_sales = Figure(figsize=(7.0, 3.2), dpi=96, facecolor=CARD)
        self.ax_sales = self.fig_sales.add_subplot(111)
        self.canvas_sales = FigureCanvasTkAgg(self.fig_sales, master=ch_box)
        self.canvas_sales.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        tbl_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        tbl_box.pack(fill="both", expand=True)
        tk.Label(tbl_box, text="Proyección 5 Años — Embudo Turístico, Platos e Ingresos", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_demand = _make_tree(tbl_box, height=8)

    # -----------------------------------------------------------------------
    # Pestaña 3: Costos Fijos, Nómina & Permisos
    # -----------------------------------------------------------------------
    def _build_tab_fixed(self) -> None:
        left = tk.Frame(self.tab_fixed, bg=BG)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=6)

        pay_box = tk.Frame(left, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        pay_box.pack(fill="both", expand=True, pady=(0, 8))

        p_hdr = tk.Frame(pay_box, bg=PANEL, padx=10, pady=6)
        p_hdr.pack(fill="x")
        self.lbl_payroll_hdr = tk.Label(p_hdr, text="Nómina Mensual y Factor Prestacional", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"))
        self.lbl_payroll_hdr.pack(side="left")
        tk.Button(p_hdr, text="Sincronizar Nómina y Permisos", bg=OK, fg="#0F172A", relief="flat", padx=9, pady=3, font=("Segoe UI", 8, "bold"), cursor="hand2", command=self._on_sync_fixed).pack(side="right")

        p_edit = tk.Frame(pay_box, bg=CARD_ALT, padx=8, pady=6)
        p_edit.pack(fill="x")
        tk.Entry(p_edit, textvariable=self.pay_role_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=22).pack(side="left", padx=3, ipady=2)
        ttk.Combobox(p_edit, textvariable=self.pay_dept_var, values=["produccion", "ventas", "administracion"], state="readonly", width=13).pack(side="left", padx=3)
        tk.Entry(p_edit, textvariable=self.pay_sal_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right").pack(side="left", padx=3, ipady=2)
        tk.Entry(p_edit, textvariable=self.pay_qty_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=4, justify="right").pack(side="left", padx=3, ipady=2)
        tk.Checkbutton(p_edit, text="Prest.", variable=self.pay_ben_var, bg=CARD_ALT, fg=TEXT, selectcolor=CARD).pack(side="left", padx=3)
        tk.Button(p_edit, text="Guardar Cargo", bg=ACCENT, fg="#FFFFFF", relief="flat", padx=8, pady=3, font=("Segoe UI", 8, "bold"), cursor="hand2", command=self._on_save_payroll).pack(side="left", padx=4)

        self.tree_payroll = _make_tree(pay_box, height=7)
        self.tree_payroll.bind("<<TreeviewSelect>>", self._on_payroll_select)

        fix_box = tk.Frame(left, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        fix_box.pack(fill="both", expand=True)
        tk.Label(fix_box, text="Estructura Maestra de Costos y Gastos Fijos (Año 1)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_fixed = _make_tree(fix_box, height=8)

        right = tk.Frame(self.tab_fixed, bg=CARD, width=480, highlightbackground=BORDER, highlightthickness=1)
        right.pack(side="right", fill="both", pady=6)
        right.pack_propagate(False)
        self.fig_fixed = Figure(figsize=(4.8, 5.2), dpi=96, facecolor=CARD)
        self.ax_fixed = self.fig_fixed.add_subplot(111)
        self.canvas_fixed = FigureCanvasTkAgg(self.fig_fixed, master=right)
        self.canvas_fixed.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

    # -----------------------------------------------------------------------
    # Pestaña 4: Inversiones, 12 Meses & Capital de Trabajo
    # -----------------------------------------------------------------------
    def _build_tab_investments(self) -> None:
        top = tk.Frame(self.tab_inv, bg=BG)
        top.pack(fill="both", expand=True, pady=(6, 6))

        inv_box = tk.Frame(top, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        inv_box.pack(side="left", fill="both", expand=True, padx=(0, 8))
        tk.Label(inv_box, text="Inversión Inicial (Fijos, Intangibles, Diferidos)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")

        i_bar = tk.Frame(inv_box, bg=CARD_ALT, padx=8, pady=5)
        i_bar.pack(fill="x")
        ttk.Combobox(i_bar, textvariable=self.inv_type_var, values=["activo fijo", "activo intangible", "activo diferido"], state="readonly", width=15).pack(side="left", padx=2)
        tk.Entry(i_bar, textvariable=self.inv_concept_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=18).pack(side="left", padx=2, ipady=2)
        tk.Entry(i_bar, textvariable=self.inv_amount_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right").pack(side="left", padx=2, ipady=2)
        tk.Entry(i_bar, textvariable=self.inv_life_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=4, justify="right").pack(side="left", padx=2, ipady=2)
        tk.Entry(i_bar, textvariable=self.inv_vm_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right").pack(side="left", padx=2, ipady=2)
        tk.Button(i_bar, text="Guardar", bg=ACCENT, fg="#FFFFFF", relief="flat", padx=8, pady=3, font=("Segoe UI", 8, "bold"), cursor="hand2", command=self._on_save_investment).pack(side="left", padx=4)

        self.tree_inv = _make_tree(inv_box, height=8)
        self.tree_inv.bind("<<TreeviewSelect>>", self._on_inv_select)

        ch_box = tk.Frame(top, bg=CARD, width=560, highlightbackground=BORDER, highlightthickness=1)
        ch_box.pack(side="right", fill="both")
        ch_box.pack_propagate(False)
        self.fig_monthly = Figure(figsize=(5.5, 3.2), dpi=96, facecolor=CARD)
        self.ax_monthly = self.fig_monthly.add_subplot(111)
        self.canvas_monthly = FigureCanvasTkAgg(self.fig_monthly, master=ch_box)
        self.canvas_monthly.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        bot = tk.Frame(self.tab_inv, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        bot.pack(fill="both", expand=True, pady=(0, 6))
        self.lbl_wc_title = tk.Label(bot, text="Flujo Mensual Año 1 (Estacionalidad) y Capital de Trabajo", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w")
        self.lbl_wc_title.pack(fill="x")
        self.tree_monthly = _make_tree(bot, height=7)

    # -----------------------------------------------------------------------
    # Pestaña 5: Financiamiento & Deuda
    # -----------------------------------------------------------------------
    def _build_tab_financing(self) -> None:
        left = tk.Frame(self.tab_fin, bg=CARD, width=360, highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="y", padx=(0, 8), pady=6)
        left.pack_propagate(False)

        tk.Label(left, text="Parámetros del Financiamiento", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=7, anchor="w").pack(fill="x")
        frm = tk.Frame(left, bg=CARD, padx=12, pady=10)
        frm.pack(fill="x")
        for idx, (lbl_t, widget) in enumerate([
            ("Monto Préstamo ($):", tk.Entry(frm, textvariable=self.fin_loan_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=14, justify="right")),
            ("Tasa Nominal Anual (%):", tk.Entry(frm, textvariable=self.fin_rate_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=14, justify="right")),
            ("Plazo (Años):", tk.Entry(frm, textvariable=self.fin_years_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=14, justify="right")),
            ("Tipo de tasa:", ttk.Combobox(frm, textvariable=self.fin_rtype_var, values=["Nominal", "Efectiva"], state="readonly", width=12)),
            ("Momento de pago:", ttk.Combobox(frm, textvariable=self.fin_timing_var, values=["Vencida", "Anticipada"], state="readonly", width=12)),
        ]):
            tk.Label(frm, text=lbl_t, bg=CARD, fg=MUTED, font=("Segoe UI", 9)).grid(row=idx, column=0, sticky="w", pady=5)
            widget.grid(row=idx, column=1, sticky="e", pady=5)
        frm.columnconfigure(0, weight=1)

        tk.Button(left, text="Recalcular Préstamo", bg=ACCENT, fg="#FFFFFF", relief="flat", padx=10, pady=7, font=("Segoe UI", 9, "bold"), cursor="hand2", command=self._on_apply_financing).pack(fill="x", padx=12, pady=6)

        self.lbl_fin_struct = tk.Label(left, text="--", bg=CARD_ALT, fg=CYAN, font=("Consolas", 9), justify="left", padx=12, pady=10, anchor="w")
        self.lbl_fin_struct.pack(fill="x", padx=12, pady=8)

        tk.Label(left, text="Amortización Anual Consolidada", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_amort_yr = _make_tree(left, height=6)

        right = tk.Frame(self.tab_fin, bg=BG)
        right.pack(side="right", fill="both", expand=True, pady=6)

        ch_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        ch_box.pack(fill="both", expand=True, pady=(0, 8))
        self.fig_loan = Figure(figsize=(6.8, 3.0), dpi=96, facecolor=CARD)
        self.ax_loan = self.fig_loan.add_subplot(111)
        self.canvas_loan = FigureCanvasTkAgg(self.fig_loan, master=ch_box)
        self.canvas_loan.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        tbl_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        tbl_box.pack(fill="both", expand=True)
        tk.Label(tbl_box, text="Tabla de Amortización Mensual (60 Cuotas)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_amort_mo = _make_tree(tbl_box, height=8)

    # -----------------------------------------------------------------------
    # Pestaña 6: Estados Financieros & Valoración
    # -----------------------------------------------------------------------
    def _build_tab_statements(self) -> None:
        bar = tk.Frame(self.tab_eeff, bg=CARD_ALT, padx=12, pady=6, highlightbackground=BORDER, highlightthickness=1)
        bar.pack(fill="x", pady=(6, 6))
        tk.Label(bar, text="COK / WACC (%):", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        tk.Entry(bar, textvariable=self.cok_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=7, justify="right").pack(side="left", padx=(4, 14), ipady=2)
        tk.Label(bar, text="Impuesto Renta (%):", bg=CARD_ALT, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        tk.Entry(bar, textvariable=self.tax_var, bg=CARD, fg=TEXT, insertbackground=TEXT, relief="flat", width=7, justify="right").pack(side="left", padx=(4, 14), ipady=2)
        tk.Button(bar, text="Proyectar Estados Financieros", bg=OK, fg="#0F172A", relief="flat", padx=12, pady=4, font=("Segoe UI", 9, "bold"), cursor="hand2", command=self._on_apply_eeff_params).pack(side="left")

        charts = tk.Frame(self.tab_eeff, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        charts.pack(fill="both", expand=True, pady=(0, 8))
        self.fig_eeff = Figure(figsize=(11.0, 3.0), dpi=96, facecolor=CARD)
        self.ax_pyg = self.fig_eeff.add_subplot(121)
        self.ax_fc = self.fig_eeff.add_subplot(122)
        self.canvas_eeff = FigureCanvasTkAgg(self.fig_eeff, master=charts)
        self.canvas_eeff.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        bot = tk.Frame(self.tab_eeff, bg=BG)
        bot.pack(fill="both", expand=True, pady=(0, 6))

        p_box = tk.Frame(bot, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        p_box.pack(side="left", fill="both", expand=True, padx=(0, 6))
        tk.Label(p_box, text="Estado de Resultados Proyectado (Años 1–5)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_pyg = _make_tree(p_box, height=11)

        f_box = tk.Frame(bot, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        f_box.pack(side="right", fill="both", expand=True)
        tk.Label(f_box, text="Flujo de Caja Proyectado (Años 0–5)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_fc = _make_tree(f_box, height=11)

    # -----------------------------------------------------------------------
    # Pestaña 7: Punto de Equilibrio (CVU)
    # -----------------------------------------------------------------------
    def _build_tab_breakeven(self) -> None:
        left = tk.Frame(self.tab_pe, bg=BG, width=560)
        left.pack(side="left", fill="both", padx=(0, 8), pady=6)
        left.pack_propagate(False)

        top_l = tk.Frame(left, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        top_l.pack(fill="x", pady=(0, 8))
        tk.Label(top_l, text="Resumen Punto de Equilibrio Operativo (EBIT = 0)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.lbl_pe_box = tk.Label(top_l, text="--", bg=CARD, fg=GOLD, font=("Consolas", 9, "bold"), justify="left", padx=12, pady=8, anchor="w")
        self.lbl_pe_box.pack(fill="x")

        mix_box = tk.Frame(left, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        mix_box.pack(fill="both", expand=True)
        tk.Label(mix_box, text="Distribución de Equilibrio por Categoría y Horario", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_pe_mix = _make_tree(mix_box, height=12)

        right = tk.Frame(self.tab_pe, bg=BG)
        right.pack(side="right", fill="both", expand=True, pady=6)

        ch_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        ch_box.pack(fill="both", expand=True, pady=(0, 8))
        self.fig_cvu = Figure(figsize=(6.4, 3.2), dpi=96, facecolor=CARD)
        self.ax_cvu = self.fig_cvu.add_subplot(111)
        self.canvas_cvu = FigureCanvasTkAgg(self.fig_cvu, master=ch_box)
        self.canvas_cvu.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        cvu_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        cvu_box.pack(fill="both", expand=True)
        tk.Label(cvu_box, text="Análisis Costo - Volumen - Utilidad (CVU)", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_cvu = _make_tree(cvu_box, height=8)

    # -----------------------------------------------------------------------
    # Pestaña 8: Simulador de Escenarios
    # -----------------------------------------------------------------------
    def _build_tab_scenarios(self) -> None:
        left = tk.Frame(self.tab_scen, bg=CARD, width=360, highlightbackground=BORDER, highlightthickness=1)
        left.pack(side="left", fill="y", padx=(0, 8), pady=6)
        left.pack_propagate(False)

        tk.Label(left, text="Editor de Escenarios", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=7, anchor="w").pack(fill="x")
        frm = tk.Frame(left, bg=CARD, padx=12, pady=10)
        frm.pack(fill="x")
        for idx, (lbl_t, w_wid) in enumerate([
            ("Nombre Escenario:", ttk.Combobox(frm, textvariable=self.sc_name_var, values=["Optimista", "Base", "Pesimista", "Personalizado"], width=15)),
            ("Probabilidad (%):", tk.Entry(frm, textvariable=self.sc_prob_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right")),
            ("Cuota Año 1 (%):", tk.Entry(frm, textvariable=self.sc_q1_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right")),
            ("Cuota Año 2 (%):", tk.Entry(frm, textvariable=self.sc_q2_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right")),
            ("Cuota Año 3 (%):", tk.Entry(frm, textvariable=self.sc_q3_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right")),
            ("Cuota Año 4 (%):", tk.Entry(frm, textvariable=self.sc_q4_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right")),
            ("Cuota Año 5 (%):", tk.Entry(frm, textvariable=self.sc_q5_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right")),
            ("Crec. Anual Inflación (%):", tk.Entry(frm, textvariable=self.sc_tg_var, bg=PANEL, fg=TEXT, insertbackground=TEXT, relief="flat", width=10, justify="right")),
        ]):
            tk.Label(frm, text=lbl_t, bg=CARD, fg=MUTED, font=("Segoe UI", 9)).grid(row=idx, column=0, sticky="w", pady=4)
            w_wid.grid(row=idx, column=1, sticky="e", pady=4)
        frm.columnconfigure(0, weight=1)

        tk.Button(left, text="Guardar / Actualizar Escenario", bg=OK, fg="#0F172A", relief="flat", padx=12, pady=7, font=("Segoe UI", 9, "bold"), cursor="hand2", command=self._on_save_scenario).pack(fill="x", padx=12, pady=8)

        self.lbl_weighted_vpn = tk.Label(left, text="--", bg=CARD_ALT, fg=GOLD, font=("Consolas", 10, "bold"), justify="left", padx=12, pady=12, anchor="w")
        self.lbl_weighted_vpn.pack(fill="x", padx=12, pady=8)

        right = tk.Frame(self.tab_scen, bg=BG)
        right.pack(side="right", fill="both", expand=True, pady=6)

        tbl_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        tbl_box.pack(fill="x", pady=(0, 8))
        tk.Label(tbl_box, text="Resumen Comparativo de Escenarios", bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold"), padx=10, pady=6, anchor="w").pack(fill="x")
        self.tree_scenarios = _make_tree(tbl_box, height=5)
        self.tree_scenarios.bind("<<TreeviewSelect>>", self._on_scenario_select)

        ch_box = tk.Frame(right, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        ch_box.pack(fill="both", expand=True)
        self.fig_scen = Figure(figsize=(6.8, 3.6), dpi=96, facecolor=CARD)
        self.ax_scen = self.fig_scen.add_subplot(111)
        self.canvas_scen = FigureCanvasTkAgg(self.fig_scen, master=ch_box)
        self.canvas_scen.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

    # -----------------------------------------------------------------------
    # Sincronización Formularios <-> Modelo y Recálculo Total
    # -----------------------------------------------------------------------
    def _sync_forms_from_project(self) -> None:
        d = self.project.get("demand", {})
        self.dem_power_var.set(f"{float(d.get('purchasing_power_pct', 0.85)) * 100:.1f}")
        self.dem_seafood_var.set(f"{float(d.get('seafood_preference_pct', 0.75)) * 100:.1f}")
        self.dem_prob_var.set(f"{float(d.get('service_probability_pct', 0.30)) * 100:.1f}")
        ms = d.get("market_shares", [0.13, 0.14, 0.14, 0.15, 0.15])
        self.dem_quota1_var.set(f"{float(ms[0]) * 100:.1f}")
        self.dem_quota23_var.set(f"{float(ms[1]) * 100:.1f}")
        self.dem_quota45_var.set(f"{float(ms[-1]) * 100:.1f}")
        self.dem_freq_var.set(f"{float(d.get('frequency_per_year', 5.0)):.1f}")
        self.dem_inf_var.set(f"{float(self.project['meta'].get('inflation_rate', 0.04)) * 100:.1f}")

        fin = self.project.get("financing", {})
        self.fin_loan_var.set(f"{float(fin.get('loan_amount', 300000000)):.0f}")
        self.fin_rate_var.set(f"{float(fin.get('nominal_rate', 0.40)) * 100:.2f}")
        self.fin_years_var.set(f"{int(fin.get('years', 5))}")
        self.fin_rtype_var.set(str(fin.get("rate_type", "Nominal")))
        self.fin_timing_var.set(str(fin.get("payment_timing", "Vencida")))

        self.cok_var.set(f"{float(self.project['meta'].get('cok', 0.20)) * 100:.2f}")
        self.tax_var.set(f"{float(self.project['meta'].get('tax_rate', 0.35)) * 100:.1f}")

    def recalculate_all(self) -> None:
        self.model = run_full_model(self.project)
        m = self.model
        vk = m.valuation_kpis

        # KPI Cards
        self._kpi_cards["vpn"][0].configure(text=_fmt_m(vk["vpn"], 2))
        self._kpi_cards["vpn"][1].configure(text=f"COK {_fmt_pct(vk['cok'], 1)} · Esc. Pond. {_fmt_m(m.weighted_vpn, 1)}")
        pb_txt = f"{vk['payback']:.2f} a" if np.isfinite(vk["payback"]) else "N/A"
        self._kpi_cards["tir"][0].configure(text=_fmt_pct(vk["tir"], 2))
        self._kpi_cards["tir"][1].configure(text=f"B/C {vk['beneficio_costo']:.2f} · Payback {pb_txt}")

        y1_dem = m.demand_summary["yearly_rows"][0]
        self._kpi_cards["sales"][0].configure(text=_fmt_m(m.revenues[0], 1))
        self._kpi_cards["sales"][1].configure(text=f"{y1_dem['objetivo']:,} clientes · Ticket {_fmt_cop(y1_dem['ticket_anual_cliente'])}")

        cap0 = abs(m.investment_cashflow[0]["total"])
        self._kpi_cards["inv"][0].configure(text=_fmt_m(cap0, 1))
        self._kpi_cards["inv"][1].configure(text=f"CAPEX {_fmt_m(m.investment_summary['total_inv'], 1)} · CT {_fmt_m(m.working_capital['wc0'], 1)}")

        pe = m.break_even
        self._kpi_cards["pe"][0].configure(text=f"{pe['eq_clients']:,.0f} clientes")
        self._kpi_cards["pe"][1].configure(text=f"Ventas {_fmt_m(pe['eq_sales'], 1)} · MC {_fmt_pct(pe['mc_ratio'], 1)}")

        self._refresh_catalog_tables()
        self._refresh_sales_views()
        self._refresh_fixed_views()
        self._refresh_investment_views()
        self._refresh_financing_views()
        self._refresh_statements_views()
        self._refresh_breakeven_views()
        self._refresh_scenarios_views()

        self.status_var.set(
            tr(
                self.lang_name,
                "status_ready",
                prods=len(m.products_evaluated),
                ings=len(m.ingredients_evaluated),
                emps=m.payroll_summary["total_employees"],
                vpn=_fmt_m(vk["vpn"], 2),
            )
        )

    # -----------------------------------------------------------------------
    # Actualizadores de Tablas y Gráficos por Pestaña
    # -----------------------------------------------------------------------
    def _refresh_catalog_tables(self) -> None:
        m = self.model
        flt = self.prod_filter_var.get().strip().lower()
        rows = []
        for p in m.products_evaluated:
            if flt not in ("", "todas") and p["category"] != flt:
                continue
            rows.append((
                p["id"],
                p["name"],
                p["category"],
                _fmt_cop(p["price"]),
                _fmt_cop(p["direct_cost"]),
                _fmt_cop(p["indirect_cost"]),
                _fmt_cop(p["total_cost"]),
                _fmt_pct(p["margin_pct"], 1),
            ))
        _set_tree_data(
            self.tree_prods,
            ["ID", "Producto", "Categoría", "Precio", "C.Directo", "C.Indirecto", "C.Total", "Margen %"],
            rows,
            {"ID": 40, "Producto": 240, "Categoría": 135},
            {"Producto", "Categoría"},
        )
        self._cb_rec_ing.configure(values=sorted(i["name"] for i in self.project.get("ingredients", [])))

        if m.products_evaluated:
            sel_name = self.prod_name_var.get().strip().lower()
            target = next((p for p in m.products_evaluated if p["name"].lower() == sel_name), m.products_evaluated[0])
            self._populate_recipe_tree(target)

        ax = self.ax_cat
        ax.clear()
        cs = [c for c in m.category_summary if c["weighted_price"] > 0]
        labels = [c["name"][:14] for c in cs]
        y = np.arange(len(cs))
        prices_k = [c["weighted_price"] / 1000.0 for c in cs]
        costs_k = [c["weighted_cost"] / 1000.0 for c in cs]
        ax.barh(y - 0.18, prices_k, height=0.35, color=CYAN, label="Precio ($k)")
        ax.barh(y + 0.18, costs_k, height=0.35, color=CORAL, label="Costo ($k)")
        ax.set_yticks(y)
        ax.set_yticklabels(labels, color=TEXT, fontsize=7.5)
        ax.invert_yaxis()
        _style_ax(ax, title=tr(self.lang_name, "ch_margins"), xlabel="$ Miles COP")
        ax.legend(fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)
        self.fig_cat.tight_layout()
        self.canvas_cat.draw_idle()

    def _populate_recipe_tree(self, prod: Dict[str, Any]) -> None:
        self.lbl_recipe_title.configure(text=f"Receta: {prod['name']} (CV: {_fmt_cop(prod['total_cost'])})")
        r_rows = [
            (it["ingredient"], f"{it['qty']:,.1f}", it["unit"], _fmt_cop(it["unit_price"]), _fmt_cop(it["total_cost"]), it["type"])
            for it in prod["recipe"]
        ]
        _set_tree_data(
            self.tree_recipe,
            ["Insumo", "Cant.", "Unidad", "P.Unit", "Total", "Tipo"],
            r_rows,
            {"Insumo": 170, "Cant.": 60, "Unidad": 70, "Tipo": 65},
            {"Insumo", "Unidad", "Tipo"},
        )

    def _refresh_sales_views(self) -> None:
        m = self.model
        c_rows = [
            (c["name"], c["schedule"], _fmt_cop(c["weighted_price"]), _fmt_cop(c["effective_price"]), _fmt_cop(c["effective_cost"]))
            for c in m.category_summary
        ]
        _set_tree_data(self.tree_cat_pricing, ["Categoría", "Horario", "P.Base", "P.Efectivo", "C.Efectivo"], c_rows, {"Categoría": 135, "Horario": 85}, {"Categoría", "Horario"})

        d_rows = [
            (
                r["year"],
                f"{r['poblacion']:,}",
                f"{r['efectivo']:,}",
                f"{r['objetivo']:,}",
                f"{r['platos_totales']:,.0f}",
                _fmt_m(r["ingreso_total"], 1),
                _fmt_m(r["costo_variable_total"], 1),
                _fmt_cop(r["ticket_anual_cliente"]),
            )
            for r in m.demand_summary["yearly_rows"]
        ]
        _set_tree_data(self.tree_demand, ["Año", "Turistas", "M.Efectivo", "Clientes", "Platos", "Ventas", "Costo Var.", "Ticket/Año"], d_rows, {"Año": 55})

        ax = self.ax_sales
        ax.clear()
        x = np.arange(len(m.sales_years))
        ax.bar(x - 0.18, [v / 1e6 for v in m.revenues], width=0.35, color=OK, label="Ventas ($M)")
        ax.bar(x + 0.18, [c / 1e6 for c in m.variable_costs], width=0.35, color=CORAL, label="Costo Variable ($M)")
        ax.set_xticks(x)
        ax.set_xticklabels([str(y) for y in m.sales_years], color=TEXT, fontsize=8.5)
        _style_ax(ax, title=tr(self.lang_name, "ch_sales"), ylabel="$ Millones COP")
        ax.legend(fontsize=8, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)
        self.fig_sales.tight_layout()
        self.canvas_sales.draw_idle()

    def _refresh_fixed_views(self) -> None:
        m = self.model
        ps = m.payroll_summary
        self.lbl_payroll_hdr.configure(
            text=f"Nómina ({ps['total_employees']} emp. · Factor {_fmt_pct(ps['factor_prestacional'], 2)} · {_fmt_m(ps['monthly_payroll'], 1)}/mes)"
        )
        p_rows = [
            (r["role"], r["departamento"], r["qty"], _fmt_cop(r["monthly_salary"]), _fmt_cop(r["benefits_per_emp"]), _fmt_cop(r["monthly_total"]))
            for r in ps["rows"]
        ]
        _set_tree_data(self.tree_payroll, ["Cargo", "Departamento", "Cant", "Salario Base", "Prestaciones", "Total Mes"], p_rows, {"Cargo": 195, "Departamento": 95}, {"Cargo", "Departamento"})

        f_rows = [
            (x["tipo"], x["departamento"], x["categoria"], x["concepto"], _fmt_cop(x["importe_anual"]))
            for x in self.project.get("fixed_items", [])
        ]
        _set_tree_data(self.tree_fixed, ["Tipo", "Departamento", "Categoría", "Concepto", "Importe Anual"], f_rows, {"Concepto": 230}, {"Tipo", "Departamento", "Categoría", "Concepto"})

        ax = self.ax_fixed
        ax.clear()
        depts = list(m.fixed_summary["dept_y1"].keys())
        vals = [m.fixed_summary["dept_y1"][d] / 1e6 for d in depts]
        colors = [ACCENT, OK, WARN][: len(depts)]
        bars = ax.bar(depts, vals, color=colors, width=0.5)
        for b, v in zip(bars, vals):
            ax.text(b.get_x() + b.get_width() / 2.0, v + max(vals) * 0.02, f"${v:,.0f}M", ha="center", color=TEXT, fontsize=8.5, fontweight="bold")
        _style_ax(ax, title=tr(self.lang_name, "ch_fixed"), ylabel="$ Millones COP (Año 1)")
        self.fig_fixed.tight_layout()
        self.canvas_fixed.draw_idle()

    def _refresh_investment_views(self) -> None:
        m = self.model
        i_rows = [
            (r["tipo"], r["concepto"], _fmt_cop(r["importe"]), int(r["vida_util"]), _fmt_cop(r["valor_mercado"]), _fmt_cop(r["annual_depr"]))
            for r in m.investment_summary["rows"]
        ]
        _set_tree_data(self.tree_inv, ["Tipo", "Concepto", "Importe", "Vida", "Val.Mercado", "Depr/Amort"], i_rows, {"Concepto": 190}, {"Tipo", "Concepto"})

        wc0 = m.working_capital["wc0"]
        self.lbl_wc_title.configure(
            text=f"Flujo Mensual Año 1 · Capital de Trabajo Necesario (Año 0): {_fmt_cop(wc0)} · Val. Residual D.Imp: {_fmt_cop(m.investment_summary['salvage_after_tax'])}"
        )
        m_rows = [
            (
                f"Mes {r['month']}",
                _fmt_pct(r["seasonality"], 1),
                f"{r['clients']:,}",
                _fmt_cop(r["ventas"]),
                _fmt_cop(r["flujo_neto"]),
                _fmt_cop(r["flujo_acumulado"]),
            )
            for r in m.monthly_cashflow_y1
        ]
        _set_tree_data(self.tree_monthly, ["Concepto", "Estac.", "Clientes", "Ventas", "Flujo Neto", "Flujo Acum."], m_rows, {"Concepto": 75})

        ax = self.ax_monthly
        ax.clear()
        months = [r["month"] for r in m.monthly_cashflow_y1]
        fn = [r["flujo_neto"] / 1e6 for r in m.monthly_cashflow_y1]
        fa = [r["flujo_acumulado"] / 1e6 for r in m.monthly_cashflow_y1]
        ax.bar(months, fn, color=[OK if v >= 0 else ERR for v in fn], alpha=0.75, label="Flujo Neto Mensual")
        ax.plot(months, fa, color=GOLD, marker="o", linewidth=2.0, label="Flujo Acumulado")
        ax.axhline(0, color=MUTED, linewidth=0.9, linestyle="--")
        ax.set_xticks(months)
        _style_ax(ax, title=tr(self.lang_name, "ch_monthly"), xlabel="Mes Año 1", ylabel="$ Millones COP")
        ax.legend(fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)
        self.fig_monthly.tight_layout()
        self.canvas_monthly.draw_idle()

    def _refresh_financing_views(self) -> None:
        fs = self.model.financing_summary
        self.lbl_fin_struct.configure(
            text=(
                f"TEA: {_fmt_pct(fs['tea'], 2)}  |  Tasa Mensual: {_fmt_pct(fs['tpc'], 2)}\n"
                f"Cuota Fija: {_fmt_cop(fs['cuota_mensual'])} ({fs['n_cuotas']} meses)\n"
                f"Pasivo: {_fmt_pct(fs['debt_share'], 2)}  |  Patrimonio: {_fmt_pct(fs['equity_share'], 2)}"
            )
        )
        yr_rows = [
            (r["year"], _fmt_cop(r["cuota"]), _fmt_cop(r["interes"]), _fmt_cop(r["amortizacion"]), _fmt_cop(r["saldo_final"]))
            for r in fs["amort_annual"]
        ]
        _set_tree_data(self.tree_amort_yr, ["Año", "Cuota", "Intereses", "Amortización", "Saldo Final"], yr_rows, {"Año": 45})

        mo_rows = [
            (r["period"], _fmt_cop(r["saldo"]), _fmt_cop(r["cuota"]), _fmt_cop(r["interes"]), _fmt_cop(r["amortizacion"]))
            for r in fs["amort_monthly"]
        ]
        _set_tree_data(self.tree_amort_mo, ["Mes", "Saldo", "Cuota", "Intereses", "Amortización"], mo_rows, {"Mes": 50})

        ax = self.ax_loan
        ax.clear()
        yrs = [r["year"] for r in fs["amort_annual"]]
        am = [r["amortizacion"] / 1e6 for r in fs["amort_annual"]]
        intr = [r["interes"] / 1e6 for r in fs["amort_annual"]]
        ax.bar(yrs, am, color=OK, label="Capital Amortizado ($M)")
        ax.bar(yrs, intr, bottom=am, color=CORAL, label="Intereses ($M)")
        ax.set_xticks(yrs)
        _style_ax(ax, title=tr(self.lang_name, "ch_loan"), xlabel="Año", ylabel="$ Millones COP")
        ax.legend(fontsize=8, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)
        self.fig_loan.tight_layout()
        self.canvas_loan.draw_idle()

    def _refresh_statements_views(self) -> None:
        m = self.model
        pyg_cols = ["Concepto"] + [f"Año {r['year']}" for r in m.income_statement]
        pyg_lines = [
            ("Ventas", "ventas"),
            ("Costo Variable", "costo_variable"),
            ("Margen Contribución", "margen_contribucion"),
            ("Costos Fijos", "costos_fijos"),
            ("Gastos Fijos", "gastos_fijos"),
            ("Deprec. + Amort.", "depreciacion_amortizacion"),
            ("Utilidad Operativa", "utilidad_operativa"),
            ("Gastos Financieros", "gastos_financieros"),
            ("Utilidad Antes Imp.", "utilidad_antes_impuestos"),
            ("Impuestos", "impuestos"),
            ("Utilidad Neta", "utilidad_neta"),
        ]
        pyg_rows = [tuple([lbl] + [_fmt_m(r[k], 1) for r in m.income_statement]) for lbl, k in pyg_lines]
        _set_tree_data(self.tree_pyg, pyg_cols, pyg_rows, {"Concepto": 150})

        fc_cols = ["Concepto"] + [f"Año {r['year']}" for r in m.cash_flow_statement]
        fc_lines = [
            ("Ingresos Totales", "total_ingresos"),
            ("Egresos Totales", "total_egresos"),
            ("Flujo Caja Neto", "flujo_neto"),
            ("Flujo Descontado", "flujo_descontado"),
            ("Flujo Acumulado", "flujo_acumulado"),
        ]
        fc_rows = [tuple([lbl] + [_fmt_m(r[k], 1) for r in m.cash_flow_statement]) for lbl, k in fc_lines]
        _set_tree_data(self.tree_fc, fc_cols, fc_rows, {"Concepto": 145})

        self.ax_pyg.clear()
        yrs = [r["year"] for r in m.income_statement]
        self.ax_pyg.plot(yrs, [r["ventas"] / 1e6 for r in m.income_statement], color=CYAN, marker="o", linewidth=2, label="Ventas")
        self.ax_pyg.plot(yrs, [r["utilidad_operativa"] / 1e6 for r in m.income_statement], color=WARN, marker="s", linewidth=2, label="EBIT")
        self.ax_pyg.plot(yrs, [r["utilidad_neta"] / 1e6 for r in m.income_statement], color=OK, marker="^", linewidth=2, label="Utilidad Neta")
        self.ax_pyg.set_xticks(yrs)
        _style_ax(self.ax_pyg, title=tr(self.lang_name, "ch_pyg"), xlabel="Año", ylabel="$M COP")
        self.ax_pyg.legend(fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)

        self.ax_fc.clear()
        t_yrs = [r["year"] for r in m.cash_flow_statement]
        fn = [r["flujo_neto"] / 1e6 for r in m.cash_flow_statement]
        fa = [r["flujo_acumulado"] / 1e6 for r in m.cash_flow_statement]
        self.ax_fc.bar(t_yrs, fn, color=[OK if v >= 0 else ERR for v in fn], alpha=0.8, label="Flujo Neto")
        self.ax_fc.plot(t_yrs, fa, color=GOLD, marker="o", linewidth=2, label="Acumulado")
        self.ax_fc.axhline(0, color=MUTED, linewidth=0.9, linestyle="--")
        self.ax_fc.set_xticks(t_yrs)
        _style_ax(self.ax_fc, title=tr(self.lang_name, "ch_fc"), xlabel="Año", ylabel="$M COP")
        self.ax_fc.legend(fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)

        self.fig_eeff.tight_layout()
        self.canvas_eeff.draw_idle()

    def _refresh_breakeven_views(self) -> None:
        pe = self.model.break_even
        self.lbl_pe_box.configure(
            text=(
                f"Ticket Anual / Cliente: {_fmt_cop(pe['ticket_y1'])}   |   CV / Cliente: {_fmt_cop(pe['cv_y1'])}\n"
                f"Margen Contribución / Cliente: {_fmt_cop(pe['mc_client'])} ({_fmt_pct(pe['mc_ratio'], 2)})\n"
                f"Costos Fijos + Gastos Fijos + D&A: {_fmt_cop(pe['fijos_totales'])}\n"
                f"PUNTO DE EQUILIBRIO:  {pe['eq_clients']:,.2f} clientes  ({ _fmt_cop(pe['eq_sales']) })"
            )
        )
        mix_rows = [
            (r["horario"], r["categoria"], f"{r['clientes_eq']:,.1f}", _fmt_cop(r["precio_unitario"]), _fmt_m(r["ventas"], 1), _fmt_m(r["margen"], 1))
            for r in pe["mix_rows"]
        ]
        _set_tree_data(self.tree_pe_mix, ["Horario", "Categoría", "Clientes", "P.Unit", "Ventas Eq.", "Margen"], mix_rows, {"Horario": 85, "Categoría": 150}, {"Horario", "Categoría"})

        cvu_rows = [
            (f"{r['demanda']:,.0f}", _fmt_m(r["ventas"], 1), _fmt_m(r["costos_variables"], 1), _fmt_m(r["costos_fijos"], 1), _fmt_m(r["utilidad_operativa"], 1))
            for r in pe["cvu_points"]
        ]
        _set_tree_data(self.tree_cvu, ["Clientes", "Ventas", "C.Variables", "C.Fijos+DA", "Utilidad Op."], cvu_rows, {"Clientes": 75})

        ax = self.ax_cvu
        ax.clear()
        q = [r["demanda"] for r in pe["cvu_points"]]
        s = [r["ventas"] / 1e6 for r in pe["cvu_points"]]
        ct = [(abs(r["costos_variables"]) + abs(r["costos_fijos"])) / 1e6 for r in pe["cvu_points"]]
        cf = [abs(r["costos_fijos"]) / 1e6 for r in pe["cvu_points"]]
        ax.plot(q, s, color=OK, linewidth=2.2, label="Ingresos Totales ($M)")
        ax.plot(q, ct, color=CORAL, linewidth=2.2, label="Costos Totales ($M)")
        ax.plot(q, cf, color=MUTED, linestyle="--", linewidth=1.3, label="Costos Fijos ($M)")
        ax.scatter([pe["eq_clients"]], [pe["eq_sales"] / 1e6], color=GOLD, s=90, zorder=5, label=f"Equilibrio ({pe['eq_clients']:,.0f})")
        _style_ax(ax, title=tr(self.lang_name, "ch_cvu"), xlabel="Demanda Anual (Clientes)", ylabel="$ Millones COP")
        ax.legend(fontsize=7.5, facecolor=PANEL, edgecolor=BORDER, labelcolor=TEXT)
        self.fig_cvu.tight_layout()
        self.canvas_cvu.draw_idle()

    def _refresh_scenarios_views(self) -> None:
        m = self.model
        self.lbl_weighted_vpn.configure(
            text=f"VPN PROMEDIO PONDERADO:\n{_fmt_cop(m.weighted_vpn)}\n({_fmt_m(m.weighted_vpn, 2)})"
        )
        sc_rows = [
            (
                s["name"],
                _fmt_pct(s["probability"], 0),
                _fmt_cop(s["vpn"]),
                _fmt_pct(s["tir"], 2),
                f"{s['beneficio_costo']:.2f}",
                f"{s['payback']:.2f} a" if s["payback"] is not None else "N/A",
            )
            for s in m.scenarios_eval
        ]
        _set_tree_data(self.tree_scenarios, ["Escenario", "Prob.", "VPN", "TIR", "B/C", "Payback"], sc_rows, {"Escenario": 115, "VPN": 135}, {"Escenario"})

        ax = self.ax_scen
        ax.clear()
        names = [s["name"] for s in m.scenarios_eval]
        vpns = [s["vpn"] / 1e6 for s in m.scenarios_eval]
        tirs = [s["tir"] * 100.0 for s in m.scenarios_eval]
        bars = ax.bar(names, vpns, color=[OK if v >= 0 else ERR for v in vpns], width=0.45)
        for b, v, t in zip(bars, vpns, tirs):
            y_pos = v + (max(abs(x) for x in vpns) * 0.04 if v >= 0 else -max(abs(x) for x in vpns) * 0.08)
            ax.text(b.get_x() + b.get_width() / 2.0, y_pos, f"${v:,.1f}M\n(TIR {t:.1f}%)", ha="center", color=TEXT, fontsize=8, fontweight="bold")
        ax.axhline(0, color=MUTED, linewidth=0.9, linestyle="--")
        _style_ax(ax, title=tr(self.lang_name, "ch_scen"), ylabel="VPN ($ Millones COP)")
        self.fig_scen.tight_layout()
        self.canvas_scen.draw_idle()

    # -----------------------------------------------------------------------
    # Handlers CRUD y Botones Equivalentes a Macros VBA
    # -----------------------------------------------------------------------
    def _on_product_selected(self, _event=None) -> None:
        sel = self.tree_prods.selection()
        if not sel:
            return
        vals = self.tree_prods.item(sel[0], "values")
        if not vals:
            return
        pname = str(vals[1])
        prod = next((p for p in self.model.products_evaluated if p["name"] == pname), None)
        if prod is None:
            return
        self.prod_name_var.set(prod["name"])
        self.prod_cat_var.set(prod["category"])
        self.prod_price_var.set(f"{prod['price']:.0f}")
        self.prod_weight_var.set(f"{prod['weight_in_category']:.4f}")
        self._populate_recipe_tree(prod)

    def _on_register_product(self) -> None:
        try:
            register_product(
                self.project,
                name=self.prod_name_var.get(),
                category=self.prod_cat_var.get() or "cerdo",
                price=float(self.prod_price_var.get()),
                weight_in_category=float(self.prod_weight_var.get()),
            )
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Producto", str(exc), parent=self)

    def _on_register_ingredient(self) -> None:
        try:
            register_ingredient(
                self.project,
                name=self.ing_name_var.get(),
                ing_type=self.ing_type_var.get(),
                lot_price=float(self.ing_lot_price_var.get()),
                lot_units=float(self.ing_lot_units_var.get()),
                error_margin=0.0,
                unit=self.ing_unit_var.get(),
            )
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Insumo", str(exc), parent=self)

    def _on_assign_recipe(self) -> None:
        try:
            assign_ingredient_to_recipe(
                self.project,
                product_name=self.prod_name_var.get(),
                ingredient_name=self.rec_ing_var.get(),
                qty=float(self.rec_qty_var.get()),
            )
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Receta", str(exc), parent=self)

    def _on_remove_recipe_item(self) -> None:
        sel = self.tree_recipe.selection()
        if not sel:
            return
        ing_name = str(self.tree_recipe.item(sel[0], "values")[0]).strip().lower()
        p_key = self.prod_name_var.get().strip().lower()
        prod = next((p for p in self.project.get("products", []) if p["name"].strip().lower() == p_key), None)
        if prod is None:
            return
        prod["recipe"] = [it for it in prod.get("recipe", []) if it["ingredient"].strip().lower() != ing_name]
        self.recalculate_all()

    def _on_apply_sales_params(self) -> None:
        try:
            d = self.project["demand"]
            d["purchasing_power_pct"] = float(self.dem_power_var.get()) / 100.0
            d["seafood_preference_pct"] = float(self.dem_seafood_var.get()) / 100.0
            d["service_probability_pct"] = float(self.dem_prob_var.get()) / 100.0
            q1 = float(self.dem_quota1_var.get()) / 100.0
            q23 = float(self.dem_quota23_var.get()) / 100.0
            q45 = float(self.dem_quota45_var.get()) / 100.0
            d["market_shares"] = [q1, q23, q23, q45, q45]
            d["frequency_per_year"] = float(self.dem_freq_var.get())
            self.project["meta"]["inflation_rate"] = float(self.dem_inf_var.get()) / 100.0
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Ventas", str(exc), parent=self)

    def _on_payroll_select(self, _event=None) -> None:
        sel = self.tree_payroll.selection()
        if not sel:
            return
        idx = int(sel[0])
        item = self.project["payroll_items"][idx]
        self.pay_role_var.set(item["role"])
        self.pay_dept_var.set(item["departamento"])
        self.pay_sal_var.set(f"{item['monthly_salary']:.0f}")
        self.pay_qty_var.set(f"{item['qty']}")
        self.pay_ben_var.set(bool(item["has_benefits"]))

    def _on_save_payroll(self) -> None:
        try:
            role = self.pay_role_var.get().strip()
            if not role:
                raise ValueError("Ingresa el nombre del cargo.")
            sal = float(self.pay_sal_var.get())
            qty = int(self.pay_qty_var.get())
            dept = self.pay_dept_var.get()
            ben = bool(self.pay_ben_var.get())
            items = self.project["payroll_items"]
            hit = next((x for x in items if x["role"].strip().lower() == role.lower()), None)
            if hit:
                hit.update({"departamento": dept, "monthly_salary": sal, "qty": qty, "has_benefits": ben})
            else:
                items.append({"departamento": dept, "role": role, "monthly_salary": sal, "qty": qty, "has_benefits": ben})
            sync_payroll_and_permits_to_fixed_items(self.project)
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Nómina", str(exc), parent=self)

    def _on_sync_fixed(self) -> None:
        sync_payroll_and_permits_to_fixed_items(self.project)
        self.recalculate_all()

    def _on_inv_select(self, _event=None) -> None:
        sel = self.tree_inv.selection()
        if not sel:
            return
        item = self.project["investments"][int(sel[0])]
        self.inv_type_var.set(item["tipo"])
        self.inv_concept_var.set(item["concepto"])
        self.inv_amount_var.set(f"{item['importe']:.0f}")
        self.inv_life_var.set(f"{item['vida_util']:.0f}")
        self.inv_vm_var.set(f"{item['valor_mercado']:.0f}")

    def _on_save_investment(self) -> None:
        try:
            con = self.inv_concept_var.get().strip()
            if not con:
                raise ValueError("Ingresa el concepto de inversión.")
            imp = float(self.inv_amount_var.get())
            life = max(float(self.inv_life_var.get()), 1.0)
            vm = float(self.inv_vm_var.get())
            tp = self.inv_type_var.get()
            invs = self.project["investments"]
            hit = next((x for x in invs if x["concepto"].strip().lower() == con.lower()), None)
            payload = {"tipo": tp, "concepto": con, "importe": imp, "vida_util": life, "valor_mercado": vm, "salvage_pct": vm / imp if imp > 0 else 0.0, "annual_depr": imp / life}
            if hit:
                hit.update(payload)
            else:
                invs.append(payload)
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Inversiones", str(exc), parent=self)

    def _on_apply_financing(self) -> None:
        try:
            fin = self.project["financing"]
            fin["loan_amount"] = float(self.fin_loan_var.get())
            fin["nominal_rate"] = float(self.fin_rate_var.get()) / 100.0
            fin["years"] = int(self.fin_years_var.get())
            fin["rate_type"] = self.fin_rtype_var.get()
            fin["payment_timing"] = self.fin_timing_var.get()
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Financiamiento", str(exc), parent=self)

    def _on_apply_eeff_params(self) -> None:
        try:
            self.project["meta"]["cok"] = float(self.cok_var.get()) / 100.0
            self.project["meta"]["tax_rate"] = float(self.tax_var.get()) / 100.0
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Estados Financieros", str(exc), parent=self)

    def _on_scenario_select(self, _event=None) -> None:
        sel = self.tree_scenarios.selection()
        if not sel:
            return
        sc = self.project["scenarios"][int(sel[0])]
        self.sc_name_var.set(sc["name"])
        self.sc_prob_var.set(f"{sc['probability'] * 100:.1f}")
        q = sc["quotas"]
        self.sc_q1_var.set(f"{q[0] * 100:.1f}")
        self.sc_q2_var.set(f"{q[1] * 100:.1f}")
        self.sc_q3_var.set(f"{q[2] * 100:.1f}")
        self.sc_q4_var.set(f"{q[3] * 100:.1f}")
        self.sc_q5_var.set(f"{q[4] * 100:.1f}")
        self.sc_tg_var.set(f"{sc['ticket_growth'] * 100:.1f}")

    def _on_save_scenario(self) -> None:
        try:
            name = self.sc_name_var.get().strip() or "Personalizado"
            prob = float(self.sc_prob_var.get()) / 100.0
            qs = [float(v.get()) / 100.0 for v in (self.sc_q1_var, self.sc_q2_var, self.sc_q3_var, self.sc_q4_var, self.sc_q5_var)]
            g = float(self.sc_tg_var.get()) / 100.0
            scs = self.project["scenarios"]
            hit = next((s for s in scs if s["name"].lower() == name.lower()), None)
            obj = {"name": name, "probability": prob, "quotas": qs, "ticket_growth": g, "cv_growth": g, "fixed_growth": g}
            if hit:
                hit.update(obj)
            else:
                scs.append(obj)
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("Escenarios", str(exc), parent=self)

    # -----------------------------------------------------------------------
    # Menú Archivo, Idioma y Exportación
    # -----------------------------------------------------------------------
    def _on_language_change(self, _event=None) -> None:
        chosen = self.lang_var.get()
        if chosen in UI_LANGUAGES and chosen != self.lang_name:
            self.lang_name = chosen
            save_ui_lang_pref(BASE_DIR, chosen)
            cur = self.notebook.index("current")
            self._build_ui()
            self.notebook.select(cur)
            self._sync_forms_from_project()
            self.recalculate_all()

    def _on_load_json(self) -> None:
        fp = filedialog.askopenfilename(parent=self, filetypes=[("JSON", "*.json")])
        if not fp:
            return
        try:
            self.project = load_project_json(fp)
            self._sync_forms_from_project()
            self.recalculate_all()
        except Exception as exc:
            messagebox.showerror("JSON Error", str(exc), parent=self)

    def _on_save_json(self) -> None:
        fp = filedialog.asksaveasfilename(parent=self, defaultextension=".json", initialfile="presupuesto_restaurante.json", filetypes=[("JSON", "*.json")])
        if not fp:
            return
        save_project_json(self.project, fp)
        messagebox.showinfo("Guardar JSON", f"Proyecto guardado en:\n{fp}", parent=self)

    def _on_reset_default(self) -> None:
        self.project = load_default_project()
        self._sync_forms_from_project()
        self.recalculate_all()

    def _on_export_excel(self) -> None:
        fp = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx", initialfile="Presupuesto_Restaurante_Resultados.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not fp:
            return
        try:
            out = export_restaurant_excel(self.project, self.model, fp)
            messagebox.showinfo("Exportar Excel", f"Exportado correctamente:\n{out}", parent=self)
        except Exception as exc:
            messagebox.showerror("Excel Error", str(exc), parent=self)

    def _on_recalc_button(self) -> None:
        self._on_apply_sales_params()
        self._on_apply_financing()
        self._on_apply_eeff_params()


def main() -> None:
    app = RestaurantMasterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
