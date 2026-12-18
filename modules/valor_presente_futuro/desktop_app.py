#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Valor Presente & Valor Futuro Pro (basado en VALE_MIA_FINANCIERO.xlsm)
6 Modulos:
1. Interes Simple (VF + VP + tabla cronologica + grafica)
2. Interes Compuesto (VF + VP + despejes n/i + Nominal/Efectiva + Vencida/Anticipada)
3. Anualidades (Vencidas/Anticipadas + VP, VF, A, n, i + tabla amortizacion)
4. Gradiente Aritmetico (Vencido/Anticipado + VP, VF, despeje A1 + factores P/A, P/G)
5. Gradiente Geometrico (Vencido/Anticipado + VP, VF, despeje A1 + caso i==g)
6. Conversor Universal de Tasas (8 periodicidades, Efectiva/Nominal, Vencida/Anticipada)
"""

from __future__ import annotations

from pathlib import Path
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any, Callable

import matplotlib

matplotlib.use("TkAgg")
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from PIL import Image, ImageGrab, ImageOps, ImageTk

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from engine.database import TvmHistoryRepository
from engine.storage import export_tvm_excel
from engine.tvm_engine import (
    AMORT_SYSTEMS,
    UNIT_OPTIONS,
    build_custom_amort_cap_table,
    calc_annuity,
    calc_arithmetic_gradient,
    calc_compound_interest,
    calc_geometric_gradient,
    calc_simple_interest,
    convert_interest_rate_table,
)
from i18n_tvm import UI_LANGUAGES, load_ui_lang_pref, save_ui_lang_pref, tr

# Corporate Dark Theme
BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
CARD_HI = "#273449"
TEXT = "#E5E7EB"
MUTED = "#9CA3AF"
ACCENT = "#2563EB"
OK = "#10B981"
WARN = "#F59E0B"
ERR = "#EF4444"
CYAN = "#38BDF8"
PURPLE = "#A855F7"
BORDER = "#334155"
SECTION_BG = "#1E3A5F"

matplotlib.rcParams["font.sans-serif"] = ["Segoe UI", "Microsoft YaHei", "Yu Gothic", "Meiryo", "SimHei", "DejaVu Sans"]
matplotlib.rcParams["axes.unicode_minus"] = False

IMAGE_FILETYPES = [("Imágenes", "*.png *.jpg *.jpeg *.webp *.bmp"), ("Todos", "*.*")]


def load_tk_image(path: Path | None, size: tuple[int, int]) -> ImageTk.PhotoImage | None:
    if not path or not path.is_file():
        return None
    try:
        with Image.open(path) as img:
            fitted = ImageOps.contain(img.convert("RGBA"), size, Image.Resampling.LANCZOS)
            return ImageTk.PhotoImage(fitted)
    except Exception:
        return None


def fmt_money(v: float, dec: int = 2) -> str:
    return f"$ {v:,.{dec}f}"


def fmt_pct(v: float, dec: int = 4) -> str:
    return f"{v * 100:,.{dec}f}%"


def style_ax(ax, title: str = "") -> None:
    ax.set_facecolor(CARD)
    ax.tick_params(colors=TEXT, labelsize=8)
    for sp in ax.spines.values():
        sp.set_color(BORDER)
    ax.xaxis.label.set_color(TEXT)
    ax.yaxis.label.set_color(TEXT)
    if title:
        ax.set_title(title, color=TEXT, fontsize=9, fontweight="bold", pad=7)
    ax.grid(True, linestyle="--", alpha=0.22, color=MUTED)


class TvmApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.lang_name = load_ui_lang_pref(BASE_DIR)
        self.lang_var = tk.StringVar(value=self.lang_name)

        self.title(self._tr("win_title"))
        self.geometry("1440x890")
        self.minsize(1220, 740)
        self.configure(bg=BG)

        ico = Path(r"C:\Users\mlope\Desktop\SOLUCIONES\GITHUB\ingenieria_economica.ico")
        try:
            if ico.is_file():
                self.iconbitmap(str(ico))
        except Exception:
            pass

        self.repo = TvmHistoryRepository(BASE_DIR)
        self.status_var = tk.StringVar(value=self._tr("status_ready"))
        self.latest_results: dict[str, dict[str, Any]] = {}
        self._active_table_bundle: dict[str, Any] = {}
        self.active_photo_rel: str = ""
        self._hdr_photo_tk: ImageTk.PhotoImage | None = None
        self._db_photo_tk: ImageTk.PhotoImage | None = None
        self._modal_photo_tk: ImageTk.PhotoImage | None = None

        self._setup_styles()
        self._build_all()
        self.bind_all("<Control-Shift-V>", lambda _e: self._paste_clipboard_photo())

    def _tr(self, key: str, **kwargs: Any) -> str:
        return tr(self.lang_name, key, **kwargs)

    def _build_all(self) -> None:
        self.title(self._tr("win_title"))
        self._build_header()
        self._build_notebook()
        self._build_footer()
        self.recalculate_all()
        self._refresh_db_table()
        self._refresh_header_photo_thumb()

    def _snapshot_inputs(self) -> dict[str, Any]:
        snap: dict[str, Any] = {}
        for name in ("sim_vf", "sim_vp", "cmp_vf", "cmp_vp", "ann_ui", "ga_ui", "gg_ui"):
            ui = getattr(self, name, None)
            if isinstance(ui, dict):
                snap[name] = {k: v.get() for k, v in ui.items() if isinstance(v, tk.Variable)}
        for attr in (
            "cmp_inv_p", "cmp_inv_f", "tb_source", "tb_sys", "tb_monto", "tb_tasa",
            "tb_n", "tb_um", "tb_ur", "tb_tipo", "tb_mod", "rt_val", "rt_unit",
            "rt_tipo", "rt_mod", "rt_days", "db_search",
        ):
            if hasattr(self, attr):
                snap[attr] = getattr(self, attr).get()
        return snap

    def _restore_inputs(self, snap: dict[str, Any]) -> None:
        for name in ("sim_vf", "sim_vp", "cmp_vf", "cmp_vp", "ann_ui", "ga_ui", "gg_ui"):
            ui = getattr(self, name, None)
            saved = snap.get(name, {})
            if isinstance(ui, dict) and isinstance(saved, dict):
                for k, val in saved.items():
                    if k in ui and isinstance(ui[k], tk.Variable):
                        ui[k].set(val)
        for attr, val in snap.items():
            if isinstance(val, str) and hasattr(self, attr):
                getattr(self, attr).set(val)

    def _on_language_change(self, _event: Any = None) -> None:
        chosen = self.lang_var.get()
        if chosen in UI_LANGUAGES and chosen != self.lang_name:
            tab_idx = 0
            try:
                tab_idx = self.nb.index(self.nb.select())
            except Exception:
                pass
            snap = self._snapshot_inputs()
            self.lang_name = chosen
            save_ui_lang_pref(BASE_DIR, chosen)
            for child in self.winfo_children():
                child.destroy()
            self._build_all()
            self._restore_inputs(snap)
            self.recalculate_all()
            self._refresh_db_table()
            try:
                self.nb.select(tab_idx)
            except Exception:
                pass
            self.status_var.set(self._tr("status_ready"))

    def _setup_styles(self) -> None:
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure(".", background=BG, foreground=TEXT, font=("Segoe UI", 9))
        st.configure("TFrame", background=BG)
        st.configure("Panel.TFrame", background=PANEL)
        st.configure("TNotebook", background=BG, borderwidth=0)
        st.configure("TNotebook.Tab", background=CARD, foreground=MUTED, padding=(13, 7), font=("Segoe UI", 9, "bold"))
        st.map("TNotebook.Tab", background=[("selected", ACCENT)], foreground=[("selected", "#FFFFFF")])
        st.configure("Accent.TButton", background=ACCENT, foreground="#FFFFFF", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.map("Accent.TButton", background=[("active", "#1D4ED8")])
        st.configure("Success.TButton", background=OK, foreground="#052E16", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.map("Success.TButton", background=[("active", "#059669")])
        st.configure("Warn.TButton", background=WARN, foreground="#1F2937", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.configure("Danger.TButton", background=ERR, foreground="#FFFFFF", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.configure("Ghost.TButton", background=CARD, foreground=TEXT, padding=(8, 5))
        st.map("Ghost.TButton", background=[("active", CARD_HI)])
        st.configure("Treeview", background=CARD, fieldbackground=CARD, foreground=TEXT, rowheight=23, font=("Segoe UI", 9))
        st.configure("Treeview.Heading", background=SECTION_BG, foreground="#FFFFFF", font=("Segoe UI", 9, "bold"))
        st.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#FFFFFF")])
        st.configure("TCombobox", fieldbackground=CARD, background=CARD, foreground=TEXT, arrowcolor=TEXT)

    # ------------------------------------------------------------------ Header & Footer
    def _build_header(self) -> None:
        hdr = tk.Frame(self, bg=PANEL, padx=14, pady=10)
        hdr.pack(fill="x")

        left = tk.Frame(hdr, bg=PANEL)
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text=self._tr("hdr_title"), bg=PANEL, fg=TEXT, font=("Segoe UI", 14, "bold"), anchor="w").pack(anchor="w")
        tk.Label(
            left,
            text=self._tr("hdr_sub"),
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(anchor="w")

        right = tk.Frame(hdr, bg=PANEL)
        right.pack(side="right")

        tk.Label(right, text=self._tr("lbl_lang"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 4))
        cb_lang = ttk.Combobox(right, textvariable=self.lang_var, values=list(UI_LANGUAGES.keys()), state="readonly", width=10)
        cb_lang.pack(side="left", padx=(0, 8))
        cb_lang.bind("<<ComboboxSelected>>", self._on_language_change)

        # Mini preview of attached exercise photo
        thumb_box = tk.Frame(right, bg=CARD, highlightbackground=ACCENT, highlightthickness=1, width=48, height=48)
        thumb_box.pack(side="left", padx=(0, 8))
        thumb_box.pack_propagate(False)
        self.lbl_hdr_photo = tk.Label(thumb_box, text=self._tr("no_photo"), bg=CARD, fg=MUTED, font=("Segoe UI", 7, "bold"), cursor="hand2")
        self.lbl_hdr_photo.pack(fill="both", expand=True)
        self.lbl_hdr_photo.bind("<Button-1>", lambda _e: self._open_active_photo_lightbox() if self.active_photo_rel else self._upload_active_photo())

        ttk.Button(right, text=self._tr("btn_photo"), style="Ghost.TButton", command=self._upload_active_photo).pack(side="left", padx=2)
        ttk.Button(right, text=self._tr("btn_paste"), style="Ghost.TButton", command=self._paste_clipboard_photo).pack(side="left", padx=2)
        ttk.Button(right, text=self._tr("btn_view"), style="Ghost.TButton", command=self._open_active_photo_lightbox).pack(side="left", padx=(2, 8))

        ttk.Button(right, text=self._tr("btn_save_db"), style="Warn.TButton", command=lambda: self._save_current_tab_to_db()).pack(side="left", padx=3)
        ttk.Button(right, text=self._tr("btn_recalc"), style="Accent.TButton", command=self.recalculate_all).pack(side="left", padx=3)
        ttk.Button(right, text=self._tr("btn_excel"), style="Success.TButton", command=self._export_excel).pack(side="left", padx=3)

        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _build_footer(self) -> None:
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        ft = tk.Frame(self, bg=PANEL, padx=12, pady=5)
        ft.pack(fill="x")
        tk.Label(ft, text=self._tr("footer_info"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8)).pack(side="left")
        tk.Label(ft, textvariable=self.status_var, bg=PANEL, fg=CYAN, font=("Segoe UI", 8, "bold")).pack(side="right")

    def _build_notebook(self) -> None:
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=10, pady=8)

        self.tab_simple = ttk.Frame(self.nb)
        self.tab_comp = ttk.Frame(self.nb)
        self.tab_ann = ttk.Frame(self.nb)
        self.tab_ga = ttk.Frame(self.nb)
        self.tab_gg = ttk.Frame(self.nb)
        self.tab_tables = ttk.Frame(self.nb)
        self.tab_rates = ttk.Frame(self.nb)
        self.tab_db = ttk.Frame(self.nb)

        self.nb.add(self.tab_simple, text=self._tr("tab_simple"))
        self.nb.add(self.tab_comp, text=self._tr("tab_comp"))
        self.nb.add(self.tab_ann, text=self._tr("tab_ann"))
        self.nb.add(self.tab_ga, text=self._tr("tab_ga"))
        self.nb.add(self.tab_gg, text=self._tr("tab_gg"))
        self.nb.add(self.tab_tables, text=self._tr("tab_tables"))
        self.nb.add(self.tab_rates, text=self._tr("tab_rates"))
        self.nb.add(self.tab_db, text=self._tr("tab_db"))

        self._build_simple_tab()
        self._build_compound_tab()
        self._build_annuity_tab()
        self._build_ga_tab()
        self._build_gg_tab()
        self._build_tables_tab()
        self._build_rates_tab()
        self._build_db_tab()

    # ------------------------------------------------------------------ Shared UI Builders
    def _build_conversion_card(self, parent: tk.Frame) -> dict[str, tk.StringVar]:
        box = tk.Frame(parent, bg=PANEL, highlightbackground=BORDER, highlightthickness=1, padx=8, pady=6)
        box.pack(fill="x", pady=(6, 6))
        tk.Label(box, text=self._tr("conv_hdr"), bg=PANEL, fg=CYAN, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x", pady=(0, 3))

        grid = tk.Frame(box, bg=PANEL)
        grid.pack(fill="x")
        grid.columnconfigure(1, weight=1)
        grid.columnconfigure(3, weight=1)

        vars_out = {
            "dm": tk.StringVar(value="360"),
            "dr": tk.StringVar(value="30"),
            "freq": tk.StringVar(value="12.00"),
            "n_per": tk.StringVar(value="120.00"),
            "i_per": tk.StringVar(value="0.0000%"),
        }
        items = [
            (0, 0, self._tr("conv_dm"), vars_out["dm"]),
            (0, 2, self._tr("conv_dr"), vars_out["dr"]),
            (1, 0, self._tr("conv_freq"), vars_out["freq"]),
            (1, 2, self._tr("conv_nper"), vars_out["n_per"]),
            (2, 0, self._tr("conv_iper"), vars_out["i_per"]),
        ]
        for r, c, lbl, var in items:
            tk.Label(grid, text=lbl, bg=PANEL, fg=MUTED, font=("Segoe UI", 8)).grid(row=r, column=c, sticky="w", padx=(0, 6), pady=1)
            tk.Label(grid, textvariable=var, bg=PANEL, fg=TEXT, font=("Segoe UI", 8, "bold")).grid(row=r, column=c + 1, sticky="e", padx=(0, 10), pady=1)
        return vars_out

    def _build_pair_block(
        self,
        parent: tk.Frame,
        title: str,
        accent_color: str,
        defaults: dict[str, Any],
        is_compound: bool,
        on_change: Callable[[], None],
    ) -> dict[str, Any]:
        card = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=8)
        card.pack(side="left", fill="both", expand=True, padx=4)

        tk.Label(card, text=title, bg=CARD, fg=accent_color, font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x", pady=(0, 4))

        form = tk.Frame(card, bg=CARD)
        form.pack(fill="x")
        form.columnconfigure(1, weight=1)
        form.columnconfigure(3, weight=1)

        v_monto = tk.StringVar(value=str(defaults["monto"]))
        v_tasa = tk.StringVar(value=str(defaults["tasa_pct"]))
        v_tiempo = tk.StringVar(value=str(defaults["n"]))
        v_um = tk.StringVar(value=defaults["um"])
        v_ur = tk.StringVar(value=defaults["ur"])
        v_dm_c = tk.StringVar(value="360")
        v_dr_c = tk.StringVar(value="30")
        v_tipo = tk.StringVar(value=defaults.get("tipo", "Nominal"))
        v_mod = tk.StringVar(value=defaults.get("mod", "Vencida"))
        v_ebase = tk.StringVar(value=defaults.get("ebase", "En unidad de la tasa (r)"))

        def bind_ent(ent: ttk.Entry) -> None:
            ent.bind("<KeyRelease>", lambda _e: on_change())

        def add_row(r: int, l1: str, w1: tk.Widget, l2: str, w2: tk.Widget) -> None:
            tk.Label(form, text=l1, bg=CARD, fg=TEXT, font=("Segoe UI", 8)).grid(row=r, column=0, sticky="w", pady=2, padx=(0, 4))
            w1.grid(row=r, column=1, sticky="ew", pady=2, padx=(0, 8))
            tk.Label(form, text=l2, bg=CARD, fg=TEXT, font=("Segoe UI", 8)).grid(row=r, column=2, sticky="w", pady=2, padx=(0, 4))
            w2.grid(row=r, column=3, sticky="ew", pady=2)

        e_m = ttk.Entry(form, textvariable=v_monto)
        e_t = ttk.Entry(form, textvariable=v_tasa)
        bind_ent(e_m)
        bind_ent(e_t)
        add_row(0, defaults["monto_lbl"], e_m, self._tr("lbl_rate_pct"), e_t)

        e_n = ttk.Entry(form, textvariable=v_tiempo)
        cb_um = ttk.Combobox(form, textvariable=v_um, values=UNIT_OPTIONS, state="readonly")
        bind_ent(e_n)
        cb_um.bind("<<ComboboxSelected>>", lambda _e: on_change())
        add_row(1, self._tr("lbl_time_n"), e_n, self._tr("lbl_unit_m"), cb_um)

        cb_ur = ttk.Combobox(form, textvariable=v_ur, values=UNIT_OPTIONS, state="readonly")
        cb_ur.bind("<<ComboboxSelected>>", lambda _e: on_change())
        e_dmc = ttk.Entry(form, textvariable=v_dm_c)
        bind_ent(e_dmc)
        add_row(2, self._tr("lbl_unit_r"), cb_ur, self._tr("lbl_days_m"), e_dmc)

        e_drc = ttk.Entry(form, textvariable=v_dr_c)
        bind_ent(e_drc)
        if is_compound:
            cb_tp = ttk.Combobox(form, textvariable=v_tipo, values=["Nominal", "Efectiva"], state="readonly")
            cb_tp.bind("<<ComboboxSelected>>", lambda _e: on_change())
            add_row(3, self._tr("lbl_rate_type"), cb_tp, self._tr("lbl_days_r"), e_drc)

            cb_md = ttk.Combobox(form, textvariable=v_mod, values=["Vencida", "Anticipada"], state="readonly")
            cb_eb = ttk.Combobox(form, textvariable=v_ebase, values=["En unidad de la tasa (r)", "En unidad de tiempo (m)"], state="readonly")
            cb_md.bind("<<ComboboxSelected>>", lambda _e: on_change())
            cb_eb.bind("<<ComboboxSelected>>", lambda _e: on_change())
            add_row(4, self._tr("lbl_modality"), cb_md, self._tr("lbl_eff_base"), cb_eb)
        else:
            tk.Label(form, text=self._tr("lbl_days_r"), bg=CARD, fg=TEXT, font=("Segoe UI", 8)).grid(row=3, column=0, sticky="w", pady=2, padx=(0, 4))
            e_drc.grid(row=3, column=1, sticky="ew", pady=2)

        conv_vars = self._build_conversion_card(card)

        # Result Banner
        res_box = tk.Frame(card, bg=SECTION_BG, highlightbackground=accent_color, highlightthickness=1, padx=10, pady=7)
        res_box.pack(fill="x")
        v_fac = tk.StringVar(value="Factor: 1.0000")
        v_res = tk.StringVar(value="$ 0.00")
        v_int = tk.StringVar(value="Interés Total: $ 0.00")

        tk.Label(res_box, text=defaults["res_lbl"], bg=SECTION_BG, fg=CYAN, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(res_box, textvariable=v_res, bg=SECTION_BG, fg=OK, font=("Segoe UI", 16, "bold")).pack(anchor="w")
        tk.Label(res_box, textvariable=v_fac, bg=SECTION_BG, fg=TEXT, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(res_box, textvariable=v_int, bg=SECTION_BG, fg=WARN, font=("Segoe UI", 8)).pack(anchor="w")

        return {
            "v_monto": v_monto,
            "v_tasa": v_tasa,
            "v_tiempo": v_tiempo,
            "v_um": v_um,
            "v_ur": v_ur,
            "v_dm_c": v_dm_c,
            "v_dr_c": v_dr_c,
            "v_tipo": v_tipo,
            "v_mod": v_mod,
            "v_ebase": v_ebase,
            "conv": conv_vars,
            "v_fac": v_fac,
            "v_res": v_res,
            "v_int": v_int,
        }

    def _build_bottom_schedule_and_chart(self, parent: tk.Frame, cols: list[tuple[str, str, int, str]]) -> tuple[ttk.Treeview, Figure, FigureCanvasTkAgg]:
        bot = tk.Frame(parent, bg=BG)
        bot.pack(fill="both", expand=True, padx=6, pady=(2, 6))
        bot.columnconfigure(0, weight=5)
        bot.columnconfigure(1, weight=5)
        bot.rowconfigure(0, weight=1)

        left = tk.Frame(bot, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=8, pady=6)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        tree = ttk.Treeview(left, columns=[c[0] for c in cols], show="headings", height=11)
        for cid, txt, w, anc in cols:
            tree.heading(cid, text=txt, anchor=anc)
            tree.column(cid, width=w, anchor=anc)
        vsb = ttk.Scrollbar(left, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        right = tk.Frame(bot, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=6, pady=6)
        right.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        fig = Figure(figsize=(6.2, 3.1), dpi=92, facecolor=CARD)
        fig.subplots_adjust(left=0.13, right=0.96, top=0.87, bottom=0.16)
        canvas = FigureCanvasTkAgg(fig, master=right)
        canvas.get_tk_widget().pack(fill="both", expand=True)
        return tree, fig, canvas

    @staticmethod
    def _fill_conv(conv_vars: dict[str, tk.StringVar], res: dict[str, Any]) -> None:
        conv_vars["dm"].set(f"{res['dias_m']:.0f}")
        conv_vars["dr"].set(f"{res['dias_r']:.0f}")
        conv_vars["freq"].set(f"{res['frecuencia']:.4f}")
        conv_vars["n_per"].set(f"{res['n_periodos']:.2f}")
        conv_vars["i_per"].set(fmt_pct(res["tasa_periodica"], 4))

    # ------------------------------------------------------------------ Tab 1: Interes Simple
    def _build_simple_tab(self) -> None:
        top = tk.Frame(self.tab_simple, bg=BG, padx=2, pady=6)
        top.pack(fill="x")

        self.sim_vf = self._build_pair_block(
            top,
            self._tr("sim_vf_title"),
            CYAN,
            {"monto": 1000, "monto_lbl": self._tr("lbl_cap_p"), "tasa_pct": 1.0, "n": 10, "um": "Semestral", "ur": "Trimestral", "res_lbl": self._tr("lbl_res_vf")},
            False,
            self._recalc_simple,
        )
        self.sim_vp = self._build_pair_block(
            top,
            self._tr("sim_vp_title"),
            WARN,
            {"monto": 1000, "monto_lbl": self._tr("lbl_fv_f"), "tasa_pct": 15.0, "n": 10, "um": "Anual", "ur": "Trimestral", "res_lbl": self._tr("lbl_res_vp")},
            False,
            self._recalc_simple,
        )

        self.tree_sim, self.fig_sim, self.canv_sim = self._build_bottom_schedule_and_chart(
            self.tab_simple,
            [("per", self._tr("col_per"), 70, "center"), ("flujo", self._tr("col_cap_flow"), 120, "e"), ("int", self._tr("col_sim_int"), 120, "e"), ("sal", self._tr("col_acc_bal"), 130, "e")],
        )

    def _recalc_simple(self) -> None:
        try:
            r_vf = calc_simple_interest(
                "VF",
                float(self.sim_vf["v_monto"].get() or 0),
                float(self.sim_vf["v_tasa"].get() or 0) / 100.0,
                float(self.sim_vf["v_tiempo"].get() or 0),
                self.sim_vf["v_um"].get(),
                self.sim_vf["v_ur"].get(),
                float(self.sim_vf["v_dm_c"].get() or 360),
                float(self.sim_vf["v_dr_c"].get() or 30),
            )
            self._fill_conv(self.sim_vf["conv"], r_vf)
            self.sim_vf["v_res"].set(fmt_money(r_vf["resultado"]))
            self.sim_vf["v_fac"].set(self._tr("fac_cap", f=r_vf['factor']))
            self.sim_vf["v_int"].set(self._tr("int_gen", v=fmt_money(r_vf['interes_total'])))
            self.latest_results["Interes_Simple_VF"] = r_vf

            r_vp = calc_simple_interest(
                "VP",
                float(self.sim_vp["v_monto"].get() or 0),
                float(self.sim_vp["v_tasa"].get() or 0) / 100.0,
                float(self.sim_vp["v_tiempo"].get() or 0),
                self.sim_vp["v_um"].get(),
                self.sim_vp["v_ur"].get(),
                float(self.sim_vp["v_dm_c"].get() or 360),
                float(self.sim_vp["v_dr_c"].get() or 30),
            )
            self._fill_conv(self.sim_vp["conv"], r_vp)
            self.sim_vp["v_res"].set(fmt_money(r_vp["resultado"]))
            self.sim_vp["v_fac"].set(self._tr("fac_upd", f=r_vp['factor']))
            self.sim_vp["v_int"].set(self._tr("disc_int", v=fmt_money(r_vp['interes_total'])))
            self.latest_results["Interes_Simple_VP"] = r_vp

            for iid in self.tree_sim.get_children():
                self.tree_sim.delete(iid)
            for row in r_vf["schedule"]:
                self.tree_sim.insert("", "end", values=[row["periodo"], fmt_money(row["flujo"]), fmt_money(row["interes"]), fmt_money(row["saldo"])])

            self.fig_sim.clear()
            ax = self.fig_sim.add_subplot(1, 1, 1)
            style_ax(ax, self._tr("ch_sim_title"))
            xs = [s["periodo"] for s in r_vf["schedule"]]
            ys = [s["saldo"] for s in r_vf["schedule"]]
            ax.plot(xs, ys, color=OK, linewidth=2.2, label=self._tr("ch_acc_bal"))
            ax.fill_between(xs, r_vf["capital_inicial"], ys, color=OK, alpha=0.14)
            ax.axhline(r_vf["capital_inicial"], color=ACCENT, linestyle="--", label=self._tr("ch_init_p"))
            ax.set_xlabel(self._tr("ch_per_x"))
            ax.set_ylabel("$")
            ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8)
            self.canv_sim.draw_idle()
        except Exception as exc:
            self.status_var.set(f"{self._tr('tab_simple').strip()}: {exc}")

    # ------------------------------------------------------------------ Tab 2: Interes Compuesto
    def _build_compound_tab(self) -> None:
        top = tk.Frame(self.tab_comp, bg=BG, padx=2, pady=6)
        top.pack(fill="x")

        self.cmp_vf = self._build_pair_block(
            top,
            self._tr("cmp_vf_title"),
            CYAN,
            {"monto": 1000, "monto_lbl": self._tr("lbl_cap_p"), "tasa_pct": 30.0, "n": 10, "um": "Anual", "ur": "Semestral", "tipo": "Nominal", "res_lbl": self._tr("lbl_res_vf")},
            True,
            self._recalc_compound,
        )
        self.cmp_vp = self._build_pair_block(
            top,
            self._tr("cmp_vp_title"),
            WARN,
            {"monto": 1000, "monto_lbl": self._tr("lbl_fv_f"), "tasa_pct": 15.0, "n": 10, "um": "Anual", "ur": "Trimestral", "tipo": "Nominal", "res_lbl": self._tr("lbl_res_vp")},
            True,
            self._recalc_compound,
        )

        # Quick inverse solver strip (Despejar n o i desde P y F)
        inv_bar = tk.Frame(self.tab_comp, bg=PANEL, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=5)
        inv_bar.pack(fill="x", padx=6, pady=(0, 4))
        self.cmp_inv_p = tk.StringVar(value="1000")
        self.cmp_inv_f = tk.StringVar(value="2500")
        self.cmp_inv_out = tk.StringVar(value="")
        tk.Label(inv_bar, text=self._tr("inv_bar"), bg=PANEL, fg=CYAN, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 8))
        tk.Label(inv_bar, text="P:", bg=PANEL, fg=TEXT).pack(side="left")
        ep = ttk.Entry(inv_bar, textvariable=self.cmp_inv_p, width=12)
        ep.pack(side="left", padx=(2, 8))
        tk.Label(inv_bar, text="F:", bg=PANEL, fg=TEXT).pack(side="left")
        ef = ttk.Entry(inv_bar, textvariable=self.cmp_inv_f, width=12)
        ef.pack(side="left", padx=(2, 10))
        ep.bind("<KeyRelease>", lambda _e: self._recalc_compound())
        ef.bind("<KeyRelease>", lambda _e: self._recalc_compound())
        tk.Label(inv_bar, textvariable=self.cmp_inv_out, bg=PANEL, fg=OK, font=("Segoe UI", 8, "bold")).pack(side="left")

        self.tree_cmp, self.fig_cmp, self.canv_cmp = self._build_bottom_schedule_and_chart(
            self.tab_comp,
            [("per", self._tr("col_per"), 65, "center"), ("flujo", self._tr("col_cap"), 110, "e"), ("int", self._tr("col_cmp_int"), 125, "e"), ("sal", self._tr("col_cmp_bal"), 130, "e"), ("sim", self._tr("col_sim_ref"), 115, "e")],
        )

    def _recalc_compound(self) -> None:
        try:
            r_vf = calc_compound_interest(
                "VF",
                float(self.cmp_vf["v_monto"].get() or 0),
                float(self.cmp_vf["v_tasa"].get() or 0) / 100.0,
                float(self.cmp_vf["v_tiempo"].get() or 0),
                self.cmp_vf["v_um"].get(),
                self.cmp_vf["v_ur"].get(),
                self.cmp_vf["v_tipo"].get(),
                self.cmp_vf["v_mod"].get(),
                self.cmp_vf["v_ebase"].get(),
                float(self.cmp_vf["v_dm_c"].get() or 360),
                float(self.cmp_vf["v_dr_c"].get() or 30),
            )
            self._fill_conv(self.cmp_vf["conv"], r_vf)
            self.cmp_vf["v_res"].set(fmt_money(r_vf["resultado"]))
            self.cmp_vf["v_fac"].set(self._tr("fac_cap", f=r_vf['factor']))
            self.cmp_vf["v_int"].set(self._tr("int_cmp_tot", v=fmt_money(r_vf['interes_total'])))
            self.latest_results["Interes_Compuesto_VF"] = r_vf

            r_vp = calc_compound_interest(
                "VP",
                float(self.cmp_vp["v_monto"].get() or 0),
                float(self.cmp_vp["v_tasa"].get() or 0) / 100.0,
                float(self.cmp_vp["v_tiempo"].get() or 0),
                self.cmp_vp["v_um"].get(),
                self.cmp_vp["v_ur"].get(),
                self.cmp_vp["v_tipo"].get(),
                self.cmp_vp["v_mod"].get(),
                self.cmp_vp["v_ebase"].get(),
                float(self.cmp_vp["v_dm_c"].get() or 360),
                float(self.cmp_vp["v_dr_c"].get() or 30),
            )
            self._fill_conv(self.cmp_vp["conv"], r_vp)
            self.cmp_vp["v_res"].set(fmt_money(r_vp["resultado"]))
            self.cmp_vp["v_fac"].set(self._tr("fac_disc", f=r_vp['factor']))
            self.cmp_vp["v_int"].set(self._tr("disc_int", v=fmt_money(r_vp['interes_total'])))
            self.latest_results["Interes_Compuesto_VP"] = r_vp

            # Despejes P -> F
            p_desp = float(self.cmp_inv_p.get() or 0)
            f_desp = float(self.cmp_inv_f.get() or 0)
            if p_desp > 0 and f_desp > 0 and r_vf["tasa_periodica"] > 0 and r_vf["n_periodos"] > 0:
                n_s = calc_compound_interest(
                    "DESPEJAR_N", p_desp, float(self.cmp_vf["v_tasa"].get() or 0) / 100.0,
                    float(self.cmp_vf["v_tiempo"].get() or 1), self.cmp_vf["v_um"].get(), self.cmp_vf["v_ur"].get(),
                    self.cmp_vf["v_tipo"].get(), self.cmp_vf["v_mod"].get(), self.cmp_vf["v_ebase"].get(), vf_objetivo=f_desp
                )
                i_s = calc_compound_interest(
                    "DESPEJAR_I", p_desp, float(self.cmp_vf["v_tasa"].get() or 0) / 100.0,
                    float(self.cmp_vf["v_tiempo"].get() or 1), self.cmp_vf["v_um"].get(), self.cmp_vf["v_ur"].get(),
                    self.cmp_vf["v_tipo"].get(), self.cmp_vf["v_mod"].get(), self.cmp_vf["v_ebase"].get(), vf_objetivo=f_desp
                )
                self.cmp_inv_out.set(
                    self._tr(
                        "inv_out",
                        rate=fmt_pct(r_vf["tasa_periodica"], 2),
                        np=n_s["n_periodos"],
                        res=n_s["resultado"],
                        um=self.cmp_vf["v_um"].get(),
                        n_ref=r_vf["n_periodos"],
                        ireq=fmt_pct(i_s["resultado"], 3),
                    )
                )

            for iid in self.tree_cmp.get_children():
                self.tree_cmp.delete(iid)
            for row in r_vf["schedule"]:
                self.tree_cmp.insert("", "end", values=[row["periodo"], fmt_money(row["flujo"]), fmt_money(row["interes"]), fmt_money(row["saldo"]), fmt_money(row["saldo_simple"])])

            self.fig_cmp.clear()
            ax = self.fig_cmp.add_subplot(1, 1, 1)
            style_ax(ax, self._tr("ch_cmp_title"))
            xs = [s["periodo"] for s in r_vf["schedule"]]
            yc = [s["saldo"] for s in r_vf["schedule"]]
            ys = [s["saldo_simple"] for s in r_vf["schedule"]]
            ax.plot(xs, yc, color=OK, linewidth=2.3, label=self._tr("ch_cmp_lbl"))
            ax.plot(xs, ys, color=WARN, linestyle="--", linewidth=1.8, label=self._tr("ch_sim_lbl"))
            ax.set_xlabel(self._tr("ch_per_x"))
            ax.set_ylabel("$")
            ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8)
            self.canv_cmp.draw_idle()
        except Exception as exc:
            self.status_var.set(f"{self._tr('tab_comp').strip()}: {exc}")

    # ------------------------------------------------------------------ Shared Series Tab (Anualidades & Gradientes)
    def _build_series_tab(
        self,
        parent: ttk.Frame,
        title: str,
        objectives: list[str],
        defaults: dict[str, Any],
        extra_label: str | None,
        on_change: Callable[[], None],
        cols: list[tuple[str, str, int, str]],
    ) -> dict[str, Any]:
        top = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=8)
        top.pack(fill="x", padx=6, pady=6)
        top.columnconfigure(0, weight=3)
        top.columnconfigure(1, weight=2)

        left = tk.Frame(top, bg=CARD)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        tk.Label(left, text=title, bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x", pady=(0, 6))

        form = tk.Frame(left, bg=CARD)
        form.pack(fill="x")
        for c in (1, 3, 5):
            form.columnconfigure(c, weight=1)

        v_obj = tk.StringVar(value=objectives[0])
        v_mod = tk.StringVar(value=defaults.get("mod", "Vencida"))
        v_monto = tk.StringVar(value=str(defaults["monto"]))
        v_extra = tk.StringVar(value=str(defaults.get("extra", "0")))
        v_tasa = tk.StringVar(value=str(defaults["tasa_pct"]))
        v_tiempo = tk.StringVar(value=str(defaults["n"]))
        v_um = tk.StringVar(value=defaults["um"])
        v_ur = tk.StringVar(value=defaults["ur"])
        v_tipo = tk.StringVar(value=defaults.get("tipo", "Nominal"))
        v_ebase = tk.StringVar(value="En unidad de la tasa (r)")
        v_dm_c = tk.StringVar(value="360")
        v_dr_c = tk.StringVar(value="30")

        def mk_cb(var: tk.StringVar, vals: list[str]) -> ttk.Combobox:
            cb = ttk.Combobox(form, textvariable=var, values=vals, state="readonly")
            cb.bind("<<ComboboxSelected>>", lambda _e: on_change())
            return cb

        def mk_ent(var: tk.StringVar) -> ttk.Entry:
            e = ttk.Entry(form, textvariable=var)
            e.bind("<KeyRelease>", lambda _e: on_change())
            return e

        # Row 0
        tk.Label(form, text=self._tr("lbl_objective"), bg=CARD, fg=TEXT).grid(row=0, column=0, sticky="w", pady=2, padx=(0, 4))
        mk_cb(v_obj, objectives).grid(row=0, column=1, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_modality"), bg=CARD, fg=TEXT).grid(row=0, column=2, sticky="w", pady=2, padx=(0, 4))
        mk_cb(v_mod, ["Vencida", "Anticipada"]).grid(row=0, column=3, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_rate_type_s"), bg=CARD, fg=TEXT).grid(row=0, column=4, sticky="w", pady=2, padx=(0, 4))
        mk_cb(v_tipo, ["Nominal", "Efectiva"]).grid(row=0, column=5, sticky="ew", pady=2)

        # Row 1
        tk.Label(form, text=defaults["monto_lbl"], bg=CARD, fg=TEXT).grid(row=1, column=0, sticky="w", pady=2, padx=(0, 4))
        mk_ent(v_monto).grid(row=1, column=1, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_rate_pct"), bg=CARD, fg=TEXT).grid(row=1, column=2, sticky="w", pady=2, padx=(0, 4))
        mk_ent(v_tasa).grid(row=1, column=3, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_time_n"), bg=CARD, fg=TEXT).grid(row=1, column=4, sticky="w", pady=2, padx=(0, 4))
        mk_ent(v_tiempo).grid(row=1, column=5, sticky="ew", pady=2)

        # Row 2
        tk.Label(form, text=self._tr("lbl_unit_m"), bg=CARD, fg=TEXT).grid(row=2, column=0, sticky="w", pady=2, padx=(0, 4))
        mk_cb(v_um, UNIT_OPTIONS).grid(row=2, column=1, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_unit_r"), bg=CARD, fg=TEXT).grid(row=2, column=2, sticky="w", pady=2, padx=(0, 4))
        mk_cb(v_ur, UNIT_OPTIONS).grid(row=2, column=3, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_eff_base"), bg=CARD, fg=TEXT).grid(row=2, column=4, sticky="w", pady=2, padx=(0, 4))
        mk_cb(v_ebase, ["En unidad de la tasa (r)", "En unidad de tiempo (m)"]).grid(row=2, column=5, sticky="ew", pady=2)

        # Row 3
        if extra_label:
            tk.Label(form, text=extra_label, bg=CARD, fg=WARN, font=("Segoe UI", 8, "bold")).grid(row=3, column=0, sticky="w", pady=2, padx=(0, 4))
            mk_ent(v_extra).grid(row=3, column=1, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_days_m"), bg=CARD, fg=TEXT).grid(row=3, column=2, sticky="w", pady=2, padx=(0, 4))
        mk_ent(v_dm_c).grid(row=3, column=3, sticky="ew", pady=2, padx=(0, 8))
        tk.Label(form, text=self._tr("lbl_days_r"), bg=CARD, fg=TEXT).grid(row=3, column=4, sticky="w", pady=2, padx=(0, 4))
        mk_ent(v_dr_c).grid(row=3, column=5, sticky="ew", pady=2)

        right = tk.Frame(top, bg=CARD)
        right.grid(row=0, column=1, sticky="nsew")
        conv = self._build_conversion_card(right)

        banner = tk.Frame(right, bg=SECTION_BG, highlightbackground=OK, highlightthickness=1, padx=10, pady=6)
        banner.pack(fill="both", expand=True)
        v_r_title = tk.StringVar(value=self._tr("res_main"))
        v_r_main = tk.StringVar(value="$ 0.00")
        v_r_sub = tk.StringVar(value="")
        tk.Label(banner, textvariable=v_r_title, bg=SECTION_BG, fg=CYAN, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(banner, textvariable=v_r_main, bg=SECTION_BG, fg=OK, font=("Segoe UI", 16, "bold")).pack(anchor="w")
        tk.Label(banner, textvariable=v_r_sub, bg=SECTION_BG, fg=TEXT, font=("Segoe UI", 8), justify="left").pack(anchor="w")

        tree, fig, canv = self._build_bottom_schedule_and_chart(parent, cols)

        return {
            "v_obj": v_obj, "v_mod": v_mod, "v_monto": v_monto, "v_extra": v_extra,
            "v_tasa": v_tasa, "v_tiempo": v_tiempo, "v_um": v_um, "v_ur": v_ur,
            "v_tipo": v_tipo, "v_ebase": v_ebase, "v_dm_c": v_dm_c, "v_dr_c": v_dr_c,
            "conv": conv, "v_r_title": v_r_title, "v_r_main": v_r_main, "v_r_sub": v_r_sub,
            "tree": tree, "fig": fig, "canv": canv,
        }

    # ------------------------------------------------------------------ Tab 3: Anualidades
    def _build_annuity_tab(self) -> None:
        objs = ["VP", "VF", "A_DESDE_VP", "A_DESDE_VF", "N_DESDE_VP", "N_DESDE_VF", "I_DESDE_VP"]
        self.ann_ui = self._build_series_tab(
            self.tab_ann,
            self._tr("ann_title"),
            objs,
            {"monto": 500000, "monto_lbl": self._tr("ann_monto_lbl"), "tasa_pct": 18.0, "n": 5, "um": "Anual", "ur": "Mensual", "tipo": "Nominal", "extra": "500000"},
            self._tr("ann_extra_lbl"),
            self._recalc_annuity,
            [("per", self._tr("col_per"), 65, "center"), ("flujo", self._tr("col_pmt_a"), 120, "e"), ("int", self._tr("col_int"), 120, "e"), ("sal", self._tr("col_bal"), 130, "e")],
        )

    def _recalc_annuity(self) -> None:
        ui = self.ann_ui
        try:
            res = calc_annuity(
                ui["v_obj"].get(),
                float(ui["v_monto"].get() or 0),
                float(ui["v_tasa"].get() or 0) / 100.0,
                float(ui["v_tiempo"].get() or 1),
                ui["v_um"].get(),
                ui["v_ur"].get(),
                ui["v_tipo"].get(),
                ui["v_mod"].get(),
                ui["v_ebase"].get(),
                float(ui["v_dm_c"].get() or 360),
                float(ui["v_dr_c"].get() or 30),
                float(ui["v_extra"].get() or 0),
            )
            self._fill_conv(ui["conv"], res)
            obj = res["objetivo"]
            if obj in ("N_DESDE_VP", "N_DESDE_VF"):
                ui["v_r_title"].set(self._tr("ann_nper_hdr", mod=res['modalidad'].upper()))
                ui["v_r_main"].set(self._tr("ann_pmts", v=res['resultado']))
            elif obj == "I_DESDE_VP":
                ui["v_r_title"].set(self._tr("ann_rate_hdr", mod=res['modalidad'].upper()))
                ui["v_r_main"].set(fmt_pct(res["resultado"], 4))
            else:
                ui["v_r_title"].set(f"{obj} ({res['modalidad'].upper()})")
                ui["v_r_main"].set(fmt_money(res["resultado"]))

            ui["v_r_sub"].set(self._tr("ann_sub", vp=fmt_money(res['vp']), vf=fmt_money(res['vf']), a=fmt_money(res['cuota'])))
            self.latest_results["Anualidades"] = res

            tr_w = ui["tree"]
            for iid in tr_w.get_children():
                tr_w.delete(iid)
            for row in res["schedule"]:
                tr_w.insert("", "end", values=[row["periodo"], fmt_money(row["flujo"]), fmt_money(row["interes"]), fmt_money(row["saldo"])])

            fig = ui["fig"]
            fig.clear()
            ax = fig.add_subplot(1, 1, 1)
            style_ax(ax, self._tr("ann_ch_title", mod=res['modalidad'].upper()))
            xs = [r["periodo"] for r in res["schedule"]]
            ys = [r["saldo"] for r in res["schedule"]]
            ax.bar(xs, ys, color=ACCENT, alpha=0.82, width=0.65)
            ax.set_xlabel(self._tr("col_per"))
            ax.set_ylabel(self._tr("ann_ch_y"))
            ui["canv"].draw_idle()
        except Exception as exc:
            self.status_var.set(f"{self._tr('tab_ann').strip()}: {exc}")

    # ------------------------------------------------------------------ Tab 4: Gradiente Aritmetico
    def _build_ga_tab(self) -> None:
        objs = ["VP", "VF", "A1_DESDE_VP", "A1_DESDE_VF"]
        self.ga_ui = self._build_series_tab(
            self.tab_ga,
            self._tr("ga_title"),
            objs,
            {"monto": 200000, "monto_lbl": self._tr("g_monto_lbl"), "tasa_pct": 15.0, "n": 5, "um": "Anual", "ur": "Trimestral", "tipo": "Nominal", "extra": "25000"},
            self._tr("ga_extra_lbl"),
            self._recalc_ga,
            [("per", self._tr("col_per"), 60, "center"), ("flujo", self._tr("col_pmt_ak"), 115, "e"), ("int", self._tr("col_int"), 105, "e"), ("vp", self._tr("col_vp_flow"), 115, "e"), ("sal", self._tr("col_fv_bal"), 120, "e")],
        )

    def _recalc_ga(self) -> None:
        ui = self.ga_ui
        try:
            res = calc_arithmetic_gradient(
                ui["v_obj"].get(),
                float(ui["v_monto"].get() or 0),
                float(ui["v_extra"].get() or 0),
                float(ui["v_tasa"].get() or 0) / 100.0,
                float(ui["v_tiempo"].get() or 1),
                ui["v_um"].get(),
                ui["v_ur"].get(),
                ui["v_tipo"].get(),
                ui["v_mod"].get(),
                ui["v_ebase"].get(),
                float(ui["v_dm_c"].get() or 360),
                float(ui["v_dr_c"].get() or 30),
            )
            self._fill_conv(ui["conv"], res)
            ui["v_r_title"].set(f"{res['objetivo']} — {self._tr('tab_ga').strip().upper()} ({res['modalidad'].upper()})")
            ui["v_r_main"].set(fmt_money(res["resultado"]))
            ui["v_r_sub"].set(
                f"VP: {fmt_money(res['vp'])}  |  VF: {fmt_money(res['vf'])}  |  A1: {fmt_money(res['a1'])}\n"
                f"P/A={res['p_a']:.3f}  |  P/G={res['p_g']:.3f}  |  F/A={res['f_a']:.3f}  |  F/G={res['f_g']:.3f}"
            )
            self.latest_results["Gradiente_Aritmetico"] = res

            tr_w = ui["tree"]
            for iid in tr_w.get_children():
                tr_w.delete(iid)
            for row in res["schedule"]:
                tr_w.insert("", "end", values=[row["periodo"], fmt_money(row["flujo"]), fmt_money(row["interes"]), fmt_money(row["vp_flujo"]), fmt_money(row["saldo"])])

            fig = ui["fig"]
            fig.clear()
            ax = fig.add_subplot(1, 1, 1)
            style_ax(ax, self._tr("ga_ch_title"))
            xs = [r["periodo"] for r in res["schedule"]]
            yf = [r["flujo"] for r in res["schedule"]]
            ax.bar(xs, yf, color=WARN, width=0.6)
            ax.set_xlabel(self._tr("col_per"))
            ax.set_ylabel(self._tr("ch_flow_y"))
            ui["canv"].draw_idle()
        except Exception as exc:
            self.status_var.set(f"{self._tr('tab_ga').strip()}: {exc}")

    # ------------------------------------------------------------------ Tab 5: Gradiente Geometrico
    def _build_gg_tab(self) -> None:
        objs = ["VP", "VF", "A1_DESDE_VP", "A1_DESDE_VF"]
        self.gg_ui = self._build_series_tab(
            self.tab_gg,
            self._tr("gg_title"),
            objs,
            {"monto": 200000, "monto_lbl": self._tr("g_monto_lbl"), "tasa_pct": 18.0, "n": 4, "um": "Anual", "ur": "Mensual", "tipo": "Nominal", "extra": "2.0"},
            self._tr("gg_extra_lbl"),
            self._recalc_gg,
            [("per", self._tr("col_per"), 60, "center"), ("flujo", self._tr("col_pmt_ak"), 115, "e"), ("int", self._tr("col_int"), 105, "e"), ("vp", self._tr("col_vp_flow"), 115, "e"), ("sal", self._tr("col_fv_bal"), 120, "e")],
        )

    def _recalc_gg(self) -> None:
        ui = self.gg_ui
        try:
            res = calc_geometric_gradient(
                ui["v_obj"].get(),
                float(ui["v_monto"].get() or 0),
                float(ui["v_extra"].get() or 0) / 100.0,
                float(ui["v_tasa"].get() or 0) / 100.0,
                float(ui["v_tiempo"].get() or 1),
                ui["v_um"].get(),
                ui["v_ur"].get(),
                ui["v_tipo"].get(),
                ui["v_mod"].get(),
                ui["v_ebase"].get(),
                float(ui["v_dm_c"].get() or 360),
                float(ui["v_dr_c"].get() or 30),
            )
            self._fill_conv(ui["conv"], res)
            ui["v_r_title"].set(f"{res['objetivo']} — {self._tr('tab_gg').strip().upper()} ({res['modalidad'].upper()})")
            ui["v_r_main"].set(fmt_money(res["resultado"]))
            ui["v_r_sub"].set(
                f"VP: {fmt_money(res['vp'])}  |  VF: {fmt_money(res['vf'])}  |  A1: {fmt_money(res['a1'])}\n"
                f"Factor P/A(g)={res['p_geo']:.4f}  |  Factor F/A(g)={res['f_geo']:.4f}"
            )
            self.latest_results["Gradiente_Geometrico"] = res

            tr_w = ui["tree"]
            for iid in tr_w.get_children():
                tr_w.delete(iid)
            for row in res["schedule"]:
                tr_w.insert("", "end", values=[row["periodo"], fmt_money(row["flujo"]), fmt_money(row["interes"]), fmt_money(row["vp_flujo"]), fmt_money(row["saldo"])])

            fig = ui["fig"]
            fig.clear()
            ax = fig.add_subplot(1, 1, 1)
            style_ax(ax, self._tr("gg_ch_title"))
            xs = [r["periodo"] for r in res["schedule"]]
            yf = [r["flujo"] for r in res["schedule"]]
            ax.bar(xs, yf, color=OK, width=0.6)
            ax.set_xlabel(self._tr("col_per"))
            ax.set_ylabel(self._tr("ch_flow_y"))
            ui["canv"].draw_idle()
        except Exception as exc:
            self.status_var.set(f"{self._tr('tab_gg').strip()}: {exc}")

    # ------------------------------------------------------------------ Tab 6: Tablas Amortizacion & Capitalizacion
    def _build_tables_tab(self) -> None:
        top = tk.Frame(self.tab_tables, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=8)
        top.pack(fill="x", padx=6, pady=6)

        r0 = tk.Frame(top, bg=CARD)
        r0.pack(fill="x", pady=(0, 6))
        self.tb_source = tk.StringVar(value="Sistema Independiente (Amort. / Capit.)")
        src_vals = [
            "Sistema Independiente (Amort. / Capit.)",
            "Sincronizar: Anualidades",
            "Sincronizar: Gradiente Aritmético",
            "Sincronizar: Gradiente Geométrico",
            "Sincronizar: Interés Compuesto (VF)",
            "Sincronizar: Interés Simple (VF)",
        ]
        tk.Label(r0, text=self._tr("tb_src_lbl"), bg=CARD, fg=CYAN, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
        cb_src = ttk.Combobox(r0, textvariable=self.tb_source, values=src_vals, state="readonly", width=36)
        cb_src.pack(side="left", padx=(0, 12))
        cb_src.bind("<<ComboboxSelected>>", lambda _e: self._recalc_tables())

        self.tb_sys = tk.StringVar(value=AMORT_SYSTEMS[0])
        tk.Label(r0, text=self._tr("tb_sys_lbl"), bg=CARD, fg=TEXT, font=("Segoe UI", 9)).pack(side="left", padx=(0, 4))
        cb_sys = ttk.Combobox(r0, textvariable=self.tb_sys, values=AMORT_SYSTEMS, state="readonly", width=44)
        cb_sys.pack(side="left", padx=(0, 8))
        cb_sys.bind("<<ComboboxSelected>>", lambda _e: self._recalc_tables())

        ttk.Button(r0, text=self._tr("tb_save_btn"), style="Warn.TButton", command=lambda: self._save_current_tab_to_db("Tablas Amort./Cap.")).pack(side="right")

        r1 = tk.Frame(top, bg=CARD)
        r1.pack(fill="x")
        self.tb_monto = tk.StringVar(value="25000000")
        self.tb_tasa = tk.StringVar(value="18.0")
        self.tb_n = tk.StringVar(value="2")
        self.tb_um = tk.StringVar(value="Anual")
        self.tb_ur = tk.StringVar(value="Mensual")
        self.tb_tipo = tk.StringVar(value="Nominal")
        self.tb_mod = tk.StringVar(value="Vencida")

        for lbl, w in [
            (self._tr("tb_monto_lbl"), ttk.Entry(r1, textvariable=self.tb_monto, width=14)),
            (self._tr("tb_tasa_lbl"), ttk.Entry(r1, textvariable=self.tb_tasa, width=8)),
            (self._tr("lbl_time_n"), ttk.Entry(r1, textvariable=self.tb_n, width=6)),
            (self._tr("tb_u_time"), ttk.Combobox(r1, textvariable=self.tb_um, values=UNIT_OPTIONS, state="readonly", width=11)),
            (self._tr("tb_u_rate"), ttk.Combobox(r1, textvariable=self.tb_ur, values=UNIT_OPTIONS, state="readonly", width=11)),
            (self._tr("tb_type"), ttk.Combobox(r1, textvariable=self.tb_tipo, values=["Nominal", "Efectiva"], state="readonly", width=10)),
            (self._tr("lbl_modality"), ttk.Combobox(r1, textvariable=self.tb_mod, values=["Vencida", "Anticipada"], state="readonly", width=11)),
        ]:
            tk.Label(r1, text=lbl, bg=CARD, fg=TEXT, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(4, 2))
            w.pack(side="left", padx=(0, 6))
            if isinstance(w, ttk.Entry):
                w.bind("<KeyRelease>", lambda _e: self._recalc_tables())
            else:
                w.bind("<<ComboboxSelected>>", lambda _e: self._recalc_tables())

        # KPI Strip
        krow = tk.Frame(self.tab_tables, bg=BG)
        krow.pack(fill="x", padx=6, pady=(0, 4))
        for i in range(4):
            krow.columnconfigure(i, weight=1, uniform="tkpi")
        self.tb_kpis: list[tuple[tk.StringVar, tk.StringVar]] = []
        for idx, (tit, col) in enumerate([(self._tr("tb_kpi_1"), CYAN), (self._tr("tb_kpi_2"), ACCENT), (self._tr("tb_kpi_3"), WARN), (self._tr("tb_kpi_4"), OK)]):
            c = tk.Frame(krow, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
            c.grid(row=0, column=idx, sticky="nsew", padx=3)
            tk.Frame(c, bg=col, height=3).pack(fill="x")
            b = tk.Frame(c, bg=CARD, padx=8, pady=5)
            b.pack(fill="both", expand=True)
            tk.Label(b, text=tit, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
            v_val = tk.StringVar(value="$ 0.00")
            v_sub = tk.StringVar(value="")
            tk.Label(b, textvariable=v_val, bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"), anchor="w").pack(fill="x")
            tk.Label(b, textvariable=v_sub, bg=CARD, fg=col, font=("Segoe UI", 8), anchor="w").pack(fill="x")
            self.tb_kpis.append((v_val, v_sub))

        cols = [
            ("per", self._tr("col_per"), 60, "center"),
            ("si", self._tr("tb_col_si"), 120, "e"),
            ("flujo", self._tr("tb_col_fl"), 120, "e"),
            ("int", self._tr("col_int"), 110, "e"),
            ("amort", self._tr("tb_col_am"), 130, "e"),
            ("sf", self._tr("tb_col_sf"), 125, "e"),
        ]
        self.tree_tables, self.fig_tables, self.canv_tables = self._build_bottom_schedule_and_chart(self.tab_tables, cols)

    def _render_schedule_in_tables_tab(self, title: str, tabla_tipo: str, sched: list[dict[str, Any]], meta: dict[str, Any]) -> None:
        self._active_table_bundle = {"title": title, "tabla_tipo": tabla_tipo, "schedule": sched, **meta}
        for iid in self.tree_tables.get_children():
            self.tree_tables.delete(iid)

        tot_flujo = sum(float(r.get("flujo", 0.0)) for r in sched)
        tot_int = sum(float(r.get("interes", 0.0)) for r in sched)
        tot_amort = sum(float(r.get("amortizacion", 0.0)) for r in sched)
        saldo_fin = float(sched[-1].get("saldo", 0.0)) if sched else 0.0

        for r in sched:
            self.tree_tables.insert(
                "",
                "end",
                values=[
                    r["periodo"],
                    fmt_money(r.get("saldo_inicial", 0.0)),
                    fmt_money(r.get("flujo", 0.0)),
                    fmt_money(r.get("interes", 0.0)),
                    fmt_money(r.get("amortizacion", r.get("flujo", 0.0) - r.get("interes", 0.0))),
                    fmt_money(r.get("saldo", 0.0)),
                ],
            )
        if sched:
            self.tree_tables.insert(
                "",
                "end",
                values=["TOTAL", "-", fmt_money(tot_flujo), fmt_money(tot_int), fmt_money(tot_amort), fmt_money(saldo_fin)],
            )

        self.tb_kpis[0][0].set(tabla_tipo.upper())
        self.tb_kpis[0][1].set(self._tr("tb_sub_1", n=len(sched), rate=fmt_pct(meta.get('tasa_periodica', 0.0), 3)))
        self.tb_kpis[1][0].set(fmt_money(tot_flujo))
        self.tb_kpis[1][1].set(title[:32])
        self.tb_kpis[2][0].set(fmt_money(tot_int))
        self.tb_kpis[2][1].set(self._tr("tb_sub_3", v=fmt_money(tot_amort)))
        self.tb_kpis[3][0].set(fmt_money(saldo_fin))
        self.tb_kpis[3][1].set(self._tr("tb_close_0") if tabla_tipo == "Amortización" else self._tr("tb_goal_fv"))

        self.fig_tables.clear()
        ax = self.fig_tables.add_subplot(1, 1, 1)
        style_ax(ax, self._tr("tb_ch_title", kind=tabla_tipo.upper()))
        if sched:
            # Skip period 0 for stacked bars if 0-indexed initial deposit
            plot_rows = [r for r in sched if int(r["periodo"]) >= 1]
            if plot_rows:
                xs = [r["periodo"] for r in plot_rows]
                y_int = [float(r.get("interes", 0.0)) for r in plot_rows]
                y_cap = [abs(float(r.get("amortizacion", 0.0))) for r in plot_rows]
                ax.bar(xs, y_cap, color=OK, label=self._tr("tb_ch_cap"))
                ax.bar(xs, y_int, bottom=y_cap, color=WARN, label=self._tr("col_int"))
                ax.set_xlabel(self._tr("col_per"))
                ax.set_ylabel("$")
                ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8)
        self.canv_tables.draw_idle()

    def _recalc_tables(self) -> None:
        src = self.tb_source.get()
        try:
            if src.startswith("Sistema Independiente"):
                res = build_custom_amort_cap_table(
                    self.tb_sys.get(),
                    float(self.tb_monto.get() or 0),
                    float(self.tb_tasa.get() or 0) / 100.0,
                    float(self.tb_n.get() or 1),
                    self.tb_um.get(),
                    self.tb_ur.get(),
                    self.tb_tipo.get(),
                    self.tb_mod.get(),
                )
                self.latest_results["Tabla_Amort_Cap"] = res
                self._render_schedule_in_tables_tab(res["sistema"], res["tabla_tipo"], res["schedule"], res)
            else:
                key_map = {
                    "Sincronizar: Anualidades": "Anualidades",
                    "Sincronizar: Gradiente Aritmético": "Gradiente_Aritmetico",
                    "Sincronizar: Gradiente Geométrico": "Gradiente_Geometrico",
                    "Sincronizar: Interés Compuesto (VF)": "Interes_Compuesto_VF",
                    "Sincronizar: Interés Simple (VF)": "Interes_Simple_VF",
                }
                res = self.latest_results.get(key_map.get(src, "Anualidades"))
                if res:
                    self._render_schedule_in_tables_tab(
                        src.replace("Sincronizar: ", ""),
                        res.get("tabla_tipo", "Amortización"),
                        res.get("schedule", []),
                        res,
                    )
        except Exception as exc:
            self.status_var.set(f"Tablas: {exc}")

    # ------------------------------------------------------------------ Tab 7: Conversor Universal de Tasas
    def _build_rates_tab(self) -> None:
        top = tk.Frame(self.tab_rates, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=14, pady=12)
        top.pack(fill="x", padx=8, pady=8)

        tk.Label(top, text=self._tr("rt_title"), bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 8))

        row = tk.Frame(top, bg=CARD)
        row.pack(fill="x")
        self.rt_val = tk.StringVar(value="18.0")
        self.rt_unit = tk.StringVar(value="Anual")
        self.rt_tipo = tk.StringVar(value="Nominal")
        self.rt_mod = tk.StringVar(value="Vencida")
        self.rt_days = tk.StringVar(value="360")
        self.rt_tea = tk.StringVar(value="TEA (EA): 0.0000%")

        for lbl, w in [
            (self._tr("rt_val"), ttk.Entry(row, textvariable=self.rt_val, width=10)),
            (self._tr("rt_unit"), ttk.Combobox(row, textvariable=self.rt_unit, values=UNIT_OPTIONS, state="readonly", width=14)),
            (self._tr("tb_type"), ttk.Combobox(row, textvariable=self.rt_tipo, values=["Efectiva", "Nominal"], state="readonly", width=11)),
            (self._tr("lbl_modality"), ttk.Combobox(row, textvariable=self.rt_mod, values=["Vencida", "Anticipada"], state="readonly", width=12)),
            (self._tr("rt_days"), ttk.Entry(row, textvariable=self.rt_days, width=8)),
        ]:
            tk.Label(row, text=lbl, bg=CARD, fg=TEXT, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(6, 4))
            w.pack(side="left", padx=(0, 8))
            if isinstance(w, ttk.Entry):
                w.bind("<KeyRelease>", lambda _e: self._recalc_rates())
            else:
                w.bind("<<ComboboxSelected>>", lambda _e: self._recalc_rates())

        tk.Label(top, textvariable=self.rt_tea, bg=CARD, fg=OK, font=("Segoe UI", 14, "bold"), anchor="w").pack(fill="x", pady=(10, 0))

        cols = ["uni", "dias", "m", "ev", "ea", "nv", "na"]
        self.tree_rates = ttk.Treeview(self.tab_rates, columns=cols, show="headings", height=12)
        for cid, txt, w, anc in [
            ("uni", self._tr("rt_col_uni"), 170, "w"),
            ("dias", self._tr("rt_col_days"), 80, "center"),
            ("m", self._tr("rt_col_m"), 95, "center"),
            ("ev", self._tr("rt_col_ev"), 190, "e"),
            ("ea", self._tr("rt_col_ea"), 190, "e"),
            ("nv", self._tr("rt_col_nv"), 180, "e"),
            ("na", self._tr("rt_col_na"), 180, "e"),
        ]:
            self.tree_rates.heading(cid, text=txt, anchor=anc)
            self.tree_rates.column(cid, width=w, anchor=anc)
        self.tree_rates.pack(fill="both", expand=True, padx=8, pady=(0, 8))

    def _recalc_rates(self) -> None:
        try:
            res = convert_interest_rate_table(
                float(self.rt_val.get() or 0) / 100.0,
                self.rt_unit.get(),
                self.rt_tipo.get(),
                self.rt_mod.get(),
                float(self.rt_days.get() or 360),
            )
            self.rt_tea.set(self._tr("rt_tea_lbl", tea=fmt_pct(res['tea'], 4)))
            for iid in self.tree_rates.get_children():
                self.tree_rates.delete(iid)
            for r in res["rows"]:
                self.tree_rates.insert(
                    "",
                    "end",
                    values=[
                        r["unidad"],
                        f"{r['dias']}",
                        f"{r['m']:.2f}",
                        fmt_pct(r["efectiva_vencida"], 4),
                        fmt_pct(r["efectiva_anticipada"], 4),
                        fmt_pct(r["nominal_vencida"], 4),
                        fmt_pct(r["nominal_anticipada"], 4),
                    ],
                )
        except Exception as exc:
            self.status_var.set(f"Conversor: {exc}")

    # ------------------------------------------------------------------ Tab 8: Base de Datos SQLite (Historial de Calculos + Fotos)
    def _build_db_tab(self) -> None:
        top = tk.Frame(self.tab_db, bg=PANEL, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=8)
        top.pack(fill="x", padx=6, pady=6)

        tk.Label(top, text=self._tr("db_title"), bg=PANEL, fg=CYAN, font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 14))

        all_lbl = self._tr("db_all")
        self.db_filter = tk.StringVar(value=all_lbl)
        self.db_search = tk.StringVar(value="")
        mods = [all_lbl, "Interés Simple (VF)", "Interés Simple (VP)", "Interés Compuesto (VF)", "Interés Compuesto (VP)", "Anualidades", "Gradiente Aritmético", "Gradiente Geométrico", "Tablas Amort./Cap."]
        cb_f = ttk.Combobox(top, textvariable=self.db_filter, values=mods, state="readonly", width=24)
        cb_f.pack(side="left", padx=4)
        cb_f.bind("<<ComboboxSelected>>", lambda _e: self._refresh_db_table())

        tk.Label(top, text=self._tr("db_search"), bg=PANEL, fg=TEXT).pack(side="left", padx=(10, 4))
        es = ttk.Entry(top, textvariable=self.db_search, width=20)
        es.pack(side="left", padx=(0, 10))
        es.bind("<KeyRelease>", lambda _e: self._refresh_db_table())

        ttk.Button(top, text=self._tr("db_export"), style="Success.TButton", command=self._export_db_excel).pack(side="right", padx=4)

        paned = tk.PanedWindow(self.tab_db, orient="horizontal", bg=BG, sashwidth=6, sashrelief="flat")
        paned.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        left_pane = tk.Frame(paned, bg=BG)
        right_pane = tk.Frame(paned, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=10, width=360)
        paned.add(left_pane, minsize=720)
        paned.add(right_pane, minsize=330)

        cols = ["id", "foto", "dt", "lbl", "mod", "obj", "np", "rate", "vp", "vf", "res"]
        self.tree_db = ttk.Treeview(left_pane, columns=cols, show="headings", height=20)
        for cid, txt, w, anc in [
            ("id", "ID", 40, "center"),
            ("foto", "📷", 42, "center"),
            ("dt", self._tr("db_col_dt"), 125, "center"),
            ("lbl", self._tr("db_col_lbl"), 180, "w"),
            ("mod", self._tr("db_col_mod"), 135, "w"),
            ("obj", self._tr("db_col_obj"), 105, "w"),
            ("np", self._tr("db_col_np"), 65, "e"),
            ("rate", self._tr("db_col_rate"), 75, "e"),
            ("vp", "VP / P", 105, "e"),
            ("vf", "VF / F", 105, "e"),
            ("res", self._tr("db_col_res"), 115, "e"),
        ]:
            self.tree_db.heading(cid, text=txt, anchor=anc)
            self.tree_db.column(cid, width=w, anchor=anc)
        self.tree_db.pack(fill="both", expand=True)
        self.tree_db.bind("<<TreeviewSelect>>", lambda _e: self._on_db_row_selected())
        self.tree_db.bind("<Double-1>", lambda _e: self._load_selected_from_db())

        bot = tk.Frame(left_pane, bg=BG, pady=6)
        bot.pack(fill="x")
        ttk.Button(bot, text=self._tr("db_btn_load"), style="Accent.TButton", command=self._load_selected_from_db).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text=self._tr("db_btn_view"), style="Success.TButton", command=self._view_selected_table_from_db).pack(side="left", padx=(0, 6))
        ttk.Button(bot, text=self._tr("db_btn_del"), style="Danger.TButton", command=self._delete_selected_from_db).pack(side="right")

        # Right: Photo Viewer for selected DB calculation
        tk.Label(right_pane, text=self._tr("db_photo_hdr"), bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.var_db_photo_title = tk.StringVar(value=self._tr("db_photo_sel"))
        tk.Label(right_pane, textvariable=self.var_db_photo_title, bg=CARD, fg=MUTED, font=("Segoe UI", 8), wraplength=320, justify="left").pack(anchor="w", pady=(2, 6))

        preview_box = tk.Frame(right_pane, bg=BG, highlightbackground=ACCENT, highlightthickness=1, height=340)
        preview_box.pack(fill="both", expand=True, pady=(0, 8))
        preview_box.pack_propagate(False)
        self.lbl_db_photo = tk.Label(preview_box, text=self._tr("db_photo_empty"), bg=BG, fg=MUTED, font=("Segoe UI", 9))
        self.lbl_db_photo.pack(fill="both", expand=True)
        self.lbl_db_photo.bind("<Double-1>", lambda _e: self._open_selected_db_lightbox())

        rbtns1 = tk.Frame(right_pane, bg=CARD)
        rbtns1.pack(fill="x", pady=(0, 4))
        ttk.Button(rbtns1, text=self._tr("db_btn_attach"), style="Accent.TButton", command=self._attach_photo_to_selected_db).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(rbtns1, text=self._tr("btn_paste"), style="Ghost.TButton", command=self._paste_photo_to_selected_db).pack(side="left")

        rbtns2 = tk.Frame(right_pane, bg=CARD)
        rbtns2.pack(fill="x")
        ttk.Button(rbtns2, text=self._tr("db_btn_zoom"), style="Success.TButton", command=self._open_selected_db_lightbox).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(rbtns2, text=self._tr("db_btn_rm_photo"), style="Danger.TButton", command=self._remove_photo_from_selected_db).pack(side="left")

    def _refresh_db_table(self) -> None:
        for iid in self.tree_db.get_children():
            self.tree_db.delete(iid)
        filt = self.db_filter.get()
        if filt == self._tr("db_all"):
            filt = "Todos"
        for r in self.repo.list_calculations(filt, self.db_search.get()):
            has_pic = f"📷 {self._tr('yes')}" if self.repo.resolve_media_path(r.get("photo_rel_path")) else "—"
            self.tree_db.insert(
                "",
                "end",
                iid=str(r["id"]),
                values=[
                    r["id"],
                    has_pic,
                    r["created_at"],
                    r["label"],
                    r["module_name"],
                    r["objective"],
                    f"{r['n_periodos']:.2f}",
                    fmt_pct(r["tasa_periodica"], 3),
                    fmt_money(r["vp"]),
                    fmt_money(r["vf"]),
                    r["resultado_texto"],
                ],
            )
        self._on_db_row_selected()

    # ------------------------------------------------------------------ Photo Helpers & Lightbox
    def _refresh_header_photo_thumb(self) -> None:
        p = self.repo.resolve_media_path(self.active_photo_rel)
        img = load_tk_image(p, (44, 44))
        if img is not None:
            self._hdr_photo_tk = img
            self.lbl_hdr_photo.configure(image=img, text="")
        else:
            self._hdr_photo_tk = None
            self.lbl_hdr_photo.configure(image="", text=self._tr("no_photo"))

    def _upload_active_photo(self) -> None:
        path = filedialog.askopenfilename(title=self._tr("dlg_photo_pick"), filetypes=IMAGE_FILETYPES, parent=self)
        if not path:
            return
        try:
            self.active_photo_rel = self.repo.save_exercise_photo(path)
            self._refresh_header_photo_thumb()
            self.status_var.set(self._tr("st_photo_ready"))
        except Exception as exc:
            messagebox.showerror(self._tr("dlg_photo_err"), str(exc), parent=self)

    def _grab_clipboard_image(self) -> Image.Image | None:
        try:
            clip = ImageGrab.grabclipboard()
        except Exception:
            return None
        if isinstance(clip, Image.Image):
            return clip
        if isinstance(clip, list):
            for item in clip:
                p = Path(str(item))
                if p.is_file():
                    try:
                        with Image.open(p) as im:
                            return im.copy()
                    except Exception:
                        pass
        return None

    def _paste_clipboard_photo(self) -> None:
        im = self._grab_clipboard_image()
        if im is None:
            messagebox.showinfo(self._tr("dlg_clip_title"), self._tr("dlg_clip_msg"), parent=self)
            return
        self.active_photo_rel = self.repo.save_exercise_pil_image(im)
        self._refresh_header_photo_thumb()
        self.status_var.set(self._tr("st_clip_ready"))

    def _open_lightbox(self, img_path: Path | None, title: str) -> None:
        if not img_path or not img_path.is_file():
            messagebox.showinfo(self._tr("dlg_nophoto_t"), self._tr("dlg_nophoto_m"), parent=self)
            return
        win = tk.Toplevel(self)
        win.title(self._tr("dlg_lb_title", title=title))
        win.geometry("920x680")
        win.configure(bg=BG)
        tk_img = load_tk_image(img_path, (880, 620))
        if tk_img is None:
            win.destroy()
            return
        self._modal_photo_tk = tk_img
        tk.Label(win, text=title, bg=PANEL, fg=CYAN, font=("Segoe UI", 10, "bold"), pady=8).pack(fill="x")
        lbl = tk.Label(win, image=tk_img, bg=BG)
        lbl.image = tk_img
        lbl.pack(fill="both", expand=True, padx=12, pady=12)

    def _open_active_photo_lightbox(self) -> None:
        p = self.repo.resolve_media_path(self.active_photo_rel)
        self._open_lightbox(p, self._tr("dlg_active_ex"))

    def _on_db_row_selected(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            self._db_photo_tk = None
            self.lbl_db_photo.configure(image="", text=self._tr("db_photo_sel"))
            self.var_db_photo_title.set(self._tr("db_photo_sel"))
            return
        rec = self.repo.get_calculation(int(sel[0]))
        if not rec:
            return
        self.var_db_photo_title.set(f"#{rec['id']} — {rec['label']} ({rec['module_name']})")
        p = self.repo.resolve_media_path(rec.get("photo_rel_path"))
        img = load_tk_image(p, (320, 320))
        if img is not None:
            self._db_photo_tk = img
            self.lbl_db_photo.configure(image=img, text="")
        else:
            self._db_photo_tk = None
            self.lbl_db_photo.configure(image="", text=self._tr("db_photo_empty"))

    def _attach_photo_to_selected_db(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            messagebox.showwarning(self._tr("dlg_sel_t"), self._tr("dlg_sel_m"), parent=self)
            return
        cid = int(sel[0])
        path = filedialog.askopenfilename(title=self._tr("dlg_photo_pick"), filetypes=IMAGE_FILETYPES, parent=self)
        if not path:
            return
        rel = self.repo.save_exercise_photo(path)
        self.repo.update_calculation_photo(cid, rel)
        self._refresh_db_table()
        self.tree_db.selection_set(str(cid))
        self._on_db_row_selected()
        self.status_var.set(self._tr("st_photo_attached", cid=cid))

    def _paste_photo_to_selected_db(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            messagebox.showwarning(self._tr("dlg_sel_t"), self._tr("dlg_sel_m"), parent=self)
            return
        im = self._grab_clipboard_image()
        if im is None:
            messagebox.showinfo(self._tr("dlg_clip_title"), self._tr("dlg_clip_msg"), parent=self)
            return
        cid = int(sel[0])
        rel = self.repo.save_exercise_pil_image(im)
        self.repo.update_calculation_photo(cid, rel)
        self._refresh_db_table()
        self.tree_db.selection_set(str(cid))
        self._on_db_row_selected()
        self.status_var.set(self._tr("st_clip_attached", cid=cid))

    def _remove_photo_from_selected_db(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            return
        cid = int(sel[0])
        self.repo.update_calculation_photo(cid, "")
        self._refresh_db_table()
        self.tree_db.selection_set(str(cid))
        self._on_db_row_selected()

    def _open_selected_db_lightbox(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            return
        rec = self.repo.get_calculation(int(sel[0]))
        if not rec:
            return
        self._open_lightbox(self.repo.resolve_media_path(rec.get("photo_rel_path")), f"#{rec['id']} — {rec['label']}")

    @staticmethod
    def _extract_pair_inputs(ui: dict[str, Any]) -> dict[str, Any]:
        return {
            "v_monto": ui["v_monto"].get(),
            "v_tasa": ui["v_tasa"].get(),
            "v_tiempo": ui["v_tiempo"].get(),
            "v_um": ui["v_um"].get(),
            "v_ur": ui["v_ur"].get(),
            "v_dm_c": ui["v_dm_c"].get(),
            "v_dr_c": ui["v_dr_c"].get(),
            "v_tipo": ui["v_tipo"].get(),
            "v_mod": ui["v_mod"].get(),
            "v_ebase": ui["v_ebase"].get(),
        }

    @staticmethod
    def _extract_series_inputs(ui: dict[str, Any]) -> dict[str, Any]:
        return {
            k: ui[k].get()
            for k in ("v_obj", "v_mod", "v_monto", "v_extra", "v_tasa", "v_tiempo", "v_um", "v_ur", "v_tipo", "v_ebase", "v_dm_c", "v_dr_c")
        }

    def _save_current_tab_to_db(self, forced_module: str | None = None) -> None:
        tab_idx = self.nb.index(self.nb.select()) if forced_module is None else 5
        if forced_module is None and tab_idx == 0:
            which = "VP" if messagebox.askyesno(self._tr("dlg_choose_blk"), self._tr("dlg_choose_sim"), parent=self) else "VF"
            res = self.latest_results.get(f"Interes_Simple_{which}")
            mod_key = f"simple_{which.lower()}"
            mod_name = f"Interés Simple ({which})"
            inputs = self._extract_pair_inputs(self.sim_vp if which == "VP" else self.sim_vf)
            vp_v, vf_v, cuo_v = res["capital_inicial"], res["valor_futuro"], 0.0
            res_txt = fmt_money(res["resultado"])
        elif forced_module is None and tab_idx == 1:
            which = "VP" if messagebox.askyesno(self._tr("dlg_choose_blk"), self._tr("dlg_choose_cmp"), parent=self) else "VF"
            res = self.latest_results.get(f"Interes_Compuesto_{which}")
            mod_key = f"comp_{which.lower()}"
            mod_name = f"Interés Compuesto ({which})"
            inputs = self._extract_pair_inputs(self.cmp_vp if which == "VP" else self.cmp_vf)
            vp_v, vf_v, cuo_v = res["capital_inicial"], res["valor_futuro"], 0.0
            res_txt = fmt_money(res["resultado"])
        elif forced_module is None and tab_idx == 2:
            res = self.latest_results.get("Anualidades")
            mod_key, mod_name = "annuity", "Anualidades"
            inputs = self._extract_series_inputs(self.ann_ui)
            vp_v, vf_v, cuo_v = res["vp"], res["vf"], res["cuota"]
            res_txt = self.ann_ui["v_r_main"].get()
        elif forced_module is None and tab_idx == 3:
            res = self.latest_results.get("Gradiente_Aritmetico")
            mod_key, mod_name = "grad_arith", "Gradiente Aritmético"
            inputs = self._extract_series_inputs(self.ga_ui)
            vp_v, vf_v, cuo_v = res["vp"], res["vf"], res["a1"]
            res_txt = self.ga_ui["v_r_main"].get()
        elif forced_module is None and tab_idx == 4:
            res = self.latest_results.get("Gradiente_Geometrico")
            mod_key, mod_name = "grad_geom", "Gradiente Geométrico"
            inputs = self._extract_series_inputs(self.gg_ui)
            vp_v, vf_v, cuo_v = res["vp"], res["vf"], res["a1"]
            res_txt = self.gg_ui["v_r_main"].get()
        else:
            b = self._active_table_bundle
            res = b
            mod_key, mod_name = "amort_cap", "Tablas Amort./Cap."
            inputs = {
                "tb_source": self.tb_source.get(),
                "tb_sys": self.tb_sys.get(),
                "tb_monto": self.tb_monto.get(),
                "tb_tasa": self.tb_tasa.get(),
                "tb_n": self.tb_n.get(),
                "tb_um": self.tb_um.get(),
                "tb_ur": self.tb_ur.get(),
                "tb_tipo": self.tb_tipo.get(),
                "tb_mod": self.tb_mod.get(),
            }
            vp_v = float(b.get("vp", 0.0))
            vf_v = float(b.get("vf", 0.0))
            cuo_v = float(b.get("cuota", 0.0))
            res_txt = f"{b.get('tabla_tipo', 'Tabla')} ({len(b.get('schedule', []))}p)"

        if not res:
            messagebox.showwarning(self._tr("dlg_nocalc_t"), self._tr("dlg_nocalc_m"), parent=self)
            return

        label = simpledialog.askstring(self._tr("dlg_save_t"), self._tr("dlg_save_p", mod=mod_name), parent=self)
        if label is None:
            return
        cid = self.repo.save_calculation(
            label=label,
            module_key=mod_key,
            module_name=mod_name,
            objective=str(res.get("objetivo", res.get("modo", mod_name))),
            tabla_tipo=str(res.get("tabla_tipo", "Capitalización")),
            n_periodos=float(res.get("n_periodos", len(res.get("schedule", [])))),
            tasa_periodica=float(res.get("tasa_periodica", 0.0)),
            vp=float(vp_v),
            vf=float(vf_v),
            cuota=float(cuo_v),
            resultado_texto=res_txt,
            inputs=inputs,
            schedule=res.get("schedule", []),
            photo_rel_path=self.active_photo_rel,
        )
        self._refresh_db_table()
        self.status_var.set(self._tr("st_saved_cid", cid=cid))

    def _load_selected_from_db(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            return
        rec = self.repo.get_calculation(int(sel[0]))
        if not rec:
            return
        mk = rec["module_key"]
        inp = rec["inputs"]
        target_map = {
            "simple_vf": (self.sim_vf, 0),
            "simple_vp": (self.sim_vp, 0),
            "comp_vf": (self.cmp_vf, 1),
            "comp_vp": (self.cmp_vp, 1),
            "annuity": (self.ann_ui, 2),
            "grad_arith": (self.ga_ui, 3),
            "grad_geom": (self.gg_ui, 4),
        }
        if mk in target_map:
            ui, t_idx = target_map[mk]
            for k, val in inp.items():
                if k in ui and hasattr(ui[k], "set"):
                    ui[k].set(str(val))
            self.recalculate_all()
            self.nb.select(t_idx)
        elif mk == "amort_cap":
            for k, val in inp.items():
                if hasattr(self, k):
                    getattr(self, k).set(str(val))
            self._recalc_tables()
            self.nb.select(5)
        self.active_photo_rel = rec.get("photo_rel_path", "")
        self._refresh_header_photo_thumb()
        self.status_var.set(self._tr("st_loaded_cid", cid=rec['id'], lbl=rec['label']))

    def _view_selected_table_from_db(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            return
        rec = self.repo.get_calculation(int(sel[0]))
        if not rec:
            return
        self._render_schedule_in_tables_tab(rec["label"], rec["tabla_tipo"], rec["schedule"], rec)
        self.nb.select(5)

    def _delete_selected_from_db(self) -> None:
        sel = self.tree_db.selection()
        if not sel:
            return
        self.repo.delete_calculation(int(sel[0]))
        self._refresh_db_table()
        self.status_var.set(self._tr("st_deleted"))

    def _export_db_excel(self) -> None:
        path = filedialog.asksaveasfilename(
            title=self._tr("dlg_exp_db_t"),
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="historial_base_datos_tvm.xlsx",
            parent=self,
        )
        if not path:
            return
        self.repo.export_history_excel(path)
        self.status_var.set(self._tr("st_exp_db", name=Path(path).name))

    # ------------------------------------------------------------------ Global Actions
    def recalculate_all(self) -> None:
        self._recalc_simple()
        self._recalc_compound()
        self._recalc_annuity()
        self._recalc_ga()
        self._recalc_gg()
        self._recalc_tables()
        self._recalc_rates()
        self.status_var.set(self._tr("status_recalc"))

    def _export_excel(self) -> None:
        path = filedialog.asksaveasfilename(
            title=self._tr("dlg_exp_t"),
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="reporte_valor_presente_futuro.xlsx",
            parent=self,
        )
        if not path:
            return
        try:
            export_tvm_excel(path, self.latest_results)
            self.status_var.set(self._tr("st_exp_ok", name=Path(path).name))
            messagebox.showinfo(self._tr("dlg_exp_ok"), self._tr("dlg_exp_saved", path=path), parent=self)
        except Exception as exc:
            messagebox.showerror(self._tr("dlg_exp_err"), str(exc), parent=self)


def main() -> None:
    app = TvmApp()
    app.mainloop()


if __name__ == "__main__":
    main()
