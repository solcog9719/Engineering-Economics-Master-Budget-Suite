#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CAUE & VAE Comparator Pro — Ingenieria Economica
Comparacion de alternativas con distinta vida util, barras de desplazamiento en vivo,
curvas de sensibilidad (cruce TEA/Fisher), cadena de reemplazo (MCM) y exportacion Excel.
"""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any
import uuid

import matplotlib
import numpy as np

matplotlib.use("TkAgg")
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from engine.caue_vae import (
    EQUIV_DIVISORS,
    FLOW_TYPES,
    FREQUENCY_OPTIONS,
    GRADIENT_TYPES,
    compare_alternatives,
    compute_mcm_replacement_chain,
    compute_tea_sensitivity_curves,
    evaluate_alternative,
)
from engine.storage import default_presets, export_comparison_excel, load_workspace, save_workspace
from i18n_caue import UI_LANGUAGES, load_ui_lang_pref, save_ui_lang_pref, tr

# Corporate Dark Theme (aligned with Menu Maestro Pro)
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

PALETTE = [OK, ACCENT, WARN, CYAN, PURPLE, ERR]

matplotlib.rcParams["font.sans-serif"] = ["Segoe UI", "Microsoft YaHei", "Yu Gothic", "Meiryo", "SimHei", "DejaVu Sans"]
matplotlib.rcParams["axes.unicode_minus"] = False


def fmt_money(v: float, decimals: int = 0) -> str:
    return f"$ {v:,.{decimals}f}"


def fmt_pct(v: float, decimals: int = 2) -> str:
    return f"{v * 100:,.{decimals}f}%"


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


class CaueVaeApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.lang_name = load_ui_lang_pref(BASE_DIR)
        self.lang_var = tk.StringVar(value=self.lang_name)

        self.title(self._tr("win_title"))
        self.geometry("1460x900")
        self.minsize(1240, 760)
        self.configure(bg=BG)

        ico = Path(r"C:\Users\mlope\Desktop\SOLUCIONES\GITHUB\ingenieria_economica.ico")
        try:
            if ico.is_file():
                self.iconbitmap(str(ico))
        except Exception:
            pass

        self.state_data = load_workspace(BASE_DIR)
        self.presets = default_presets()
        self._debounce_job: str | None = None
        self.selected_alt_id: str | None = (
            self.state_data["alternatives"][0]["id"] if self.state_data.get("alternatives") else None
        )

        # Vars
        self.status_var = tk.StringVar(value=self._tr("status_ready"))
        self.mode_var = tk.StringVar(value=self.state_data.get("mode", "CAUE"))
        self.scope_var = tk.StringVar(value=self._tr("scope_global"))

        # Sliders vars
        tea_init = round(float(self.state_data.get("global_tea", 0.35)) * 100.0, 1)
        self.sl_tea = tk.DoubleVar(value=max(1.0, min(60.0, tea_init)))
        self.sl_inv = tk.DoubleVar(value=100.0)
        self.sl_opex = tk.DoubleVar(value=100.0)
        self.sl_ing = tk.DoubleVar(value=100.0)
        self.sl_salv = tk.DoubleVar(value=100.0)
        self.sl_life = tk.DoubleVar(value=0.0)

        self._setup_styles()
        self._build_all()

    def _tr(self, key: str, **kwargs: Any) -> str:
        return tr(self.lang_name, key, **kwargs)

    def _build_all(self) -> None:
        self.title(self._tr("win_title"))
        self._build_header()
        self._build_notebook()
        self._build_footer()
        self._load_editor_from_selected()
        self.refresh_all()

    def _on_language_change(self, _event: Any = None) -> None:
        chosen = self.lang_var.get()
        if chosen in UI_LANGUAGES and chosen != self.lang_name:
            was_global = self._slider_scope_id() == "ALL"
            tab_idx = 0
            try:
                tab_idx = self.nb.index(self.nb.select())
            except Exception:
                pass
            self.lang_name = chosen
            save_ui_lang_pref(BASE_DIR, chosen)
            if was_global:
                self.scope_var.set(self._tr("scope_global"))
            self.status_var.set(self._tr("status_ready"))
            for child in self.winfo_children():
                child.destroy()
            self._build_all()
            try:
                self.nb.select(tab_idx)
            except Exception:
                pass

    def _setup_styles(self) -> None:
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure(".", background=BG, foreground=TEXT, font=("Segoe UI", 9))
        st.configure("TFrame", background=BG)
        st.configure("Panel.TFrame", background=PANEL)
        st.configure("Card.TFrame", background=CARD)
        st.configure("PanelText.TLabel", background=PANEL, foreground=TEXT, font=("Segoe UI", 9, "bold"))
        st.configure("TNotebook", background=BG, borderwidth=0)
        st.configure("TNotebook.Tab", background=CARD, foreground=MUTED, padding=(14, 7), font=("Segoe UI", 9, "bold"))
        st.map("TNotebook.Tab", background=[("selected", ACCENT)], foreground=[("selected", "#FFFFFF")])
        st.configure("Accent.TButton", background=ACCENT, foreground="#FFFFFF", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.map("Accent.TButton", background=[("active", "#1D4ED8")])
        st.configure("Success.TButton", background=OK, foreground="#052E16", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.map("Success.TButton", background=[("active", "#059669")])
        st.configure("Warn.TButton", background=WARN, foreground="#1F2937", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.configure("Danger.TButton", background=ERR, foreground="#FFFFFF", padding=(10, 5), font=("Segoe UI", 9, "bold"))
        st.configure("Ghost.TButton", background=CARD, foreground=TEXT, padding=(8, 5))
        st.map("Ghost.TButton", background=[("active", CARD_HI)])
        st.configure("Treeview", background=CARD, fieldbackground=CARD, foreground=TEXT, rowheight=24, font=("Segoe UI", 9))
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

        tk.Label(right, text=self._tr("lbl_lang"), bg=PANEL, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(6, 4))
        cb_lang = ttk.Combobox(right, textvariable=self.lang_var, values=list(UI_LANGUAGES.keys()), state="readonly", width=11)
        cb_lang.pack(side="left", padx=(0, 8))
        cb_lang.bind("<<ComboboxSelected>>", self._on_language_change)

        tk.Label(right, text=self._tr("lbl_mode"), bg=PANEL, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(6, 4))
        cb_mode = ttk.Combobox(right, textvariable=self.mode_var, values=["CAUE", "VAE"], state="readonly", width=8)
        cb_mode.pack(side="left", padx=(0, 8))
        cb_mode.bind("<<ComboboxSelected>>", lambda _e: self._on_mode_changed())

        ttk.Button(right, text=self._tr("btn_reset_hdr"), style="Warn.TButton", command=self._reset_sliders).pack(side="left", padx=4)
        ttk.Button(right, text=self._tr("btn_export"), style="Success.TButton", command=self._export_excel).pack(side="left", padx=4)

        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _build_footer(self) -> None:
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        ft = tk.Frame(self, bg=PANEL, padx=12, pady=5)
        ft.pack(fill="x")
        tk.Label(
            ft,
            text=self._tr("footer_info"),
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 8),
        ).pack(side="left")
        tk.Label(ft, textvariable=self.status_var, bg=PANEL, fg=CYAN, font=("Segoe UI", 8, "bold")).pack(side="right")

    def _build_notebook(self) -> None:
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=10, pady=8)

        self.tab_comp = ttk.Frame(self.nb)
        self.tab_editor = ttk.Frame(self.nb)
        self.tab_mcm = ttk.Frame(self.nb)
        self.tab_presets = ttk.Frame(self.nb)

        self.nb.add(self.tab_comp, text=self._tr("tab_comp"))
        self.nb.add(self.tab_editor, text=self._tr("tab_editor"))
        self.nb.add(self.tab_mcm, text=self._tr("tab_mcm"))
        self.nb.add(self.tab_presets, text=self._tr("tab_presets"))

        self._build_comp_tab()
        self._build_editor_tab()
        self._build_mcm_tab()
        self._build_presets_tab()

    # ------------------------------------------------------------------ Helpers
    def _current_sliders(self) -> dict[str, float]:
        return {
            "tea_pct": float(self.sl_tea.get()),
            "inv_pct": float(self.sl_inv.get()),
            "opex_pct": float(self.sl_opex.get()),
            "ing_pct": float(self.sl_ing.get()),
            "salv_pct": float(self.sl_salv.get()),
            "life_delta": float(self.sl_life.get()),
        }

    def _slider_scope_id(self) -> str:
        val = self.scope_var.get()
        if val == self._tr("scope_global") or val.startswith("Global"):
            return "ALL"
        for a in self.state_data.get("alternatives", []):
            if a["nombre"] == val:
                return str(a["id"])
        return "ALL"

    def _on_mode_changed(self) -> None:
        self.state_data["mode"] = self.mode_var.get()
        save_workspace(BASE_DIR, self.state_data)
        self.refresh_all()

    def _reset_sliders(self) -> None:
        tea_base = round(float(self.state_data.get("global_tea", 0.35)) * 100.0, 1)
        self.sl_tea.set(max(1.0, min(60.0, tea_base)))
        self.sl_inv.set(100.0)
        self.sl_opex.set(100.0)
        self.sl_ing.set(100.0)
        self.sl_salv.set(100.0)
        self.sl_life.set(0.0)
        self.scope_var.set(self._tr("scope_global"))
        self._update_slider_readouts()
        self.refresh_all()
        self.status_var.set(self._tr("status_reset"))

    def _apply_tea_to_base(self) -> None:
        new_tea = float(self.sl_tea.get()) / 100.0
        self.state_data["global_tea"] = new_tea
        for a in self.state_data.get("alternatives", []):
            if a.get("usar_tea_global", True):
                a["tea"] = new_tea
        save_workspace(BASE_DIR, self.state_data)
        self.refresh_all()
        self.status_var.set(self._tr("status_tea", pct=new_tea * 100))

    def _on_slider_moved(self, _val: Any = None) -> None:
        self._update_slider_readouts()
        if self._debounce_job is not None:
            try:
                self.after_cancel(self._debounce_job)
            except Exception:
                pass
        self._debounce_job = self.after(35, self.refresh_analysis_views)

    def _update_slider_readouts(self) -> None:
        if hasattr(self, "lbl_ro_tea"):
            self.lbl_ro_tea.configure(text=f"{self.sl_tea.get():.1f}%")
            self.lbl_ro_inv.configure(text=f"{self.sl_inv.get():.0f}%")
            self.lbl_ro_opex.configure(text=f"{self.sl_opex.get():.0f}%")
            self.lbl_ro_ing.configure(text=f"{self.sl_ing.get():.0f}%")
            self.lbl_ro_salv.configure(text=f"{self.sl_salv.get():.0f}%")
            ld = int(round(self.sl_life.get()))
            self.lbl_ro_life.configure(text=f"{ld:+d} {self._tr('unit_yrs')}")

    def _export_excel(self) -> None:
        path = filedialog.asksaveasfilename(
            title=self._tr("dlg_export_title"),
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="comparacion_caue_vae.xlsx",
            parent=self,
        )
        if not path:
            return
        try:
            export_comparison_excel(path, self.state_data, sliders=self._current_sliders(), slider_scope=self._slider_scope_id())
            self.status_var.set(self._tr("status_excel", name=Path(path).name))
            messagebox.showinfo(self._tr("dlg_export_ok"), self._tr("dlg_export_saved", path=path), parent=self)
        except Exception as exc:
            messagebox.showerror(self._tr("dlg_export_err"), str(exc), parent=self)

    # ------------------------------------------------------------------ Tab 1: Comparator & Live Sliders
    def _build_comp_tab(self) -> None:
        paned = tk.PanedWindow(self.tab_comp, orient="horizontal", bg=BG, sashwidth=6, sashrelief="flat")
        paned.pack(fill="both", expand=True, padx=6, pady=6)

        # Left Sliders Panel
        left = tk.Frame(paned, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=10, width=340)
        right = tk.Frame(paned, bg=BG)
        paned.add(left, minsize=310)
        paned.add(right, minsize=720)

        tk.Label(left, text=self._tr("sliders_title"), bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Label(
            left,
            text=self._tr("sliders_sub"),
            bg=CARD,
            fg=MUTED,
            font=("Segoe UI", 8),
            wraplength=295,
            justify="left",
        ).pack(anchor="w", pady=(2, 8))

        sc_row = tk.Frame(left, bg=CARD)
        sc_row.pack(fill="x", pady=(0, 8))
        tk.Label(sc_row, text=self._tr("lbl_apply_to"), bg=CARD, fg=TEXT, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 6))
        self.cb_scope = ttk.Combobox(sc_row, textvariable=self.scope_var, state="readonly", width=26)
        self.cb_scope.pack(side="left", fill="x", expand=True)
        self.cb_scope.bind("<<ComboboxSelected>>", lambda _e: self.refresh_analysis_views())

        def make_slider(parent: tk.Frame, title: str, var: tk.DoubleVar, from_: float, to: float, res: float, color: str) -> tk.Label:
            box = tk.Frame(parent, bg=PANEL, highlightbackground=BORDER, highlightthickness=1, padx=8, pady=5)
            box.pack(fill="x", pady=4)
            top = tk.Frame(box, bg=PANEL)
            top.pack(fill="x")
            tk.Label(top, text=title, bg=PANEL, fg=TEXT, font=("Segoe UI", 8, "bold")).pack(side="left")
            ro = tk.Label(top, text="", bg=PANEL, fg=color, font=("Segoe UI", 9, "bold"))
            ro.pack(side="right")
            sc = tk.Scale(
                box,
                from_=from_,
                to=to,
                resolution=res,
                orient="horizontal",
                variable=var,
                showvalue=False,
                bg=PANEL,
                fg=TEXT,
                troughcolor=BG,
                activebackground=color,
                highlightthickness=0,
                bd=0,
                command=self._on_slider_moved,
            )
            sc.pack(fill="x", pady=(2, 0))
            return ro

        self.lbl_ro_tea = make_slider(left, self._tr("sl_tea"), self.sl_tea, 1.0, 60.0, 0.5, CYAN)
        self.lbl_ro_inv = make_slider(left, self._tr("sl_inv"), self.sl_inv, 40.0, 220.0, 1.0, ACCENT)
        self.lbl_ro_opex = make_slider(left, self._tr("sl_opex"), self.sl_opex, 40.0, 220.0, 1.0, WARN)
        self.lbl_ro_ing = make_slider(left, self._tr("sl_ing"), self.sl_ing, 40.0, 220.0, 1.0, OK)
        self.lbl_ro_salv = make_slider(left, self._tr("sl_salv"), self.sl_salv, 0.0, 250.0, 5.0, PURPLE)
        self.lbl_ro_life = make_slider(left, self._tr("sl_life"), self.sl_life, -5.0, 10.0, 1.0, TEXT)

        b_act = tk.Frame(left, bg=CARD)
        b_act.pack(fill="x", pady=(10, 4))
        ttk.Button(b_act, text=self._tr("btn_fix_tea"), style="Accent.TButton", command=self._apply_tea_to_base).pack(
            side="left", fill="x", expand=True, padx=(0, 4)
        )
        ttk.Button(b_act, text=self._tr("btn_reset"), style="Ghost.TButton", command=self._reset_sliders).pack(side="left")

        self.lbl_crossover_box = tk.Label(
            left,
            text="",
            bg=SECTION_BG,
            fg=TEXT,
            font=("Segoe UI", 8),
            justify="left",
            wraplength=295,
            padx=8,
            pady=8,
        )
        self.lbl_crossover_box.pack(fill="x", pady=(8, 0))
        self._update_slider_readouts()

        # Right: KPI Row + Table + 2x2 Matplotlib
        self.kpi_wrap = tk.Frame(right, bg=BG)
        self.kpi_wrap.pack(fill="x", pady=(0, 6))
        for i in range(5):
            self.kpi_wrap.columnconfigure(i, weight=1, uniform="ckpi")

        self.kpi_vars: list[tuple[tk.StringVar, tk.StringVar, tk.StringVar, tk.Label, tk.Frame]] = []
        colors_kpi = [OK, CYAN, ACCENT, WARN, PURPLE]
        for i in range(5):
            c = tk.Frame(self.kpi_wrap, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
            c.grid(row=0, column=i, sticky="nsew", padx=3)
            bar = tk.Frame(c, bg=colors_kpi[i], height=4)
            bar.pack(fill="x")
            b = tk.Frame(c, bg=CARD, padx=9, pady=6)
            b.pack(fill="both", expand=True)
            v_tit = tk.StringVar()
            v_val = tk.StringVar()
            v_sub = tk.StringVar()
            tk.Label(b, textvariable=v_tit, bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
            tk.Label(b, textvariable=v_val, bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"), anchor="w").pack(fill="x", pady=(2, 1))
            lbl_sub = tk.Label(b, textvariable=v_sub, bg=CARD, fg=colors_kpi[i], font=("Segoe UI", 8), anchor="w")
            lbl_sub.pack(fill="x")
            self.kpi_vars.append((v_tit, v_val, v_sub, lbl_sub, bar))

        # Summary table
        cols = ["name", "life", "tea", "inv", "vp_op", "vp_sal", "vac", "crf", "eq", "mon", "rk"]
        self.tree_comp = ttk.Treeview(right, columns=cols, show="headings", height=5)
        specs = [
            ("name", self._tr("col_alt"), 175, "w"),
            ("life", self._tr("col_life"), 50, "center"),
            ("tea", self._tr("col_tea"), 65, "e"),
            ("inv", self._tr("col_inv"), 105, "e"),
            ("vp_op", self._tr("col_vpop"), 110, "e"),
            ("vp_sal", self._tr("col_vpsal"), 95, "e"),
            ("vac", self._tr("col_vac"), 115, "e"),
            ("crf", self._tr("col_crf"), 80, "e"),
            ("eq", self._tr("col_eq"), 120, "e"),
            ("mon", self._tr("col_mon"), 110, "e"),
            ("rk", self._tr("col_rk"), 60, "center"),
        ]
        for cid, txt, w, anc in specs:
            self.tree_comp.heading(cid, text=txt, anchor=anc)
            self.tree_comp.column(cid, width=w, anchor=anc)
        self.tree_comp.pack(fill="x", pady=(0, 6))

        # Charts Frame
        self.comp_chart_wrap = tk.Frame(right, bg=BG)
        self.comp_chart_wrap.pack(fill="both", expand=True)
        self.comp_fig = Figure(figsize=(9.5, 5.1), dpi=92, facecolor=BG)
        self.comp_fig.subplots_adjust(hspace=0.44, wspace=0.28, left=0.09, right=0.97, top=0.92, bottom=0.14)
        self.comp_canvas = FigureCanvasTkAgg(self.comp_fig, master=self.comp_chart_wrap)
        self.comp_canvas.get_tk_widget().pack(fill="both", expand=True)

    # ------------------------------------------------------------------ Tab 2: Alternatives & Flows Editor
    def _build_editor_tab(self) -> None:
        paned = tk.PanedWindow(self.tab_editor, orient="horizontal", bg=BG, sashwidth=6, sashrelief="flat")
        paned.pack(fill="both", expand=True, padx=6, pady=6)

        left = tk.Frame(paned, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=10, width=380)
        right = tk.Frame(paned, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=10)
        paned.add(left, minsize=360)
        paned.add(right, minsize=620)

        # Left: List of Alternatives + Metadata
        tk.Label(left, text=self._tr("ed_alts_hdr"), bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.lb_alts = tk.Listbox(
            left,
            bg=BG,
            fg=TEXT,
            selectbackground=ACCENT,
            selectforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            height=5,
            relief="flat",
            highlightbackground=BORDER,
            highlightthickness=1,
        )
        self.lb_alts.pack(fill="x", pady=(6, 4))
        self.lb_alts.bind("<<ListboxSelect>>", lambda _e: self._on_alt_selected())

        ab = tk.Frame(left, bg=CARD)
        ab.pack(fill="x", pady=(0, 10))
        ttk.Button(ab, text=self._tr("btn_new"), style="Success.TButton", command=self._new_alternative).pack(side="left", padx=(0, 4))
        ttk.Button(ab, text=self._tr("btn_dup"), style="Ghost.TButton", command=self._duplicate_alternative).pack(side="left", padx=(0, 4))
        ttk.Button(ab, text=self._tr("btn_del"), style="Danger.TButton", command=self._delete_alternative).pack(side="right")

        tk.Label(left, text=self._tr("ed_params_hdr"), bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w", pady=(2, 4))
        form = tk.Frame(left, bg=CARD)
        form.pack(fill="x")
        form.columnconfigure(1, weight=1)

        self.ed_name = tk.StringVar()
        self.ed_life = tk.StringVar(value="5")
        self.ed_inv = tk.StringVar(value="0")
        self.ed_salv = tk.StringVar(value="0")
        self.ed_tea = tk.StringVar(value="35")
        self.ed_use_global = tk.BooleanVar(value=True)

        rows = [
            (self._tr("lbl_name"), self.ed_name),
            (self._tr("lbl_life_yrs"), self.ed_life),
            (self._tr("lbl_inv_init"), self.ed_inv),
            (self._tr("lbl_salv_val"), self.ed_salv),
            (self._tr("lbl_tea_own"), self.ed_tea),
        ]
        for idx, (lbl, var) in enumerate(rows):
            tk.Label(form, text=lbl, bg=CARD, fg=TEXT, font=("Segoe UI", 9)).grid(row=idx, column=0, sticky="w", pady=3, padx=(0, 8))
            ttk.Entry(form, textvariable=var).grid(row=idx, column=1, sticky="ew", pady=3)

        tk.Checkbutton(
            left,
            text=self._tr("chk_use_global"),
            variable=self.ed_use_global,
            bg=CARD,
            fg=CYAN,
            selectcolor=BG,
            activebackground=CARD,
            activeforeground=CYAN,
            font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w", pady=(6, 8))

        ttk.Button(left, text=self._tr("btn_save_alt"), style="Accent.TButton", command=self._save_alt_params).pack(fill="x")

        self.var_alt_preview = tk.StringVar(value="")
        tk.Label(
            left,
            textvariable=self.var_alt_preview,
            bg=SECTION_BG,
            fg=TEXT,
            font=("Segoe UI", 9),
            justify="left",
            padx=10,
            pady=8,
        ).pack(fill="x", pady=(12, 0))

        # Right: Flows builder
        tk.Label(right, text=self._tr("ed_flows_hdr"), bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold")).pack(anchor="w")

        fbox = tk.Frame(right, bg=PANEL, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=8)
        fbox.pack(fill="x", pady=(6, 8))

        self.fl_conc = tk.StringVar()
        self.fl_type = tk.StringVar(value=FLOW_TYPES[0])
        self.fl_imp = tk.StringVar(value="0")
        self.fl_freq = tk.StringVar(value="Mensual")
        self.fl_days = tk.StringVar(value="30")
        self.fl_year = tk.StringVar(value="1")
        self.fl_grad_t = tk.StringVar(value=GRADIENT_TYPES[0])
        self.fl_grad_v = tk.StringVar(value="0")

        r1 = tk.Frame(fbox, bg=PANEL)
        r1.pack(fill="x", pady=(0, 5))
        tk.Label(r1, text=self._tr("lbl_concept"), bg=PANEL, fg=TEXT).pack(side="left", padx=(0, 4))
        ttk.Entry(r1, textvariable=self.fl_conc, width=22).pack(side="left", padx=(0, 8), fill="x", expand=True)
        tk.Label(r1, text=self._tr("lbl_type"), bg=PANEL, fg=TEXT).pack(side="left", padx=(0, 4))
        ttk.Combobox(r1, textvariable=self.fl_type, values=FLOW_TYPES, state="readonly", width=15).pack(side="left", padx=(0, 8))
        tk.Label(r1, text=self._tr("lbl_amount"), bg=PANEL, fg=TEXT).pack(side="left", padx=(0, 4))
        ttk.Entry(r1, textvariable=self.fl_imp, width=13).pack(side="left")

        r2 = tk.Frame(fbox, bg=PANEL)
        r2.pack(fill="x")
        tk.Label(r2, text=self._tr("lbl_freq"), bg=PANEL, fg=TEXT).pack(side="left", padx=(0, 4))
        ttk.Combobox(r2, textvariable=self.fl_freq, values=FREQUENCY_OPTIONS, state="readonly", width=14).pack(side="left", padx=(0, 8))
        tk.Label(r2, text=self._tr("lbl_days_other"), bg=PANEL, fg=TEXT).pack(side="left", padx=(0, 4))
        ttk.Entry(r2, textvariable=self.fl_days, width=6).pack(side="left", padx=(0, 8))
        tk.Label(r2, text=self._tr("lbl_yr_point"), bg=PANEL, fg=TEXT).pack(side="left", padx=(0, 4))
        ttk.Entry(r2, textvariable=self.fl_year, width=5).pack(side="left", padx=(0, 8))
        tk.Label(r2, text=self._tr("lbl_grad"), bg=PANEL, fg=TEXT).pack(side="left", padx=(0, 4))
        ttk.Combobox(r2, textvariable=self.fl_grad_t, values=GRADIENT_TYPES, state="readonly", width=13).pack(side="left", padx=(0, 6))
        ttk.Entry(r2, textvariable=self.fl_grad_v, width=9).pack(side="left", padx=(0, 8))
        ttk.Button(r2, text=self._tr("btn_add_flow"), style="Success.TButton", command=self._add_flow_line).pack(side="right")

        fcols = ["conc", "tipo", "imp", "freq", "days", "npag", "rate", "fac", "vp"]
        self.tree_flows = ttk.Treeview(right, columns=fcols, show="headings", height=14)
        for cid, txt, w, anc in [
            ("conc", self._tr("fcol_conc"), 175, "w"),
            ("tipo", self._tr("fcol_tipo"), 110, "w"),
            ("imp", self._tr("fcol_imp"), 100, "e"),
            ("freq", self._tr("fcol_freq"), 105, "center"),
            ("days", self._tr("fcol_days"), 55, "center"),
            ("npag", self._tr("fcol_npag"), 55, "center"),
            ("rate", self._tr("fcol_rate"), 80, "e"),
            ("fac", self._tr("fcol_fac"), 80, "e"),
            ("vp", self._tr("fcol_vp"), 125, "e"),
        ]:
            self.tree_flows.heading(cid, text=txt, anchor=anc)
            self.tree_flows.column(cid, width=w, anchor=anc)
        self.tree_flows.pack(fill="both", expand=True)

        fb = tk.Frame(right, bg=CARD)
        fb.pack(fill="x", pady=(6, 0))
        ttk.Button(fb, text=self._tr("btn_del_flow"), style="Danger.TButton", command=self._delete_flow_line).pack(side="left")

    # ------------------------------------------------------------------ Tab 3: MCM Replacement Chain & 8 Frequencies
    def _build_mcm_tab(self) -> None:
        top = tk.Frame(self.tab_mcm, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=8)
        top.pack(fill="x", padx=6, pady=6)

        self.var_mcm_hdr = tk.StringVar(value="CADENA DE REEMPLAZO (MCM)")
        tk.Label(top, textvariable=self.var_mcm_hdr, bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x")

        mcols = ["alt", "life", "cyc", "va1", "vam", "eq1", "eqm"]
        self.tree_mcm = ttk.Treeview(top, columns=mcols, show="headings", height=5)
        for cid, txt, w, anc in [
            ("alt", self._tr("mcol_alt"), 220, "w"),
            ("life", self._tr("mcol_life"), 90, "center"),
            ("cyc", self._tr("mcol_cyc"), 110, "center"),
            ("va1", self._tr("mcol_va1"), 150, "e"),
            ("vam", self._tr("mcol_vam"), 170, "e"),
            ("eq1", self._tr("mcol_eq1"), 150, "e"),
            ("eqm", self._tr("mcol_eqm"), 150, "e"),
        ]:
            self.tree_mcm.heading(cid, text=txt, anchor=anc)
            self.tree_mcm.column(cid, width=w, anchor=anc)
        self.tree_mcm.pack(fill="x", pady=(6, 0))

        # Middle chart: MCM timeline
        self.mcm_chart_wrap = tk.Frame(self.tab_mcm, bg=BG)
        self.mcm_chart_wrap.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.mcm_fig = Figure(figsize=(10.5, 2.8), dpi=92, facecolor=BG)
        self.mcm_fig.subplots_adjust(left=0.08, right=0.98, top=0.84, bottom=0.18)
        self.mcm_canvas = FigureCanvasTkAgg(self.mcm_fig, master=self.mcm_chart_wrap)
        self.mcm_canvas.get_tk_widget().pack(fill="both", expand=True)

        # Bottom: 8 Time Periods Equivalency Table
        bot = tk.Frame(self.tab_mcm, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=8)
        bot.pack(fill="x", padx=6, pady=(0, 6))
        tk.Label(bot, text=self._tr("periods_hdr"), bg=CARD, fg=CYAN, font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        pcols = ["alt"] + [lbl for lbl, _ in EQUIV_DIVISORS]
        self.tree_periods = ttk.Treeview(bot, columns=pcols, show="headings", height=5)
        self.tree_periods.heading("alt", text=self._tr("mcol_alt"), anchor="w")
        self.tree_periods.column("alt", width=180, anchor="w")
        for lbl, _ in EQUIV_DIVISORS:
            self.tree_periods.heading(lbl, text=lbl, anchor="e")
            self.tree_periods.column(lbl, width=115, anchor="e")
        self.tree_periods.pack(fill="x", pady=(6, 0))

    # ------------------------------------------------------------------ Tab 4: Presets & Formulas
    def _build_presets_tab(self) -> None:
        wrap = tk.Frame(self.tab_presets, bg=BG, padx=12, pady=12)
        wrap.pack(fill="both", expand=True)

        tk.Label(wrap, text=self._tr("presets_hdr"), bg=BG, fg=CYAN, font=("Segoe UI", 11, "bold"), anchor="w").pack(fill="x", pady=(0, 8))

        grid = tk.Frame(wrap, bg=BG)
        grid.pack(fill="x")
        for idx, (pname, pdata) in enumerate(self.presets.items()):
            grid.columnconfigure(idx, weight=1, uniform="pre")
            card = tk.Frame(grid, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=12)
            card.grid(row=0, column=idx, sticky="nsew", padx=6)
            tk.Label(card, text=pdata["mode"], bg=CARD, fg=OK if pdata["mode"] == "VAE" else ACCENT, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
            tk.Label(card, text=pname, bg=CARD, fg=TEXT, font=("Segoe UI", 10, "bold"), wraplength=340, anchor="w", justify="left").pack(fill="x", pady=(3, 6))
            alts_desc = "\n".join(f"• {a['nombre']} (n={a['vida_util']}{self._tr('unit_yr_short')}, P={fmt_money(a['inversion_inicial'])})" for a in pdata["alternatives"])
            tk.Label(card, text=alts_desc, bg=CARD, fg=MUTED, font=("Segoe UI", 8), justify="left", anchor="w").pack(fill="both", expand=True, pady=(0, 10))
            ttk.Button(card, text=self._tr("btn_load_preset"), style="Accent.TButton", command=lambda n=pname: self._load_preset(n)).pack(fill="x")

        guide = tk.Frame(wrap, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=14, pady=12)
        guide.pack(fill="both", expand=True, pady=(14, 0))
        tk.Label(guide, text=self._tr("formulas_hdr"), bg=CARD, fg=CYAN, font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x", pady=(0, 6))
        tk.Label(guide, text=self._tr("formulas_body"), bg=CARD, fg=TEXT, font=("Consolas", 9), justify="left", anchor="nw").pack(fill="both", expand=True)

    def _load_preset(self, name: str) -> None:
        self.state_data = deepcopy(self.presets[name])
        save_workspace(BASE_DIR, self.state_data)
        self.mode_var.set(self.state_data["mode"])
        self.selected_alt_id = self.state_data["alternatives"][0]["id"] if self.state_data["alternatives"] else None
        self._reset_sliders()
        self._load_editor_from_selected()
        self.refresh_all()
        self.nb.select(0)
        self.status_var.set(self._tr("status_preset", name=name))

    # ------------------------------------------------------------------ Refresh UI
    def refresh_all(self) -> None:
        # Refresh scope dropdown & alternatives listbox
        names = [a["nombre"] for a in self.state_data.get("alternatives", [])]
        global_lbl = self._tr("scope_global")
        self.cb_scope["values"] = [global_lbl] + names
        if self.scope_var.get() not in self.cb_scope["values"]:
            self.scope_var.set(global_lbl)

        self.lb_alts.delete(0, "end")
        sel_idx = 0
        for idx, a in enumerate(self.state_data.get("alternatives", [])):
            self.lb_alts.insert("end", f"{a['nombre']}  (n={a['vida_util']}{self._tr('unit_yr_short')})")
            if a["id"] == self.selected_alt_id:
                sel_idx = idx
        if self.state_data.get("alternatives"):
            self.lb_alts.selection_set(sel_idx)
            self.selected_alt_id = self.state_data["alternatives"][sel_idx]["id"]

        self._refresh_flows_tree()
        self.refresh_analysis_views()

    def refresh_analysis_views(self) -> None:
        alts = self.state_data.get("alternatives", [])
        mode = self.mode_var.get()
        sliders = self._current_sliders()
        scope_id = self._slider_scope_id()

        comp = compare_alternatives(
            alts,
            mode=mode,
            global_tea=float(self.state_data.get("global_tea", 0.35)),
            sliders=sliders,
            slider_scope=scope_id,
        )

        # Update KPI cards
        w = comp["winner"]
        ru = comp["runner_up"]
        is_vae = mode == "VAE"
        lbl_metric = self._tr("kpi_metric_vae") if is_vae else self._tr("kpi_metric_caue")
        lbl_va = "VPN" if is_vae else "VAC"

        k_data = [
            (self._tr("kpi_winner"), w["nombre"][:22] if w else "N/A", self._tr("kpi_winner_vae") if is_vae else self._tr("kpi_winner_caue"), OK),
            (self._tr("kpi_metric_win", metric=lbl_metric), fmt_money(w["anual_equiv"]) if w else "$ 0", self._tr("kpi_monthly", val=fmt_money(w['anual_equiv']/12) if w else '$ 0'), CYAN),
            (self._tr("kpi_va_win", va=lbl_va), fmt_money(w["valor_actual"]) if w else "$ 0", self._tr("kpi_life_sub", n=w['vida_util']) if w else "", ACCENT),
            (self._tr("kpi_adv"), fmt_money(comp["annual_advantage"]), f"vs {ru['nombre'][:18]}" if ru else self._tr("kpi_no_2nd"), WARN),
            (self._tr("kpi_tea"), fmt_pct(comp["global_tea"], 1), self._tr("kpi_scope", sc=self.scope_var.get()[:18]), PURPLE),
        ]
        for (v_t, v_v, v_s, lbl_s, bar), (t, v, s, col) in zip(self.kpi_vars, k_data):
            v_t.set(t)
            v_v.set(v)
            v_s.set(s)
            lbl_s.configure(fg=col)
            bar.configure(bg=col)

        # Update Comparison Table
        for iid in self.tree_comp.get_children():
            self.tree_comp.delete(iid)
        rank_map = {r["nombre"]: idx + 1 for idx, r in enumerate(comp["ranked"])}
        for r in comp["results"]:
            rk = rank_map.get(r["nombre"], 0)
            tag = " ★" if rk == 1 else ""
            self.tree_comp.insert(
                "",
                "end",
                values=[
                    r["nombre"] + tag,
                    f"{r['vida_util']} a",
                    fmt_pct(r["tea"], 1),
                    fmt_money(r["inversion_inicial"]),
                    fmt_money(r["vp_costos_op"]),
                    fmt_money(r["vp_salvamento"]),
                    fmt_money(r["valor_actual"]),
                    f"{r['crf']:.4f}",
                    fmt_money(r["anual_equiv"]),
                    fmt_money(r["anual_equiv"] / 12.0),
                    f"#{rk}",
                ],
            )

        # Sensitivity Curves + Crossover detection
        sens = compute_tea_sensitivity_curves(alts, mode=mode, sliders=sliders, slider_scope=scope_id)
        if sens["crossovers"]:
            lines = [self._tr("crossover_hdr")]
            for cr in sens["crossovers"][:3]:
                lines.append(self._tr("crossover_line", a=cr['alt_a'][:14], b=cr['alt_b'][:14], tea=cr['tea']*100))
            self.lbl_crossover_box.configure(text="\n".join(lines), fg=OK)
        else:
            self.lbl_crossover_box.configure(
                text=self._tr("no_crossover"),
                fg=MUTED,
            )

        # Redraw 2x2 Charts on Tab 1
        self._draw_comp_charts(comp, sens)

        # Refresh MCM Tab
        self._refresh_mcm_view(comp)

    def _draw_comp_charts(self, comp: dict[str, Any], sens: dict[str, Any]) -> None:
        self.comp_fig.clear()
        res = comp["results"]
        mode = comp["mode"]
        winner_name = comp["winner"]["nombre"] if comp["winner"] else ""

        # 1. CAUE/VAE Anual Comparado
        ax1 = self.comp_fig.add_subplot(2, 2, 1)
        style_ax(ax1, self._tr("ch_ann_title", mode=mode))
        if res:
            names = [r["nombre"][:16] for r in res]
            vals = [r["anual_equiv"] / 1e6 for r in res]
            cols = [OK if r["nombre"] == winner_name else ACCENT for r in res]
            bars = ax1.bar(names, vals, color=cols, width=0.5)
            ax1.set_ylabel(self._tr("ch_millions"))
            ax1.tick_params(axis="x", rotation=10, labelsize=8)
            for b, v in zip(bars, vals):
                ax1.text(b.get_x() + b.get_width() / 2, b.get_height(), f"${v:,.1f}M", ha="center", va="bottom", color=TEXT, fontsize=7)

        # 2. Curva de Sensibilidad vs TEA
        ax2 = self.comp_fig.add_subplot(2, 2, 2)
        style_ax(ax2, self._tr("ch_sens_title", mode=mode))
        teas_pct = [t * 100.0 for t in sens["teas"]]
        for idx, (aname, ys) in enumerate(sens["series"].items()):
            ax2.plot(teas_pct, [y / 1e6 for y in ys], linewidth=2, color=PALETTE[idx % len(PALETTE)], label=aname[:15])
        ax2.axvline(comp["global_tea"] * 100.0, color=TEXT, linestyle="--", linewidth=1.2, alpha=0.8)
        for cr in sens["crossovers"]:
            ax2.scatter([cr["tea"] * 100.0], [cr["value"] / 1e6], color=WARN, s=55, zorder=5, marker="*")
        ax2.set_xlabel(self._tr("ch_tea_x"))
        ax2.set_ylabel(self._tr("ch_dollars_m"))
        if sens["series"]:
            ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7)

        # 3. Composicion VAC/VPN
        ax3 = self.comp_fig.add_subplot(2, 2, 3)
        lbl_va = "VPN" if mode == "VAE" else "VAC"
        style_ax(ax3, self._tr("ch_decomp_title", va=lbl_va))
        if res:
            names = [r["nombre"][:16] for r in res]
            x = np.arange(len(names))
            w = 0.25
            ax3.bar(x - w, [r["inversion_inicial"] / 1e6 for r in res], width=w, color=ACCENT, label=self._tr("ch_inv"))
            ax3.bar(x, [(r["vp_costos_op"] + r["vp_reinversion"]) / 1e6 for r in res], width=w, color=WARN, label=self._tr("ch_op_reinv"))
            if mode == "VAE":
                ax3.bar(x + w, [(r["vp_ingresos"] + r["vp_salvamento"]) / 1e6 for r in res], width=w, color=OK, label=self._tr("ch_ing_salv"))
            else:
                ax3.bar(x + w, [r["vp_salvamento"] / 1e6 for r in res], width=w, color=OK, label=self._tr("ch_salv_neg"))
            ax3.set_xticks(x)
            ax3.set_xticklabels(names, rotation=10, fontsize=8)
            ax3.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7)

        # 4. Equivalencia Mensual
        ax4 = self.comp_fig.add_subplot(2, 2, 4)
        style_ax(ax4, self._tr("ch_mon_title", mode=mode))
        if res:
            names = [r["nombre"][:16] for r in res]
            vals = [(r["anual_equiv"] / 12.0) / 1e6 for r in res]
            cols = [OK if r["nombre"] == winner_name else CYAN for r in res]
            bars = ax4.barh(names, vals, color=cols, height=0.5)
            ax4.invert_yaxis()
            ax4.set_xlabel(self._tr("ch_mon_x"))
            for b, v in zip(bars, vals):
                ax4.text(b.get_width(), b.get_y() + b.get_height() / 2, f" ${v:,.2f}M", va="center", ha="left", color=TEXT, fontsize=7)

        self.comp_canvas.draw_idle()

    def _refresh_mcm_view(self, comp: dict[str, Any]) -> None:
        mcm = compute_mcm_replacement_chain(
            self.state_data.get("alternatives", []),
            mode=comp["mode"],
            global_tea=float(self.state_data.get("global_tea", 0.35)),
            sliders=self._current_sliders(),
            slider_scope=self._slider_scope_id(),
        )
        cap_txt = self._tr("mcm_cap_fmt", h=mcm["horizon"]) if mcm["capped"] else ""
        self.var_mcm_hdr.set(self._tr("mcm_hdr_fmt", lcm=mcm["lcm_raw"], cap=cap_txt))

        for iid in self.tree_mcm.get_children():
            self.tree_mcm.delete(iid)
        for r in mcm["rows"]:
            cyc_txt = f"{r['ciclos']}" if isinstance(r["ciclos"], int) else f"{r['ciclos']:.2f}"
            self.tree_mcm.insert(
                "",
                "end",
                values=[
                    r["nombre"],
                    f"{r['vida_util']} {self._tr('unit_yrs')}",
                    cyc_txt,
                    fmt_money(r["va_1_ciclo"]),
                    fmt_money(r["va_mcm"]),
                    fmt_money(r["equiv_1_ciclo"]),
                    fmt_money(r["equiv_mcm"]),
                ],
            )

        # Draw replacement milestones chart across MCM
        self.mcm_fig.clear()
        ax = self.mcm_fig.add_subplot(1, 1, 1)
        style_ax(ax, self._tr("mcm_chart_title", h=mcm["horizon"]))
        res = comp["results"]
        if res and mcm["horizon"] > 0:
            horizon = min(60, mcm["horizon"])
            for idx, r in enumerate(res):
                n = max(1, int(r["vida_util"]))
                ts = list(range(0, horizon, n))
                ys = [idx + 1] * len(ts)
                ax.scatter(ts, ys, s=90, color=PALETTE[idx % len(PALETTE)], label=f"{r['nombre']} ({self._tr('mcm_each')} {n}{self._tr('unit_yr_short')})")
                for t in ts:
                    ax.text(t, idx + 1.18, f"{self._tr('mcm_year_lbl')} {t}", ha="center", color=TEXT, fontsize=7)
            ax.set_yticks([i + 1 for i in range(len(res))])
            ax.set_yticklabels([r["nombre"][:18] for r in res])
            ax.set_ylim(0.5, len(res) + 0.8)
            ax.set_xlim(-1, horizon + 1)
            ax.set_xlabel(self._tr("mcm_chart_xlabel"))
        self.mcm_canvas.draw_idle()

        # 8-frequency table
        for iid in self.tree_periods.get_children():
            self.tree_periods.delete(iid)
        for r in res:
            vals = [r["nombre"]] + [fmt_money(eq["valor"]) for eq in r["equiv_table"]]
            self.tree_periods.insert("", "end", values=vals)

    # ------------------------------------------------------------------ Tab 2 Editor Actions
    def _find_selected_alt(self) -> dict[str, Any] | None:
        for a in self.state_data.get("alternatives", []):
            if a["id"] == self.selected_alt_id:
                return a
        return None

    def _on_alt_selected(self) -> None:
        sel = self.lb_alts.curselection()
        if not sel:
            return
        idx = sel[0]
        alts = self.state_data.get("alternatives", [])
        if 0 <= idx < len(alts):
            self.selected_alt_id = alts[idx]["id"]
            self._load_editor_from_selected()
            self._refresh_flows_tree()

    def _load_editor_from_selected(self) -> None:
        a = self._find_selected_alt()
        if not a:
            return
        self.ed_name.set(a["nombre"])
        self.ed_life.set(str(a["vida_util"]))
        self.ed_inv.set(str(a["inversion_inicial"]))
        self.ed_salv.set(str(a.get("valor_salvamento", 0.0)))
        self.ed_tea.set(f"{float(a.get('tea', 0.15)) * 100:.2f}")
        self.ed_use_global.set(bool(a.get("usar_tea_global", True)))
        self._refresh_flows_tree()

    def _refresh_flows_tree(self) -> None:
        for iid in self.tree_flows.get_children():
            self.tree_flows.delete(iid)
        a = self._find_selected_alt()
        if not a:
            self.var_alt_preview.set("")
            return
        ev = evaluate_alternative(a, mode=self.mode_var.get(), global_tea=float(self.sl_tea.get()) / 100.0)
        for idx, fl in enumerate(ev["flow_rows"]):
            self.tree_flows.insert(
                "",
                "end",
                iid=str(idx),
                values=[
                    fl["concepto"],
                    fl["tipo_flujo"],
                    fmt_money(fl["importe"]),
                    fl["unidad"],
                    f"{fl['dias']:.0f}",
                    f"{fl['num_pagos']}",
                    fmt_pct(fl["tasa_periodica"], 3),
                    f"{fl['factor']:.3f}",
                    fmt_money(fl["vp"]),
                ],
            )
        self.var_alt_preview.set(
            f"{ev['nombre']}\n"
            f"{self._tr('prev_tea', tea=fmt_pct(ev['tea']))}\n"
            f"{self._tr('prev_crf', n=ev['vida_util'], crf=ev['crf'])}\n"
            f"{self._tr('prev_va', va=fmt_money(ev['valor_actual']))}\n"
            f"{self._tr('prev_ann', mode=self.mode_var.get(), ann=fmt_money(ev['anual_equiv']))}"
        )

    def _new_alternative(self) -> None:
        nid = f"alt_{uuid.uuid4().hex[:6]}"
        n_idx = len(self.state_data.get("alternatives", [])) + 1
        new_alt = {
            "id": nid,
            "nombre": self._tr("default_alt_name", n=n_idx),
            "vida_util": 5,
            "inversion_inicial": 10_000_000.0,
            "valor_salvamento": 0.0,
            "tea": float(self.state_data.get("global_tea", 0.35)),
            "usar_tea_global": True,
            "flujos": [],
        }
        self.state_data["alternatives"].append(new_alt)
        self.selected_alt_id = nid
        save_workspace(BASE_DIR, self.state_data)
        self._load_editor_from_selected()
        self.refresh_all()

    def _duplicate_alternative(self) -> None:
        a = self._find_selected_alt()
        if not a:
            return
        dup = deepcopy(a)
        dup["id"] = f"alt_{uuid.uuid4().hex[:6]}"
        dup["nombre"] = f"{a['nombre']} {self._tr('copy_suffix')}"
        self.state_data["alternatives"].append(dup)
        self.selected_alt_id = dup["id"]
        save_workspace(BASE_DIR, self.state_data)
        self._load_editor_from_selected()
        self.refresh_all()

    def _delete_alternative(self) -> None:
        alts = self.state_data.get("alternatives", [])
        if len(alts) <= 1:
            messagebox.showwarning(self._tr("dlg_min_title"), self._tr("dlg_min_msg"), parent=self)
            return
        self.state_data["alternatives"] = [a for a in alts if a["id"] != self.selected_alt_id]
        self.selected_alt_id = self.state_data["alternatives"][0]["id"]
        save_workspace(BASE_DIR, self.state_data)
        self._load_editor_from_selected()
        self.refresh_all()

    def _save_alt_params(self) -> None:
        a = self._find_selected_alt()
        if not a:
            return
        try:
            a["nombre"] = self.ed_name.get().strip() or a["nombre"]
            a["vida_util"] = max(1, int(float(self.ed_life.get())))
            a["inversion_inicial"] = float(self.ed_inv.get() or 0.0)
            a["valor_salvamento"] = float(self.ed_salv.get() or 0.0)
            a["tea"] = float(self.ed_tea.get() or 12.0) / 100.0
            a["usar_tea_global"] = bool(self.ed_use_global.get())
            save_workspace(BASE_DIR, self.state_data)
            self.refresh_all()
            self.status_var.set(self._tr("status_alt_updated", name=a['nombre']))
        except Exception as exc:
            messagebox.showerror(self._tr("dlg_data_err"), str(exc), parent=self)

    def _add_flow_line(self) -> None:
        a = self._find_selected_alt()
        if not a:
            return
        try:
            line = {
                "concepto": self.fl_conc.get().strip() or self._tr("default_flow_name"),
                "tipo_flujo": self.fl_type.get(),
                "importe": float(self.fl_imp.get() or 0.0),
                "unidad": self.fl_freq.get(),
                "dias_custom": float(self.fl_days.get() or 30.0),
                "anio_puntual": float(self.fl_year.get() or 1.0),
                "gradiente_tipo": self.fl_grad_t.get(),
                "gradiente_val": float(self.fl_grad_v.get() or 0.0),
            }
            a["flujos"].append(line)
            self.fl_conc.set("")
            self.fl_imp.set("0")
            self.fl_grad_v.set("0")
            save_workspace(BASE_DIR, self.state_data)
            self.refresh_all()
            self.status_var.set(self._tr("status_flow_added", name=line['concepto']))
        except Exception as exc:
            messagebox.showerror(self._tr("dlg_flow_err"), str(exc), parent=self)

    def _delete_flow_line(self) -> None:
        a = self._find_selected_alt()
        sel = self.tree_flows.selection()
        if not a or not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(a["flujos"]):
            a["flujos"].pop(idx)
            save_workspace(BASE_DIR, self.state_data)
            self.refresh_all()


def main() -> None:
    app = CaueVaeApp()
    app.mainloop()


if __name__ == "__main__":
    main()
