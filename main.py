# -*- coding: utf-8 -*-
"""Launcher Ejecutivo — Suite de Ingeniería Económica & Presupuestos Maestros (4 Módulos · 8 Idiomas)."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys
import tkinter as tk
from tkinter import messagebox, ttk

from launcher_ie_i18n import (
    STRINGS,
    UI_LANGUAGES,
    load_ui_lang_pref,
    save_ui_lang_pref,
)

BASE_DIR = Path(__file__).resolve().parent

BG = "#0F172A"
PANEL = "#111827"
CARD = "#1E293B"
CARD_HI = "#263449"
TEXT = "#F1F5F9"
MUTED = "#94A3B8"
BORDER = "#334155"

MODULES = [
    {
        "key": "presupuesto_maestro",
        "accent": "#2563EB",
        "script": BASE_DIR / "modules" / "presupuesto_5_anios" / "PresupuestoMaestro.py",
        "badges": "5 Yrs · Ratios · NPV/IRR · Monte Carlo",
    },
    {
        "key": "presupuesto_restaurante",
        "accent": "#F59E0B",
        "script": BASE_DIR / "modules" / "presupuesto_restaurante" / "main.py",
        "badges": "85 Dishes · 155 Supplies · CAPEX · 8 Langs",
    },
    {
        "key": "caue_vae",
        "accent": "#10B981",
        "script": BASE_DIR / "modules" / "caue_vae_comparator" / "desktop_app.py",
        "badges": "CAUE · VAE · Fisher Rate · LCM Chain",
    },
    {
        "key": "tvm_pro",
        "accent": "#38BDF8",
        "script": BASE_DIR / "modules" / "valor_presente_futuro" / "desktop_app.py",
        "badges": "Simple · Compound · Annuities · Gradients",
    },
]


def resolve_python_executable(prefer_windowless: bool = True) -> str:
    local_venv = BASE_DIR / ".venv" / "Scripts"
    candidates = [
        local_venv / ("pythonw.exe" if prefer_windowless else "python.exe"),
        local_venv / "python.exe",
    ]
    for cand in candidates:
        if cand.is_file():
            return str(cand)
    return sys.executable


class MasterBudgetLauncher(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.lang_name = load_ui_lang_pref()
        self.lang_var = tk.StringVar(value=self.lang_name)
        self.geometry("1140x700")
        self.minsize(960, 600)
        self.configure(bg=BG)
        self.status_var = tk.StringVar()
        self._build_ui()

    def _tr(self, key: str, **kwargs) -> str:
        code = UI_LANGUAGES.get(self.lang_name, "es")
        text = STRINGS.get(code, STRINGS["es"]).get(key, STRINGS["es"].get(key, key))
        return text.format(**kwargs) if kwargs else text

    def _mod_tr(self, mod_key: str) -> dict:
        code = UI_LANGUAGES.get(self.lang_name, "es")
        apps = STRINGS.get(code, STRINGS["es"]).get("apps", {})
        return apps.get(mod_key, STRINGS["es"]["apps"][mod_key])

    def _on_language_change(self, _event=None) -> None:
        sel = self.lang_var.get()
        if sel not in UI_LANGUAGES or sel == self.lang_name:
            return
        self.lang_name = sel
        save_ui_lang_pref(sel)
        self._build_ui()

    def _build_ui(self) -> None:
        for w in self.winfo_children():
            w.destroy()

        self.title(f"{self._tr('win_title')} ({len(MODULES)})")
        self.status_var.set(self._tr("status_ready", n=len(MODULES)))

        hdr = tk.Frame(self, bg=PANEL, height=84)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        left = tk.Frame(hdr, bg=PANEL)
        left.pack(side="left", padx=24, pady=14)
        tk.Label(
            left,
            text=self._tr("header_title"),
            bg=PANEL,
            fg=TEXT,
            font=("Segoe UI", 17, "bold"),
        ).pack(anchor="w")
        tk.Label(
            left,
            text=self._tr("header_sub", n=len(MODULES)),
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(2, 0))

        right = tk.Frame(hdr, bg=PANEL)
        right.pack(side="right", padx=24)
        tk.Label(right, text=self._tr("lbl_lang"), bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
        cb = ttk.Combobox(
            right,
            textvariable=self.lang_var,
            values=list(UI_LANGUAGES.keys()),
            state="readonly",
            width=12,
        )
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", self._on_language_change)

        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True, padx=22, pady=16)
        for r in range(2):
            body.rowconfigure(r, weight=1, uniform="rows")
        for c in range(2):
            body.columnconfigure(c, weight=1, uniform="cols")

        for idx, mod in enumerate(MODULES):
            r, c = divmod(idx, 2)
            self._create_card(body, mod).grid(row=r, column=c, sticky="nsew", padx=8, pady=8)

        sb = tk.Frame(self, bg=PANEL, height=34)
        sb.pack(fill="x", side="bottom")
        sb.pack_propagate(False)
        tk.Label(sb, textvariable=self.status_var, bg=PANEL, fg=MUTED, font=("Segoe UI", 9)).pack(side="left", padx=20, pady=6)

    def _create_card(self, parent: tk.Misc, mod: dict) -> tk.Frame:
        mtxt = self._mod_tr(mod["key"])
        card = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        tk.Frame(card, bg=mod["accent"], height=4).pack(fill="x", side="top")

        inner = tk.Frame(card, bg=CARD, padx=18, pady=14)
        inner.pack(fill="both", expand=True)

        lbl_tag = tk.Label(inner, text=mtxt["area"].upper(), bg=CARD, fg=mod["accent"], font=("Segoe UI", 8, "bold"))
        lbl_tag.pack(anchor="w")
        lbl_title = tk.Label(inner, text=mtxt["name"], bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"), wraplength=440, justify="left")
        lbl_title.pack(anchor="w", pady=(4, 4))
        lbl_desc = tk.Label(inner, text=mtxt["desc"], bg=CARD, fg=MUTED, font=("Segoe UI", 9), wraplength=455, justify="left")
        lbl_desc.pack(anchor="w", pady=(0, 8))

        footer = tk.Frame(inner, bg=CARD)
        footer.pack(fill="x", side="bottom", pady=(6, 0))
        lbl_badges = tk.Label(footer, text=mod["badges"], bg=CARD, fg="#64748B", font=("Segoe UI", 8))
        lbl_badges.pack(side="left")

        btn = tk.Button(
            footer,
            text=f"{mtxt['btn']}  →",
            bg=mod["accent"],
            fg="#FFFFFF",
            activebackground=mod["accent"],
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=5,
            cursor="hand2",
            command=lambda m=mod: self._launch_module(m),
        )
        btn.pack(side="right")

        hover_widgets = [card, inner, lbl_tag, lbl_title, lbl_desc, footer, lbl_badges]

        def on_enter(_e=None):
            card.configure(highlightbackground=mod["accent"], bg=CARD_HI)
            for w in hover_widgets[1:]:
                w.configure(bg=CARD_HI)

        def on_leave(_e=None):
            card.configure(highlightbackground=BORDER, bg=CARD)
            for w in hover_widgets[1:]:
                w.configure(bg=CARD)

        for w in hover_widgets:
            w.bind("<Enter>", on_enter)
            w.bind("<Leave>", on_leave)

        return card

    def _launch_module(self, mod: dict) -> None:
        mtxt = self._mod_tr(mod["key"])
        script: Path = Path(mod["script"])
        if not script.is_file():
            messagebox.showerror(self._tr("err_missing_title"), self._tr("err_missing_msg", path=script))
            self.status_var.set(self._tr("status_missing", path=script.name))
            return

        save_ui_lang_pref(self.lang_name)
        env = os.environ.copy()
        env["SUITE_UI_LANG"] = self.lang_name

        py_exe = resolve_python_executable(prefer_windowless=True)
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
        try:
            subprocess.Popen([py_exe, str(script)], cwd=str(script.parent), env=env, creationflags=flags)
            self.status_var.set(self._tr("status_opening", name=mtxt["name"]))
        except Exception as exc:
            messagebox.showerror(self._tr("err_open_title"), f"{mtxt['name']}:\n{exc}")
            self.status_var.set(self._tr("status_error"))


if __name__ == "__main__":
    MasterBudgetLauncher().mainloop()
