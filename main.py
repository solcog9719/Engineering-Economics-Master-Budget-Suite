# -*- coding: utf-8 -*-
"""Launcher Ejecutivo — Suite de Ingeniería Económica & Presupuestos Maestros (4 Módulos)."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys
import tkinter as tk
from tkinter import messagebox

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
        "tag": "MÓDULO 01 · PLANEACIÓN FINANCIERA (5 AÑOS)",
        "title": "Presupuesto Maestro Pro",
        "accent": "#2563EB",
        "script": BASE_DIR / "modules" / "presupuesto_5_anios" / "PresupuestoMaestro.py",
        "desc": "Proyección contable cuadrada a 5 años (ER, Flujo de Caja, Balance General), metas, ratios, VAN/TIR y Monte Carlo.",
        "bullets": [
            "• 11 pestañas: Estados Financieros, Metas y Análisis Horizontal/Vertical",
            "• VAN, TIR, B/C, Payback, Liquidación Año 5 y Punto de Equilibrio",
            "• Simulación Monte Carlo (P(VAN > 0)) y exportación a Excel",
        ],
        "badges": "5 Años · Ratios · VAN/TIR · Monte Carlo",
    },
    {
        "tag": "MÓDULO 02 · SECTOR RESTAURANTES (8 IDIOMAS)",
        "title": "Presupuesto Maestro Restaurante Pro",
        "accent": "#F59E0B",
        "script": BASE_DIR / "modules" / "presupuesto_restaurante" / "main.py",
        "desc": "Migración completa Excel + VBA (La Palenquera, Cartagena) con 85 platos, 155 insumos y selector en vivo de 8 idiomas.",
        "bullets": [
            "• Demanda turística, estacionalidad 12 meses, CAPEX y Capital de Trabajo",
            "• Nómina Colombia (54 cargos), financiamiento 60 cuotas y VPN/TIR",
            "• Punto de Equilibrio CVU y Escenarios (Optimista / Base / Pesimista)",
        ],
        "badges": "85 Platos · 155 Insumos · CAPEX · 8 Idiomas",
    },
    {
        "tag": "MÓDULO 03 · INGENIERÍA ECONÓMICA",
        "title": "CAUE & VAE Comparator Pro",
        "accent": "#10B981",
        "script": BASE_DIR / "modules" / "caue_vae_comparator" / "desktop_app.py",
        "desc": "Comparación de alternativas con distinta vida útil mediante CAUE/VAE, tasa Fisher y cadena de reemplazo (MCM).",
        "bullets": [
            "• Evaluación de proyectos con horizontes distintos (CAUE, VAE y VPN)",
            "• Sliders de sensibilidad en vivo y curva de cruce TEA / Tasa de Fisher",
            "• Cadena de reemplazo (MCM), escenarios guardados y exportación Excel",
        ],
        "badges": "CAUE · VAE · Tasa Fisher · Cadena MCM",
    },
    {
        "tag": "MÓDULO 04 · VALOR DEL DINERO EN EL TIEMPO (TVM)",
        "title": "Valor Presente & Valor Futuro Pro",
        "accent": "#38BDF8",
        "script": BASE_DIR / "modules" / "valor_presente_futuro" / "desktop_app.py",
        "desc": "Suite TVM de 6 módulos: Interés Simple, Compuesto, Anualidades, Gradientes Aritmético/Geométrico y Tasas.",
        "bullets": [
            "• Interés Simple y Compuesto (VP, VF, n, i, Vencido / Anticipado)",
            "• Anualidades, Gradiente Aritmético (P/G) y Geométrico (incl. i == g)",
            "• Conversor universal de 8 periodicidades, tablas SQLite e imágenes",
        ],
        "badges": "Simple · Compuesto · Anualidades · Gradientes",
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
        self.title("Engineering Economics & Master Budget Suite Pro (4 Módulos)")
        self.geometry("1120x690")
        self.minsize(960, 600)
        self.configure(bg=BG)
        self.status_var = tk.StringVar(value="Listo. Selecciona cualquiera de los 4 módulos para abrirlo en proceso independiente.")
        self._build_ui()

    def _build_ui(self) -> None:
        hdr = tk.Frame(self, bg=PANEL, height=82)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        left = tk.Frame(hdr, bg=PANEL)
        left.pack(side="left", padx=24, pady=14)
        tk.Label(
            left,
            text="INGENIERÍA ECONÓMICA & PRESUPUESTOS MAESTROS",
            bg=PANEL,
            fg=TEXT,
            font=("Segoe UI", 17, "bold"),
        ).pack(anchor="w")
        tk.Label(
            left,
            text="Presupuesto 5 Años · Restaurante Pro (8 Idiomas) · CAUE / VAE Comparator · Valor Presente & Futuro (TVM)",
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(2, 0))

        right = tk.Frame(hdr, bg=PANEL)
        right.pack(side="right", padx=24)
        tk.Label(right, text="4 Módulos Activos", bg="#1E3A5F", fg="#7DD3FC", font=("Segoe UI", 9, "bold"), padx=12, pady=6).pack()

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
        card = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        tk.Frame(card, bg=mod["accent"], height=4).pack(fill="x", side="top")

        inner = tk.Frame(card, bg=CARD, padx=18, pady=14)
        inner.pack(fill="both", expand=True)

        lbl_tag = tk.Label(inner, text=mod["tag"], bg=CARD, fg=mod["accent"], font=("Segoe UI", 8, "bold"))
        lbl_tag.pack(anchor="w")
        lbl_title = tk.Label(inner, text=mod["title"], bg=CARD, fg=TEXT, font=("Segoe UI", 12, "bold"), wraplength=440, justify="left")
        lbl_title.pack(anchor="w", pady=(4, 4))
        lbl_desc = tk.Label(inner, text=mod["desc"], bg=CARD, fg=MUTED, font=("Segoe UI", 9), wraplength=455, justify="left")
        lbl_desc.pack(anchor="w", pady=(0, 8))

        bullets_box = tk.Frame(inner, bg=CARD)
        bullets_box.pack(fill="x", pady=(0, 8))
        bullet_labels = []
        for b in mod["bullets"]:
            bl = tk.Label(bullets_box, text=b, bg=CARD, fg="#CBD5E1", font=("Segoe UI", 8), anchor="w", justify="left", wraplength=455)
            bl.pack(anchor="w", pady=1)
            bullet_labels.append(bl)

        footer = tk.Frame(inner, bg=CARD)
        footer.pack(fill="x", side="bottom", pady=(6, 0))
        lbl_badges = tk.Label(footer, text=mod["badges"], bg=CARD, fg="#64748B", font=("Segoe UI", 8))
        lbl_badges.pack(side="left")

        btn = tk.Button(
            footer,
            text="Abrir módulo  →",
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

        hover_widgets = [card, inner, lbl_tag, lbl_title, lbl_desc, bullets_box, footer, lbl_badges] + bullet_labels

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
        script: Path = Path(mod["script"])
        if not script.is_file():
            messagebox.showerror("Archivo no encontrado", f"No se encontró el script del módulo:\n{script}")
            self.status_var.set(f"Error: falta {script.name}")
            return

        py_exe = resolve_python_executable(prefer_windowless=True)
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
        try:
            subprocess.Popen([py_exe, str(script)], cwd=str(script.parent), creationflags=flags)
            self.status_var.set(f"Abierto en proceso aislado: {mod['title']}")
        except Exception as exc:
            messagebox.showerror("Error al iniciar", f"No se pudo abrir {mod['title']}:\n{exc}")


if __name__ == "__main__":
    MasterBudgetLauncher().mainloop()
