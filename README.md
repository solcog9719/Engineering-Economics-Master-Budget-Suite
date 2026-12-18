# Engineering Economics & Master Budget Suite Pro (4 Modules)

🌐 **Language:** **English** | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

**Modular Python financial desktop suite (`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`)** launching **4 specialized applications** in **8 live languages** (`ES · EN · PT · FR · DE · IT · JA · ZH`) from a unified dark executive hub (`main.py`): **5-Year Master Budget & Monte Carlo**, **Restaurant Master Budget Pro**, **CAUE & VAE Unequal-Life Comparator**, and **Present & Future Value TVM Pro**.

---

## The 4 Modules

### 1. 5-Year Master Budget Pro (`modules/presupuesto_5_anios/PresupuestoMaestro.py`)

- Balanced 5-year projections (`ParametrosPresupuesto5Anios`): Income Statement, Cash Flow Statement, and Balance Sheet.
- 11 tabs: Sales Targets (Annual/Monthly/Biweekly/Weekly/Daily), Horizontal/Vertical analysis, Liquidity/Solvency/Activity/Profitability Ratios.
- Valuation (**NPV/VAN**, **IRR/TIR**, **B/C**, **Payback**, Year-5 liquidation), Break-Even, 2x2 charts, and 3-scenario **Monte Carlo** (`P(VAN > 0)`) + `.xlsx` export.

### 2. Restaurant Master Budget Pro (`modules/presupuesto_restaurante/`)

- Full migration from Excel + VBA (`PLANTILLA_2.xlsm` · *La Palenquera*, Cartagena) with **live 8-language UI switcher** (`restaurant_i18n.py`).
- Catalog of **85 dishes**, **155 supplies/recipes**, **54 payroll roles** with Colombia surcharge factor, Cartagena tourism demand funnel & seasonality.
- 12-month CAPEX & cumulative-deficit Working Capital, 60-installment financing, **NPV/IRR**, CVU Break-Even & Optimistic/Base/Pessimistic **Weighted Average NPV** scenarios.

### 3. CAUE & VAE Comparator Pro (`modules/caue_vae_comparator/`)

- Evaluates engineering projects with **unequal useful lives** via Equivalent Uniform Annual Cost/Value (**CAUE / VAE**) and NPV (`caue_vae.py`).
- Live interactive sensitivity sliders, crossover rate / **Fisher Rate** charts, and **LCM Replacement Chain (Cadena MCM)** analysis.
- JSON scenario workspace (`escenarios_caue.json`), multi-sheet Excel export, and automated pytest suite (`tests/test_caue_vae.py`).

### 4. Present & Future Value Pro (`modules/valor_presente_futuro/`)

- 6 Time-Value-of-Money (TVM) modules (`tvm_engine.py`): **Simple Interest**, **Compound Interest**, **Annuities**, **Arithmetic Gradient (`P/A`, `P/G`)**, **Geometric Gradient (incl. `i == g`)**, and **Universal 8-Periodicity Rate Converter**.
- Ordinary & Due (`Vencida / Anticipada`) conventions, reverse variable solving (`n`, `i`, `A1`), custom amortization schedules, SQLite exercise history (`TvmHistoryRepository`), screenshot/image attachments (Pillow), and Excel export.
- Includes automated pytest suite (`tests/test_tvm.py`).

---

## Architecture

```mermaid
flowchart TB
    L["Corporate 2x2 Launcher (8 Langs)<br/>main.py / launch_suite.py"] --> M1["1. 5-Year Master Budget<br/>PresupuestoMaestro.py (11 Tabs, 8 Langs)"]
    L --> M2["2. Restaurant Master Budget<br/>restaurant_app.py (8 Tabs, 8 Langs)"]
    L --> M3["3. CAUE & VAE Comparator<br/>caue_vae_comparator/desktop_app.py (8 Langs)"]
    L --> M4["4. Present & Future Value (TVM)<br/>valor_presente_futuro/desktop_app.py (8 Langs)"]
```

---

## Quick Start & Tests

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# Launch the 4-Module Suite
python main.py

# Run unit tests for CAUE/VAE and TVM engines
pytest modules/caue_vae_comparator/tests -v
pytest modules/valor_presente_futuro/tests -v
```

---

## Repository Structure

```text
├── main.py                                        # Executive 4-Module Corporate Launcher (2x2 Grid, 8 Langs)
├── launcher_ie_i18n.py                            # 8-language runtime dictionary for the launcher
├── launch_suite.py                                # Windowless Windows launcher
├── requirements.txt                               # matplotlib, numpy, numpy-financial, openpyxl, pillow, pytest
├── .gitignore                                     # Excludes caches, .venv, SQLite history DB, media & .xlsx
├── LICENSE                                        # MIT License
├── README.md                                      # Documentation (English)
├── README.es.md                                   # Documentation (Español)
├── README.pt.md                                   # Documentation (Português)
├── README.fr.md                                   # Documentation (Français)
├── README.de.md                                   # Documentation (Deutsch)
├── README.it.md                                   # Documentation (Italiano)
├── README.ja.md                                   # Documentation (日本語)
├── README.zh.md                                   # Documentation (简体中文)
└── modules/
    ├── presupuesto_5_anios/
    │   ├── PresupuestoMaestro.py                  # AppPresupuestoMaestro5Anios (11 tabs, Monte Carlo, 8 langs)
    │   ├── presupuesto_maestro_i18n.py            # 8-language runtime dictionary
    │   └── presupuestos_guardados.json            # Saved presets JSON
    ├── presupuesto_restaurante/
    │   ├── main.py                                # Restaurant module launcher
    │   ├── restaurant_app.py                      # RestaurantMasterApp (8 tabs, 8 live languages)
    │   ├── restaurant_engine.py                   # Financial engine replicating PLANTILLA_2.xlsm VBA macros
    │   ├── restaurant_i18n.py                     # 8-language runtime dictionary
    │   └── data/la_palenquera_default.json        # Catalog (85 dishes, 155 supplies, 54 employees)
    ├── caue_vae_comparator/
    │   ├── desktop_app.py                         # CAUE & VAE Comparator Pro (Fisher rate, MCM, 8 langs)
    │   ├── i18n_caue.py                           # 8-language runtime dictionary
    │   ├── engine/caue_vae.py                     # Evaluates unequal-life alternatives, sensitivity & MCM
    │   ├── engine/storage.py                      # Presets JSON + Excel export
    │   ├── data/escenarios_caue.json              # Saved alternative comparison scenarios
    │   └── tests/test_caue_vae.py                 # Unit tests for CAUE/VAE & replacement chain
    └── valor_presente_futuro/
        ├── desktop_app.py                         # Time Value of Money Pro (6 modules, amort., photos, 8 langs)
        ├── i18n_tvm.py                            # 8-language runtime dictionary
        ├── engine/tvm_engine.py                   # Simple, Compound, Annuities, Arithmetic/Geometric Gradients, Rates
        ├── engine/database.py                     # SQLite history repository (TvmHistoryRepository)
        ├── engine/storage.py                      # Excel export
        └── tests/test_tvm.py                      # Unit tests for TVM & gradients
```

---

## License

Released under the [MIT License](LICENSE).
