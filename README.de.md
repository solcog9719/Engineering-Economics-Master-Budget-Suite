# Wirtschaftsmathematik & Master-Budget-Suite Pro (4 Module)

🌐 **Sprache:** [English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | **Deutsch** | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

**Modulare Python-Suite (`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`)** mit **4 Desktop-Apps** in **8 Live-Sprachen** (`ES · EN · PT · FR · DE · IT · JA · ZH`) unter `main.py`: **5-Jahres-Masterbudget & Monte Carlo**, **Restaurant Budget Pro**, **CAUE/VAE-Komparator (Fisher / KGV)** und **Bar- & Endwert TVM Pro**.

---

## Die 4 Module

### 1. 5-Jahres-Masterbudget Pro (`modules/presupuesto_5_anios/PresupuestoMaestro.py`)

- GuV, Cashflow & Bilanz über 5 Jahre (`11` Tabs), Kennzahlen, NPV/IRR, Break-Even, **Monte Carlo** und Excel-Export.

### 2. Restaurant Budget Pro (`modules/presupuesto_restaurante/`)

- Excel+VBA-Migration (`PLANTILLA_2.xlsm` · Cartagena) in **8 Sprachen**: 85 Gerichte, 155 Zutaten, 54 Stellen, 12M CAPEX & Szenarien.

### 3. CAUE & VAE Comparator Pro (`modules/caue_vae_comparator/`)

- Vergleich ungleicher Nutzungsdauern (**CAUE / VAE**), Sensitivitätsregler, **Fisher-Rate** und **Ersatzkette (KGV/MCM)**.

### 4. Barwert & Endwert Pro (`modules/valor_presente_futuro/`)

- 6 TVM-Module: Einfacher/Zinseszins, Renten, arithmetische & geometrische Gradienten, Zinskonverter (8 Perioden) & SQLite-Verlauf.

---

## Architektur

```mermaid
flowchart TB
    L["Launcher 2x2 (8 Sprachen)<br/>main.py"] --> M1["1. 5-Jahres-Budget (8 Sprachen)"]
    L --> M2["2. Restaurant Pro (8 Sprachen)"]
    L --> M3["3. CAUE & VAE (8 Sprachen)"]
    L --> M4["4. Barwert & Endwert (8 Sprachen)"]
```

---

## Schnellstart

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

## Projektstruktur

```text
├── main.py                                        # Executive 4-Module Corporate Launcher (2x2 Grid)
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
    │   ├── PresupuestoMaestro.py                  # AppPresupuestoMaestro5Anios (11 tabs & Monte Carlo)
    │   └── presupuestos_guardados.json            # Saved presets JSON
    ├── presupuesto_restaurante/
    │   ├── main.py                                # Restaurant module launcher
    │   ├── restaurant_app.py                      # RestaurantMasterApp (8 tabs, 8 live languages)
    │   ├── restaurant_engine.py                   # Financial engine replicating PLANTILLA_2.xlsm VBA macros
    │   ├── restaurant_i18n.py                     # 8-language runtime dictionary
    │   └── data/la_palenquera_default.json        # Catalog (85 dishes, 155 supplies, 54 employees)
    ├── caue_vae_comparator/
    │   ├── desktop_app.py                         # CAUE & VAE Comparator Pro (Fisher rate & MCM chain)
    │   ├── engine/caue_vae.py                     # Evaluates unequal-life alternatives, sensitivity & MCM
    │   ├── engine/storage.py                      # Presets JSON + Excel export
    │   ├── data/escenarios_caue.json              # Saved alternative comparison scenarios
    │   └── tests/test_caue_vae.py                 # Unit tests for CAUE/VAE & replacement chain
    └── valor_presente_futuro/
        ├── desktop_app.py                         # Time Value of Money Pro (6 modules + amort. + image capture)
        ├── engine/tvm_engine.py                   # Simple, Compound, Annuities, Arithmetic/Geometric Gradients, Rates
        ├── engine/database.py                     # SQLite history repository (TvmHistoryRepository)
        ├── engine/storage.py                      # Excel export
        └── tests/test_tvm.py                      # Unit tests for TVM & gradients
```

---

## Lizenz

Veröffentlicht unter der [MIT-Lizenz](LICENSE).
