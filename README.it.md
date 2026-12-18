# Suite Ingegneria Economica & Master Budget Pro (4 Moduli)

🌐 **Lingua:** [English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | **Italiano** | [日本語](README.ja.md) | [简体中文](README.zh.md)

**Suite modulare Python (`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`)** con **4 applicazioni** in **8 lingue dal vivo** (`ES · EN · PT · FR · DE · IT · JA · ZH`) da `main.py`: **Master Budget 5 Anni & Monte Carlo**, **Budget Ristorante Pro**, **Comparatore CAUE & VAE (Fisher / MCM)** e **Valore Attuale & Futuro (TVM)**.

---

## I 4 Moduli

### 1. Master Budget Pro 5 Anni (`modules/presupuesto_5_anios/PresupuestoMaestro.py`)

- Conto Economico, Flussi di Cassa e Stato Patrimoniale 5 anni (`11` schede), Indici, VAN/TIR, **Monte Carlo** ed Excel.

### 2. Budget Ristorante Pro (`modules/presupuesto_restaurante/`)

- Migrazione Excel + VBA (`PLANTILLA_2.xlsm` · Cartagena) in **8 lingue**: 85 piatti, 155 ingredienti, 54 ruoli, CAPEX 12M, VAN/TIR & CVP.

### 3. CAUE & VAE Comparator Pro (`modules/caue_vae_comparator/`)

- Alternative con vita utile diversa (**CAUE / VAE**), cursori di sensibilità, **Tasso di Fisher** e **Catena di sostituzione MCM**.

### 4. Valore Attuale & Futuro Pro (`modules/valor_presente_futuro/`)

- 6 moduli TVM: Interesse Semplice/Composto, Rendite, Gradienti Aritmetico/Geometrico, Convertitore tassi (8 periodicità) e storico SQLite.

---

## Architettura

```mermaid
flowchart TB
    L["Launcher 2x2 (8 Lingue)<br/>main.py"] --> M1["1. Budget 5 Anni (8 Lingue)"]
    L --> M2["2. Ristorante Pro (8 Lingue)"]
    L --> M3["3. CAUE & VAE (8 Lingue)"]
    L --> M4["4. Valore Attuale & Futuro (8 Lingue)"]
```

---

## Avvio rapido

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

## Struttura del progetto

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

## Licenza

Rilasciato sotto [Licenza MIT](LICENSE).
