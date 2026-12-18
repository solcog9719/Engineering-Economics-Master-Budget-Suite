# Suite Ingénierie Économique & Budgets Directeurs (4 Modules)

🌐 **Langue :** [English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | **Français** | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

**Suite Python desktop (`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`)** unifiant **4 applications** en **8 langues en direct** (`ES · EN · PT · FR · DE · IT · JA · ZH`) depuis `main.py` : **Budget Directeur 5 Ans & Monte Carlo**, **Budget Restaurant Pro**, **Comparateur CAUE & VAE (Fisher / PPCM)** et **Valeur Actuelle & Future (TVM)**.

---

## Les 4 Modules

### 1. Budget Directeur Pro 5 Ans (`modules/presupuesto_5_anios/PresupuestoMaestro.py`)

- Compte de résultat, Flux et Bilan équilibrés sur 5 ans (`11` onglets), Ratios, VAN/TRI, **Monte Carlo** et Excel.

### 2. Budget Restaurant Pro (`modules/presupuesto_restaurante/`)

- Migration Excel + VBA (`PLANTILLA_2.xlsm` · Carthagène) en **8 langues** : 85 plats, 155 intrants, paie 54 postes, CAPEX 12 mois, VAN/TRI et CVP.

### 3. Comparateur CAUE & VAE Pro (`modules/caue_vae_comparator/`)

- Projets à durées de vie inégales (**CAUE / VAE**), sensibilité temps réel, **Taux de Fisher** et **Chaîne de remplacement PPCM**.

### 4. Valeur Actuelle & Future Pro (`modules/valor_presente_futuro/`)

- 6 modules TVM : Intérêts Simples/Composés, Annuités, Gradients Arithmétique/Géométrique, Convertisseur de taux (8 périodicités) et historique SQLite.

---

## Architecture

```mermaid
flowchart TB
    L["Lanceur 2x2 (8 Langues)<br/>main.py"] --> M1["1. Budget 5 Ans (8 Langues)"]
    L --> M2["2. Restaurant Pro (8 Langues)"]
    L --> M3["3. CAUE & VAE (8 Langues)"]
    L --> M4["4. Valeur Actuelle & Future (8 Langues)"]
```

---

## Démarrage rapide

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

## Structure du dépôt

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

## Licence

Distribué sous [Licence MIT](LICENSE).
