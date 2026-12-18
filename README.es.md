# Suite de Ingeniería Económica y Presupuestos Maestros (4 Módulos)

🌐 **Idioma:** [English](README.md) | **Español** | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

**Suite financiera modular en Python (`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`)** que centraliza **4 aplicaciones independientes** en **8 idiomas en vivo** (`ES · EN · PT · FR · DE · IT · JA · ZH`) desde un launcher corporativo (`main.py`): **Presupuesto Maestro a 5 Años + Monte Carlo**, **Presupuesto Restaurante Pro**, **Comparador CAUE & VAE (Vidas Distintas / Fisher)** y **Valor Presente & Futuro Pro (TVM)**.

---

## Los 4 Módulos Integrados

### 1. Presupuesto Maestro Pro a 5 Años (`modules/presupuesto_5_anios/PresupuestoMaestro.py`)

- Proyección contable cuadrada a 5 años (`ParametrosPresupuesto5Anios`): Estado de Resultados, Flujo de Caja y Balance General.
- 11 pestañas: Metas de Ventas (Anual a Diaria), Análisis Horizontal/Vertical y Ratios de Liquidez, Solvencia, Actividad y Rentabilidad.
- Valoración (**VAN**, **TIR**, **B/C**, **Payback**, Liquidación Año 5), Punto de Equilibrio, gráficas 2x2, **Monte Carlo** (`P(VAN > 0)`) y exportación Excel.

### 2. Presupuesto Maestro Restaurante Pro (`modules/presupuesto_restaurante/`)

- Migración integral de Excel + VBA (`PLANTILLA_2.xlsm` · *La Palenquera*, Cartagena) con selector en vivo de **8 idiomas** (`restaurant_i18n.py`).
- **85 platos**, **155 insumos/recetas**, **54 cargos** con factor prestacional Colombia, embudo de demanda turística y estacionalidad 12 meses.
- CAPEX, Capital de Trabajo por déficit máximo acumulado, financiamiento 60 cuotas, **VPN/TIR**, Punto de Equilibrio CVU y 3 escenarios ponderados.

### 3. CAUE & VAE Comparator Pro (`modules/caue_vae_comparator/`)

- Comparación rigurosa de alternativas con **distinta vida útil** mediante Costo/Valor Anual Uniforme Equivalente (**CAUE / VAE**) y VPN (`caue_vae.py`).
- Barras de sensibilidad en vivo, curva de cruce TEA / **Tasa de Fisher** y análisis por **Cadena de Reemplazo (MCM)**.
- Escenarios JSON (`escenarios_caue.json`), exportación a Excel y pruebas unitarias (`tests/test_caue_vae.py`).

### 4. Valor Presente & Valor Futuro Pro (`modules/valor_presente_futuro/`)

- 6 módulos TVM (`tvm_engine.py`): **Interés Simple**, **Compuesto**, **Anualidades**, **Gradiente Aritmético (`P/A`, `P/G`)**, **Gradiente Geométrico (incl. `i == g`)** y **Conversor Universal de Tasas** (8 periodicidades).
- Modalidades Vencida/Anticipada, despejes (`n`, `i`, `A1`), tablas de amortización/capitalización, historial en **SQLite**, captura de imágenes (Pillow) y Excel.
- Incluye pruebas unitarias automatizadas (`tests/test_tvm.py`).

---

## Arquitectura

```mermaid
flowchart TB
    L["Launcher Corporativo 2x2 (8 Idiomas)<br/>main.py / launch_suite.py"] --> M1["1. Presupuesto Maestro 5 Años<br/>PresupuestoMaestro.py (11 Pestañas, 8 Idiomas)"]
    L --> M2["2. Presupuesto Restaurante Pro<br/>restaurant_app.py (8 Pestañas, 8 Idiomas)"]
    L --> M3["3. CAUE & VAE Comparator<br/>caue_vae_comparator/desktop_app.py (8 Idiomas)"]
    L --> M4["4. Valor Presente & Futuro (TVM)<br/>valor_presente_futuro/desktop_app.py (8 Idiomas)"]
```

---

## Instalación, Ejecución y Pruebas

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

## Estructura del repositorio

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

## Licencia

Publicado bajo licencia [MIT](LICENSE).
