# Suíte de Engenharia Econômica e Orçamentos Mestres (4 Módulos)

🌐 **Idioma:** [English](README.md) | [Español](README.es.md) | **Português** | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | [简体中文](README.zh.md)

**Suíte desktop financeira em Python (`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`)** reunindo **4 aplicativos** em **8 idiomas ao vivo** (`ES · EN · PT · FR · DE · IT · JA · ZH`) sob um launcher único (`main.py`): **Orçamento Mestre 5 Anos + Monte Carlo**, **Orçamento Restaurante Pro**, **Comparador CAUE & VAE** e **Valor Presente & Futuro (TVM)**.

---

## Os 4 Módulos Integrados

### 1. Orçamento Mestre Pro 5 Anos (`modules/presupuesto_5_anios/PresupuestoMaestro.py`)

- DRE, Fluxo de Caixa e Balanço balanceados para 5 anos (`11` abas).
- Metas de vendas, análise Horizontal/Vertical, Índices, VPL/TIR, Payback e **Monte Carlo** (`P(VPL > 0)`).

### 2. Orçamento Mestre Restaurante Pro (`modules/presupuesto_restaurante/`)

- Migração Excel + VBA (`PLANTILLA_2.xlsm` · Cartagena) em **8 idiomas** (`85` pratos, `155` insumos, `54` cargos).
- Demanda turística, CAPEX 12 meses, financiamento 60 parcelas, VPL/TIR, CVU e cenários ponderados.

### 3. CAUE & VAE Comparator Pro (`modules/caue_vae_comparator/`)

- Comparação de alternativas com vidas úteis diferentes (**CAUE / VAE**), curvas **Taxa de Fisher** e **Cadeia MCM**.
- Controles deslizantes ao vivo, exportação Excel e testes (`tests/test_caue_vae.py`).

### 4. Valor Presente & Futuro Pro (`modules/valor_presente_futuro/`)

- 6 módulos TVM: Juros Simples/Compostos, Anuidades, Gradientes Aritmético e Geométrico e Conversor de Taxas (8 periodicidades).
- Histórico SQLite, imagens Pillow, tabelas de amortização e testes (`tests/test_tvm.py`).

---

## Arquitetura

```mermaid
flowchart TB
    L["Launcher 2x2 (8 Idiomas)<br/>main.py"] --> M1["1. Orçamento 5 Anos (8 Idiomas)"]
    L --> M2["2. Restaurante Pro (8 Idiomas)"]
    L --> M3["3. CAUE & VAE / Fisher (8 Idiomas)"]
    L --> M4["4. Valor Presente & Futuro (8 Idiomas)"]
```

---

## Execução rápida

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

## Estrutura do projeto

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

## Licença

Publicado sob a [Licença MIT](LICENSE).
