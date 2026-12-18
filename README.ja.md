# 経済性工学・総合予算管理スイート Pro（4モジュール）

🌐 **言語:** [English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | **日本語** | [简体中文](README.zh.md)

**モジュラーPythonデスクトップスイート（`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`）**：統合ランチャー（`main.py`）と全4アプリが **8言語ライブ切替**（`ES · EN · PT · FR · DE · IT · JA · ZH`）に対応。**5カ年総合予算＆モンテカルロ**、**レストラン総合予算Pro**、**CAUE / VAE 代替案比較**、**現在価値・将来価値（TVM）** の4アプリを起動します。

---

## 4つの統合モジュール

### 1. 5カ年総合予算 Pro（`modules/presupuesto_5_anios/PresupuestoMaestro.py`）

- 5年間の損益・CF・貸借対照表（11タブ）、財務比率、NPV/IRR、**モンテカルロ法**、Excel出力。

### 2. レストラン総合予算 Pro（`modules/presupuesto_restaurante/`）

- Excel+VBA移行（`PLANTILLA_2.xlsm`）**8言語ライブ切替**：85品目・155原材料・54職種・12カ月CAPEX・VPN/TIR・CVU。

### 3. CAUE & VAE 比較 Pro（`modules/caue_vae_comparator/`）

- 耐用年数が異なる投資案の比較（**CAUE / VAE**）、ライブ感度分析、**フィッシャー交差利率**、**最小公倍数置換法（MCM）**。

### 4. 現在価値・将来価値 Pro（`modules/valor_presente_futuro/`）

- 6つのTVM計算モジュール：単利・複利・年金・等差/等比勾配・8周期金利換算、SQLite履歴管理・Excel出力。

---

## アーキテクチャ

```mermaid
flowchart TB
    L["2x2 統合ランチャー（8言語）<br/>main.py"] --> M1["1. 5カ年総合予算（8言語）"]
    L --> M2["2. レストラン予算Pro（8言語）"]
    L --> M3["3. CAUE & VAE比較（8言語）"]
    L --> M4["4. 現在・将来価値 TVM（8言語）"]
```

---

## クイックスタート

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

## ディレクトリ構成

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

## ライセンス

[MIT License](LICENSE) の下で公開されています。
