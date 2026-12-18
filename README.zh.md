# 工程经济与全面预算套件 Pro（4 大模块）

🌐 **语言:** [English](README.md) | [Español](README.es.md) | [Português](README.pt.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Italiano](README.it.md) | [日本語](README.ja.md) | **简体中文**

**模块化 Python 桌面财务套件（`Tkinter + Matplotlib + Pillow + NumPy + OpenPyXL + SQLite`）**：统一启动器（`main.py`）及全套 **4 大独立应用**均支持 **8 语实时切换**（`ES · EN · PT · FR · DE · IT · JA · ZH`）：**五年全面预算与蒙特卡洛**、**餐饮预算 Pro**、**等年值 CAUE & VAE 方案比选**、**货币时间价值 TVM（现值/终值/梯度）**。

---

## 4 大集成模块

### 1. 五年全面预算 Pro（`modules/presupuesto_5_anios/PresupuestoMaestro.py`）

- 五年三表配平预测（11 个标签页）、销售目标拆解、水平/垂直与比率分析、NPV/IRR、**蒙特卡洛**与 Excel 导出。

### 2. 餐饮大师预算 Pro（`modules/presupuesto_restaurante/`）

- Excel+VBA 完整迁移（`PLANTILLA_2.xlsm`）**8 语实时切换**：85 菜品、155 原料、54 岗位、12 个月 CAPEX、VPN/TIR 与 CVU。

### 3. CAUE & VAE 方案比选 Pro（`modules/caue_vae_comparator/`）

- 不同寿命期工程方案比选（**CAUE / VAE**）、实时敏感性滑块、**费雪交叉率（Fisher Rate）**与**最小公倍数置换链（MCM）**。

### 4. 现值与终值计算 Pro（`modules/valor_presente_futuro/`）

- 6 大货币时间价值模块：单利、复利、年金、算术/几何梯度、8 种计息周期利率换算、SQLite 历史记录与 Excel 导出。

---

## 系统架构

```mermaid
flowchart TB
    L["2x2 企业启动器（8 语）<br/>main.py"] --> M1["1. 五年全面预算（8 语）"]
    L --> M2["2. 餐饮预算 Pro（8 语）"]
    L --> M3["3. CAUE & VAE 比选（8 语）"]
    L --> M4["4. 现值与终值 TVM（8 语）"]
```

---

## 快速开始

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

## 仓库结构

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

## 开源许可

基于 [MIT License](LICENSE) 开源发布。
