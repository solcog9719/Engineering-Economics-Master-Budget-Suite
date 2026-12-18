# -*- coding: utf-8 -*-
"""
Internacionalización en 8 idiomas para el launcher Ingeniería Económica:
Español (es), English (en), Português (pt), Français (fr),
Deutsch (de), Italiano (it), 日本語 (ja), 简体中文 (zh).
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict

UI_LANGUAGES: Dict[str, str] = {
    "Español": "es",
    "English": "en",
    "Português": "pt",
    "Français": "fr",
    "Deutsch": "de",
    "Italiano": "it",
    "日本語": "ja",
    "简体中文": "zh",
}

PREF_PATH = Path(__file__).resolve().parent / ".ie_ui_prefs.json"
REST_PREF_PATH = Path(__file__).resolve().parent / "modules" / "presupuesto_restaurante" / ".rest_ui_prefs.json"
GLOBAL_PREF_PATH = Path(r"C:\Users\mlope\Desktop\SOLUCIONES\GITHUB\.ie_ui_prefs.json")
GLOBAL_REST_PREF_PATH = Path(r"C:\Users\mlope\.gemini\antigravity\scratch\presupuesto_restaurante_pro\.rest_ui_prefs.json")


def load_ui_lang_pref() -> str:
    """Carga el idioma guardado del ecosistema Ingeniería Económica."""
    for path in (PREF_PATH, GLOBAL_PREF_PATH):
        if path.is_file():
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                name = data.get("ui_language")
                if name in UI_LANGUAGES:
                    return str(name)
            except Exception:
                pass
    return "Español"


def save_ui_lang_pref(lang_name: str) -> None:
    """Guarda el idioma seleccionado y lo propaga al módulo Restaurante Pro."""
    if lang_name not in UI_LANGUAGES:
        return
    payload = json.dumps({"ui_language": lang_name}, indent=2, ensure_ascii=False)
    for target in (PREF_PATH, REST_PREF_PATH, GLOBAL_PREF_PATH, GLOBAL_REST_PREF_PATH):
        try:
            if target.parent.is_dir():
                target.write_text(payload, encoding="utf-8")
        except Exception:
            pass


STRINGS: Dict[str, Dict[str, Any]] = {
    "es": {
        "win_title": "Ingeniería Económica & Presupuestos Maestros",
        "header_title": "Acceso Rápido: Ingeniería Económica & Presupuestos",
        "header_sub": "Menú dedicado de {n} programas  |  8 Idiomas · Menu Maestro Pro",
        "lbl_lang": "Idioma:",
        "status_ready": "Listo. Elige uno de los {n} programas.",
        "status_missing": "No existe: {path}",
        "status_opening": "Abriendo {name}...",
        "status_error": "Error al abrir aplicación.",
        "err_missing_title": "Archivo no encontrado",
        "err_missing_msg": "No se encontró el script:\n{path}",
        "err_open_title": "Error al abrir",
        "apps": {
            "presupuesto_maestro": {
                "area": "Finanzas",
                "name": "PRESUPUESTO MAESTRO",
                "desc": "Proyección 5 años, metas de ventas, estados financieros, balance y Monte Carlo.",
                "btn": "Abrir Presupuesto Maestro",
            },
            "presupuesto_restaurante": {
                "area": "Restaurantes · Cartagena",
                "name": "PRESUPUESTO RESTAURANTE",
                "desc": "85 platos, 155 insumos/recetas, demanda turística, nómina, CAPEX, VPN/TIR, equilibrio y escenarios (8 idiomas).",
                "btn": "Abrir Presupuesto Restaurante",
            },
            "caue_vae": {
                "area": "Ingeniería Económica",
                "name": "CAUE & VAE COMPARATOR",
                "desc": "Comparación de alternativas con distinta vida útil (CAUE/VAE), barras de sensibilidad en vivo, tasa Fisher y cadena MCM.",
                "btn": "Abrir Comparador CAUE / VAE",
            },
            "tvm_pro": {
                "area": "Ingeniería Económica (TVM)",
                "name": "VALOR PRESENTE & FUTURO",
                "desc": "Interés Simple, Compuesto, Anualidades, Gradientes Aritmético y Geométrico (Vencido/Anticipado) y Conversor de Tasas.",
                "btn": "Abrir Valor Presente / Futuro",
            },
        },
    },
    "en": {
        "win_title": "Engineering Economics & Master Budgets",
        "header_title": "Quick Launch: Engineering Economics & Budgets",
        "header_sub": "Dedicated {n}-app suite  |  8 Languages · Menu Maestro Pro",
        "lbl_lang": "Language:",
        "status_ready": "Ready. Choose one of the {n} applications.",
        "status_missing": "Not found: {path}",
        "status_opening": "Opening {name}...",
        "status_error": "Error launching application.",
        "err_missing_title": "File not found",
        "err_missing_msg": "Script not found:\n{path}",
        "err_open_title": "Launch error",
        "apps": {
            "presupuesto_maestro": {
                "area": "Finance",
                "name": "MASTER BUDGET",
                "desc": "5-year projection, sales targets, financial statements, balance sheet, and Monte Carlo simulation.",
                "btn": "Open Master Budget",
            },
            "presupuesto_restaurante": {
                "area": "Restaurants · Cartagena",
                "name": "RESTAURANT BUDGET",
                "desc": "85 dishes, 155 ingredients/recipes, tourist demand, payroll, CAPEX, NPV/IRR, break-even, and scenarios (8 languages).",
                "btn": "Open Restaurant Budget",
            },
            "caue_vae": {
                "area": "Engineering Economics",
                "name": "EUAC & EUAB COMPARATOR",
                "desc": "Comparison of unequal-life alternatives (EUAC/EUAB), live sensitivity sliders, Fisher rate, and LCM chain.",
                "btn": "Open CAUE / VAE Comparator",
            },
            "tvm_pro": {
                "area": "Engineering Economics (TVM)",
                "name": "PRESENT & FUTURE VALUE",
                "desc": "Simple & Compound Interest, Annuities, Arithmetic & Geometric Gradients (Ordinary/Due), and Rate Converter.",
                "btn": "Open Present / Future Value",
            },
        },
    },
    "pt": {
        "win_title": "Engenharia Econômica & Orçamentos Mestres",
        "header_title": "Acesso Rápido: Engenharia Econômica & Orçamentos",
        "header_sub": "Menu dedicado de {n} programas  |  8 Idiomas · Menu Maestro Pro",
        "lbl_lang": "Idioma:",
        "status_ready": "Pronto. Escolha um dos {n} programas.",
        "status_missing": "Não encontrado: {path}",
        "status_opening": "Abrindo {name}...",
        "status_error": "Erro ao abrir o aplicativo.",
        "err_missing_title": "Arquivo não encontrado",
        "err_missing_msg": "Script não encontrado:\n{path}",
        "err_open_title": "Erro ao abrir",
        "apps": {
            "presupuesto_maestro": {
                "area": "Finanças",
                "name": "ORÇAMENTO MESTRE",
                "desc": "Projeção de 5 anos, metas de vendas, demonstrativos financeiros, balanço e Monte Carlo.",
                "btn": "Abrir Orçamento Mestre",
            },
            "presupuesto_restaurante": {
                "area": "Restaurantes · Cartagena",
                "name": "ORÇAMENTO RESTAURANTE",
                "desc": "85 pratos, 155 insumos/receitas, demanda turística, folha, CAPEX, VPL/TIR, ponto de equilíbrio e cenários (8 idiomas).",
                "btn": "Abrir Orçamento Restaurante",
            },
            "caue_vae": {
                "area": "Engenharia Econômica",
                "name": "COMPARADOR CAUE & VAE",
                "desc": "Comparação de alternativas com vidas úteis distintas (CAUE/VAE), barras de sensibilidade ao vivo, taxa Fisher e cadeia MMC.",
                "btn": "Abrir Comparador CAUE / VAE",
            },
            "tvm_pro": {
                "area": "Engenharia Econômica (TVM)",
                "name": "VALOR PRESENTE & FUTURO",
                "desc": "Juros Simples, Compostos, Anuidades, Gradientes Aritmético e Geométrico (Postecipado/Antecipado) e Conversor de Taxas.",
                "btn": "Abrir Valor Presente / Futuro",
            },
        },
    },
    "fr": {
        "win_title": "Ingénierie Économique & Budgets Maîtres",
        "header_title": "Accès Rapide : Ingénierie Économique & Budgets",
        "header_sub": "Menu dédié de {n} programmes  |  8 Langues · Menu Maestro Pro",
        "lbl_lang": "Langue :",
        "status_ready": "Prêt. Choisissez l'une des {n} applications.",
        "status_missing": "Introuvable : {path}",
        "status_opening": "Ouverture de {name}...",
        "status_error": "Erreur lors du lancement.",
        "err_missing_title": "Fichier introuvable",
        "err_missing_msg": "Script introuvable :\n{path}",
        "err_open_title": "Erreur d'ouverture",
        "apps": {
            "presupuesto_maestro": {
                "area": "Finances",
                "name": "BUDGET MAÎTRE",
                "desc": "Projection sur 5 ans, objectifs de ventes, états financiers, bilan et simulation Monte Carlo.",
                "btn": "Ouvrir Budget Maître",
            },
            "presupuesto_restaurante": {
                "area": "Restaurants · Carthagène",
                "name": "BUDGET RESTAURANT",
                "desc": "85 plats, 155 ingrédients/recettes, demande touristique, paie, CAPEX, VAN/TRI, seuil de rentabilité et scénarios (8 langues).",
                "btn": "Ouvrir Budget Restaurant",
            },
            "caue_vae": {
                "area": "Ingénierie Économique",
                "name": "COMPARATEUR CAUE & VAE",
                "desc": "Comparaison d'alternatives à durées de vie inégales (CAUE/VAE), curseurs en direct, taux de Fisher et chaîne PPCM.",
                "btn": "Ouvrir Comparateur CAUE / VAE",
            },
            "tvm_pro": {
                "area": "Ingénierie Économique (TVM)",
                "name": "VALEUR ACTUELLE & FUTURE",
                "desc": "Intérêts simples et composés, annuités, gradients arithmétique et géométrique (terme échu/à échoir) et convertisseur de taux.",
                "btn": "Ouvrir Valeur Actuelle / Future",
            },
        },
    },
    "de": {
        "win_title": "Wirtschaftsingenieurwesen & Masterbudgets",
        "header_title": "Schnellzugriff: Wirtschaftsingenieurwesen & Budgets",
        "header_sub": "Dediziertes Menü mit {n} Programmen  |  8 Sprachen · Menu Maestro Pro",
        "lbl_lang": "Sprache:",
        "status_ready": "Bereit. Wählen Sie eine der {n} Anwendungen.",
        "status_missing": "Nicht gefunden: {path}",
        "status_opening": "{name} wird geöffnet...",
        "status_error": "Fehler beim Starten der Anwendung.",
        "err_missing_title": "Datei nicht gefunden",
        "err_missing_msg": "Skript nicht gefunden:\n{path}",
        "err_open_title": "Startfehler",
        "apps": {
            "presupuesto_maestro": {
                "area": "Finanzen",
                "name": "MASTERBUDGET",
                "desc": "5-Jahres-Prognose, Umsatzziele, Finanzberichte, Bilanz und Monte-Carlo-Simulation.",
                "btn": "Masterbudget öffnen",
            },
            "presupuesto_restaurante": {
                "area": "Restaurants · Cartagena",
                "name": "RESTAURANT-BUDGET",
                "desc": "85 Gerichte, 155 Zutaten/Rezepte, Tourismusnachfrage, Lohnabrechnung, CAPEX, Kapitalwert/IZF, Break-even & Szenarien (8 Sprachen).",
                "btn": "Restaurant-Budget öffnen",
            },
            "caue_vae": {
                "area": "Wirtschaftsingenieurwesen",
                "name": "CAUE & VAE VERGLEICHER",
                "desc": "Vergleich von Alternativen mit ungleicher Nutzungsdauer (CAUE/VAE), Live-Regler, Fisher-Zinssatz und KGV-Kette.",
                "btn": "CAUE / VAE Vergleicher öffnen",
            },
            "tvm_pro": {
                "area": "Wirtschaftsingenieurwesen (TVM)",
                "name": "BARWERT & ENDWERT",
                "desc": "Einfache & Zinseszinsen, Annuitäten, arithmetische & geometrische Gradienten (nachschüssig/vorschüssig) und Zinskonverter.",
                "btn": "Barwert / Endwert öffnen",
            },
        },
    },
    "it": {
        "win_title": "Ingegneria Economica & Budget Principali",
        "header_title": "Accesso Rapido: Ingegneria Economica & Budget",
        "header_sub": "Menu dedicato di {n} programmi  |  8 Lingue · Menu Maestro Pro",
        "lbl_lang": "Lingua:",
        "status_ready": "Pronto. Scegli una delle {n} applicazioni.",
        "status_missing": "Non trovato: {path}",
        "status_opening": "Apertura di {name}...",
        "status_error": "Errore all'avvio dell'applicazione.",
        "err_missing_title": "File non trovato",
        "err_missing_msg": "Script non trovato:\n{path}",
        "err_open_title": "Errore di apertura",
        "apps": {
            "presupuesto_maestro": {
                "area": "Finanza",
                "name": "BUDGET PRINCIPALE",
                "desc": "Proiezione a 5 anni, obiettivi di vendita, bilanci finanziari, stato patrimoniale e Monte Carlo.",
                "btn": "Apri Budget Principale",
            },
            "presupuesto_restaurante": {
                "area": "Ristoranti · Cartagena",
                "name": "BUDGET RISTORANTE",
                "desc": "85 piatti, 155 ingredienti/ricette, domanda turistica, buste paga, CAPEX, VAN/TIR, pareggio e scenari (8 lingue).",
                "btn": "Apri Budget Ristorante",
            },
            "caue_vae": {
                "area": "Ingegneria Economica",
                "name": "COMPARATORE CAUE & VAE",
                "desc": "Confronto tra alternative con vita utile diversa (CAUE/VAE), cursori live, tasso di Fisher e catena MCM.",
                "btn": "Apri Comparatore CAUE / VAE",
            },
            "tvm_pro": {
                "area": "Ingegneria Economica (TVM)",
                "name": "VALORE ATTUALE & FUTURO",
                "desc": "Interesse Semplice e Composto, Rendite, Gradienti Aritmetico e Geometrico (Posticipato/Anticipato) e Convertitore Tassi.",
                "btn": "Apri Valore Attuale / Futuro",
            },
        },
    },
    "ja": {
        "win_title": "経済工学・マスター予算スイート",
        "header_title": "クイック起動：経済工学・予算管理",
        "header_sub": "{n} プログラム専用メニュー  |  8言語対応 · Menu Maestro Pro",
        "lbl_lang": "言語:",
        "status_ready": "準備完了。{n}つのプログラムから選択してください。",
        "status_missing": "見つかりません: {path}",
        "status_opening": "{name} を開いています...",
        "status_error": "アプリの起動エラー。",
        "err_missing_title": "ファイルが見つかりません",
        "err_missing_msg": "スクリプトが見つかりません:\n{path}",
        "err_open_title": "起動エラー",
        "apps": {
            "presupuesto_maestro": {
                "area": "財務",
                "name": "マスター予算",
                "desc": "5年予測、売上目標、財務諸表、貸借対照表、モンテカルロシミュレーション。",
                "btn": "マスター予算を開く",
            },
            "presupuesto_restaurante": {
                "area": "レストラン・カルタヘナ",
                "name": "レストラン予算",
                "desc": "85品、155食材・レシピ、観光需要、人件費、CAPEX、NPV/IRR、損益分岐点、シナリオ（8言語対応）。",
                "btn": "レストラン予算を開く",
            },
            "caue_vae": {
                "area": "経済工学",
                "name": "CAUE・VAE 比較ツール",
                "desc": "耐用年数の異なる投資案の比較（CAUE/VAE）、リアルタイム感度スライダー、フィッシャー交差率、最小公倍数連鎖。",
                "btn": "CAUE / VAE 比較を開く",
            },
            "tvm_pro": {
                "area": "経済工学 (TVM)",
                "name": "現在価値・将来価値 Pro",
                "desc": "単利・複利、年金、算術・幾何勾配（期末/期首）、利率換算コンバーター。",
                "btn": "現在価値 / 将来価値を開く",
            },
        },
    },
    "zh": {
        "win_title": "工程经济学与全面预算套件",
        "header_title": "快速启动：工程经济学与预算管理",
        "header_sub": "{n} 个专用程序菜单  |  8种语言 · Menu Maestro Pro",
        "lbl_lang": "语言:",
        "status_ready": "就绪。请选择 {n} 个程序之一。",
        "status_missing": "未找到: {path}",
        "status_opening": "正在打开 {name}...",
        "status_error": "启动应用程序时出错。",
        "err_missing_title": "未找到文件",
        "err_missing_msg": "未找到脚本:\n{path}",
        "err_open_title": "启动错误",
        "apps": {
            "presupuesto_maestro": {
                "area": "财务",
                "name": "全面预算",
                "desc": "5年预测、销售目标、财务报表、资产负债表及蒙特卡洛模拟。",
                "btn": "打开全面预算",
            },
            "presupuesto_restaurante": {
                "area": "餐饮 · 卡塔赫纳",
                "name": "餐厅预算",
                "desc": "85道菜品、155种原料配方、旅游需求、薪酬、CAPEX、NPV/IRR、盈亏平衡与情景分析（8种语言）。",
                "btn": "打开餐厅预算",
            },
            "caue_vae": {
                "area": "工程经济学",
                "name": "CAUE & VAE 比较器",
                "desc": "不同寿命周期方案对比（CAUE/VAE）、实时灵敏度滑块、费雪交叉利率及最小公倍数链。",
                "btn": "打开 CAUE / VAE 比较器",
            },
            "tvm_pro": {
                "area": "工程经济学 (TVM)",
                "name": "现值与终值 Pro",
                "desc": "单利、复利、年金、算术与几何梯度（期末/期初）及利率换算器。",
                "btn": "打开现值 / 终值",
            },
        },
    },
}


def tr_launcher(lang_name: str, key: str, **kwargs: Any) -> str:
    code = UI_LANGUAGES.get(lang_name, "es")
    bundle = STRINGS.get(code, STRINGS["es"])
    val = bundle.get(key, STRINGS["es"].get(key, key))
    if isinstance(val, str) and kwargs:
        return val.format(**kwargs)
    return str(val)


def tr_app(lang_name: str, app_key: str) -> Dict[str, str]:
    code = UI_LANGUAGES.get(lang_name, "es")
    apps = STRINGS.get(code, STRINGS["es"]).get("apps", {})
    return apps.get(app_key, STRINGS["es"]["apps"][app_key])
