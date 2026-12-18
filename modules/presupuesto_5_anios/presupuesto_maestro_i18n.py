# -*- coding: utf-8 -*-
"""
Internacionalización en 8 idiomas para Presupuesto Maestro Pro (5 Años):
Español (es), English (en), Português (pt), Français (fr),
Deutsch (de), Italiano (it), 日本語 (ja), 简体中文 (zh).
"""

from __future__ import annotations

import json
import os
import tkinter as tk
from pathlib import Path
from typing import Dict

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

REPO_IE_PREF = Path(__file__).resolve().parents[2] / ".ie_ui_prefs.json"
SHARED_IE_PREF = Path(r"C:\Users\mlope\Desktop\SOLUCIONES\GITHUB\.ie_ui_prefs.json")


def load_ui_lang_pref() -> str:
    env_lang = os.environ.get("SUITE_UI_LANG")
    if env_lang in UI_LANGUAGES:
        return str(env_lang)
    for pref in (REPO_IE_PREF, SHARED_IE_PREF):
        if pref.is_file():
            try:
                data = json.loads(pref.read_text(encoding="utf-8"))
                name = data.get("ui_language")
                if name in UI_LANGUAGES:
                    return str(name)
            except Exception:
                pass
    return "Español"


def save_ui_lang_pref(lang_name: str) -> None:
    if lang_name not in UI_LANGUAGES:
        return
    payload = json.dumps({"ui_language": lang_name}, indent=2, ensure_ascii=False)
    for pref in (REPO_IE_PREF, SHARED_IE_PREF):
        try:
            if pref.parent.is_dir():
                pref.write_text(payload, encoding="utf-8")
        except Exception:
            pass


# Mapa: texto_es -> {en, pt, fr, de, it, ja, zh}
PHRASES: Dict[str, Dict[str, str]] = {
    "Presupuesto Maestro Pro — Modelo Financiero a 5 Años": {
        "en": "Master Budget Pro — 5-Year Financial Model",
        "pt": "Orçamento Mestre Pro — Modelo Financeiro 5 Anos",
        "fr": "Budget Maître Pro — Modèle Financier 5 Ans",
        "de": "Masterbudget Pro — 5-Jahres-Finanzmodell",
        "it": "Budget Principale Pro — Modello Finanziario 5 Anni",
        "ja": "マスター予算 Pro — 5カ年財務モデル",
        "zh": "全面预算 Pro — 5年财务模型",
    },
    "PRESUPUESTO MAESTRO PRO (5 AÑOS)": {
        "en": "MASTER BUDGET PRO (5 YEARS)",
        "pt": "ORÇAMENTO MESTRE PRO (5 ANOS)",
        "fr": "BUDGET MAÎTRE PRO (5 ANS)",
        "de": "MASTERBUDGET PRO (5 JAHRE)",
        "it": "BUDGET PRINCIPALE PRO (5 ANNI)",
        "ja": "マスター予算 PRO（5カ年）",
        "zh": "全面预算 PRO（5年）",
    },
    "Proyeccion financiera, punto de equilibrio, ratios, graficas y Monte Carlo": {
        "en": "Financial projection, break-even point, ratios, charts, and Monte Carlo",
        "pt": "Projeção financeira, ponto de equilíbrio, índices, gráficos e Monte Carlo",
        "fr": "Projection financière, seuil de rentabilité, ratios, graphiques et Monte Carlo",
        "de": "Finanzprognose, Break-even-Punkt, Kennzahlen, Diagramme & Monte Carlo",
        "it": "Proiezione finanziaria, punto di pareggio, indici, grafici e Monte Carlo",
        "ja": "財務予測・損益分岐点・財務指標・グラフ・モンテカルロ",
        "zh": "财务预测、盈亏平衡点、财务比率、图表与蒙特卡洛模拟",
    },
    "Idioma:": {
        "en": "Language:",
        "pt": "Idioma:",
        "fr": "Langue :",
        "de": "Sprache:",
        "it": "Lingua:",
        "ja": "言語:",
        "zh": "语言:",
    },
    "Copiar pestaña": {
        "en": "Copy tab",
        "pt": "Copiar aba",
        "fr": "Copier onglet",
        "de": "Tab kopieren",
        "it": "Copia scheda",
        "ja": "タブをコピー",
        "zh": "复制标签页",
    },
    "Exportar Excel": {
        "en": "Export Excel",
        "pt": "Exportar Excel",
        "fr": "Exporter Excel",
        "de": "Excel exportieren",
        "it": "Esporta Excel",
        "ja": "Excel出力",
        "zh": "导出 Excel",
    },
    "CALCULAR PROYECCION": {
        "en": "CALCULATE PROJECTION",
        "pt": "CALCULAR PROJEÇÃO",
        "fr": "CALCULER PROJECTION",
        "de": "PROGNOSE BERECHNEN",
        "it": "CALCOLA PROIEZIONE",
        "ja": "予測を計算",
        "zh": "计算预测",
    },
    "Presupuestos guardados": {
        "en": "Saved budgets",
        "pt": "Orçamentos salvos",
        "fr": "Budgets enregistrés",
        "de": "Gespeicherte Budgets",
        "it": "Budget salvati",
        "ja": "保存済み予算",
        "zh": "已保存预算",
    },
    "Cargar": {"en": "Load", "pt": "Carregar", "fr": "Charger", "de": "Laden", "it": "Carica", "ja": "読込", "zh": "加载"},
    "Guardar": {"en": "Save", "pt": "Salvar", "fr": "Enreg.", "de": "Speichern", "it": "Salva", "ja": "保存", "zh": "保存"},
    "Eliminar": {"en": "Delete", "pt": "Excluir", "fr": "Suppr.", "de": "Löschen", "it": "Elimina", "ja": "削除", "zh": "删除"},
    "+ Agregar": {"en": "+ Add", "pt": "+ Adicionar", "fr": "+ Ajouter", "de": "+ Hinzufügen", "it": "+ Aggiungi", "ja": "+ 追加", "zh": "+ 添加"},
    "Editar": {"en": "Edit", "pt": "Editar", "fr": "Modifier", "de": "Bearbeiten", "it": "Modifica", "ja": "編集", "zh": "编辑"},
    "1. Operacion Base (Año 1), Impuestos y Credito": {
        "en": "1. Base Operation (Year 1), Taxes & Credit",
        "pt": "1. Operação Base (Ano 1), Impostos & Crédito",
        "fr": "1. Opération de Base (An 1), Impôts & Crédit",
        "de": "1. Basisbetrieb (Jahr 1), Steuern & Kredit",
        "it": "1. Operazione Base (Anno 1), Imposte & Credito",
        "ja": "1. 基本事業（1年目）・税金・信用取引",
        "zh": "1. 基准运营（第1年）、税率与信用",
    },
    "Demanda Mensual (und):": {
        "en": "Monthly Demand (units):",
        "pt": "Demanda Mensal (unid):",
        "fr": "Demande Mensuelle (u):",
        "de": "Monatl. Nachfrage (Stk):",
        "it": "Domanda Mensile (pz):",
        "ja": "月間需要（単位）:",
        "zh": "月需求量（件）:",
    },
    "Margen de rentabilidad (%):": {
        "en": "Profit margin (%):",
        "pt": "Margem de lucro (%):",
        "fr": "Marge bénéficiaire (%) :",
        "de": "Gewinnmarge (%):",
        "it": "Margine di profitto (%):",
        "ja": "利益率 (%):",
        "zh": "利润率 (%):",
    },
    "Tasa de impuestos (%):": {
        "en": "Tax rate (%):",
        "pt": "Alíquota imposto (%):",
        "fr": "Taux d'impôt (%) :",
        "de": "Steuersatz (%):",
        "it": "Aliquota fiscale (%):",
        "ja": "法人税率 (%):",
        "zh": "税率 (%):",
    },
    "Tasa de descuento / WACC (%):": {
        "en": "Discount rate / WACC (%):",
        "pt": "Taxa de desconto / WACC (%):",
        "fr": "Taux d'actualisation / WACC (%) :",
        "de": "Diskontsatz / WACC (%):",
        "it": "Tasso di sconto / WACC (%):",
        "ja": "割引率 / WACC (%):",
        "zh": "折现率 / WACC (%):",
    },
    "% Ventas de contado:": {
        "en": "% Cash sales:",
        "pt": "% Vendas à vista:",
        "fr": "% Ventes au comptant :",
        "de": "% Barverkäufe:",
        "it": "% Vendite in contanti:",
        "ja": "現金売上比率 (%):",
        "zh": "现销比例 (%):",
    },
    "% Compras de contado:": {
        "en": "% Cash purchases:",
        "pt": "% Compras à vista:",
        "fr": "% Achats au comptant :",
        "de": "% Bareinkäufe:",
        "it": "% Acquisti in contanti:",
        "ja": "現金仕入比率 (%):",
        "zh": "现购比例 (%):",
    },
    "Dias laborales al año (360/365):": {
        "en": "Working days per year (360/365):",
        "pt": "Dias úteis por ano (360/365):",
        "fr": "Jours ouvrés par an (360/365) :",
        "de": "Arbeitstage pro Jahr (360/365):",
        "it": "Giorni lavorativi/anno (360/365):",
        "ja": "年間営業日数 (360/365):",
        "zh": "年工作天数 (360/365):",
    },
    "Calculo del precio:": {
        "en": "Price calculation:",
        "pt": "Cálculo do preço:",
        "fr": "Calcul du prix :",
        "de": "Preisberechnung:",
        "it": "Calcolo prezzo:",
        "ja": "価格計算方法:",
        "zh": "定价方式:",
    },
    "Sobre costo (Mark-up)": {
        "en": "On cost (Mark-up)",
        "pt": "Sobre custo (Mark-up)",
        "fr": "Sur coût (Marge)",
        "de": "Auf Kosten (Aufschlag)",
        "it": "Sul costo (Mark-up)",
        "ja": "原価基準（マークアップ）",
        "zh": "按成本加成",
    },
    "Sobre precio": {
        "en": "On price",
        "pt": "Sobre preço",
        "fr": "Sur prix",
        "de": "Auf Preis",
        "it": "Sul prezzo",
        "ja": "売価基準",
        "zh": "按售价毛利",
    },
    "2. Costos Variables Unitarios (Año 1)": {
        "en": "2. Unit Variable Costs (Year 1)",
        "pt": "2. Custos Variáveis Unitários (Ano 1)",
        "fr": "2. Coûts Variables Unitaires (An 1)",
        "de": "2. Variable Stückkosten (Jahr 1)",
        "it": "2. Costi Variabili Unitari (Anno 1)",
        "ja": "2. 単位変動費（1年目）",
        "zh": "2. 单位变动成本（第1年）",
    },
    "3. Costos y Gastos Fijos Anuales (Año 1)": {
        "en": "3. Annual Fixed Costs & Expenses (Year 1)",
        "pt": "3. Custos e Despesas Fixas Anuais (Ano 1)",
        "fr": "3. Coûts & Frais Fixes Annuels (An 1)",
        "de": "3. Jährliche Fixkosten (Jahr 1)",
        "it": "3. Costi e Spese Fisse Annue (Anno 1)",
        "ja": "3. 年間固定費（1年目）",
        "zh": "3. 年度固定成本与费用（第1年）",
    },
    "4. Inversion Inicial y Depreciacion": {
        "en": "4. Initial Investment & Depreciation",
        "pt": "4. Investimento Inicial & Depreciação",
        "fr": "4. Investissement Initial & Amortissement",
        "de": "4. Anfangsinvestition & Abschreibung",
        "it": "4. Investimento Iniziale & Ammortamento",
        "ja": "4. 初期投資と減価償却",
        "zh": "4. 初始投资与折旧",
    },
    "Capital de trabajo inicial ($):": {
        "en": "Initial working capital ($):",
        "pt": "Capital de giro inicial ($):",
        "fr": "Fonds de roulement initial ($) :",
        "de": "Anfängliches Betriebskapital ($):",
        "it": "Capitale circolante iniziale ($):",
        "ja": "初期運転資本 ($):",
        "zh": "初始营运资金 ($):",
    },
    "Inversion Activos Fijos ($):": {
        "en": "Fixed Assets Investment ($):",
        "pt": "Investimento Ativos Fixos ($):",
        "fr": "Investissement Immobilisations ($) :",
        "de": "Anlageinvestition ($):",
        "it": "Investimento Immobilizzazioni ($):",
        "ja": "固定資産投資 ($):",
        "zh": "固定资产投资 ($):",
    },
    "Vida util Activos Fijos (años):": {
        "en": "Fixed Assets useful life (years):",
        "pt": "Vida útil Ativos Fixos (anos):",
        "fr": "Durée de vie actifs (ans) :",
        "de": "Nutzungsdauer Anlagen (Jahre):",
        "it": "Vita utile cespiti (anni):",
        "ja": "固定資産耐用年数（年）:",
        "zh": "固定资产寿命（年）:",
    },
    "Valor residual ($):": {
        "en": "Salvage value ($):",
        "pt": "Valor residual ($):",
        "fr": "Valeur résiduelle ($) :",
        "de": "Restwert ($):",
        "it": "Valore residuo ($):",
        "ja": "残存価額 ($):",
        "zh": "残值 ($):",
    },
    "5. Tasas de Crecimiento Anual (% Años 2 a 5)": {
        "en": "5. Annual Growth Rates (% Years 2 to 5)",
        "pt": "5. Taxas de Crescimento Anual (% Anos 2 a 5)",
        "fr": "5. Taux de Croissance Annuels (% Ans 2 à 5)",
        "de": "5. Jährliche Wachstumsraten (% Jahre 2–5)",
        "it": "5. Tassi di Crescita Annui (% Anni 2–5)",
        "ja": "5. 年間成長率（2〜5年目 %）",
        "zh": "5. 年增长率（第2至第5年 %）",
    },
    "Crecimiento Demanda (%):": {"en": "Demand Growth (%):", "pt": "Crescimento Demanda (%):", "fr": "Croissance Demande (%) :", "de": "Nachfragewachstum (%):", "it": "Crescita Domanda (%):", "ja": "需要成長率 (%):", "zh": "需求增长率 (%):"},
    "Crecimiento Precio Venta (%):": {"en": "Selling Price Growth (%):", "pt": "Crescimento Preço (%):", "fr": "Croissance Prix (%) :", "de": "Preiswachstum (%):", "it": "Crescita Prezzo (%):", "ja": "販売価格上昇率 (%):", "zh": "售价增长率 (%):"},
    "Crecimiento Costo Variable (%):": {"en": "Variable Cost Growth (%):", "pt": "Crescimento Custo Var. (%):", "fr": "Croissance Coût Var. (%) :", "de": "Var. Kostenwachstum (%):", "it": "Crescita Costo Var. (%):", "ja": "変動費上昇率 (%):", "zh": "变动成本增长率 (%):"},
    "Crecimiento Costo Fijo (%):": {"en": "Fixed Cost Growth (%):", "pt": "Crescimento Custo Fixo (%):", "fr": "Croissance Coût Fixe (%) :", "de": "Fixkostenwachstum (%):", "it": "Crescita Costo Fisso (%):", "ja": "固定費上昇率 (%):", "zh": "固定成本增长率 (%):"},
    "6. Monte Carlo · 3 escenarios": {
        "en": "6. Monte Carlo · 3 scenarios",
        "pt": "6. Monte Carlo · 3 cenários",
        "fr": "6. Monte Carlo · 3 scénarios",
        "de": "6. Monte Carlo · 3 Szenarien",
        "it": "6. Monte Carlo · 3 scenari",
        "ja": "6. モンテカルロ · 3シナリオ",
        "zh": "6. 蒙特卡洛 · 3情景",
    },
    "Variable:": {"en": "Variable:", "pt": "Variável:", "fr": "Variable :", "de": "Variable:", "it": "Variabile:", "ja": "変数:", "zh": "变量:"},
    "Iteraciones / escenario:": {"en": "Iterations / scenario:", "pt": "Iterações / cenário:", "fr": "Itérations / scénario :", "de": "Iterationen / Szenario:", "it": "Iterazioni / scenario:", "ja": "反復回数 / シナリオ:", "zh": "迭代次数 / 情景:"},
    "Optimista": {"en": "Optimistic", "pt": "Otimista", "fr": "Optimiste", "de": "Optimistisch", "it": "Ottimista", "ja": "楽観", "zh": "乐观"},
    "Conservador": {"en": "Base / Conservative", "pt": "Conservador", "fr": "Conservateur", "de": "Konservativ", "it": "Conservativo", "ja": "保守的", "zh": "保守"},
    "Pesimista": {"en": "Pessimistic", "pt": "Pessimista", "fr": "Pessimiste", "de": "Pessimistisch", "it": "Pessimista", "ja": "悲観", "zh": "悲观"},
    "Correr Monte Carlo (3 escenarios)": {
        "en": "Run Monte Carlo (3 scenarios)",
        "pt": "Executar Monte Carlo (3 cenários)",
        "fr": "Lancer Monte Carlo (3 scénarios)",
        "de": "Monte Carlo starten (3 Szenarien)",
        "it": "Esegui Monte Carlo (3 scenari)",
        "ja": "モンテカルロ実行（3シナリオ）",
        "zh": "运行蒙特卡洛（3情景）",
    },
    "Media": {"en": "Mean", "pt": "Média", "fr": "Moyenne", "de": "Mittel", "it": "Media", "ja": "平均", "zh": "均值"},
    "Desv.": {"en": "Std.", "pt": "Desv.", "fr": "Écart", "de": "Std.", "it": "Dev.", "ja": "標準偏差", "zh": "标准差"},
    "Probabilidad": {"en": "Probability", "pt": "Probabilidade", "fr": "Probabilité", "de": "Wahrscheinlichkeit", "it": "Probabilità", "ja": "確率", "zh": "概率"},
    "Estado de Resultados": {"en": "Income Statement", "pt": "DRE", "fr": "Compte de Résultat", "de": "GuV", "it": "Conto Economico", "ja": "損益計算書", "zh": "利润表"},
    "Flujo de Caja": {"en": "Cash Flow", "pt": "Fluxo de Caixa", "fr": "Flux de Trésorerie", "de": "Cashflow", "it": "Flusso di Cassa", "ja": "キャッシュフロー", "zh": "现金流量表"},
    "Balance General": {"en": "Balance Sheet", "pt": "Balanço Patrimonial", "fr": "Bilan", "de": "Bilanz", "it": "Stato Patrimoniale", "ja": "貸借対照表", "zh": "资产负债表"},
    "Metas de Ventas": {"en": "Sales Targets", "pt": "Metas de Vendas", "fr": "Objectifs Ventes", "de": "Umsatzziele", "it": "Obiettivi Vendite", "ja": "売上目標", "zh": "销售目标"},
    "Supuestos": {"en": "Assumptions", "pt": "Premissas", "fr": "Hypothèses", "de": "Annahmen", "it": "Ipotesi", "ja": "前提条件", "zh": "假设参数"},
    "Horizontal": {"en": "Horizontal", "pt": "Horizontal", "fr": "Horizontale", "de": "Horizontal", "it": "Orizzontale", "ja": "水平分析", "zh": "水平分析"},
    "Vertical": {"en": "Vertical", "pt": "Vertical", "fr": "Verticale", "de": "Vertikal", "it": "Verticale", "ja": "垂直分析", "zh": "垂直分析"},
    "Ratios": {"en": "Ratios", "pt": "Índices", "fr": "Ratios", "de": "Kennzahlen", "it": "Indici", "ja": "財務指標", "zh": "财务比率"},
    "Valoracion": {"en": "Valuation", "pt": "Valoração", "fr": "Évaluation", "de": "Bewertung", "it": "Valutazione", "ja": "事業価値評価", "zh": "项目估值"},
    "Graficas": {"en": "Charts", "pt": "Gráficos", "fr": "Graphiques", "de": "Diagramme", "it": "Grafici", "ja": "グラフ", "zh": "图表"},
    "Monte Carlo": {"en": "Monte Carlo", "pt": "Monte Carlo", "fr": "Monte Carlo", "de": "Monte Carlo", "it": "Monte Carlo", "ja": "モンテカルロ", "zh": "蒙特卡洛"},
    "PROYECCION DE VENTAS EN DINERO ($)": {
        "en": "SALES PROJECTION IN CURRENCY ($)",
        "pt": "PROJEÇÃO DE VENDAS EM DINHEIRO ($)",
        "fr": "PROJECTION DES VENTES EN DEVISE ($)",
        "de": "UMSATZPROGNOSE IN WÄHRUNG ($)",
        "it": "PROIEZIONE VENDITE IN VALUTA ($)",
        "ja": "売上金額予測 ($)",
        "zh": "销售额预测 ($)",
    },
    "PROYECCION DE VENTAS EN UNIDADES (VOLUMEN)": {
        "en": "SALES PROJECTION IN UNITS (VOLUME)",
        "pt": "PROJEÇÃO DE VENDAS EM UNIDADES (VOLUME)",
        "fr": "PROJECTION DES VENTES EN UNITÉS (VOLUME)",
        "de": "ABSATZPROGNOSE IN STÜCK (VOLUMEN)",
        "it": "PROIEZIONE VENDITE IN UNITÀ (VOLUME)",
        "ja": "販売数量予測（ボリューム）",
        "zh": "销量预测（单位数量）",
    },
    "Concepto": {"en": "Item", "pt": "Conceito", "fr": "Libellé", "de": "Posten", "it": "Voce", "ja": "項目", "zh": "项目"},
    "Media 5": {"en": "5Y Avg", "pt": "Média 5", "fr": "Moy. 5", "de": "5J Schnitt", "it": "Media 5", "ja": "5年平均", "zh": "5年均值"},
    "Periodo": {"en": "Period", "pt": "Período", "fr": "Période", "de": "Periode", "it": "Periodo", "ja": "期間", "zh": "期间"},
    "Seccion": {"en": "Section", "pt": "Seção", "fr": "Section", "de": "Bereich", "it": "Sezione", "ja": "区分", "zh": "分类"},
    "Indicador": {"en": "Metric", "pt": "Indicador", "fr": "Indicateur", "de": "Kennzahl", "it": "Indicatore", "ja": "指標", "zh": "指标"},
    "Valor": {"en": "Value", "pt": "Valor", "fr": "Valeur", "de": "Wert", "it": "Valore", "ja": "値", "zh": "数值"},
    "Nota": {"en": "Note", "pt": "Nota", "fr": "Note", "de": "Hinweis", "it": "Nota", "ja": "備考", "zh": "备注"},
    "Resultados 5 años (Millones $)": {
        "en": "5-Year Results ($ Millions)",
        "pt": "Resultados 5 Anos (Milhões $)",
        "fr": "Résultats 5 Ans (Millions $)",
        "de": "5-Jahres-Ergebnisse (Mio. $)",
        "it": "Risultati 5 Anni (Milioni $)",
        "ja": "5カ年業績（百万 $）",
        "zh": "5年业绩（百万 $）",
    },
    "EBITDA vs Caja Final (Millones $)": {
        "en": "EBITDA vs Ending Cash ($ Millions)",
        "pt": "EBITDA vs Caixa Final (Milhões $)",
        "fr": "EBITDA vs Trésorerie Finale (M $)",
        "de": "EBITDA vs Endbestand Kasse (Mio. $)",
        "it": "EBITDA vs Cassa Finale (Milioni $)",
        "ja": "EBITDA vs 期末現金（百万 $）",
        "zh": "EBITDA vs 期末现金（百万 $）",
    },
    "Balance General (Millones $)": {
        "en": "Balance Sheet ($ Millions)",
        "pt": "Balanço Patrimonial (Milhões $)",
        "fr": "Bilan (Millions $)",
        "de": "Bilanz (Mio. $)",
        "it": "Stato Patrimoniale (Milioni $)",
        "ja": "貸借対照表（百万 $）",
        "zh": "资产负债表（百万 $）",
    },
    "Punto de Equilibrio Año 1 (Millones $)": {
        "en": "Year 1 Break-Even ($ Millions)",
        "pt": "Ponto de Equilíbrio Ano 1 (Milhões $)",
        "fr": "Seuil de Rentabilité An 1 (M $)",
        "de": "Break-even Jahr 1 (Mio. $)",
        "it": "Pareggio Anno 1 (Milioni $)",
        "ja": "1年目損益分岐点（百万 $）",
        "zh": "第1年盈亏平衡点（百万 $）",
    },
    "Proyeccion 5 años actualizada | Balance General cuadrado en los 5 años (Dif. = $0).": {
        "en": "5-Year projection updated | Balance Sheet balanced across all 5 years (Diff = $0).",
        "pt": "Projeção 5 anos atualizada | Balanço fechado nos 5 anos (Dif. = $0).",
        "fr": "Projection 5 ans mise à jour | Bilan équilibré sur les 5 ans (Écart = $0).",
        "de": "5-Jahres-Prognose aktualisiert | Bilanz in allen 5 Jahren ausgeglichen (Diff. = $0).",
        "it": "Proiezione 5 anni aggiornata | Stato patrimoniale quadrato su 5 anni (Diff. = $0).",
        "ja": "5カ年予測を更新しました｜全5年間で貸借一致（差額 = $0）。",
        "zh": "5年预测已更新 | 5年资产负债表全部配平（差额 = $0）。",
    },
}


def tr_pm(lang_name: str, es_text: str) -> str:
    """Traduce cadenas de interfaz exactas preservando espacios laterales."""
    code = UI_LANGUAGES.get(lang_name, "es")
    if code == "es" or not es_text:
        return es_text
    lead = len(es_text) - len(es_text.lstrip(" "))
    trail = len(es_text) - len(es_text.rstrip(" "))
    core = es_text.strip()
    mapped = PHRASES.get(core, {}).get(code)
    if mapped is None:
        return es_text
    return (" " * lead) + mapped + (" " * trail)


def translate_widget_tree(root_widget: tk.Misc, lang_name: str) -> None:
    """Recorre los widgets construidos de PresupuestoMaestro y traduce etiquetas/botones/pestañas."""
    code = UI_LANGUAGES.get(lang_name, "es")
    if code == "es":
        return

    for widget in root_widget.winfo_children():
        if isinstance(widget, (tk.Label, tk.Button, tk.LabelFrame, tk.Radiobutton, tk.Checkbutton)):
            try:
                cur = str(widget.cget("text"))
                new_t = tr_pm(lang_name, cur)
                if new_t != cur:
                    widget.configure(text=new_t)
            except Exception:
                pass
        if widget.winfo_class() == "TNotebook":
            try:
                for tab_id in widget.tabs():
                    cur_tab = str(widget.tab(tab_id, "text"))
                    new_tab = tr_pm(lang_name, cur_tab)
                    if new_tab != cur_tab:
                        widget.tab(tab_id, text=new_tab)
            except Exception:
                pass
        elif widget.winfo_class() == "Treeview":
            try:
                for col in widget["columns"]:
                    cur_h = str(widget.heading(col, "text"))
                    new_h = tr_pm(lang_name, cur_h)
                    if new_h != cur_h:
                        widget.heading(col, text=new_h)
            except Exception:
                pass
        translate_widget_tree(widget, lang_name)
