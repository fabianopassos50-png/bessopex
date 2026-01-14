
"""
BESS OPEX – Board Level Dashboard (Streamlit)
=============================================

Rodar:
    streamlit run dashboard.py

"""

from __future__ import annotations

import copy
import json
import re
from typing import Dict, List, Tuple

import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from model import (
    OpexConfig,
    VendorSystem,
    TaskRecurring,
    TaskEvent,
    SparePartItem,
    WarrantyExtensionItem,
    simulate_vendor,
    compare_vendors,
    build_opex_memory,
    pivot_opex_memory,
    tornado_analysis,
    monte_carlo,
    npv_breakdown,
)
from data import SYSTEMS, CONSUMABLE_LABELS_PT, COST_GROUP_LABELS_PT


px.defaults.template = "plotly_white"


# ---------------------------------------------------------------------------
# UI helpers
# ---------------------------------------------------------------------------

def _safe_key(s: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9_]+", "_", s)
    return s[:80]



def _norm_cons_key(code: str) -> str:
    """Normaliza um código amigável (sem underscores) para a chave interna do modelo."""
    if code is None:
        return ""
    return _safe_key(str(code).strip()).lower()

def _fmt_brl(v: float) -> str:
    try:
        v = float(v)
    except Exception:
        return "R$ —"
    sign = "-" if v < 0 else ""
    v = abs(v)
    s = f"{v:,.0f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{sign}R$ {s}"


def _fmt_num(v: float, digits: int = 0) -> str:
    try:
        v = float(v)
    except Exception:
        return "—"
    s = f"{v:,.{digits}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s


def _apply_plotly_corporate(fig: go.Figure, height: int = 420) -> go.Figure:
    fig.update_layout(
        template="plotly_white",
        height=height,
        margin=dict(l=30, r=30, t=50, b=40),
        legend=dict(
            bgcolor="rgba(255,255,255,0.0)",
            bordercolor="rgba(0,0,0,0.0)",
            font=dict(color="#111"),
        ),
        separators=",.",  # decimal ',' e milhar '.'
        hoverlabel=dict(bgcolor="white", font_size=12, font_family="Arial"),
        paper_bgcolor="white",
        plot_bgcolor="white",
    )
    return fig


def _style_workbook(path: str) -> None:
    """Aplica formatação "board friendly" (freeze, header, formatos numéricos, auto-fit)."""
    wb = load_workbook(path)

    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="top", wrap_text=True)
    right_align = Alignment(horizontal="right", vertical="top")

    fmt_brl = '"R$" #,##0'
    fmt_usd = '"$" #,##0'
    fmt_int = '#,##0'
    fmt_float = '#,##0.00'
    fmt_pct = '0.00%'

    def _autofit(ws, min_w: int = 10, max_w: int = 55):
        for col in range(1, ws.max_column + 1):
            max_len = 0
            for row in range(1, ws.max_row + 1):
                v = ws.cell(row=row, column=col).value
                if v is None:
                    continue
                max_len = max(max_len, len(str(v)))
            ws.column_dimensions[get_column_letter(col)].width = max(min_w, min(max_w, max_len + 2))

    for ws in wb.worksheets:
        # header
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align

        # auto filter
        try:
            ws.auto_filter.ref = ws.dimensions
        except Exception:
            pass

        # number formats
        for col in range(1, ws.max_column + 1):
            h = ws.cell(row=1, column=col).value
            header = str(h) if h is not None else ""
            header_l = header.lower()

            is_brl = ("brl" in header_l) or ("(r$" in header_l) or header_l.endswith("(r$)") or header.strip().startswith("R$")
            is_usd = ("usd" in header_l) or ("(usd" in header_l) or header_l.endswith("(usd)")
            is_pct = ("%" in header) or ("pct" in header_l)
            is_year_money = header_l.startswith("ano ") or header_l.startswith("a - ano") or header_l.startswith("b - ano")
            is_total_money = ("total" in header_l) and ("delta" not in header_l)
            is_delta_money = "delta" in header_l
            is_hh = "hh" in header_l
            is_qty = header_l in ("units", "occurrences", "qty") or header_l.endswith("/ano")

            for row in range(2, ws.max_row + 1):
                c = ws.cell(row=row, column=col)
                v = c.value
                if isinstance(v, (int, float)):
                    if is_pct:
                        c.number_format = fmt_pct
                    elif is_usd:
                        c.number_format = fmt_usd
                    elif is_brl or is_year_money or is_total_money or is_delta_money:
                        c.number_format = fmt_brl
                    elif is_hh:
                        c.number_format = fmt_float
                    elif is_qty:
                        c.number_format = fmt_float
                    else:
                        c.number_format = fmt_int
                    c.alignment = right_align
                else:
                    c.alignment = left_align

        _autofit(ws)

    wb.save(path)


def _deepcopy_system(sys: VendorSystem) -> VendorSystem:
    return VendorSystem(
        vendor=sys.vendor,
        system_name=sys.system_name,
        containers=sys.containers,
        blocks=sys.blocks,
        mvs=sys.mvs,
        power_mw=sys.power_mw,
        energy_mwh_ac_y0=sys.energy_mwh_ac_y0,
        dc_energy_mwh_bol=sys.dc_energy_mwh_bol,
        soh_curve=list(sys.soh_curve) if sys.soh_curve else None,
        rte_curve=list(sys.rte_curve) if sys.rte_curve else None,
        usable_energy_curve_mwh=list(sys.usable_energy_curve_mwh) if sys.usable_energy_curve_mwh else None,
        tasks_recurring=[copy.deepcopy(t) for t in sys.tasks_recurring],
        tasks_events=[copy.deepcopy(e) for e in sys.tasks_events],
        spare_parts=[copy.deepcopy(sp) for sp in sys.spare_parts],
        consumable_price_override_brl=dict(sys.consumable_price_override_brl),
    )


def _tasks_df(tasks: List[TaskRecurring]) -> pd.DataFrame:
    return pd.DataFrame([{
        "Tarefa": t.name,
        "Nível": t.level,
        "Frequência (x/ano)": float(t.frequency_per_year),
        "HH Técnico / unidade": float(t.hours_tech_per_unit),
        "HH Eng. / unidade": float(t.hours_eng_per_unit),
        "Fonte": t.source,
        "Observações": t.notes,
    } for t in tasks])


def _events_df(events: List[TaskEvent]) -> pd.DataFrame:
    return pd.DataFrame([{
        "Evento": e.name,
        "Nível": e.level,
        "Anos": ", ".join(str(y) for y in e.years),
        "HH Técnico / unidade": float(e.hours_tech_per_unit),
        "HH Eng. / unidade": float(e.hours_eng_per_unit),
        "Fonte": e.source,
        "Observações": e.notes,
    } for e in events])


def _spares_df(spares: List[SparePartItem]) -> pd.DataFrame:
    return pd.DataFrame([{
        "Categoria": sp.category,
        "Peça de reposição": sp.name,
        "Nível": sp.level,
        "Instalado / unidade": float(sp.installed_per_unit),
        "Estoque min (qtd)": float(sp.recommended_stock_min),
        "Estoque melhor (qtd)": float(sp.recommended_stock_better),
        "Custo unitário (R$)": float(sp.unit_cost_brl),
        "Falha/ano (fração)": float(sp.failure_rate_per_year),
        "Fonte": sp.source,
        "Observações": sp.notes,
    } for sp in spares])


def _consumables_master_df(default_prices: Dict[str, float], systems: List[VendorSystem]) -> pd.DataFrame:
    """Catálogo master de consumíveis (títulos/labels em português; sem '_' no visual)."""
    keys = sorted(set(default_prices.keys()) | set(CONSUMABLE_LABELS_PT.keys()))
    rows = []
    for k in keys:
        codigo = k.replace("_", " ")
        row = {
            "Código": codigo,
            "Item": CONSUMABLE_LABELS_PT.get(k, k),
            "Preço padrão (R$)": float(default_prices.get(k, 0.0)),
        }
        for s in systems:
            row[f"Preço {s.vendor} (override)"] = s.consumable_price_override_brl.get(k, np.nan)
        rows.append(row)
    return pd.DataFrame(rows)


def _consumables_links_df(sys: VendorSystem) -> pd.DataFrame:
    """Matriz de consumo por tarefa/evento (visual limpo – consumível em PT)."""
    rows = []
    for t in sys.tasks_recurring:
        for c, q in (t.consumables_per_unit or {}).items():
            rows.append({
                "Tipo": "PM",
                "Atividade": t.name,
                "Consumível": CONSUMABLE_LABELS_PT.get(c, c),
                "Quantidade por unidade/ocorrência": float(q),
            })
    for e in sys.tasks_events:
        for c, q in (e.consumables_per_unit or {}).items():
            rows.append({
                "Tipo": "Evento",
                "Atividade": e.name,
                "Consumível": CONSUMABLE_LABELS_PT.get(c, c),
                "Quantidade por unidade/ocorrência": float(q),
            })
    if not rows:
        rows.append({"Tipo": "PM", "Atividade": "", "Consumível": "", "Quantidade por unidade/ocorrência": 0.0})
    return pd.DataFrame(rows)


def _rebuild_consumable_labels(df_master: pd.DataFrame) -> Dict[str, str]:
    labels = dict(CONSUMABLE_LABELS_PT)
    for _, r in df_master.iterrows():
        codigo = str(r.get("Código", "")).strip()
        label = str(r.get("Item", "")).strip()
        k = _norm_cons_key(codigo)
        if k:
            labels[k] = label if label else k
    return labels



def _warranty_template_df(vendors: List[str]) -> pd.DataFrame:
    """
    Template baseado na tabela anexa (Hithium + PCS), com possibilidade de override por fornecedor.
    Valores em USD/ano; o modelo converte via câmbio (sidebar).
    """
    base_rows = [
        # Bateria / Block (Hithium)
        {"Ativo": True, "Item": "Battery Block (Hithium) – Extensão 6-10", "Ano início": 6, "Ano fim": 10, "Preço padrão (USD/ano)": 703_125, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 6º ao 10º ano."},
        {"Ativo": True, "Item": "Battery Block (Hithium) – Extensão 11-15", "Ano início": 11, "Ano fim": 15, "Preço padrão (USD/ano)": 796_875, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 11º ao 15º ano."},
        {"Ativo": True, "Item": "Battery Block (Hithium) – Extensão 16-20", "Ano início": 16, "Ano fim": 20, "Preço padrão (USD/ano)": 862_500, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 16º ao 20º ano."},
        {"Ativo": True, "Item": "Battery Block (Hithium) – Extensão 21-25", "Ano início": 21, "Ano fim": 25, "Preço padrão (USD/ano)": 937_500, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 21º ao 25º ano."},

        # PCS
        {"Ativo": True, "Item": "PCS – Extensão 6-10", "Ano início": 6, "Ano fim": 10, "Preço padrão (USD/ano)": 184_856, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 6º ao 10º ano."},
        {"Ativo": True, "Item": "PCS – Extensão 11-15", "Ano início": 11, "Ano fim": 15, "Preço padrão (USD/ano)": 246_474, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 11º ao 15º ano."},
        {"Ativo": True, "Item": "PCS – Extensão 16-20", "Ano início": 16, "Ano fim": 20, "Preço padrão (USD/ano)": 308_093, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 16º ao 20º ano."},
        {"Ativo": True, "Item": "PCS – Extensão 21-25", "Ano início": 21, "Ano fim": 25, "Preço padrão (USD/ano)": 369_711, "Pagamento": "annual", "Escalator (% a.a.)": 3.0, "Fonte": "Tabela anexa", "Observações": "Extensão cobre 21º ao 25º ano."},
    ]
    df = pd.DataFrame(base_rows)

    # cria colunas de override por fornecedor
    for v in vendors:
        col = f"Preço {v} (USD/ano) (override)"
        if col not in df.columns:
            df[col] = np.nan

    return df


def _parse_warranty_df(df: pd.DataFrame, vendors: List[str]) -> List[WarrantyExtensionItem]:
    items: List[WarrantyExtensionItem] = []
    if df is None or df.empty:
        return items

    for _, r in df.iterrows():
        try:
            active = bool(r.get("Ativo", True))
        except Exception:
            active = True
        if not active:
            continue

        item = str(r.get("Item", "")).strip()
        if not item:
            continue

        try:
            y0 = int(float(r.get("Ano início", 0)))
        except Exception:
            y0 = 0
        try:
            y1 = int(float(r.get("Ano fim", 0)))
        except Exception:
            y1 = 0
        if y0 <= 0 or y1 <= 0 or y1 < y0:
            continue

        try:
            price = float(r.get("Preço padrão (USD/ano)", 0.0))
        except Exception:
            price = 0.0

        pay = str(r.get("Pagamento", "annual")).strip().lower()
        pay = "lumpsum" if pay.startswith("lump") else "annual"

        try:
            esc_pct = float(r.get("Escalator (% a.a.)", 0.0))
        except Exception:
            esc_pct = 0.0
        esc = esc_pct / 100.0

        overrides: Dict[str, float] = {}
        for v in vendors:
            col = f"Preço {v} (USD/ano) (override)"
            if col not in df.columns:
                continue
            try:
                val = float(r.get(col, np.nan))
            except Exception:
                val = np.nan
            if np.isfinite(val) and val > 0:
                overrides[v] = float(val)

        src = str(r.get("Fonte", "")).strip()
        notes = str(r.get("Observações", "")).strip()

        items.append(WarrantyExtensionItem(
            item=item,
            start_year=y0,
            end_year=y1,
            annual_price_usd=price,
            payment_mode=pay,
            escalator_pct=esc,
            enabled=True,
            annual_price_override_usd=overrides,
            source=src or "Assumido",
            notes=notes,
        ))
    return items


# ---------------------------------------------------------------------------
# Page config & CSS
# ---------------------------------------------------------------------------

st.set_page_config(page_title="BESS OPEX – Board Pack", page_icon="📊", layout="wide")

st.markdown("""
<style>
.block-container { padding-top: 1.0rem; padding-bottom: 2rem; }
h1,h2,h3 { font-family: Arial, sans-serif; }
.small { font-size: 0.90rem; color: #4a4a4a; }
.card { border: 1px solid rgba(0,0,0,0.08); border-radius: 14px; padding: 14px 16px; background: white; }
.kpiGrid { display:grid; grid-template-columns: repeat(4, 1fr); gap: 10px; }
.kpiItem { border: 1px solid rgba(0,0,0,0.08); border-radius: 12px; padding: 10px 12px; background: #fff; }
.kpiItem .l { color:#6b7280; font-size: 12px; }
.kpiItem .v { font-size: 18px; font-weight: 800; margin-top: 3px; }
.kpiItem .h { color:#6b7280; font-size: 12px; margin-top: 2px; }
hr { border: none; border-top: 1px solid rgba(0,0,0,0.08); margin: 1rem 0; }
</style>
""", unsafe_allow_html=True)

st.title("BESS OPEX – Comparador (Board Level)")
st.caption("Modelo gerencial para decisão de investimento: OPEX (10 anos), por fornecedor, com drivers e riscos.")


# ---------------------------------------------------------------------------
# Sidebar – seleção e premissas globais
# ---------------------------------------------------------------------------

sys_names = list(SYSTEMS.keys())
default_sel = [n for n in sys_names if ("CATL TenerS – 200MW / 800MWh" in n) or ("Sungrow PowerTitan" in n)]
selected = st.sidebar.multiselect("Sistemas para comparar", options=sys_names, default=default_sel)

if len(selected) == 0:
    st.warning("Selecione pelo menos um sistema.")
    st.stop()

systems_base = [_deepcopy_system(SYSTEMS[n]) for n in selected]

st.sidebar.markdown("---")
st.sidebar.subheader("Premissas financeiras")
horizon = st.sidebar.number_input("Horizonte (anos)", min_value=1, max_value=25, value=10, step=1)
infl = st.sidebar.number_input("Inflação (% a.a.)", min_value=0.0, max_value=30.0, value=5.0, step=0.5) / 100.0
disc = st.sidebar.number_input("Taxa de desconto (% a.a.)", min_value=0.0, max_value=30.0, value=10.0, step=0.5) / 100.0

st.sidebar.subheader("Contrato")
contract_mwh_month = st.sidebar.number_input("Energia contratada (MWh/mês)", min_value=0.0, value=800.0, step=50.0)
cycles_override = st.sidebar.number_input("Ciclos equivalentes/ano (override)", min_value=0.0, value=0.0, step=10.0)
cycles_override_val = None if cycles_override <= 0 else float(cycles_override)

st.sidebar.subheader("Mão de obra (R$/HH)")
tech_rate = st.sidebar.number_input("Técnico (R$/h)", min_value=0.0, value=160.0, step=10.0)
eng_rate = st.sidebar.number_input("Engenheiro (R$/h)", min_value=0.0, value=280.0, step=10.0)

st.sidebar.subheader("Logística (SP → Castilho)")
distance_oneway = st.sidebar.number_input("Distância (ida) km", min_value=0.0, value=620.0, step=10.0)
tolls_oneway = st.sidebar.number_input("Pedágios (ida) R$", min_value=0.0, value=120.0, step=10.0)
cost_per_km = st.sidebar.number_input("Custo total por km (R$/km)", min_value=0.0, value=2.40, step=0.10)
hotel = st.sidebar.number_input("Hotel por visita (R$)", min_value=0.0, value=300.0, step=50.0)
meals = st.sidebar.number_input("Alimentação por visita (R$)", min_value=0.0, value=150.0, step=20.0)
days = st.sidebar.number_input("Dias por visita", min_value=0.5, value=1.0, step=0.5)

st.sidebar.subheader("Corretivas (baseline)")
corr_visits = st.sidebar.number_input("Visitas corretivas/ano", min_value=0.0, value=3.0, step=0.5)
corr_tech_h = st.sidebar.number_input("HH técnico por visita", min_value=0.0, value=12.0, step=1.0)
corr_eng_h = st.sidebar.number_input("HH eng. por visita", min_value=0.0, value=4.0, step=1.0)

# Usuário pediu para tirar "materiais por visita" do baseline.
# Mantemos como opção avançada (desativada por padrão), caso queira voltar.
include_corr_mat = st.sidebar.checkbox("(Opcional) Incluir materiais corretivos (baseline)", value=False)
if include_corr_mat:
    corr_mat = st.sidebar.number_input("Materiais por visita (R$)", min_value=0.0, value=30000.0, step=5000.0)
else:
    corr_mat = 0.0

st.sidebar.subheader("Frete / Envio de peças")
include_ship = st.sidebar.checkbox("Incluir frete", value=True)
ship_pm_n = st.sidebar.number_input("Envios PM por ano (qtd)", min_value=0.0, value=2.0, step=1.0)
ship_pm = st.sidebar.number_input("Custo por envio PM (R$)", min_value=0.0, value=3500.0, step=500.0)
ship_corr_n = st.sidebar.number_input("Envios corretivos por ano (qtd)", min_value=0.0, value=2.0, step=1.0)
ship_corr = st.sidebar.number_input("Custo por envio corretivo (R$)", min_value=0.0, value=5500.0, step=500.0)

st.sidebar.subheader("Overhead e risco")
overhead = st.sidebar.number_input("Overhead sobre mão de obra (%)", min_value=0.0, max_value=50.0, value=10.0, step=1.0) / 100.0
risk = st.sidebar.number_input("Provisão de risco sobre OPEX (%)", min_value=0.0, max_value=50.0, value=5.0, step=1.0) / 100.0

st.sidebar.subheader("Peças de reposição")
include_sp_stock = st.sidebar.checkbox("Incluir compra de estoque (ano 0)", value=True)
stock_level = st.sidebar.selectbox("Nível de estoque", options=["min", "better"], index=0)
include_sp_repl = st.sidebar.checkbox("Incluir reposição esperada", value=True)
sp_fail_mult = st.sidebar.number_input("Multiplicador de falhas", min_value=0.2, value=1.0, step=0.1)

st.sidebar.subheader("Garantia (opcional)")
include_warranty = st.sidebar.checkbox("Incluir extensão de garantia", value=True)
usd_brl_fx = st.sidebar.number_input("Câmbio USD/BRL", min_value=0.0, value=5.0, step=0.05)
warranty_apply_infl = st.sidebar.checkbox("Aplicar inflação do modelo sobre garantia", value=False)


cfg = OpexConfig(
    horizon_years=int(horizon),
    inflation_pct=float(infl),
    discount_rate_pct=float(disc),
    contract_energy_mwh_per_month=float(contract_mwh_month),
    cycles_per_year_override=cycles_override_val,
    tech_rate_brl_per_h=float(tech_rate),
    eng_rate_brl_per_h=float(eng_rate),
    distance_km_one_way=float(distance_oneway),
    tolls_one_way_brl=float(tolls_oneway),
    vehicle_cost_brl_per_km=float(cost_per_km),
    hotel_per_visit_brl=float(hotel),
    meals_per_visit_brl=float(meals),
    days_per_visit=float(days),
    corrective_visits_per_year=float(corr_visits),
    corrective_tech_hours_per_visit=float(corr_tech_h),
    corrective_eng_hours_per_visit=float(corr_eng_h),
    corrective_material_brl_per_visit=float(corr_mat),
    include_shipping=bool(include_ship),
    shipping_pm_shipments_per_year=float(ship_pm_n),
    shipping_pm_brl_per_shipment=float(ship_pm),
    shipping_corr_shipments_per_year=float(ship_corr_n),
    shipping_corr_brl_per_shipment=float(ship_corr),
    overhead_pct_labor=float(overhead),
    risk_pct_opex=float(risk),
    include_spares_stock=bool(include_sp_stock),
    spares_stock_level=str(stock_level),
    include_spares_replacements=bool(include_sp_repl),
    spares_failure_multiplier=float(sp_fail_mult),
    include_warranty_extension=bool(include_warranty),
    usd_brl_fx=float(usd_brl_fx),
    warranty_apply_inflation=bool(warranty_apply_infl),
)


# ---------------------------------------------------------------------------
# Tabs
# ---------------------------------------------------------------------------

tabs = st.tabs([
    "🛠️ Premissas O&M",
    "📌 Visão Executiva",
    "📈 OPEX ano a ano",
    "🧴 Consumíveis",
    "📦 Peças de reposição",
    "📉 Sensibilidade & riscos",
    "🧾 Premissas & fontes",
    "🧮 Memória de cálculo",
    "⬇️ Exportar",
])


# ---------------------------------------------------------------------------
# 1) Premissas O&M – editores (executa antes dos cálculos)
# ---------------------------------------------------------------------------

# Inicializa master de consumíveis (preços e labels)
master_key = "consumables_master"
if master_key not in st.session_state:
    st.session_state[master_key] = _consumables_master_df(cfg.consumable_price_brl, systems_base)

else:
    # Migração automática (versões anteriores usavam 'Chave'/'Nome (PT)')
    _dfm = st.session_state[master_key].copy()
    if "Código" not in _dfm.columns and "Chave" in _dfm.columns:
        _dfm["Código"] = _dfm["Chave"].astype(str).str.replace("_", " ", regex=False)
        if "Nome (PT)" in _dfm.columns and "Item" not in _dfm.columns:
            _dfm = _dfm.rename(columns={"Nome (PT)": "Item"})
        _dfm = _dfm.drop(columns=["Chave"], errors="ignore")
        st.session_state[master_key] = _dfm

# 
# Inicializa template de extensão de garantia (tabela anexa)
warranty_key = "warranty_master"
vendors_now = sorted({s.vendor for s in systems_base})
if warranty_key not in st.session_state:
    st.session_state[warranty_key] = _warranty_template_df(vendors_now)
else:
    # garante colunas de override para fornecedores recém-selecionados
    _dfw = st.session_state[warranty_key].copy()
    for v in vendors_now:
        col = f"Preço {v} (USD/ano) (override)"
        if col not in _dfw.columns:
            _dfw[col] = np.nan
    st.session_state[warranty_key] = _dfw

# Inicializa links de consumíveis por sistema
for sys in systems_base:
    k = f"cons_links_{_safe_key(sys.system_name)}"
    if k not in st.session_state:
        st.session_state[k] = _consumables_links_df(sys)
    else:
        # Migração links (versões anteriores: 'Consumível (chave)' e 'Qtd/unidade/ocorrência')
        _dfl = st.session_state[k].copy()
        if "Consumível" not in _dfl.columns and "Consumível (chave)" in _dfl.columns:
            _dfl = _dfl.rename(columns={"Consumível (chave)": "Consumível"})
            # trocar chave por label PT quando possível
            _dfl["Consumível"] = _dfl["Consumível"].map(lambda x: CONSUMABLE_LABELS_PT.get(str(x), str(x)))
        if "Quantidade por unidade/ocorrência" not in _dfl.columns and "Qtd/unidade/ocorrência" in _dfl.columns:
            _dfl = _dfl.rename(columns={"Qtd/unidade/ocorrência": "Quantidade por unidade/ocorrência"})
        st.session_state[k] = _dfl

# Inicializa tasks/events/spares por sistema
for sys in systems_base:
    k_t = f"tasks_{_safe_key(sys.system_name)}"
    k_e = f"events_{_safe_key(sys.system_name)}"
    k_s = f"spares_{_safe_key(sys.system_name)}"
    if k_t not in st.session_state:
        st.session_state[k_t] = _tasks_df(sys.tasks_recurring)
    if k_e not in st.session_state:
        st.session_state[k_e] = _events_df(sys.tasks_events)
    if k_s not in st.session_state:
        st.session_state[k_s] = _spares_df(sys.spare_parts)

with tabs[0]:
    st.subheader("Premissas de O&M (editáveis)")
    st.caption("Edite aqui e os resultados em todas as abas serão recalculados automaticamente.")

    st.markdown("#### 1) Matriz de manutenção (HH e periodicidades)")
    for sys in systems_base:
        st.markdown(f"### {sys.system_name}")
        c1, c2 = st.columns([1.15, 1.0])

        with c1:
            df_t = st.data_editor(
                st.session_state[f"tasks_{_safe_key(sys.system_name)}"],
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                column_config={
                    "Nível": st.column_config.SelectboxColumn(
                        "Nível",
                        options=["container", "mvs", "block", "site"],
                        required=True,
                        help="Escala da tarefa (define multiplicador por quantidade de ativos).",
                    ),
                },
                key=f"tasks_editor_{_safe_key(sys.system_name)}",
            )
            st.session_state[f"tasks_{_safe_key(sys.system_name)}"] = df_t

        with c2:
            df_e = st.data_editor(
                st.session_state[f"events_{_safe_key(sys.system_name)}"],
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                column_config={
                    "Nível": st.column_config.SelectboxColumn(
                        "Nível",
                        options=["container", "mvs", "block", "site"],
                        required=True,
                        help="Escala do evento (define multiplicador por quantidade de ativos).",
                    ),
                },
                key=f"events_editor_{_safe_key(sys.system_name)}",
            )
            st.session_state[f"events_{_safe_key(sys.system_name)}"] = df_e

        st.markdown("#### 2) Matriz de consumo por tarefa/evento")
        # Opções dinâmicas (melhor UX no editor)
        _tasks_now = st.session_state.get(f"tasks_{_safe_key(sys.system_name)}", pd.DataFrame())
        _events_now = st.session_state.get(f"events_{_safe_key(sys.system_name)}", pd.DataFrame())
        _activity_options = []
        if not _tasks_now.empty and "Tarefa" in _tasks_now.columns:
            _activity_options += [str(x) for x in _tasks_now["Tarefa"].dropna().unique().tolist()]
        if not _events_now.empty and "Evento" in _events_now.columns:
            _activity_options += [str(x) for x in _events_now["Evento"].dropna().unique().tolist()]
        _activity_options = sorted(list(dict.fromkeys(_activity_options)))

        _master_now = st.session_state.get(master_key, pd.DataFrame())
        _consumable_options = []
        if not _master_now.empty and "Item" in _master_now.columns:
            _consumable_options = sorted([str(x) for x in _master_now["Item"].dropna().unique().tolist()])

        df_link = st.data_editor(
            st.session_state[f"cons_links_{_safe_key(sys.system_name)}"],
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            column_config={
                "Tipo": st.column_config.SelectboxColumn(options=["PM", "Evento"], required=True, width="small"),
                "Atividade": st.column_config.SelectboxColumn(options=_activity_options, required=False, width="large"),
                "Consumível": st.column_config.SelectboxColumn(options=_consumable_options, required=False, width="large"),
                "Quantidade por unidade/ocorrência": st.column_config.NumberColumn(min_value=0.0, step=0.05, format="%.4f"),
            },
            key=f"cons_links_editor_{_safe_key(sys.system_name)}",
        )
        st.session_state[f"cons_links_{_safe_key(sys.system_name)}"] = df_link

        st.markdown("#### 3) Peças de reposição (premissas)")
        df_sp = st.data_editor(
            st.session_state[f"spares_{_safe_key(sys.system_name)}"],
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            column_config={
                "Categoria": st.column_config.TextColumn(width="small"),
                "Peça de reposição": st.column_config.TextColumn(width="large"),
                "Nível": st.column_config.SelectboxColumn(options=["container", "mvs", "block", "site"], required=True, width="small"),
                "Instalado / unidade": st.column_config.NumberColumn(min_value=0.0, step=1.0, format="%.0f"),
                "Estoque min (qtd)": st.column_config.NumberColumn(min_value=0.0, step=1.0, format="%.0f"),
                "Estoque melhor (qtd)": st.column_config.NumberColumn(min_value=0.0, step=1.0, format="%.0f"),
                "Custo unitário (R$)": st.column_config.NumberColumn(min_value=0.0, step=1.0, format="R$ %.0f"),
                "Falha/ano (fração)": st.column_config.NumberColumn(min_value=0.0, step=0.001, format="%.4f"),
                "Fonte": st.column_config.TextColumn(width="small"),
                "Observações": st.column_config.TextColumn(width="large"),
            },
            key=f"spares_editor_{_safe_key(sys.system_name)}",
        )
        st.session_state[f"spares_{_safe_key(sys.system_name)}"] = df_sp

        st.markdown("---")

    st.markdown("#### 4) Catálogo e preços de consumíveis (padrão + override por fornecedor)")
    df_master = st.data_editor(
        st.session_state[master_key],
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Código": st.column_config.TextColumn(width="small", help="Código amigável (sem underscores). O modelo normaliza internamente."),
            "Item": st.column_config.TextColumn(width="large"),
            "Preço padrão (R$)": st.column_config.NumberColumn(format="R$ %.0f", step=1.0),
            "Preço CATL (override)": st.column_config.NumberColumn(format="R$ %.0f", step=1.0),
            "Preço Sungrow (override)": st.column_config.NumberColumn(format="R$ %.0f", step=1.0),
        },
        key="consumables_master_editor",
    )
    st.session_state[master_key] = df_master

    st.markdown("#### 5) Extensão de garantia (opcional) – tabela (USD)")
    st.caption("Valores em USD/ano (com opção de **override por fornecedor**). Use o checkbox no sidebar para incluir/excluir a extensão de garantia no OPEX. "
               "O modelo converte para R$ via câmbio e distribui ano a ano conforme o modo de pagamento.")

    vendors_now = sorted({s.vendor for s in systems_base})
    col_cfg_w = {
        "Ativo": st.column_config.CheckboxColumn(width="small"),
        "Item": st.column_config.TextColumn(width="large"),
        "Ano início": st.column_config.NumberColumn(width="small", step=1),
        "Ano fim": st.column_config.NumberColumn(width="small", step=1),
        "Preço padrão (USD/ano)": st.column_config.NumberColumn(format="USD %.0f", step=1.0),
        "Pagamento": st.column_config.SelectboxColumn(options=["annual", "lumpsum"], width="small"),
        "Escalator (% a.a.)": st.column_config.NumberColumn(format="%.2f", step=0.5),
        "Fonte": st.column_config.TextColumn(width="small"),
        "Observações": st.column_config.TextColumn(width="large"),
    }
    for v in vendors_now:
        col = f"Preço {v} (USD/ano) (override)"
        col_cfg_w[col] = st.column_config.NumberColumn(format="USD %.0f", step=1.0)

    df_warranty = st.data_editor(
        st.session_state[warranty_key],
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config=col_cfg_w,
        key="warranty_master_editor",
    )
    st.session_state[warranty_key] = df_warranty

    st.info("Se você desmarcar **Incluir extensão de garantia** no sidebar, esses custos são automaticamente removidos do OPEX.")

    st.info("Dica: sempre que possível, troque custos *assumidos* por valores de cotação (ex.: coolant, filtros, detectores, módulos).")


# ---------------------------------------------------------------------------
# 2) Reconstrução dos sistemas com premissas editadas (tasks, consumíveis, spares)
# ---------------------------------------------------------------------------

df_master = st.session_state[master_key].copy()
df_warranty = st.session_state.get(warranty_key, pd.DataFrame()).copy()
cfg.warranty_items = _parse_warranty_df(df_warranty, sorted({s.vendor for s in systems_base}))
labels_pt = _rebuild_consumable_labels(df_master)
# Mapa label (PT) -> chave interna
label_to_key = {}
for _, r in df_master.iterrows():
    codigo = str(r.get("Código", "")).strip()
    item = str(r.get("Item", "")).strip()
    k_int = _norm_cons_key(codigo)
    if item and k_int and item not in label_to_key:
        label_to_key[item] = k_int
# fallback: usar dicionário base
for k0, v0 in labels_pt.items():
    if v0 and v0 not in label_to_key:
        label_to_key[v0] = k0

# atualiza preços padrão
new_prices = {}
for _, r in df_master.iterrows():
    codigo = str(r.get("Código", "")).strip()
    k = _norm_cons_key(codigo)
    if not k:
        continue
    try:
        new_prices[k] = float(r.get("Preço padrão (R$)", 0.0))
    except Exception:
        new_prices[k] = 0.0
cfg.consumable_price_brl = new_prices

systems_runtime: List[VendorSystem] = []
for sys in systems_base:
    sys_rt = _deepcopy_system(sys)

    # overrides por fornecedor a partir do master
    override_col = f"Preço {sys_rt.vendor} (override)"
    override = {}
    if override_col in df_master.columns:
        for _, r in df_master.iterrows():
            codigo = str(r.get("Código","")).strip()
            k = _norm_cons_key(codigo)
            if not k:
                continue
            v = r.get(override_col, np.nan)
            if pd.notna(v):
                try:
                    override[k] = float(v)
                except Exception:
                    pass
    sys_rt.consumable_price_override_brl = override

    # mapping de consumíveis por atividade
    df_link = st.session_state[f"cons_links_{_safe_key(sys.system_name)}"].copy()
    df_link["Tipo"] = df_link["Tipo"].astype(str)
    df_link["Atividade"] = df_link["Atividade"].astype(str)
    df_link["Consumível"] = df_link["Consumível"].astype(str)

    cons_map_pm: Dict[str, Dict[str, float]] = {}
    cons_map_ev: Dict[str, Dict[str, float]] = {}
    for _, r in df_link.iterrows():
        tipo = str(r.get("Tipo","")).strip()
        act = str(r.get("Atividade","")).strip()
        cons_label = str(r.get("Consumível","")).strip()
        if not act or not cons_label:
            continue
        cons = label_to_key.get(cons_label, _norm_cons_key(cons_label))
        try:
            qty = float(r.get("Quantidade por unidade/ocorrência", 0.0))
        except Exception:
            qty = 0.0
        if tipo.lower().startswith("pm"):
            cons_map_pm.setdefault(act, {})[cons] = qty
        else:
            cons_map_ev.setdefault(act, {})[cons] = qty

    # tasks recorrentes
    df_t = st.session_state[f"tasks_{_safe_key(sys.system_name)}"].copy()
    new_tasks: List[TaskRecurring] = []
    for _, r in df_t.iterrows():
        name = str(r.get("Tarefa","")).strip()
        if not name:
            continue
        try:
            freq = float(r.get("Frequência (x/ano)", 0.0))
        except Exception:
            freq = 0.0
        try:
            hh_t = float(r.get("HH Técnico / unidade", 0.0))
        except Exception:
            hh_t = 0.0
        try:
            hh_e = float(r.get("HH Eng. / unidade", 0.0))
        except Exception:
            hh_e = 0.0
        level = str(r.get("Nível","container")).strip() or "container"
        src = str(r.get("Fonte","Assumido"))
        notes = str(r.get("Observações",""))
        cons = cons_map_pm.get(name, {})
        new_tasks.append(TaskRecurring(
            name=name,
            level=level,
            frequency_per_year=freq,
            hours_tech_per_unit=hh_t,
            hours_eng_per_unit=hh_e,
            consumables_per_unit=cons,
            source=src,
            notes=notes,
        ))
    sys_rt.tasks_recurring = new_tasks

    # eventos
    df_e = st.session_state[f"events_{_safe_key(sys.system_name)}"].copy()
    new_events: List[TaskEvent] = []
    for _, r in df_e.iterrows():
        name = str(r.get("Evento","")).strip()
        if not name:
            continue
        years_str = str(r.get("Anos","")).strip()
        years = []
        if years_str:
            try:
                years = [int(x.strip()) for x in years_str.split(",") if x.strip()]
            except Exception:
                years = []
        try:
            hh_t = float(r.get("HH Técnico / unidade", 0.0))
        except Exception:
            hh_t = 0.0
        try:
            hh_e = float(r.get("HH Eng. / unidade", 0.0))
        except Exception:
            hh_e = 0.0
        level = str(r.get("Nível","container")).strip() or "container"
        src = str(r.get("Fonte","Assumido"))
        notes = str(r.get("Observações",""))
        cons = cons_map_ev.get(name, {})
        new_events.append(TaskEvent(
            name=name,
            level=level,
            years=years,
            hours_tech_per_unit=hh_t,
            hours_eng_per_unit=hh_e,
            consumables_per_unit=cons,
            source=src,
            notes=notes,
        ))
    sys_rt.tasks_events = new_events

    # spares
    df_s = st.session_state[f"spares_{_safe_key(sys.system_name)}"].copy()
    new_spares: List[SparePartItem] = []
    for _, r in df_s.iterrows():
        name = str(r.get("Peça de reposição","")).strip()
        if not name:
            continue
        try:
            new_spares.append(SparePartItem(
                category=str(r.get("Categoria","")).strip(),
                name=name,
                level=str(r.get("Nível","container")).strip() or "container",
                installed_per_unit=float(r.get("Instalado / unidade", 0.0)),
                recommended_stock_min=float(r.get("Estoque min (qtd)", 0.0)),
                recommended_stock_better=float(r.get("Estoque melhor (qtd)", 0.0)),
                unit_cost_brl=float(r.get("Custo unitário (R$)", 0.0)),
                failure_rate_per_year=float(r.get("Falha/ano (fração)", 0.0)),
                source=str(r.get("Fonte","Assumido")),
                notes=str(r.get("Observações","")),
            ))
        except Exception:
            continue
    sys_rt.spare_parts = new_spares

    systems_runtime.append(sys_rt)


# ---------------------------------------------------------------------------
# 3) Rodar simulação (base) e preparar datasets
# ---------------------------------------------------------------------------

kpi_df_raw = compare_vendors(systems_runtime, cfg)
kpi_df = kpi_df_raw[0] if isinstance(kpi_df_raw, tuple) else kpi_df_raw
yearly_dfs = {s.system_name: simulate_vendor(s, cfg) for s in systems_runtime}

# memória de cálculo (linha a linha)
memory_dfs = {s.system_name: build_opex_memory(s, cfg) for s in systems_runtime}
pivot_dfs = {s.system_name: pivot_opex_memory(memory_dfs[s.system_name]) for s in systems_runtime}


# dataset combinado
df_all = []
for s in systems_runtime:
    d = yearly_dfs[s.system_name].copy()
    d["Sistema"] = s.system_name
    d["Fornecedor"] = s.vendor
    df_all.append(d)
df_all = pd.concat(df_all, ignore_index=True)


# ---------------------------------------------------------------------------
# Tab – Executive
# ---------------------------------------------------------------------------

with tabs[1]:
    st.subheader("Resumo executivo")

    # KPI tiles em grid
    # (mostra 1 linha por sistema, mas com cards)
    for _, r in kpi_df.iterrows():
        st.markdown(f"### {r['Sistema']}")
        st.markdown('<div class="kpiGrid">', unsafe_allow_html=True)
        st.markdown(f'<div class="kpiItem"><div class="l">NPV OPEX (10 anos)</div><div class="v">{_fmt_brl(r["NPV_OPEX_BRL"])}</div><div class="h">Base de decisão</div></div>', unsafe_allow_html=True)
        st.markdown(f'<div class="kpiItem"><div class="l">OPEX total (nominal)</div><div class="v">{_fmt_brl(r["OPEX_Total_10Y_BRL"])}</div><div class="h">Inclui inflação</div></div>', unsafe_allow_html=True)
        st.markdown(f'<div class="kpiItem"><div class="l">OPEX / MWh (NPV)</div><div class="v">{_fmt_brl(r["OPEX_NPV_por_MWh_BRL"])}</div><div class="h">Energia contratada</div></div>', unsafe_allow_html=True)
        st.markdown(f'<div class="kpiItem"><div class="l">Visitas (PM + corr.)</div><div class="v">{_fmt_num(r["Visitas_totais"],0)}</div><div class="h">10 anos</div></div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown("---")

    # gráfico NPV
    fig = px.bar(kpi_df, x="Sistema", y="NPV_OPEX_BRL", color="Fornecedor", title="NPV de OPEX (10 anos)")
    fig.update_yaxes(tickprefix="R$ ", tickformat=",.0f")
    fig.update_traces(hovertemplate="R$ %{y:,.0f}<extra></extra>")
    fig = _apply_plotly_corporate(fig, height=460)
    st.plotly_chart(fig, use_container_width=True)

    # delta e waterfall (se 2 sistemas)
    if len(systems_runtime) == 2:
        s0, s1 = systems_runtime[0], systems_runtime[1]
        npv0 = float(kpi_df[kpi_df["Sistema"] == s0.system_name]["NPV_OPEX_BRL"].iloc[0])
        npv1 = float(kpi_df[kpi_df["Sistema"] == s1.system_name]["NPV_OPEX_BRL"].iloc[0])
        delta = npv1 - npv0

        st.markdown('<div class="card">', unsafe_allow_html=True)
        cheaper = s0.system_name if npv0 <= npv1 else s1.system_name
        st.markdown(f"**Recomendação financeira (base):** menor NPV de OPEX = **{cheaper}**.")
        st.markdown(f"**Delta (NPV) {s1.system_name} − {s0.system_name}:** **{_fmt_brl(delta)}**.")
        st.markdown('</div>', unsafe_allow_html=True)

        br0 = npv_breakdown(yearly_dfs[s0.system_name], cfg)
        br1 = npv_breakdown(yearly_dfs[s1.system_name], cfg)
        cats = list(COST_GROUP_LABELS_PT.keys())
        delta_cat = {c: br1.get(c, 0.0) - br0.get(c, 0.0) for c in cats}

        wf_x = ["Base"] + [COST_GROUP_LABELS_PT[c] for c in cats] + ["Total"]
        wf_y = [0.0] + [delta_cat[c] for c in cats] + [sum(delta_cat.values())]
        measure = ["absolute"] + ["relative"] * len(cats) + ["total"]

        fig2 = go.Figure(go.Waterfall(
            orientation="v",
            measure=measure,
            x=wf_x,
            y=wf_y,
            connector={"line": {"color": "rgba(0,0,0,0.2)"}},
            hovertemplate="R$ %{y:,.0f}<extra></extra>",
        ))
        fig2.update_yaxes(tickprefix="R$ ", tickformat=",.0f")
        fig2.update_layout(title="Decomposição do delta de NPV – drivers executivos", xaxis_title="")
        fig2 = _apply_plotly_corporate(fig2, height=520)
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown('<div class="small">Sugestão: use esta aba para definir a narrativa do “porquê” do delta, e a aba de riscos para travar cláusulas contratuais que evitem variação de OPEX.</div>', unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Tab – Yearly costs
# ---------------------------------------------------------------------------

with tabs[2]:
    st.subheader("OPEX por ano (nominal)")

    fig = px.line(
        df_all[df_all["Year"] > 0],
        x="Year",
        y="OPEX_Total_Nominal_BRL",
        color="Sistema",
        markers=True,
        title="OPEX total por ano (nominal)",
        labels={"Year": "Ano", "OPEX_Total_Nominal_BRL": "OPEX total (R$)"},
    )
    fig.update_yaxes(tickprefix="R$ ", tickformat=",.0f")
    fig.update_traces(hovertemplate="Ano %{x}: R$ %{y:,.0f}<extra></extra>")
    fig = _apply_plotly_corporate(fig, height=460)
    st.plotly_chart(fig, use_container_width=True)

    # custo por categoria
    cats = list(COST_GROUP_LABELS_PT.keys())
    df_stack = df_all[df_all["Year"] > 0][["Sistema", "Year"] + cats].copy()
    df_melt = df_stack.melt(id_vars=["Sistema", "Year"], value_vars=cats, var_name="Categoria", value_name="Custo_BRL")
    df_melt["Categoria"] = df_melt["Categoria"].map(COST_GROUP_LABELS_PT)

    fig2 = px.bar(
        df_melt,
        x="Year",
        y="Custo_BRL",
        color="Categoria",
        facet_col="Sistema",
        barmode="stack",
        title="Composição do OPEX por tipo de custo (nominal)",
    )
    fig2.update_yaxes(tickprefix="R$ ", tickformat=",.0f", matches=None)
    fig2.update_traces(hovertemplate="R$ %{y:,.0f}<extra></extra>")
    fig2 = _apply_plotly_corporate(fig2, height=560)
    st.plotly_chart(fig2, use_container_width=True)

    st.markdown("#### Tabela executiva – custos por ano")
    show_cols = ["Year", "OPEX_Total_Nominal_BRL"] + cats
    df_tbl = df_all[df_all["Year"] > 0][["Sistema"] + show_cols].copy()
    df_tbl = df_tbl.rename(columns={"OPEX_Total_Nominal_BRL": "OPEX total (R$)", **COST_GROUP_LABELS_PT})
    for c in df_tbl.columns:
        if c in ["Sistema", "Year"]:
            continue
        df_tbl[c] = df_tbl[c].map(_fmt_brl)
    st.dataframe(df_tbl, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------------
# Tab – Consumables view
# ---------------------------------------------------------------------------

with tabs[3]:
    st.subheader("Consumíveis – visão gerencial")
    st.caption("Aqui você enxerga o consumo/custo por ano, com preços diferenciados por fornecedor quando necessário.")

    # Custo de consumíveis por ano (nominal)
    rows = []
    for s in systems_runtime:
        dfy = yearly_dfs[s.system_name].copy()
        cons_cols = [c for c in dfy.columns if c.startswith("ConsCost_") and c.endswith("_BRL")]
        if not cons_cols:
            continue
        dfc = dfy[dfy["Year"] > 0][["Year"] + cons_cols].copy()
        dfc["Sistema"] = s.system_name
        dfm = dfc.melt(id_vars=["Sistema", "Year"], value_vars=cons_cols, var_name="Consumível", value_name="Custo_BRL")
        dfm["Consumível"] = dfm["Consumível"].str.replace("ConsCost_", "", regex=False).str.replace("_BRL", "", regex=False)
        dfm["Consumível"] = dfm["Consumível"].map(lambda k: labels_pt.get(k, k))
        rows.append(dfm)

    if rows:
        dfm_all = pd.concat(rows, ignore_index=True)
        fig = px.bar(
            dfm_all,
            x="Year",
            y="Custo_BRL",
            color="Consumível",
            facet_col="Sistema",
            barmode="stack",
            title="Custo de consumíveis por ano (nominal)",
        )
        fig.update_yaxes(tickprefix="R$ ", tickformat=",.0f", matches=None)
        fig.update_traces(hovertemplate="R$ %{y:,.0f}<extra></extra>")
        fig = _apply_plotly_corporate(fig, height=560)
        st.plotly_chart(fig, use_container_width=True)

        # tabela pivô
        piv = dfm_all.pivot_table(index=["Sistema", "Year"], columns="Consumível", values="Custo_BRL", aggfunc="sum").fillna(0.0)
        piv = piv.reset_index()
        for c in piv.columns:
            if c in ["Sistema", "Year"]:
                continue
            piv[c] = piv[c].map(_fmt_brl)
        st.markdown("#### Tabela – consumíveis por ano")
        st.dataframe(piv, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum consumível vinculado às atividades. Volte em **Premissas O&M** e inclua consumíveis na matriz por tarefa/evento.")


# ---------------------------------------------------------------------------
# Tab – Spare parts view
# ---------------------------------------------------------------------------

with tabs[4]:
    st.subheader("Peças de reposição – visão gerencial")
    st.caption("Compara impacto de estoque inicial (ano 0) e reposição esperada ao longo do contrato.")

    for s in systems_runtime:
        dfy = yearly_dfs[s.system_name]
        df_sp = dfy[["Year", "Spares_Stock_BRL", "Spares_Replacements_BRL"]].copy()
        df_sp = df_sp.rename(columns={
            "Spares_Stock_BRL": "Estoque inicial (R$)",
            "Spares_Replacements_BRL": "Reposição esperada (R$)",
        })
        df_sp["Sistema"] = s.system_name

        fig = px.bar(
            df_sp,
            x="Year",
            y=["Estoque inicial (R$)", "Reposição esperada (R$)"],
            barmode="stack",
            title=f"Peças de reposição – {s.system_name}",
        )
        fig.update_yaxes(tickprefix="R$ ", tickformat=",.0f")
        fig.update_traces(hovertemplate="R$ %{y:,.0f}<extra></extra>")
        fig = _apply_plotly_corporate(fig, height=360)
        st.plotly_chart(fig, use_container_width=True)

        # tabela de spares (premissas)
        df_prem = st.session_state[f"spares_{_safe_key(s.system_name)}"].copy()
        df_prem["Custo unitário (R$)"] = df_prem["Custo unitário (R$)"].map(_fmt_brl)
        st.markdown("**Premissas de spares (editáveis em Premissas O&M)**")
        st.dataframe(df_prem, use_container_width=True, hide_index=True)

        st.markdown("---")


# ---------------------------------------------------------------------------
# Tab – Sensitivity & risk
# ---------------------------------------------------------------------------

with tabs[5]:
    st.subheader("Sensibilidade e robustez (board)")

    st.markdown("#### Tornado – o que mais move o NPV?")
    tor = tornado_analysis(systems_runtime, cfg, pct_change=0.20)

    if not tor.empty:
        for sys_name in tor["Sistema"].unique():
            df_t = tor[tor["Sistema"] == sys_name].copy().head(10)
            fig = go.Figure()
            fig.add_trace(go.Bar(
                y=df_t["Factor"],
                x=df_t["Down"],
                name="-20%",
                orientation="h",
                hovertemplate="Δ NPV: R$ %{x:,.0f}<extra></extra>",
            ))
            fig.add_trace(go.Bar(
                y=df_t["Factor"],
                x=df_t["Up"],
                name="+20%",
                orientation="h",
                hovertemplate="Δ NPV: R$ %{x:,.0f}<extra></extra>",
            ))
            fig.update_layout(barmode="relative", title=f"Tornado (top 10) – {sys_name}", xaxis_title="Δ NPV (R$)", yaxis_title="")
            fig.update_xaxes(tickprefix="R$ ", tickformat=",.0f")
            fig = _apply_plotly_corporate(fig, height=420)
            st.plotly_chart(fig, use_container_width=True)
    else:
        st.info("Sem dados para tornado.")

    st.markdown("---")
    st.markdown("#### Monte Carlo (incerteza)")
    nmc = st.slider("Iterações", min_value=200, max_value=3000, value=1000, step=100)
    df_mc = monte_carlo(systems_runtime, cfg, n=int(nmc), seed=42)

    fig = px.histogram(df_mc, x="NPV_OPEX_BRL", color="Sistema", nbins=40, opacity=0.65, title="Distribuição do NPV (Monte Carlo)")
    fig.update_xaxes(tickprefix="R$ ", tickformat=",.0f")
    fig.update_traces(hovertemplate="R$ %{x:,.0f}<extra></extra>")
    fig = _apply_plotly_corporate(fig, height=420)
    st.plotly_chart(fig, use_container_width=True)

    if len(systems_runtime) == 2:
        sA, sB = systems_runtime[0].system_name, systems_runtime[1].system_name
        piv = df_mc.pivot_table(index="iter", columns="Sistema", values="NPV_OPEX_BRL").dropna()
        piv["Delta_BRL"] = piv[sB] - piv[sA]
        prob_A_better = float((piv["Delta_BRL"] > 0).mean())
        st.markdown(f"**Probabilidade de {sA} ser mais barato (NPV) que {sB}:** **{_fmt_num(prob_A_better*100,1)}%**")

        fig2 = px.histogram(piv, x="Delta_BRL", nbins=40, title=f"Delta (NPV) – {sB} − {sA}")
        fig2.update_xaxes(tickprefix="R$ ", tickformat=",.0f")
        fig2 = _apply_plotly_corporate(fig2, height=360)
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown("---")
    st.markdown("#### Riscos – estrutura recomendada")
    risks = pd.DataFrame([
        {"Risco": "Escopo de O&M indefinido em contrato", "Impacto": "Alto", "Prob.": "Média", "Mitigação": "Matriz de PM assinada + SLA + preços de consumíveis/spares travados."},
        {"Risco": "BOM incompleta (spares errados)", "Impacto": "Médio/Alto", "Prob.": "Média", "Mitigação": "BOM com PN + lista oficial de spares + revisão anual de estoque."},
        {"Risco": "Mudança de perfil operacional (ciclos/ano)", "Impacto": "Alto", "Prob.": "Média", "Mitigação": "Envelope operacional contratual + ajuste de OPEX por throughput + monitoramento."},
        {"Risco": "Logística maior que o previsto", "Impacto": "Médio", "Prob.": "Média", "Mitigação": "Prestador local + custo por km + estoque local + planejamento de janelas."},
    ])
    st.dataframe(risks, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------------
# Tab – Data & sources
# ---------------------------------------------------------------------------

with tabs[6]:
    st.subheader("Premissas e rastreabilidade (para governança)")

    st.markdown("### Base instalada por sistema")
    base = []
    for s in systems_runtime:
        base.append({
            "Sistema": s.system_name,
            "Fornecedor": s.vendor,
            "Contêineres": s.containers,
            "MVS/Skids": s.mvs,
            "Blocos": s.blocks,
            "Potência (MW)": s.power_mw,
            "Energia AC ano 0 (MWh)": s.energy_mwh_ac_y0,
        })
    st.dataframe(pd.DataFrame(base), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.markdown("### Curvas (quando disponíveis)")
    for s in systems_runtime:
        st.markdown(f"**{s.system_name}**")
        cols = st.columns(3)
        if s.usable_energy_curve_mwh:
            dfp = pd.DataFrame({"Ano": list(range(len(s.usable_energy_curve_mwh))), "Energia útil (MWh)": s.usable_energy_curve_mwh})
            fig = px.line(dfp, x="Ano", y="Energia útil (MWh)", markers=True, title="Energia útil por ano")
            fig = _apply_plotly_corporate(fig, height=320)
            cols[0].plotly_chart(fig, use_container_width=True)
        else:
            cols[0].info("Energia útil por ano: não informada.")
        if s.rte_curve:
            dfr = pd.DataFrame({"Ano": list(range(len(s.rte_curve))), "RTE (%)": s.rte_curve})
            fig = px.line(dfr, x="Ano", y="RTE (%)", markers=True, title="RTE (%) por ano")
            fig = _apply_plotly_corporate(fig, height=320)
            cols[1].plotly_chart(fig, use_container_width=True)
        else:
            cols[1].info("RTE: não informada.")
        if s.soh_curve:
            dfs = pd.DataFrame({"Ano": list(range(len(s.soh_curve))), "SOH (%)": s.soh_curve})
            fig = px.line(dfs, x="Ano", y="SOH (%)", markers=True, title="SOH (%) por ano")
            fig = _apply_plotly_corporate(fig, height=320)
            cols[2].plotly_chart(fig, use_container_width=True)
        else:
            cols[2].info("SOH: não informada.")

    st.markdown("---")
    st.markdown("### Checklist do que pedir ao fornecedor (para travar OPEX)")
    checklist = [
        "Matriz oficial de manutenção preventiva: tarefas, periodicidade, HH por função e janela de parada.",
        "BOM por contêiner e por MVS com PN e fabricante (FSS, HVAC/TMS, BMS, PCS, RMU).",
        "Lista oficial de spare parts recomendados (min e recomendado) + custos unitários + lead time.",
        "Plano oficial de consumíveis: coolant (tipo e volume), filtros, agentes de supressão, EPIs.",
        "SLA de atendimento (tempo de resposta remoto e tempo de mobilização) + penalidades.",
        "Envelope operacional (ciclos/ano, DOD, temperatura) e impacto na garantia.",
        "Estratégia VMI/OEM para módulos e peças de alto custo.",
    ]
    st.markdown("\n".join([f"- {x}" for x in checklist]))


# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Tab – Memória de cálculo
# ---------------------------------------------------------------------------

with tabs[7]:
    st.subheader("Memória de cálculo (linha a linha)")
    st.caption("Aqui você vê a **memória completa**: cada linha de custo, por ano, com base, inflação, desconto e valores finais. "
               "Use esta aba para auditoria e para construir anexos contratuais/board pack.")

    for s in systems_runtime:
        st.markdown(f"### {s.system_name}")
        mem = memory_dfs.get(s.system_name, pd.DataFrame())
        piv = pivot_dfs.get(s.system_name, pd.DataFrame())

        if mem.empty:
            st.info("Sem memória (não há linhas).")
            continue

        st.markdown("#### Custos por linha – ano a ano (pivot)")
        st.dataframe(piv, use_container_width=True, hide_index=True)

        st.markdown("#### Memória detalhada (formato longo)")
        st.dataframe(mem, use_container_width=True, hide_index=True)

        # Reconciliação: memória vs. dataframe anual do modelo
        st.markdown("#### Reconciliação (memória x modelo anual)")
        dfy = yearly_dfs[s.system_name].copy()
        cats = list(COST_GROUP_LABELS_PT.keys())
        mem_agg = mem.groupby(["Year", "Group"], as_index=False)["Nominal_BRL"].sum()
        mem_p = mem_agg.pivot_table(index="Year", columns="Group", values="Nominal_BRL", aggfunc="sum").fillna(0.0).reset_index()
        # alinhar colunas
        for c in cats:
            if c not in mem_p.columns:
                mem_p[c] = 0.0
        mem_p = mem_p[["Year"] + cats]
        dfy2 = dfy[["Year"] + cats].copy()
        # diferença
        df_diff = dfy2.copy()
        for c in cats:
            df_diff[c] = dfy2[c].astype(float) - mem_p[c].astype(float)
        df_diff["Max_abs_diff"] = df_diff[cats].abs().max(axis=1)
        st.dataframe(df_diff, use_container_width=True, hide_index=True)

    # ---------------------------------------------------------------------
    # Comparativo (drivers) – por que um fica mais barato?
    # ---------------------------------------------------------------------
    if len(systems_runtime) == 2:
        st.markdown("---")
        sA, sB = systems_runtime[0].system_name, systems_runtime[1].system_name
        st.subheader("O que explica a diferença (drivers) – comparação direta")
        st.caption(f"Rankeia as linhas que mais explicam o delta de OPEX entre os 2 sistemas. **A = {sA}** | **B = {sB}**")
        pivA = pivot_dfs.get(sA, pd.DataFrame()).copy()
        pivB = pivot_dfs.get(sB, pd.DataFrame()).copy()

        if (not pivA.empty) and (not pivB.empty):
            def _prep(p: pd.DataFrame, prefix: str) -> pd.DataFrame:
                out = p.copy()
                # rótulos mais legíveis
                out["Group"] = out["Group"].map(lambda x: COST_GROUP_LABELS_PT.get(str(x), str(x)))
                year_cols = [c for c in out.columns if isinstance(c, (int, np.integer))]
                ren = {c: f"Ano {int(c)}" for c in year_cols}
                out = out.rename(columns=ren)
                if "Total" in out.columns:
                    out = out.rename(columns={"Total": "Total"})
                keep = ["Group", "LineType", "LineItem"] + [f"Ano {int(c)}" for c in sorted(year_cols)] + ["Total"]
                keep = [c for c in keep if c in out.columns]
                out = out[keep]
                # prefixa colunas
                out = out.rename(columns={c: f"{prefix} - {c}" for c in out.columns if c not in ["Group", "LineType", "LineItem"]})
                return out

            a = _prep(pivA, "A")
            b = _prep(pivB, "B")
            df_cmp = a.merge(b, on=["Group", "LineType", "LineItem"], how="outer").fillna(0.0)
            df_cmp["Delta (B-A)"] = df_cmp.get("B - Total", 0.0) - df_cmp.get("A - Total", 0.0)
            df_cmp["Delta_abs"] = df_cmp["Delta (B-A)"].abs()

            top = df_cmp.sort_values("Delta_abs", ascending=False).head(20)
            show = top[["Group", "LineType", "LineItem", "A - Total", "B - Total", "Delta (B-A)"]].copy()
            for c in ["A - Total", "B - Total", "Delta (B-A)"]:
                show[c] = show[c].map(_fmt_brl)
            st.markdown("#### Top 20 linhas que explicam o delta (Total nominal)")
            st.dataframe(show, use_container_width=True, hide_index=True)

            # Foco: consumíveis e spares (o que normalmente explica o gap)
            def _slice(group_name: str, n: int = 15):
                sub = df_cmp[df_cmp["Group"] == group_name].copy()
                if sub.empty:
                    return None
                sub = sub.sort_values("Delta_abs", ascending=False).head(n)
                out = sub[["LineType", "LineItem", "A - Total", "B - Total", "Delta (B-A)"]].copy()
                for c in ["A - Total", "B - Total", "Delta (B-A)"]:
                    out[c] = out[c].map(_fmt_brl)
                return out

            c_cons = _slice("Consumíveis – Preventivas", n=15)
            if c_cons is not None:
                st.markdown("#### Consumíveis – onde mais muda")
                st.dataframe(c_cons, use_container_width=True, hide_index=True)

            c_sp = pd.concat([
                df_cmp[df_cmp["Group"] == "Spare Parts – Estoque inicial"],
                df_cmp[df_cmp["Group"] == "Spare Parts – Reposição esperada"],
            ], ignore_index=True)
            if not c_sp.empty:
                c_sp = c_sp.sort_values("Delta_abs", ascending=False).head(15)
                out = c_sp[["Group", "LineItem", "A - Total", "B - Total", "Delta (B-A)"]].copy()
                for c in ["A - Total", "B - Total", "Delta (B-A)"]:
                    out[c] = out[c].map(_fmt_brl)
                st.markdown("#### Spare parts – onde mais muda")
                st.dataframe(out, use_container_width=True, hide_index=True)
        else:
            st.info("Selecione 2 sistemas e gere a memória para ver o comparativo.")


# Tab – Export
# ---------------------------------------------------------------------------

with tabs[8]:
    st.subheader("Exportar (Board Pack)")

    
    st.markdown("#### Excel (Board Pack) – KPIs + ano a ano")
    col_a, col_b = st.columns(2)

    with col_a:
        if st.button("Gerar Excel (Board Pack)"):
            out_xlsx = "board_pack_opex.xlsx"
            with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
                kpi_df.to_excel(writer, sheet_name="KPIs", index=False)
                for name, df in yearly_dfs.items():
                    sheet = (f"Yearly_{name}").replace("/", "_").replace("\\", "_").replace(":", "_")[:31]
                    df.to_excel(writer, sheet_name=sheet, index=False)
                # premissas (rápido)
                _cfg_flat = {k: v for k, v in cfg.__dict__.items() if (isinstance(v, (int, float, str, bool)) or v is None)}
                _cfg_flat["warranty_items_count"] = len(getattr(cfg, "warranty_items", []) or [])
                pd.DataFrame(list(_cfg_flat.items()), columns=["Premissa", "Valor"]).to_excel(
                    writer, sheet_name="Premissas", index=False
                )
            # formatação
            try:
                _style_workbook(out_xlsx)
            except Exception:
                pass
            with open(out_xlsx, "rb") as f:
                st.download_button(
                    "Baixar Excel (Board Pack)",
                    data=f,
                    file_name=out_xlsx,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

    with col_b:
        st.markdown("**Excel detalhado:** memória de cálculo (linha a linha) + pivot (linha x ano).")
        if st.button("Gerar Excel (Memória de cálculo)"):
            out_xlsx = "opex_memoria_calculo.xlsx"

            def _sheet(prefix: str, name: str) -> str:
                base = f"{prefix}_{name}".replace("/", "_").replace("\\", "_").replace(":", "_")
                return base[:31]

            with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
                # KPIs e premissas
                kpi_df.to_excel(writer, sheet_name="KPIs", index=False)
                _cfg_flat = {k: v for k, v in cfg.__dict__.items() if (isinstance(v, (int, float, str, bool)) or v is None)}
                _cfg_flat["warranty_items_count"] = len(getattr(cfg, "warranty_items", []) or [])
                pd.DataFrame(list(_cfg_flat.items()), columns=["Premissa", "Valor"]).to_excel(
                    writer, sheet_name="Premissas", index=False
                )

                # entradas editáveis
                st.session_state[master_key].to_excel(writer, sheet_name="Consumables", index=False)
                st.session_state[warranty_key].to_excel(writer, sheet_name="Warranty", index=False)

                # por sistema
                for name, df in yearly_dfs.items():
                    df.to_excel(writer, sheet_name=_sheet("Yearly", name), index=False)

                for name, mem in memory_dfs.items():
                    mem.to_excel(writer, sheet_name=_sheet("Memory", name), index=False)

                for name, piv in pivot_dfs.items():
                    piv.to_excel(writer, sheet_name=_sheet("Pivot", name), index=False)

            # formatação
            try:
                _style_workbook(out_xlsx)
            except Exception:
                pass

            with open(out_xlsx, "rb") as f:
                st.download_button(
                    "Baixar Excel (Memória de cálculo)",
                    data=f,
                    file_name=out_xlsx,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

    st.markdown("---")
    st.markdown("#### Excel (Linha x Ano) – arquivo separado")
    st.caption("Gera um Excel **apenas** com a tabela pivot (linha de custo x anos + total), um sheet por sistema.")

    if st.button("Gerar Excel (Linha x Ano)"):
        out_xlsx = "opex_linhas_ano_a_ano.xlsx"
        with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
            for name, piv in pivot_dfs.items():
                sheet = (f"Pivot_{name}").replace("/", "_").replace("\\", "_").replace(":", "_")[:31]
                piv2 = piv.copy()
                # labels amigáveis
                if "Group" in piv2.columns:
                    piv2["Group"] = piv2["Group"].map(lambda x: COST_GROUP_LABELS_PT.get(str(x), str(x)))
                year_cols = [c for c in piv2.columns if isinstance(c, (int, np.integer))]
                piv2 = piv2.rename(columns={c: f"Ano {int(c)}" for c in year_cols})
                piv2.to_excel(writer, sheet_name=sheet, index=False)
        try:
            _style_workbook(out_xlsx)
        except Exception:
            pass
        with open(out_xlsx, "rb") as f:
            st.download_button(
                "Baixar Excel (Linha x Ano)",
                data=f,
                file_name=out_xlsx,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    st.markdown("---")

    st.markdown("#### HTML executivo (um-pager)")
    st.caption("Relatório em uma página com gráficos e tabela de KPIs – ideal para CEO/Board.")

    def _fig_div(fig: go.Figure) -> str:
        return fig.to_html(full_html=False, include_plotlyjs="inline")

    if st.button("Gerar HTML executivo"):
        parts = []
        parts.append("""<!doctype html><html><head><meta charset="utf-8"/>
<title>Board Pack – BESS OPEX</title>
<style>
body{font-family:Arial,sans-serif;margin:24px;color:#111;background:#fff;}
h1{margin:0 0 6px 0;}
small{color:#666;}
.card{border:1px solid rgba(0,0,0,0.08);border-radius:14px;padding:14px 16px;background:#fff;margin:12px 0;}
table{border-collapse:collapse;width:100%;}
th,td{border-bottom:1px solid rgba(0,0,0,0.08);padding:8px 6px;text-align:left;font-size:13px;}
th{background:#fafafa;}
</style></head><body>""")
        parts.append(f"<h1>Board Pack – Comparador de OPEX (BESS)</h1>")
        parts.append(f"<small>Horizonte: {cfg.horizon_years} anos | Inflação: {cfg.inflation_pct*100:.1f}% | Desconto: {cfg.discount_rate_pct*100:.1f}%</small>")

        # KPIs
        kpi_html = kpi_df.copy()
        for c in ["NPV_OPEX_BRL", "OPEX_Total_10Y_BRL", "OPEX_NPV_por_MWh_BRL", "OPEX_Nominal_por_MWh_BRL"]:
            kpi_html[c] = kpi_html[c].map(_fmt_brl)
        parts.append("<div class='card'><h2>KPIs</h2>")
        parts.append(kpi_html.to_html(index=False, escape=False))
        parts.append("</div>")

        # NPV fig
        figA = px.bar(kpi_df, x="Sistema", y="NPV_OPEX_BRL", color="Fornecedor", title="NPV de OPEX (10 anos)")
        figA.update_yaxes(tickprefix="R$ ", tickformat=",.0f")
        figA = _apply_plotly_corporate(figA, height=420)
        parts.append("<div class='card'><h2>Comparação</h2>")
        parts.append(_fig_div(figA))
        parts.append("</div>")

        # yearly fig
        figB = px.line(df_all[df_all["Year"]>0], x="Year", y="OPEX_Total_Nominal_BRL", color="Sistema", markers=True, title="OPEX total por ano (nominal)")
        figB.update_yaxes(tickprefix="R$ ", tickformat=",.0f")
        figB = _apply_plotly_corporate(figB, height=420)
        parts.append("<div class='card'><h2>Cashflow</h2>")
        parts.append(_fig_div(figB))
        parts.append("</div>")

        parts.append("</body></html>")
        out_html = "board_pack_opex.html"
        with open(out_html, "w", encoding="utf-8") as f:
            f.write("\n".join(parts))
        with open(out_html, "rb") as f:
            st.download_button("Baixar HTML", data=f, file_name=out_html, mime="text/html")

    st.markdown("---")
    st.markdown("#### JSON de premissas")
    if st.button("Baixar JSON"):
        payload = {
            "cfg": {k: v for k, v in cfg.__dict__.items() if (isinstance(v, (int, float, str, bool)) or v is None)},
            "warranty_master": st.session_state[warranty_key].to_dict(orient="records"),
            "kpi": kpi_df.to_dict(orient="records"),
            "selected_systems": [s.system_name for s in systems_runtime],
            "consumables_master": st.session_state[master_key].to_dict(orient="records"),
            "tasks": {s.system_name: st.session_state[f"tasks_{_safe_key(s.system_name)}"].to_dict(orient="records") for s in systems_runtime},
            "events": {s.system_name: st.session_state[f"events_{_safe_key(s.system_name)}"].to_dict(orient="records") for s in systems_runtime},
            "cons_links": {s.system_name: st.session_state[f"cons_links_{_safe_key(s.system_name)}"].to_dict(orient="records") for s in systems_runtime},
            "spares": {s.system_name: st.session_state[f"spares_{_safe_key(s.system_name)}"].to_dict(orient="records") for s in systems_runtime},
        }
        js = json.dumps(payload, ensure_ascii=False, indent=2)
        st.download_button("Baixar JSON (premissas)", data=js.encode("utf-8"), file_name="premissas_opex.json", mime="application/json")
