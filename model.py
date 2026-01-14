"""
BESS OPEX Board-Level Model (CATL x Sungrow)
============================================

Objetivo
--------
Modelo completo (foco OPEX) para simular custos de O&M em horizonte configurável,
incluindo:

- Preventivas por tarefa e periodicidade
- Corretivas (visitas/ano + HH + materiais)
- Consumíveis (quantidade por ativo, preços em R$)
- Spare parts (estoque inicial ano 0 + reposição esperada por taxa de falha)
- Logística (km, pedágio, diária) e frete de peças
- Overhead e provisão de risco
- Extensão de garantia (opcional) – anual ou lump sum
- KPIs: OPEX total, NPV, OPEX/MWh, visitas/ano, HH etc.
- Sensibilidade e Monte Carlo (incerteza de premissas)

Notas de modelagem
------------------
- Ano 0 é tratado como "início do contrato" (ex.: compra de estoque inicial).
  Custos recorrentes (PM/corretiva/logística/frete) iniciam no Ano 1.
- Colunas *_BRL no dataframe anual são valores **nominais** (já inflacionados quando aplicável).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd


# ---------------------------------------------------------------------------
# Data structures
# ---------------------------------------------------------------------------

@dataclass
class TaskRecurring:
    """
    Tarefa preventiva recorrente (PM).

    frequency_per_year: ocorrências por ano (ex.: 4 = trimestral)
    hours_tech_per_unit/hours_eng_per_unit: HH por unidade (container/MVS/site)
    consumables_per_unit: {consumível: quantidade por unidade por ocorrência}
    """
    name: str
    level: str  # "site" | "block" | "mvs" | "container"
    frequency_per_year: float
    hours_tech_per_unit: float = 0.0
    hours_eng_per_unit: float = 0.0
    consumables_per_unit: Dict[str, float] = field(default_factory=dict)
    notes: str = ""
    source: str = "Assumido"  # Confirmado | Assumido


@dataclass
class TaskEvent:
    """
    Evento programado (campanha) em anos específicos (ex.: troca de coolant no ano 5 e 10).
    """
    name: str
    level: str  # "site" | "block" | "mvs" | "container"
    years: List[int]
    hours_tech_per_unit: float = 0.0
    hours_eng_per_unit: float = 0.0
    consumables_per_unit: Dict[str, float] = field(default_factory=dict)
    notes: str = ""
    source: str = "Assumido"


@dataclass
class SparePartItem:
    """
    Spare part / componente de reposição.

    installed_per_unit: quantidade instalada por unidade (container / MVS / site)
    recommended_stock_min/better: estoque recomendado para o contrato
    unit_cost_brl: custo unitário em R$
    failure_rate_per_year: taxa anual esperada de substituição (fração da base instalada)
    """
    category: str
    name: str
    level: str  # "site" | "block" | "mvs" | "container"
    installed_per_unit: float
    recommended_stock_min: float
    recommended_stock_better: float
    unit_cost_brl: float
    failure_rate_per_year: float = 0.0
    notes: str = ""
    source: str = "Assumido"


@dataclass
class VendorSystem:
    """
    Representa um sistema BESS (por fornecedor/proposta).
    """
    vendor: str
    system_name: str

    # Base instalada
    containers: int
    blocks: int
    mvs: int

    # Tamanho (para KPIs)
    power_mw: float
    energy_mwh_ac_y0: float
    dc_energy_mwh_bol: float

    # Curvas (quando disponíveis)
    soh_curve: Optional[List[float]] = None  # 0..horizon
    rte_curve: Optional[List[float]] = None  # 0..horizon
    usable_energy_curve_mwh: Optional[List[float]] = None  # energia AC útil por ano (POI/POM conforme fonte)

    # O&M definitions
    tasks_recurring: List[TaskRecurring] = field(default_factory=list)
    tasks_events: List[TaskEvent] = field(default_factory=list)
    spare_parts: List[SparePartItem] = field(default_factory=list)

    # Overrides de preços (consumíveis) por fornecedor
    consumable_price_override_brl: Dict[str, float] = field(default_factory=dict)


@dataclass
class WarrantyExtensionItem:
    """
    Item de extensão de garantia, tipicamente cotado em USD para faixas de 5 anos.

    annual_price_usd: preço anual base (USD/ano) para a faixa (start_year..end_year).
    Se payment_mode="lumpsum", o custo no start_year é annual_price_usd * n_years.
    Se payment_mode="annual", paga-se a cada ano na faixa; opcionalmente com escalator_pct.

    annual_price_override_usd: opcional (por fornecedor).
    """
    item: str
    start_year: int
    end_year: int
    annual_price_usd: float
    payment_mode: str = "annual"  # "annual" | "lumpsum"
    escalator_pct: float = 0.03
    enabled: bool = True
    annual_price_override_usd: Dict[str, float] = field(default_factory=dict)
    notes: str = ""
    source: str = "Assumido"


@dataclass
class OpexConfig:
    """
    Premissas financeiras e de custos (tudo em R$ salvo indicado).
    """
    horizon_years: int = 10

    # Finance
    inflation_pct: float = 0.05
    discount_rate_pct: float = 0.10

    # Contrato / throughput
    contract_energy_mwh_per_month: float = 800.0  # default usuário
    cycles_per_year_override: Optional[float] = None  # se quiser forçar

    # Mão de obra
    tech_rate_brl_per_h: float = 160.0
    eng_rate_brl_per_h: float = 280.0

    # Logística – deslocamentos
    base_city: str = "Vila Olímpia - SP"
    site_city: str = "Castilho - SP"
    distance_km_one_way: float = 620.0
    tolls_one_way_brl: float = 120.0
    vehicle_cost_brl_per_km: float = 2.40  # custo total por km (combustível + manutenção + depreciação)
    hotel_per_visit_brl: float = 300.0
    meals_per_visit_brl: float = 150.0
    days_per_visit: float = 1.0

    # Frete / envio de peças
    # (o usuário pediu controle por "quantas vezes no ano", não atrelado a visitas)
    shipping_pm_brl_per_shipment: float = 3500.0
    shipping_corr_brl_per_shipment: float = 5500.0
    shipping_pm_shipments_per_year: float = 2.0
    shipping_corr_shipments_per_year: float = 2.0
    include_shipping: bool = True

    # Corretivas
    corrective_visits_per_year: float = 3.0
    corrective_tech_hours_per_visit: float = 12.0
    corrective_eng_hours_per_visit: float = 4.0
    # Materiais corretivos baseline (opcional; se você preferir, zere e use apenas spares)
    corrective_material_brl_per_visit: float = 0.0

    # Spare parts
    include_spares_stock: bool = True
    spares_stock_level: str = "min"  # "min" | "better"
    include_spares_replacements: bool = True
    spares_failure_multiplier: float = 1.0

    # Overhead e risco
    overhead_pct_labor: float = 0.10
    risk_pct_opex: float = 0.05

    # Consumíveis (baseline, aplicável quando fornecedor não sobrescreve)
    consumable_price_brl: Optional[Dict[str, float]] = None

    # Extensão de garantia (opcional)
    include_warranty_extension: bool = False
    usd_brl_fx: float = 5.00
    warranty_apply_inflation: bool = False
    warranty_items: Optional[List[WarrantyExtensionItem]] = None

    def __post_init__(self):
        # Default consumables
        if self.consumable_price_brl is None:
            self.consumable_price_brl = {
                "filter_hvac": 250.0,
                "filter_liquid_cooling": 450.0,
                "coolant_liter": 60.0,
                "fire_detector": 800.0,
                "heat_detector": 850.0,
                "gas_detector": 2500.0,
                "aerosol_canister": 6000.0,
                "misc_cleaning": 50.0,
                "paint_touchup_liter": 180.0,
                "door_lock_set": 520.0,
                "door_gasket_set": 240.0,
                "hinge_kit": 220.0,
                "ups_battery_kit": 1400.0,
                "hvac_fan": 900.0,
                "handle_set": 260.0,
                "panel_indicator": 120.0,
            }

        # Default warranty template: vazio (UI pode carregar tabelas)
        if self.warranty_items is None:
            self.warranty_items = []


DEFAULT_CONFIG = OpexConfig()


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _normalize_level(level) -> str:
    """Normaliza o campo 'level' vindo do editor (evita None/'nan'/'None')."""
    if level is None:
        return "container"
    s = str(level).strip().lower()
    if s in ("", "none", "nan", "null", "na", "n/a"):
        return "container"
    mapping = {
        "conteiner": "container",
        "contêiner": "container",
        "container": "container",
        "mvs": "mvs",
        "mv": "mvs",
        "block": "block",
        "bloco": "block",
        "site": "site",
        "planta": "site",
        "sistema": "site",
        "usina": "site",
    }
    return mapping.get(s, s)


def _units_for_level(system: VendorSystem, level: str) -> int:
    lvl = _normalize_level(level)
    if lvl == "site":
        return 1
    if lvl == "block":
        return int(system.blocks)
    if lvl == "mvs":
        return int(system.mvs)
    if lvl == "container":
        return int(system.containers)
    raise ValueError(
        f"Nível inválido: {level} (normalizado: {lvl}). Use: site | block | mvs | container."
    )


def _price(cfg: OpexConfig, system: VendorSystem, consumable: str) -> float:
    if consumable in system.consumable_price_override_brl:
        return float(system.consumable_price_override_brl[consumable])
    return float(cfg.consumable_price_brl.get(consumable, 0.0))


def _inflation_factor(cfg: OpexConfig, year: int) -> float:
    return (1.0 + cfg.inflation_pct) ** year


def _discount_factor(cfg: OpexConfig, year: int) -> float:
    return (1.0 + cfg.discount_rate_pct) ** year


def implied_cycles_per_year(system: VendorSystem, cfg: OpexConfig) -> float:
    """
    Estima ciclos equivalentes/ano a partir da energia contratada e energia útil do sistema.
    (Usa energia útil do ano 0 como aproximação.)
    """
    if cfg.cycles_per_year_override is not None:
        return float(cfg.cycles_per_year_override)

    annual_energy = cfg.contract_energy_mwh_per_month * 12.0
    usable = max(system.energy_mwh_ac_y0, 1e-6)
    cycles = annual_energy / usable
    return float(cycles)


def _warranty_price_usd(item: WarrantyExtensionItem, vendor: str) -> float:
    if vendor in (item.annual_price_override_usd or {}):
        try:
            return float(item.annual_price_override_usd[vendor])
        except Exception:
            return float(item.annual_price_usd)
    return float(item.annual_price_usd)


def warranty_cost_usd_for_year(cfg: OpexConfig, vendor: str, year: int) -> float:
    """
    Retorna custo de extensão de garantia (USD) para um dado ano.
    """
    if not cfg.include_warranty_extension:
        return 0.0
    if not cfg.warranty_items:
        return 0.0

    total = 0.0
    for it in cfg.warranty_items:
        if not getattr(it, "enabled", True):
            continue
        if year < int(it.start_year) or year > int(it.end_year):
            continue

        price = _warranty_price_usd(it, vendor)

        if str(it.payment_mode).lower().startswith("lump"):
            # paga no ano inicial
            if year == int(it.start_year):
                n = int(it.end_year) - int(it.start_year) + 1
                total += price * n
        else:
            # anual com escalator opcional
            esc = float(getattr(it, "escalator_pct", 0.0) or 0.0)
            total += price * ((1.0 + esc) ** (year - int(it.start_year)))
    return float(total)


# ---------------------------------------------------------------------------
# Core simulation
# ---------------------------------------------------------------------------

def simulate_vendor(system: VendorSystem, cfg: OpexConfig = DEFAULT_CONFIG) -> pd.DataFrame:
    """
    Retorna dataframe anual com custos e quantidades (Ano 0..horizon).

    Convenção:
    - Ano 0: início (estoque inicial de spares, etc.)
    - Ano 1..horizon: O&M recorrente
    """
    years = list(range(cfg.horizon_years + 1))  # inclui ano 0

    # coleciona nomes de consumíveis existentes
    cons_names = set(cfg.consumable_price_brl.keys())
    for t in system.tasks_recurring:
        cons_names |= set(t.consumables_per_unit.keys())
    for e in system.tasks_events:
        cons_names |= set(e.consumables_per_unit.keys())

    # spare parts list -> names
    sp_names = [sp.name for sp in system.spare_parts]

    rows = []
    for year in years:
        infl = _inflation_factor(cfg, year)
        disc = _discount_factor(cfg, year)

        # ---- Preventivas (tarefas recorrentes + eventos) ----
        pm_visits = 0.0
        pm_tech_h = 0.0
        pm_eng_h = 0.0
        pm_labor = 0.0
        pm_mat = 0.0

        # consumíveis (quantidade e custo)
        cons_qty = {k: 0.0 for k in cons_names}
        cons_cost = {k: 0.0 for k in cons_names}

        # Ano 0: não roda O&M recorrente por padrão
        if year >= 1:
            # recorrentes
            for task in system.tasks_recurring:
                units = _units_for_level(system, task.level)
                occ = float(task.frequency_per_year)
                if occ <= 0:
                    continue
                pm_visits += occ
                pm_tech_h += occ * units * task.hours_tech_per_unit
                pm_eng_h += occ * units * task.hours_eng_per_unit

                labor = (occ * units * task.hours_tech_per_unit) * cfg.tech_rate_brl_per_h + \
                        (occ * units * task.hours_eng_per_unit) * cfg.eng_rate_brl_per_h

                material = 0.0
                for cname, qty_per_unit in (task.consumables_per_unit or {}).items():
                    qty = occ * units * float(qty_per_unit)
                    price = _price(cfg, system, cname)
                    material += qty * price
                    cons_qty[cname] += qty
                    cons_cost[cname] += qty * price

                pm_labor += labor
                pm_mat += material

            # eventos
            ev_tech_h = 0.0
            ev_eng_h = 0.0
            ev_labor = 0.0
            ev_mat = 0.0
            for ev in system.tasks_events:
                if year not in (ev.years or []):
                    continue
                units = _units_for_level(system, ev.level)
                ev_tech_h += units * ev.hours_tech_per_unit
                ev_eng_h += units * ev.hours_eng_per_unit
                labor = (units * ev.hours_tech_per_unit) * cfg.tech_rate_brl_per_h + \
                        (units * ev.hours_eng_per_unit) * cfg.eng_rate_brl_per_h
                material = 0.0
                for cname, qty_per_unit in (ev.consumables_per_unit or {}).items():
                    qty = units * float(qty_per_unit)
                    price = _price(cfg, system, cname)
                    material += qty * price
                    cons_qty[cname] += qty
                    cons_cost[cname] += qty * price
                ev_labor += labor
                ev_mat += material

            pm_tech_h += ev_tech_h
            pm_eng_h += ev_eng_h
            pm_labor += ev_labor
            pm_mat += ev_mat

        # ---- Corretivas ----
        if year >= 1:
            corr_visits = float(cfg.corrective_visits_per_year)
            corr_tech_h = corr_visits * cfg.corrective_tech_hours_per_visit
            corr_eng_h = corr_visits * cfg.corrective_eng_hours_per_visit
            corr_labor = corr_tech_h * cfg.tech_rate_brl_per_h + corr_eng_h * cfg.eng_rate_brl_per_h
            corr_mat = corr_visits * cfg.corrective_material_brl_per_visit
        else:
            corr_visits = 0.0
            corr_tech_h = 0.0
            corr_eng_h = 0.0
            corr_labor = 0.0
            corr_mat = 0.0

        # ---- Logística (PM e corretivas) ----
        # custo por visita: ida+volta + pedágios (ida+volta) + diárias
        distance_roundtrip = 2.0 * cfg.distance_km_one_way
        tolls_roundtrip = 2.0 * cfg.tolls_one_way_brl
        travel_per_visit = distance_roundtrip * cfg.vehicle_cost_brl_per_km + tolls_roundtrip + \
                           cfg.days_per_visit * (cfg.hotel_per_visit_brl + cfg.meals_per_visit_brl)

        travel_pm = pm_visits * travel_per_visit
        travel_corr = corr_visits * travel_per_visit
        travel_total = travel_pm + travel_corr

        # frete / envio de peças (por ocorrências anuais, não por visitas)
        if cfg.include_shipping and year >= 1:
            ship_pm = float(cfg.shipping_pm_shipments_per_year) * float(cfg.shipping_pm_brl_per_shipment)
            ship_corr = float(cfg.shipping_corr_shipments_per_year) * float(cfg.shipping_corr_brl_per_shipment)
        else:
            ship_pm = 0.0
            ship_corr = 0.0
        ship_total = ship_pm + ship_corr

        # ---- Spare parts ----
        # Estoque inicial (ano 0)
        spares_stock = 0.0
        spares_repl = 0.0
        spares_qty_repl = {n: 0.0 for n in sp_names}
        spares_cost_repl = {n: 0.0 for n in sp_names}

        if system.spare_parts:
            for sp in system.spare_parts:
                units = _units_for_level(system, sp.level)
                installed_total = units * float(sp.installed_per_unit)

                # estoque inicial (year 0)
                if cfg.include_spares_stock and year == 0:
                    qty_stock = sp.recommended_stock_min if cfg.spares_stock_level == "min" else sp.recommended_stock_better
                    spares_stock += float(qty_stock) * float(sp.unit_cost_brl)

                # reposição esperada anual
                if cfg.include_spares_replacements and year >= 1:
                    fr = float(sp.failure_rate_per_year) * float(cfg.spares_failure_multiplier)
                    qty = installed_total * fr
                    cost = qty * float(sp.unit_cost_brl)
                    spares_repl += cost
                    spares_qty_repl[sp.name] += qty
                    spares_cost_repl[sp.name] += cost

        # ---- Extensão de garantia ----
        warr_usd = warranty_cost_usd_for_year(cfg, system.vendor, year)
        warr_brl = warr_usd * float(cfg.usd_brl_fx)
        warr_nom = warr_brl * infl if cfg.warranty_apply_inflation else warr_brl

        # ---- Consolidação (nominal) ----
        pm_labor_nom = pm_labor * infl
        pm_mat_nom = pm_mat * infl
        corr_labor_nom = corr_labor * infl
        corr_mat_nom = corr_mat * infl
        travel_nom = travel_total * infl
        ship_nom = ship_total * infl
        sp_stock_nom = spares_stock * infl
        sp_repl_nom = spares_repl * infl

        base_nom = (
            pm_labor_nom
            + pm_mat_nom
            + corr_labor_nom
            + corr_mat_nom
            + travel_nom
            + ship_nom
            + sp_stock_nom
            + sp_repl_nom
            + warr_nom
        )

        overhead_nom = cfg.overhead_pct_labor * (pm_labor_nom + corr_labor_nom)
        risk_nom = cfg.risk_pct_opex * base_nom
        total_nom = base_nom + overhead_nom + risk_nom
        total_disc = total_nom / disc

        # consumíveis inflacionados (apenas PM+eventos)
        cons_cost_nom = {k: v * infl for k, v in cons_cost.items()}

        row = {
            "Year": year,
            "Inflation_Factor": infl,
            "Discount_Factor": disc,

            # volumes / operação
            "PM_Visits": pm_visits,
            "Corr_Visits": corr_visits,
            "Total_Visits": pm_visits + corr_visits,
            "PM_Tech_HH": pm_tech_h,
            "PM_Eng_HH": pm_eng_h,
            "Corr_Tech_HH": corr_tech_h,
            "Corr_Eng_HH": corr_eng_h,

            # custos – grupos executivos
            "PM_Services_BRL": pm_labor_nom,
            "PM_Consumables_BRL": pm_mat_nom,
            "Corrective_Services_BRL": corr_labor_nom,
            "Corrective_Materials_BRL": corr_mat_nom,
            "Travel_BRL": travel_nom,
            "Shipping_BRL": ship_nom,
            "Spares_Stock_BRL": sp_stock_nom,
            "Spares_Replacements_BRL": sp_repl_nom,
            "Warranty_Extension_BRL": warr_nom,
            "Overhead_BRL": overhead_nom,
            "Risk_Provision_BRL": risk_nom,

            "OPEX_Total_Nominal_BRL": total_nom,
            "OPEX_Total_Discounted_BRL": total_disc,
        }

        # detalha consumíveis
        for cname in cons_names:
            row[f"ConsQty_{cname}"] = cons_qty.get(cname, 0.0)
            row[f"ConsCost_{cname}_BRL"] = cons_cost_nom.get(cname, 0.0)

        # detalha spares reposição (quantidade/custo)
        for spn in sp_names:
            row[f"SpareQty_{spn}"] = spares_qty_repl.get(spn, 0.0)
            row[f"SpareCost_{spn}_BRL"] = spares_cost_repl.get(spn, 0.0) * infl

        rows.append(row)

    return pd.DataFrame(rows)


def kpis_vendor(system: VendorSystem, df: pd.DataFrame, cfg: OpexConfig) -> Dict[str, float]:
    """
    KPIs executivos por fornecedor.
    """
    npv = float(df["OPEX_Total_Discounted_BRL"].sum())
    total = float(df["OPEX_Total_Nominal_BRL"].sum())
    visits = float(df["Total_Visits"].sum())
    pm_visits = float(df["PM_Visits"].sum())
    corr_visits = float(df["Corr_Visits"].sum())
    tech_hh = float(df["PM_Tech_HH"].sum() + df["Corr_Tech_HH"].sum())
    eng_hh = float(df["PM_Eng_HH"].sum() + df["Corr_Eng_HH"].sum())

    # throughput
    annual_energy = cfg.contract_energy_mwh_per_month * 12.0
    total_energy = annual_energy * cfg.horizon_years
    opex_per_mwh_nom = total / max(total_energy, 1e-9)
    opex_per_mwh_npv = npv / max(total_energy, 1e-9)

    # cycles implied
    cycles = implied_cycles_per_year(system, cfg)

    return {
        "Fornecedor": system.vendor,
        "Sistema": system.system_name,
        "NPV_OPEX_BRL": npv,
        "OPEX_Total_10Y_BRL": total,
        "OPEX_NPV_por_MWh_BRL": opex_per_mwh_npv,
        "OPEX_Nominal_por_MWh_BRL": opex_per_mwh_nom,
        "Visitas_totais": visits,
        "Visitas_PM": pm_visits,
        "Visitas_corretivas": corr_visits,
        "HH_Tecnico": tech_hh,
        "HH_Engenharia": eng_hh,
        "Potencia_MW": system.power_mw,
        "Energia_AC_Y0_MWh": system.energy_mwh_ac_y0,
        "Energia_DC_BOL_MWh": system.dc_energy_mwh_bol,
        "Ciclos_equivalentes_por_ano": cycles,
    }


def compare_vendors(systems: List[VendorSystem], cfg: OpexConfig = DEFAULT_CONFIG) -> pd.DataFrame:
    rows = []
    for sys in systems:
        df = simulate_vendor(sys, cfg)
        rows.append(kpis_vendor(sys, df, cfg))
    out = pd.DataFrame(rows)
    return out.sort_values("NPV_OPEX_BRL").reset_index(drop=True)


def npv_breakdown(df: pd.DataFrame, cfg: OpexConfig) -> Dict[str, float]:
    """
    Decompõe o NPV por categoria, descontando ano a ano (exato).

    Observação: as colunas *_BRL no dataframe são valores nominais (já inflacionados quando aplicável).
    O NPV por categoria é: sum( valor_nominal_ano / (1+discount)^ano )
    """
    cats = [
        "PM_Services_BRL",
        "PM_Consumables_BRL",
        "Corrective_Services_BRL",
        "Corrective_Materials_BRL",
        "Travel_BRL",
        "Shipping_BRL",
        "Spares_Stock_BRL",
        "Spares_Replacements_BRL",
        "Warranty_Extension_BRL",
        "Overhead_BRL",
        "Risk_Provision_BRL",
    ]

    if "Discount_Factor" in df.columns:
        disc = df["Discount_Factor"].astype(float)
    else:
        # fallback (não deve acontecer)
        disc = (1.0 + cfg.discount_rate_pct) ** df["Year"].astype(float)

    out: Dict[str, float] = {}
    for c in cats:
        if c in df.columns:
            out[c] = float((df[c].astype(float) / disc).sum())
        else:
            out[c] = 0.0
    return out


# ---------------------------------------------------------------------------
# Memória de cálculo (detalhamento por linha)
# ---------------------------------------------------------------------------

def build_opex_memory(system: VendorSystem, cfg: OpexConfig) -> pd.DataFrame:
    """
    Retorna a memória de cálculo em formato "longo" (uma linha por item por ano).

    Campos principais:
    - Year
    - Group (coluna executiva do modelo)
    - LineType / LineItem
    - Quantidades (unidades, ocorrências, HH, qty)
    - Unit prices
    - Base_BRL (sem inflação do ano)
    - Nominal_BRL (após inflação, quando aplicável)
    - Discounted_BRL (nominal/discount_factor)
    """
    years = list(range(cfg.horizon_years + 1))
    rows: List[Dict[str, object]] = []

    for year in years:
        infl = _inflation_factor(cfg, year)
        disc = _discount_factor(cfg, year)

        def _add(
            group: str,
            line_type: str,
            line_item: str,
            base_brl: float,
            units: float = 0.0,
            occurrences: float = 0.0,
            hh_tech: float = 0.0,
            hh_eng: float = 0.0,
            qty: float = 0.0,
            unit_price: float = 0.0,
            unit: str = "",
            source: str = "",
            notes: str = "",
            apply_inflation: bool = True,
        ):
            nominal = float(base_brl) * float(infl) if apply_inflation else float(base_brl)
            discounted = nominal / float(disc) if disc != 0 else nominal
            rows.append({
                "Fornecedor": system.vendor,
                "Sistema": system.system_name,
                "Year": int(year),
                "Inflation_Factor": float(infl),
                "Discount_Factor": float(disc),
                "Group": group,
                "LineType": line_type,
                "LineItem": line_item,
                "Units": float(units),
                "Occurrences": float(occurrences),
                "HH_Tech": float(hh_tech),
                "HH_Eng": float(hh_eng),
                "Qty": float(qty),
                "Unit": unit,
                "UnitPrice": float(unit_price),
                "Base_BRL": float(base_brl),
                "Nominal_BRL": float(nominal),
                "Discounted_BRL": float(discounted),
                "Fonte": source,
                "Observações": notes,
            })

        # ---------------- PM + Eventos ----------------
        if year >= 1:
            for task in system.tasks_recurring:
                occ = float(task.frequency_per_year)
                if occ <= 0:
                    continue
                units = _units_for_level(system, task.level)
                hh_t = occ * units * float(task.hours_tech_per_unit)
                hh_e = occ * units * float(task.hours_eng_per_unit)
                base = hh_t * cfg.tech_rate_brl_per_h + hh_e * cfg.eng_rate_brl_per_h
                _add(
                    group="PM_Services_BRL",
                    line_type="PM - Serviço",
                    line_item=task.name,
                    base_brl=base,
                    units=units,
                    occurrences=occ,
                    hh_tech=hh_t,
                    hh_eng=hh_e,
                    unit="HH",
                    unit_price=0.0,
                    source=task.source,
                    notes=task.notes,
                    apply_inflation=True,
                )

                for cname, qty_per_unit in (task.consumables_per_unit or {}).items():
                    qty = occ * units * float(qty_per_unit)
                    unit_price = _price(cfg, system, cname)
                    base = qty * unit_price
                    _add(
                        group="PM_Consumables_BRL",
                        line_type="PM - Consumível",
                        line_item=f"{task.name} :: {cname}",
                        base_brl=base,
                        units=units,
                        occurrences=occ,
                        qty=qty,
                        unit="un",
                        unit_price=unit_price,
                        source=task.source,
                        notes=task.notes,
                        apply_inflation=True,
                    )

            for ev in system.tasks_events:
                if year not in (ev.years or []):
                    continue
                units = _units_for_level(system, ev.level)
                hh_t = units * float(ev.hours_tech_per_unit)
                hh_e = units * float(ev.hours_eng_per_unit)
                base = hh_t * cfg.tech_rate_brl_per_h + hh_e * cfg.eng_rate_brl_per_h
                _add(
                    group="PM_Services_BRL",
                    line_type="Evento - Serviço",
                    line_item=ev.name,
                    base_brl=base,
                    units=units,
                    occurrences=1.0,
                    hh_tech=hh_t,
                    hh_eng=hh_e,
                    unit="HH",
                    unit_price=0.0,
                    source=ev.source,
                    notes=ev.notes,
                    apply_inflation=True,
                )

                for cname, qty_per_unit in (ev.consumables_per_unit or {}).items():
                    qty = units * float(qty_per_unit)
                    unit_price = _price(cfg, system, cname)
                    base = qty * unit_price
                    _add(
                        group="PM_Consumables_BRL",
                        line_type="Evento - Consumível",
                        line_item=f"{ev.name} :: {cname}",
                        base_brl=base,
                        units=units,
                        occurrences=1.0,
                        qty=qty,
                        unit="un",
                        unit_price=unit_price,
                        source=ev.source,
                        notes=ev.notes,
                        apply_inflation=True,
                    )

        # ---------------- Corretivas ----------------
        if year >= 1:
            corr_visits = float(cfg.corrective_visits_per_year)
            corr_tech_h = corr_visits * cfg.corrective_tech_hours_per_visit
            corr_eng_h = corr_visits * cfg.corrective_eng_hours_per_visit
            base = corr_tech_h * cfg.tech_rate_brl_per_h + corr_eng_h * cfg.eng_rate_brl_per_h
            _add(
                group="Corrective_Services_BRL",
                line_type="Corretiva - Serviço",
                line_item="Baseline corretivas (mão de obra)",
                base_brl=base,
                units=1.0,
                occurrences=corr_visits,
                hh_tech=corr_tech_h,
                hh_eng=corr_eng_h,
                unit="HH",
                unit_price=0.0,
                source="Premissa",
                notes="Visitas/ano e HH por visita definidos no sidebar.",
                apply_inflation=True,
            )

            base = corr_visits * cfg.corrective_material_brl_per_visit
            _add(
                group="Corrective_Materials_BRL",
                line_type="Corretiva - Materiais",
                line_item="Baseline corretivas (materiais)",
                base_brl=base,
                units=1.0,
                occurrences=corr_visits,
                qty=corr_visits,
                unit="visita",
                unit_price=cfg.corrective_material_brl_per_visit,
                source="Premissa",
                notes="Materiais por visita definidos no sidebar.",
                apply_inflation=True,
            )

        # ---------------- Logística & frete ----------------
        # custo por visita: ida+volta + pedágios (ida+volta) + diárias
        distance_roundtrip = 2.0 * cfg.distance_km_one_way
        tolls_roundtrip = 2.0 * cfg.tolls_one_way_brl
        travel_per_visit = distance_roundtrip * cfg.vehicle_cost_brl_per_km + tolls_roundtrip + \
                           cfg.days_per_visit * (cfg.hotel_per_visit_brl + cfg.meals_per_visit_brl)

        # quantidade de visitas PM (soma de frequências) – consistente com simulate_vendor
        if year >= 1:
            pm_visits = float(sum(max(0.0, float(t.frequency_per_year)) for t in system.tasks_recurring))
            corr_visits = float(cfg.corrective_visits_per_year)
        else:
            pm_visits = 0.0
            corr_visits = 0.0

        _add(
            group="Travel_BRL",
            line_type="Logística",
            line_item="Deslocamento (PM)",
            base_brl=pm_visits * travel_per_visit,
            units=1.0,
            occurrences=pm_visits,
            qty=pm_visits,
            unit="visita",
            unit_price=travel_per_visit,
            source="Premissa",
            notes="km, pedágio, custo/km e diárias definidos no sidebar.",
            apply_inflation=True,
        )
        _add(
            group="Travel_BRL",
            line_type="Logística",
            line_item="Deslocamento (Corretivas)",
            base_brl=corr_visits * travel_per_visit,
            units=1.0,
            occurrences=corr_visits,
            qty=corr_visits,
            unit="visita",
            unit_price=travel_per_visit,
            source="Premissa",
            notes="km, pedágio, custo/km e diárias definidos no sidebar.",
            apply_inflation=True,
        )

        if cfg.include_shipping and year >= 1:
            pm_ship = float(cfg.shipping_pm_shipments_per_year)
            corr_ship = float(cfg.shipping_corr_shipments_per_year)
            _add(
                group="Shipping_BRL",
                line_type="Frete",
                line_item="Frete por envio (PM)",
                base_brl=pm_ship * float(cfg.shipping_pm_brl_per_shipment),
                units=1.0,
                occurrences=pm_ship,
                qty=pm_ship,
                unit="envio",
                unit_price=float(cfg.shipping_pm_brl_per_shipment),
                source="Premissa",
                notes="Qtd. envios/ano e custo por envio (PM) definidos no sidebar.",
                apply_inflation=True,
            )
            _add(
                group="Shipping_BRL",
                line_type="Frete",
                line_item="Frete por envio (Corretivas)",
                base_brl=corr_ship * float(cfg.shipping_corr_brl_per_shipment),
                units=1.0,
                occurrences=corr_ship,
                qty=corr_ship,
                unit="envio",
                unit_price=float(cfg.shipping_corr_brl_per_shipment),
                source="Premissa",
                notes="Qtd. envios/ano e custo por envio (corretivas) definidos no sidebar.",
                apply_inflation=True,
            )

        # ---------------- Spares ----------------
        if system.spare_parts:
            for sp in system.spare_parts:
                units = _units_for_level(system, sp.level)
                installed_total = units * float(sp.installed_per_unit)

                # estoque inicial (ano 0)
                if cfg.include_spares_stock and year == 0:
                    qty_stock = sp.recommended_stock_min if cfg.spares_stock_level == "min" else sp.recommended_stock_better
                    base = float(qty_stock) * float(sp.unit_cost_brl)
                    _add(
                        group="Spares_Stock_BRL",
                        line_type="Spare - Estoque inicial",
                        line_item=sp.name,
                        base_brl=base,
                        units=units,
                        occurrences=1.0,
                        qty=float(qty_stock),
                        unit="un",
                        unit_price=float(sp.unit_cost_brl),
                        source=sp.source,
                        notes=sp.notes,
                        apply_inflation=True,
                    )

                # reposição esperada
                if cfg.include_spares_replacements and year >= 1:
                    fr = float(sp.failure_rate_per_year) * float(cfg.spares_failure_multiplier)
                    qty = installed_total * fr
                    base = qty * float(sp.unit_cost_brl)
                    _add(
                        group="Spares_Replacements_BRL",
                        line_type="Spare - Reposição esperada",
                        line_item=sp.name,
                        base_brl=base,
                        units=units,
                        occurrences=1.0,
                        qty=qty,
                        unit="un/ano",
                        unit_price=float(sp.unit_cost_brl),
                        source=sp.source,
                        notes=f"{sp.notes} | FR={fr:.4f} | Instalado={installed_total:.1f}",
                        apply_inflation=True,
                    )

        # ---------------- Warranty extension ----------------
        if cfg.include_warranty_extension and cfg.warranty_items:
            for it in cfg.warranty_items:
                if not getattr(it, "enabled", True):
                    continue
                if year < int(it.start_year) or year > int(it.end_year):
                    continue
                price_usd = _warranty_price_usd(it, system.vendor)
                n_years = int(it.end_year) - int(it.start_year) + 1

                if str(it.payment_mode).lower().startswith("lump"):
                    if year != int(it.start_year):
                        continue
                    cost_usd = price_usd * n_years
                    base_brl = cost_usd * float(cfg.usd_brl_fx)
                    _add(
                        group="Warranty_Extension_BRL",
                        line_type="Garantia - Lump sum",
                        line_item=it.item,
                        base_brl=base_brl,
                        units=1.0,
                        occurrences=1.0,
                        qty=n_years,
                        unit="anos",
                        unit_price=price_usd,
                        source=it.source,
                        notes=it.notes,
                        apply_inflation=bool(cfg.warranty_apply_inflation),
                    )
                else:
                    esc = float(getattr(it, "escalator_pct", 0.0) or 0.0)
                    cost_usd = price_usd * ((1.0 + esc) ** (year - int(it.start_year)))
                    base_brl = cost_usd * float(cfg.usd_brl_fx)
                    _add(
                        group="Warranty_Extension_BRL",
                        line_type="Garantia - Anual",
                        line_item=it.item,
                        base_brl=base_brl,
                        units=1.0,
                        occurrences=1.0,
                        qty=1.0,
                        unit="ano",
                        unit_price=price_usd,
                        source=it.source,
                        notes=f"{it.notes} | Esc={esc:.2%}",
                        apply_inflation=bool(cfg.warranty_apply_inflation),
                    )

        # ---------------- Overhead & Risco ----------------
        # Overhead = % sobre mão de obra (PM + corretiva)
        # Risco = % sobre base (tudo exceto overhead e risco)
        # Para ficar 100% consistente com simulate_vendor, recalcula agregando por ano.
        # (Agrupar no final evita dupla contagem se houver muitas linhas.)
        # -> feito após construir o dataframe (ver pivot/reconciliação)
        # Aqui adicionamos linhas placeholder que serão preenchidas após agregação.
        _add(
            group="Overhead_BRL",
            line_type="Overhead",
            line_item="Overhead (% sobre mão de obra)",
            base_brl=0.0,
            units=1.0,
            occurrences=1.0,
            qty=cfg.overhead_pct_labor,
            unit="%",
            unit_price=0.0,
            source="Premissa",
            notes="Calculado sobre PM_Services + Corrective_Services (nominal).",
            apply_inflation=False,  # será recalculado
        )
        _add(
            group="Risk_Provision_BRL",
            line_type="Risco",
            line_item="Provisão de risco (% sobre base)",
            base_brl=0.0,
            units=1.0,
            occurrences=1.0,
            qty=cfg.risk_pct_opex,
            unit="%",
            unit_price=0.0,
            source="Premissa",
            notes="Calculado sobre base_nominal (sem overhead e risco).",
            apply_inflation=False,  # será recalculado
        )

    mem = pd.DataFrame(rows)

    # Recalcula overhead e risco por ano (para ficar idêntico ao simulate_vendor)
    # - overhead_nom = overhead_pct_labor * (PM_Services + Corrective_Services)  [nominal]
    # - risk_nom     = risk_pct_opex * base_nominal (todas as linhas exceto overhead e risco)
    out_rows = []
    for year, dfy in mem.groupby("Year", sort=True):
        # soma nominal por grupo (exclui placeholders)
        dfy2 = dfy.copy()
        # separa linhas placeholder
        mask_over = (dfy2["Group"] == "Overhead_BRL")
        mask_risk = (dfy2["Group"] == "Risk_Provision_BRL")
        non_place = dfy2[~(mask_over | mask_risk)].copy()

        # overhead
        labor_nom = float(non_place.loc[non_place["Group"].isin(["PM_Services_BRL", "Corrective_Services_BRL"]), "Nominal_BRL"].sum())
        overhead_nom = float(cfg.overhead_pct_labor) * labor_nom

        # base_nom (sem overhead e risco)
        base_nom = float(non_place["Nominal_BRL"].sum())
        risk_nom = float(cfg.risk_pct_opex) * base_nom

        # atualiza placeholders mantendo fatores
        over_lines = dfy2[mask_over].copy()
        if not over_lines.empty:
            over_lines.loc[:, "Base_BRL"] = overhead_nom
            over_lines.loc[:, "Nominal_BRL"] = overhead_nom
            over_lines.loc[:, "Discounted_BRL"] = overhead_nom / float(over_lines["Discount_Factor"].iloc[0])

        risk_lines = dfy2[mask_risk].copy()
        if not risk_lines.empty:
            risk_lines.loc[:, "Base_BRL"] = risk_nom
            risk_lines.loc[:, "Nominal_BRL"] = risk_nom
            risk_lines.loc[:, "Discounted_BRL"] = risk_nom / float(risk_lines["Discount_Factor"].iloc[0])

        out_rows.append(pd.concat([non_place, over_lines, risk_lines], ignore_index=True))

    mem2 = pd.concat(out_rows, ignore_index=True)

    # ordenação
    mem2 = mem2.sort_values(["Sistema", "Year", "Group", "LineType", "LineItem"]).reset_index(drop=True)
    return mem2


def pivot_opex_memory(mem: pd.DataFrame) -> pd.DataFrame:
    """
    Pivot: uma linha por (Group, LineType, LineItem) e colunas Ano 0..N + Total.

    O usuário pediu: "custos ano a ano e total de cada linha".
    """
    if mem.empty:
        return pd.DataFrame()

    # pivota nominal por ano
    piv = (
        mem.pivot_table(
            index=["Group", "LineType", "LineItem"],
            columns="Year",
            values="Nominal_BRL",
            aggfunc="sum",
        )
        .fillna(0.0)
    )
    piv["Total"] = piv.sum(axis=1)

    # ordena colunas de ano
    year_cols = [c for c in piv.columns if isinstance(c, (int, np.integer))]
    year_cols = sorted(year_cols)
    piv = piv[year_cols + ["Total"]].reset_index()
    return piv


# ---------------------------------------------------------------------------
# Sensitivity & Monte Carlo (mantido do modelo original)
# ---------------------------------------------------------------------------

def sensitivity_one_factor(
    systems: List[VendorSystem],
    cfg: OpexConfig,
    factor_name: str,
    pct_change: float = 0.20
) -> pd.DataFrame:
    """
    Varia um fator em ±pct_change e retorna o impacto no NPV.
    """
    base_kpis = compare_vendors(systems, cfg)
    base_map = {r["Sistema"]: r["NPV_OPEX_BRL"] for _, r in base_kpis.iterrows()}

    def _set(cfg2: OpexConfig, val: float):
        setattr(cfg2, factor_name, val)

    rows = []
    base_val = getattr(cfg, factor_name)

    for direction, mult in [("Down", 1.0 - pct_change), ("Up", 1.0 + pct_change)]:
        cfg2 = OpexConfig(**cfg.__dict__)
        _set(cfg2, base_val * mult)
        k = compare_vendors(systems, cfg2)
        for _, r in k.iterrows():
            sys_name = r["Sistema"]
            rows.append({
                "Factor": factor_name,
                "Direction": direction,
                "Sistema": sys_name,
                "NPV_BRL": float(r["NPV_OPEX_BRL"]),
                "Delta_BRL": float(r["NPV_OPEX_BRL"] - base_map[sys_name]),
            })
    return pd.DataFrame(rows)


def tornado_analysis(
    systems: List[VendorSystem],
    cfg: OpexConfig,
    factors: Optional[List[str]] = None,
    pct_change: float = 0.20
) -> pd.DataFrame:
    """
    Retorna dataframe pronto para tornado: impacto absoluto no NPV por fator.
    """
    if factors is None:
        factors = [
            "tech_rate_brl_per_h",
            "eng_rate_brl_per_h",
            "vehicle_cost_brl_per_km",
            "corrective_visits_per_year",
            "corrective_material_brl_per_visit",
            "shipping_pm_brl_per_shipment",
            "shipping_corr_brl_per_shipment",
            "shipping_pm_shipments_per_year",
            "shipping_corr_shipments_per_year",
            "risk_pct_opex",
            "overhead_pct_labor",
        ]

    dfs = []
    for f in factors:
        dfs.append(sensitivity_one_factor(systems, cfg, f, pct_change=pct_change))
    out = pd.concat(dfs, ignore_index=True)

    # agrega por sistema e fator
    agg = out.groupby(["Sistema", "Factor"]).agg(
        Down=("Delta_BRL", lambda s: float(s[out.loc[s.index, "Direction"] == "Down"].mean())),
        Up=("Delta_BRL", lambda s: float(s[out.loc[s.index, "Direction"] == "Up"].mean())),
    ).reset_index()
    # magnitude para ordenar
    agg["Impact_abs"] = agg[["Down", "Up"]].abs().max(axis=1)
    return agg.sort_values(["Sistema", "Impact_abs"], ascending=[True, False])


def monte_carlo(
    systems: List[VendorSystem],
    cfg: OpexConfig,
    n: int = 1000,
    seed: int = 42
) -> pd.DataFrame:
    """
    Monte Carlo simples para incertezas de OPEX.
    Retorna dataframe com NPV por iteração e sistema, e delta (2 sistemas) quando aplicável.
    """
    rng = np.random.default_rng(seed)

    # distribuições: triangular (low, mode, high)
    base = cfg
    low = {
        "corrective_visits_per_year": max(0.0, base.corrective_visits_per_year * 0.6),
        "corrective_material_brl_per_visit": max(0.0, base.corrective_material_brl_per_visit * 0.6),
        "vehicle_cost_brl_per_km": max(0.0, base.vehicle_cost_brl_per_km * 0.8),
        "spares_failure_multiplier": max(0.2, base.spares_failure_multiplier * 0.7),
    }
    high = {
        "corrective_visits_per_year": base.corrective_visits_per_year * 1.8,
        "corrective_material_brl_per_visit": base.corrective_material_brl_per_visit * 1.8,
        "vehicle_cost_brl_per_km": base.vehicle_cost_brl_per_km * 1.2,
        "spares_failure_multiplier": base.spares_failure_multiplier * 1.5,
    }


    def _triangular_safe(left: float, mode: float, right: float) -> float:
        """Amostragem triangular robusta (evita erro quando left==right)."""
        try:
            left = float(left)
            mode = float(mode)
            right = float(right)
        except Exception:
            try:
                return float(mode)
            except Exception:
                return 0.0

        # Se qualquer parâmetro for não-finito, cai no modo
        if not np.isfinite(left) or not np.isfinite(mode) or not np.isfinite(right):
            return float(mode) if np.isfinite(mode) else 0.0

        # Ordena limites (por segurança)
        if right < left:
            left, right = right, left

        # Garante que mode está dentro do intervalo
        if mode < left:
            mode = left
        elif mode > right:
            mode = right

        # Distribuição degenerada (sem incerteza)
        if abs(right - left) < 1e-12:
            return float(mode)

        return float(rng.triangular(left, mode, right))

    rows = []
    for i in range(n):
        cfg_i = OpexConfig(**base.__dict__)

        # sample
        for k in low.keys():
            mode = getattr(base, k)
            v = _triangular_safe(low[k], mode, high[k])
            setattr(cfg_i, k, float(v))

        kpis = compare_vendors(systems, cfg_i)
        for _, r in kpis.iterrows():
            rows.append({
                "iter": i,
                "Sistema": r["Sistema"],
                "Fornecedor": r["Fornecedor"],
                "NPV_OPEX_BRL": float(r["NPV_OPEX_BRL"]),
                "corrective_visits_per_year": cfg_i.corrective_visits_per_year,
                "corrective_material_brl_per_visit": cfg_i.corrective_material_brl_per_visit,
                "vehicle_cost_brl_per_km": cfg_i.vehicle_cost_brl_per_km,
                "spares_failure_multiplier": cfg_i.spares_failure_multiplier,
            })

    df = pd.DataFrame(rows)
    # delta se houver 2 sistemas selecionados
    systems_sel = df["Sistema"].unique().tolist()
    if len(systems_sel) == 2:
        pivot = df.pivot_table(index="iter", columns="Sistema", values="NPV_OPEX_BRL")
        pivot = pivot.reset_index()
        pivot["Delta_BRL"] = pivot[systems_sel[1]] - pivot[systems_sel[0]]
        pivot["P_system_1_cheaper"] = (pivot["Delta_BRL"] > 0).astype(int)
    return df
