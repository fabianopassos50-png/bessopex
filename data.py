
"""
Data layer – Propostas + O&M (CATL x Sungrow)
============================================

Este arquivo consolida:
- Base instalada e tamanhos conforme propostas técnicas
- Curvas (SOH, RTE, energia útil) quando disponíveis
- Matriz inicial de manutenção (tarefas recorrentes e eventos)
- Lista inicial de spare parts (estoque e taxa de falha)

Fontes (documentos do cliente)
------------------------------
- CATL AC Technical Proposal (COMERC / MICROPOWER) – 2025-11-12
- Sungrow Technical Proposal PowerTitan 2.0 (Comerc) – 2025-09-26
- Planilha interna: Plano_O&M_Spares_CATL_EnerX_proxy_TenerS_150.xlsx (proxy de plano de manutenção)

IMPORTANTE
----------
- Frequências CATL (EnerX proxy) são baseadas na planilha.
- HH e preços unitários (consumíveis/spares) são parametrizáveis e, quando não fornecidos,
  são valores de referência (Assumidos) a serem refinados por contrato/cotações.

"""

from __future__ import annotations

from typing import Dict, List

from model import TaskRecurring, TaskEvent, SparePartItem, VendorSystem


# -----------------------------------------------------------------------------
# Rótulos (para UI) – padronização em português
# -----------------------------------------------------------------------------
CONSUMABLE_LABELS_PT: Dict[str, str] = {
    "filter_hvac": "Filtro do HVAC (ar)",
    "filter_liquid_cooling": "Filtro do resfriamento líquido",
    "coolant_liter": "Fluido de arrefecimento (coolant) – litro",
    "fire_detector": "Detector de fumaça (FSS)",
    "heat_detector": "Detector de temperatura (FSS)",
    "gas_detector": "Detector de gás inflamável (FSS)",
    "aerosol_canister": "Canister / gerador de aerossol (supressão)",
    "misc_cleaning": "Materiais de limpeza (panos/álcool/EPIs)",
    "paint_touchup_liter": "Tinta / primer / retoque – litro",
    "door_lock_set": "Kit de fechadura (conjunto)",
    "door_gasket_set": "Kit de borracha/vedação de porta",
    "hinge_kit": "Kit de dobradiças",
    "ups_battery_kit": "Kit de bateria de UPS",
    "hvac_fan": "Ventilador do HVAC (peça)",
    "handle_set": "Kit de maçaneta/manípulo",
    "panel_indicator": "Sinalizador/lâmpada de painel",
    "grease_kg": "Graxa / lubrificante (kg)",
    "cleaning_kit_elec": "Kit de limpeza elétrico (panos/IPA etc.)",
    "labels_kit": "Kit de etiquetas / sinalização",
    "calibration_gas_cylinder": "Cilindro de gás padrão p/ calibração (multi-gases)",
    "vrla_battery_12v_7ah": "Bateria VRLA 12V 7Ah (UPS/FACP)",
    "axial_fan_24v": "Ventilador axial 24V (conjunto)",
    "water_pump_24v": "Bomba d’água 24V (brushless)",
    "pump_seal_kit": "Kit anel de vedação da bomba",
    "water_filter_coolant": "Filtro do circuito água/coolant",
    "dc_contactor_500a": "Contator DC 500A (HV)",
    "gas_sensor_cartridge": "Sensor/cartucho do detector de gás (substituição)",
    "power_supply_24v": "Fonte 24V DC",

}

COST_GROUP_LABELS_PT: Dict[str, str] = {
    "PM_Services_BRL": "Serviços – Preventivas",
    "PM_Consumables_BRL": "Consumíveis – Preventivas",
    "Corrective_Services_BRL": "Serviços – Corretivas",
    "Corrective_Materials_BRL": "Materiais – Corretivas",
    "Travel_BRL": "Deslocamentos / Diárias",
    "Shipping_BRL": "Frete / Envio de peças",
    "Spares_Stock_BRL": "Spare Parts – Estoque inicial",
    "Spares_Replacements_BRL": "Spare Parts – Reposição esperada",
    "Warranty_Extension_BRL": "Extensão de garantia",
    "Overhead_BRL": "Overhead (gestão, backoffice)",
    "Risk_Provision_BRL": "Provisão de riscos",
}


# -----------------------------------------------------------------------------
# CATL – Tamanho e curvas (da proposta)
# -----------------------------------------------------------------------------
# Curvas (anos 0..10) – extraídas do PDF da proposta CATL:
CATL_SOH_0_10 = [100.0, 99.5, 97.2, 95.1, 93.2, 91.5, 89.8, 88.3, 86.8, 85.3, 83.9]
CATL_RTE_0_10 = [85.69, 85.07, 84.74, 84.47, 84.23, 84.02, 83.83, 83.72, 83.61, 83.51, 83.40]

# Usable energy @ POI com augmentation (cenário com 154 contêineres, augment ano 5)
CATL_USABLE_POI_0_10 = [
    868.646, 861.068, 840.508, 822.280, 803.305,
    886.356, 867.505, 851.803, 836.944, 822.492, 806.515
]


# -----------------------------------------------------------------------------
# SUNGROW – Base 40MW/160MWh e escala 5x para 200MW/800MWh (conforme uso no modelo)
# -----------------------------------------------------------------------------
# Curvas (anos 0..10) – tabela 11-1 @ POM (com consumo auxiliar) para 40MW/160MWh
SUNGROW_USABLE_POM_40MW_0_10 = [
    160.353, 152.276, 148.021, 144.557, 141.524,
    138.776, 136.236, 133.856, 131.606, 129.462, 127.410
]
SUNGROW_RTE_0_10 = [88.29, 87.63, 87.57, 87.51, 86.91, 86.87, 86.82, 86.78, 86.73, 86.69, 85.93]
SUNGROW_SOH_0_10 = [100.00, 95.03, 92.40, 90.27, 88.40, 86.71, 85.15, 83.68, 82.29, 80.97, 79.71]

SCALE_200MW = 5.0
SUNGROW_USABLE_POM_200MW_0_10 = [v * SCALE_200MW for v in SUNGROW_USABLE_POM_40MW_0_10]


# -----------------------------------------------------------------------------
# Matriz de O&M – CATL (frequências confirmadas por planilha EnerX proxy)
# -----------------------------------------------------------------------------
CATL_TASKS_RECURRING: List[TaskRecurring] = [
    TaskRecurring(
        name="CATL – Limpeza trimestral do chiller / entradas de ar",
        level="container",
        frequency_per_year=4.0,  # trimestral
        hours_tech_per_unit=2.5,  # HH: ajustável (placeholder)
        hours_eng_per_unit=0.1,
        consumables_per_unit={"misc_cleaning": 1.0},
        notes="Limpeza do chiller / radiador / entradas de ar (EnerX proxy).",
        source="Confirmado (freq) / Assumido (HH)",
    ),
    TaskRecurring(
        name="CATL – Inspeção semestral (FSS / ventilação / chiller)",
        level="container",
        frequency_per_year=2.0,  # semestral
        hours_tech_per_unit=1.2,
        hours_eng_per_unit=0.2,
        consumables_per_unit={
            "filter_hvac": 0.5,  # assumido (1 filtro/ano)
            "filter_liquid_cooling": 0.5,
        },
        notes="Inspeção semestral (FSS, ventilação/filtro, chiller) (EnerX proxy).",
        source="Confirmado (freq) / Assumido (HH e consumíveis)",
    ),
    TaskRecurring(
        name="CATL – Manutenção anual (testes funcionais)",
        level="container",
        frequency_per_year=1.0,
        hours_tech_per_unit=3.0,
        hours_eng_per_unit=0.5,
        consumables_per_unit={"misc_cleaning": 0.5},
        notes="Testes funcionais anuais (FSS, ventilação, chiller) (EnerX proxy).",
        source="Confirmado (freq) / Assumido (HH)",
    ),
    TaskRecurring(
        name="CATL – Manutenção anual do sistema de baterias",
        level="container",
        frequency_per_year=1.5,
        hours_tech_per_unit=1.5,
        hours_eng_per_unit=0.5,
        consumables_per_unit={},
        notes="Manutenção anual do sistema de baterias (EnerX proxy).",
        source="Confirmado (freq) / Assumido (HH)",
    ),

    # Boas práticas (não no EnerX proxy): inspeção anual do bloco AC/MVS (PCS+Trafo+RMU)
    TaskRecurring(
        name="CATL – Inspeção anual do bloco AC/MVS (PCS + MV)",
        level="mvs",
        frequency_per_year=1.0,
        hours_tech_per_unit=8.0,
        hours_eng_per_unit=1.0,
        consumables_per_unit={},
        notes="Inspeção elétrica anual do skid AC/MVT/switchgear (boa prática).",
        source="Assumido",
    ),
]

CATL_TASKS_EVENTS: List[TaskEvent] = [
    TaskEvent(
        name="CATL – Troca de coolant do TMS (anos 5 e 10)",
        level="container",
        years=[5, 10],
        hours_tech_per_unit=10.0,
        hours_eng_per_unit=0.5,
        consumables_per_unit={"coolant_liter": 40.0},  # EnerX proxy: 40 L por container
        notes="Troca do fluido de arrefecimento (coolant) a cada 5 anos (EnerX proxy).",
        source="Confirmado (freq e qty) / Assumido (HH)",
    ),
    TaskEvent(
        name="CATL – Campanha de pintura e vedação (anos 5 e 10)",
        level="container",
        years=[5, 10],
        hours_tech_per_unit=3.5,
        hours_eng_per_unit=0.3,
        consumables_per_unit={"paint_touchup_liter": 0.3, "door_gasket_set": 0.15},
        notes="Campanha de pintura/vedação para corrosão (boa prática – C4).",
        source="Assumido",
    ),
    TaskEvent(
        name="CATL – Troca de fechaduras e dobradiças (anos 5 e 10)",
        level="container",
        years=[5, 10],
        hours_tech_per_unit=2.0,
        hours_eng_per_unit=0.1,
        consumables_per_unit={"door_lock_set": 0.4, "hinge_kit": 0.25, "handle_set": 0.25},
        notes="Substituição preventiva de itens mecânicos (fechadura, dobradiça, manípulo).",
        source="Assumido",
    ),
    TaskEvent(
        name="CATL – Troca de baterias da UPS do SCC/MVS (anos 4 e 8)",
        level="mvs",
        years=[4, 8],
        hours_tech_per_unit=2.0,
        hours_eng_per_unit=0.5,
        consumables_per_unit={"ups_battery_kit": 1.0},
        notes="Troca preventiva de baterias de UPS do painel/controle (boa prática).",
        source="Assumido",
    ),
]


# -----------------------------------------------------------------------------
# Spare parts – CATL (lista mínima EnerX proxy, com custos e taxas de falha ajustáveis)
# -----------------------------------------------------------------------------
CATL_SPARES: List[SparePartItem] = [
    SparePartItem(
        category="TMS",
        name="Chiller completo",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=1,
        recommended_stock_better=3,
        unit_cost_brl=200_000.0,  # placeholder
        failure_rate_per_year=0.005,
        notes="Unidade OEM; recomendação EnerX proxy (estoque mínimo).",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="FSS",
        name="Detector de fumaça",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=6,
        recommended_stock_better=12,
        unit_cost_brl=1_200.0,
        failure_rate_per_year=0.010,
        notes="EnerX proxy sugere estoque mínimo ~4–8% da frota.",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="FSS",
        name="Detector de temperatura",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=6,
        recommended_stock_better=12,
        unit_cost_brl=1_200.0,
        failure_rate_per_year=0.010,
        notes="Estoque mínimo EnerX proxy.",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="FSS",
        name="Detector de gás",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=5,
        recommended_stock_better=10,
        unit_cost_brl=6_000.0,
        failure_rate_per_year=0.015,
        notes="Dependente de certificação e tipo de gás.",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="FSS",
        name="Canister de aerossol",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=0,      # EnerX proxy não crava; variar por projeto
        recommended_stock_better=0,
        unit_cost_brl=15_000.0,
        failure_rate_per_year=0.005,
        notes="Quantidade por container varia. Placeholder até BOM do FSS.",
        source="Assumido",
    ),
    SparePartItem(
        category="LV/Proteção",
        name="DPS Tipo II (SPD)",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=3,
        recommended_stock_better=5,
        unit_cost_brl=900.0,
        failure_rate_per_year=0.020,
        notes="Sujeito a surtos e condições de rede.",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="Controle",
        name="Master control box",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=1,
        recommended_stock_better=2,
        unit_cost_brl=25_000.0,
        failure_rate_per_year=0.005,
        notes="OEM; sem preço público.",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="Controle",
        name="Sub control box",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=5,
        recommended_stock_better=8,
        unit_cost_brl=18_000.0,
        failure_rate_per_year=0.007,
        notes="Estoque mínimo EnerX proxy.",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="Bateria",
        name="Módulo de bateria",
        level="container",
        installed_per_unit=1,  # proxy (depende do design)
        recommended_stock_min=8,
        recommended_stock_better=24,
        unit_cost_brl=35_000.0,
        failure_rate_per_year=0.002,
        notes="Alto custo – recomendação típica: VMI/OEM + pequena fração local.",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
    SparePartItem(
        category="Enclosure",
        name="Kit vedação (borrachas)",
        level="container",
        installed_per_unit=1,
        recommended_stock_min=3,
        recommended_stock_better=5,
        unit_cost_brl=400.0,
        failure_rate_per_year=0.030,
        notes="Troca por desgaste/UV/poeira (assumido).",
        source="Confirmado (estoque) / Assumido (custo e falha)",
    ),
]


# -----------------------------------------------------------------------------
# Matriz de O&M – SUNGROW (sem plano oficial recebido -> base boas práticas)
# -----------------------------------------------------------------------------
SUNGROW_TASKS_RECURRING: List[TaskRecurring] = [
    TaskRecurring(
        name='Sungrow – Inspeção mensal do sistema de incêndio (FSS)',
        level='container',
        frequency_per_year=12.0,
        hours_tech_per_unit=0.35,
        hours_eng_per_unit=0.0,
        consumables_per_unit={},
        notes='Inspeção mensal do FSS (alarmes/incêndio) – conforme plano O&M.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskRecurring(
        name='Sungrow – Inspeção trimestral do FSS (checklist e testes)',
        level='container',
        frequency_per_year=4.0,
        hours_tech_per_unit=0.6,
        hours_eng_per_unit=0.05,
        consumables_per_unit={'cleaning_kit_elec': 0.25},
        notes='Checklist trimestral do FSS; alocação parcial do kit de limpeza.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskRecurring(
        name='Sungrow – Inspeção semestral operacional (BMS/PCS/medições)',
        level='container',
        frequency_per_year=2.0,
        hours_tech_per_unit=1.0,
        hours_eng_per_unit=0.2,
        consumables_per_unit={},
        notes='Inspeção 6–12 meses (default=6 meses) – conforme plano.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskRecurring(
        name='Sungrow – Manutenção semestral do resfriamento líquido (TMS)',
        level='container',
        frequency_per_year=2.0,
        hours_tech_per_unit=1.2,
        hours_eng_per_unit=0.1,
        consumables_per_unit={'coolant_liter': 1.0},
        notes='Limpeza/inspeção + top-up de coolant (~2 L/ano/contêiner).',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskRecurring(
        name='Sungrow – Inspeção anual elétrica/mecânica e reaperto',
        level='container',
        frequency_per_year=1.0,
        hours_tech_per_unit=1.6,
        hours_eng_per_unit=0.1,
        consumables_per_unit={'grease_kg': 0.05, 'cleaning_kit_elec': 0.75, 'labels_kit': 0.2},
        notes='Rotina anual; inclui graxa, limpeza elétrica e reposição de etiquetas danificadas.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskRecurring(
        name='Sungrow – Calibração anual de detectores de gás (site)',
        level='site',
        frequency_per_year=1.0,
        hours_tech_per_unit=6.0,
        hours_eng_per_unit=1.0,
        consumables_per_unit={'calibration_gas_cylinder': 2.0},
        notes='2 cilindros/ano/site conforme planilha.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskRecurring(
        name='Sungrow – Inspeção anual do MVS (RMU/Trafo/SCC)',
        level='mvs',
        frequency_per_year=1.0,
        hours_tech_per_unit=5.0,
        hours_eng_per_unit=1.0,
        consumables_per_unit={},
        notes='Inspeção elétrica anual de RMU/Trafo/SCC (ajustar com escopo contratual).',
        source='Assumido',
    ),
]

SUNGROW_TASKS_EVENTS: List[TaskEvent] = [
    TaskEvent(
        name='Sungrow – Troca do filtro do circuito água/coolant (bienal)',
        level='container',
        years=[2, 4, 6, 8, 10],
        hours_tech_per_unit=0.4,
        hours_eng_per_unit=0.0,
        consumables_per_unit={'water_filter_coolant': 1.0},
        notes='Plano: troca bienal (170 un nos anos pares).',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskEvent(
        name='Sungrow – Troca do sensor/cartucho do detector de gás (trienal)',
        level='container',
        years=[3, 6, 9],
        hours_tech_per_unit=0.35,
        hours_eng_per_unit=0.0,
        consumables_per_unit={'gas_sensor_cartridge': 1.0},
        notes='Plano: troca a cada 3 anos (170 un).',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskEvent(
        name='Sungrow – Troca de baterias VRLA 12V (UPS/FACP) (a cada 4 anos)',
        level='container',
        years=[4, 8],
        hours_tech_per_unit=0.5,
        hours_eng_per_unit=0.0,
        consumables_per_unit={'vrla_battery_12v_7ah': 2.0},
        notes='Plano: 2 baterias por contêiner nos anos 4 e 8 (340 un).',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskEvent(
        name='Sungrow – Flush completo do coolant (a cada 5 anos)',
        level='container',
        years=[5, 10],
        hours_tech_per_unit=2.5,
        hours_eng_per_unit=0.2,
        consumables_per_unit={'coolant_liter': 120.0},
        notes='Plano: 120 L por contêiner nos anos 5 e 10 (20.400 L).',
        source='Plano O&M Sungrow (xlsx)',
    ),
    TaskEvent(
        name='Sungrow – Substituição preventiva de detectores (fumaça e temperatura) no ano 10',
        level='container',
        years=[10],
        hours_tech_per_unit=0.6,
        hours_eng_per_unit=0.0,
        consumables_per_unit={'fire_detector': 1.0, 'heat_detector': 1.0},
        notes='Plano: 1 detector de fumaça + 1 detector de temperatura por contêiner no ano 10.',
        source='Plano O&M Sungrow (xlsx)',
    ),
]

SUNGROW_SPARES: List[SparePartItem] = [
    SparePartItem(
        category='TMS',
        name='Ventilador axial 24V (TMS)',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=6,
        recommended_stock_better=9,
        unit_cost_brl=600.0,
        failure_rate_per_year=0.023529411764705882,
        notes='Crítico para disponibilidade; manual prevê substituição se dano.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='TMS',
        name='Bomba d’água 24V (TMS)',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=4,
        recommended_stock_better=6,
        unit_cost_brl=438.29,
        failure_rate_per_year=0.011764705882352941,
        notes='Crítico; manual prevê troca do anel de vedação se gotejamento.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='TMS',
        name='Kit anel de vedação da bomba',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=17,
        recommended_stock_better=26,
        unit_cost_brl=50.0,
        failure_rate_per_year=0.011764705882352941,
        notes='Baixo custo; reduz MTTR.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='TMS',
        name='Filtro do circuito água/coolant',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=9,
        recommended_stock_better=14,
        unit_cost_brl=120.0,
        failure_rate_per_year=0.0,
        notes='Para trocas bienais/condicionais; reduz risco de pressão alta.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='FSS',
        name='Detector de fumaça endereçável',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=4,
        recommended_stock_better=6,
        unit_cost_brl=131.9,
        failure_rate_per_year=0.0,
        notes='FSS; inspeção mensal/trimestral.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='FSS',
        name='Detector de temperatura endereçável',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=4,
        recommended_stock_better=6,
        unit_cost_brl=131.9,
        failure_rate_per_year=0.0,
        notes='FSS; inspeção mensal/trimestral.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='FSS',
        name='Sensor/cartucho detector de gás',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=9,
        recommended_stock_better=14,
        unit_cost_brl=600.0,
        failure_rate_per_year=0.0,
        notes='Teste funcional 6 meses; vida útil típica 2-5 anos.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='Auxiliar',
        name='Bateria VRLA 12V 7Ah (UPS/FACP)',
        level='container',
        installed_per_unit=2,
        recommended_stock_min=17,
        recommended_stock_better=26,
        unit_cost_brl=110.0,
        failure_rate_per_year=0.0,
        notes='Backup FACP; trocas a cada ~4 anos.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='Auxiliar',
        name='Fonte 24V DC',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=2,
        recommended_stock_better=3,
        unit_cost_brl=450.0,
        failure_rate_per_year=0.0,
        notes='Para falhas de auxiliar; opcional.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='Elétrica HV',
        name='Contator DC 500A (HV)',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=2,
        recommended_stock_better=3,
        unit_cost_brl=1028.15,
        failure_rate_per_year=0.0058823529411764705,
        notes='Preço em USD na aba Unit_Costs; peça crítica, depende do design.',
        source='Plano O&M Sungrow (xlsx)',
    ),
    SparePartItem(
        category='Estrutural',
        name='Kit de etiquetas / sinalização',
        level='container',
        installed_per_unit=1,
        recommended_stock_min=17,
        recommended_stock_better=26,
        unit_cost_brl=15.0,
        failure_rate_per_year=0.0,
        notes='Substituição quando ilegíveis/danificadas.',
        source='Plano O&M Sungrow (xlsx)',
    ),
]


# -----------------------------------------------------------------------------
# Sistemas (CATL 200MW/800MWh; Sungrow 200MW/800MWh (5x))
# -----------------------------------------------------------------------------
CATL_TENERS_200MW = VendorSystem(
    vendor="CATL",
    system_name="CATL TenerS – 200MW / 800MWh",
    containers=154,
    blocks=26,  # 25+1 PCS skids (proxy)
    mvs=26,
    power_mw=200.0,
    energy_mwh_ac_y0=868.646,
    dc_energy_mwh_bol=926.618,
    soh_curve=CATL_SOH_0_10,
    rte_curve=CATL_RTE_0_10,
    usable_energy_curve_mwh=CATL_USABLE_POI_0_10,
    tasks_recurring=CATL_TASKS_RECURRING,
    tasks_events=CATL_TASKS_EVENTS,
    spare_parts=CATL_SPARES,
)

# Cenário proxy com 150 contêineres (para casar com planilha EnerX 150)
CATL_TENERS_150_PROXY = VendorSystem(
    vendor="CATL",
    system_name="CATL TenerS (proxy EnerX 150) – 200MW / 800MWh",
    containers=150,
    blocks=25,
    mvs=25,
    power_mw=200.0,
    energy_mwh_ac_y0=846.083,  # valor de outro cenário no PDF (aprox)
    dc_energy_mwh_bol=902.550,
    soh_curve=CATL_SOH_0_10,
    rte_curve=CATL_RTE_0_10,
    usable_energy_curve_mwh=None,
    tasks_recurring=CATL_TASKS_RECURRING,
    tasks_events=CATL_TASKS_EVENTS,
    spare_parts=CATL_SPARES,
)

SUNGROW_PT2_200MW = VendorSystem(
    vendor="Sungrow",
    system_name="Sungrow PowerTitan 2.0 – 200MW / 800MWh",
    containers=int(34 * SCALE_200MW),  # 170
    blocks=int(9 * SCALE_200MW),       # 45
    mvs=int(9 * SCALE_200MW),          # 45
    power_mw=200.0,
    energy_mwh_ac_y0=SUNGROW_USABLE_POM_200MW_0_10[0],  # POM @ year0, proxy
    dc_energy_mwh_bol=170.510 * SCALE_200MW,           # DC installed capacity year0 (proxy)
    soh_curve=SUNGROW_SOH_0_10,
    rte_curve=SUNGROW_RTE_0_10,
    usable_energy_curve_mwh=SUNGROW_USABLE_POM_200MW_0_10,
    tasks_recurring=SUNGROW_TASKS_RECURRING,
    tasks_events=SUNGROW_TASKS_EVENTS,
    spare_parts=SUNGROW_SPARES,
    consumable_price_override_brl={
        "coolant_liter": 27.9,
        "cleaning_kit_elec": 35,
        "grease_kg": 80,
        "vrla_battery_12v_7ah": 110,
        "fire_detector": 131.9,
        "heat_detector": 131.9,
        "gas_detector": 2500,
        "calibration_gas_cylinder": 600,
        "axial_fan_24v": 600,
        "water_pump_24v": 438.29,
        "pump_seal_kit": 50,
        "water_filter_coolant": 120,
        "dc_contactor_500a": 1028.15,
        "labels_kit": 15,
        "gas_sensor_cartridge": 600,
        "power_supply_24v": 450,
    },
)

SYSTEMS: Dict[str, VendorSystem] = {
    CATL_TENERS_200MW.system_name: CATL_TENERS_200MW,
    CATL_TENERS_150_PROXY.system_name: CATL_TENERS_150_PROXY,
    SUNGROW_PT2_200MW.system_name: SUNGROW_PT2_200MW,
}
