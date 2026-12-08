from pathlib import Path
import pandas as pd

# ==========================================================
# CONFIGURAÇÕES
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent.parent

ARQUIVO_EXCEL = (
    BASE_DIR
    / "data"
    / "ControlePlano_2026.xlsx"
)

OUTPUT_DIR = (
    BASE_DIR
    / "output"
)

OUTPUT_DIR.mkdir(
    exist_ok=True
)

# ==========================================================
# FUNÇÕES
# ==========================================================

def formatar_mm(valor):

    return (
        f"R$ {abs(valor)/1_000_000:.1f} MM"
    )


def formatar_data(valor):

    if pd.isna(valor):
        return ""

    try:

        return (
            pd.to_datetime(valor)
            .strftime("%d/%m/%Y")
        )

    except Exception:

        return str(valor)

# ==========================================================
# LEITURA
# ==========================================================

df = pd.read_excel(
    ARQUIVO_EXCEL
)

df["TP"] = (
    df["TP"]
    .astype(str)
    .str.strip()
)

# Ajuste gerencial

df.loc[
    df["TP"] == "Actual",
    "Total"
] *= -1

# ==========================================================
# PIVOT TABLE
# ==========================================================

tabela = df.pivot_table(
    index="Pacote",
    columns="TP",
    values="Total",
    aggfunc="sum",
    fill_value=0
)

# ==========================================================
# KPI FINANCEIRO
# ==========================================================

tabela["Variance"] = (
    tabela["Actual"]
    - tabela["Budget"]
)

tabela["Variance %"] = (
    tabela["Variance"]
    / tabela["Budget"]
    * 100
)

# ==========================================================
# KPIS GERAIS
# ==========================================================

budget_total = (
    df[df["TP"] == "Budget"]
    ["Total"]
    .sum()
)

actual_total = (
    df[df["TP"] == "Actual"]
    ["Total"]
    .sum()
)

forecast_total = (
    df[df["TP"] == "Forecast"]
    ["Total"]
    .sum()
)

budget_consumption = (
    actual_total
    / budget_total
    * 100
)

# ==========================================================
# PRINCIPAIS DESVIOS
# ==========================================================

maior_economia_nome = (
    tabela["Variance"]
    .idxmin()
)

maior_economia = (
    tabela.loc[
        maior_economia_nome
    ]
)

maior_estouro_nome = (
    tabela["Variance"]
    .idxmax()
)

maior_estouro = (
    tabela.loc[
        maior_estouro_nome
    ]
)

# ==========================================================
# TOP 3 ECONOMIAS
# ==========================================================

top_economias = (
    tabela
    .sort_values(
        "Variance"
    )
    .head(3)
)

# ==========================================================
# PLANO DE AÇÃO
# ==========================================================

acoes = df[
    df["Justificativa"]
    .notna()
].copy()

colunas_necessarias = [
    "Pacote",
    "Prioridade",
    "Justificativa",
    "Plano de ação",
    "Responsável ação",
    "Prazo ação"
]

acoes = acoes[
    colunas_necessarias
]

acoes = (
    acoes
    .drop_duplicates()
)

# ==========================================================
# ORDENAÇÃO PRIORIDADE
# ==========================================================

ordem_prioridade = {
    "Alta": 1,
    "Média": 2,
    "Media": 2,
    "Baixa": 3
}

acoes["Prioridade Ordem"] = (
    acoes["Prioridade"]
    .map(ordem_prioridade)
)

acoes = (
    acoes
    .sort_values(
        "Prioridade Ordem"
    )
)

# ==========================================================
# TEXTO EXECUTIVO
# ==========================================================

texto = f"""
==================================================
EXECUTIVE INSIGHTS
==================================================

KEY MESSAGE

O consumo acumulado do orçamento
está em {budget_consumption:.1f}%.

As principais oportunidades estão
concentradas em Programas Ambientais
e Despesas Legais.

==================================================
MAIOR ECONOMIA
==================================================

Pacote:
{maior_economia_nome}

Impacto:
{formatar_mm(maior_economia['Variance'])}

Variação:
{maior_economia['Variance %']:.1f}%

==================================================
MAIOR ESTOURO
==================================================

Pacote:
{maior_estouro_nome}

Impacto:
{formatar_mm(maior_estouro['Variance'])}

Variação:
{maior_estouro['Variance %']:.1f}%

==================================================
RESUMO FINANCEIRO
==================================================

Budget:
R$ {budget_total:,.0f}

Actual:
R$ {actual_total:,.0f}

Forecast:
R$ {forecast_total:,.0f}

Budget Consumption:
{budget_consumption:.1f}%

==================================================
TOP ECONOMIAS
==================================================
"""

for pacote in top_economias.index:

    texto += (
        f"\n• {pacote}"
        f" ({formatar_mm(top_economias.loc[pacote,'Variance'])})"
    )

texto += """



==================================================
ACTION PLAN
==================================================
"""

# ==========================================================
# AÇÕES
# ==========================================================

for _, row in acoes.iterrows():

    prioridade = str(
        row["Prioridade"]
    )

    if prioridade == "Alta":

        icone = "🔴"

    elif prioridade in [
        "Média",
        "Media"
    ]:

        icone = "🟠"

    else:

        icone = "🟢"

    prazo = formatar_data(
        row["Prazo ação"]
    )

    texto += f"""

{icone} PRIORIDADE {prioridade.upper()}

PACOTE:
{row['Pacote']}

JUSTIFICATIVA:
{row['Justificativa']}

PLANO DE AÇÃO:
{row['Plano de ação']}

RESPONSÁVEL:
{row['Responsável ação']}

PRAZO:
{prazo}

--------------------------------------------------
"""

# ==========================================================
# EXPORTA TXT
# ==========================================================

arquivo_txt = (
    OUTPUT_DIR
    / "executive_insights.txt"
)

with open(
    arquivo_txt,
    "w",
    encoding="utf-8"
) as arquivo:

    arquivo.write(
        texto
    )

# ==========================================================
# EXPORTA DATASET
# ==========================================================

tabela.to_excel(
    OUTPUT_DIR
    / "insights_dataset.xlsx"
)

acoes.to_excel(
    OUTPUT_DIR
    / "action_plan.xlsx",
    index=False
)

# ==========================================================
# CONSOLE
# ==========================================================

print(
    "\nEXECUTIVE INSIGHTS GERADO COM SUCESSO!\n"
)

print(
    "Arquivos criados:"
)

print(
    OUTPUT_DIR / "executive_insights.txt"
)

print(
    OUTPUT_DIR / "insights_dataset.xlsx"
)

print(
    OUTPUT_DIR / "action_plan.xlsx"
)