from pathlib import Path
import pandas as pd

# ==========================
# Arquivos
# ==========================

arquivo = (
    Path(__file__).parent.parent
    / "data"
    / "ControlePlano_2026.xlsx"
)

# ==========================
# Leitura
# ==========================

df = pd.read_excel(arquivo)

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

# ==========================
# KPIs
# ==========================

budget = (
    df[df["TP"] == "Budget"]
    ["Total"]
    .sum()
)

actual = (
    df[df["TP"] == "Actual"]
    ["Total"]
    .sum()
)

forecast = (
    df[df["TP"] == "Forecast"]
    ["Total"]
    .sum()
)

variance = (
    actual
    - budget
)

variance_pct = (
    variance
    / budget
) * 100

consumption = (
    actual
    / budget
) * 100

# ==========================
# Dashboard Dataset
# ==========================

summary = pd.DataFrame({

    "KPI": [

        "Budget",
        "Actual",
        "Forecast",
        "Variance",
        "Budget Consumption %"

    ],

    "Valor": [

        budget,
        actual,
        forecast,
        variance,
        consumption

    ]

})

# ==========================
# Exportação
# ==========================

output = (
    Path(__file__).parent.parent
    / "output"
)

output.mkdir(
    exist_ok=True
)

summary.to_excel(
    output / "executive_summary.xlsx",
    index=False
)

# ==========================
# Console
# ==========================

print()

print("EXECUTIVE SUMMARY")

print("-" * 50)

print(
    f"Budget: R$ {budget:,.0f}"
)

print(
    f"Actual: R$ {actual:,.0f}"
)

print(
    f"Forecast: R$ {forecast:,.0f}"
)

print(
    f"Variance: R$ {variance:,.0f}"
)

print(
    f"Budget Consumption: {consumption:.1f}%"
)

print()

print(
    "Arquivo gerado:"
)

print(
    output / "executive_summary.xlsx"
)