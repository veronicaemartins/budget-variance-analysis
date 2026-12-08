import pandas as pd

arquivo = "data/ControlePlano_2026.xlsx"

df = pd.read_excel(arquivo)

budget = df[df["TP"] == "Budget"]["Total"].sum()
actual = df[df["TP"] == "Actual"]["Total"].sum() *-1
forecast = df[df["TP"] == "Forecast"]["Total"].sum()

budget_consumption = (
    actual / budget
) * 100



print("RESUMO FINANCEIRO")
print("-" * 30)

print(f"Budget   : R$ {budget:,.0f}")
print(f"Actual   : R$ {actual:,.0f}")
print(f"Forecast : R$ {forecast:,.0f}")

variance = actual - budget

variance_pct = (
    variance / budget
) * 100

print()
print("VARIANCE ANALYSIS")
print("-" * 30)

print(f"Variance   : R$ {variance:,.0f}")
print(f"Variance % : {variance_pct:.2f}%")
print(f"Budget Consumido: {budget_consumption:.2f}%"
)