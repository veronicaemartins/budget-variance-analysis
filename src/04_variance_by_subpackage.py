import pandas as pd

arquivo = "data/ControlePlano_2026.xlsx"

df = pd.read_excel(arquivo)

# Ajustando Actual para visão gerencial

df.loc[df["TP"] == "Actual", "Total"] = (
    df.loc[df["TP"] == "Actual", "Total"] * -1
)

tabela = (
    df.pivot_table(
        index="Subpacote",
        columns="TP",
        values="Total",
        aggfunc="sum"
    )
)

tabela["Variance"] = (
    tabela["Actual"]
    - tabela["Budget"]
)

tabela["Variance %"] = (
    tabela["Variance"]
    / tabela["Budget"]
) * 100

tabela = tabela.sort_values(
    "Variance"
)

print(tabela)