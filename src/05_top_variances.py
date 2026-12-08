import pandas as pd
from pathlib import Path



arquivo = "data/ControlePlano_2026.xlsx"

df = pd.read_excel(arquivo)

df.loc[df["TP"] == "Actual", "Total"] *= -1

tabela = (
    df.pivot_table(
        index="Subpacote",
        columns="TP",
        values="Total",
        aggfunc="sum"
    ))


tabela["Variance"] = (
    tabela["Actual"]
    - tabela["Budget"]
)

tabela["Variance %"] = (
    tabela["Variance"]
    / tabela["Budget"]
) * 100

tabela["Budget Consumed %"] = (
    tabela["Actual"]
    / tabela["Budget"]
) * 100

tabela = tabela.sort_values(
    "Variance"
)



pasta_saida = Path(__file__).parent.parent / "output"

pasta_saida.mkdir(exist_ok=True)

arquivo_saida = pasta_saida / "variance_analysis.xlsx"

tabela.to_excel(arquivo_saida)

print("ARQUIVO:")
print(__file__)

print()

print("PASTA SAIDA:")
print(pasta_saida)

print(f"Arquivo salvo em: {arquivo_saida}")

print(tabela)