import pandas as pd

arquivo = "data/ControlePlano_2026.xlsx"

df = pd.read_excel(arquivo)

resultado = (
    df.groupby(["Subpacote", "TP"])
    ["Total"]
    .sum()
    .reset_index()
)

print(resultado)