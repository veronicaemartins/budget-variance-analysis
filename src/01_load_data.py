import pandas as pd

arquivo = 'data/ControlePlano_2026.xlsx'
df = pd.read_excel(arquivo)

print(
    df.groupby("TP")["Total"].sum()
)