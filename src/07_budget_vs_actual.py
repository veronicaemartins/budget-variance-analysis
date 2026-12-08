from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import pandas as pd


# ============================================================
# 1. CAMINHOS DO PROJETO
# ============================================================

pasta_projeto = Path(__file__).resolve().parent.parent
arquivo_entrada = pasta_projeto / "data" / "ControlePlano_2026.xlsx"
pasta_saida = pasta_projeto / "output"
arquivo_saida = pasta_saida / "budget_vs_actual.png"

pasta_saida.mkdir(exist_ok=True)


# ============================================================
# 2. LEITURA DOS DADOS
# ============================================================

df = pd.read_excel(arquivo_entrada)

# Remove espaços extras dos textos
df["TP"] = df["TP"].astype(str).str.strip()
df["Subpacote"] = df["Subpacote"].astype(str).str.strip()

df["Subpacote"] = (
    df["Subpacote"]
    .astype(str)
    .str.strip()
)

df = df[
    ~df["Subpacote"].str.lower().isin(
        ["nan", "none", ""]
    )
]

# Ajusta o Actual para a visão gerencial:
# despesa negativa no relatório contábil passa a positiva
df.loc[df["TP"] == "Actual", "Total"] *= -1


# ============================================================
# 3. CRIAÇÃO DA TABELA
# ============================================================

tabela = df.pivot_table(
    index="Subpacote",
    columns="TP",
    values="Total",
    aggfunc="sum",
    fill_value=0
)

# Garante que as colunas necessárias existem
for coluna in ["Budget", "Actual"]:
    if coluna not in tabela.columns:
        tabela[coluna] = 0

# Percentual do orçamento consumido
tabela["Budget Consumed %"] = (
    tabela["Actual"]
    / tabela["Budget"]
    * 100
)

# Substitui divisões inválidas por zero
tabela["Budget Consumed %"] = (
    tabela["Budget Consumed %"]
    .replace([float("inf"), float("-inf")], 0)
    .fillna(0)
)

# Ordena pelo maior Budget
tabela = tabela.sort_values(
    by="Budget",
    ascending=True
)


# ============================================================
# 4. FUNÇÃO DE FORMATAÇÃO
# ============================================================

def formatar_milhoes(valor):
    """
    Converte valores para uma apresentação executiva.

    Exemplos:
    27.650.000 -> R$ 27,7 MM
    651.801    -> R$ 652 mil
    """

    valor_absoluto = abs(valor)

    if valor_absoluto >= 1_000_000:
        numero = valor / 1_000_000
        texto = f"R$ {numero:,.1f} MM"
    elif valor_absoluto >= 1_000:
        numero = valor / 1_000
        texto = f"R$ {numero:,.0f} mil"
    else:
        texto = f"R$ {valor:,.0f}"

    # Converte padrão americano para brasileiro
    texto = texto.replace(",", "X")
    texto = texto.replace(".", ",")
    texto = texto.replace("X", ".")

    return texto


def formatar_eixo(valor, posicao):
    """
    Mostra os valores do eixo em milhões.
    """

    return f"R$ {valor / 1_000_000:.0f} MM"


# ============================================================
# 5. CONFIGURAÇÃO DO GRÁFICO
# ============================================================

cor_budget = "#17365D"
cor_actual = "#4F81BD"
cor_texto = "#253746"
cor_grid = "#D9E2F3"

fig, ax = plt.subplots(
    figsize=(13.33, 7.5)
)

# Fundo branco
fig.patch.set_facecolor("white")
ax.set_facecolor("white")

# Posições das barras
posicoes = range(len(tabela))
altura_barra = 0.34

# Barras horizontais
barras_budget = ax.barh(
    [posicao + altura_barra / 2 for posicao in posicoes],
    tabela["Budget"],
    height=altura_barra,
    label="Budget",
    color=cor_budget
)

barras_actual = ax.barh(
    [posicao - altura_barra / 2 for posicao in posicoes],
    tabela["Actual"],
    height=altura_barra,
    label="Actual",
    color=cor_actual
)


# ============================================================
# 6. RÓTULOS DAS BARRAS
# ============================================================

rotulos_budget = [
    formatar_milhoes(valor)
    for valor in tabela["Budget"]
]

rotulos_actual = [
    formatar_milhoes(valor)
    for valor in tabela["Actual"]
]

ax.bar_label(
    barras_budget,
    labels=rotulos_budget,
    padding=5,
    fontsize=10,
    color=cor_texto,
    fontweight="semibold"
)

ax.bar_label(
    barras_actual,
    labels=rotulos_actual,
    padding=5,
    fontsize=10,
    color=cor_texto,
    fontweight="semibold"
)


# ============================================================
# 7. NOMES DOS SUBPACOTES
# ============================================================

ax.set_yticks(list(posicoes))
ax.set_yticklabels(
    tabela.index,
    fontsize=11,
    color=cor_texto
)


# ============================================================
# 8. FORMATAÇÃO DO EIXO
# ============================================================

ax.xaxis.set_major_formatter(
    ticker.FuncFormatter(formatar_eixo)
)

ax.tick_params(
    axis="x",
    labelsize=9,
    colors="#667085",
    length=0
)

ax.tick_params(
    axis="y",
    length=0
)

ax.xaxis.grid(
    True,
    linestyle="-",
    linewidth=0.7,
    color=cor_grid,
    alpha=0.65
)

ax.set_axisbelow(True)


# ============================================================
# 9. TÍTULO E SUBTÍTULO
# ============================================================

ax.set_title(
    "Budget vs Actual por Subpacote",
    loc="left",
    fontsize=18,
    fontweight="bold",
    color=cor_texto,
    pad=24
)

ax.text(
    0,
    1.025,
    "Comparação entre o orçamento anual e o valor realizado",
    transform=ax.transAxes,
    fontsize=10.5,
    color="#667085"
)


# ============================================================
# 10. LEGENDA
# ============================================================

ax.legend(
    loc="lower center",
    bbox_to_anchor=(0.5, -0.16),
    ncol=2,
    frameon=False,
    fontsize=10
)


# ============================================================
# 11. REMOVER ELEMENTOS DESNECESSÁRIOS
# ============================================================

ax.set_xlabel("")
ax.set_ylabel("")

ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.spines["left"].set_visible(False)
ax.spines["bottom"].set_visible(False)


# ============================================================
# 12. ESPAÇO ADICIONAL PARA OS RÓTULOS
# ============================================================

maior_valor = max(
    tabela["Budget"].max(),
    tabela["Actual"].max()
)

ax.set_xlim(
    0,
    maior_valor * 1.23
)


# ============================================================
# 13. NOTA DE RODAPÉ
# ============================================================

fig.text(
    0.99,
    0.015,
    "Valores em R$ | Actual ajustado para visão gerencial",
    ha="right",
    fontsize=8,
    color="#7F8C8D"
)


# ============================================================
# 14. SALVAR E EXIBIR
# ============================================================

plt.tight_layout(
    rect=[0.02, 0.06, 0.98, 0.96]
)

plt.savefig(
    arquivo_saida,
    dpi=300,
    bbox_inches="tight",
    facecolor="white"
)

print("Gráfico executivo gerado com sucesso!")
print(f"Arquivo salvo em: {arquivo_saida}")

plt.show()