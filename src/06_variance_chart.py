from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import pandas as pd


# ============================================================
# 1. CAMINHOS DO PROJETO
# ============================================================

pasta_projeto = Path(__file__).resolve().parent.parent

arquivo_entrada = (
    pasta_projeto
    / "data"
    / "ControlePlano_2026.xlsx"
)

pasta_saida = (
    pasta_projeto
    / "output"
)

arquivo_saida = (
    pasta_saida
    / "variance_chart.png"
)

pasta_saida.mkdir(
    exist_ok=True
)


# ============================================================
# 2. LEITURA DOS DADOS
# ============================================================

df = pd.read_excel(
    arquivo_entrada
)

# Remove espaços extras
df["TP"] = (
    df["TP"]
    .astype(str)
    .str.strip()
)

df["Subpacote"] = (
    df["Subpacote"]
    .astype(str)
    .str.strip()
)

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

# Converte Total para número
df["Total"] = pd.to_numeric(
    df["Total"],
    errors="coerce"
).fillna(0)

# Ajusta o sinal do Actual para visão gerencial
df.loc[
    df["TP"] == "Actual",
    "Total"
] *= -1


# ============================================================
# 3. TABELA DE VARIAÇÃO
# ============================================================

tabela = df.pivot_table(
    index="Subpacote",
    columns="TP",
    values="Total",
    aggfunc="sum",
    fill_value=0
)

# Garante que as colunas existem
for coluna in ["Budget", "Actual", "Forecast"]:
    if coluna not in tabela.columns:
        tabela[coluna] = 0

# Variância absoluta
tabela["Variance"] = (
    tabela["Actual"]
    - tabela["Budget"]
)

# Variância percentual
tabela["Variance %"] = 0.0

mascara_budget = (
    tabela["Budget"] != 0
)

tabela.loc[
    mascara_budget,
    "Variance %"
] = (
    tabela.loc[
        mascara_budget,
        "Variance"
    ]
    / tabela.loc[
        mascara_budget,
        "Budget"
    ]
    * 100
)

# Classificação gerencial
tabela["Status"] = tabela["Variance"].apply(
    lambda valor: (
        "Economia"
        if valor < 0
        else "Estouro"
        if valor > 0
        else "Em linha"
    )
)

# Ordena do maior estouro para a maior economia
# No gráfico horizontal, o último item aparece no topo.
tabela = tabela.sort_values(
    by="Variance",
    ascending=True
)


# ============================================================
# 4. FUNÇÕES DE FORMATAÇÃO
# ============================================================

def formatar_valor(valor):
    """
    Converte o valor para um formato executivo.

    Exemplos:
    -21.509.400 -> -R$ 21,5 MM
       303.010 -> +R$ 303 mil
    """

    sinal = ""

    if valor > 0:
        sinal = "+"
    elif valor < 0:
        sinal = "-"

    valor_absoluto = abs(valor)

    if valor_absoluto >= 1_000_000:
        numero = valor_absoluto / 1_000_000
        texto = f"{sinal}R$ {numero:,.1f} MM"

    elif valor_absoluto >= 1_000:
        numero = valor_absoluto / 1_000
        texto = f"{sinal}R$ {numero:,.0f} mil"

    else:
        texto = f"{sinal}R$ {valor_absoluto:,.0f}"

    # Converte separadores para o padrão brasileiro
    texto = texto.replace(",", "X")
    texto = texto.replace(".", ",")
    texto = texto.replace("X", ".")

    return texto


def formatar_percentual(valor):
    """
    Converte o percentual para o padrão brasileiro.
    """

    texto = f"{valor:+.1f}%"
    return texto.replace(".", ",")


def formatar_eixo(valor, posicao):
    """
    Formata o eixo em R$ milhões.
    """

    if valor == 0:
        return "R$ 0"

    return f"R$ {valor / 1_000_000:.0f} MM"


# ============================================================
# 5. CORES EXECUTIVAS
# ============================================================

cor_economia = "#2E7D32"
cor_estouro = "#C62828"
cor_neutra = "#7F8C8D"

cor_texto = "#253746"
cor_texto_secundario = "#667085"
cor_grid = "#D9E2F3"

cores = tabela["Variance"].apply(
    lambda valor: (
        cor_economia
        if valor < 0
        else cor_estouro
        if valor > 0
        else cor_neutra
    )
)


# ============================================================
# 6. CRIAÇÃO DO GRÁFICO
# ============================================================

fig, ax = plt.subplots(
    figsize=(13.33, 7.5)
)

fig.patch.set_facecolor("white")
ax.set_facecolor("white")

barras = ax.barh(
    tabela.index,
    tabela["Variance"],
    color=cores,
    height=0.58
)


# ============================================================
# 7. LINHA DE REFERÊNCIA
# ============================================================

ax.axvline(
    x=0,
    color="#344054",
    linewidth=1.1,
    alpha=0.85
)


# ============================================================
# 8. RÓTULOS NAS BARRAS
# ============================================================

maior_valor_absoluto = max(
    tabela["Variance"].abs().max(),
    1
)

espacamento_rotulo = (
    maior_valor_absoluto * 0.025
)

for barra, variancia, percentual in zip(
    barras,
    tabela["Variance"],
    tabela["Variance %"]
):
    posicao_y = (
        barra.get_y()
        + barra.get_height() / 2
    )

    texto_valor = (
        f"{formatar_valor(variancia)} "
        f"({formatar_percentual(percentual)})"
    )

    if variancia < 0:
        posicao_x = variancia - espacamento_rotulo
        alinhamento = "right"

    elif variancia > 0:
        posicao_x = variancia + espacamento_rotulo
        alinhamento = "left"

    else:
        posicao_x = espacamento_rotulo
        alinhamento = "left"

    ax.text(
        posicao_x,
        posicao_y,
        texto_valor,
        va="center",
        ha=alinhamento,
        fontsize=10,
        fontweight="semibold",
        color=cor_texto
    )


# ============================================================
# 9. TÍTULO E SUBTÍTULO
# ============================================================

ax.set_title(
    "Variação do Actual em relação ao Budget",
    loc="left",
    fontsize=18,
    fontweight="bold",
    color=cor_texto,
    pad=26
)

ax.text(
    0,
    1.025,
    "Valores negativos representam economia; "
    "valores positivos representam estouro",
    transform=ax.transAxes,
    fontsize=10.5,
    color=cor_texto_secundario
)


# ============================================================
# 10. FORMATAÇÃO DOS EIXOS
# ============================================================

ax.xaxis.set_major_formatter(
    ticker.FuncFormatter(
        formatar_eixo
    )
)

ax.tick_params(
    axis="x",
    labelsize=9,
    colors=cor_texto_secundario,
    length=0
)

ax.tick_params(
    axis="y",
    labelsize=11,
    colors=cor_texto,
    length=0
)

ax.xaxis.grid(
    True,
    color=cor_grid,
    linewidth=0.7,
    alpha=0.65
)

ax.set_axisbelow(True)

ax.set_xlabel("")
ax.set_ylabel("")


# ============================================================
# 11. REMOVER CONTORNOS DESNECESSÁRIOS
# ============================================================

ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.spines["left"].set_visible(False)
ax.spines["bottom"].set_visible(False)


# ============================================================
# 12. ESPAÇO PARA OS RÓTULOS
# ============================================================

menor_variancia = tabela["Variance"].min()
maior_variancia = tabela["Variance"].max()

limite_esquerdo = min(
    menor_variancia * 1.30,
    -maior_valor_absoluto * 0.10
)

limite_direito = max(
    maior_variancia * 1.45,
    maior_valor_absoluto * 0.18
)

ax.set_xlim(
    limite_esquerdo,
    limite_direito
)


# ============================================================
# 13. LEGENDA EXECUTIVA
# ============================================================

fig.text(
    0.08,
    0.035,
    "● Economia",
    color=cor_economia,
    fontsize=9.5,
    fontweight="semibold"
)

fig.text(
    0.17,
    0.035,
    "● Estouro",
    color=cor_estouro,
    fontsize=9.5,
    fontweight="semibold"
)

fig.text(
    0.99,
    0.035,
    "Valores em R$ | Variância = Actual - Budget",
    ha="right",
    fontsize=8.5,
    color=cor_texto_secundario
)


# ============================================================
# 14. SALVAR E EXIBIR
# ============================================================

plt.tight_layout(
    rect=[0.02, 0.07, 0.98, 0.96]
)

plt.savefig(
    arquivo_saida,
    dpi=300,
    bbox_inches="tight",
    facecolor="white"
)

print("Gráfico executivo de variação gerado com sucesso!")
print(f"Arquivo salvo em: {arquivo_saida}")

print()
print("Resumo da análise:")
print(
    tabela[
        [
            "Budget",
            "Actual",
            "Variance",
            "Variance %",
            "Status"
        ]
    ]
)

plt.show()