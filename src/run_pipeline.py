from datetime import datetime
from pathlib import Path
import shutil
import subprocess
import sys
import time


# ============================================================
# 1. CAMINHOS DO PROJETO
# ============================================================

PASTA_SRC = Path(__file__).resolve().parent
PASTA_PROJETO = PASTA_SRC.parent

PASTA_DATA = PASTA_PROJETO / "data"
PASTA_OUTPUT = PASTA_PROJETO / "output"

ARQUIVO_EXCEL = (
    PASTA_DATA
    / "ControlePlano_2026_sample.xlsx"
)

ARQUIVO_POWERPOINT = (
    PASTA_OUTPUT
    / "executive_deck_premium_v2.pptx"
)

ARQUIVO_LOG = (
    PASTA_OUTPUT
    / "pipeline_log.txt"
)


# ============================================================
# 2. ARQUIVOS DO PIPELINE
# ============================================================

ETAPAS_PYTHON = [
    {
        "numero": 1,
        "nome": "Gráfico de Variância",
        "arquivo": PASTA_SRC / "06_variance_chart.py",
    },
    {
        "numero": 2,
        "nome": "Gráfico Budget vs Actual",
        "arquivo": PASTA_SRC / "07_budget_vs_actual.py",
    },
    {
        "numero": 3,
        "nome": "Insights Executivos",
        "arquivo": PASTA_SRC / "08_generate_insights.py",
    },
    {
        "numero": 4,
        "nome": "Resumo Executivo",
        "arquivo": PASTA_SRC / "09_executive_summary.py",
    },
]

ETAPA_POWERPOINT = {
    "numero": 5,
    "nome": "PowerPoint Premium V2",
    "arquivo": (
        PASTA_SRC
        / "10_ppt_generator_premium_v2.js"
    ),
}


# ============================================================
# 3. CONFIGURAÇÕES
# ============================================================

PARAR_EM_CASO_DE_ERRO = True

ARQUIVOS_ESPERADOS = [
    PASTA_OUTPUT / "variance_chart.png",
    PASTA_OUTPUT / "budget_vs_actual.png",
    PASTA_OUTPUT / "executive_insights.txt",
    PASTA_OUTPUT / "insights_dataset.xlsx",
    PASTA_OUTPUT / "action_plan.xlsx",
    PASTA_OUTPUT / "executive_summary.xlsx",
    ARQUIVO_POWERPOINT,
]


# ============================================================
# 4. FUNÇÕES AUXILIARES
# ============================================================

def linha(separador="=", tamanho=68):
    """
    Exibe uma linha para organizar a saída do terminal.
    """

    print(separador * tamanho)


def registrar_log(mensagem):
    """
    Escreve uma mensagem no arquivo de log.
    """

    horario = datetime.now().strftime(
        "%d/%m/%Y %H:%M:%S"
    )

    with open(
        ARQUIVO_LOG,
        "a",
        encoding="utf-8"
    ) as arquivo:

        arquivo.write(
            f"[{horario}] {mensagem}\n"
        )


def validar_arquivo(caminho, descricao):
    """
    Confirma se um arquivo necessário existe.
    """

    if caminho.exists():
        return True

    print()
    print(
        f"ERRO: {descricao} não encontrado."
    )

    print(
        f"Caminho esperado: {caminho}"
    )

    registrar_log(
        f"ERRO: {descricao} não encontrado: "
        f"{caminho}"
    )

    return False


def localizar_node():
    """
    Localiza o executável do Node.js instalado.
    """

    node = shutil.which("node")

    if node:
        return node

    node_windows = Path(
        r"C:\Program Files\nodejs\node.exe"
    )

    if node_windows.exists():
        return str(node_windows)

    return None


def executar_comando(
    comando,
    nome_etapa,
    arquivo_etapa
):
    """
    Executa uma etapa e interrompe o pipeline
    caso ocorra um erro.
    """

    print()
    linha("-")

    print(
        f"Executando: {nome_etapa}"
    )

    print(
        f"Arquivo: {arquivo_etapa.name}"
    )

    linha("-")

    registrar_log(
        f"INÍCIO: {nome_etapa}"
    )

    inicio = time.perf_counter()

    try:

        resultado = subprocess.run(
            comando,
            cwd=PASTA_PROJETO,
            check=False
        )

        duracao = (
            time.perf_counter()
            - inicio
        )

        if resultado.returncode == 0:

            print()
            print(
                f"OK: {nome_etapa}"
            )

            print(
                f"Tempo: {duracao:.1f} segundos"
            )

            registrar_log(
                f"SUCESSO: {nome_etapa} "
                f"({duracao:.1f} segundos)"
            )

            return True

        print()
        print(
            f"ERRO na etapa: {nome_etapa}"
        )

        print(
            "Consulte as mensagens exibidas "
            "acima no terminal."
        )

        registrar_log(
            f"ERRO: {nome_etapa} | "
            f"Código: {resultado.returncode}"
        )

        return False

    except Exception as erro:

        print()
        print(
            f"ERRO inesperado em {nome_etapa}:"
        )

        print(erro)

        registrar_log(
            f"ERRO INESPERADO: "
            f"{nome_etapa} | {erro}"
        )

        return False


def validar_outputs():
    """
    Verifica se todos os arquivos finais
    foram realmente gerados.
    """

    print()
    linha()

    print(
        "VALIDAÇÃO DOS ARQUIVOS GERADOS"
    )

    linha()

    arquivos_ok = True

    for arquivo in ARQUIVOS_ESPERADOS:

        if arquivo.exists():

            tamanho_kb = (
                arquivo.stat().st_size
                / 1024
            )

            print(
                f"OK  {arquivo.name} "
                f"({tamanho_kb:,.1f} KB)"
            )

        else:

            print(
                f"ERRO  {arquivo.name} "
                f"não foi encontrado"
            )

            arquivos_ok = False

    return arquivos_ok


# ============================================================
# 5. PIPELINE PRINCIPAL
# ============================================================

def executar_pipeline():
    """
    Executa o pipeline completo do projeto.
    """

    inicio_pipeline = time.perf_counter()

    PASTA_OUTPUT.mkdir(
        exist_ok=True
    )

    # Reinicia o arquivo de log
    with open(
        ARQUIVO_LOG,
        "w",
        encoding="utf-8"
    ) as arquivo:

        arquivo.write(
            "LOG DO PIPELINE\n"
        )

        arquivo.write(
            "=" * 68
        )

        arquivo.write("\n")

    print()
    linha()

    print(
        "BUDGET VARIANCE ANALYSIS"
    )

    print(
        "PIPELINE AUTOMÁTICO"
    )

    linha()

    print(
        "Data e hora:"
    )

    print(
        datetime.now().strftime(
            "%d/%m/%Y %H:%M:%S"
        )
    )

    print()
    print(
        f"Projeto: {PASTA_PROJETO}"
    )

    print(
        f"Python: {sys.executable}"
    )

    registrar_log(
        "Pipeline iniciado"
    )

    # ========================================================
    # VALIDAR ARQUIVO EXCEL
    # ========================================================

    if not validar_arquivo(
        ARQUIVO_EXCEL,
        "Arquivo Excel de entrada"
    ):

        print()
        print(
            "Pipeline interrompido."
        )

        return False

    print()
    print(
        f"Excel encontrado: "
        f"{ARQUIVO_EXCEL.name}"
    )

    # ========================================================
    # VALIDAR SCRIPTS PYTHON
    # ========================================================

    for etapa in ETAPAS_PYTHON:

        if not validar_arquivo(
            etapa["arquivo"],
            etapa["nome"]
        ):

            print()
            print(
                "Pipeline interrompido."
            )

            return False

    # ========================================================
    # EXECUTAR SCRIPTS PYTHON
    # ========================================================

    for etapa in ETAPAS_PYTHON:

        sucesso = executar_comando(
            comando=[
                sys.executable,
                str(etapa["arquivo"])
            ],
            nome_etapa=(
                f"Etapa {etapa['numero']}/5 - "
                f"{etapa['nome']}"
            ),
            arquivo_etapa=etapa["arquivo"]
        )

        if (
            not sucesso
            and PARAR_EM_CASO_DE_ERRO
        ):

            print()
            print(
                "Pipeline interrompido porque "
                "uma etapa apresentou erro."
            )

            registrar_log(
                "Pipeline interrompido"
            )

            return False

    # ========================================================
    # VALIDAR NODE.JS
    # ========================================================

    node = localizar_node()

    if not node:

        print()
        print(
            "ERRO: Node.js não encontrado."
        )

        print(
            "Confirme a instalação executando:"
        )

        print(
            "node --version"
        )

        registrar_log(
            "ERRO: Node.js não encontrado"
        )

        return False

    print()
    print(
        f"Node.js encontrado: {node}"
    )

    # ========================================================
    # VALIDAR SCRIPT POWERPOINT
    # ========================================================

    if not validar_arquivo(
        ETAPA_POWERPOINT["arquivo"],
        ETAPA_POWERPOINT["nome"]
    ):

        print()
        print(
            "Pipeline interrompido."
        )

        return False

    # ========================================================
    # EXECUTAR POWERPOINT
    # ========================================================

    sucesso = executar_comando(
        comando=[
            node,
            str(
                ETAPA_POWERPOINT["arquivo"]
            )
        ],
        nome_etapa=(
            f"Etapa "
            f"{ETAPA_POWERPOINT['numero']}/5 - "
            f"{ETAPA_POWERPOINT['nome']}"
        ),
        arquivo_etapa=(
            ETAPA_POWERPOINT["arquivo"]
        )
    )

    if not sucesso:

        print()
        print(
            "Pipeline interrompido na "
            "geração do PowerPoint."
        )

        return False

    # ========================================================
    # VALIDAR RESULTADOS
    # ========================================================

    arquivos_ok = validar_outputs()

    duracao_total = (
        time.perf_counter()
        - inicio_pipeline
    )

    print()
    linha()

    if arquivos_ok:

        print(
            "PIPELINE CONCLUÍDO COM SUCESSO!"
        )

        print()

        print(
            "PowerPoint final:"
        )

        print(
            ARQUIVO_POWERPOINT
        )

        print()

        print(
            f"Tempo total: "
            f"{duracao_total:.1f} segundos"
        )

        registrar_log(
            "Pipeline concluído com sucesso "
            f"em {duracao_total:.1f} segundos"
        )

    else:

        print(
            "PIPELINE CONCLUÍDO COM PENDÊNCIAS."
        )

        print(
            "Alguns arquivos esperados "
            "não foram encontrados."
        )

        registrar_log(
            "Pipeline concluído com pendências"
        )

    linha()

    return arquivos_ok


# ============================================================
# 6. INÍCIO DO PROGRAMA
# ============================================================

if __name__ == "__main__":

    try:

        pipeline_ok = executar_pipeline()

        if not pipeline_ok:
            sys.exit(1)

    except KeyboardInterrupt:

        print()
        print(
            "Pipeline cancelado pelo usuário."
        )

        registrar_log(
            "Pipeline cancelado pelo usuário"
        )

        sys.exit(1)