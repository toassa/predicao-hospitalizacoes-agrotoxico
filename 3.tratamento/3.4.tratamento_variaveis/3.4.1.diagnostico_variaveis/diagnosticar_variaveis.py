
from pathlib import Path
from datetime import datetime
import pandas as pd
import numpy as np
import logging


# ============================================================
# CONFIGURAÇÕES
# ============================================================

DIRETORIO_SCRIPT = Path(__file__).resolve().parent
DIRETORIO_34 = DIRETORIO_SCRIPT.parent.parent
DIRETORIO_TRATAMENTO = DIRETORIO_34.parent

CAMINHO_TREINO = (
    DIRETORIO_TRATAMENTO
    / "3.tratamento"
    / "3.3.remocao_nulos"
    / "base_filtrada"
    / "base_treino_filtrada.csv"
)

CAMINHO_TESTE = (
    DIRETORIO_TRATAMENTO
    / "3.tratamento"
    / "3.3.remocao_nulos"
    / "base_filtrada"
    / "base_teste_filtrada.csv"
)

DIRETORIO_RESULTADOS = DIRETORIO_SCRIPT / "resultados"
DIRETORIO_LOGS = DIRETORIO_SCRIPT / "logs"

ARQUIVO_SAIDA = (
    DIRETORIO_RESULTADOS / "diagnostico_variaveis.csv"
)

ALVO = "HOSPITAL"
SEPARADOR = ";"
LIMITE_CATEGORIAS = 30


# ============================================================
# CLASSIFICAÇÕES DISPONÍVEIS
# ============================================================

CLASSIFICACOES = [
    "numerica_continua",
    "numerica_discreta",
    "categorica_nominal",
    "categorica_ordinal",
    "binaria",
    "identificador",
    "data",
    "texto"
]

CATEGORIAS_DISPONIVEIS = " | ".join(CLASSIFICACOES)


# ============================================================
# CRIAÇÃO DOS DIRETÓRIOS E LOG
# ============================================================

DIRETORIO_RESULTADOS.mkdir(parents=True, exist_ok=True)
DIRETORIO_LOGS.mkdir(parents=True, exist_ok=True)

nome_log = (
    "log_diagnostico_"
    + datetime.now().strftime("%Y%m%d_%H%M%S")
    + ".txt"
)

logging.basicConfig(
    filename=DIRETORIO_LOGS / nome_log,
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)

console = logging.StreamHandler()
console.setLevel(logging.INFO)
logging.getLogger().addHandler(console)


# ============================================================
# LEITURA DAS BASES
# ============================================================

def carregar_base(caminho):

    if not caminho.exists():
        raise FileNotFoundError(
            f"Arquivo não encontrado: {caminho}"
        )

    for encoding in ["utf-8-sig", "latin-1"]:

        try:
            return pd.read_csv(
                caminho,
                sep=SEPARADOR,
                encoding=encoding,
                low_memory=False
            )

        except UnicodeDecodeError:
            continue

    raise ValueError(
        f"Não foi possível ler o arquivo: {caminho}"
    )


logging.info("Iniciando diagnóstico das variáveis.")

treino = carregar_base(CAMINHO_TREINO)
teste = carregar_base(CAMINHO_TESTE)

logging.info(f"Registros de treino: {len(treino)}")
logging.info(f"Registros de teste: {len(teste)}")

if ALVO not in treino.columns:
    raise ValueError(
        f"Variável-alvo {ALVO} não encontrada."
    )

if set(treino.columns) != set(teste.columns):
    raise ValueError(
        "As colunas das bases de treino e teste são diferentes."
    )


# ============================================================
# DIAGNÓSTICO DAS VARIÁVEIS
# ============================================================

resultados = []

for coluna in treino.columns:

    serie = treino[coluna]

    total = len(serie)
    ausentes = int(serie.isna().sum())

    quantidade_distintos = int(
        serie.nunique(dropna=True)
    )

    if pd.api.types.is_bool_dtype(serie):
        tipo_dado = "booleano"

    elif pd.api.types.is_numeric_dtype(serie):
        tipo_dado = "numérico"

    elif pd.api.types.is_datetime64_any_dtype(serie):
        tipo_dado = "data"

    else:
        tipo_dado = "texto/objeto"

    registro = {
        "variavel": coluna,
        "tipo_dado": tipo_dado,
        "classificacao": "",
        "categorias_disponiveis": CATEGORIAS_DISPONIVEIS,
        "total_registros": total,
        "valores_ausentes": ausentes,
        "percentual_ausentes": round(
            ausentes / total * 100, 2
        ) if total else 0,
        "valores_distintos": quantidade_distintos,
        "valores_observados": str(
            serie.dropna().unique()[:10].tolist()
        ),
        "minimo": None,
        "maximo": None,
        "media": None,
        "mediana": None,
        "desvio_padrao": None,
        "percentil_1": None,
        "percentil_25": None,
        "percentil_75": None,
        "percentil_99": None,
        "assimetria": None,
        "distribuicao": None
    }

    # Estatísticas descritivas para colunas numéricas.
    if pd.api.types.is_numeric_dtype(serie):

        registro.update({
            "minimo": serie.min(),
            "maximo": serie.max(),
            "media": round(serie.mean(), 4),
            "mediana": serie.median(),
            "desvio_padrao": round(serie.std(), 4),
            "percentil_1": serie.quantile(0.01),
            "percentil_25": serie.quantile(0.25),
            "percentil_75": serie.quantile(0.75),
            "percentil_99": serie.quantile(0.99),
            "assimetria": round(serie.skew(), 4)
            if quantidade_distintos > 2 else None
        })

    # Distribuição dos valores.
    if quantidade_distintos <= LIMITE_CATEGORIAS:

        frequencias = serie.value_counts(
            dropna=False
        )

        distribuicao = []

        for valor, quantidade in frequencias.items():

            nome_valor = (
                "AUSENTE"
                if pd.isna(valor)
                else str(valor)
            )

            percentual = quantidade / total * 100

            distribuicao.append(
                f"{nome_valor}: {quantidade} "
                f"({percentual:.2f}%)"
            )

        registro["distribuicao"] = " | ".join(
            distribuicao
        )

    else:
        registro["distribuicao"] = (
            "Mais de 30 categorias. "
            "Consultar valores observados."
        )

    # Identificação do alvo.
    if coluna == ALVO:
        registro["classificacao"] = "alvo"

    resultados.append(registro)


# ============================================================
# GERAÇÃO DO RELATÓRIO
# ============================================================

relatorio = pd.DataFrame(resultados)

relatorio.to_csv(
    ARQUIVO_SAIDA,
    sep=SEPARADOR,
    index=False,
    encoding="utf-8-sig"
)


# ============================================================
# RESUMO
# ============================================================

logging.info("Diagnóstico concluído.")

logging.info(
    f"Total de variáveis analisadas: {len(treino.columns)}"
)

logging.info(
    f"Relatório gerado em: {ARQUIVO_SAIDA}"
)

logging.info("Execução finalizada com sucesso.")
