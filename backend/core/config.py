"""Configurações centrais da aplicação de conferência de gabaritos.

Portado do projeto desktop original (config.py), removendo apenas o que
era específico da GUI Tkinter (ex.: caminho de logo/assets).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path


APP_NAME: str = "Conferência de Gabaritos"
APP_VERSION: str = "1.0.0"

# backend/core/config.py -> backend/
BASE_DIR: Path = Path(__file__).resolve().parent.parent
REPORTS_DIR: Path = BASE_DIR / "reports"
LOG_FILE: Path = BASE_DIR / "logs" / "app.log"


class StatusComparacao(str, Enum):
    """Possíveis status de comparação de uma questão."""

    OK = "OK"
    DIVERGENTE = "DIVERGENTE"
    ID_NAO_ENCONTRADO = "ID NÃO ENCONTRADO"
    GABARITO_VAZIO = "GABARITO VAZIO"


class Observacao(str, Enum):
    """Mensagens padronizadas exibidas na coluna 'Observação' do relatório."""

    OK = "Gabarito confere"
    GABARITO_DIFERENTE = "Gabarito diferente"
    NAO_ENCONTRADA_OFICIAL = "Questão não encontrada na planilha oficial"
    NAO_ENCONTRADA_CONFERENCIA = "Questão não encontrada na planilha de conferência"
    CAMPO_VAZIO = "Campo vazio"


# ---------------------------------------------------------------------------
# Detecção automática de colunas
# ---------------------------------------------------------------------------
COLUNAS_ID_ACEITAS: tuple[str, ...] = (
    "id",
    "idquestao",
    "questaoid",
    "codigo",
    "codigoquestao",
    "numeroquestao",
    "cod",
)

COLUNAS_GABARITO_ACEITAS: tuple[str, ...] = (
    "gabarito",
    "resposta",
    "respostacorreta",
    "alternativa",
    "alternativacorreta",
    "gabaritooficial",
    "letra",
)

# Colunas de "aba única com Matéria" (ex.: relatório de inconsistências
# consolidado, ao invés de multi-aba por matéria).
COLUNAS_MATERIA_ACEITAS: tuple[str, ...] = (
    "materia",
    "disciplina",
)

# Quando o arquivo tem MAIS DE UMA coluna de gabarito (ex.: "Gabarito
# Planilha" vs "Gabarito Arquivo"), estas listas permitem priorizar a
# fonte "de verdade" (extraída do arquivo original da questão) sobre o
# que já está na planilha de controle.
COLUNAS_GABARITO_ARQUIVO_ACEITAS: tuple[str, ...] = (
    "gabaritoarquivo",
    "gabaritodoarquivo",
    "respostaarquivo",
)

COLUNAS_GABARITO_PLANILHA_ACEITAS: tuple[str, ...] = (
    "gabaritoplanilha",
    "gabaritodaplanilha",
)

# Colunas opcionais que trazem o "porquê" da extração (ex.: relatório de
# inconsistências do Augusto). Usadas apenas para detectar ambiguidade —
# não entram na comparação de gabarito em si.
COLUNAS_EVIDENCIA_ACEITAS: tuple[str, ...] = ("evidencia",)
COLUNAS_OBSERVACAO_ACEITAS: tuple[str, ...] = ("observacao", "obs")

# Trechos (já normalizados: minúsculos, sem acento) que indicam que a
# extração do gabarito a partir do arquivo fonte foi ambígua/conflitante
# para aquela questão específica — nesses casos, o valor extraído não é
# confiável o suficiente para ser tratado como "verdade" na comparação.
TERMOS_AMBIGUIDADE_EXTRACAO: tuple[str, ...] = (
    "conflitante",
    "nao apresenta uma unica",
    "nao confiavel",
    "nao confirmavel",
    "ambigu",
    "inconclus",
)


EXTENSOES_SUPORTADAS: tuple[str, ...] = (".xlsx", ".xls", ".xlsm")


@dataclass(frozen=True)
class EstiloRelatorio:
    """Paleta de cores e parâmetros visuais do relatório Excel gerado."""

    cor_cabecalho: str = "1F4E78"
    cor_texto_cabecalho: str = "FFFFFF"
    cor_linha_divergente: str = "F8CBCB"
    cor_linha_ok: str = "C6EFCE"
    cor_linha_atencao: str = "FFEB9C"
    largura_maxima_coluna: int = 60
    nome_planilha: str = "Divergencias"


ESTILO_RELATORIO = EstiloRelatorio()


COLUNAS_RELATORIO: tuple[str, ...] = (
    "ID",
    "Gabarito Oficial",
    "Gabarito Conferência",
    "Status",
    "Observação",
)


@dataclass
class ConfiguracaoExecucao:
    """Caminhos de entrada/saída de uma execução de comparação."""

    caminho_gabarito_oficial: Path | None = None
    caminho_planilha_conferencia: Path | None = None
    pasta_saida: Path = field(default_factory=lambda: REPORTS_DIR)
    incluir_apenas_divergencias: bool = True
