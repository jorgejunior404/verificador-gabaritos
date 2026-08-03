"""Lógica de comparação entre o Gabarito Oficial e a Planilha de Conferência.

Este módulo é intencionalmente desacoplado de leitura de arquivos (ver
``excel.py``) e de interface gráfica (ver ``gui.py``). Ele recebe apenas
estruturas de dados já extraídas (``QuestaoOrigem``) e devolve os
resultados da comparação (``ResultadoComparacao``) mais um resumo
estatístico (``ResumoComparacao``).

Aplica os seguintes princípios SOLID:
    * **SRP**: cada classe tem uma única responsabilidade (representar uma
      questão, comparar dois gabaritos, orquestrar a comparação em lote).
    * **OCP**: novas regras de comparação podem ser adicionadas criando uma
      nova classe que implemente ``IEstrategiaComparacao``, sem alterar
      ``Comparador``.
    * **DIP**: ``Comparador`` depende da abstração ``IEstrategiaComparacao``,
      não de uma implementação concreta (injeção de dependência).
"""

from __future__ import annotations

import logging
import time
from dataclasses import dataclass, field
from typing import Callable, Protocol, Sequence

from .config import Observacao, StatusComparacao
from .utils import normalizar_gabarito, normalizar_texto

# Callback de progresso: recebe (processados, total).
ProgressoCallback = Callable[[int, int], None]
# Callback de cancelamento: retorna True se o usuário pediu para cancelar.
CancelamentoCallback = Callable[[], bool]


@dataclass(frozen=True)
class QuestaoOrigem:
    """Representa uma questão extraída de uma planilha (oficial ou conferência).

    Attributes:
        id_original: Valor do ID exatamente como veio da planilha (para
            exibição no relatório).
        gabarito_original: Valor do gabarito exatamente como veio da
            planilha (para exibição no relatório).
        id_normalizado: Versão normalizada do ID, usada como chave de
            comparação (ver :func:`utils.normalizar_texto`).
        gabarito_normalizado: Versão normalizada do gabarito, usada na
            comparação (ver :func:`utils.normalizar_gabarito`).
    """

    id_original: str
    gabarito_original: str
    id_normalizado: str = field(init=False)
    gabarito_normalizado: str = field(init=False)

    def __post_init__(self) -> None:
        # object.__setattr__ é necessário pois a dataclass é frozen.
        object.__setattr__(self, "id_normalizado", normalizar_texto(self.id_original))
        object.__setattr__(
            self, "gabarito_normalizado", normalizar_gabarito(self.gabarito_original)
        )


@dataclass(frozen=True)
class ResultadoComparacao:
    """Resultado da comparação de uma única questão.

    Attributes:
        id: Identificador da questão (valor original preferencial).
        gabarito_oficial: Gabarito conforme o arquivo oficial (ou vazio).
        gabarito_conferencia: Gabarito conforme o arquivo de conferência
            (ou vazio).
        status: Status da comparação (ver ``StatusComparacao``).
        observacao: Mensagem explicativa (ver ``Observacao``).
    """

    id: str
    gabarito_oficial: str
    gabarito_conferencia: str
    status: StatusComparacao
    observacao: str


@dataclass
class ResumoComparacao:
    """Estatísticas agregadas de uma execução de comparação.

    Attributes:
        total_questoes: Total de IDs únicos analisados (união dos dois
            arquivos).
        questoes_ok: Quantidade de questões com gabarito idêntico.
        questoes_divergentes: Quantidade de questões com gabarito diferente.
        ids_ausentes: Quantidade de IDs presentes em apenas um dos arquivos.
        gabaritos_vazios: Quantidade de questões com gabarito vazio em pelo
            menos um dos arquivos.
        tempo_execucao_segundos: Tempo total gasto na comparação.
        ids_duplicados_oficial: IDs que apareceram mais de uma vez no
            gabarito oficial (apenas a primeira ocorrência é considerada).
        ids_duplicados_conferencia: Idem, para a planilha de conferência.
    """

    total_questoes: int = 0
    questoes_ok: int = 0
    questoes_divergentes: int = 0
    ids_ausentes: int = 0
    gabaritos_vazios: int = 0
    tempo_execucao_segundos: float = 0.0
    ids_duplicados_oficial: list[str] = field(default_factory=list)
    ids_duplicados_conferencia: list[str] = field(default_factory=list)

    @property
    def percentual_acerto(self) -> float:
        """Percentual de questões OK em relação ao total analisado.

        Returns:
            Percentual (0 a 100) com duas casas decimais. Retorna 0.0 se
            não houver questões.
        """
        if self.total_questoes == 0:
            return 0.0
        return round((self.questoes_ok / self.total_questoes) * 100, 2)


class IEstrategiaComparacao(Protocol):
    """Abstração para uma estratégia de comparação de gabaritos.

    Permite trocar a regra de comparação (ex.: exigir múltiplas respostas
    corretas, permitir margem de tolerância, etc.) sem modificar
    ``Comparador`` (Open/Closed Principle).
    """

    def sao_iguais(self, gabarito_oficial: str, gabarito_conferencia: str) -> bool:
        """Compara dois gabaritos já normalizados.

        Args:
            gabarito_oficial: Gabarito oficial normalizado.
            gabarito_conferencia: Gabarito de conferência normalizado.

        Returns:
            ``True`` se os gabaritos forem considerados equivalentes.
        """
        ...


class EstrategiaComparacaoPadrao:
    """Estratégia padrão: compara os gabaritos normalizados por igualdade exata."""

    def sao_iguais(self, gabarito_oficial: str, gabarito_conferencia: str) -> bool:
        """Compara dois gabaritos normalizados por igualdade simples.

        Args:
            gabarito_oficial: Gabarito oficial normalizado.
            gabarito_conferencia: Gabarito de conferência normalizado.

        Returns:
            ``True`` se forem exatamente iguais.
        """
        return gabarito_oficial == gabarito_conferencia


class ComparacaoCanceladaError(Exception):
    """Exceção lançada quando o usuário cancela a comparação em andamento."""


class Comparador:
    """Orquestra a comparação em lote entre duas coleções de questões.

    Attributes:
        estrategia: Estratégia de comparação injetada (Dependency
            Inversion Principle). Por padrão usa
            :class:`EstrategiaComparacaoPadrao`.
    """

    def __init__(
        self,
        estrategia: IEstrategiaComparacao | None = None,
        logger: logging.Logger | None = None,
    ) -> None:
        """Inicializa o comparador.

        Args:
            estrategia: Estratégia de comparação a ser utilizada. Se
                ``None``, utiliza :class:`EstrategiaComparacaoPadrao`.
            logger: Logger a ser utilizado. Se ``None``, cria um logger
                filho de ``gabarito_app``.
        """
        self.estrategia: IEstrategiaComparacao = estrategia or EstrategiaComparacaoPadrao()
        self._logger = logger or logging.getLogger("gabarito_app.comparador")

    def comparar(
        self,
        oficiais: Sequence[QuestaoOrigem],
        conferencia: Sequence[QuestaoOrigem],
        progresso_callback: ProgressoCallback | None = None,
        cancelamento_callback: CancelamentoCallback | None = None,
    ) -> tuple[list[ResultadoComparacao], ResumoComparacao]:
        """Compara duas coleções de questões e gera o resultado consolidado.

        Args:
            oficiais: Questões extraídas do Gabarito Oficial.
            conferencia: Questões extraídas da Planilha de Conferência.
            progresso_callback: Função chamada periodicamente com
                ``(processados, total)`` para permitir atualização de uma
                barra de progresso sem travar a interface.
            cancelamento_callback: Função que retorna ``True`` quando o
                usuário solicitou o cancelamento da operação. Verificada
                periodicamente durante o processamento.

        Returns:
            Tupla contendo a lista de resultados por questão e o resumo
            estatístico da execução.

        Raises:
            ComparacaoCanceladaError: Se ``cancelamento_callback`` retornar
                ``True`` durante o processamento.
        """
        inicio = time.perf_counter()
        self._logger.info(
            "Iniciando comparação: %d questões oficiais, %d de conferência.",
            len(oficiais),
            len(conferencia),
        )

        mapa_oficial, duplicados_oficial = self._indexar_por_id(oficiais)
        mapa_conferencia, duplicados_conferencia = self._indexar_por_id(conferencia)

        if duplicados_oficial:
            self._logger.warning(
                "IDs duplicados no Gabarito Oficial (mantida 1ª ocorrência): %s",
                duplicados_oficial,
            )
        if duplicados_conferencia:
            self._logger.warning(
                "IDs duplicados na Planilha de Conferência (mantida 1ª ocorrência): %s",
                duplicados_conferencia,
            )

        ids_em_ordem = list(mapa_oficial.keys())
        ids_em_ordem += [
            id_norm for id_norm in mapa_conferencia if id_norm not in mapa_oficial
        ]

        total = len(ids_em_ordem)
        resultados: list[ResultadoComparacao] = []
        resumo = ResumoComparacao(
            ids_duplicados_oficial=duplicados_oficial,
            ids_duplicados_conferencia=duplicados_conferencia,
        )

        # Intervalo de notificação de progresso (evita milhares de chamadas
        # de callback que poderiam sobrecarregar a fila de eventos da GUI).
        intervalo_notificacao = max(1, total // 200)

        for indice, id_normalizado in enumerate(ids_em_ordem, start=1):
            if cancelamento_callback is not None and cancelamento_callback():
                self._logger.info("Comparação cancelada pelo usuário no item %d/%d.", indice, total)
                raise ComparacaoCanceladaError("Comparação cancelada pelo usuário.")

            resultado = self._comparar_questao(
                mapa_oficial.get(id_normalizado), mapa_conferencia.get(id_normalizado)
            )
            resultados.append(resultado)
            self._atualizar_resumo(resumo, resultado.status)

            if progresso_callback is not None and (
                indice % intervalo_notificacao == 0 or indice == total
            ):
                progresso_callback(indice, total)

        resumo.total_questoes = total
        resumo.tempo_execucao_segundos = time.perf_counter() - inicio

        self._logger.info(
            "Comparação concluída em %.2fs. OK=%d, Divergentes=%d, Ausentes=%d, Vazios=%d.",
            resumo.tempo_execucao_segundos,
            resumo.questoes_ok,
            resumo.questoes_divergentes,
            resumo.ids_ausentes,
            resumo.gabaritos_vazios,
        )

        return resultados, resumo

    def _comparar_questao(
        self,
        oficial: QuestaoOrigem | None,
        conferencia: QuestaoOrigem | None,
    ) -> ResultadoComparacao:
        """Compara uma única questão presente em um ou ambos os arquivos.

        Args:
            oficial: Questão correspondente no Gabarito Oficial, ou
                ``None`` se o ID não existir nele.
            conferencia: Questão correspondente na Planilha de Conferência,
                ou ``None`` se o ID não existir nela.

        Returns:
            O resultado da comparação para essa questão.
        """
        if oficial is None and conferencia is not None:
            return ResultadoComparacao(
                id=conferencia.id_original,
                gabarito_oficial="",
                gabarito_conferencia=conferencia.gabarito_original,
                status=StatusComparacao.ID_NAO_ENCONTRADO,
                observacao=Observacao.NAO_ENCONTRADA_OFICIAL.value,
            )

        if conferencia is None and oficial is not None:
            return ResultadoComparacao(
                id=oficial.id_original,
                gabarito_oficial=oficial.gabarito_original,
                gabarito_conferencia="",
                status=StatusComparacao.ID_NAO_ENCONTRADO,
                observacao=Observacao.NAO_ENCONTRADA_CONFERENCIA.value,
            )

        # A partir daqui, garantidamente ambos existem (mypy: narrow tipos).
        assert oficial is not None and conferencia is not None

        if not oficial.gabarito_normalizado or not conferencia.gabarito_normalizado:
            return ResultadoComparacao(
                id=oficial.id_original,
                gabarito_oficial=oficial.gabarito_original,
                gabarito_conferencia=conferencia.gabarito_original,
                status=StatusComparacao.GABARITO_VAZIO,
                observacao=Observacao.CAMPO_VAZIO.value,
            )

        if self.estrategia.sao_iguais(
            oficial.gabarito_normalizado, conferencia.gabarito_normalizado
        ):
            return ResultadoComparacao(
                id=oficial.id_original,
                gabarito_oficial=oficial.gabarito_original,
                gabarito_conferencia=conferencia.gabarito_original,
                status=StatusComparacao.OK,
                observacao=Observacao.OK.value,
            )

        return ResultadoComparacao(
            id=oficial.id_original,
            gabarito_oficial=oficial.gabarito_original,
            gabarito_conferencia=conferencia.gabarito_original,
            status=StatusComparacao.DIVERGENTE,
            observacao=Observacao.GABARITO_DIFERENTE.value,
        )

    @staticmethod
    def _indexar_por_id(
        questoes: Sequence[QuestaoOrigem],
    ) -> tuple[dict[str, QuestaoOrigem], list[str]]:
        """Indexa questões pelo ID normalizado, detectando duplicatas.

        Em caso de ID duplicado, mantém apenas a primeira ocorrência e
        registra o ID original na lista de duplicados retornada.

        Args:
            questoes: Sequência de questões a indexar.

        Returns:
            Tupla com o dicionário ``id_normalizado -> QuestaoOrigem`` (na
            ordem de primeira aparição) e a lista de IDs originais
            duplicados encontrados.
        """
        indice: dict[str, QuestaoOrigem] = {}
        duplicados: list[str] = []

        for questao in questoes:
            if not questao.id_normalizado:
                continue
            if questao.id_normalizado in indice:
                duplicados.append(questao.id_original)
                continue
            indice[questao.id_normalizado] = questao

        return indice, duplicados

    @staticmethod
    def _atualizar_resumo(resumo: ResumoComparacao, status: StatusComparacao) -> None:
        """Incrementa o contador do resumo correspondente ao status informado.

        Args:
            resumo: Objeto de resumo a ser atualizado in-place.
            status: Status resultante da comparação de uma questão.
        """
        if status is StatusComparacao.OK:
            resumo.questoes_ok += 1
        elif status is StatusComparacao.DIVERGENTE:
            resumo.questoes_divergentes += 1
        elif status is StatusComparacao.ID_NAO_ENCONTRADO:
            resumo.ids_ausentes += 1
        elif status is StatusComparacao.GABARITO_VAZIO:
            resumo.gabaritos_vazios += 1
