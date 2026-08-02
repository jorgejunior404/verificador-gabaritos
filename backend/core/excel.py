"""Leitura de planilhas de entrada e geração do relatório Excel final.

Este módulo isola toda a dependência de ``pandas``/``openpyxl`` do
restante da aplicação (Single Responsibility Principle). Ele expõe duas
classes principais:

    * :class:`LeitorPlanilha`: lê um arquivo ``.xlsx``/``.xls``/``.xlsm``
      e converte cada linha em um :class:`comparador.QuestaoOrigem`,
      detectando automaticamente as colunas de ID e Gabarito.
    * :class:`GeradorRelatorio`: recebe os resultados da comparação e
      produz um arquivo ``.xlsx`` formatado (cabeçalho colorido, linhas
      coloridas por status, filtro automático, congelamento de painel e
      auto-ajuste de largura).
"""

from __future__ import annotations

import logging
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Sequence

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .comparador import QuestaoOrigem, ResultadoComparacao, ResumoComparacao
from .config import (
    COLUNAS_EVIDENCIA_ACEITAS,
    COLUNAS_GABARITO_ACEITAS,
    COLUNAS_GABARITO_ARQUIVO_ACEITAS,
    COLUNAS_GABARITO_PLANILHA_ACEITAS,
    COLUNAS_ID_ACEITAS,
    COLUNAS_MATERIA_ACEITAS,
    COLUNAS_OBSERVACAO_ACEITAS,
    COLUNAS_RELATORIO,
    ESTILO_RELATORIO,
    EXTENSOES_SUPORTADAS,
    StatusComparacao,
    TERMOS_AMBIGUIDADE_EXTRACAO,
)
from .multi_materia import _tokens_significativos
from .multi_materia import _tokens_significativos
from .utils import detectar_coluna, normalizar_texto, validar_extensao_arquivo


# ---------------------------------------------------------------------------
# Exceções específicas do módulo
# ---------------------------------------------------------------------------
class ArquivoNaoEncontradoError(Exception):
    """Lançada quando o caminho informado não existe no disco."""


class ExtensaoInvalidaError(Exception):
    """Lançada quando o arquivo não possui uma extensão suportada."""


class ColunaNaoEncontradaError(Exception):
    """Lançada quando não é possível detectar a coluna de ID ou Gabarito."""


class PlanilhaVaziaError(Exception):
    """Lançada quando a planilha não contém nenhuma linha de dados."""


class LeitorPlanilha:
    """Lê arquivos Excel e extrai questões (ID + Gabarito) de forma robusta.

    Suporta arquivos ``.xlsx``, ``.xlsm`` (via engine ``openpyxl``) e
    ``.xls`` (via engine ``xlrd``), detectando automaticamente qual coluna
    representa o ID da questão e qual representa o gabarito, mesmo que os
    cabeçalhos variem (ex.: "Código", "ID Questão", "Resposta Correta").
    """

    def __init__(self, logger: logging.Logger | None = None) -> None:
        """Inicializa o leitor.

        Args:
            logger: Logger a ser utilizado. Se ``None``, cria um logger
                filho de ``gabarito_app``.
        """
        self._logger = logger or logging.getLogger("gabarito_app.excel")

    def ler(self, caminho: Path) -> tuple[list[QuestaoOrigem], str, str]:
        """Lê um arquivo Excel e extrai a lista de questões.

        Args:
            caminho: Caminho do arquivo a ser lido.

        Returns:
            Tupla contendo: a lista de :class:`QuestaoOrigem` extraídas, o
            nome da coluna de ID detectada e o nome da coluna de Gabarito
            detectada (úteis para exibir no log/GUI).

        Raises:
            ArquivoNaoEncontradoError: Se o caminho não existir.
            ExtensaoInvalidaError: Se a extensão não for suportada.
            ColunaNaoEncontradaError: Se não for possível detectar as
                colunas de ID ou Gabarito.
            PlanilhaVaziaError: Se a planilha não tiver linhas de dados.
        """
        if not caminho.exists():
            raise ArquivoNaoEncontradoError(f"Arquivo não encontrado: {caminho}")

        if not validar_extensao_arquivo(caminho, EXTENSOES_SUPORTADAS):
            raise ExtensaoInvalidaError(
                f"Extensão '{caminho.suffix}' não suportada. "
                f"Utilize um dos formatos: {', '.join(EXTENSOES_SUPORTADAS)}."
            )

        engine = "xlrd" if caminho.suffix.lower() == ".xls" else "openpyxl"

        self._logger.info("Lendo arquivo '%s' (engine=%s)...", caminho.name, engine)
        try:
            df = pd.read_excel(caminho, sheet_name=0, engine=engine)
        except Exception as erro:  # noqa: BLE001 - queremos capturar qualquer falha de parsing
            self._logger.exception("Falha ao ler o arquivo '%s'.", caminho.name)
            raise PlanilhaVaziaError(
                f"Não foi possível ler o arquivo '{caminho.name}'. Verifique se ele não "
                f"está corrompido ou aberto em outro programa. Detalhe: {erro}"
            ) from erro

        if df.empty:
            raise PlanilhaVaziaError(f"A planilha '{caminho.name}' não possui linhas de dados.")

        colunas = [str(coluna) for coluna in df.columns]

        coluna_id = detectar_coluna(colunas, COLUNAS_ID_ACEITAS)
        if coluna_id is None:
            raise ColunaNaoEncontradaError(
                f"Não foi possível identificar a coluna de ID em '{caminho.name}'. "
                f"Colunas encontradas: {', '.join(colunas)}"
            )

        coluna_gabarito = detectar_coluna(colunas, COLUNAS_GABARITO_ACEITAS)
        if coluna_gabarito is None:
            raise ColunaNaoEncontradaError(
                f"Não foi possível identificar a coluna de Gabarito em '{caminho.name}'. "
                f"Colunas encontradas: {', '.join(colunas)}"
            )

        questoes: list[QuestaoOrigem] = []
        for _, linha in df.iterrows():
            id_texto = _valor_celula_para_texto(linha[coluna_id])
            gabarito_texto = _valor_celula_para_texto(linha[coluna_gabarito])

            if not id_texto:
                # Linha sem ID é ignorada (provável linha em branco no final).
                continue

            questoes.append(QuestaoOrigem(id_original=id_texto, gabarito_original=gabarito_texto))

        self._logger.info(
            "Arquivo '%s' lido com sucesso: %d questões (coluna ID='%s', coluna Gabarito='%s').",
            caminho.name,
            len(questoes),
            coluna_id,
            coluna_gabarito,
        )

        return questoes, coluna_id, coluna_gabarito

    def ler_todas_as_materias(
        self, caminho: Path
    ) -> dict[str, tuple[str, list[QuestaoOrigem]]]:
        """Lê TODAS as abas de um arquivo Excel, tratando cada uma como uma matéria.

        Diferente de :meth:`ler` (que lê só a primeira aba e exige que ela
        tenha as colunas de ID/Gabarito), este método percorre todas as
        abas do arquivo e mantém apenas as que possuem ambas as colunas
        detectáveis — ideal para arquivos "guarda-chuva" como um manual de
        controle geral, onde algumas abas são de progresso/gestão (sem
        ID/Gabarito) e outras são de fato bancos de questões por matéria.

        Args:
            caminho: Caminho do arquivo a ser lido.

        Returns:
            Dicionário ``{nome_normalizado: (nome_original_da_aba, questoes)}``
            — apenas para as abas onde ID e Gabarito foram detectados e que
            possuem ao menos uma questão válida.

        Raises:
            ArquivoNaoEncontradoError: Se o caminho não existir.
            ExtensaoInvalidaError: Se a extensão não for suportada.
            ColunaNaoEncontradaError: Se NENHUMA aba do arquivo tiver as
                colunas de ID e Gabarito detectáveis (arquivo inutilizável
                para este fim).
            PlanilhaVaziaError: Se o arquivo não puder ser aberto/parseado.
        """
        if not caminho.exists():
            raise ArquivoNaoEncontradoError(f"Arquivo não encontrado: {caminho}")

        if not validar_extensao_arquivo(caminho, EXTENSOES_SUPORTADAS):
            raise ExtensaoInvalidaError(
                f"Extensão '{caminho.suffix}' não suportada. "
                f"Utilize um dos formatos: {', '.join(EXTENSOES_SUPORTADAS)}."
            )

        engine = "xlrd" if caminho.suffix.lower() == ".xls" else "openpyxl"

        try:
            arquivo_excel = pd.ExcelFile(caminho, engine=engine)
        except Exception as erro:  # noqa: BLE001
            self._logger.exception("Falha ao abrir o arquivo '%s'.", caminho.name)
            raise PlanilhaVaziaError(
                f"Não foi possível abrir o arquivo '{caminho.name}'. Verifique se ele não "
                f"está corrompido ou aberto em outro programa. Detalhe: {erro}"
            ) from erro

        materias: dict[str, tuple[str, list[QuestaoOrigem]]] = {}
        abas_ignoradas: list[str] = []

        for nome_aba in arquivo_excel.sheet_names:
            try:
                df = arquivo_excel.parse(nome_aba)
            except Exception:  # noqa: BLE001 - aba corrompida/ilegível não deve derrubar o processo inteiro
                self._logger.warning("Não foi possível ler a aba '%s'. Ignorando.", nome_aba)
                abas_ignoradas.append(nome_aba)
                continue

            if df.empty:
                abas_ignoradas.append(nome_aba)
                continue

            colunas = [str(coluna) for coluna in df.columns]
            coluna_id = detectar_coluna(colunas, COLUNAS_ID_ACEITAS)
            coluna_gabarito = detectar_coluna(colunas, COLUNAS_GABARITO_ACEITAS)

            if coluna_id is None or coluna_gabarito is None:
                # Aba sem as colunas esperadas (ex.: aba de progresso/gestão) - ignora silenciosamente.
                abas_ignoradas.append(nome_aba)
                continue

            questoes: list[QuestaoOrigem] = []
            for _, linha in df.iterrows():
                id_texto = _valor_celula_para_texto(linha[coluna_id])
                gabarito_texto = _valor_celula_para_texto(linha[coluna_gabarito])

                if not id_texto:
                    continue

                questoes.append(
                    QuestaoOrigem(id_original=id_texto, gabarito_original=gabarito_texto)
                )

            if not questoes:
                abas_ignoradas.append(nome_aba)
                continue

            chave = normalizar_texto(nome_aba)
            materias[chave] = (nome_aba, questoes)

        if abas_ignoradas:
            self._logger.info(
                "Abas ignoradas em '%s' (sem coluna ID/Gabarito detectável ou vazias): %s",
                caminho.name,
                ", ".join(abas_ignoradas),
            )

        # Segunda passada: abas cujo nome contém "cópia" (ex.: "Cópia de
        # NATUREZA - CONTROLE") são tratadas como FONTE PRIORITÁRIA/CORRIGIDA.
        # Se tiverem uma coluna Matéria, seu conteúdo é subdividido por
        # matéria e SUBSTITUI as abas por-matéria equivalentes (ex.:
        # "BIOLOGIA - CONTROLE"), já que a "cópia" costuma conter correções
        # que não foram replicadas de volta para as abas originais.
        chaves_copia = [
            chave
            for chave, (nome, _) in materias.items()
            if "copia" in _texto_sem_acento_minusculo(nome)
        ]

        for chave_copia in chaves_copia:
            nome_aba_copia, _ = materias[chave_copia]

            try:
                df_copia = arquivo_excel.parse(nome_aba_copia)
            except Exception:  # noqa: BLE001
                continue

            colunas_copia = [str(coluna) for coluna in df_copia.columns]
            coluna_materia_copia = detectar_coluna(colunas_copia, COLUNAS_MATERIA_ACEITAS)
            coluna_id_copia = detectar_coluna(colunas_copia, COLUNAS_ID_ACEITAS)
            coluna_gabarito_copia = detectar_coluna(colunas_copia, COLUNAS_GABARITO_ACEITAS)

            if coluna_materia_copia is None or coluna_id_copia is None or coluna_gabarito_copia is None:
                # Não dá pra subdividir por matéria - deixa a aba como está.
                continue

            for materia_bruta, grupo in df_copia.groupby(coluna_materia_copia, dropna=False):
                nome_materia_valor = _valor_celula_para_texto(materia_bruta)
                if not nome_materia_valor:
                    continue

                questoes_override: list[QuestaoOrigem] = []
                for _, linha in grupo.iterrows():
                    id_texto = _valor_celula_para_texto(linha[coluna_id_copia])
                    gabarito_texto = _valor_celula_para_texto(linha[coluna_gabarito_copia])
                    if not id_texto:
                        continue
                    questoes_override.append(
                        QuestaoOrigem(id_original=id_texto, gabarito_original=gabarito_texto)
                    )

                if not questoes_override:
                    continue

                tokens_override = _tokens_significativos(nome_materia_valor)
                chave_destino = next(
                    (
                        chave_existente
                        for chave_existente, (nome_existente, _) in materias.items()
                        if chave_existente != chave_copia
                        and _tokens_significativos(nome_existente) == tokens_override
                    ),
                    None,
                )

                if chave_destino is not None:
                    self._logger.info(
                        "Aba '%s' (matéria '%s') substituída pelo conteúdo de '%s' "
                        "(fonte prioritária/corrigida).",
                        materias[chave_destino][0],
                        nome_materia_valor,
                        nome_aba_copia,
                    )
                    materias[chave_destino] = (materias[chave_destino][0], questoes_override)
                else:
                    chave_nova = normalizar_texto(nome_materia_valor)
                    materias[chave_nova] = (nome_materia_valor, questoes_override)

            # O conteúdo da aba "cópia" já foi redistribuído por matéria acima.
            del materias[chave_copia]

        if not materias:
            raise ColunaNaoEncontradaError(
                f"Nenhuma aba com colunas de ID e Gabarito foi encontrada em '{caminho.name}'. "
                f"Abas verificadas: {', '.join(arquivo_excel.sheet_names)}"
            )

        self._logger.info(
            "Arquivo '%s' lido: %d matéria(s) reconhecida(s) (%s).",
            caminho.name,
            len(materias),
            ", ".join(nome for nome, _ in materias.values()),
        )

        return materias

    def ler_por_coluna_materia(
        self, caminho: Path, ignorar_ambiguos: bool = True
    ) -> dict[str, tuple[str, list[QuestaoOrigem]]]:
        """Lê um arquivo de ABA ÚNICA que tem uma coluna "Matéria", agrupando
        as questões por matéria (cada valor distinto de Matéria é tratado
        como se fosse uma aba separada).

        Útil para arquivos "agregados" como um relatório de inconsistências
        consolidado — diferente do formato multi-aba (uma aba por matéria)
        tratado por :meth:`ler_todas_as_materias`.

        Quando o arquivo tem mais de uma coluna de gabarito (ex.:
        "Gabarito Planilha" vs "Gabarito Arquivo"), prioriza nesta ordem:
        1. Gabarito Arquivo (fonte extraída do arquivo original da questão)
        2. Gabarito Planilha
        3. Gabarito genérico

        Args:
            caminho: Caminho do arquivo a ser lido.
            ignorar_ambiguos: Se ``True`` (padrão) e o arquivo tiver colunas
                de Evidência/Observação, questões cujo texto indique
                extração ambígua/conflitante (ver
                ``config.TERMOS_AMBIGUIDADE_EXTRACAO``) são excluídas da
                comparação — o gabarito extraído não é confiável o
                suficiente para ser tratado como referência nesses casos.

        Returns:
            Dicionário ``{nome_normalizado: (nome_original_da_materia, questoes)}``.

        Raises:
            ArquivoNaoEncontradoError: Se o caminho não existir.
            ExtensaoInvalidaError: Se a extensão não for suportada.
            ColunaNaoEncontradaError: Se a coluna de Matéria, ID ou Gabarito
                não puder ser detectada.
            PlanilhaVaziaError: Se o arquivo não puder ser aberto/parseado.
        """
        if not caminho.exists():
            raise ArquivoNaoEncontradoError(f"Arquivo não encontrado: {caminho}")

        if not validar_extensao_arquivo(caminho, EXTENSOES_SUPORTADAS):
            raise ExtensaoInvalidaError(
                f"Extensão '{caminho.suffix}' não suportada. "
                f"Utilize um dos formatos: {', '.join(EXTENSOES_SUPORTADAS)}."
            )

        engine = "xlrd" if caminho.suffix.lower() == ".xls" else "openpyxl"

        try:
            df = pd.read_excel(caminho, engine=engine)
        except Exception as erro:  # noqa: BLE001
            self._logger.exception("Falha ao abrir o arquivo '%s'.", caminho.name)
            raise PlanilhaVaziaError(
                f"Não foi possível abrir o arquivo '{caminho.name}'. Verifique se ele não "
                f"está corrompido ou aberto em outro programa. Detalhe: {erro}"
            ) from erro

        if df.empty:
            raise PlanilhaVaziaError(f"O arquivo '{caminho.name}' está vazio.")

        colunas = [str(coluna) for coluna in df.columns]

        coluna_materia = detectar_coluna(colunas, COLUNAS_MATERIA_ACEITAS)
        coluna_id = detectar_coluna(colunas, COLUNAS_ID_ACEITAS)
        coluna_gabarito = (
            detectar_coluna(colunas, COLUNAS_GABARITO_ARQUIVO_ACEITAS)
            or detectar_coluna(colunas, COLUNAS_GABARITO_PLANILHA_ACEITAS)
            or detectar_coluna(colunas, COLUNAS_GABARITO_ACEITAS)
        )
        coluna_evidencia = detectar_coluna(colunas, COLUNAS_EVIDENCIA_ACEITAS)
        coluna_observacao = detectar_coluna(colunas, COLUNAS_OBSERVACAO_ACEITAS)

        faltando = []
        if coluna_materia is None:
            faltando.append("Matéria")
        if coluna_id is None:
            faltando.append("ID")
        if coluna_gabarito is None:
            faltando.append("Gabarito")

        if faltando:
            raise ColunaNaoEncontradaError(
                f"Não foi possível identificar a(s) coluna(s) {', '.join(faltando)} em "
                f"'{caminho.name}'. Colunas encontradas: {', '.join(colunas)}"
            )

        self._logger.info(
            "Arquivo '%s' lido como aba única com coluna Matéria. Coluna de gabarito "
            "utilizada: '%s'.",
            caminho.name,
            coluna_gabarito,
        )

        materias: dict[str, tuple[str, list[QuestaoOrigem]]] = {}
        total_ignoradas_por_ambiguidade = 0

        for materia_bruta, grupo in df.groupby(coluna_materia, dropna=False):
            nome_materia = _valor_celula_para_texto(materia_bruta)
            if not nome_materia:
                continue

            questoes: list[QuestaoOrigem] = []
            for _, linha in grupo.iterrows():
                id_texto = _valor_celula_para_texto(linha[coluna_id])
                gabarito_texto = _valor_celula_para_texto(linha[coluna_gabarito])

                if not id_texto:
                    continue

                if ignorar_ambiguos and (coluna_evidencia is not None or coluna_observacao is not None):
                    evidencia = linha[coluna_evidencia] if coluna_evidencia is not None else ""
                    observacao = linha[coluna_observacao] if coluna_observacao is not None else ""
                    if _eh_extracao_ambigua(evidencia, observacao):
                        total_ignoradas_por_ambiguidade += 1
                        continue

                questoes.append(
                    QuestaoOrigem(id_original=id_texto, gabarito_original=gabarito_texto)
                )

            if not questoes:
                continue

            chave = normalizar_texto(nome_materia)
            materias[chave] = (nome_materia, questoes)

        if total_ignoradas_por_ambiguidade:
            self._logger.info(
                "Ignoradas %d questão(ões) de '%s' por extração ambígua/conflitante "
                "(ver Evidência/Observação).",
                total_ignoradas_por_ambiguidade,
                caminho.name,
            )

        if not materias:
            raise ColunaNaoEncontradaError(
                f"Nenhuma matéria com questões válidas foi encontrada em '{caminho.name}'."
            )

        self._logger.info(
            "Arquivo '%s' lido: %d matéria(s) reconhecida(s) via coluna Matéria (%s).",
            caminho.name,
            len(materias),
            ", ".join(nome for nome, _ in materias.values()),
        )

        return materias

    def ler_materias(
        self, caminho: Path, ignorar_ambiguos: bool = True
    ) -> dict[str, tuple[str, list[QuestaoOrigem]]]:
        """Lê um arquivo detectando automaticamente seu formato.

        Tenta primeiro o formato multi-aba (uma aba por matéria — ex.: o
        MANUAL). Se nenhuma aba tiver colunas de ID/Gabarito reconhecíveis,
        recorre ao formato de aba única com coluna "Matéria" (ex.: um
        relatório de inconsistências consolidado).

        Args:
            caminho: Caminho do arquivo a ser lido.

        Returns:
            Dicionário ``{nome_normalizado: (nome_original_da_materia, questoes)}``,
            no mesmo formato retornado por :meth:`ler_todas_as_materias` e
            :meth:`ler_por_coluna_materia`.
        """
        try:
            return self.ler_todas_as_materias(caminho)
        except ColunaNaoEncontradaError:
            self._logger.info(
                "Formato multi-aba não reconhecido em '%s'. Tentando formato de "
                "aba única com coluna Matéria...",
                caminho.name,
            )
            return self.ler_por_coluna_materia(caminho, ignorar_ambiguos=ignorar_ambiguos)


def _texto_sem_acento_minusculo(valor: object) -> str:
    """Como ``utils.normalizar_texto``, mas mantém espaços — usado para
    detectar FRASES (ex.: "sinais visuais conflitantes"), não nomes de coluna.
    """
    if valor is None:
        return ""
    texto = str(valor).strip()
    if texto.lower() in {"nan", "none", "nat"}:
        return ""
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return texto.lower()


def _eh_extracao_ambigua(evidencia: object, observacao: object) -> bool:
    """Detecta se a extração do gabarito a partir do arquivo fonte foi
    ambígua/conflitante para uma questão, com base no texto livre das
    colunas de Evidência/Observação (ex.: relatório de inconsistências).
    """
    texto = f"{_texto_sem_acento_minusculo(evidencia)} {_texto_sem_acento_minusculo(observacao)}"
    return any(termo in texto for termo in TERMOS_AMBIGUIDADE_EXTRACAO)


def _valor_celula_para_texto(valor: object) -> str:
    """Converte o valor bruto de uma célula do pandas em texto limpo.

    Trata casos comuns de planilhas Excel: células vazias (``NaN``),
    IDs numéricos lidos como float (ex.: ``1001.0`` -> ``"1001"``) e
    espaços nas extremidades.

    Args:
        valor: Valor bruto retornado pelo pandas para a célula.

    Returns:
        Texto limpo, ou string vazia se a célula estiver vazia/nula.
    """
    if pd.isna(valor):
        return ""

    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))

    return str(valor).strip()


class GeradorRelatorio:
    """Gera o relatório Excel final, formatado e pronto para distribuição.

    Attributes:
        estilo: Configuração de cores e layout aplicada ao relatório.
    """

    def __init__(
        self,
        estilo=ESTILO_RELATORIO,
        logger: logging.Logger | None = None,
    ) -> None:
        """Inicializa o gerador de relatório.

        Args:
            estilo: Paleta de cores/layout a ser aplicada (injeção de
                dependência; permite temas alternativos no futuro).
            logger: Logger a ser utilizado. Se ``None``, cria um logger
                filho de ``gabarito_app``.
        """
        self.estilo = estilo
        self._logger = logger or logging.getLogger("gabarito_app.excel")

    def gerar(
        self,
        resultados: Sequence[ResultadoComparacao],
        resumo: ResumoComparacao,
        pasta_saida: Path,
        apenas_divergencias: bool = True,
    ) -> Path:
        """Gera o arquivo Excel de relatório a partir dos resultados.

        Args:
            resultados: Lista de resultados por questão, produzida por
                :meth:`comparador.Comparador.comparar`.
            resumo: Resumo estatístico da execução, usado para preencher a
                aba "Resumo".
            pasta_saida: Pasta onde o arquivo será salvo. É criada
                automaticamente caso não exista.
            apenas_divergencias: Se ``True`` (padrão, conforme o requisito
                original do sistema), inclui na aba principal apenas as
                questões cujo status seja diferente de OK. Se ``False``,
                inclui todas as questões (útil para conferência completa).

        Returns:
            Caminho completo do arquivo ``.xlsx`` gerado.

        Raises:
            OSError: Se não for possível criar a pasta ou salvar o arquivo
                (ex.: permissão negada, disco cheio).
        """
        pasta_saida.mkdir(parents=True, exist_ok=True)
        caminho_saida = self._gerar_caminho_arquivo(pasta_saida)

        linhas = (
            [r for r in resultados if r.status is not StatusComparacao.OK]
            if apenas_divergencias
            else list(resultados)
        )

        self._logger.info(
            "Gerando relatório em '%s' (%d linha(s), apenas_divergencias=%s)...",
            caminho_saida.name,
            len(linhas),
            apenas_divergencias,
        )

        workbook = Workbook()
        planilha = workbook.active
        planilha.title = self.estilo.nome_planilha

        self._escrever_cabecalho(planilha)
        self._escrever_linhas(planilha, linhas)
        self._aplicar_layout(planilha, total_linhas=len(linhas))
        self._escrever_aba_resumo(workbook, resumo)

        try:
            workbook.save(caminho_saida)
        except OSError:
            self._logger.exception("Falha ao salvar o relatório em '%s'.", caminho_saida)
            raise

        self._logger.info("Relatório salvo com sucesso em '%s'.", caminho_saida)
        return caminho_saida

    def _escrever_cabecalho(self, planilha: Worksheet) -> None:
        """Escreve e formata a linha de cabeçalho do relatório.

        Args:
            planilha: Worksheet ativa onde o cabeçalho será escrito.
        """
        fonte_cabecalho = Font(color=self.estilo.cor_texto_cabecalho, bold=True)
        preenchimento_cabecalho = PatternFill(
            start_color=_argb(self.estilo.cor_cabecalho),
            end_color=_argb(self.estilo.cor_cabecalho),
            fill_type="solid",
        )

        for coluna_idx, titulo in enumerate(COLUNAS_RELATORIO, start=1):
            celula = planilha.cell(row=1, column=coluna_idx, value=titulo)
            celula.font = fonte_cabecalho
            celula.fill = preenchimento_cabecalho
            celula.alignment = Alignment(horizontal="center", vertical="center")

    def _escrever_linhas(
        self, planilha: Worksheet, linhas: Sequence[ResultadoComparacao]
    ) -> None:
        """Escreve as linhas de dados, aplicando a cor de fundo por status.

        Args:
            planilha: Worksheet ativa onde os dados serão escritos.
            linhas: Resultados a serem escritos (já filtrados, se aplicável).
        """
        preenchimentos = {
            StatusComparacao.OK: PatternFill(
                start_color=_argb(self.estilo.cor_linha_ok),
                end_color=_argb(self.estilo.cor_linha_ok),
                fill_type="solid",
            ),
            StatusComparacao.DIVERGENTE: PatternFill(
                start_color=_argb(self.estilo.cor_linha_divergente),
                end_color=_argb(self.estilo.cor_linha_divergente),
                fill_type="solid",
            ),
            StatusComparacao.ID_NAO_ENCONTRADO: PatternFill(
                start_color=_argb(self.estilo.cor_linha_divergente),
                end_color=_argb(self.estilo.cor_linha_divergente),
                fill_type="solid",
            ),
            StatusComparacao.GABARITO_VAZIO: PatternFill(
                start_color=_argb(self.estilo.cor_linha_atencao),
                end_color=_argb(self.estilo.cor_linha_atencao),
                fill_type="solid",
            ),
        }

        for linha_idx, resultado in enumerate(linhas, start=2):
            valores = (
                resultado.id,
                resultado.gabarito_oficial,
                resultado.gabarito_conferencia,
                resultado.status.value,
                resultado.observacao,
            )
            preenchimento = preenchimentos.get(resultado.status)

            for coluna_idx, valor in enumerate(valores, start=1):
                celula = planilha.cell(row=linha_idx, column=coluna_idx, value=valor)
                if preenchimento is not None:
                    celula.fill = preenchimento

    def _aplicar_layout(self, planilha: Worksheet, total_linhas: int) -> None:
        """Aplica filtro automático, congelamento de painel e auto-ajuste.

        Args:
            planilha: Worksheet a ser formatada.
            total_linhas: Quantidade de linhas de dados escritas (sem
                contar o cabeçalho).
        """
        planilha.freeze_panes = "A2"

        ultima_coluna_letra = get_column_letter(len(COLUNAS_RELATORIO))
        ultima_linha = max(total_linhas + 1, 1)
        planilha.auto_filter.ref = f"A1:{ultima_coluna_letra}{ultima_linha}"

        for coluna_idx in range(1, len(COLUNAS_RELATORIO) + 1):
            letra = get_column_letter(coluna_idx)
            maior_tamanho = max(
                (
                    len(str(planilha.cell(row=linha, column=coluna_idx).value or ""))
                    for linha in range(1, ultima_linha + 1)
                ),
                default=10,
            )
            planilha.column_dimensions[letra].width = min(
                maior_tamanho + 2, self.estilo.largura_maxima_coluna
            )

    def _escrever_aba_resumo(self, workbook: Workbook, resumo: ResumoComparacao) -> None:
        """Cria uma aba adicional 'Resumo' com as estatísticas da execução.

        Args:
            workbook: Pasta de trabalho onde a aba será adicionada.
            resumo: Estatísticas consolidadas da comparação.
        """
        aba = workbook.create_sheet("Resumo")

        fonte_titulo = Font(bold=True, size=13)
        fonte_rotulo = Font(bold=True)

        aba["A1"] = "Resumo da Conferência de Gabaritos"
        aba["A1"].font = fonte_titulo

        linhas_resumo = [
            ("Total de questões analisadas", resumo.total_questoes),
            ("Questões OK", resumo.questoes_ok),
            ("Questões divergentes", resumo.questoes_divergentes),
            ("IDs ausentes (em apenas um arquivo)", resumo.ids_ausentes),
            ("Gabaritos vazios", resumo.gabaritos_vazios),
            ("Percentual de acerto", f"{resumo.percentual_acerto:.2f}%"),
            ("Tempo de execução (s)", round(resumo.tempo_execucao_segundos, 2)),
        ]

        for indice, (rotulo, valor) in enumerate(linhas_resumo, start=3):
            aba.cell(row=indice, column=1, value=rotulo).font = fonte_rotulo
            aba.cell(row=indice, column=2, value=valor)

        aba.column_dimensions["A"].width = 40
        aba.column_dimensions["B"].width = 20

    @staticmethod
    def _gerar_caminho_arquivo(pasta_saida: Path) -> Path:
        """Gera um nome de arquivo único para o relatório, com timestamp.

        Garante unicidade mesmo quando duas execuções ocorrem dentro do
        mesmo segundo (ex.: geração do relatório completo logo após o
        relatório apenas de divergências), acrescentando um sufixo
        numérico incremental caso o nome já exista.

        Args:
            pasta_saida: Pasta onde o arquivo será salvo.

        Returns:
            Caminho completo sugerido para o novo relatório (garantidamente
            inexistente no momento da chamada).
        """
        marca_tempo = datetime.now().strftime("%Y%m%d_%H%M%S")
        caminho_base = pasta_saida / f"relatorio_divergencias_{marca_tempo}.xlsx"

        if not caminho_base.exists():
            return caminho_base

        contador = 2
        while True:
            caminho_candidato = (
                pasta_saida / f"relatorio_divergencias_{marca_tempo}_{contador}.xlsx"
            )
            if not caminho_candidato.exists():
                return caminho_candidato
            contador += 1


def _argb(cor_hex_rgb: str) -> str:
    """Converte uma cor hexadecimal RGB (6 dígitos) para o formato ARGB do openpyxl.

    Args:
        cor_hex_rgb: Cor no formato ``"RRGGBB"``.

    Returns:
        Cor no formato ``"FFRRGGBB"`` (canal alfa totalmente opaco).
    """
    return f"FF{cor_hex_rgb}"
