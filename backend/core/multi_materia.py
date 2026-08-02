"""Orquestra a comparação de arquivos multi-aba (uma aba por matéria).

Não altera a lógica de ``comparador.py`` — apenas chama
``Comparador.comparar()`` uma vez para cada par de matérias casadas por
nome de aba, e agrega os resultados/estatísticas.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

from .comparador import Comparador, QuestaoOrigem, ResultadoComparacao, ResumoComparacao

# Palavras "de apoio" que aparecem em nomes de aba mas não identificam a
# matéria em si (ex.: "BIOLOGIA - CONTROLE" vs "BIOLOGIA"). Removidas antes
# de comparar, para que o casamento seja pelo núcleo do nome da matéria.
_PALAVRAS_IGNORADAS = frozenset({"controle", "copia", "de", "geral", "juntos", "junto"})


def _tokens_significativos(nome: str) -> frozenset[str]:
    """Extrai o conjunto de palavras que identificam a matéria num nome de aba.

    Usa comparação por PALAVRA COMPLETA (não substring) para evitar falsos
    positivos como "ED.FÍSICA- CONTROLE" (Educação Física) casando
    incorretamente com "FÍSICA" (Física/Química) só porque "fisica" é uma
    substring de "edfisica".

    Args:
        nome: Nome original da aba ou valor da coluna Matéria.

    Returns:
        Conjunto de palavras normalizadas (sem acento, minúsculas), exceto
        as consideradas irrelevantes para identificar a matéria (ver
        ``_PALAVRAS_IGNORADAS``).
    """
    texto = unicodedata.normalize("NFKD", nome)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = texto.lower()
    tokens = re.split(r"[^a-z0-9]+", texto)
    return frozenset(token for token in tokens if token and token not in _PALAVRAS_IGNORADAS)


@dataclass
class ResultadoMateria:
    """Resultado da comparação de uma única matéria (par de abas casadas).

    Attributes:
        materia: Nome original da aba (ex.: "MATEMÁTICA- CONTROLE").
        resultados: Resultados de comparação questão a questão.
        resumo: Estatísticas agregadas dessa matéria.
    """

    materia: str
    resultados: list[ResultadoComparacao]
    resumo: ResumoComparacao


def comparar_por_materia(
    comparador: Comparador,
    materias_manual: dict[str, tuple[str, list[QuestaoOrigem]]],
    materias_conferencia: dict[str, tuple[str, list[QuestaoOrigem]]],
    restringir_ao_universo_conferencia: bool = False,
) -> tuple[list[ResultadoMateria], ResumoComparacao, list[str], list[str]]:
    """Compara cada matéria presente em ambos os arquivos.

    Matérias são casadas pelo CONJUNTO DE PALAVRAS SIGNIFICATIVAS do nome
    da aba/matéria (ver ``_tokens_significativos``), não pelo nome bruto —
    isso permite casar "BIOLOGIA - CONTROLE" com "BIOLOGIA", mas evita
    colisões como "ED.FÍSICA- CONTROLE" com "FÍSICA".

    Args:
        comparador: Instância de ``Comparador`` já configurada.
        materias_manual: Saída de ``LeitorPlanilha.ler_materias()`` para o
            arquivo MANUAL (gabarito oficial).
        materias_conferencia: Idem, para o arquivo de conferência.
        restringir_ao_universo_conferencia: Se ``True``, questões do MANUAL
            cujo ID não aparece na conferência são simplesmente ignoradas
            (não entram na comparação nem nas estatísticas), em vez de
            aparecerem como "ID NÃO ENCONTRADO". Útil quando a conferência
            é um RECORTE do universo total de questões (ex.: uma lista de
            questões já revisadas/sinalizadas por alguém), e não faz
            sentido penalizar o percentual de acerto por questões que
            simplesmente ainda não foram revisadas.

    Returns:
        Tupla contendo:
            - lista de ``ResultadoMateria``, uma para cada matéria em comum
            - resumo agregado (soma de todas as matérias comparadas)
            - nomes das matérias que só existem no MANUAL
            - nomes das matérias que só existem na CONFERÊNCIA
    """
    tokens_manual = {
        chave: _tokens_significativos(nome) for chave, (nome, _) in materias_manual.items()
    }
    tokens_conferencia = {
        chave: _tokens_significativos(nome) for chave, (nome, _) in materias_conferencia.items()
    }

    pares: list[tuple[str, str]] = []
    usadas_conferencia: set[str] = set()

    # Processa as matérias do manual da mais específica (mais tokens) para
    # a menos específica, pra reduzir a chance de uma matéria "genérica"
    # roubar o casamento de uma mais específica.
    for chave_manual in sorted(tokens_manual, key=lambda c: -len(tokens_manual[c])):
        tokens_alvo = tokens_manual[chave_manual]
        if not tokens_alvo:
            continue

        candidata = next(
            (
                chave_conferencia
                for chave_conferencia, tokens_c in tokens_conferencia.items()
                if chave_conferencia not in usadas_conferencia and tokens_c == tokens_alvo
            ),
            None,
        )
        if candidata is not None:
            pares.append((chave_manual, candidata))
            usadas_conferencia.add(candidata)

    chaves_manual_casadas = {par[0] for par in pares}
    chaves_conferencia_casadas = {par[1] for par in pares}

    apenas_manual = sorted(
        materias_manual[chave][0]
        for chave in set(materias_manual) - chaves_manual_casadas
    )
    apenas_conferencia = sorted(
        materias_conferencia[chave][0]
        for chave in set(materias_conferencia) - chaves_conferencia_casadas
    )

    resultados_por_materia: list[ResultadoMateria] = []
    resumo_geral = ResumoComparacao()

    for chave_manual, chave_conferencia in sorted(pares):
        nome_materia, questoes_manual = materias_manual[chave_manual]
        _, questoes_conferencia = materias_conferencia[chave_conferencia]

        if restringir_ao_universo_conferencia:
            ids_conferencia = {q.id_normalizado for q in questoes_conferencia}
            questoes_manual = [
                q for q in questoes_manual if q.id_normalizado in ids_conferencia
            ]

        resultados, resumo = comparador.comparar(questoes_manual, questoes_conferencia)
        resultados_por_materia.append(
            ResultadoMateria(materia=nome_materia, resultados=resultados, resumo=resumo)
        )

        resumo_geral.total_questoes += resumo.total_questoes
        resumo_geral.questoes_ok += resumo.questoes_ok
        resumo_geral.questoes_divergentes += resumo.questoes_divergentes
        resumo_geral.ids_ausentes += resumo.ids_ausentes
        resumo_geral.gabaritos_vazios += resumo.gabaritos_vazios
        resumo_geral.tempo_execucao_segundos += resumo.tempo_execucao_segundos
        resumo_geral.ids_duplicados_oficial += [
            f"{nome_materia}: {id_dup}" for id_dup in resumo.ids_duplicados_oficial
        ]
        resumo_geral.ids_duplicados_conferencia += [
            f"{nome_materia}: {id_dup}" for id_dup in resumo.ids_duplicados_conferencia
        ]

    return resultados_por_materia, resumo_geral, apenas_manual, apenas_conferencia
