"""Gera o relatório Excel consolidado da comparação multi-matéria.

Mesma filosofia visual do ``GeradorRelatorio`` original (cores por status,
filtro automático, aba de Resumo), mas com uma coluna "Matéria" adicional
e um detalhamento por matéria na aba de Resumo.
"""

from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .comparador import ResumoComparacao
from .config import ESTILO_RELATORIO, StatusComparacao
from .multi_materia import ResultadoMateria

COLUNAS_RELATORIO_MULTI: tuple[str, ...] = (
    "Matéria",
    "ID",
    "Gabarito Oficial",
    "Gabarito Conferência",
    "Status",
    "Observação",
)


class GeradorRelatorioMulti:
    """Gera o relatório .xlsx consolidado de uma comparação multi-matéria."""

    def __init__(self, estilo=ESTILO_RELATORIO, logger: logging.Logger | None = None) -> None:
        self.estilo = estilo
        self._logger = logger or logging.getLogger("gabarito_app.relatorio_multi")

    def gerar(
        self,
        resultados_por_materia: Sequence[ResultadoMateria],
        resumo_geral: ResumoComparacao,
        pasta_saida: Path,
        apenas_manual: Sequence[str] = (),
        apenas_conferencia: Sequence[str] = (),
        apenas_divergencias: bool = True,
    ) -> Path:
        """Gera o relatório consolidado, com uma linha por questão de todas as matérias.

        Args:
            resultados_por_materia: Resultado de ``comparar_por_materia``.
            resumo_geral: Resumo agregado de todas as matérias.
            pasta_saida: Pasta onde o arquivo será salvo.
            apenas_manual: Matérias que só existiam no arquivo MANUAL.
            apenas_conferencia: Matérias que só existiam na CONFERÊNCIA.
            apenas_divergencias: Se ``True``, inclui na aba principal apenas
                questões cujo status não seja OK.

        Returns:
            Caminho completo do arquivo .xlsx gerado.
        """
        pasta_saida.mkdir(parents=True, exist_ok=True)
        caminho_saida = self._gerar_caminho_arquivo(pasta_saida)

        workbook = Workbook()
        planilha = workbook.active
        planilha.title = self.estilo.nome_planilha

        self._escrever_cabecalho(planilha)
        total_linhas = self._escrever_linhas(planilha, resultados_por_materia, apenas_divergencias)
        self._aplicar_layout(planilha, total_linhas)
        self._escrever_aba_resumo(
            workbook, resumo_geral, resultados_por_materia, apenas_manual, apenas_conferencia
        )

        workbook.save(caminho_saida)
        self._logger.info("Relatório multi-matéria salvo em '%s'.", caminho_saida)
        return caminho_saida

    def _preenchimentos(self) -> dict[StatusComparacao, PatternFill]:
        return {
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

    def _escrever_cabecalho(self, planilha) -> None:
        fonte = Font(color=self.estilo.cor_texto_cabecalho, bold=True)
        preenchimento = PatternFill(
            start_color=_argb(self.estilo.cor_cabecalho),
            end_color=_argb(self.estilo.cor_cabecalho),
            fill_type="solid",
        )
        for coluna_idx, titulo in enumerate(COLUNAS_RELATORIO_MULTI, start=1):
            celula = planilha.cell(row=1, column=coluna_idx, value=titulo)
            celula.font = fonte
            celula.fill = preenchimento
            celula.alignment = Alignment(horizontal="center", vertical="center")

    def _escrever_linhas(
        self,
        planilha,
        resultados_por_materia: Sequence[ResultadoMateria],
        apenas_divergencias: bool,
    ) -> int:
        preenchimentos = self._preenchimentos()
        linha_idx = 2

        for item in resultados_por_materia:
            linhas = (
                [r for r in item.resultados if r.status is not StatusComparacao.OK]
                if apenas_divergencias
                else list(item.resultados)
            )
            for resultado in linhas:
                valores = (
                    item.materia,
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
                linha_idx += 1

        return linha_idx - 2

    def _aplicar_layout(self, planilha, total_linhas: int) -> None:
        planilha.freeze_panes = "A2"
        ultima_coluna_letra = get_column_letter(len(COLUNAS_RELATORIO_MULTI))
        ultima_linha = max(total_linhas + 1, 1)
        planilha.auto_filter.ref = f"A1:{ultima_coluna_letra}{ultima_linha}"

        for coluna_idx in range(1, len(COLUNAS_RELATORIO_MULTI) + 1):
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

    def _escrever_aba_resumo(
        self,
        workbook,
        resumo_geral: ResumoComparacao,
        resultados_por_materia: Sequence[ResultadoMateria],
        apenas_manual: Sequence[str],
        apenas_conferencia: Sequence[str],
    ) -> None:
        aba = workbook.create_sheet("Resumo")
        fonte_titulo = Font(bold=True, size=13)
        fonte_rotulo = Font(bold=True)

        aba["A1"] = "Resumo da Conferência de Gabaritos (Multi-Matéria)"
        aba["A1"].font = fonte_titulo

        linhas_resumo = [
            ("Total de questões analisadas", resumo_geral.total_questoes),
            ("Questões OK", resumo_geral.questoes_ok),
            ("Questões divergentes", resumo_geral.questoes_divergentes),
            ("IDs ausentes (em apenas um arquivo)", resumo_geral.ids_ausentes),
            ("Gabaritos vazios", resumo_geral.gabaritos_vazios),
            ("Percentual de acerto", f"{resumo_geral.percentual_acerto:.2f}%"),
            ("Tempo de execução (s)", round(resumo_geral.tempo_execucao_segundos, 2)),
            ("Matérias comparadas", len(resultados_por_materia)),
        ]

        idx = 3
        for rotulo, valor in linhas_resumo:
            aba.cell(row=idx, column=1, value=rotulo).font = fonte_rotulo
            aba.cell(row=idx, column=2, value=valor)
            idx += 1

        idx += 1
        aba.cell(row=idx, column=1, value="Detalhamento por Matéria").font = fonte_rotulo
        idx += 1

        cabecalhos = ("Matéria", "Total", "OK", "Divergentes", "Ausentes", "Vazios", "% Acerto")
        for coluna_idx, titulo in enumerate(cabecalhos, start=1):
            aba.cell(row=idx, column=coluna_idx, value=titulo).font = fonte_rotulo
        idx += 1

        for item in resultados_por_materia:
            r = item.resumo
            valores = (
                item.materia,
                r.total_questoes,
                r.questoes_ok,
                r.questoes_divergentes,
                r.ids_ausentes,
                r.gabaritos_vazios,
                f"{r.percentual_acerto:.2f}%",
            )
            for coluna_idx, valor in enumerate(valores, start=1):
                aba.cell(row=idx, column=coluna_idx, value=valor)
            idx += 1

        if apenas_manual:
            idx += 1
            aba.cell(
                row=idx, column=1, value="Matérias só no MANUAL (sem par na conferência):"
            ).font = fonte_rotulo
            idx += 1
            for nome in apenas_manual:
                aba.cell(row=idx, column=1, value=nome)
                idx += 1

        if apenas_conferencia:
            idx += 1
            aba.cell(
                row=idx, column=1, value="Matérias só na CONFERÊNCIA (sem par no manual):"
            ).font = fonte_rotulo
            idx += 1
            for nome in apenas_conferencia:
                aba.cell(row=idx, column=1, value=nome)
                idx += 1

        aba.column_dimensions["A"].width = 40
        aba.column_dimensions["B"].width = 20

    @staticmethod
    def _gerar_caminho_arquivo(pasta_saida: Path) -> Path:
        marca_tempo = datetime.now().strftime("%Y%m%d_%H%M%S")
        caminho_base = pasta_saida / f"relatorio_multi_materia_{marca_tempo}.xlsx"

        if not caminho_base.exists():
            return caminho_base

        contador = 2
        while True:
            caminho_candidato = (
                pasta_saida / f"relatorio_multi_materia_{marca_tempo}_{contador}.xlsx"
            )
            if not caminho_candidato.exists():
                return caminho_candidato
            contador += 1


def _argb(cor_hex_rgb: str) -> str:
    return f"FF{cor_hex_rgb}"
