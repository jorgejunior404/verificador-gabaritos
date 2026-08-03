"""
Verificador de Gabaritos - API Web (multi-matéria)

Recebe dois arquivos Excel multi-aba: o MANUAL (uma aba por matéria, ex.:
"MATEMÁTICA- CONTROLE") e a Planilha de Conferência (mesma estrutura,
espelhando as matérias). Casa cada matéria por nome de aba e roda a mesma
lógica de comparação do app desktop original (comparador.py) para cada par.
"""
import shutil
import tempfile
from pathlib import Path

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from core.comparador import Comparador
from core.config import REPORTS_DIR, EXTENSOES_SUPORTADAS
from core.excel import (
    ArquivoNaoEncontradoError,
    ColunaNaoEncontradaError,
    ExtensaoInvalidaError,
    LeitorPlanilha,
    PlanilhaVaziaError,
)
from core.multi_materia import comparar_por_materia
from core.relatorio_multi import GeradorRelatorioMulti
from core.utils import configurar_logging, normalizar_texto
from models import HealthResponse, VerificacaoResponse

logger = configurar_logging()

app = FastAPI(
    title="Verificador de Gabaritos API",
    description="Compara o MANUAL (multi-aba, por matéria) contra a Planilha de Conferência e gera relatório de divergências.",
    version="2.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

REPORTS_DIR.mkdir(parents=True, exist_ok=True)


@app.get("/health", response_model=HealthResponse)
def health():
    return {"status": "ok", "versao": "2.0.0"}


@app.post("/materias")
async def listar_materias(arquivo: UploadFile = File(...)):
    """
    Lê um arquivo e retorna a lista de matérias que o programa reconheceu
    nele (seja no formato multi-aba ou aba única com coluna Matéria),
    junto com a quantidade de questões de cada uma.

    Usado pelo frontend para deixar o usuário escolher quais
    matérias/abas incluir antes de rodar a comparação completa.
    """
    caminho = _salvar_upload_temporario(arquivo)
    try:
        leitor = LeitorPlanilha(logger=logger)
        materias = leitor.ler_materias(caminho, ignorar_ambiguos=False)
    except (
        ArquivoNaoEncontradoError,
        ExtensaoInvalidaError,
        ColunaNaoEncontradaError,
        PlanilhaVaziaError,
    ) as erro:
        raise HTTPException(status_code=400, detail=str(erro))
    finally:
        caminho.unlink(missing_ok=True)

    return {
        "materias": [
            {"nome": nome, "total_questoes": len(questoes)}
            for nome, questoes in sorted(
                (nome, questoes) for nome, questoes in materias.values()
            )
        ]
    }


def _salvar_upload_temporario(arquivo: UploadFile) -> Path:
    sufixo = Path(arquivo.filename).suffix.lower()
    with tempfile.NamedTemporaryFile(delete=False, suffix=sufixo) as tmp:
        shutil.copyfileobj(arquivo.file, tmp)
        return Path(tmp.name)


@app.post("/verificar", response_model=VerificacaoResponse)
async def verificar(
    gabarito_oficial: UploadFile = File(...),
    planilha_conferencia: UploadFile = File(...),
    apenas_divergencias: bool = Form(True),
    restringir_ao_revisado: bool = Form(False),
    materias_manual_selecionadas: str = Form(""),
    materias_conferencia_selecionadas: str = Form(""),
):
    """
    Compara o MANUAL (gabarito oficial, multi-aba por matéria) contra a
    Planilha de Conferência (mesma estrutura). Casa cada matéria por nome
    de aba e roda a comparação questão a questão dentro de cada par.

    Se ``restringir_ao_revisado`` for True, questões do MANUAL ausentes na
    conferência são ignoradas (não contam como erro) — útil quando a
    conferência é só um recorte do universo total de questões.

    ``materias_manual_selecionadas`` e ``materias_conferencia_selecionadas``
    são listas de nomes de matéria separadas por "||" (ver GET /materias).
    Se vazias, TODAS as matérias detectadas são usadas (comportamento
    padrão). Se preenchidas, restringe a comparação só às matérias
    escolhidas pelo usuário.
    """
    caminho_manual = _salvar_upload_temporario(gabarito_oficial)
    caminho_conferencia = _salvar_upload_temporario(planilha_conferencia)

    def _filtrar_selecionadas(
        materias: dict[str, tuple[str, list]], selecionadas_raw: str
    ) -> dict[str, tuple[str, list]]:
        nomes_selecionados = [n.strip() for n in selecionadas_raw.split("||") if n.strip()]
        if not nomes_selecionados:
            return materias
        nomes_normalizados = {normalizar_texto(n) for n in nomes_selecionados}
        return {
            chave: (nome, questoes)
            for chave, (nome, questoes) in materias.items()
            if normalizar_texto(nome) in nomes_normalizados
        }

    try:
        leitor = LeitorPlanilha(logger=logger)
        materias_manual = leitor.ler_materias(caminho_manual, ignorar_ambiguos=False)
        materias_conferencia = leitor.ler_materias(caminho_conferencia, ignorar_ambiguos=True)

        materias_manual = _filtrar_selecionadas(materias_manual, materias_manual_selecionadas)
        materias_conferencia = _filtrar_selecionadas(
            materias_conferencia, materias_conferencia_selecionadas
        )

        comparador = Comparador(logger=logger)
        resultados_por_materia, resumo_geral, apenas_manual, apenas_conferencia = (
            comparar_por_materia(
                comparador,
                materias_manual,
                materias_conferencia,
                restringir_ao_universo_conferencia=restringir_ao_revisado,
            )
        )

        if not resultados_por_materia:
            nomes_manual = ", ".join(nome for nome, _ in materias_manual.values())
            nomes_conferencia = ", ".join(nome for nome, _ in materias_conferencia.values())
            raise HTTPException(
                status_code=400,
                detail=(
                    "Nenhuma matéria em comum foi encontrada entre os dois arquivos "
                    f"(comparando pelo nome da aba). Matérias no MANUAL: {nomes_manual}. "
                    f"Matérias na Conferência: {nomes_conferencia}."
                ),
            )

        gerador = GeradorRelatorioMulti(logger=logger)
        caminho_relatorio = gerador.gerar(
            resultados_por_materia,
            resumo_geral,
            REPORTS_DIR,
            apenas_manual=apenas_manual,
            apenas_conferencia=apenas_conferencia,
            apenas_divergencias=apenas_divergencias,
        )

    except (
        ArquivoNaoEncontradoError,
        ExtensaoInvalidaError,
        ColunaNaoEncontradaError,
        PlanilhaVaziaError,
    ) as erro:
        raise HTTPException(status_code=400, detail=str(erro))
    except HTTPException:
        raise
    except Exception as erro:  # noqa: BLE001
        logger.exception("Erro inesperado ao processar a comparação.")
        raise HTTPException(status_code=500, detail=f"Erro inesperado: {erro}")
    finally:
        caminho_manual.unlink(missing_ok=True)
        caminho_conferencia.unlink(missing_ok=True)

    mensagem = None
    avisos = []
    if apenas_manual:
        avisos.append(f"Matérias só no MANUAL (ignoradas): {', '.join(apenas_manual)}")
    if apenas_conferencia:
        avisos.append(f"Matérias só na Conferência (ignoradas): {', '.join(apenas_conferencia)}")
    if avisos:
        mensagem = " | ".join(avisos)

    return VerificacaoResponse(
        resumo={
            "total_questoes": resumo_geral.total_questoes,
            "questoes_ok": resumo_geral.questoes_ok,
            "questoes_divergentes": resumo_geral.questoes_divergentes,
            "ids_ausentes": resumo_geral.ids_ausentes,
            "gabaritos_vazios": resumo_geral.gabaritos_vazios,
            "percentual_acerto": resumo_geral.percentual_acerto,
            "tempo_execucao_segundos": resumo_geral.tempo_execucao_segundos,
            "materias_comparadas": len(resultados_por_materia),
            "detalhamento_por_materia": [
                {
                    "materia": item.materia,
                    "total_questoes": item.resumo.total_questoes,
                    "questoes_ok": item.resumo.questoes_ok,
                    "questoes_divergentes": item.resumo.questoes_divergentes,
                    "ids_ausentes": item.resumo.ids_ausentes,
                    "gabaritos_vazios": item.resumo.gabaritos_vazios,
                    "percentual_acerto": item.resumo.percentual_acerto,
                }
                for item in resultados_por_materia
            ],
            "materias_apenas_manual": apenas_manual,
            "materias_apenas_conferencia": apenas_conferencia,
        },
        resultados=[
            {
                "materia": item.materia,
                "id": r.id,
                "gabarito_oficial": r.gabarito_oficial,
                "gabarito_conferencia": r.gabarito_conferencia,
                "status": r.status.value,
                "observacao": r.observacao,
            }
            for item in resultados_por_materia
            for r in item.resultados
        ],
        download_url=f"/baixar/{caminho_relatorio.name}",
        mensagem=mensagem,
    )


@app.get("/baixar/{nome_arquivo}")
def baixar_relatorio(nome_arquivo: str):
    """Serve o relatório .xlsx gerado para download."""
    nome_seguro = Path(nome_arquivo).name
    caminho = REPORTS_DIR / nome_seguro

    if not caminho.exists() or not caminho.is_relative_to(REPORTS_DIR):
        raise HTTPException(status_code=404, detail="Relatório não encontrado.")

    return FileResponse(
        caminho,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=nome_seguro,
    )


# Serve o frontend estático (index.html, style.css, script.js) na raiz "/"
app.mount("/", StaticFiles(directory="../frontend", html=True), name="frontend")
