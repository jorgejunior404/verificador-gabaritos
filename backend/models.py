"""
Schemas de request/response da API.
"""
from pydantic import BaseModel
from typing import List, Optional


class QuestaoResultado(BaseModel):
    materia: str
    id: str
    gabarito_oficial: str
    gabarito_conferencia: str
    status: str
    observacao: str


class ResumoPorMateria(BaseModel):
    materia: str
    total_questoes: int
    questoes_ok: int
    questoes_divergentes: int
    ids_ausentes: int
    gabaritos_vazios: int
    percentual_acerto: float


class ResumoResultado(BaseModel):
    total_questoes: int
    questoes_ok: int
    questoes_divergentes: int
    ids_ausentes: int
    gabaritos_vazios: int
    percentual_acerto: float
    tempo_execucao_segundos: float
    materias_comparadas: int
    detalhamento_por_materia: List[ResumoPorMateria] = []
    materias_apenas_manual: List[str] = []
    materias_apenas_conferencia: List[str] = []


class VerificacaoResponse(BaseModel):
    resumo: ResumoResultado
    resultados: List[QuestaoResultado]
    download_url: str
    status: str = "ok"
    mensagem: Optional[str] = None


class HealthResponse(BaseModel):
    status: str
    versao: str
