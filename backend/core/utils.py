"""Funções utilitárias: normalização de texto/gabarito e detecção de colunas.

Portado sem alterações de lógica do projeto desktop original (utils.py).
"""

from __future__ import annotations

import logging
import re
import unicodedata
from pathlib import Path
from typing import Iterable, Sequence

from .config import LOG_FILE


def configurar_logging(nivel: int = logging.INFO) -> logging.Logger:
    """Configura e retorna o logger raiz da aplicação (evita handlers duplicados)."""
    logger = logging.getLogger("gabarito_app")
    logger.setLevel(nivel)

    if logger.handlers:
        return logger

    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)

    formato = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    handler_arquivo = logging.FileHandler(LOG_FILE, encoding="utf-8")
    handler_arquivo.setFormatter(formato)

    handler_console = logging.StreamHandler()
    handler_console.setFormatter(formato)

    logger.addHandler(handler_arquivo)
    logger.addHandler(handler_console)

    return logger


def normalizar_texto(valor: object) -> str:
    """Normaliza um valor textual para comparação robusta (remove acento/espaço/caixa)."""
    if valor is None:
        return ""

    texto = str(valor).strip()
    if texto.lower() in {"nan", "none", "nat"}:
        return ""

    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))

    texto = texto.lower()
    texto = re.sub(r"[\s_\.\-]+", "", texto)

    return texto


def normalizar_gabarito(valor: object) -> str:
    """Normaliza um valor de gabarito para comparação (ex.: 'A', ' a ', 'a)')."""
    texto = normalizar_texto(valor)
    texto = re.sub(r"[^a-z0-9]", "", texto)
    return texto.upper()


def detectar_coluna(
    colunas_disponiveis: Sequence[str], nomes_aceitos: Iterable[str]
) -> str | None:
    """Detecta qual coluna de uma planilha corresponde a um campo esperado."""
    aceitos_normalizados = {normalizar_texto(nome) for nome in nomes_aceitos}

    for coluna in colunas_disponiveis:
        if normalizar_texto(coluna) in aceitos_normalizados:
            return coluna

    return None


def validar_extensao_arquivo(caminho: Path, extensoes_validas: Sequence[str]) -> bool:
    """Verifica se um arquivo possui uma das extensões permitidas."""
    return caminho.suffix.lower() in {ext.lower() for ext in extensoes_validas}


def formatar_tempo_execucao(segundos: float) -> str:
    """Formata um intervalo de tempo em segundos para texto legível."""
    if segundos < 60:
        return f"{segundos:.2f}s"

    minutos = int(segundos // 60)
    restante = segundos % 60
    return f"{minutos}m {restante:.1f}s"
