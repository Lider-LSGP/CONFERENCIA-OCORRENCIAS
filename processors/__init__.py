"""Processadores de planilhas do Domínio Sistemas para LiderLimpe Group."""
from .common import (
    carregar_workbook,
    data_emissao_relatorio,
    detectar_tipo_relatorio,
    periodo_referencia,
)
from .faltas import processar_faltas
from .ferias import processar_ferias
from .afastamentos import processar_afastamentos
from .rescisoes import processar_rescisoes_avisos

__all__ = [
    "carregar_workbook",
    "data_emissao_relatorio",
    "detectar_tipo_relatorio",
    "periodo_referencia",
    "processar_faltas",
    "processar_ferias",
    "processar_afastamentos",
    "processar_rescisoes_avisos",
]
