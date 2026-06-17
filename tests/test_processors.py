"""Testes de fumaça para os processadores.

Estes testes assumem que uma pasta `samples/` está disponível na raiz do
repositório com alguns arquivos .xls reais (NÃO commitados, ver .gitignore).
Caso a pasta não exista, os testes são pulados.
"""
import sys
from pathlib import Path
from datetime import date

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
SAMPLES = ROOT.parent / "input"

from processors import (
    processar_faltas,
    processar_ferias,
    processar_afastamentos,
    processar_rescisoes_avisos,
    carregar_workbook,
    detectar_tipo_relatorio,
)


def _has(name: str) -> Path:
    p = SAMPLES / name
    if not p.exists():
        pytest.skip(f"amostra ausente: {p}")
    return p


def _empregados(wb):
    return sum(
        1 for r in wb.active.iter_rows(min_row=4, values_only=True)
        if r and r[0]
    )


def test_deteccao_automatica_tipo():
    casos = [
        ("faltas_lider_comercial.xls",   "FALTAS"),
        ("ferias_lider_comercial.xls",   "FERIAS"),
        ("afastamentos_lider_multi.xls", "AFASTAMENTOS"),
        ("avisos_lider_multi.xls",       "AVISOS"),
        ("rescisoes_lider_multi.xls",    "RESCISOES"),
    ]
    for nome, esperado in casos:
        p = _has(nome)
        wb = carregar_workbook(str(p))
        assert detectar_tipo_relatorio(wb.active) == esperado, nome


def test_faltas_dias_inteiro():
    p = _has("faltas_lider_comercial.xls")
    wb = processar_faltas(str(p), "LIDER LIMPE COMERCIAL")
    assert _empregados(wb) > 0
    # Coluna 3 deve ser inteiro
    for r in range(4, wb.active.max_row + 1):
        v = wb.active.cell(row=r, column=3).value
        if v is not None:
            assert isinstance(v, int), f"valor não-inteiro: {v!r}"
            assert v > 15, f"valor {v} <= 15 não deveria estar no resultado"


def test_ferias():
    p = _has("ferias_lider_comercial.xls")
    wb = processar_ferias(str(p), "LIDER LIMPE COMERCIAL")
    assert _empregados(wb) > 0
    # Cada linha com nome deve ter pelo menos Início preenchido
    for r in range(4, wb.active.max_row + 1):
        nome = wb.active.cell(row=r, column=1).value
        ini = wb.active.cell(row=r, column=2).value
        if nome:
            assert ini is not None, f"R{r} '{nome}' sem início"


def test_afastamentos_aceita_modificado():
    """Crítico: arquivo que o usuário abriu/salvou no Excel não pode quebrar."""
    p = _has("afastamentos_ativa_modificado_teste.xls")
    wb = processar_afastamentos(str(p), "ATIVA")
    n = _empregados(wb)
    assert n >= 5, f"esperado >=5 registros, achei {n}"


def test_afastamentos_aceita_fim_vazio():
    p = _has("afastamentos_lider_multi.xls")
    wb = processar_afastamentos(str(p), "LIDER MULTI")
    # arquivo original tem afastamento sem data fim — não pode crashar
    assert _empregados(wb) > 0


def test_avisos_tipos_certos():
    p = _has("avisos_lider_multi.xls")
    wb = processar_rescisoes_avisos(str(p), "LIDER MULTI")
    tipos = {
        wb.active.cell(row=r, column=6).value
        for r in range(4, wb.active.max_row + 1)
    } - {None}
    assert tipos.issubset({"EMPRESA", "Colaborador"})


def test_rescisoes_motivo_maiusculo():
    p = _has("rescisoes_lider_multi.xls")
    wb = processar_rescisoes_avisos(str(p), "LIDER MULTI")
    encontrou_motivo = False
    for r in range(4, wb.active.max_row + 1):
        m = wb.active.cell(row=r, column=7).value
        if m:
            encontrou_motivo = True
            assert m == m.upper(), f"motivo não está em CAIXA ALTA: {m!r}"
    assert encontrou_motivo


def test_rescisoes_formula_data():
    """Coluna D deve ser fórmula com formato de data."""
    p = _has("rescisoes_lider_multi.xls")
    wb = processar_rescisoes_avisos(str(p), "LIDER MULTI")
    encontrou_formula = False
    for r in range(4, wb.active.max_row + 1):
        cell = wb.active.cell(row=r, column=4)
        if cell.value and str(cell.value).startswith("="):
            encontrou_formula = True
            assert cell.number_format == "DD/MM/YYYY"
            assert '""' in str(cell.value), "fórmula deve retornar string vazia se C=E"
    assert encontrou_formula
