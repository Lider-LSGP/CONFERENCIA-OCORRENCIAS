"""Processador de FALTAS MÊS TODO.

Entrada: relatório de Movimentos do Domínio (Rubrica 8792 - DIAS FALTAS).
Cabeçalho típico: Código | Nome | Referência | Valor calculado |
Valor informado | Tipo | Unidade | Local de trabalho | ...

Saída (aba "Planilha1"):
    A: Nome
    B: Referência (MM/AAAA)
    C: Valor informado (dias, INTEIRO — sem vírgula, sem ",00")
    D: Unidade ("Dias")

Filtro fixo: mantém apenas colaboradores com **mais de 15 dias** de falta
(recorte de "faltas de mês inteiro", considerando escalas 12x36, 5x2 e
feriados). Preserva a ordem original do relatório do Domínio.
"""
from __future__ import annotations

from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .common import (
    carregar_workbook,
    desfazer_merges,
    encontrar_cabecalho_intervalos,
    primeira_celula_eh_lixo,
    valor_em_intervalo,
)


COR_CABEC = PatternFill(start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid")

# Filtro fixo: MAIS DE 15 dias (>15). 
DIAS_MIN_PADRAO = 15


def _ref_mm_aaaa(v) -> Optional[str]:
    if v is None:
        return None
    s = str(v).strip()
    if len(s) == 7 and s[2] == "/" and s[:2].isdigit() and s[3:].isdigit():
        return s
    return None


def _dias_inteiro(v) -> Optional[int]:
    """Converte 25 / "25" / "25,00" / "25.00" / 25.0 → 25 (int, arredondado)."""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = str(v).strip()
        if not s:
            return None
        # Remove separador de milhar do padrão BR e converte vírgula em ponto
        s = s.replace(".", "").replace(",", ".")
        try:
            f = float(s)
        except ValueError:
            return None
    if f < 0 or f > 31:
        return None
    return int(round(f))


def processar_faltas(src_path: str, empresa: str) -> Workbook:
    wb_in = carregar_workbook(src_path)
    ws_in = wb_in.active

    cab = encontrar_cabecalho_intervalos(
        ws_in,
        grupos_sinonimos=[
            ["nome"],
            ["referencia"],
            ["valor informado"],
        ],
        max_linhas=40,
    )
    if not cab:
        raise RuntimeError(
            "Não encontrei o cabeçalho esperado de FALTAS (Nome, Referência, "
            "Valor informado). Confirme se é o relatório de Movimentos com "
            "Rubrica 8792 - DIAS FALTAS."
        )
    iv_nome = cab["nome"]
    iv_ref = cab["referencia"]
    iv_vinf = cab["valor informado"]
    desfazer_merges(ws_in)

    # ------ Saída ------
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"

    # Linha 1: título
    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value="FALTAS MÊS TODO").font = Font(bold=True, size=12)

    # Linha 3: cabeçalho da tabela
    for i, rot in enumerate(["Nome", "Referência", "Valor informado", "Unidade"], start=1):
        c = ws_out.cell(row=3, column=i, value=rot)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
        c.fill = COR_CABEC

    # ------ Dados ------
    out_row = 4
    for r in range(1, ws_in.max_row + 1):
        if primeira_celula_eh_lixo(ws_in, r):
            continue
        nome = valor_em_intervalo(ws_in, r, iv_nome)
        if not isinstance(nome, str) or len(nome.strip()) < 3:
            continue
        if nome.strip().lower() in ("nome", "nome do empregado",
                                    "empregado", "empregados"):
            continue
        ref = _ref_mm_aaaa(valor_em_intervalo(ws_in, r, iv_ref))
        dias = _dias_inteiro(valor_em_intervalo(ws_in, r, iv_vinf))
        if not ref or dias is None:
            continue
        if dias <= DIAS_MIN_PADRAO:
            continue

        ws_out.cell(row=out_row, column=1, value=nome.strip())
        c_ref = ws_out.cell(row=out_row, column=2, value=ref)
        c_ref.alignment = Alignment(horizontal="center")
        c_dias = ws_out.cell(row=out_row, column=3, value=dias)
        c_dias.alignment = Alignment(horizontal="center")
        c_dias.number_format = "0"
        c_un = ws_out.cell(row=out_row, column=4, value="Dias")
        c_un.alignment = Alignment(horizontal="center")
        out_row += 1

    # Larguras iguais às da planilha manual
    larguras = {1: 38.0, 2: 14.0, 3: 18.0, 4: 10.7}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"

    return wb_out
