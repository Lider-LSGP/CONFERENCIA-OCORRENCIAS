"""Processador de FALTAS MÊS TODO.

Entrada (relatório de Movimentos – Rubrica 8792 DIAS FALTAS).
Cabeçalho típico: Código | Nome | Referência | Valor calculado | Valor informado | Tipo | Unidade

Saída (aba "Planilha1"):
    A: Nome  |  B: Referência (MM/AAAA)  |  C: Valor informado (dias, INTEIRO)
    D: Unidade ("Dias")

Filtro: por padrão mantemos somente colaboradores com mais de 15 dias
(faltas próximas de mês cheio, considerando escalas 12x36 e 5x2 com
feriados).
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
    valor_em_intervalo,
    primeira_celula_eh_lixo,
)


COR_CABEC = PatternFill(
    start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid"
)


def _ref_mm_aaaa(v) -> Optional[str]:
    if v is None:
        return None
    s = str(v).strip()
    if len(s) == 7 and s[2] == "/" and s[:2].isdigit() and s[3:].isdigit():
        return s
    return None


def _dias_inteiro(v) -> Optional[int]:
    """Converte 25, "25", "25,00", "25.00", "25,5", etc. para int (arredonda)."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = str(v).strip().replace(".", "").replace(",", ".")
        if not s:
            return None
        try:
            f = float(s)
        except ValueError:
            return None
    if f < 0 or f > 31:
        return None
    return int(round(f))


def processar_faltas(
    src_path: str,
    empresa: str,
    *,
    dias_min: int = 15,
) -> Workbook:
    """Processa 'Faltas mês todo'.

    dias_min: mantém apenas colaboradores com valor informado > dias_min.
              Padrão 15 (faltas tipicamente de mês inteiro).
    """
    wb_in = carregar_workbook(src_path)
    ws_in = wb_in.active

    # PRIMEIRO localiza intervalos do cabeçalho (ainda com mesclagens);
    # depois desfaz as mesclagens.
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
            "Valor informado). Confira se é o relatório de Movimentos com "
            "Rubrica 8792 - DIAS FALTAS."
        )
    iv_nome = cab["nome"]
    iv_ref = cab["referencia"]
    iv_vinf = cab["valor informado"]
    desfazer_merges(ws_in)

    # Saída
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"
    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value="FALTAS MÊS TODO").font = Font(bold=True, size=12)
    for i, r in enumerate(["Nome", "Referência", "Valor informado", "Unidade"], start=1):
        c = ws_out.cell(row=3, column=i, value=r)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
        c.fill = COR_CABEC

    out_row = 4
    for r in range(1, ws_in.max_row + 1):
        if primeira_celula_eh_lixo(ws_in, r):
            continue
        nome = valor_em_intervalo(ws_in, r, iv_nome)
        if not isinstance(nome, str) or len(nome.strip()) < 3:
            continue
        if nome.strip().lower() in ("nome", "nome do empregado", "empregado", "empregados"):
            continue
        ref = _ref_mm_aaaa(valor_em_intervalo(ws_in, r, iv_ref))
        dias = _dias_inteiro(valor_em_intervalo(ws_in, r, iv_vinf))
        if not ref or dias is None:
            continue
        if dias <= dias_min:
            continue
        ws_out.cell(row=out_row, column=1, value=nome.strip())
        c_ref = ws_out.cell(row=out_row, column=2, value=ref)
        c_ref.alignment = Alignment(horizontal="center")
        c_dias = ws_out.cell(row=out_row, column=3, value=dias)
        c_dias.alignment = Alignment(horizontal="center")
        c_dias.number_format = "0"  # apenas inteiro
        c_un = ws_out.cell(row=out_row, column=4, value="Dias")
        c_un.alignment = Alignment(horizontal="center")
        out_row += 1

    larguras = {1: 38, 2: 14, 3: 18, 4: 10}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"
    return wb_out
