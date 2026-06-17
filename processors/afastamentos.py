"""Processador de RELAÇÃO DE AFASTAMENTOS NO PERÍODO.

Saída (aba "Planilha1"):
    A: Nome | B: Início | C: Fim | D: Motivo do Afastamento

Implementação por COLUNAS detectadas no cabeçalho — ver common.py.
"""
from __future__ import annotations

from datetime import datetime, date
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
    to_date as _to_date,
)


COR_CABEC = PatternFill(
    start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid"
)
COR_LISTRA = PatternFill(
    start_color="FFF2F2F2", end_color="FFF2F2F2", fill_type="solid"
)


def processar_afastamentos(
    src_path: str,
    empresa: str,
    *,
    periodo_inicio: Optional[date] = None,
    periodo_fim: Optional[date] = None,
) -> Workbook:
    wb_in = carregar_workbook(src_path)
    ws_in = wb_in.active

    cab = encontrar_cabecalho_intervalos(
        ws_in,
        grupos_sinonimos=[
            ["nome"],
            ["inicio", "início"],
            ["fim"],
            ["motivo do afastamento", "motivo"],
        ],
    )
    if not cab:
        raise RuntimeError(
            "Não encontrei o cabeçalho esperado (Nome, Início, Fim, Motivo). "
            "Confira se o arquivo é mesmo a 'Relação de Afastamentos no Período' "
            "exportada do Domínio Sistemas."
        )
    iv_nome = cab["nome"]
    iv_ini = cab["inicio"]
    iv_fim = cab["fim"]
    iv_motivo = cab["motivo do afastamento"]
    desfazer_merges(ws_in)

    # Saída
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"
    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value="AFASTAMENTOS").font = Font(bold=True, size=12)
    for i, r in enumerate(["Nome", "Início", "Fim", "Motivo do Afastamento"], start=1):
        c = ws_out.cell(row=3, column=i, value=r)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
        c.fill = COR_CABEC

    out_row = 4
    proximo_listra = False
    nome_atual = None

    for r in range(1, ws_in.max_row + 1):
        if primeira_celula_eh_lixo(ws_in, r):
            continue
        nome = valor_em_intervalo(ws_in, r, iv_nome)
        if not isinstance(nome, str) or len(nome.strip()) < 3:
            continue
        # rejeita cabeçalho repetido
        if nome.strip().lower() in ("nome", "nome do empregado", "empregado"):
            continue
        inicio = _to_date(valor_em_intervalo(ws_in, r, iv_ini))
        fim = _to_date(valor_em_intervalo(ws_in, r, iv_fim))
        motivo = valor_em_intervalo(ws_in, r, iv_motivo)
        if inicio is None or not motivo:
            continue

        # Filtro de período (intersecção). Se não informado, mantém tudo.
        if periodo_inicio and periodo_fim:
            fm = fim if fim is not None else date(9999, 12, 31)
            if fm < periodo_inicio or inicio > periodo_fim:
                continue

        nome_str = str(nome).strip()
        motivo_str = str(motivo).strip()

        # alterna cor por NOME (mesmo nome → mesma cor; nome novo → inverte)
        if nome_str != nome_atual:
            proximo_listra = not proximo_listra
            nome_atual = nome_str
        usar_listra = proximo_listra

        ws_out.cell(row=out_row, column=1, value=nome_str)
        c_ini = ws_out.cell(row=out_row, column=2, value=inicio)
        c_ini.number_format = "DD/MM/YYYY"
        c_ini.alignment = Alignment(horizontal="center")
        if fim is not None:
            c_fim = ws_out.cell(row=out_row, column=3, value=fim)
            c_fim.number_format = "DD/MM/YYYY"
            c_fim.alignment = Alignment(horizontal="center")
        ws_out.cell(row=out_row, column=4, value=motivo_str)
        if usar_listra:
            for c in range(1, 5):
                ws_out.cell(row=out_row, column=c).fill = COR_LISTRA
        out_row += 1

    larguras = {1: 38, 2: 13, 3: 13, 4: 38}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"
    return wb_out
