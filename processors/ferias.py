"""Processador de RELAÇÃO DE FÉRIAS CALCULADAS.

Estrutura da entrada (Domínio):
    Cabeçalho real (linha ~6):
        Código | Nome do empregado | Aquisitivo (Início/Fim) | Ferias (Início/Fim) | Abono | ...
    Para cada empregado:
        Linha N:    Código, Nome, Aquisitivo-Início,  Ferias-Início,  valores ...
        Linha N+1:  (vazio), (vazio), Aquisitivo-Fim, Ferias-Fim,     ...
        Linha N+2:  em branco

Saída (3 colunas, listrado cinza/branco):
    A: Nome  |  B: Início  |  C: Fim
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
    _norm,
)


COR_CABEC = PatternFill(start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid")
COR_LISTRA = PatternFill(start_color="FFF2F2F2", end_color="FFF2F2F2", fill_type="solid")


def _eh_nome_real(v) -> bool:
    if not isinstance(v, str):
        return False
    s = v.strip()
    if len(s) < 4 or ":" in s:
        return False
    if s.replace(".", "").replace(",", "").isdigit():
        return False
    # rótulos comuns que não são nome
    return _norm(s) not in (
        "inicio", "fim", "ferias", "aquisitivo", "abono", "nome do empregado",
        "empregado", "nome", "codigo", "vlor.ferias", "abo.pecun.",
        "1/3 fer./abono", "desc.prev.", "total do servico", "total da empresa",
    )


def processar_ferias(src_path: str, empresa: str) -> Workbook:
    wb_in = carregar_workbook(src_path)
    ws_in = wb_in.active

    cab = encontrar_cabecalho_intervalos(
        ws_in,
        grupos_sinonimos=[
            ["nome do empregado", "nome"],
            ["ferias"],
        ],
    )
    if not cab:
        raise RuntimeError(
            "Não encontrei o cabeçalho de FÉRIAS (Nome do empregado, Férias). "
            "Verifique se este é o relatório certo do Domínio Sistemas."
        )
    iv_nome = cab["nome do empregado"]
    iv_ferias = cab["ferias"]
    desfazer_merges(ws_in)

    # Saída
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"
    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value="RELAÇÃO DE FÉRIAS").font = Font(bold=True, size=12)
    for i, r in enumerate(["Nome do empregado", "Início", "Fim"], start=1):
        c = ws_out.cell(row=3, column=i, value=r)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
        c.fill = COR_CABEC

    out_row = 4
    usar_listra = False
    nome_anterior = None

    # Varre todas as linhas de dados.
    r = 1
    while r <= ws_in.max_row:
        if primeira_celula_eh_lixo(ws_in, r):
            r += 1
            continue
        nome_val = valor_em_intervalo(ws_in, r, iv_nome)
        if _eh_nome_real(nome_val):
            inicio = _to_date(valor_em_intervalo(ws_in, r, iv_ferias))
            # Procura "Fim" nas próximas linhas até encontrar NOVO nome ou fim do arquivo
            fim = None
            r_fim = r + 1
            while r_fim <= ws_in.max_row and r_fim <= r + 5:  # janela curta
                v_nome_test = valor_em_intervalo(ws_in, r_fim, iv_nome)
                if _eh_nome_real(v_nome_test):
                    break  # próximo empregado começou
                v_fim_test = _to_date(valor_em_intervalo(ws_in, r_fim, iv_ferias))
                if v_fim_test is not None:
                    fim = v_fim_test
                    break
                r_fim += 1

            if inicio is not None:
                nome_limpo = nome_val.strip()
                # alterna listra apenas quando o nome muda
                if nome_limpo != nome_anterior:
                    usar_listra = not usar_listra
                    nome_anterior = nome_limpo
                ws_out.cell(row=out_row, column=1, value=nome_limpo)
                c_ini = ws_out.cell(row=out_row, column=2, value=inicio)
                c_ini.number_format = "DD/MM/YYYY"
                c_ini.alignment = Alignment(horizontal="center")
                if fim is not None:
                    c_fim = ws_out.cell(row=out_row, column=3, value=fim)
                    c_fim.number_format = "DD/MM/YYYY"
                    c_fim.alignment = Alignment(horizontal="center")
                if usar_listra:
                    for c in range(1, 4):
                        ws_out.cell(row=out_row, column=c).fill = COR_LISTRA
                out_row += 1
        r += 1

    larguras = {1: 40, 2: 16, 3: 16}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"
    return wb_out
