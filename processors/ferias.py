"""Processador de RELAÇÃO DE FÉRIAS CALCULADAS.

Estrutura do relatório Domínio (linhas ~6-8):
    Cabeçalho:  Código | Nome do empregado | Aquisitivo | Ferias | Abono | Vlor.Ferias | Abo.Pecun. | 1/3 Fer./Abono | 13o.Adiant | Outros Prov. | Total Prov.
    Linha 7:    (vazio) | (vazio)          | Início     | Início | Início | (vazio)   | Desc.Prev. | Desc. IRRF   | Outros Desc. | Líq. Férias
    Linha 8:    (vazio) | (vazio)          | Fim        | Fim    | Fim    | ...

Para cada empregado ocupa DUAS linhas:
    Linha N   : código, nome, Aquisitivo-Início, Férias-Início, valores...
    Linha N+1 : (vazios) , Aquisitivo-Fim,     Férias-Fim,     ...

Saída (aba "Planilha1") – IDÊNTICA ao gabarito manual:
    A: Nome do empregado
    B: Início   (data DD/MM/YYYY)
    C: Fim      (data DD/MM/YYYY)

Listrado: linhas alternam #FFFFFF e #F2F2F2 por linha (par/ímpar).
Larguras: A=40, B=16, C=13.
"""
from __future__ import annotations

from datetime import datetime
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .common import (
    _norm,
    carregar_workbook,
    desfazer_merges,
    encontrar_cabecalho_intervalos,
    primeira_celula_eh_lixo,
    to_datetime,
    valor_em_intervalo,
)


COR_CABEC = PatternFill(start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid")
COR_LISTRA = PatternFill(start_color="FFF2F2F2", end_color="FFF2F2F2", fill_type="solid")


def _eh_nome_real(v) -> bool:
    """Detecta se um valor é NOME de empregado (não código, não rótulo)."""
    if not isinstance(v, str):
        return False
    s = v.strip()
    if len(s) < 4 or ":" in s:
        return False
    if s.replace(".", "").replace(",", "").replace(" ", "").isdigit():
        return False
    return _norm(s) not in (
        "inicio", "fim", "ferias", "aquisitivo", "abono", "nome do empregado",
        "empregado", "nome", "codigo", "vlor.ferias", "abo.pecun.",
        "1/3 fer./abono", "desc.prev.", "desc. irrf", "outros desc.",
        "outros prov.", "total prov.", "liq. ferias", "13o.adiant",
        "total do servico", "total da empresa", "total do serviço",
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
            "Verifique se este é o relatório de Férias Calculadas do Domínio."
        )
    iv_nome = cab["nome do empregado"]
    iv_ferias = cab["ferias"]
    desfazer_merges(ws_in)

    # ------ Saída ------
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"

    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value="RELAÇÃO DE FÉRIAS").font = Font(bold=True, size=12)
    for i, rot in enumerate(["Nome do empregado", "Início", "Fim"], start=1):
        c = ws_out.cell(row=3, column=i, value=rot)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
        c.fill = COR_CABEC

    out_row = 4
    linha_ativada = False  # para alternar listra

    r = 1
    while r <= ws_in.max_row:
        if primeira_celula_eh_lixo(ws_in, r):
            r += 1
            continue
        nome_val = valor_em_intervalo(ws_in, r, iv_nome)
        if _eh_nome_real(nome_val):
            inicio = to_datetime(valor_em_intervalo(ws_in, r, iv_ferias))
            # A data de FIM está na próxima linha (pode haver 1 ou 2 linhas
            # em branco antes de chegar a outro empregado — janela de 4 linhas).
            fim = None
            r_fim = r + 1
            limite = min(ws_in.max_row, r + 4)
            while r_fim <= limite:
                # Se a próxima linha tem OUTRO nome, paramos aqui.
                n_test = valor_em_intervalo(ws_in, r_fim, iv_nome)
                if _eh_nome_real(n_test):
                    break
                cand = to_datetime(valor_em_intervalo(ws_in, r_fim, iv_ferias))
                if cand is not None:
                    fim = cand
                    break
                r_fim += 1

            if inicio is not None:
                ws_out.cell(row=out_row, column=1, value=str(nome_val).strip())
                c_ini = ws_out.cell(row=out_row, column=2, value=inicio)
                c_ini.number_format = "DD/MM/YYYY"
                c_ini.alignment = Alignment(horizontal="center")
                if fim is not None:
                    c_fim = ws_out.cell(row=out_row, column=3, value=fim)
                    c_fim.number_format = "DD/MM/YYYY"
                    c_fim.alignment = Alignment(horizontal="center")

                # Listrado por linha alternada (padrão do gabarito: começa CINZA)
                if not linha_ativada:
                    for c in range(1, 4):
                        ws_out.cell(row=out_row, column=c).fill = COR_LISTRA
                linha_ativada = not linha_ativada
                out_row += 1
        r += 1

    larguras = {1: 40.0, 2: 16.0, 3: 13.0}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"

    return wb_out
