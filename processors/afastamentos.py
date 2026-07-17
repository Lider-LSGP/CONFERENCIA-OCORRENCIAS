"""Processador de RELAÇÃO DE AFASTAMENTOS NO PERÍODO.

Cabeçalho de entrada:
    Código | Nome | Cargo | PIS | Admissão | Início | Fim | Motivo do Afastamento

Saída (aba "Planilha1"):
    A: Nome
    B: Início
    C: Fim
    D: Motivo do Afastamento

Regra do usuário (documentada na planilha manual dele, em VERMELHO):
    "PRECISA MANTER AQUI NESSA PLANILHA APENAS AS LINHAS QUE A DATA DE
    INICIO E A DE FIM, DENTRO DESSE PERIODO, BATA COM O PERIODO DO
    DIA 20 DO MÊS ANTERIOR ATÉ O FINAL DO MÊS ATUAL"

Portanto:
    * Se ``data_ref`` for informada (data de referência do processamento),
      usamos ela.
    * Senão, tentamos extrair a data de emissão do próprio relatório.
    * Senão, caímos em ``date.today()``.

    Período = [dia 20 do mês anterior, último dia do mês atual].
    Um afastamento é mantido se ``[início, fim]`` intersecta o período
    (fim vazio = indeterminado, cruza se início <= período_fim).

Listrado por NOME: cada colaborador (mesmo nome consecutivo) mantém a
mesma cor; ao trocar de nome, alterna entre branco / #F2F2F2.
"""
from __future__ import annotations

from datetime import date
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .common import (
    carregar_workbook,
    data_emissao_relatorio,
    desfazer_merges,
    encontrar_cabecalho_intervalos,
    intersecta_periodo,
    periodo_referencia,
    primeira_celula_eh_lixo,
    to_datetime,
    to_date,
    valor_em_intervalo,
)


COR_CABEC = PatternFill(start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid")
COR_LISTRA = PatternFill(start_color="FFF2F2F2", end_color="FFF2F2F2", fill_type="solid")


def processar_afastamentos(
    src_path: str,
    empresa: str,
    *,
    data_ref: Optional[date] = None,
    aplicar_filtro_periodo: bool = True,
    dia_inicio_periodo: int = 20,
) -> Workbook:
    """Trata a Relação de Afastamentos.

    Parameters
    ----------
    data_ref: data usada para calcular o período de referência.
              Se ``None``, tenta extrair do próprio relatório (linha
              "Data:") e, em último caso, usa ``date.today()``.
    aplicar_filtro_periodo: se False, mantém todos os registros.
    dia_inicio_periodo: dia do mês anterior em que o período começa
              (padrão 20).
    """
    wb_in = carregar_workbook(src_path)
    ws_in = wb_in.active

    # 1. Data de referência: parâmetro > cabeçalho > hoje
    if data_ref is None:
        data_ref = data_emissao_relatorio(ws_in) or date.today()
    p_ini, p_fim = periodo_referencia(data_ref, dia_inicio=dia_inicio_periodo)

    # 2. Cabeçalho por intervalos (antes de desfazer merges)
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
            "Não encontrei o cabeçalho de AFASTAMENTOS (Nome, Início, Fim, "
            "Motivo). Confirme se é a 'Relação de Afastamentos no Período' "
            "exportada do Domínio."
        )
    iv_nome = cab["nome"]
    iv_ini = cab["inicio"]
    iv_fim = cab["fim"]
    iv_motivo = cab["motivo do afastamento"]
    desfazer_merges(ws_in)

    # ------ Saída ------
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"
    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value="AFASTAMENTOS").font = Font(bold=True, size=12)
    for i, rot in enumerate(["Nome", "Início", "Fim", "Motivo do Afastamento"], start=1):
        c = ws_out.cell(row=3, column=i, value=rot)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
        c.fill = COR_CABEC

    # ------ Dados ------
    out_row = 4
    nome_anterior: Optional[str] = None
    usar_listra = False  # começa com branco (idêntico ao gabarito manual)

    for r in range(1, ws_in.max_row + 1):
        if primeira_celula_eh_lixo(ws_in, r):
            continue
        nome = valor_em_intervalo(ws_in, r, iv_nome)
        if not isinstance(nome, str) or len(nome.strip()) < 3:
            continue
        if nome.strip().lower() in ("nome", "nome do empregado", "empregado"):
            continue
        inicio = to_date(valor_em_intervalo(ws_in, r, iv_ini))
        fim = to_date(valor_em_intervalo(ws_in, r, iv_fim))
        motivo = valor_em_intervalo(ws_in, r, iv_motivo)
        if inicio is None or not motivo:
            continue

        # Filtro de período
        if aplicar_filtro_periodo:
            if not intersecta_periodo(inicio, fim, p_ini, p_fim):
                continue

        # Alterna listra POR NOME (mesmo nome → mesma cor)
        nome_str = nome.strip()
        if nome_str != nome_anterior:
            usar_listra = not usar_listra
            nome_anterior = nome_str

        ws_out.cell(row=out_row, column=1, value=nome_str)
        c_ini = ws_out.cell(row=out_row, column=2, value=to_datetime(inicio))
        c_ini.number_format = "DD/MM/YYYY"
        c_ini.alignment = Alignment(horizontal="center")
        if fim is not None:
            c_fim = ws_out.cell(row=out_row, column=3, value=to_datetime(fim))
            c_fim.number_format = "DD/MM/YYYY"
            c_fim.alignment = Alignment(horizontal="center")
        ws_out.cell(row=out_row, column=4, value=str(motivo).strip())

        if usar_listra:
            for c in range(1, 5):
                ws_out.cell(row=out_row, column=c).fill = COR_LISTRA
        out_row += 1

    larguras = {1: 38.0, 2: 13.0, 3: 13.0, 4: 38.0}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"

    return wb_out
