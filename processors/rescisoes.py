"""Processador de RELAÇÃO DE AVISO PRÉVIO e RELAÇÃO DE RESCISÕES CALCULADAS.

Saída comum (aba "Planilha1"):
    A: Empregado
    B: (vazio – espaço visual)
    C: Aviso (data DD/MM/AAAA)
    D: Aviso cumprido (data) — fórmula:
         EMPRESA:    =SE(C=E; ""; E-7)
         Colaborador:=SE(C=E; ""; E-C-7)
       Quando o resultado seria 0 (mesmo dia), célula fica em branco.
    E: Demissão
    F: Concedido por  (EMPRESA / Colaborador)
    G: Motivo da demissão (apenas para rescisões — em MAIÚSCULAS)

Cores:
    EMPRESA      → linha em azul claro       (#DEEBF7)
    Colaborador  → linha em azul mais escuro (#538DD5)
    Aviso cumprido (D não vazio) → amarelo  (#FFE05D)
"""
from __future__ import annotations

from datetime import datetime, date
from typing import Optional, List, Dict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from .common import (
    carregar_workbook,
    desfazer_merges,
    detectar_tipo_relatorio,
    encontrar_cabecalho_intervalos,
    valor_em_intervalo,
    eh_linha_vazia,
    primeira_celula_eh_lixo,
    to_date as _to_date,
    _norm,
)


COR_EMPRESA = PatternFill(start_color="FFDEEBF7", end_color="FFDEEBF7", fill_type="solid")
COR_COLAB = PatternFill(start_color="FF538DD5", end_color="FF538DD5", fill_type="solid")
COR_AVISO_CUMPRIDO = PatternFill(start_color="FFFFE05D", end_color="FFFFE05D", fill_type="solid")
COR_CABEC = PatternFill(start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid")

BORDA = Border(
    left=Side(style="thin", color="FFBFBFBF"),
    right=Side(style="thin", color="FFBFBFBF"),
    top=Side(style="thin", color="FFBFBFBF"),
    bottom=Side(style="thin", color="FFBFBFBF"),
)


_MOTIVOS_EMPRESA = (
    "demitido sem",
    "demitido com",
    "termino do contrato",
    "resc. cont. exp. antec. pelo empregador",
    "rescisao antecipada pelo empregador",
    "iniciativa do empregador",
)
_MOTIVOS_COLABORADOR = (
    "pedido de demissao",
    "resc. cont. exp. antec. pelo empregado",
    "rescisao antecipada pelo empregado",
    "iniciativa do empregado",
)


def _classifica_motivo(motivo: str) -> Optional[str]:
    s = _norm(motivo)
    if not s:
        return None
    for p in _MOTIVOS_COLABORADOR:
        if p in s:
            return "Colaborador"
    for p in _MOTIVOS_EMPRESA:
        if p in s:
            return "EMPRESA"
    return None


def _eh_motivo_str(v) -> bool:
    return isinstance(v, str) and _classifica_motivo(v) is not None


# ---------------------------------------------------------------------------
# Identificação das colunas dos relatórios
# ---------------------------------------------------------------------------


def _localizar_colunas_aviso(ws):
    """Devolve dict com intervalos (col_min, col_max) das colunas:
    nome, aviso, demissao, concedido_por. Também linha_cabecalho.
    Chamar ANTES de desfazer_merges.
    """
    cab = encontrar_cabecalho_intervalos(
        ws,
        grupos_sinonimos=[
            ["nome do empregado", "nome"],
            ["data aviso", "aviso"],
            ["data demissao", "demissao"],
            ["concedido por"],
        ],
        max_linhas=30,
    )
    if not cab:
        return {}
    # Identifica a linha do cabeçalho varrendo novamente para guardar
    linha = None
    for r in range(1, min(30, ws.max_row) + 1):
        for c in range(1, ws.max_column + 1):
            if _norm(ws.cell(row=r, column=c).value) == "concedido por":
                linha = r
                break
        if linha:
            break
    return {
        "nome": cab["nome do empregado"],
        "aviso": cab["data aviso"],
        "demissao": cab["data demissao"],
        "concedido_por": cab["concedido por"],
        "linha_cabecalho": linha or 1,
    }


def _localizar_colunas_rescisao(ws):
    """Devolve dict com intervalos das colunas em RESCISÕES CALCULADAS.
    Chamar ANTES de desfazer_merges.
    """
    cab = encontrar_cabecalho_intervalos(
        ws,
        grupos_sinonimos=[
            ["empregado", "nome do empregado", "nome"],
            ["aviso"],
            ["demissao"],
        ],
        max_linhas=30,
    )
    if not cab:
        return {}
    linha = None
    for r in range(1, min(30, ws.max_row) + 1):
        nlist = []
        for c in range(1, ws.max_column + 1):
            nlist.append(_norm(ws.cell(row=r, column=c).value))
        if ("aviso" in nlist) and any(s == "demissao" or s.startswith("demiss") for s in nlist):
            linha = r
            break
    return {
        "nome": cab["empregado"],
        "aviso": cab["aviso"],
        "demissao": cab["demissao"],
        "linha_cabecalho": linha or 1,
    }


# ---------------------------------------------------------------------------
# Extração de registros
# ---------------------------------------------------------------------------


def _extrair_avisos(ws) -> List[dict]:
    cols = _localizar_colunas_aviso(ws)
    if not cols:
        raise RuntimeError(
            "Cabeçalho de AVISO PRÉVIO não localizado "
            "(esperado: Nome, Data aviso, Data demissão, Concedido por)."
        )
    iv_nome = cols["nome"]
    iv_aviso = cols["aviso"]
    iv_dem = cols["demissao"]
    iv_cp = cols["concedido_por"]
    linha_cab = cols["linha_cabecalho"]
    desfazer_merges(ws)
    out = []
    for r in range(linha_cab + 1, ws.max_row + 1):
        if primeira_celula_eh_lixo(ws, r):
            continue
        nome = valor_em_intervalo(ws, r, iv_nome)
        aviso = _to_date(valor_em_intervalo(ws, r, iv_aviso))
        dem = _to_date(valor_em_intervalo(ws, r, iv_dem))
        cp = valor_em_intervalo(ws, r, iv_cp)
        if not isinstance(nome, str) or len(nome.strip()) < 3:
            continue
        if not aviso or not dem:
            continue
        cp_s = _norm(cp)
        if cp_s == "empregador":
            tipo = "EMPRESA"
        elif cp_s == "empregado":
            tipo = "Colaborador"
        else:
            continue
        out.append({
            "nome": nome.strip(),
            "aviso": aviso,
            "demissao": dem,
            "tipo": tipo,
            "motivo": None,
        })
    return out


def _extrair_rescisoes(ws) -> List[dict]:
    cols = _localizar_colunas_rescisao(ws)
    if not cols:
        raise RuntimeError(
            "Cabeçalho de RESCISÕES CALCULADAS não localizado "
            "(esperado: Empregado, Aviso, Demissão)."
        )
    iv_nome = cols["nome"]
    iv_aviso = cols["aviso"]
    iv_dem = cols["demissao"]
    linha_cab = cols["linha_cabecalho"]
    desfazer_merges(ws)

    out = []
    r = linha_cab + 1
    while r <= ws.max_row:
        if primeira_celula_eh_lixo(ws, r):
            r += 1
            continue
        nome = valor_em_intervalo(ws, r, iv_nome)
        if not isinstance(nome, str) or len(nome.strip()) < 3:
            r += 1
            continue
        aviso = _to_date(valor_em_intervalo(ws, r, iv_aviso))
        dem = _to_date(valor_em_intervalo(ws, r, iv_dem))
        if not aviso and not dem:
            r += 1
            continue
        # Procura motivo na próxima linha (mesmo intervalo de "nome")
        motivo = None
        tipo = None
        rmot = r + 1
        while rmot <= ws.max_row and rmot <= r + 4:
            vmot = valor_em_intervalo(ws, rmot, iv_nome)
            if _eh_motivo_str(vmot):
                motivo = vmot.strip()
                tipo = _classifica_motivo(motivo)
                break
            if isinstance(vmot, str) and len(vmot.strip()) >= 3 \
                    and not _eh_motivo_str(vmot):
                break
            rmot += 1
        if not tipo:
            # tenta achar em qualquer coluna da linha atual
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if _eh_motivo_str(v):
                    motivo = v.strip()
                    tipo = _classifica_motivo(motivo)
                    break
        if not tipo:
            r += 1
            continue
        if aviso is None:
            aviso = dem
        if dem is None:
            dem = aviso
        out.append({
            "nome": nome.strip(),
            "aviso": aviso,
            "demissao": dem,
            "tipo": tipo,
            "motivo": motivo,
        })
        r += 1
    return out


# ---------------------------------------------------------------------------
# Escrita
# ---------------------------------------------------------------------------


def _pintar_linha(ws, row: int, col_max: int, fill: PatternFill,
                  font_color: Optional[str] = None):
    for c in range(1, col_max + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.border = BORDA
        if font_color:
            cell.font = Font(color=font_color)


def processar_rescisoes_avisos(src_path: str, empresa: str) -> Workbook:
    wb_in = carregar_workbook(src_path)
    ws_in = wb_in.active

    tipo_rel = detectar_tipo_relatorio(ws_in)
    if tipo_rel == "RESCISOES":
        registros = _extrair_rescisoes(ws_in)
        titulo = "RELAÇÃO DE RESCISÕES CALCULADAS"
        com_motivo = True
    else:
        registros = _extrair_avisos(ws_in)
        titulo = "RELAÇÃO DE AVISO PRÉVIO"
        com_motivo = False

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"
    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value=titulo).font = Font(bold=True, size=12)

    rotulos = ["Empregado", "", "Aviso", "Aviso cumprido", "Demissão", "Concedido por"]
    if com_motivo:
        rotulos.append("Motivo da demissão")
    col_max = len(rotulos)
    for i, r in enumerate(rotulos, start=1):
        cell = ws_out.cell(row=3, column=i, value=r)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        if r:
            cell.fill = COR_CABEC
            cell.border = BORDA

    out_row = 4
    for reg in registros:
        # Empregado
        ws_out.cell(row=out_row, column=1, value=reg["nome"])
        # Aviso (C)
        c_av = ws_out.cell(row=out_row, column=3, value=reg["aviso"])
        c_av.number_format = "DD/MM/YYYY"
        c_av.alignment = Alignment(horizontal="center")
        # Demissão (E)
        c_dem = ws_out.cell(row=out_row, column=5, value=reg["demissao"])
        c_dem.number_format = "DD/MM/YYYY"
        c_dem.alignment = Alignment(horizontal="center")
        # Aviso cumprido (D) - fórmula que devolve DATA ou string vazia
        if reg["tipo"] == "EMPRESA":
            formula = f'=IF(C{out_row}=E{out_row},"",E{out_row}-7)'
        else:
            formula = f'=IF(C{out_row}=E{out_row},"",E{out_row}-C{out_row}-7)'
        c_form = ws_out.cell(row=out_row, column=4, value=formula)
        c_form.number_format = "DD/MM/YYYY"
        c_form.alignment = Alignment(horizontal="center")
        # Concedido por (F)
        c_tipo = ws_out.cell(
            row=out_row, column=6,
            value="EMPRESA" if reg["tipo"] == "EMPRESA" else "Colaborador",
        )
        c_tipo.alignment = Alignment(horizontal="center")
        c_tipo.font = Font(bold=True)
        # Motivo (G) — em MAIÚSCULAS
        if com_motivo:
            motivo = (reg.get("motivo") or "").upper()
            ws_out.cell(row=out_row, column=7, value=motivo)

        # Cor de fundo da linha
        if reg["tipo"] == "EMPRESA":
            _pintar_linha(ws_out, out_row, col_max, COR_EMPRESA)
        else:
            # Colaborador = azul escuro; texto branco para contraste
            _pintar_linha(ws_out, out_row, col_max, COR_COLAB, font_color="FFFFFFFF")

        # Destaque amarelo se aviso foi cumprido
        if reg["aviso"] != reg["demissao"]:
            c_form.fill = COR_AVISO_CUMPRIDO
            c_form.font = Font(bold=True, color="FF000000")

        # Linha em branco entre cada empregado
        out_row += 2

    larguras = {1: 40, 2: 4, 3: 13, 4: 18, 5: 13, 6: 15, 7: 42}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"
    return wb_out
