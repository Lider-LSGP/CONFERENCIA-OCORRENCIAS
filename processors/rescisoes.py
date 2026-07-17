"""Processador de RELAÇÃO DE AVISO PRÉVIO e RELAÇÃO DE RESCISÕES CALCULADAS.

Layout de saída (aba "Planilha1") — IDÊNTICO ao gabarito manual:

    A: Empregado
    B: Aviso            (data DD/MM/YYYY)
    C: Aviso cumprido   (fórmula que devolve DATA ou vazio)
    D: Demissão         (data DD/MM/YYYY)
    E: Concedido por    ("EMPRESA" ou "Colaborador")
    F: Motivo da demissão   (só em rescisões, em MAIÚSCULA)

Fórmulas na coluna C:
    EMPRESA:      =IF(B{r}=D{r},"",D{r}-7)
    Colaborador:  =IF(B{r}=D{r},"",D{r}-B{r}-7)

Cores:
    EMPRESA      → linha em azul claro       (#DEEBF7)
    Colaborador  → linha em azul médio       (#94B8E4)
    Aviso cumprido (B ≠ D, para AMBOS os tipos)
                 → coluna C em amarelo       (#FFE05D)
    Cabeçalho    → #D9E2F3

Rescisões calculadas: registros ORDENADOS alfabeticamente por nome.
Avisos: mantém ordem original do relatório.
Entre cada empregado há UMA linha em branco.
"""
from __future__ import annotations

from datetime import date
from typing import Dict, List, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from .common import (
    _norm,
    carregar_workbook,
    desfazer_merges,
    detectar_tipo_relatorio,
    encontrar_cabecalho_intervalos,
    primeira_celula_eh_lixo,
    to_date,
    to_datetime,
    valor_em_intervalo,
)


COR_EMPRESA = PatternFill(start_color="FFDEEBF7", end_color="FFDEEBF7", fill_type="solid")
COR_COLAB = PatternFill(start_color="FF94B8E4", end_color="FF94B8E4", fill_type="solid")
COR_AVISO_CUMPRIDO = PatternFill(start_color="FFFFE05D", end_color="FFFFE05D", fill_type="solid")
COR_CABEC = PatternFill(start_color="FFD9E2F3", end_color="FFD9E2F3", fill_type="solid")

BORDA = Border(
    left=Side(style="thin", color="FFBFBFBF"),
    right=Side(style="thin", color="FFBFBFBF"),
    top=Side(style="thin", color="FFBFBFBF"),
    bottom=Side(style="thin", color="FFBFBFBF"),
)


# --------------------------------------------------------------------------
# Motivos → tipo
# --------------------------------------------------------------------------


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


def _eh_motivo(v) -> bool:
    return isinstance(v, str) and _classifica_motivo(v) is not None


# --------------------------------------------------------------------------
# Localização de colunas
# --------------------------------------------------------------------------


def _cols_aviso(ws) -> Dict:
    """Antes de desfazer merges: descobre intervalos para o relatório de
    Aviso Prévio (Nome, Data aviso, Data demissão, Concedido por).
    """
    cab = encontrar_cabecalho_intervalos(
        ws,
        grupos_sinonimos=[
            ["nome do empregado", "nome"],
            ["data aviso", "aviso"],
            ["data demissao", "demissao"],
            ["concedido por"],
        ],
    )
    if not cab:
        return {}
    # linha do cabeçalho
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
        "concedido": cab["concedido por"],
        "linha_cabecalho": linha or 1,
    }


def _cols_rescisao(ws) -> Dict:
    """Idem para Rescisões Calculadas (Empregado, Aviso, Demissão)."""
    cab = encontrar_cabecalho_intervalos(
        ws,
        grupos_sinonimos=[
            ["empregado", "nome do empregado", "nome"],
            ["aviso"],
            ["demissao"],
        ],
    )
    if not cab:
        return {}
    linha = None
    for r in range(1, min(30, ws.max_row) + 1):
        nlist = [_norm(ws.cell(row=r, column=c).value)
                 for c in range(1, ws.max_column + 1)]
        if "aviso" in nlist and any(x.startswith("demiss") for x in nlist):
            linha = r
            break
    return {
        "nome": cab["empregado"],
        "aviso": cab["aviso"],
        "demissao": cab["demissao"],
        "linha_cabecalho": linha or 1,
    }


# --------------------------------------------------------------------------
# Extração
# --------------------------------------------------------------------------


def _extrair_avisos(ws) -> List[dict]:
    cols = _cols_aviso(ws)
    if not cols:
        raise RuntimeError(
            "Cabeçalho de AVISO PRÉVIO não localizado "
            "(esperado: Nome, Data aviso, Data demissão, Concedido por)."
        )
    iv_nome = cols["nome"]
    iv_aviso = cols["aviso"]
    iv_dem = cols["demissao"]
    iv_cp = cols["concedido"]
    linha_cab = cols["linha_cabecalho"]
    desfazer_merges(ws)

    out = []
    for r in range(linha_cab + 1, ws.max_row + 1):
        if primeira_celula_eh_lixo(ws, r):
            continue
        nome = valor_em_intervalo(ws, r, iv_nome)
        aviso = to_date(valor_em_intervalo(ws, r, iv_aviso))
        dem = to_date(valor_em_intervalo(ws, r, iv_dem))
        cp = valor_em_intervalo(ws, r, iv_cp)
        if not isinstance(nome, str) or len(nome.strip()) < 3:
            continue
        if not aviso or not dem:
            continue
        cps = _norm(cp)
        if cps == "empregador":
            tipo = "EMPRESA"
        elif cps == "empregado":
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
    cols = _cols_rescisao(ws)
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
        aviso = to_date(valor_em_intervalo(ws, r, iv_aviso))
        dem = to_date(valor_em_intervalo(ws, r, iv_dem))
        if not aviso and not dem:
            r += 1
            continue
        # Motivo pode estar na próxima linha (mesma coluna do nome)
        motivo = None
        tipo = None
        rmot = r + 1
        while rmot <= ws.max_row and rmot <= r + 4:
            vmot = valor_em_intervalo(ws, rmot, iv_nome)
            if _eh_motivo(vmot):
                motivo = vmot.strip()
                tipo = _classifica_motivo(motivo)
                break
            if isinstance(vmot, str) and len(vmot.strip()) >= 3 and not _eh_motivo(vmot):
                break
            rmot += 1
        if not tipo:
            # Busca em qualquer coluna da mesma linha
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if _eh_motivo(v):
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


# --------------------------------------------------------------------------
# Escrita
# --------------------------------------------------------------------------


def _pintar_linha(ws, row: int, col_max: int, fill: PatternFill):
    for c in range(1, col_max + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.border = BORDA


def processar_rescisoes_avisos(src_path: str, empresa: str) -> Workbook:
    wb_in = carregar_workbook(src_path)
    ws_in = wb_in.active

    tipo_rel = detectar_tipo_relatorio(ws_in)
    if tipo_rel == "RESCISOES":
        registros = _extrair_rescisoes(ws_in)
        # Rescisões: ORDEM ALFABÉTICA por nome
        registros.sort(key=lambda x: _norm(x["nome"]))
        titulo = "RELAÇÃO DE RESCISÕES CALCULADAS"
        com_motivo = True
    else:
        registros = _extrair_avisos(ws_in)
        titulo = "RELAÇÃO DE AVISO PRÉVIO"
        com_motivo = False

    # ------ Saída ------
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Planilha1"

    ws_out.cell(row=1, column=1, value=empresa).font = Font(bold=True, size=12)
    ws_out.cell(row=1, column=2, value=titulo).font = Font(bold=True, size=12)

    rotulos = ["Empregado", "Aviso", "Aviso cumprido", "Demissão", "Concedido por"]
    if com_motivo:
        rotulos.append("Motivo da demissão")
    col_max = len(rotulos)
    for i, rot in enumerate(rotulos, start=1):
        cell = ws_out.cell(row=3, column=i, value=rot)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.fill = COR_CABEC
        cell.border = BORDA

    out_row = 4
    for reg in registros:
        nome = reg["nome"]
        aviso = to_datetime(reg["aviso"])
        dem = to_datetime(reg["demissao"])
        tipo = reg["tipo"]

        # A: Empregado
        c_nome = ws_out.cell(row=out_row, column=1, value=nome)
        # B: Aviso
        c_av = ws_out.cell(row=out_row, column=2, value=aviso)
        c_av.number_format = "DD/MM/YYYY"
        c_av.alignment = Alignment(horizontal="center")
        # D: Demissão
        c_dem = ws_out.cell(row=out_row, column=4, value=dem)
        c_dem.number_format = "DD/MM/YYYY"
        c_dem.alignment = Alignment(horizontal="center")
        # C: fórmula (referencia B e D)
        if tipo == "EMPRESA":
            formula = f'=IF(B{out_row}=D{out_row},"",D{out_row}-7)'
        else:
            formula = f'=IF(B{out_row}=D{out_row},"",D{out_row}-B{out_row}-7)'
        c_form = ws_out.cell(row=out_row, column=3, value=formula)
        c_form.number_format = "DD/MM/YYYY"
        c_form.alignment = Alignment(horizontal="center")
        # E: Concedido por
        c_tipo = ws_out.cell(
            row=out_row, column=5,
            value="EMPRESA" if tipo == "EMPRESA" else "Colaborador",
        )
        c_tipo.alignment = Alignment(horizontal="center")
        c_tipo.font = Font(bold=True)
        # F: Motivo (em MAIÚSCULA)
        if com_motivo:
            motivo_up = (reg.get("motivo") or "").upper()
            ws_out.cell(row=out_row, column=6, value=motivo_up)

        # Cor da linha
        _pintar_linha(
            ws_out, out_row, col_max,
            COR_EMPRESA if tipo == "EMPRESA" else COR_COLAB,
        )
        # Amarelo na coluna C quando aviso ≠ demissão (regra confirmada
        # no gabarito: aplica para AMBOS os tipos)
        if reg["aviso"] != reg["demissao"]:
            c_form.fill = COR_AVISO_CUMPRIDO
            c_form.font = Font(bold=True)

        # Linha em branco entre empregados
        out_row += 2

    # Larguras iguais ao gabarito manual do usuário
    if com_motivo:
        # Rescisões: A=38.9, B=16.6, C=14.9, D=10.7, E=14.0, F=40.6
        larguras = {1: 38.9, 2: 16.6, 3: 14.9, 4: 10.7, 5: 14.0, 6: 40.6}
    else:
        # Avisos: A=37.4, B=13.0, C=18.0, D=13.0, E=15.0
        larguras = {1: 37.4, 2: 13.0, 3: 18.0, 4: 13.0, 5: 15.0}
    for c, w in larguras.items():
        ws_out.column_dimensions[get_column_letter(c)].width = w
    ws_out.freeze_panes = "A4"

    return wb_out
