"""Funções comuns aos processadores de planilhas do Domínio Sistemas.

Contém:
  * Leitura tolerante de .xls (BIFF antigo, malformado) e .xlsx.
  * Detecção do cabeçalho da tabela (por sinônimos), retornando INTERVALOS
    de coluna — imprescindível quando o Domínio usa mesclagens diferentes
    das linhas de dados.
  * Conversores de data que ACEITAM serial Excel (arquivos abertos/salvos
    pelo Excel/LibreOffice viram números seriais).
  * Detecção automática do tipo do relatório.
  * Detecção da "data de emissão" do relatório para inferir o período
    vigente (usado no filtro de Afastamentos: dia 20 do mês anterior até
    o último dia do mês vigente).
"""
from __future__ import annotations

import calendar
import os
import re
import shutil
import subprocess
import tempfile
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl


# Epoch do Excel (1899-12-30 devido ao bug do 1900)
_EXCEL_EPOCH = datetime(1899, 12, 30)


# ============================================================================
# Conversão de valores
# ============================================================================


def to_date(v) -> Optional[date]:
    """Converte um valor arbitrário para ``datetime.date``.

    Suporta:
      * ``datetime`` / ``date`` já nativos;
      * strings ``"DD/MM/AAAA"``, ``"AAAA-MM-DD"``, ``"DD-MM-AAAA"``;
      * números (int/float) tratados como *serial* Excel — ocorre quando o
        usuário abre a planilha do Domínio no Excel e salva de novo.
    """
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        if isinstance(v, float) and v != v:  # NaN
            return None
        if v < 60 or v > 80000:
            return None
        try:
            return (_EXCEL_EPOCH + timedelta(days=float(v))).date()
        except Exception:
            return None
    s = str(v).strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y"):
        try:
            return datetime.strptime(s[:19] if len(s) > 10 else s, fmt).date()
        except ValueError:
            continue
    return None


def to_datetime(v) -> Optional[datetime]:
    """Como ``to_date``, mas devolve ``datetime`` para armazenar em xlsx com
    format ``DD/MM/YYYY``."""
    d = to_date(v)
    if d is None:
        return None
    return datetime(d.year, d.month, d.day)


# ============================================================================
# Leitura .xls / .xlsx
# ============================================================================


def _try_xlrd(src_path: str) -> Optional[openpyxl.Workbook]:
    try:
        import xlrd  # type: ignore
    except ImportError:
        return None
    if getattr(xlrd, "__VERSION__", "0").startswith("2"):
        return None
    try:
        book = xlrd.open_workbook(src_path, formatting_info=False)
    except Exception:
        return None
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sname in book.sheet_names():
        sh = book.sheet_by_name(sname)
        ws = wb.create_sheet(title=sname[:31])
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                v = sh.cell_value(r, c)
                if v == "":
                    continue
                ws.cell(row=r + 1, column=c + 1, value=v)
        for (rlo, rhi, clo, chi) in sh.merged_cells:
            ws.merge_cells(
                start_row=rlo + 1, end_row=rhi,
                start_column=clo + 1, end_column=chi,
            )
    return wb


def _try_libreoffice(src_path: str) -> Optional[openpyxl.Workbook]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    with tempfile.TemporaryDirectory() as tmpdir:
        try:
            res = subprocess.run(
                [soffice, "--headless", "--convert-to", "xlsx",
                 "--outdir", tmpdir, src_path],
                capture_output=True, timeout=120,
            )
        except Exception:
            return None
        if res.returncode != 0:
            return None
        out_name = Path(src_path).stem + ".xlsx"
        out_path = os.path.join(tmpdir, out_name)
        if not os.path.exists(out_path):
            candidates = list(Path(tmpdir).glob("*.xlsx"))
            if not candidates:
                return None
            out_path = str(candidates[0])
        return openpyxl.load_workbook(out_path, data_only=True)


def carregar_workbook(src_path: str) -> openpyxl.Workbook:
    """Abre um .xls / .xlsx tentando 3 caminhos: openpyxl, xlrd<2, libreoffice."""
    ext = Path(src_path).suffix.lower()
    if ext == ".xlsx":
        try:
            return openpyxl.load_workbook(src_path, data_only=True)
        except Exception as e:
            raise RuntimeError(
                f"Não consegui abrir '{Path(src_path).name}' como .xlsx: {e}"
            ) from e
    wb = _try_xlrd(src_path)
    if wb is not None:
        return wb
    wb = _try_libreoffice(src_path)
    if wb is not None:
        return wb
    raise RuntimeError(
        f"Não foi possível ler '{Path(src_path).name}'. "
        "Abra o arquivo no Excel e salve novamente como .xlsx, depois refaça upload."
    )


# ============================================================================
# Utilidades textuais
# ============================================================================


def _norm(s) -> str:
    """Minúscula, sem acento, sem espaços extras."""
    if s is None:
        return ""
    if not isinstance(s, str):
        s = str(s)
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.strip().lower()


def desfazer_merges(ws) -> None:
    """Desfaz todas as mesclagens. O valor permanece só na 1ª célula."""
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))


# ============================================================================
# Detecção do cabeçalho e leitura por INTERVALOS de coluna
# ============================================================================


def encontrar_cabecalho_intervalos(
    ws,
    grupos_sinonimos: List[List[str]],
    max_linhas: int = 40,
) -> Optional[Dict[str, Tuple[int, int]]]:
    """Procura a primeira linha nas ``max_linhas`` iniciais em que **todos**
    os grupos de sinônimos aparecem. Devolve um dicionário mapeando o
    primeiro sinônimo NORMALIZADO de cada grupo para o intervalo
    ``(coluna_min, coluna_max)`` da mesclagem original (ou ``(c, c)`` caso
    a célula do cabeçalho não estivesse mesclada).

    Chame **ANTES** de ``desfazer_merges(ws)``.
    """
    grupos_norm = [[_norm(s) for s in g] for g in grupos_sinonimos]
    merges_por_topo: Dict[Tuple[int, int], Tuple[int, int]] = {}
    for rng in ws.merged_cells.ranges:
        merges_por_topo[(rng.min_row, rng.min_col)] = (rng.min_col, rng.max_col)

    for r in range(1, min(max_linhas, ws.max_row) + 1):
        achados: Dict[str, Tuple[int, int]] = {}
        usados = set()
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            nv = _norm(v)
            if not nv:
                continue
            intervalo = merges_por_topo.get((r, c), (c, c))
            for grupo in grupos_norm:
                chave = grupo[0]
                if chave in achados or c in usados:
                    continue
                if any(nv == s or nv.startswith(s) for s in grupo):
                    achados[chave] = intervalo
                    usados.add(c)
                    break
        if len(achados) == len(grupos_norm):
            return achados
    return None


def valor_em_intervalo(ws, row: int, intervalo: Tuple[int, int]):
    """Devolve o primeiro valor NÃO vazio das colunas do intervalo."""
    col_min, col_max = intervalo
    for c in range(col_min, col_max + 1):
        v = ws.cell(row=row, column=c).value
        if v is None:
            continue
        if isinstance(v, str) and v.strip() == "":
            continue
        return v
    return None


# ============================================================================
# Ruídos / cabeçalhos que sempre devem ser descartados
# ============================================================================


_LIXO_NORM = (
    "sistema licenciado",
    "total da rubrica",
    "total da filial",
    "total da empresa",
    "total do servico",
    "total de empregados",
    "empresa:",
    "cnpj:",
    "competencia:",
    "rubrica:",
    "filial:",
    "pagina:",
    "emissao:",
    "data:",
    "hora:",
    "calculo:",
    "periodo:",
    "relatorio de",
    "relacao de",
    "movimentos",
    "servico:",
    "dias faltas",
    "empregados",
    "cadastro:",
)


def primeira_celula_eh_lixo(ws, row: int) -> bool:
    """Inspeciona a primeira célula não vazia da linha; se começa com
    algum rótulo notório de cabeçalho/rodapé, devolve True."""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=row, column=c).value
        nv = _norm(v)
        if not nv:
            continue
        return any(nv.startswith(p) for p in _LIXO_NORM)
    return False


# ============================================================================
# Detecção do tipo do relatório
# ============================================================================


TIPOS_RELACAO = {
    "FALTAS":       ["dias faltas", "faltas", "movimentos"],
    "FERIAS":       ["relacao de ferias", "ferias calculadas"],
    "AFASTAMENTOS": ["relacao de afastamentos", "relatorio de afastamentos",
                     "afastamentos no periodo"],
    "AVISOS":       ["relacao de aviso previo", "aviso previo"],
    "RESCISOES":    ["relacao de rescisoes", "rescisoes calculadas"],
}


def detectar_tipo_relatorio(ws) -> Optional[str]:
    """Concatena as primeiras 30 linhas em texto único, procura palavras-chave."""
    texto: List[str] = []
    for r in range(1, min(30, ws.max_row) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                texto.append(_norm(v))
    texto_full = " ".join(texto)
    # Ordem importa: RESCISOES > AVISOS > FERIAS > AFASTAMENTOS > FALTAS.
    for chave in ("RESCISOES", "AVISOS", "FERIAS", "AFASTAMENTOS", "FALTAS"):
        for kw in TIPOS_RELACAO[chave]:
            if kw in texto_full:
                return chave
    return None


# ============================================================================
# Detecção de datas do relatório
# ============================================================================


_RE_DATA_BR = re.compile(r"(\b\d{1,2}/\d{1,2}/\d{4}\b)")


def data_emissao_relatorio(ws) -> Optional[date]:
    """Procura por 'Data:', 'Emissão:' ou 'Data Emissão:' no início do
    arquivo e devolve a data como ``date``. Volta ``None`` se nada
    encontrado. Usada para determinar o "mês vigente" do relatório.
    """
    # Percorre as ~10 primeiras linhas
    for r in range(1, min(15, ws.max_row) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            nv = _norm(v)
            # rótulos disparadores
            gatilho = ("data:" in nv or "emissao:" in nv or
                       nv.startswith("data ") or nv == "data")
            if gatilho:
                # A data pode estar no MESMO valor ou em células vizinhas
                # (mesma linha, à direita)
                # 1) tenta extrair do próprio valor
                m = _RE_DATA_BR.search(str(v))
                if m:
                    d = to_date(m.group(1))
                    if d:
                        return d
                # 2) percorre células subsequentes na mesma linha
                for c2 in range(c + 1, ws.max_column + 1):
                    v2 = ws.cell(row=r, column=c2).value
                    if v2 is None:
                        continue
                    d = to_date(v2)
                    if d:
                        return d
                    if isinstance(v2, str):
                        m = _RE_DATA_BR.search(v2)
                        if m:
                            d = to_date(m.group(1))
                            if d:
                                return d
    return None


def periodo_referencia(
    data_ref: Optional[date] = None,
    dia_inicio: int = 20,
) -> Tuple[date, date]:
    """Devolve ``(inicio, fim)`` da janela de referência:
    do ``dia_inicio`` do mês ANTERIOR à ``data_ref`` até o último dia
    do MÊS de ``data_ref``.

    Se ``data_ref`` for ``None`` usa ``date.today()``.

    Exemplo: para 17/07/2026 e dia_inicio=20 → (20/06/2026, 31/07/2026).
    """
    if data_ref is None:
        data_ref = date.today()
    ano_atual = data_ref.year
    mes_atual = data_ref.month
    if mes_atual == 1:
        ano_ant = ano_atual - 1
        mes_ant = 12
    else:
        ano_ant = ano_atual
        mes_ant = mes_atual - 1
    inicio = date(ano_ant, mes_ant, dia_inicio)
    ultimo_dia = calendar.monthrange(ano_atual, mes_atual)[1]
    fim = date(ano_atual, mes_atual, ultimo_dia)
    return inicio, fim


def intersecta_periodo(
    ini: Optional[date],
    fim: Optional[date],
    periodo_ini: date,
    periodo_fim: date,
) -> bool:
    """Verifica se o intervalo ``[ini, fim]`` intersecta o período.
    ``fim=None`` significa afastamento indeterminado → intersecta se
    ``ini`` <= período_fim.
    """
    if ini is None:
        return False
    if fim is None:
        return ini <= periodo_fim
    # intersecção não-vazia
    return not (fim < periodo_ini or ini > periodo_fim)
