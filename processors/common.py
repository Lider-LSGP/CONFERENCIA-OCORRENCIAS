"""Funções comuns: leitura de planilhas Domínio Sistemas (xls/xlsx),
desfazer mesclagens, detectar cabeçalhos e extrair dados de forma
posicional (respeitando a coluna real, sem comprimir).

Por que detectar cabeçalhos por coluna em vez de extrair "linhas úteis"?
=======================================================================
O Domínio Sistemas exporta planilhas com muitas colunas vazias e
mesclagens. Versões anteriores do app *comprimiam* colunas vazias e
adivinhavam o significado de cada célula pela ordem dela na linha. Isso
funcionou enquanto todas as linhas tinham o MESMO conjunto de campos
preenchidos – mas quebra completamente se o usuário abrir a planilha
no Excel/LibreOffice, salvar de novo, ou simplesmente apagar uma data
(o que faz a coluna sumir de algumas linhas, mudando a ordem percebida).

A nova estratégia é:
  1) ler todas as células (sem desfazer merges agressivamente);
  2) achar a linha que parece ser o cabeçalho da tabela ("Nome",
     "Início", "Fim", etc.);
  3) memorizar o ÍNDICE DA COLUNA de cada rótulo conhecido;
  4) ler cada linha de dados *direto pelas colunas memorizadas* –
     a data Fim ficar vazia continua perfeitamente reconhecível, pois
     a coluna está lá, só sem valor.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import unicodedata
from datetime import datetime, date, timedelta
from pathlib import Path
from typing import Dict, List, Optional

import openpyxl


# Excel epoch: 1899-12-30 (compatibilidade com bug do ano 1900)
_EXCEL_EPOCH = datetime(1899, 12, 30)


def to_date(v) -> Optional[date]:
    """Converte valor de célula para datetime.date, aceitando:
      * datetime/date já nativos;
      * strings em formato "DD/MM/AAAA" ou "AAAA-MM-DD";
      * números (int/float) interpretados como serial Excel
        (caso comum quando o usuário abre e salva no Excel).
    """
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (v != v):  # NaN
            return None
        if v < 60 or v > 80000:  # fora de uma faixa razável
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


# =====================================================================
# Leitura .xls / .xlsx
# =====================================================================


def _try_xlrd(src_path: str) -> Optional[openpyxl.Workbook]:
    """Tenta abrir .xls antigo com xlrd<2."""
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
    """Converte .xls -> .xlsx via LibreOffice headless."""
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
    """Abre um .xls / .xlsx tentando os três caminhos disponíveis."""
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
        "Tente abrir o arquivo no Excel e salvar novamente como .xlsx, "
        "depois faça upload aqui."
    )


# =====================================================================
# Detecção de cabeçalhos e leitura posicional
# =====================================================================


def desfazer_merges(ws) -> None:
    """Desfaz todas as mesclagens. O valor permanece somente na 1ª
    célula da mesclagem original (as outras ficam vazias)."""
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))


def _norm(s) -> str:
    """Normaliza texto: minúsculas, sem acento, sem espaços extras."""
    if s is None:
        return ""
    if not isinstance(s, str):
        s = str(s)
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.strip().lower()


def encontrar_cabecalho(
    ws,
    rotulos_obrigatorios: List[str],
    max_linhas: int = 30,
) -> Optional[Dict[str, int]]:
    """Procura a linha que contém TODOS os rótulos obrigatórios e devolve
    um mapa {rotulo_normalizado: numero_da_coluna_1indexed}.

    Retorna None se não encontrou.
    """
    alvos = [_norm(r) for r in rotulos_obrigatorios]
    for r in range(1, min(max_linhas, ws.max_row) + 1):
        encontrados: Dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            nv = _norm(v)
            if not nv:
                continue
            for alvo in alvos:
                if alvo in encontrados:
                    continue
                # Aceita "Fim" mesmo que venha como "Fim " (com espaço).
                # E "Nome" pode ser "Nome do empregado" / "Empregado".
                if nv == alvo or nv.startswith(alvo):
                    encontrados[alvo] = c
                    break
        if all(a in encontrados for a in alvos):
            return encontrados
    return None


def encontrar_cabecalho_flex(
    ws,
    grupos_sinonimos: List[List[str]],
    max_linhas: int = 30,
) -> Optional[Dict[str, int]]:
    """Variante mais flexível: cada "campo" é definido por uma LISTA de
    sinônimos. O primeiro sinônimo encontrado em uma célula passa a ser
    o representante do campo.

    Devolve {primeiro_sinonimo_normalizado_do_grupo: coluna}.
    """
    grupos_norm = [[_norm(s) for s in g] for g in grupos_sinonimos]
    for r in range(1, min(max_linhas, ws.max_row) + 1):
        achados: Dict[str, int] = {}
        usados = set()
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            nv = _norm(v)
            if not nv:
                continue
            for grupo in grupos_norm:
                chave = grupo[0]
                if chave in achados:
                    continue
                if c in usados:
                    continue
                # Casa se a célula bate exatamente OU começa com um sinônimo
                if any(nv == s or nv.startswith(s) for s in grupo):
                    achados[chave] = c
                    usados.add(c)
                    break
        # Considera achado quando TODOS os grupos foram resolvidos
        if len(achados) == len(grupos_norm):
            return achados
    return None


def encontrar_cabecalho_intervalos(
    ws,
    grupos_sinonimos: List[List[str]],
    max_linhas: int = 30,
) -> Optional[Dict[str, tuple]]:
    """Igual a encontrar_cabecalho_flex, mas devolve para cada campo o
    INTERVALO de colunas (col_min, col_max) que originalmente formava a
    mesclagem do rótulo no cabeçalho. Essencial em relatórios do
    Domínio em que o cabeçalho está mesclado por várias colunas e os
    valores dos dados caem em UMA das colunas do intervalo (mas não
    necessariamente na primeira).

    Pre-requisito: ws AINDA tem suas mesclagens (chame ANTES de
    desfazer_merges).
    """
    # Mapeia coluna inicial -> (col_min, col_max) das mesclagens da linha
    grupos_norm = [[_norm(s) for s in g] for g in grupos_sinonimos]
    # Indexa mesclagens por (linha_inicio, coluna_inicio)
    merges_por_topo: dict = {}
    for rng in ws.merged_cells.ranges:
        merges_por_topo[(rng.min_row, rng.min_col)] = (rng.min_col, rng.max_col)

    for r in range(1, min(max_linhas, ws.max_row) + 1):
        achados: Dict[str, tuple] = {}
        usados = set()
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            nv = _norm(v)
            if not nv:
                continue
            intervalo = merges_por_topo.get((r, c), (c, c))
            for grupo in grupos_norm:
                chave = grupo[0]
                if chave in achados:
                    continue
                if c in usados:
                    continue
                if any(nv == s or nv.startswith(s) for s in grupo):
                    achados[chave] = intervalo
                    usados.add(c)
                    break
        if len(achados) == len(grupos_norm):
            return achados
    return None


def valor_em_intervalo(ws, row: int, intervalo: tuple):
    """Lê a primeira célula NÃO vazia entre intervalo[0] e intervalo[1]
    na linha indicada. Retorna None se todas estiverem vazias.
    """
    col_min, col_max = intervalo
    for c in range(col_min, col_max + 1):
        v = ws.cell(row=row, column=c).value
        if v is None:
            continue
        if isinstance(v, str) and v.strip() == "":
            continue
        return v
    return None


def eh_linha_vazia(ws, row: int, cols_relevantes: List[int]) -> bool:
    """True se TODAS as colunas relevantes da linha estão vazias."""
    for c in cols_relevantes:
        v = ws.cell(row=row, column=c).value
        if v is not None and not (isinstance(v, str) and v.strip() == ""):
            return False
    return True


# Strings que sempre são ruído do Domínio
_LIXO_NORM = (
    "sistema licenciado",
    "total da rubrica",
    "total da filial",
    "total da empresa",
    "total do servico",
    "total do servico",  # sem acento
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
    "movimentos",
    "servico:",
    "8792 - dias faltas",
)


def primeira_celula_eh_lixo(ws, row: int) -> bool:
    """Inspeciona a primeira célula não vazia da linha. Se começa com um
    rótulo notório de cabeçalho/totalizador, devolve True."""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=row, column=c).value
        nv = _norm(v)
        if not nv:
            continue
        return any(nv.startswith(p) for p in _LIXO_NORM)
    return False


# =====================================================================
# Detecção do tipo de relatório
# =====================================================================


# Mapeamento tipo -> palavras-chave no título / no cabeçalho
TIPOS_RELACAO = {
    "FALTAS":       ["dias faltas", "8792", "movimentos"],
    "FERIAS":       ["relacao de ferias", "ferias calculadas"],
    "AFASTAMENTOS": ["relacao de afastamentos", "relatorio de afastamentos",
                     "afastamentos no periodo"],
    "AVISOS":       ["relacao de aviso previo", "aviso previo"],
    "RESCISOES":    ["relacao de rescisoes", "rescisoes calculadas"],
}


def detectar_tipo_relatorio(ws) -> Optional[str]:
    """Olha as primeiras ~25 linhas em busca de palavras-chave que
    identifiquem o tipo do relatório. Retorna a chave de TIPOS_RELACAO
    (uppercase) ou None."""
    # Concatena todas as células das primeiras linhas
    texto = []
    for r in range(1, min(25, ws.max_row) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                texto.append(_norm(v))
    texto_full = " ".join(texto)
    # Ordem importa: RESCISOES tem que ser checado antes de AFASTAMENTOS,
    # pois ambos contêm a palavra "rescisao"/"afastamento" só uma vez.
    for chave in ("RESCISOES", "AVISOS", "FERIAS", "AFASTAMENTOS", "FALTAS"):
        for kw in TIPOS_RELACAO[chave]:
            if kw in texto_full:
                return chave
    return None
