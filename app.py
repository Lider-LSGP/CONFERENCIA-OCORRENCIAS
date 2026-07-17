"""
LiderLimpe – Tratamento de Planilhas de Ocorrências
====================================================

App Streamlit para tratar relatórios do Domínio Sistemas e devolver
planilhas de conferência prontas para uso.

Tipos suportados:
  • FÉRIAS
  • AFASTAMENTOS  (com filtro de período: dia 20 do mês anterior → fim do
                   mês vigente, deduzido automaticamente da data de
                   emissão do próprio relatório)
  • RESCISÕES / AVISOS  (detectado automaticamente)
  • FALTAS MÊS TODO  (filtro fixo em > 15 dias)

Dois modos:
  • Arquivo único
  • Lote (mesma empresa) — o app detecta o tipo de cada arquivo e devolve
    um ZIP com todos os resultados.

Rodar:
    streamlit run app.py
"""
from __future__ import annotations

import io
import os
import tempfile
import traceback
import zipfile
from datetime import date
from pathlib import Path
from typing import Optional

import streamlit as st

from processors import (
    carregar_workbook,
    data_emissao_relatorio,
    detectar_tipo_relatorio,
    periodo_referencia,
    processar_afastamentos,
    processar_faltas,
    processar_ferias,
    processar_rescisoes_avisos,
)


# ---------------------------------------------------------------------------
# Configuração
# ---------------------------------------------------------------------------

APP_DIR = Path(__file__).parent.resolve()
LOGO_PATH = APP_DIR / "assets" / "logo.png"

st.set_page_config(
    page_title="LiderLimpe • Tratamento de Planilhas",
    page_icon=str(LOGO_PATH) if LOGO_PATH.exists() else "📋",
    layout="wide",
    initial_sidebar_state="expanded",
)


EMPRESAS = [
    "ATIVA TERCEIRIZAÇÃO",
    "LIDER LIMPE COMERCIAL",
    "LIDER MULTISSERVIÇOS",
    "VSP",
]

TIPOS_UI = [
    "FÉRIAS",
    "AFASTAMENTOS",
    "RESCISÕES / AVISOS",
    "FALTAS MÊS TODO",
]

UI_TO_INTERNAL = {
    "FÉRIAS": "FERIAS",
    "AFASTAMENTOS": "AFASTAMENTOS",
    "RESCISÕES / AVISOS": "RESCISOES",
    "FALTAS MÊS TODO": "FALTAS",
}

LABEL_TIPO = {
    "FALTAS": "Faltas Mês Todo",
    "FERIAS": "Férias",
    "AFASTAMENTOS": "Afastamentos",
    "AVISOS": "Avisos de Rescisão",
    "RESCISOES": "Rescisões Calculadas",
}


# ---------------------------------------------------------------------------
# Estilo
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
    /* Fundo em degradê suave */
    .stApp { background: linear-gradient(180deg, #f5f8fc 0%, #ffffff 60%); }

    /* Container principal com largura confortável */
    .block-container { max-width: 1100px; padding-top: 1.4rem; }

    /* Cards */
    .ll-card {
        background: #ffffff; border-radius: 16px; padding: 20px 24px;
        box-shadow: 0 6px 22px rgba(15, 35, 80, 0.08);
        border: 1px solid #e6ecf4; margin-bottom: 18px;
    }
    .ll-tag {
        display:inline-block; padding:4px 10px; border-radius:999px;
        font-size:12px; font-weight:600; letter-spacing:.4px;
        background:#0e2c70; color:#fff; margin-right:8px;
    }
    .ll-tag.ok {  background:#20a15b; }
    .ll-tag.warn{ background:#ed7728; }

    .ll-h1 { color: #0e2c70; font-weight: 800; margin: 4px 0 2px 0; font-size: 28px; }
    .ll-h2 { color: #0e2c70; font-weight: 700; margin: 8px 0 2px 0; font-size: 18px; }
    .ll-sub { color:#5b6b88; font-size: 13px; margin-bottom: 6px; }

    .stButton>button[kind="primary"] {
        background:linear-gradient(135deg, #0e2c70, #1a4bb1);
        color:#fff; border:none; font-weight:700; border-radius:10px;
        padding:10px 18px; box-shadow: 0 4px 14px rgba(14,44,112,0.25);
    }
    .stButton>button[kind="primary"]:hover {
        background: linear-gradient(135deg, #ed7728, #f39a5a);
        box-shadow: 0 4px 14px rgba(237,119,40,0.35);
    }

    [data-testid="stFileUploadDropzone"] {
        border: 2px dashed #ed7728 !important; background:#fff8f1;
        border-radius: 12px;
    }

    /* Tabs mais pronunciadas */
    .stTabs [data-baseweb="tab-list"] { gap: 10px; }
    .stTabs [data-baseweb="tab"] {
        background:#eef2f9; border-radius: 10px 10px 0 0;
        padding: 10px 22px; font-weight: 600;
    }
    .stTabs [aria-selected="true"] { background:#0e2c70 !important; color:#fff !important; }

    /* Chips coloridas */
    .chip { display:inline-block; padding:3px 10px; border-radius:999px;
            font-size:11px; font-weight:600; margin-right:4px; }
    .chip.ferias { background:#e0efd8; color:#3d5a2c; }
    .chip.afast  { background:#d8e6fa; color:#1c3a6b; }
    .chip.rescis { background:#f9dede; color:#792e2e; }
    .chip.avisos { background:#fce8d0; color:#7a4914; }
    .chip.faltas { background:#eae0f7; color:#4d2c78; }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Sidebar
# ---------------------------------------------------------------------------
with st.sidebar:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), use_container_width=True)
    st.markdown("### Conferência de Ocorrências")
    st.markdown(
        "Trata os relatórios do **Domínio Sistemas** e devolve a planilha "
        "de conferência com cores, filtros e fórmulas já aplicados."
    )
    st.markdown("---")
    st.markdown(
        "**Empresas suportadas**  \n"
        "• ATIVA TERCEIRIZAÇÃO  \n"
        "• LIDER LIMPE COMERCIAL  \n"
        "• LIDER MULTISSERVIÇOS  \n"
        "• VSP"
    )
    st.markdown(
        "**Tipos de relação**  \n"
        "• Férias  \n• Afastamentos  \n• Rescisões / Avisos  \n• Faltas Mês Todo"
    )
    st.markdown("---")
    st.caption("v3.0 · Aceita .xls e .xlsx do Domínio, mesmo depois de reabertos no Excel.")


# ---------------------------------------------------------------------------
# Cabeçalho
# ---------------------------------------------------------------------------
col_logo, col_title = st.columns([1, 5], vertical_alignment="center")
with col_logo:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), width=110)
with col_title:
    st.markdown('<h1 class="ll-h1">Tratamento de Planilhas</h1>', unsafe_allow_html=True)
    st.markdown(
        '<p class="ll-sub">Carregue os relatórios brutos do Domínio Sistemas '
        'e baixe a planilha já tratada, colorida e pronta para uso.</p>',
        unsafe_allow_html=True,
    )

st.markdown("---")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _salvar_temp(uploaded) -> str:
    suffix = "." + uploaded.name.rsplit(".", 1)[-1].lower()
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded.getbuffer())
    tmp.flush()
    tmp.close()
    return tmp.name


def _wb_para_bytes(wb) -> bytes:
    buff = io.BytesIO()
    wb.save(buff)
    buff.seek(0)
    return buff.read()


def _slug(s: str) -> str:
    s = (s or "").strip().lower()
    out = []
    for ch in s:
        if ch.isalnum():
            out.append(ch)
        elif ch in " -_":
            out.append("_")
    return "".join(out).strip("_") or "saida"


def _chip_tipo(tipo: str) -> str:
    m = {
        "FERIAS": ("ferias", "Férias"),
        "AFASTAMENTOS": ("afast", "Afastamentos"),
        "RESCISOES": ("rescis", "Rescisões"),
        "AVISOS": ("avisos", "Avisos"),
        "FALTAS": ("faltas", "Faltas"),
    }
    cls, lbl = m.get(tipo, ("", tipo))
    return f'<span class="chip {cls}">{lbl}</span>'


def _processar(
    src_path: str,
    empresa: str,
    tipo_interno: str,
    *,
    data_ref: Optional[date] = None,
):
    if tipo_interno == "FALTAS":
        return processar_faltas(src_path, empresa)
    if tipo_interno == "FERIAS":
        return processar_ferias(src_path, empresa)
    if tipo_interno == "AFASTAMENTOS":
        return processar_afastamentos(src_path, empresa, data_ref=data_ref)
    if tipo_interno in ("RESCISOES", "AVISOS"):
        return processar_rescisoes_avisos(src_path, empresa)
    raise ValueError(f"Tipo desconhecido: {tipo_interno}")


def _detectar_tipo(src_path: str) -> Optional[str]:
    try:
        wb = carregar_workbook(src_path)
        return detectar_tipo_relatorio(wb.active)
    except Exception:
        return None


def _emissao_relatorio(src_path: str) -> Optional[date]:
    try:
        wb = carregar_workbook(src_path)
        return data_emissao_relatorio(wb.active)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Tabs
# ---------------------------------------------------------------------------
tab_unico, tab_lote = st.tabs(["📄  Arquivo único", "📦  Lote (mesma empresa)"])


# ============================ ARQUIVO ÚNICO ===============================
with tab_unico:
    st.markdown('<div class="ll-card">', unsafe_allow_html=True)
    st.markdown('<span class="ll-tag">PASSO 1</span> Configuração',
                unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        empresa_u = st.selectbox("Empresa", EMPRESAS, key="emp_unico")
    with c2:
        tipo_u = st.selectbox("Tipo de relação", TIPOS_UI, key="tipo_unico")

    # Data de referência é exibida só para AFASTAMENTOS
    data_ref_u: Optional[date] = None
    if tipo_u == "AFASTAMENTOS":
        st.markdown(
            '<p class="ll-sub" style="margin-top:12px">'
            'Filtro de período: mantém apenas afastamentos que <b>batem com o '
            'intervalo do dia 20 do mês anterior até o fim do mês vigente</b>. '
            'A data abaixo determina o "mês vigente"; se deixar vazio, o app '
            'lê automaticamente da emissão do próprio relatório.'
            '</p>',
            unsafe_allow_html=True,
        )
        usar_ref = st.checkbox(
            "Usar data de referência específica (senão detecta do relatório)",
            value=False, key="usar_ref",
        )
        if usar_ref:
            data_ref_u = st.date_input(
                "Data de referência (define o mês vigente)",
                value=date.today(), format="DD/MM/YYYY",
                key="data_ref_unico",
            )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="ll-card">', unsafe_allow_html=True)
    st.markdown('<span class="ll-tag">PASSO 2</span> Envie o relatório (.xls / .xlsx)',
                unsafe_allow_html=True)
    arquivo = st.file_uploader(
        "Arraste aqui o arquivo do Domínio Sistemas",
        type=["xls", "xlsx"],
        accept_multiple_files=False,
        key="up_unico",
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if arquivo is not None:
        st.markdown('<div class="ll-card">', unsafe_allow_html=True)
        st.markdown('<span class="ll-tag ok">PASSO 3</span> Resultado',
                    unsafe_allow_html=True)
        src_path = _salvar_temp(arquivo)
        try:
            # Extras para exibir informação útil
            emissao_detectada = _emissao_relatorio(src_path)
            with st.spinner("Tratando planilha…"):
                wb = _processar(
                    src_path, empresa_u, UI_TO_INTERNAL[tipo_u],
                    data_ref=data_ref_u,
                )
            ws = wb.active
            n_emp = sum(1 for r in ws.iter_rows(min_row=4, values_only=True)
                        if r and r[0])
            bin_xlsx = _wb_para_bytes(wb)
            nome_saida = f"{_slug(empresa_u)}_{_slug(tipo_u)}_tratada.xlsx"

            cA, cB, cC = st.columns(3)
            cA.metric("Colaboradores no resultado", n_emp)
            if emissao_detectada:
                cB.metric("Emissão do relatório",
                          emissao_detectada.strftime("%d/%m/%Y"))
            if tipo_u == "AFASTAMENTOS":
                ref = data_ref_u or emissao_detectada or date.today()
                p_ini, p_fim = periodo_referencia(ref)
                cC.metric("Período filtrado",
                          f"{p_ini.strftime('%d/%m')} → {p_fim.strftime('%d/%m/%Y')}")

            st.download_button(
                "⬇️  Baixar planilha tratada",
                data=bin_xlsx, file_name=nome_saida,
                mime=("application/vnd.openxmlformats-"
                      "officedocument.spreadsheetml.sheet"),
                type="primary", use_container_width=True,
            )
            with st.expander("👀 Pré-visualizar primeiras 20 linhas"):
                try:
                    import pandas as pd  # type: ignore
                    data = [list(r) for r in ws.iter_rows(values_only=True)]
                    st.dataframe(
                        pd.DataFrame(data[:25]),
                        use_container_width=True, hide_index=True,
                    )
                except Exception as e:
                    st.info(f"Pré-visualização indisponível: {e}")
        except RuntimeError as e:
            st.error(f"⚠️ {e}")
        except Exception:
            st.exception(traceback.format_exc())
        finally:
            try:
                os.unlink(src_path)
            except OSError:
                pass
        st.markdown('</div>', unsafe_allow_html=True)
    else:
        st.info("⬆️  Envie um arquivo `.xls` ou `.xlsx` para começar.")


# ============================== MODO LOTE ================================
with tab_lote:
    st.markdown('<div class="ll-card">', unsafe_allow_html=True)
    st.markdown('<span class="ll-tag">PASSO 1</span> Configuração do lote',
                unsafe_allow_html=True)
    cA, cB = st.columns(2)
    with cA:
        empresa_l = st.selectbox("Empresa", EMPRESAS, key="emp_lote")
    with cB:
        usar_ref_l = st.checkbox(
            "Definir data de referência para AFASTAMENTOS",
            value=False, key="usar_ref_lote",
        )
    data_ref_l: Optional[date] = None
    if usar_ref_l:
        data_ref_l = st.date_input(
            "Data de referência (define o mês vigente para o filtro)",
            value=date.today(), format="DD/MM/YYYY", key="data_ref_lote",
        )
    st.markdown(
        '<p class="ll-sub" style="margin-top:12px">'
        'Envie 1 ou mais relatórios da <b>MESMA empresa</b>. O app detecta '
        'automaticamente se cada arquivo é Férias, Afastamentos, '
        'Rescisões/Avisos ou Faltas. No fim você baixa um <b>ZIP</b> com '
        'todas as planilhas tratadas (nomes originais preservados).</p>',
        unsafe_allow_html=True,
    )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="ll-card">', unsafe_allow_html=True)
    st.markdown('<span class="ll-tag">PASSO 2</span> Envie os relatórios',
                unsafe_allow_html=True)
    arquivos = st.file_uploader(
        "Arraste os arquivos do Domínio (.xls / .xlsx)",
        type=["xls", "xlsx"],
        accept_multiple_files=True,
        key="up_lote",
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if arquivos:
        st.markdown('<div class="ll-card">', unsafe_allow_html=True)
        st.markdown('<span class="ll-tag ok">PASSO 3</span> Resultado',
                    unsafe_allow_html=True)
        resultados = []  # (nome_saida, bytes, status, tipo_pt, qtd, emissao)
        progresso = st.progress(0.0)
        for i, up in enumerate(arquivos):
            src_path = _salvar_temp(up)
            base = up.name.rsplit(".", 1)[0]
            try:
                tipo = _detectar_tipo(src_path)
                emissao = _emissao_relatorio(src_path)
                if not tipo:
                    resultados.append((up.name, None, "skipped",
                                       "Tipo não reconhecido", 0, None))
                    continue
                wb = _processar(src_path, empresa_l, tipo, data_ref=data_ref_l)
                ws = wb.active
                n_emp = sum(1 for r in ws.iter_rows(min_row=4, values_only=True)
                            if r and r[0])
                bin_xlsx = _wb_para_bytes(wb)
                nome_saida = f"{base} - tratada.xlsx"
                resultados.append((nome_saida, bin_xlsx, "ok",
                                   LABEL_TIPO.get(tipo, tipo), n_emp, emissao))
            except Exception as e:
                resultados.append((up.name, None, "error", str(e), 0, None))
            finally:
                try:
                    os.unlink(src_path)
                except OSError:
                    pass
            progresso.progress((i + 1) / len(arquivos))

        # Tabela de resultados
        st.write("### Resumo do processamento")
        try:
            import pandas as pd  # type: ignore
            df = pd.DataFrame([
                {
                    "Arquivo": r[0],
                    "Status": ("✅ OK" if r[2] == "ok"
                               else ("⏭ Ignorado" if r[2] == "skipped"
                                     else "❌ Erro")),
                    "Tipo detectado": r[3],
                    "Colaboradores": r[4] if r[2] == "ok" else "",
                    "Emissão": r[5].strftime("%d/%m/%Y") if r[5] else "",
                }
                for r in resultados
            ])
            st.dataframe(df, hide_index=True, use_container_width=True)
        except Exception:
            for r in resultados:
                st.write(f"- {r[0]}: {r[2]} / {r[3]}")

        okay = [r for r in resultados if r[2] == "ok"]
        if okay:
            zip_buff = io.BytesIO()
            with zipfile.ZipFile(zip_buff, "w", zipfile.ZIP_DEFLATED) as zf:
                for nome, data, *_ in okay:
                    zf.writestr(nome, data)
            zip_buff.seek(0)
            st.download_button(
                f"⬇️  Baixar ZIP com {len(okay)} planilha(s) tratada(s)",
                data=zip_buff.getvalue(),
                file_name=f"{_slug(empresa_l)}_planilhas_tratadas.zip",
                mime="application/zip",
                type="primary", use_container_width=True,
            )
        else:
            st.warning("Nenhum arquivo foi processado com sucesso. "
                       "Verifique a tabela acima.")
        st.markdown('</div>', unsafe_allow_html=True)
    else:
        st.info("⬆️  Envie um ou mais arquivos `.xls`/`.xlsx` da mesma empresa.")


# ---------------------------------------------------------------------------
# Rodapé
# ---------------------------------------------------------------------------
st.markdown("---")
st.caption(
    "🛠  Desenvolvido para o grupo LiderLimpe · "
    "Todos os arquivos são tratados em memória — nenhuma planilha fica "
    "armazenada no servidor."
)
