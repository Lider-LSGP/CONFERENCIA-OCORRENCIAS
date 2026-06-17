"""
LiderLimpe – Tratamento de Planilhas de Ocorrências
====================================================

App Streamlit que recebe relatórios brutos do Domínio Sistemas
(FÉRIAS, AFASTAMENTOS, RESCISÕES, AVISOS, FALTAS MÊS TODO) e devolve
planilhas tratadas, prontas para conferência.

Dois modos:
  • Arquivo único — usuário escolhe empresa e tipo manualmente.
  • Lote — usuário sobe vários arquivos da mesma empresa; o app
    detecta o tipo automaticamente e devolve um .zip.

Executar localmente:
    streamlit run app.py
"""
from __future__ import annotations

import io
import os
import tempfile
import traceback
import zipfile
from pathlib import Path
from typing import Optional, Tuple

import streamlit as st

from processors import (
    carregar_workbook,
    detectar_tipo_relatorio,
    processar_faltas,
    processar_ferias,
    processar_afastamentos,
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
    layout="centered",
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

# Map UI label -> internal detection key
UI_TO_INTERNAL = {
    "FÉRIAS": "FERIAS",
    "AFASTAMENTOS": "AFASTAMENTOS",
    "RESCISÕES / AVISOS": "RESCISOES",  # avisos cai aqui também
    "FALTAS MÊS TODO": "FALTAS",
}


# ---------------------------------------------------------------------------
# Estilo
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
    .stApp { background: linear-gradient(180deg, #f5f8fc 0%, #ffffff 60%); }
    .lider-card {
        background: #ffffff; border-radius: 14px; padding: 18px 22px;
        box-shadow: 0 4px 18px rgba(15, 35, 80, 0.07);
        border: 1px solid #e6ecf4; margin-bottom: 16px;
    }
    .lider-tag {
        display:inline-block; padding:4px 10px; border-radius:999px;
        font-size:12px; font-weight:600; letter-spacing:.4px;
        background:#0e2c70; color:#fff; margin-right:6px;
    }
    .lider-h { color: #0e2c70; font-weight: 700; margin: 4px 0 4px 0; }
    .lider-sub { color:#5b6b88; font-size: 13px; }
    .stButton>button[kind="primary"] {
        background:#0e2c70; color:#fff; border:none; font-weight:600;
    }
    .stButton>button[kind="primary"]:hover { background:#ed7728; }
    [data-testid="stFileUploadDropzone"] {
        border: 2px dashed #ed7728 !important; background:#fff8f1;
    }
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
    st.markdown(
        "### Tratamento de Planilhas\n"
        "Trata os relatórios do **Domínio Sistemas** e gera a planilha "
        "de conferência."
    )
    st.markdown("---")
    st.markdown(
        "**Empresas suportadas**\n"
        "- ATIVA TERCEIRIZAÇÃO\n"
        "- LIDER LIMPE COMERCIAL\n"
        "- LIDER MULTISSERVIÇOS\n"
        "- VSP"
    )
    st.markdown(
        "**Tipos de relação**\n"
        "- Férias\n- Afastamentos\n- Rescisões / Avisos\n- Faltas mês todo"
    )
    st.markdown("---")
    st.caption("v2.0 · Suporta arquivos .xls e .xlsx do Domínio.")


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


def _processar_um_arquivo(
    src_path: str,
    empresa: str,
    tipo_interno: str,
):
    """Roda o processador correspondente."""
    if tipo_interno == "FALTAS":
        return processar_faltas(src_path, empresa)  # padrão dias_min=15
    elif tipo_interno == "FERIAS":
        return processar_ferias(src_path, empresa)
    elif tipo_interno == "AFASTAMENTOS":
        return processar_afastamentos(src_path, empresa)
    elif tipo_interno in ("RESCISOES", "AVISOS"):
        return processar_rescisoes_avisos(src_path, empresa)
    raise ValueError(f"Tipo desconhecido: {tipo_interno}")


def _detectar_tipo_arquivo(src_path: str) -> Optional[str]:
    try:
        wb = carregar_workbook(src_path)
        return detectar_tipo_relatorio(wb.active)
    except Exception:
        return None


# Rótulo amigável por tipo interno
LABEL_TIPO = {
    "FALTAS": "Faltas Mês Todo",
    "FERIAS": "Férias",
    "AFASTAMENTOS": "Afastamentos",
    "AVISOS": "Avisos de Rescisão",
    "RESCISOES": "Rescisões Calculadas",
}


# ---------------------------------------------------------------------------
# Cabeçalho
# ---------------------------------------------------------------------------
col_logo, col_title = st.columns([1, 4], vertical_alignment="center")
with col_logo:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), width=120)
with col_title:
    st.markdown('<h1 class="lider-h">Tratamento de Planilhas</h1>',
                unsafe_allow_html=True)
    st.markdown(
        '<p class="lider-sub">Carregue os relatórios brutos do Domínio '
        'Sistemas e baixe a planilha tratada e pronta para conferência.</p>',
        unsafe_allow_html=True,
    )

st.markdown("---")


# ---------------------------------------------------------------------------
# Tabs: Arquivo único × Lote
# ---------------------------------------------------------------------------
tab_unico, tab_lote = st.tabs(["📄 Arquivo único", "📦 Lote (mesma empresa)"])


# ============================ ARQUIVO ÚNICO ===============================
with tab_unico:
    st.markdown('<div class="lider-card">', unsafe_allow_html=True)
    st.markdown('<span class="lider-tag">PASSO 1</span> Configuração',
                unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        empresa_u = st.selectbox("Empresa", EMPRESAS, key="emp_unico")
    with c2:
        tipo_u = st.selectbox("Tipo de relação", TIPOS_UI, key="tipo_unico")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="lider-card">', unsafe_allow_html=True)
    st.markdown(
        '<span class="lider-tag">PASSO 2</span> Envie o relatório (.xls / .xlsx)',
        unsafe_allow_html=True,
    )
    arquivo = st.file_uploader(
        "Arraste aqui o arquivo do Domínio Sistemas",
        type=["xls", "xlsx"],
        accept_multiple_files=False,
        key="up_unico",
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if arquivo is not None:
        st.markdown('<div class="lider-card">', unsafe_allow_html=True)
        st.markdown('<span class="lider-tag">PASSO 3</span> Resultado',
                    unsafe_allow_html=True)
        src_path = _salvar_temp(arquivo)
        try:
            with st.spinner("Tratando planilha…"):
                wb = _processar_um_arquivo(
                    src_path, empresa_u, UI_TO_INTERNAL[tipo_u]
                )
            ws = wb.active
            n_emp = sum(1 for r in ws.iter_rows(min_row=4, values_only=True)
                        if r and r[0])
            bin_xlsx = _wb_para_bytes(wb)
            nome_saida = f"{_slug(empresa_u)}_{_slug(tipo_u)}_tratada.xlsx"
            st.success(f"✅ Pronto! **{n_emp}** colaboradores no resultado.")
            st.download_button(
                "⬇️ Baixar planilha tratada",
                data=bin_xlsx,
                file_name=nome_saida,
                mime=("application/vnd.openxmlformats-"
                      "officedocument.spreadsheetml.sheet"),
                type="primary",
                use_container_width=True,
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
        st.info("⬆️ Envie um arquivo `.xls` ou `.xlsx` para começar.")


# ============================== MODO LOTE ================================
with tab_lote:
    st.markdown('<div class="lider-card">', unsafe_allow_html=True)
    st.markdown('<span class="lider-tag">PASSO 1</span> Empresa do lote',
                unsafe_allow_html=True)
    empresa_l = st.selectbox("Empresa", EMPRESAS, key="emp_lote")
    st.markdown(
        '<p class="lider-sub">Envie 1 ou mais relatórios da MESMA empresa. '
        'O app detecta automaticamente se é Férias, Afastamentos, '
        'Rescisões/Avisos ou Faltas. No fim você baixa um ZIP com '
        'cada planilha tratada, mantendo os nomes originais.</p>',
        unsafe_allow_html=True,
    )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="lider-card">', unsafe_allow_html=True)
    st.markdown(
        '<span class="lider-tag">PASSO 2</span> Envie os relatórios',
        unsafe_allow_html=True,
    )
    arquivos = st.file_uploader(
        "Arraste os arquivos do Domínio (.xls / .xlsx)",
        type=["xls", "xlsx"],
        accept_multiple_files=True,
        key="up_lote",
    )
    st.markdown('</div>', unsafe_allow_html=True)

    if arquivos:
        st.markdown('<div class="lider-card">', unsafe_allow_html=True)
        st.markdown('<span class="lider-tag">PASSO 3</span> Resultado',
                    unsafe_allow_html=True)
        resultados = []  # (nome_saida, bytes, status, msg, qtd)
        progresso = st.progress(0.0)
        for i, up in enumerate(arquivos):
            src_path = _salvar_temp(up)
            base = up.name.rsplit(".", 1)[0]
            try:
                tipo = _detectar_tipo_arquivo(src_path)
                if not tipo:
                    resultados.append((up.name, None, "skipped",
                                       "Tipo não reconhecido", 0))
                    continue
                wb = _processar_um_arquivo(src_path, empresa_l, tipo)
                ws = wb.active
                n_emp = sum(1 for r in ws.iter_rows(min_row=4, values_only=True)
                            if r and r[0])
                bin_xlsx = _wb_para_bytes(wb)
                nome_saida = f"{base} - tratada.xlsx"
                resultados.append((nome_saida, bin_xlsx, "ok",
                                   LABEL_TIPO.get(tipo, tipo), n_emp))
            except Exception as e:
                resultados.append((up.name, None, "error", str(e), 0))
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
                    "Status": "✅ OK" if r[2] == "ok"
                              else ("⏭ Ignorado" if r[2] == "skipped" else "❌ Erro"),
                    "Tipo detectado": r[3],
                    "Colaboradores": r[4] if r[2] == "ok" else "",
                }
                for r in resultados
            ])
            st.dataframe(df, hide_index=True, use_container_width=True)
        except Exception:
            for r in resultados:
                st.write(f"- {r[0]}: {r[2]} / {r[3]}")

        # Gera zip dos arquivos OK
        okay = [r for r in resultados if r[2] == "ok"]
        if okay:
            zip_buff = io.BytesIO()
            with zipfile.ZipFile(zip_buff, "w", zipfile.ZIP_DEFLATED) as zf:
                for nome, data, *_ in okay:
                    zf.writestr(nome, data)
            zip_buff.seek(0)
            st.download_button(
                f"⬇️ Baixar ZIP com {len(okay)} planilha(s) tratada(s)",
                data=zip_buff.getvalue(),
                file_name=f"{_slug(empresa_l)}_planilhas_tratadas.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True,
            )
        else:
            st.warning("Nenhum arquivo foi processado com sucesso. "
                       "Verifique a tabela acima.")
        st.markdown('</div>', unsafe_allow_html=True)
    else:
        st.info("⬆️ Envie um ou mais arquivos `.xls`/`.xlsx` da mesma empresa.")


# ---------------------------------------------------------------------------
# Rodapé
# ---------------------------------------------------------------------------
st.markdown("---")
st.caption(
    "🛠 Desenvolvido para o grupo LiderLimpe • Os arquivos são tratados em "
    "memória e nenhuma planilha fica armazenada no servidor."
)
