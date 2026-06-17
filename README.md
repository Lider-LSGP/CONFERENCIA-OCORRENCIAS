# LiderLimpe • Tratamento de Planilhas de Ocorrências

App em **Streamlit** que recebe relatórios brutos do **Domínio Sistemas**
e devolve a planilha de conferência tratada (cabeçalhos limpos, células
desmescladas, colunas vazias removidas, formatação consistente).

| Empresa suportada       | Tipo de relação suportado |
| ----------------------- | ------------------------- |
| ATIVA TERCEIRIZAÇÃO     | Férias                    |
| LIDER LIMPE COMERCIAL   | Afastamentos              |
| LIDER MULTISSERVIÇOS    | Rescisões / Avisos        |
| VSP                     | Faltas Mês Todo           |

---

## 🚀 Como rodar localmente

```bash
git clone https://github.com/<seu-usuario>/liderlimpe-planilhas.git
cd liderlimpe-planilhas
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Abra <http://localhost:8501> no navegador.

---

## ☁️ Deploy no Streamlit Community Cloud

1. Faça **fork / push** deste repositório para o seu GitHub.
2. Acesse <https://share.streamlit.io> e crie um novo app apontando para
   `app.py`.
3. Os arquivos `requirements.txt` e `packages.txt` instalam Python e
   sistema (LibreOffice) automaticamente.

> O LibreOffice é usado como **fallback** caso o `.xls` exportado pelo
> Domínio Sistemas esteja em um formato BIFF antigo que o `xlrd` recusa.
> Sem LibreOffice o app ainda funciona para `.xlsx` ou para `.xls`
> tradicionais; basta orientar o usuário a “Salvar como `.xlsx`” no
> Excel antes do upload.

---

## 🧩 Estrutura do código

```
app.py                 # Interface Streamlit
processors/
├── __init__.py
├── common.py          # Carregar .xls/.xlsx, desfazer merges, remover lixo
├── faltas.py          # Faltas Mês Todo
├── ferias.py          # Relação de Férias
├── afastamentos.py    # Afastamentos INSS / licenças
└── rescisoes.py       # Avisos & Rescisões calculadas
assets/
└── logo.png
requirements.txt
packages.txt           # libreoffice-calc (apenas Streamlit Cloud / Linux)
.streamlit/config.toml
.gitignore
```

Cada *processor* segue o mesmo contrato:

```python
wb = processar_xxx(caminho_xls: str, empresa: str, **opcoes) -> openpyxl.Workbook
```

Retorna sempre um *workbook* `openpyxl` já com cabeçalho, estilos e
formatação aplicados. O `app.py` apenas chama o processador correto
conforme a escolha do usuário.

---

## 🧪 Regras de tratamento

### Faltas Mês Todo
- Remove o bloco de cabeçalho do Domínio (linhas 1–9).
- Desfaz mesclagens e descarta linhas/colunas em branco.
- Descarta repetições de cabeçalho a cada quebra de página.
- Mantém apenas: **Nome**, **Referência**, **Valor informado** (dias) e
  **Unidade**.
- O slider “Manter apenas colaboradores com mais de N dias” permite
  isolar as faltas próximas de mês inteiro (12×36, 5×2, feriado).

### Férias
- Mantém apenas **Nome**, vazio e **Início / Fim**.
- Cada empregado ocupa duas linhas: a primeira contém o nome e a data de
  início, a segunda contém somente a data fim.
- Descarta totalizadores, “Servico:” e cabeçalhos repetidos.

### Afastamentos
- Mantém **Nome**, **Início**, **Fim** e **Motivo do afastamento**.
- Se a data fim estiver vazia, mantém vazia (afastamento indeterminado).

### Rescisões / Avisos
Detecta automaticamente se o arquivo é **Aviso Prévio** ou **Rescisões
Calculadas**.

Saída comum (aba “Planilha1”):
- A `Empregado`
- C `Aviso`
- D `Aviso cumprido (dias)` — fórmula:
    - `=SE(C=E; 0; E-7)` para tipo **EMPRESA**
    - `=SE(C=E; 0; E-C-7)` para tipo **Colaborador**
- E `Demissão`
- F `Concedido por` (EMPRESA / Colaborador)
- G `Motivo da demissão` (somente para rescisões calculadas)

Cores aplicadas:
- **Azul claro** → linhas de tipo EMPRESA
- **Verde claro** → linhas de tipo Colaborador
- **Amarelo** → coluna D quando o aviso *não* foi pago no ato (aviso
  cumprido)

Uma linha em branco separa cada empregado para melhorar a leitura.

---

## 🤝 Contribuindo

PRs são bem-vindos. Sugestão de fluxo:

```bash
pre-commit install
ruff check .
pytest -q
```

---

## 📜 Licença

Uso interno do grupo LiderLimpe.
