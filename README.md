# J&T Operations — Acompanhamento da operação

Painel em HTML com os dados do JMS (inserido em lote, PA ANA) embutidos; também aceita soltar outra planilha .xlsx na barra lateral.

- `template.html` — painel (sem dados)
- `build.py` — gera o `index.html` com os dados embutidos
- `referencias.xlsx` — abas `base` e `Distribuição de bases`
- `metas.csv` (opcional, `codigo;meta`) — metas por base
- `app.py` / `requirements.txt` — exibem o `index.html` no Streamlit (arquivo principal `app.py`)

Atualização: `python3 build.py <inserido_em_lote.xlsx> referencias.xlsx index.html "<rótulo>" "<dd/mm/aaaa às HHhMM>" [metas.csv]`

Use repositório **privado** (o painel mostra nomes de operadores e clientes).
