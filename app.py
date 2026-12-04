from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="J&T Operations", page_icon="🚚", layout="wide", initial_sidebar_state="collapsed")
# mantém o cabeçalho nativo do Streamlit (Share, favoritar, editar, GitHub, menu) com a faixa vermelha
st.markdown(
    """<style>
    .block-container{padding:0;max-width:100%}
    footer{visibility:hidden}
    [data-testid="stHeader"]{background:linear-gradient(90deg,#b8061f,#e8283c)}
    [data-testid="stHeader"] *{color:#fff!important;fill:#fff!important}
    </style>""",
    unsafe_allow_html=True,
)
html = (Path(__file__).parent / "index.html").read_text(encoding="utf-8")
# repassa o tema escolhido no menu do Streamlit (System/Light/Dark) para o painel
try:
    tema = st.context.theme.type  # "light" | "dark"
except Exception:
    tema = "system"
html = html.replace("<body>", f"<body><script>window.JT_THEME='{tema}'</script>", 1)
components.html(html, height=2600, scrolling=True)
