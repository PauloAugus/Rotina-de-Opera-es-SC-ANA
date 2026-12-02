from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="J&T Operations", page_icon="🚚", layout="wide")
st.markdown(
    "<style>.block-container{padding:0;max-width:100%}header,footer{visibility:hidden}</style>",
    unsafe_allow_html=True,
)
html = (Path(__file__).parent / "index.html").read_text(encoding="utf-8")
components.html(html, height=2600, scrolling=True)
