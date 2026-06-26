"""
app.py — Streamlit entry point for hardness data processing.

Run with:  streamlit run app.py
"""

import streamlit as st

st.set_page_config(
    page_title="Hardness Data Processing",
    page_icon="🔬",
    layout="wide",
)

chd_page = st.Page("pages/chd.py", title="CHD", icon="🔬", default=True)
nhd_page = st.Page("pages/nhd.py", title="NHD", icon="🔬")
shd_page = st.Page("pages/shd.py", title="SHD", icon="🔬")

pg = st.navigation([chd_page, nhd_page, shd_page])
pg.run()
