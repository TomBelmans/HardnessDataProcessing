"""NHD — Nitriding Hardness Depth page."""
import streamlit as st

from processing import NHD_MODE
from ui_components import render_nhd_sidebar, render_nhd_workflow

st.title("🔬 NHD samples")
st.caption(NHD_MODE.description)

settings = render_nhd_sidebar(NHD_MODE)
render_nhd_workflow(NHD_MODE, settings)
