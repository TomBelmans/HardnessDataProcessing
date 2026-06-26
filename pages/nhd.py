"""NHD — Nitriding Hardness Depth page."""
import streamlit as st

from processing import NHD_MODE
from ui_components import render_nhd_sidebar, render_nhd_workflow

st.title("🔬 NHD samples")
st.caption(NHD_MODE.description)

norm, depth_min, depth_max, auto_start, fallback_row = render_nhd_sidebar()
render_nhd_workflow(norm, auto_start, fallback_row, depth_min, depth_max)
