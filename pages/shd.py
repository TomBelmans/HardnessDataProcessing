"""SHD — Surface Hardening Depth page."""
import streamlit as st
from processing import SHD_MODE
from ui_components import render_shd_sidebar, render_shd_workflow

st.title("🔬 SHD samples")
st.caption(SHD_MODE.description)

threshold, auto_start, fallback_row = render_shd_sidebar()
render_shd_workflow(threshold, auto_start, fallback_row)
