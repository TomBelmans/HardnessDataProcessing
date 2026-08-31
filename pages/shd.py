"""SHD — Surface Hardening Depth page."""
import streamlit as st

from processing import SHD_MODE
from ui_components import render_hardness_sidebar, render_hardness_workflow

st.title("🔬 SHD samples")
st.caption(SHD_MODE.description)

settings = render_hardness_sidebar(SHD_MODE)
render_hardness_workflow(SHD_MODE, settings)
