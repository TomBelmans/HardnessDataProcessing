"""CHD — Case Hardening Depth page."""
import streamlit as st

from processing import CHD_MODE
from ui_components import render_hardness_sidebar, render_hardness_workflow

st.title("🔬 CHD samples")
st.caption(CHD_MODE.description)

settings = render_hardness_sidebar(CHD_MODE)
render_hardness_workflow(CHD_MODE, settings)
