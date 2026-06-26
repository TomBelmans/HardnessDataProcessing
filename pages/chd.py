"""CHD — Case Hardening Depth page."""
import streamlit as st

from processing import CHD_MODE
from ui_components import render_chd_sidebar, render_chd_workflow

st.title("🔬 CHD samples")
st.caption(CHD_MODE.description)

threshold, depth_min, depth_max, auto_start, fallback_row = render_chd_sidebar()
render_chd_workflow(threshold, depth_min, depth_max, auto_start, fallback_row)
