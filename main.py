import streamlit as st
from dashboard_app import show_dashboard

st.set_page_config(
    page_title="Factory IQ",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="expanded"
)

show_dashboard()