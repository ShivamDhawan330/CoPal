import streamlit as st

from study_core import render_setup_page


st.set_page_config(page_title="CoPal", page_icon=":books:")
st.markdown(
    """
    <style>
    [data-testid="stSidebarNav"] {
        display: none;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

render_setup_page()
