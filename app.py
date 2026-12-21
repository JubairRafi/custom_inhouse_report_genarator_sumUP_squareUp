"""
app.py
======
St George Report Manager — entry point (run: streamlit run app.py).

Sets up the page, applies the shared style, asks for sign-in, then shows the
page chosen in the sidebar menu:
    views/sumup.py   — SumUp reports (Kings Road + St Martin Excel exports)
    views/square.py  — Square reports (CSV export, quick reports + templates)
"""
import streamlit as st

st.set_page_config(
    page_title="St George Reports",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="auto",
)

import auth  # noqa: E402  (must come after set_page_config)
import ui    # noqa: E402

ui.inject_css()
auth.require_login()

nav = st.navigation([
    st.Page("views/sumup.py",  title="SumUp reports",  icon="📊", default=True),
    st.Page("views/square.py", title="Square reports", icon="🟪"),
])
nav.run()
