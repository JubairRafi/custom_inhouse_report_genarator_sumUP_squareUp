from __future__ import annotations

import hashlib
import hmac
import os
import pathlib
import time

import streamlit as st

USERS_FILE = pathlib.Path(__file__).parent / "users.txt"
SESSION_MAX_SECONDS = 20 * 60  # hard cap from login time


def _hash(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def _load_users() -> dict[str, str]:
    """Collect {username: sha256hex} from users.txt and/or env vars.

    On hosted platforms (e.g. Railway) the filesystem is ephemeral, so set
    APP_USERNAME + APP_PASSWORD_HASH env vars there instead of a file.
    Env credentials take precedence over the file.
    """
    users: dict[str, str] = {}

    # 1) Local file (used in development).
    if USERS_FILE.exists():
        for raw in USERS_FILE.read_text(encoding="utf-8").splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or ":" not in line:
                continue
            username, pw_hash = line.split(":", 1)
            users[username.strip()] = pw_hash.strip()

    # 2) Environment variables (used in hosted/production).
    env_user = os.environ.get("APP_USERNAME", "").strip()
    env_hash = os.environ.get("APP_PASSWORD_HASH", "").strip()
    if env_user and env_hash:
        users[env_user] = env_hash

    return users


def verify(username: str, password: str) -> bool:
    stored = _load_users().get(username.strip())
    if stored is None:
        return False
    return hmac.compare_digest(stored, _hash(password))


def _clear_session() -> None:
    for key in ("auth_ok", "auth_user", "auth_login_ts"):
        st.session_state.pop(key, None)


_LOGIN_CSS = """
<style>
[data-testid='stSidebar'], [data-testid='stSidebarCollapsedControl'] { display: none !important; }
.login-brand { text-align: center; margin: 6vh 0 18px 0; animation: ui-fade-up .4s ease both; }
.login-brand .logo {
  width: 56px; height: 56px; margin: 0 auto 12px auto; border-radius: 16px;
  display: grid; place-items: center; font-size: 28px;
  background: linear-gradient(135deg, #4F46E5, #7C3AED); box-shadow: 0 10px 24px rgba(79,70,229,.30);
}
.login-brand h2 { margin: 0; padding: 0; font-size: 1.45rem; font-weight: 700; color: #111827; }
.login-brand p { margin: 4px 0 0 0; color: #6B7280; font-size: .9rem; }
</style>
"""


def _render_login(expired: bool = False) -> None:
    st.markdown(_LOGIN_CSS, unsafe_allow_html=True)
    _, mid, _ = st.columns([1, 1.1, 1])
    with mid:
        st.markdown(
            '<div class="login-brand"><div class="logo">📊</div>'
            '<h2>St George Reports</h2><p>Sign in to generate your sales reports</p></div>',
            unsafe_allow_html=True,
        )
        with st.container(border=True, key="card_login"):
            if expired:
                st.info("Your session expired — please sign in again.", icon="⏱️")
            with st.form("login_form", clear_on_submit=False, border=False):
                username = st.text_input("Username", placeholder="Your username")
                password = st.text_input("Password", type="password", placeholder="••••••••")
                submitted = st.form_submit_button("Sign in", type="primary", width="stretch")
            if submitted:
                if verify(username, password):
                    st.session_state["auth_ok"] = True
                    st.session_state["auth_user"] = username.strip()
                    st.session_state["auth_login_ts"] = time.time()
                    st.rerun()
                else:
                    st.error("Invalid username or password.")
    st.stop()


def require_login() -> None:
    """Gate the app. Renders the sign-in card and stops if not signed in."""
    if st.session_state.get("auth_ok"):
        elapsed = time.time() - st.session_state.get("auth_login_ts", 0)
        if elapsed > SESSION_MAX_SECONDS:
            _clear_session()
            _render_login(expired=True)
            return  # unreachable (st.stop), kept for clarity
        # Signed in and within the window — user box + sign out in the sidebar.
        with st.sidebar:
            left = max(0, int((SESSION_MAX_SECONDS - elapsed) // 60))
            st.caption(f"👤 Signed in as **{st.session_state.get('auth_user', '')}**  \n"
                       f"Session ends in about {left} min")
            if st.button("Sign out", width="stretch", key="auth_sign_out"):
                _clear_session()
                st.rerun()
        return

    _render_login()
