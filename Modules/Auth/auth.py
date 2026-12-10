"""
==================================================
AUTH MODULE - SVKM EXAM AUTOMATION SUITE
==================================================
Handles @svkm.ac.in identity-based authentication, one-time Admin approval
workflow, session verification, rate limiting, login UI, and logout auditing.
"""

from __future__ import annotations

import hmac
import time
import uuid
from typing import Dict, Optional, Tuple

import streamlit as st

from Modules.Auth.db import (
    create_user_request,
    derive_name_from_email,
    get_admin_email,
    get_user,
    init_db,
    normalize_and_validate_svkm_email,
    record_login_event,
    touch_last_login,
    verify_password_hash,
)

DEFAULT_PASSWORD = "Exam@111"
MAX_FAILED_ATTEMPTS = 5
LOCKOUT_SECONDS = 60
STATUS_RECHECK_INTERVAL_SEC = 30.0


def get_auth_password() -> str:
    """Legacy helper retrieving fallback password from st.secrets if configured."""
    try:
        if "auth" in st.secrets:
            if "admin_password" in st.secrets["auth"]:
                return str(st.secrets["auth"]["admin_password"])
            if "password" in st.secrets["auth"]:
                return str(st.secrets["auth"]["password"])
    except Exception:
        pass
    return DEFAULT_PASSWORD


def verify_password(entered_password: str, expected_password: str) -> bool:
    """Constant-time plaintext comparison helper."""
    if not entered_password:
        return False
    return hmac.compare_digest(entered_password.strip(), expected_password.strip())


def authenticate_user(raw_email: str, password: str) -> Tuple[bool, str, Optional[Dict]]:
    """
    Authenticates an @svkm.ac.in user against persistent storage.
    Returns (success, message, user_record).
    """
    ok, email_or_err = normalize_and_validate_svkm_email(raw_email)
    if not ok:
        return False, email_or_err, None

    if not password:
        return False, "Please enter your password.", None

    user = get_user(email_or_err)
    if user is None:
        record_login_event(
            user_email=email_or_err,
            event_type="login_failed",
            details="Unknown @svkm.ac.in account",
        )
        return False, "Invalid email ID or password. New users must request access first.", None

    if not verify_password_hash(password, user.get("password_hash", "")):
        record_login_event(
            user_email=email_or_err,
            user_name=user.get("full_name", ""),
            event_type="login_failed",
            details="Incorrect password",
        )
        return False, "Invalid email ID or password.", None

    status = user.get("status", "pending")
    if status == "pending":
        record_login_event(
            user_email=email_or_err,
            user_name=user.get("full_name", ""),
            event_type="blocked_pending",
            details="Login attempted while pending one-time admin approval",
        )
        return (
            False,
            f"Your account is awaiting one-time approval from Admin ({get_admin_email()}). "
            "Once approved, you can sign in directly anytime.",
            user,
        )

    if status in ("rejected", "revoked"):
        record_login_event(
            user_email=email_or_err,
            user_name=user.get("full_name", ""),
            event_type="blocked_revoked",
            details=f"Login blocked (status={status})",
        )
        return (
            False,
            f"Your access is currently '{status}'. Please contact Admin ({get_admin_email()}).",
            user,
        )

    if status != "approved":
        return False, "Account is not active.", user

    return True, "Signed in successfully.", user


def _clear_auth_session() -> None:
    """Clears all authentication and usage tracking keys from session_state."""
    for key in (
        "authenticated",
        "user_email",
        "user_name",
        "user_role",
        "_auth_session_id",
        "_auth_last_status_check",
        "_platform_tracked_tool",
        "_platform_active_tool",
        "_platform_tool_initialized",
        "_platform_tool_baseline",
        "_platform_tool_log_id",
        "_platform_tool_actions",
        "_platform_tool_last_ping",
        "_platform_purge_checked",
    ):
        st.session_state.pop(key, None)
    st.session_state["authenticated"] = False


def logout() -> None:
    """Logs the user out, records audit event, and reruns."""
    if st.session_state.get("authenticated") and st.session_state.get("user_email"):
        record_login_event(
            user_email=st.session_state.get("user_email", ""),
            user_name=st.session_state.get("user_name", ""),
            event_type="logout",
            session_id=st.session_state.get("_auth_session_id", ""),
            details="User signed out",
        )
    _clear_auth_session()
    st.rerun()


def get_current_user() -> Dict[str, str]:
    """Returns active session user details."""
    email = st.session_state.get("user_email", "")
    return {
        "email": email,
        "name": st.session_state.get("user_name") or derive_name_from_email(email),
        "role": st.session_state.get("user_role", "user"),
        "session_id": st.session_state.get("_auth_session_id", ""),
    }


def is_admin() -> bool:
    """Returns True only if the current authenticated session belongs to an approved Admin."""
    if not st.session_state.get("authenticated", False):
        return False
    if st.session_state.get("user_role") != "admin":
        return False
    email = st.session_state.get("user_email", "")
    if not email:
        return False
    user = get_user(email)
    return bool(user and user.get("role") == "admin" and user.get("status") == "approved")


def render_login_page() -> None:
    """Renders the centralized @svkm.ac.in Sign In & Request Access screen."""
    login_css = """
    <style>
    [data-testid="stSidebar"] {
        display: none !important;
    }
    [data-testid="stSidebarCollapsedControl"] {
        display: none !important;
    }
    .badge-ced {
        display: inline-block;
        background-color: #dbeafe;
        color: #1e40af;
        font-size: 0.85rem;
        font-weight: 600;
        padding: 0.35rem 0.9rem;
        border-radius: 9999px;
        margin-bottom: 1rem;
    }
    </style>
    """
    st.markdown(login_css, unsafe_allow_html=True)

    if "_login_failed_count" not in st.session_state:
        st.session_state["_login_failed_count"] = 0
    if "_login_lockout_until" not in st.session_state:
        st.session_state["_login_lockout_until"] = 0.0

    _, col2, _ = st.columns([1, 2, 1])
    with col2:
        st.markdown(
            """
            <div style="text-align: center; margin-top: 2.2rem; margin-bottom: 1.25rem;">
                <div class="badge-ced">🏛️ SVKM's Centralized Examination Division</div>
                <h1 style="font-size: 2rem; font-weight: 700; color: #1e3a8a; margin-bottom: 0.25rem;">
                    🎓 Exam Automation Suite
                </h1>
                <p style="color: #64748b; font-size: 0.95rem;">
                    Sign in with your approved <b>@svkm.ac.in</b> ID to access examination tools
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if st.session_state.get("_auth_revoked_notice"):
            st.error(st.session_state.pop("_auth_revoked_notice"))

        with st.container(border=True):
            tab_signin, tab_register = st.tabs(["🔑 Sign In", "📝 Request Access (New User)"])

            with tab_signin:
                now_ts = time.time()
                lockout_remaining = int(st.session_state["_login_lockout_until"] - now_ts)
                if lockout_remaining > 0:
                    st.warning(
                        f"Too many failed sign-in attempts. Please wait {lockout_remaining}s before trying again."
                    )

                with st.form("svkm_login_form", clear_on_submit=False):
                    login_email = st.text_input(
                        "SVKM Email ID",
                        placeholder="firstname.lastname@svkm.ac.in",
                        key="_login_email_input",
                    )
                    login_password = st.text_input(
                        "Password",
                        type="password",
                        placeholder="Enter your password",
                        key="_login_password_input",
                    )
                    st.markdown("<div style='margin-top: 8px;'></div>", unsafe_allow_html=True)
                    submit_login = st.form_submit_button(
                        "🚀 Sign In",
                        use_container_width=True,
                        type="primary",
                        disabled=lockout_remaining > 0,
                    )

                    if submit_login:
                        success, msg, user = authenticate_user(login_email, login_password)
                        if success and user is not None:
                            session_id = str(uuid.uuid4())
                            st.session_state["authenticated"] = True
                            st.session_state["user_email"] = user["email"]
                            st.session_state["user_name"] = user.get("full_name") or derive_name_from_email(user["email"])
                            st.session_state["user_role"] = user.get("role", "user")
                            st.session_state["_auth_session_id"] = session_id
                            st.session_state["_auth_last_status_check"] = time.time()
                            st.session_state["_login_failed_count"] = 0
                            st.session_state["_login_lockout_until"] = 0.0

                            touch_last_login(user["email"])
                            record_login_event(
                                user_email=user["email"],
                                user_name=st.session_state["user_name"],
                                event_type="login_success",
                                session_id=session_id,
                                details=f"Role: {st.session_state['user_role']}",
                            )
                            st.rerun()
                        else:
                            st.session_state["_login_failed_count"] += 1
                            if st.session_state["_login_failed_count"] >= MAX_FAILED_ATTEMPTS:
                                st.session_state["_login_lockout_until"] = time.time() + LOCKOUT_SECONDS
                                st.session_state["_login_failed_count"] = 0
                            st.error(msg)

            with tab_register:
                st.caption(
                    f"Only `@svkm.ac.in` email IDs are permitted. "
                    f"Admin (`{get_admin_email()}`) approves access **once**; after approval, "
                    "you can sign in anytime using your email ID and password."
                )
                with st.form("svkm_register_form", clear_on_submit=True):
                    reg_email = st.text_input(
                        "SVKM Email ID",
                        placeholder="your.name@svkm.ac.in",
                        key="_reg_email_input",
                    )
                    reg_pw = st.text_input(
                        "Create Password",
                        type="password",
                        placeholder="Minimum 8 characters",
                        key="_reg_pw_input",
                    )
                    reg_pw_confirm = st.text_input(
                        "Confirm Password",
                        type="password",
                        placeholder="Re-enter password",
                        key="_reg_pw_confirm_input",
                    )
                    st.markdown("<div style='margin-top: 8px;'></div>", unsafe_allow_html=True)
                    submit_reg = st.form_submit_button("📨 Request Access", use_container_width=True)

                    if submit_reg:
                        if reg_pw != reg_pw_confirm:
                            st.error("Passwords do not match.")
                        else:
                            ok, msg = create_user_request(reg_email, reg_pw)
                            if ok:
                                st.success(msg)
                            else:
                                st.error(msg)

        st.caption(
            "<div style='text-align: center; color: #94a3b8; font-size: 0.8rem; margin-top: 1.25rem;'>"
            "🔒 Protected System • @svkm.ac.in Approved Access Only"
            "</div>",
            unsafe_allow_html=True,
        )


def render_logout_button() -> None:
    """Renders signed-in user identity badge and Log Out button in the sidebar."""
    if not st.session_state.get("authenticated", False):
        return

    user_email = st.session_state.get("user_email", "")
    user_role = st.session_state.get("user_role", "user")
    role_badge = "🛡️ Admin" if user_role == "admin" else "✅ Approved User"

    st.sidebar.markdown("---")
    st.sidebar.markdown(
        f"""
        <div style="padding: 6px 8px; border-radius: 8px; background: #f8fafc; border: 1px solid #e2e8f0; margin-bottom: 6px;">
            <div style="font-size: 0.72rem; font-weight: 700; color: #1d4ed8;">{role_badge}</div>
            <div style="font-size: 0.78rem; font-weight: 600; color: #0f172a; word-break: break-all;">{user_email}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if st.sidebar.button("🚪 Log Out", use_container_width=True, key="sidebar_logout_btn"):
        logout()


def require_auth() -> None:
    """
    Main authentication gatekeeper.
    Initializes storage & admin bootstrap, validates session, or renders login screen.
    """
    init_db()

    if "authenticated" not in st.session_state:
        st.session_state["authenticated"] = False

    if st.session_state["authenticated"]:
        now_ts = time.time()
        last_check = float(st.session_state.get("_auth_last_status_check", 0.0))
        if now_ts - last_check >= STATUS_RECHECK_INTERVAL_SEC:
            email = st.session_state.get("user_email", "")
            user = get_user(email) if email else None
            st.session_state["_auth_last_status_check"] = now_ts
            if not user or user.get("status") != "approved":
                _clear_auth_session()
                st.session_state["_auth_revoked_notice"] = (
                    f"Your session ended because access is no longer active. Contact {get_admin_email()}."
                )
                st.rerun()
            else:
                st.session_state["user_role"] = user.get("role", "user")

    if not st.session_state["authenticated"]:
        render_login_page()
        st.stop()
