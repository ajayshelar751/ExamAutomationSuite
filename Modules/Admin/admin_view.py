"""
==================================================
ADMIN VIEW - SVKM EXAM AUTOMATION SUITE
==================================================
Exclusive administration & audit dashboard for the project Admin
(ajay.shelar@svkm.ac.in):
  1. One-time User Approvals & Access Control
  2. Login & Session Audit Logs (IST Date & Time)
  3. Tool Usage Analytics & Per-User Activity Trail
  4. Per-Tool Issue Comments Triage & Resolution
"""

from __future__ import annotations

from datetime import datetime, timedelta
from typing import Dict, List

import pandas as pd
import plotly.express as px
import streamlit as st

from Modules.Auth.auth import get_current_user, is_admin
from Modules.Auth.db import (
    IST_TZ,
    delete_all_login_logs,
    delete_all_tool_usage_logs,
    format_ist,
    format_ist_full,
    get_admin_email,
    get_backend_name,
    get_login_log_retention_days,
    is_cloud_persistent,
    list_login_logs,
    list_tool_comments,
    list_tool_usage_logs,
    list_users,
    preapprove_user,
    purge_old_login_logs,
    set_login_log_retention_days,
    update_tool_comment_status,
    update_user_password,
    update_user_status,
)


def _iso_to_ist_date(iso_utc: str):
    if not iso_utc:
        return None
    try:
        dt = datetime.fromisoformat(str(iso_utc).replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=IST_TZ)
        return dt.astimezone(IST_TZ).date()
    except Exception:
        return None


def _on_status_action(target_email: str, new_status: str, actor_email: str) -> None:
    """Callback executed before render so KPIs and sidebar pending count update without st.rerun()."""
    ok, msg = update_user_status(target_email, new_status, actor_email)
    st.session_state["_adm_flash_status"] = (ok, msg)


def _render_user_management_tab(admin_email: str, users: List[Dict]) -> None:
    flash = st.session_state.pop("_adm_flash_status", None)
    if flash:
        ok_f, msg_f = flash
        st.success(msg_f) if ok_f else st.error(msg_f)

    st.subheader("Pending Access Requests (One-Time Approval)")
    st.caption(
        "Approving a user is a **one-time action**. Once approved, they can sign in anytime "
        "using their `@svkm.ac.in` email ID and password unless revoked."
    )

    pending_users = [u for u in users if u.get("status") == "pending"]
    if not pending_users:
        st.info("No pending `@svkm.ac.in` access requests right now.")
    else:
        for idx, u in enumerate(pending_users):
            email = u.get("email", "")
            req_ist = format_ist_full(u.get("created_at"))
            with st.container(border=True):
                c1, c2, c3 = st.columns([3, 1, 1])
                with c1:
                    st.markdown(f"**{email}**")
                    st.caption(f"Requested on: {req_ist}")
                with c2:
                    st.button(
                        "✅ Approve",
                        key=f"_adm_approve_{idx}_{email}",
                        type="primary",
                        use_container_width=True,
                        on_click=_on_status_action,
                        args=(email, "approved", admin_email),
                    )
                with c3:
                    st.button(
                        "❌ Reject",
                        key=f"_adm_reject_{idx}_{email}",
                        use_container_width=True,
                        on_click=_on_status_action,
                        args=(email, "rejected", admin_email),
                    )

    st.markdown("---")
    col_list, col_add = st.columns([2, 1])

    with col_list:
        st.subheader("All Registered Users")
        status_filter = st.multiselect(
            "Filter by Status",
            options=["approved", "pending", "rejected", "revoked"],
            default=["approved", "pending", "rejected", "revoked"],
            key="_adm_user_status_filter",
        )
        filtered = [u for u in users if u.get("status") in status_filter]
        if filtered:
            df_users = pd.DataFrame(
                [
                    {
                        "Email": u.get("email", ""),
                        "Role": u.get("role", "user"),
                        "Status": u.get("status", "pending"),
                        "Requested (IST)": format_ist_full(u.get("created_at")),
                        "Approved By": u.get("approved_by") or "-",
                        "Approved On (IST)": format_ist_full(u.get("approved_at")),
                        "Last Login (IST)": format_ist_full(u.get("last_login_at")),
                    }
                    for u in filtered
                ]
            )
            st.dataframe(df_users, use_container_width=True, hide_index=True)

            non_admin_emails = [u["email"] for u in users if u.get("email") != get_admin_email()]
            if non_admin_emails:
                with st.expander("Manage Existing User Access / Reset Password", expanded=False):
                    target = st.selectbox("Select User", non_admin_emails, key="_adm_manage_target")
                    m1, m2 = st.columns(2)
                    with m1:
                        st.button(
                            "🚫 Revoke Access",
                            key="_adm_revoke_btn",
                            use_container_width=True,
                            on_click=_on_status_action,
                            args=(target, "revoked", admin_email),
                        )
                    with m2:
                        st.button(
                            "✅ Re-Approve Access",
                            key="_adm_reapprove_btn",
                            use_container_width=True,
                            on_click=_on_status_action,
                            args=(target, "approved", admin_email),
                        )

                    with st.form("_adm_reset_pw_form", clear_on_submit=True):
                        new_pw = st.text_input(
                            "Set Temporary Password (min 8 chars)",
                            type="password",
                            key="_adm_reset_pw_input",
                        )
                        if st.form_submit_button("Reset User Password", use_container_width=True):
                            ok, msg = update_user_password(target, new_pw)
                            st.success(msg) if ok else st.error(msg)
        else:
            st.info("No users match the selected status filter.")

    with col_add:
        st.subheader("Pre-Approve User")
        st.caption("Directly add an `@svkm.ac.in` user as approved.")
        with st.form("_adm_preapprove_form", clear_on_submit=True):
            new_email = st.text_input("SVKM Email ID", placeholder="colleague@svkm.ac.in")
            init_pw = st.text_input("Initial Password", type="password", placeholder="Minimum 8 chars")
            if st.form_submit_button("Add & Approve User", type="primary", use_container_width=True):
                ok, msg = preapprove_user(new_email, init_pw, admin_email)
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.error(msg)


def _on_save_retention() -> None:
    days_val = st.session_state.get("_adm_retention_days_input", 180)
    ok, msg = set_login_log_retention_days(int(days_val))
    st.session_state["_adm_flash_logs"] = (ok, msg)


def _on_purge_old_logs(retention_days: int) -> None:
    deleted = purge_old_login_logs(retention_days)
    st.session_state["_adm_flash_logs"] = (
        True,
        f"Deleted {deleted} login log(s) older than {retention_days} days.",
    )


def _on_delete_all_login_logs() -> None:
    deleted = delete_all_login_logs()
    st.session_state["_adm_confirm_del_all_logs"] = False
    st.session_state["_adm_flash_logs"] = (True, f"Deleted {deleted} login log(s) from storage.")


def _on_delete_all_usage_logs() -> None:
    deleted = delete_all_tool_usage_logs()
    st.session_state["_adm_confirm_del_all_usage"] = False
    st.session_state["_adm_flash_usage"] = (True, f"Cleared {deleted} tool usage record(s).")


def _render_login_logs_tab(login_logs: List[Dict]) -> None:
    retention_days = get_login_log_retention_days()
    st.subheader(f"Login & Session Audit Log (Last {retention_days} Days · IST)")

    flash = st.session_state.pop("_adm_flash_logs", None)
    if flash:
        ok_f, msg_f = flash
        st.success(msg_f) if ok_f else st.error(msg_f)

    with st.expander(f"⚙️ Log Retention & Firebase Storage Management (Current: {retention_days} days)", expanded=False):
        st.caption(
            "Only logs within the retention window are displayed and retained. "
            "Expired records are pruned automatically every 24h, or you can purge/delete manually below to save Firebase space."
        )
        r_col1, r_col2, r_col3 = st.columns([1.2, 1, 1.3])
        with r_col1:
            st.number_input(
                "Retain Login Logs (Days)",
                min_value=1,
                max_value=3650,
                value=retention_days,
                step=1,
                key="_adm_retention_days_input",
            )
        with r_col2:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            st.button(
                "💾 Save Retention Days",
                key="_adm_save_retention_btn",
                use_container_width=True,
                on_click=_on_save_retention,
            )
        with r_col3:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            st.button(
                f"🗑️ Purge Older Than {retention_days}d Now",
                key="_adm_purge_old_logs_btn",
                type="primary",
                use_container_width=True,
                on_click=_on_purge_old_logs,
                args=(retention_days,),
            )

        st.markdown("---")
        d_col1, d_col2 = st.columns([2, 1])
        with d_col1:
            confirm_all = st.checkbox(
                "Confirm permanent deletion of ALL login & session logs",
                key="_adm_confirm_del_all_logs",
            )
        with d_col2:
            st.button(
                "🗑️ Delete All Login Logs",
                key="_adm_del_all_logs_btn",
                disabled=not confirm_all,
                use_container_width=True,
                on_click=_on_delete_all_login_logs,
            )

    if not login_logs:
        st.info(f"No login activity recorded within the last {retention_days} days.")
        return

    today_ist = datetime.now(IST_TZ).date()
    default_window = min(30, retention_days)
    f1, f2, f3 = st.columns([2, 2, 2])
    all_emails = sorted({r.get("user_email", "") for r in login_logs if r.get("user_email")})
    all_events = sorted({r.get("event_type", "") for r in login_logs if r.get("event_type")})

    with f1:
        sel_emails = st.multiselect("Filter by Email", all_emails, key="_adm_log_emails")
    with f2:
        sel_events = st.multiselect(
            "Event Type",
            all_events,
            default=all_events,
            key="_adm_log_events",
        )
    with f3:
        date_range = st.date_input(
            "Date Range (IST)",
            value=(today_ist - timedelta(days=default_window), today_ist),
            key="_adm_log_dates",
        )

    start_d, end_d = (
        (date_range[0], date_range[1])
        if isinstance(date_range, (tuple, list)) and len(date_range) == 2
        else (today_ist - timedelta(days=default_window), today_ist)
    )

    rows = []
    for r in login_logs:
        email = r.get("user_email", "")
        evt = r.get("event_type", "")
        d_ist_obj = _iso_to_ist_date(r.get("logged_at", ""))
        if sel_emails and email not in sel_emails:
            continue
        if sel_events and evt not in sel_events:
            continue
        if d_ist_obj and (d_ist_obj < start_d or d_ist_obj > end_d):
            continue
        d_str, t_str = format_ist(r.get("logged_at"))
        rows.append(
            {
                "Date (IST)": d_str,
                "Time (IST)": t_str,
                "User Email": email,
                "Event": evt,
                "Details": r.get("details", ""),
                "Session ID": (r.get("session_id") or "")[:12],
            }
        )

    df = pd.DataFrame(rows)
    st.dataframe(df, use_container_width=True, hide_index=True)
    if not df.empty:
        st.download_button(
            "⬇️ Download Login Logs (CSV)",
            data=df.to_csv(index=False).encode("utf-8"),
            file_name=f"svkm_login_logs_{today_ist}.csv",
            mime="text/csv",
            key="_adm_dl_login_csv",
        )


def _render_tool_usage_tab(usage_logs: List[Dict]) -> None:
    st.subheader("Tool Usage Analytics & Audit Trail (IST)")
    st.caption(
        "Tracks **actual tool usage** (file uploads, processing/sync actions, downloads, and input/filter changes). "
        "Simple navigation clicks onto a tool are not counted."
    )

    flash_u = st.session_state.pop("_adm_flash_usage", None)
    if flash_u:
        ok_u, msg_u = flash_u
        st.success(msg_u) if ok_u else st.error(msg_u)

    if not usage_logs:
        st.info("No actual tool usage recorded yet.")
        return

    today_ist = datetime.now(IST_TZ).date()
    all_emails = sorted({r.get("user_email", "") for r in usage_logs if r.get("user_email")})
    all_tools = sorted({r.get("tool_name", "") for r in usage_logs if r.get("tool_name")})

    f1, f2, f3 = st.columns([2, 2, 2])
    with f1:
        sel_emails = st.multiselect("Filter by User Email", all_emails, key="_adm_use_emails")
    with f2:
        sel_tools = st.multiselect("Filter by Tool", all_tools, key="_adm_use_tools")
    with f3:
        date_range = st.date_input(
            "Date Range (IST)",
            value=(today_ist - timedelta(days=30), today_ist),
            key="_adm_use_dates",
        )

    start_d, end_d = (
        (date_range[0], date_range[1])
        if isinstance(date_range, (tuple, list)) and len(date_range) == 2
        else (today_ist - timedelta(days=30), today_ist)
    )

    filtered = []
    for r in usage_logs:
        email = r.get("user_email", "")
        tool = r.get("tool_name", "")
        d_ist_obj = _iso_to_ist_date(r.get("entered_at", ""))
        if sel_emails and email not in sel_emails:
            continue
        if sel_tools and tool not in sel_tools:
            continue
        if d_ist_obj and (d_ist_obj < start_d or d_ist_obj > end_d):
            continue
        filtered.append(r)

    if not filtered:
        st.info("No tool usage records match the selected filters.")
        return

    df_raw = pd.DataFrame(filtered)
    c_chart, c_user = st.columns([1, 1])
    with c_chart:
        tool_counts = df_raw["tool_name"].value_counts().reset_index()
        tool_counts.columns = ["Tool", "Opens"]
        fig = px.bar(
            tool_counts,
            x="Opens",
            y="Tool",
            orientation="h",
            title="Tool Usage Count",
            color_discrete_sequence=["#2563EB"],
        )
        fig.update_layout(height=320, margin=dict(l=10, r=10, t=40, b=10), yaxis=dict(autorange="reversed"))
        st.plotly_chart(fig, use_container_width=True)

    with c_user:
        st.markdown("**Per-User Tool Summary**")
        user_summary = (
            df_raw.groupby("user_email")
            .agg(
                Total_Opens=("tool_name", "count"),
                Unique_Tools=("tool_name", "nunique"),
                Tools_Used=("tool_name", lambda s: ", ".join(sorted(set(s)))),
                Last_Active=("last_active_at", "max"),
            )
            .reset_index()
        )
        user_summary["Last Active (IST)"] = user_summary["Last_Active"].apply(format_ist_full)
        user_summary = user_summary.rename(
            columns={
                "user_email": "User Email",
                "Total_Opens": "Opens",
                "Unique_Tools": "Tools",
                "Tools_Used": "Tools Used",
            }
        )[["User Email", "Opens", "Tools", "Tools Used", "Last Active (IST)"]]
        st.dataframe(user_summary, use_container_width=True, hide_index=True)

    st.markdown("**Detailed Tool Access Log**")
    detail_rows = []
    for r in filtered:
        d_str, t_str = format_ist(r.get("entered_at"))
        detail_rows.append(
            {
                "Date (IST)": d_str,
                "Started Time (IST)": t_str,
                "Last Active (IST)": format_ist_full(r.get("last_active_at")),
                "User Email": r.get("user_email", ""),
                "Tool Name": r.get("tool_name", ""),
                "Actions": r.get("actions") or "-",
                "Session ID": (r.get("session_id") or "")[:12],
            }
        )
    df_detail = pd.DataFrame(detail_rows)
    st.dataframe(df_detail, use_container_width=True, hide_index=True)
    st.download_button(
        "⬇️ Download Tool Usage Logs (CSV)",
        data=df_detail.to_csv(index=False).encode("utf-8"),
        file_name=f"svkm_tool_usage_{today_ist}.csv",
        mime="text/csv",
        key="_adm_dl_usage_csv",
    )

    with st.expander("🗑️ Clear Tool Usage Logs", expanded=False):
        st.caption("Use this to clear historical tool usage records (e.g., earlier click-based test logs) to free Firebase space.")
        u_col1, u_col2 = st.columns([2, 1])
        with u_col1:
            confirm_u = st.checkbox(
                "Confirm permanent deletion of ALL tool usage logs",
                key="_adm_confirm_del_all_usage",
            )
        with u_col2:
            st.button(
                "🗑️ Delete All Usage Logs",
                key="_adm_del_all_usage_btn",
                disabled=not confirm_u,
                use_container_width=True,
                on_click=_on_delete_all_usage_logs,
            )


def _render_comments_tab(comments: List[Dict]) -> None:
    st.subheader("Tool Comments & Issue Triage")
    if not comments:
        st.info("No user comments or issue reports have been submitted yet.")
        return

    all_tools = sorted({c.get("tool_name", "") for c in comments if c.get("tool_name")})
    f1, f2 = st.columns(2)
    with f1:
        sel_tools = st.multiselect("Filter by Tool", all_tools, key="_adm_cmt_tools")
    with f2:
        sel_status = st.multiselect(
            "Filter by Status",
            options=["open", "in_progress", "resolved"],
            default=["open", "in_progress", "resolved"],
            key="_adm_cmt_status",
        )

    filtered = [
        c
        for c in comments
        if (not sel_tools or c.get("tool_name") in sel_tools)
        and c.get("status", "open") in sel_status
    ]

    if not filtered:
        st.info("No comments match the selected filters.")
        return

    df_export = pd.DataFrame(
        [
            {
                "Date & Time (IST)": format_ist_full(c.get("created_at")),
                "Tool": c.get("tool_name", ""),
                "User Email": c.get("user_email", ""),
                "Category": c.get("comment_type", ""),
                "Status": c.get("status", "open"),
                "Comment": c.get("comment_text", ""),
                "Admin Note": c.get("admin_note", ""),
            }
            for c in filtered
        ]
    )
    st.download_button(
        "⬇️ Download Comments Report (CSV)",
        data=df_export.to_csv(index=False).encode("utf-8"),
        file_name=f"svkm_tool_comments_{datetime.now(IST_TZ).date()}.csv",
        mime="text/csv",
        key="_adm_dl_cmt_csv",
    )

    status_opts = ["open", "in_progress", "resolved"]
    for idx, c in enumerate(filtered):
        cid = c.get("id", str(idx))
        cur_status = c.get("status", "open")
        header = (
            f"[{cur_status.upper()}] {c.get('tool_name', '')} — "
            f"{c.get('user_email', '')} ({format_ist_full(c.get('created_at'))})"
        )
        with st.expander(header, expanded=(cur_status == "open")):
            st.markdown(f"**Category:** {c.get('comment_type', 'Issue / Bug')}")
            st.write(c.get("comment_text", ""))
            with st.form(key=f"_adm_cmt_form_{cid}_{idx}"):
                col_s, col_n = st.columns([1, 2])
                with col_s:
                    new_status = st.selectbox(
                        "Status",
                        status_opts,
                        index=status_opts.index(cur_status) if cur_status in status_opts else 0,
                        key=f"_adm_cmt_st_{cid}_{idx}",
                    )
                with col_n:
                    admin_note = st.text_input(
                        "Admin Note (visible to users in this tool)",
                        value=c.get("admin_note", ""),
                        key=f"_adm_cmt_note_{cid}_{idx}",
                    )
                if st.form_submit_button("Save Update", type="primary"):
                    ok, msg = update_tool_comment_status(cid, new_status, admin_note)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)


def show() -> None:
    """Renders the Admin View portal."""
    if not is_admin():
        st.error("⛔ Access Denied: Administrator privileges are required to view this page.")
        st.stop()

    current = get_current_user()
    admin_email = current["email"]

    st.title("🛡️ Admin Control & Audit Portal")
    st.caption(f"Signed in as Primary Admin: **{admin_email}**")

    if is_cloud_persistent():
        st.success(f"☁️ Storage Backend: **{get_backend_name()}** (Persistent across Streamlit Cloud reboots)")
    else:
        st.warning(
            f"⚠️ Storage Backend: **{get_backend_name()}**. "
            "On Streamlit Community Cloud, local files reset on reboot—configure `[firebase]` in App Secrets for cloud persistence."
        )

    users = list_users()
    login_logs = list_login_logs(limit=500)
    usage_logs = list_tool_usage_logs(limit=500)
    comments = list_tool_comments(limit=500)

    today_ist = datetime.now(IST_TZ).date()
    pending_count = sum(1 for u in users if u.get("status") == "pending")
    approved_count = sum(1 for u in users if u.get("status") == "approved")
    logins_today = sum(
        1
        for l in login_logs
        if l.get("event_type") == "login_success" and _iso_to_ist_date(l.get("logged_at", "")) == today_ist
    )
    open_issues = sum(1 for c in comments if c.get("status", "open") != "resolved")

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Pending Approvals", pending_count)
    k2.metric("Approved Users", approved_count)
    k3.metric("Logins Today (IST)", logins_today)
    k4.metric("Open Tool Comments", open_issues)

    tab1, tab2, tab3, tab4 = st.tabs(
        [
            f"👥 User Approvals ({pending_count} Pending)",
            "🔐 Login & Session Logs",
            "📊 Tool Usage Analytics",
            f"💬 Tool Issue Comments ({open_issues} Open)",
        ]
    )

    with tab1:
        _render_user_management_tab(admin_email, users)
    with tab2:
        _render_login_logs_tab(login_logs)
    with tab3:
        _render_tool_usage_tab(usage_logs)
    with tab4:
        _render_comments_tab(comments)
