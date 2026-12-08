"""
==================================================
PER-TOOL COMMENTS BAR - SVKM EXAM SUITE
==================================================
Renders a collapsible feedback & issue-reporting panel for any tool
without altering the internal code of existing tool modules.
"""

from __future__ import annotations

import html
import re

import streamlit as st

from Modules.Auth.db import (
    add_tool_comment,
    format_ist_full,
    get_tool_comment_counts,
    list_tool_comments,
)

COMMENT_CATEGORIES = [
    "Issue / Bug",
    "Data Mismatch",
    "UI / Export Issue",
    "Suggestion",
    "General",
]

_STATUS_BADGE = {
    "open": ("#FEF2F2", "#B91C1C", "#FECACA", "Open"),
    "in_progress": ("#FFFBEB", "#B45309", "#FDE68A", "In Progress"),
    "resolved": ("#ECFDF5", "#047857", "#A7F3D0", "Resolved"),
}


def _slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", (name or "").lower()).strip("_")


def render_tool_comments_bar(tool_name: str, user_email: str, user_name: str = "") -> None:
    """
    Renders a compact collapsible comments & issue-reporting bar for `tool_name`.
    Placed centrally in app.py before invoking the tool module so it works
    even if a tool invokes st.stop() on validation errors.
    """
    if not tool_name or not user_email:
        return

    slug = _slugify(tool_name)
    open_count, total_count = get_tool_comment_counts(tool_name)
    expander_label = f"💬 Tool Comments & Issue Reports ({open_count} Open · {total_count} Total)"

    with st.expander(expander_label, expanded=False):
        with st.form(key=f"_platform_comment_form_{slug}", clear_on_submit=True):
            col_cat, col_btn = st.columns([2, 1])
            with col_cat:
                category = st.selectbox(
                    "Category",
                    COMMENT_CATEGORIES,
                    key=f"_platform_comment_cat_{slug}",
                )
            with col_btn:
                st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                submitted = st.form_submit_button(
                    "Post Comment",
                    type="primary",
                    use_container_width=True,
                )

            comment_text = st.text_area(
                f"Add comment or report an issue for {tool_name}",
                placeholder="Describe any issue observed, input file details, or suggestion...",
                height=85,
                key=f"_platform_comment_txt_{slug}",
            )

            if submitted:
                ok, msg = add_tool_comment(
                    tool_name=tool_name,
                    user_email=user_email,
                    comment_text=comment_text,
                    comment_type=category,
                    user_name=user_name,
                )
                if ok:
                    st.session_state[f"_platform_comment_flash_{slug}"] = msg
                    st.rerun()
                else:
                    st.error(msg)

        flash = st.session_state.pop(f"_platform_comment_flash_{slug}", None)
        if flash:
            st.success(flash)

        comments = list_tool_comments(tool_name=tool_name, limit=50)
        if not comments:
            st.caption(f"No comments yet for **{tool_name}**. Use the form above if you spot an issue.")
            return

        st.markdown("**Recent Comments for This Tool**")
        for c in comments:
            status_key = c.get("status", "open")
            bg, fg, border, label = _STATUS_BADGE.get(status_key, _STATUS_BADGE["open"])
            safe_author = html.escape(str(c.get("user_email", "")))
            safe_cat = html.escape(str(c.get("comment_type", "Issue / Bug")))
            safe_ts = html.escape(format_ist_full(c.get("created_at")))
            safe_body = html.escape(str(c.get("comment_text", ""))).replace("\n", "<br/>")
            admin_note = (c.get("admin_note") or "").strip()

            note_html = ""
            if admin_note:
                safe_note = html.escape(admin_note).replace("\n", "<br/>")
                note_html = (
                    "<div style='margin-top: 6px; padding: 6px 10px; border-radius: 6px; "
                    "background: #EFF6FF; border-left: 3px solid #2563EB; font-size: 0.84rem; color: #1E3A8A;'>"
                    f"<b>Admin Note:</b> {safe_note}</div>"
                )

            st.markdown(
                f"""
                <div style="padding: 10px 12px; border: 1px solid #E2E8F0; border-radius: 8px;
                            background: #FFFFFF; margin-bottom: 8px;">
                    <div style="display: flex; justify-content: space-between; align-items: center;
                                flex-wrap: wrap; gap: 6px; margin-bottom: 4px;">
                        <div style="font-size: 0.82rem; color: #334155;">
                            <b>{safe_author}</b> &nbsp;•&nbsp;
                            <span style="color: #64748B;">{safe_cat}</span> &nbsp;•&nbsp;
                            <span style="color: #64748B;">{safe_ts}</span>
                        </div>
                        <span style="background: {bg}; color: {fg}; border: 1px solid {border};
                                     padding: 1px 8px; border-radius: 9999px; font-size: 0.74rem; font-weight: 600;">
                            {label}
                        </span>
                    </div>
                    <div style="font-size: 0.88rem; color: #0F172A; line-height: 1.4;">{safe_body}</div>
                    {note_html}
                </div>
                """,
                unsafe_allow_html=True,
            )
