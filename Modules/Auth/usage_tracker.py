"""
==================================================
ACTUAL TOOL USAGE TRACKER - SVKM EXAM SUITE
==================================================
Non-invasively distinguishes actual tool usage (file uploads, action/form
buttons, downloads, input/filter changes) from simple navigation clicks,
without modifying any existing tool module under Modules/.
"""

from __future__ import annotations

import time
from typing import Any, Callable, Dict

import streamlit as st

from Modules.Auth.db import record_tool_entry, touch_tool_activity

_IGNORED_NAV_BUTTON_LABELS = {"home", "back", "back to dashboard"}
_PING_THROTTLE_SECONDS = 60.0


def _snapshot_value(val: Any) -> str:
    """Produces a deterministic comparison string for widget values (including DataFrames)."""
    try:
        if hasattr(val, "to_json") and hasattr(val, "shape"):
            return f"df:{val.shape}:{val.to_json()}"
        return repr(val)
    except Exception:
        return str(id(val))


def reset_tool_tracking() -> None:
    """Clears active tool tracking state (used when navigating to non-tool pages)."""
    st.session_state["_platform_active_tool"] = None
    st.session_state["_platform_tool_initialized"] = False
    st.session_state["_platform_tool_baseline"] = {}
    st.session_state["_platform_tool_log_id"] = None
    st.session_state["_platform_tool_actions"] = []
    st.session_state["_platform_tool_last_ping"] = 0.0


def _record_real_action(tool_name: str, user: Dict[str, str], action_type: str) -> None:
    """Records or updates a tool_usage_logs entry when genuine interaction occurs."""
    actions: list = list(st.session_state.get("_platform_tool_actions", []))
    is_new_action_type = action_type not in actions
    if is_new_action_type:
        actions.append(action_type)
        st.session_state["_platform_tool_actions"] = actions
    actions_str = ", ".join(actions)

    now_ts = time.time()
    log_id = st.session_state.get("_platform_tool_log_id")
    if not log_id:
        try:
            new_id = record_tool_entry(
                session_id=user.get("session_id", ""),
                user_email=user.get("email", ""),
                tool_name=tool_name,
                user_name=user.get("name", ""),
                actions=actions_str,
            )
            st.session_state["_platform_tool_log_id"] = new_id
            st.session_state["_platform_tool_last_ping"] = now_ts
        except Exception:
            pass
    else:
        last_ping = float(st.session_state.get("_platform_tool_last_ping", 0.0))
        if is_new_action_type or (now_ts - last_ping >= _PING_THROTTLE_SECONDS):
            try:
                touch_tool_activity(log_id, actions=actions_str)
                st.session_state["_platform_tool_last_ping"] = now_ts
            except Exception:
                pass


def execute_tool_with_usage_tracking(
    tool_name: str, tool_fn: Callable[[], Any], user: Dict[str, str]
) -> Any:
    """
    Executes `tool_fn()` while monitoring st.* widget interactions.
    Run 1 (navigation/click onto the tool) establishes a widget baseline and
    logs nothing. Run 2+ logs actual usage when the user uploads files, clicks
    tool action/download buttons, submits forms, or changes tool inputs.
    """
    if st.session_state.get("_platform_active_tool") != tool_name:
        reset_tool_tracking()
        st.session_state["_platform_active_tool"] = tool_name

    is_initialized = bool(st.session_state.get("_platform_tool_initialized", False))
    baseline: Dict[str, str] = st.session_state.setdefault("_platform_tool_baseline", {})
    call_counter = {"n": 0}

    originals = {
        "file_uploader": st.file_uploader,
        "button": st.button,
        "download_button": st.download_button,
        "form_submit_button": st.form_submit_button,
        "selectbox": st.selectbox,
        "multiselect": st.multiselect,
        "radio": st.radio,
        "checkbox": st.checkbox,
        "text_input": st.text_input,
        "text_area": st.text_area,
        "number_input": st.number_input,
        "date_input": st.date_input,
        "slider": st.slider,
        "data_editor": st.data_editor,
    }

    def _next_id(kind: str, kwargs: Dict[str, Any]) -> str:
        call_counter["n"] += 1
        w_key = kwargs.get("key")
        return f"{kind}:{w_key}" if w_key is not None else f"{kind}:#{call_counter['n']}"

    def _wrapped_file_uploader(*args, **kwargs):
        val = originals["file_uploader"](*args, **kwargs)
        if is_initialized and val:
            _record_real_action(tool_name, user, "file_upload")
        return val

    def _wrapped_button(*args, **kwargs):
        clicked = originals["button"](*args, **kwargs)
        if is_initialized and clicked:
            label = str(args[0] if args else kwargs.get("label", "")).strip().lower()
            if label not in _IGNORED_NAV_BUTTON_LABELS:
                _record_real_action(tool_name, user, "button_action")
        return clicked

    def _wrapped_download_button(*args, **kwargs):
        clicked = originals["download_button"](*args, **kwargs)
        if is_initialized and clicked:
            _record_real_action(tool_name, user, "download")
        return clicked

    def _wrapped_form_submit_button(*args, **kwargs):
        clicked = originals["form_submit_button"](*args, **kwargs)
        if is_initialized and clicked:
            _record_real_action(tool_name, user, "form_submit")
        return clicked

    def _make_input_wrapper(kind: str, orig_fn: Callable):
        def _wrapped(*args, **kwargs):
            val = orig_fn(*args, **kwargs)
            wid = _next_id(kind, kwargs)
            snap = _snapshot_value(val)
            if not is_initialized:
                baseline[wid] = snap
            else:
                if wid not in baseline:
                    baseline[wid] = snap
                elif baseline[wid] != snap:
                    baseline[wid] = snap
                    _record_real_action(tool_name, user, "filter_or_input")
            return val

        return _wrapped

    st.file_uploader = _wrapped_file_uploader
    st.button = _wrapped_button
    st.download_button = _wrapped_download_button
    st.form_submit_button = _wrapped_form_submit_button
    for _k in (
        "selectbox",
        "multiselect",
        "radio",
        "checkbox",
        "text_input",
        "text_area",
        "number_input",
        "date_input",
        "slider",
        "data_editor",
    ):
        setattr(st, _k, _make_input_wrapper(_k, originals[_k]))

    try:
        return tool_fn()
    finally:
        for _attr, _orig in originals.items():
            setattr(st, _attr, _orig)
        st.session_state["_platform_tool_initialized"] = True
