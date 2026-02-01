"""Reusable UI helpers for the Streamlit manager app."""
from __future__ import annotations

from typing import Dict, Iterable, List, Optional

import pandas as pd
import streamlit as st


def data_table_editor(
    df: pd.DataFrame,
    *,
    key: str,
    height: int = 360,
    caption: str | None = None,
) -> pd.DataFrame:
    """Render a Streamlit data editor and return the edited frame."""
    if caption:
        st.caption(caption)
    return st.data_editor(
        df,
        num_rows="dynamic",
        use_container_width=True,
        key=key,
        height=height,
    )


FieldConfig = Dict[str, object]


def record_form(
    fields: Iterable[FieldConfig],
    *,
    defaults: Optional[Dict[str, object]] = None,
    form_key: str = "record_form",
    submit_label: str = "Speichern",
) -> Optional[Dict[str, str]]:
    """Render a generic form based on field definitions."""
    defaults = defaults or {}
    collected: Dict[str, str] = {}

    with st.form(form_key):
        for field in fields:
            key = field["key"]
            label = field.get("label", key)
            ctrl_type = field.get("type", "text")
            help_text = field.get("help")
            placeholder = field.get("placeholder", "")
            raw_default = defaults.get(key, field.get("default", ""))

            if ctrl_type == "text_area":
                collected[key] = st.text_area(
                    label,
                    value=str(raw_default or ""),
                    help=help_text,
                    placeholder=str(placeholder or ""),
                )
            elif ctrl_type == "select":
                options: List[str] = [str(opt) for opt in field.get("options", [])]
                default_str = str(raw_default or (options[0] if options else ""))
                if not options:
                    collected[key] = st.text_input(
                        label,
                        value=default_str,
                        help=help_text,
                        placeholder=str(placeholder or ""),
                    )
                else:
                    if default_str not in options:
                        options.append(default_str)
                    index = options.index(default_str)
                    selection = st.selectbox(
                        label,
                        options=options,
                        index=index,
                        help=help_text,
                    )
                    collected[key] = selection
            elif ctrl_type == "checkbox":
                truthy = {"true", "1", "yes", "ja", "wahr", "aktiv"}
                bool_value = str(raw_default).strip().lower() in truthy
                collected[key] = "Ja" if st.checkbox(label, value=bool_value, help=help_text) else "Nein"
            else:
                collected[key] = st.text_input(
                    label,
                    value=str(raw_default or ""),
                    help=help_text,
                    placeholder=str(placeholder or ""),
                )

        submitted = st.form_submit_button(submit_label)

    return collected if submitted else None


def render_status_badge(label: str, value: str) -> None:
    """Show a status badge-like metric."""
    st.metric(label=label, value=value)
