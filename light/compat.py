"""Streamlit version compatibility.

``use_container_width`` is deprecated in recent Streamlit releases in favour of
``width="stretch"``. requirements.txt allows older versions (>=1.36), so pick the
right keyword at import time and splat it: ``st.plotly_chart(fig, **STRETCH)``.
"""
import inspect

import streamlit as st


def _stretch_kwargs() -> dict:
    try:
        if "width" in inspect.signature(st.plotly_chart).parameters:
            return {"width": "stretch"}
    except (TypeError, ValueError):
        pass
    return {"use_container_width": True}


STRETCH = _stretch_kwargs()
