"""Small helpers shared by both tool tabs."""
import streamlit as st


def _version() -> tuple:
    parts = []
    for p in st.__version__.split(".")[:2]:
        digits = "".join(ch for ch in p if ch.isdigit())
        parts.append(int(digits or 0))
    return tuple(parts)


def wide() -> dict:
    """Full-width kwargs that work on old and new Streamlit (use_container_width was replaced by width='stretch')."""
    return {"width": "stretch"} if _version() >= (1, 49) else {"use_container_width": True}
