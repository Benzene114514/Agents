"""Modular BUCT report PPT building components."""

from .layouts import LAYOUT_REGISTRY, render_slide
from .theme import COLORS, LAYOUT_IDX, ZONES

__all__ = ["COLORS", "LAYOUT_IDX", "ZONES", "LAYOUT_REGISTRY", "render_slide"]
