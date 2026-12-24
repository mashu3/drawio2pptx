"""
draw.io stencil support: loading stencil libraries and converting them to vector parts.
"""
from .drawing import draw_stencil
from .library import StencilLibrary

__all__ = ["StencilLibrary", "draw_stencil"]
