"""
Shape resolution: decides how each draw.io shape is drawn in PowerPoint.

Order: the image named in the file, a matching PowerPoint shape, the draw.io stencil,
and finally a rectangle. Loader and writer contain no icon-library specific decisions.
"""
from dataclasses import dataclass, field
from typing import List, Optional

from pptx.enum.shapes import MSO_SHAPE

from .config import ConversionConfig, default_config
from .logger import ConversionLogger
from .mapping.shape_map import find_pptx_shape
from .model.intermediate import ImageData, ShapeElement, VectorPart
from .stencil.basic import basic_shape, has_symbol
from .stencil.drawing import AWS_COMPOSITES, draw_stencil
from .stencil.library import StencilLibrary

# Shapes without a PowerPoint counterpart that do look like a rectangle.
_RECTANGULAR_TYPES = frozenset({"", "label", "text", "swimlane", "group", "image", "icon", "table", "tablerow"})


@dataclass
class ResolvedShape:
    """How to draw a shape. Exactly one of image, parts and preset describes its look."""
    preset: MSO_SHAPE = MSO_SHAPE.RECTANGLE
    image: Optional[ImageData] = None
    parts: List[VectorPart] = field(default_factory=list)


class ShapeResolver:
    """Resolves shapes from the intermediate model."""

    def __init__(
        self,
        config: Optional[ConversionConfig] = None,
        logger: Optional[ConversionLogger] = None,
        library: Optional[StencilLibrary] = None,
    ):
        self.logger = logger
        self.library = library or StencilLibrary(config or default_config)
        self._warned = set()

    def resolve(self, shape: ShapeElement) -> ResolvedShape:
        if shape.image and not shape.has_icon:
            return ResolvedShape(image=shape.image)
        preset = find_pptx_shape(shape.shape_type)
        if preset is not None:
            return ResolvedShape(preset=preset)
        parts = self._draw(shape)
        for part in parts:
            part.fill_alpha *= shape.style.fill_opacity
            part.stroke_alpha *= shape.style.stroke_opacity
        if parts:
            return ResolvedShape(parts=parts)
        if (shape.shape_type or "").lower() not in _RECTANGULAR_TYPES:
            self._warn(shape, shape.shape_type, f"Unsupported shape '{shape.shape_type}' was drawn as a rectangle")
        return ResolvedShape()

    def _warn(self, shape: ShapeElement, name: str, message: str) -> None:
        """Warn about a shape once per name, because diagrams often repeat the same icon."""
        if self.logger and name not in self._warned:
            self._warned.add(name)
            self.logger.warn_unsupported_shape(shape.id, name, message)

    def _draw(self, shape: ShapeElement) -> List[VectorPart]:
        name = (shape.shape_type or "").lower()
        compose = AWS_COMPOSITES.get(name)
        if compose:
            for key in ("resIcon", "prIcon", "grIcon"):
                icon = shape.style_values.get(key)
                if icon and self.library.find(icon) is None:
                    self._warn(shape, icon, f"Unknown icon '{icon}' was left out")
            return compose(self.library.find, shape.style_values, shape.w, shape.h)
        participant = shape.style_values.get("participant")
        if name == "umllifeline" and participant and not has_symbol(participant):
            self._warn(shape, participant, f"The '{participant}' of a lifeline was drawn as a box")
        stencil = basic_shape(name, shape.style_values, shape.w, shape.h)
        if stencil is None:
            stencil = self.library.find(name)
        if stencil is None:
            return []
        if stencil.find(".//text") is not None:
            self._warn(shape, name, f"Text inside the shape '{name}' was left out")
        return draw_stencil(stencil, shape.style_values, 0, 0, shape.w, shape.h)
