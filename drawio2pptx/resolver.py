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
from .stencil.drawing import AWS_COMPOSITES, draw_stencil, style_number
from .stencil.library import StencilLibrary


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

    def resolve(self, shape: ShapeElement) -> ResolvedShape:
        if shape.image:
            return ResolvedShape(image=shape.image)
        preset = find_pptx_shape(shape.shape_type)
        if preset is not None:
            return ResolvedShape(preset=preset)
        parts = self._draw(shape)
        opacity, fill_opacity, stroke_opacity = (
            style_number(shape.style_values, key, 100) / 100
            for key in ("opacity", "fillOpacity", "strokeOpacity")
        )
        for part in parts:
            part.fill_alpha *= opacity * fill_opacity
            part.stroke_alpha *= opacity * stroke_opacity
        if parts:
            return ResolvedShape(parts=parts)
        return ResolvedShape()

    def _draw(self, shape: ShapeElement) -> List[VectorPart]:
        name = (shape.shape_type or "").lower()
        compose = AWS_COMPOSITES.get(name)
        if compose:
            return compose(self.library.find, shape.style_values, shape.w, shape.h)
        stencil = self.library.find(name)
        if stencil is None:
            return []
        return draw_stencil(stencil, shape.style_values, 0, 0, shape.w, shape.h)
