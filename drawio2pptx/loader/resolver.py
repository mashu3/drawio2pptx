"""
Decides how each draw.io shape is drawn in PowerPoint.

Order: a matching PowerPoint shape, the draw.io stencil, and finally a rectangle.
Loader and writer contain no icon-library specific decisions.
"""
from dataclasses import dataclass, field
from typing import List, Mapping, Optional

from ..config import ConversionConfig, default_config
from ..data.shapes import PARALLELOGRAM_SKEW, RECTANGULAR_SHAPES, find_preset, style_number
from ..logger import ConversionLogger
from ..model.intermediate import VectorPart
from ..stencil.basic import basic_shape, has_symbol
from ..stencil.bpmn import has_bpmn_symbol
from ..stencil.drawing import AWS_COMPOSITES, draw_stencil
from ..stencil.library import StencilLibrary
from .labels import cylinder_lid


@dataclass
class ResolvedShape:
    """How to draw a shape: as its parts or, if there are none, as a PowerPoint shape."""
    preset: str = "rect"
    adjustments: List[float] = field(default_factory=list)
    parts: List[VectorPart] = field(default_factory=list)


def _get_adjustments(preset: str, shape_type: str, style: Mapping[str, str], w: float, h: float) -> List[float]:
    """Adjustments that give a PowerPoint shape the proportions it has in draw.io."""
    if preset == "parallelogram":
        return [PARALLELOGRAM_SKEW]
    if preset == "cube":
        return [0.51666]  # The top face is closer to a square
    if shape_type == "cylinder3":
        return [2 * cylinder_lid(style, h) / min(w, h)]
    if shape_type == "step":
        size = style_number(style, "size", 0.0)
        return [max(0.02, min(0.6, size / w * 1.5))] if "size" in style else []
    return []


class ShapeResolver:
    """Finds the look of shapes."""

    def __init__(
        self,
        config: Optional[ConversionConfig] = None,
        logger: Optional[ConversionLogger] = None,
        library: Optional[StencilLibrary] = None,
    ):
        self.logger = logger
        self.library = library or StencilLibrary(config or default_config)
        self._warned = set()

    def resolve(
        self, shape_id: Optional[str], shape_type: str, style: Mapping[str, str], w: float, h: float
    ) -> ResolvedShape:
        preset = find_preset(shape_type)
        if preset is not None:
            return ResolvedShape(preset, _get_adjustments(preset, shape_type, style, w, h))
        parts = self._draw(shape_id, shape_type, style, w, h)
        if not parts and shape_type not in RECTANGULAR_SHAPES:
            self._warn(shape_id, shape_type, f"Unsupported shape '{shape_type}' was drawn as a rectangle")
        return ResolvedShape(parts=parts)

    def _warn(self, shape_id: Optional[str], name: str, message: str) -> None:
        """Warn about a shape once per name, because diagrams often repeat the same icon."""
        if self.logger and name not in self._warned:
            self._warned.add(name)
            self.logger.warn_unsupported_shape(shape_id, name, message)

    def _draw(
        self, shape_id: Optional[str], name: str, style: Mapping[str, str], w: float, h: float
    ) -> List[VectorPart]:
        compose = AWS_COMPOSITES.get(name)
        if compose:
            for key in ("resIcon", "prIcon", "grIcon"):
                icon = style.get(key)
                if icon and self.library.find(icon) is None:
                    self._warn(shape_id, icon, f"Unknown icon '{icon}' was left out")
            return compose(self.library.find, style, w, h)
        participant = style.get("participant")
        if name == "umllifeline" and participant and not has_symbol(participant):
            self._warn(shape_id, participant, f"The '{participant}' of a lifeline was drawn as a box")
        symbol = style.get("symbol", "general")
        if name == "mxgraph.bpmn.shape" and not has_bpmn_symbol(symbol):
            self._warn(shape_id, symbol, f"Unknown BPMN symbol '{symbol}' was left out")
        stencil = basic_shape(name, style, w, h)
        if stencil is None:
            stencil = self.library.find(name)
        if stencil is None:
            return []
        if stencil.find(".//text") is not None:
            self._warn(shape_id, name, f"Text inside the shape '{name}' was left out")
        return draw_stencil(stencil, style, 0, 0, w, h)
