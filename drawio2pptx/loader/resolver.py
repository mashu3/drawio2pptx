"""
Decides how each draw.io shape is drawn in PowerPoint.

Order: a matching PowerPoint shape, the draw.io stencil, and finally a rectangle.
Loader and writer contain no icon-library specific decisions.
"""
from dataclasses import dataclass, field
from typing import Dict, List, Mapping, Optional, Tuple

from lxml import etree as ET

from ..config import ConversionConfig, default_config
from ..data.shapes import RECTANGULAR_SHAPES, find_preset, slant_size, style_number
from ..logger import ConversionLogger
from ..model.intermediate import Label, VectorPart
from ..stencil.basic import basic_shape, has_round_corners, is_drawn
from ..stencil.bpmn import BPMN_SHAPES, has_bpmn_symbol
from ..stencil.drawing import COMPOSITES, draw_with_texts, icon_name
from ..stencil.library import StencilLibrary, read_inline_stencil
from ..stencil.script import ScriptError
from .frames import turn_parts, turned_size
from .labels import cylinder_lid


# What the arrow of PowerPoint does not have
_ARROW_DETAILS = ("notch", "headCrossline", "tailCrossline")


@dataclass
class ResolvedShape:
    """How to draw a shape: as its parts or, if there are none, as a PowerPoint shape."""
    preset: str = "rect"
    adjustments: List[float] = field(default_factory=list)
    parts: List[VectorPart] = field(default_factory=list)
    texts: List[Label] = field(default_factory=list)  # Texts that are part of the drawing
    empty: bool = False  # Nothing is drawn, such as for a table cell without borders


def _get_adjustments(preset: str, shape_type: str, style: Mapping[str, str], w: float, h: float) -> List[float]:
    """Adjustments that give a PowerPoint shape the proportions it has in draw.io."""
    side = min(w, h)
    slant = slant_size(shape_type, style, w)
    if slant is not None:
        return [slant / side]
    if preset == "can":
        return [2 * cylinder_lid(shape_type, style, h) / side]
    if preset == "rightArrow":
        head = max(0.0, min(w, style_number(style, "dx", 20.0)))
        return [1 - max(0.0, min(1.0, style_number(style, "dy", 0.6))), head / side]
    if preset == "roundRect":
        return [0.06]
    if preset == "octagon":
        return [min(w / 2, h / 2, 2 * max(0.0, style_number(style, "dx", 15.0))) / side]
    if preset == "triangle":
        return [max(0.0, min(1.0, style_number(style, "dx", 0.5)))]
    return []


def _fits_preset(shape_type: str, style: Mapping[str, str]) -> bool:
    """Whether the PowerPoint shape can look like the one of draw.io with this style."""
    if not is_drawn(shape_type):
        return True
    if style.get("direction") in ("north", "south", "west") and shape_type != "rhombus":
        return False
    if shape_type == "rhombus" and style.get("double") == "1":
        return False
    if style.get("rounded") == "1" and has_round_corners(shape_type):
        return False
    if shape_type == "right_arrow" and any(style_number(style, key, 0.0) for key in _ARROW_DETAILS):
        return False
    return style.get("lid") != "0"


class ShapeResolver:
    """Finds the look of shapes."""

    def __init__(
        self,
        config: Optional[ConversionConfig] = None,
        logger: Optional[ConversionLogger] = None,
        library: Optional[StencilLibrary] = None,
    ):
        self.logger = logger
        self.library = library or StencilLibrary(config or default_config, logger)
        self._warned = set()

    def resolve(
        self, shape_id: Optional[str], shape_type: str, style: Mapping[str, str], w: float, h: float,
        label: str = "", parent_style: Optional[Mapping[str, str]] = None,
    ) -> ResolvedShape:
        if shape_type == "tablerow" and any(style.get(side) == "0" for side in ("top", "left", "bottom", "right")):
            shape_type = "partialrectangle"
        preset = find_preset(shape_type)
        if preset is not None and _fits_preset(shape_type, style):
            return ResolvedShape(preset, _get_adjustments(preset, shape_type, style, w, h))
        drawing = self._run_script(shape_id, shape_type, style, w, h, label, parent_style)
        if drawing is not None:
            return drawing
        parts, texts = self._draw(shape_id, shape_type, style, w, h)
        if not parts and shape_type.startswith("stencil("):
            shape_type = "stencil(…)"
        known = is_drawn(shape_type) or shape_type in RECTANGULAR_SHAPES
        if not parts and not known:
            self._warn(shape_id, shape_type, f"Unsupported shape '{shape_type}' was drawn as a rectangle")
        return ResolvedShape(parts=parts, texts=texts, empty=not parts and is_drawn(shape_type))

    def _warn(self, shape_id: Optional[str], name: str, message: str) -> None:
        """Warn about a shape once per name, because diagrams often repeat the same icon."""
        if self.logger and name not in self._warned:
            self._warned.add(name)
            self.logger.warn_unsupported_shape(shape_id, name, message)

    def _run_script(
        self, shape_id: Optional[str], name: str, style: Mapping[str, str], w: float, h: float, label: str,
        parent_style: Optional[Mapping[str, str]],
    ) -> Optional[ResolvedShape]:
        """Draw a shape with a script of draw.io. Returns None if there is none for it."""
        scripts = None if is_drawn(name) else self.library.find_scripts(name)
        if scripts is None:
            return None
        try:
            parts, texts = scripts.draw(name, style, w, h, self.library.find, label, parent_style)
        except ScriptError as e:
            self._warn(shape_id, name, f"The shape '{name}' could not be drawn: {e}")
            return None
        return ResolvedShape(parts=parts, texts=texts, empty=not parts)

    def _draw(
        self, shape_id: Optional[str], name: str, style: Mapping[str, str], w: float, h: float
    ) -> Tuple[List[VectorPart], List[Label]]:
        compose = COMPOSITES.get(name)
        if compose:
            icon = icon_name(name, style)
            if icon and self.library.find(icon) is None:
                self._warn(shape_id, icon, f"Unknown icon '{icon}' was left out")
            parts = compose(self.library.find, style, *turned_size(style, w, h))
            return turn_parts(parts, style, w, h), []
        participant = style.get("participant")
        if name == "umllifeline" and participant and not is_drawn(participant.lower()):
            self._warn(shape_id, participant, f"The '{participant}' of a lifeline was left out")
        symbol = style.get("symbol", "general")
        if name in BPMN_SHAPES and not has_bpmn_symbol(symbol):
            self._warn(shape_id, symbol, f"Unknown BPMN symbol '{symbol}' was left out")
        stencil = basic_shape(name, style, w, h)
        if name.startswith("stencil("):
            stencil = read_inline_stencil(style.get("shape", ""))
        elif stencil is None:
            stencil = self.library.find(name)
        if stencil is None:
            return [], []
        return draw_with_texts(stencil, style, 0, 0, w, h, icons=self._find_icons(shape_id, stencil))

    def _find_icons(self, shape_id: Optional[str], stencil: ET._Element) -> Dict[str, ET._Element]:
        """The stencils that are part of this one."""
        icons: Dict[str, ET._Element] = {}
        waiting = [stencil]
        while waiting:
            for element in waiting.pop().iter("include-shape"):
                name = element.get("name") or ""
                icon = None if name in icons else self.library.find(name)
                if icon is not None:
                    icons[name] = icon
                    waiting.append(icon)
                elif name not in icons:
                    self._warn(shape_id, name, f"Unknown icon '{name}' was left out")
        return icons
