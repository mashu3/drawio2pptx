"""
Intermediate model definitions

Defines normalized intermediate representation extracted from draw.io's mxGraph
"""
from dataclasses import dataclass, field
from typing import Optional, Dict, Any, Union, List, Tuple
from pptx.dml.color import RGBColor


@dataclass
class TextRun:
    """Text run (inline formatting unit)"""
    text: str
    font_family: Optional[str] = None
    # NOTE: This is the draw.io fontSize unit (best-effort), later scaled to PPTX points in the writer.
    font_size: Optional[float] = None
    font_color: Optional[RGBColor] = None
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    baseline: int = 0  # Superscript (positive) or subscript (negative), in percent of the font size
    link: Optional[str] = None  # Hyperlink URL


@dataclass
class TextParagraph:
    """Text paragraph"""
    runs: List[TextRun] = field(default_factory=list)
    align: Optional[str] = None  # 'left', 'center', 'right'
    vertical_align: Optional[str] = None  # 'top', 'middle', 'bottom'
    spacing_top: Optional[float] = None  # px
    spacing_left: Optional[float] = None  # px
    spacing_bottom: Optional[float] = None  # px
    spacing_right: Optional[float] = None  # px
    line_spacing: Optional[float] = None
    bullet_style: Optional[str] = None  # 'bullet' or 'number' for the first line of a list item
    bullet_number: int = 1  # Number of the item, for 'number'
    list_level: int = 0  # Nesting depth, 0 outside lists
    # Paragraph spacing (PowerPoint paragraph spacing) in points.
    # Used to emulate HTML block element margins (e.g., <h1> ... </h1> followed by <p> ...).
    space_before_pt: Optional[float] = None
    space_after_pt: Optional[float] = None


@dataclass
class Transform:
    """Transformation information (rotation, scale, flip)"""
    rotation: float = 0.0  # degrees
    scale_x: float = 1.0
    scale_y: float = 1.0
    flip_h: bool = False
    flip_v: bool = False
    translate_x: float = 0.0  # px
    translate_y: float = 0.0  # px


@dataclass
class Style:
    """Style information"""
    fill: Optional[Union[RGBColor, str]] = None  # RGBColor, "default", or None
    # draw.io gradient (style keys: gradientColor, gradientDirection). When present, PPTX should use <a:gradFill>.
    # gradient_color accepts RGBColor, "default"/"auto" (theme-like), or None (no gradient).
    gradient_color: Optional[Union[RGBColor, str]] = None
    gradient_direction: Optional[str] = None
    stroke: Optional[RGBColor] = None
    stroke_width: float = 1.0  # px
    dash: Optional[str] = None  # Dash pattern
    # Opacity from 0 to 1: draw.io opacity, times fillOpacity or strokeOpacity
    fill_opacity: float = 1.0
    stroke_opacity: float = 1.0
    image_opacity: float = 1.0
    corner_radius: Optional[float] = None  # px
    # Text label background (draw.io: labelBackgroundColor). Best-effort mapping to PPTX highlight.
    label_background_color: Optional[RGBColor] = None
    arrow_start: Optional[str] = None  # Arrow type
    arrow_end: Optional[str] = None
    arrow_start_fill: bool = True
    arrow_end_fill: bool = True
    # draw.io style keys: startSize/endSize (unit: px in mxGraph style)
    arrow_start_size_px: Optional[float] = None
    arrow_end_size_px: Optional[float] = None
    has_shadow: bool = False  # Whether shadow is present
    # Text wrapping (draw.io: whiteSpace=wrap/nowrap). True for wrap, False for nowrap.
    # Default is True (wrap) to match draw.io's default behavior.
    word_wrap: bool = True
    # Text overflow clipping (draw.io: overflow=hidden). When True, clip overflowing glyphs
    # inside the text rectangle (best-effort; PowerPoint supports bodyPr@vertOverflow/horzOverflow="clip").
    clip_text: bool = False
    # Swimlane/container metadata (draw.io: swimlane; startSize; horizontal; swimlaneFillColor)
    is_swimlane: bool = False
    swimlane_start_size: Optional[float] = None  # px
    swimlane_horizontal: Optional[bool] = None
    swimlane_line: Optional[bool] = None
    # Body fill color (draw.io: swimlaneFillColor). Header uses fillColor; body uses this. None = white.
    swimlane_fill_color: Optional[Union[RGBColor, str]] = None
    # Explicitly disable stroke (e.g. draw.io text shapes, strokeColor=none)
    no_stroke: bool = False
    # BPMN symbol (e.g., 'parallelGw' for parallel gateway)
    bpmn_symbol: Optional[str] = None
    # draw.io "step" shape size (style key: size), used for chevron inset
    step_size_px: Optional[float] = None
    # Side of the shape the label is on: labelPosition=left/center/right, verticalLabelPosition=top/middle/bottom
    label_position: Optional[str] = None
    vertical_label_position: Optional[str] = None


@dataclass
class ImageData:
    """Image data"""
    data_uri: Optional[str] = None  # data URI
    file_path: Optional[str] = None  # External file path
    dpi: float = 96.0
    transparent: bool = False


@dataclass
class VectorPart:
    """
    A vector path painted with one fill and stroke, in px relative to the shape.

    Commands are ("M", x, y), ("L", x, y), ("C", x1, y1, x2, y2, x3, y3) and ("Z",).
    Colors are RRGGBB, a reference to the shape's own style, or None for no paint.
    """
    commands: List[tuple] = field(default_factory=list)
    fill: Optional[str] = None
    stroke: Optional[str] = None
    stroke_width: float = 1.0  # px
    dashed: bool = False
    fill_alpha: float = 1.0
    stroke_alpha: float = 1.0

    def same_paint(self, other: "VectorPart") -> bool:
        return (
            (self.fill, self.stroke, self.stroke_width, self.dashed, self.fill_alpha, self.stroke_alpha)
            == (other.fill, other.stroke, other.stroke_width, other.dashed, other.fill_alpha, other.stroke_alpha)
        )


@dataclass
class BaseElement:
    """Base element"""
    id: Optional[str] = None
    x: float = 0.0  # px
    y: float = 0.0  # px
    w: float = 0.0  # px
    h: float = 0.0  # px
    z_index: int = 0
    group_id: Optional[str] = None
    tags: List[str] = field(default_factory=list)
    transform: Transform = field(default_factory=Transform)
    style: Style = field(default_factory=Style)
    link: Optional[str] = None  # Hyperlink URL


@dataclass
class ShapeElement(BaseElement):
    """Shape element"""
    element_type: str = 'shape'  # 'shape', 'rectangle', 'ellipse', 'polygon', etc.
    text: List[TextParagraph] = field(default_factory=list)
    image: Optional[ImageData] = None
    shape_type: str = 'rectangle'  # draw.io shape type
    style_values: Dict[str, str] = field(default_factory=dict)  # Raw draw.io style entries
    parent_id: Optional[str] = None  # Parent shape ID (for container children)

    @property
    def label_side(self) -> Tuple[int, int]:
        """
        Where the label is: (-1, 0) left, (1, 0) right, (0, -1) above, (0, 1) below, (0, 0) inside.

        A label next to the shape gets an area as large as the shape itself, on that side.
        """
        side = (
            {"left": -1, "right": 1}.get(self.style.label_position or "", 0),
            {"top": -1, "bottom": 1}.get(self.style.vertical_label_position or "", 0),
        )
        # Text on top of an image would be hard to read
        return (0, 1) if self.image and not self.has_icon and side == (0, 0) else side

    def _number(self, key: str, default: float) -> float:
        try:
            return float(self.style_values.get(key, default))
        except ValueError:
            return default

    @property
    def has_icon(self) -> bool:
        """Whether the image is a small icon inside a box, not the shape itself."""
        return self.image is not None and (self.shape_type or "").lower() in ("rectangle", "label")

    @property
    def image_area(self) -> Tuple[float, float, float, float]:
        """x, y, width and height of the image, from the top left of the shape."""
        if not self.has_icon:
            return (0.0, 0.0, self.w, self.h)
        width, height = self._number("imageWidth", 24.0), self._number("imageHeight", 24.0)
        gap = self._number("spacing", 2.0) + 5.0
        x = {"center": (self.w - width) / 2, "right": self.w - width - gap}.get(self.style_values.get("imageAlign", ""), gap)
        y = {"top": gap, "bottom": self.h - height - gap}.get(
            self.style_values.get("imageVerticalAlign", ""), (self.h - height) / 2
        )
        return (x, y, width, height)

    @property
    def label_insets(self) -> Tuple[float, float, float, float]:
        """
        What to leave free (top, left, bottom, right) for a label inside the shape.

        The label of swimlanes, tables, UML lifelines and UML frames is in their header, and
        boundedLbl=1 keeps labels off the lid of a cylinder and the wave of a document.
        """
        shape_type = (self.shape_type or "").lower()
        width, height, top, bottom = self.w, self.h, 0.0, 0.0
        if self.style.is_swimlane or shape_type in ("table", "tablerow"):
            header = self.style.swimlane_start_size if self.style.is_swimlane else self._number("startSize", 40.0)
            if self.style_values.get("horizontal", "1") == "0":
                width = header or width
            else:
                height = header or height
        elif shape_type == "umllifeline":
            height = self._number("size", 40.0)
        elif shape_type == "umlframe":
            width, height = self._number("width", 60.0), self._number("height", 30.0)
        elif self.style_values.get("boundedLbl") == "1":
            if shape_type == "document":
                bottom = self.h * self._number("size", 0.3)
            elif shape_type == "cylinder3":
                top = self._number("size", 15.0) * (1 if self.style_values.get("lid") == "0" else 2)
                bottom = top * 0.15
        return (top, 0.0, max(self.h - height, 0.0) + bottom, max(self.w - width, 0.0))


@dataclass
class ConnectorElement(BaseElement):
    """Connector element"""
    element_type: str = 'connector'
    source_id: Optional[str] = None
    target_id: Optional[str] = None
    points: List[Tuple[float, float]] = field(default_factory=list)  # [(x, y), ...]
    edge_style: str = 'straight'  # 'straight', 'orthogonal', 'curved'
    curved: bool = False  # Draw the path as a curve


@dataclass
class TextElement(BaseElement):
    """Text element (standalone text)"""
    element_type: str = 'text'
    text: List[TextParagraph] = field(default_factory=list)


@dataclass
class ImageElement(BaseElement):
    """Image element"""
    element_type: str = 'image'
    image: ImageData = field(default_factory=ImageData)


@dataclass
class GroupElement(BaseElement):
    """Group element"""
    element_type: str = 'group'
    children: List[BaseElement] = field(default_factory=list)


@dataclass
class PolygonElement(BaseElement):
    """Polygon element"""
    element_type: str = 'polygon'
    points: List[Tuple[float, float]] = field(default_factory=list)  # Vertex coordinates


@dataclass
class PathElement(BaseElement):
    """Path element (Bezier curves, etc.)"""
    element_type: str = 'path'
    path_data: str = ""  # SVG path data (M, L, C, Q, etc.)


# Union of element types
Element = Union[
    ShapeElement,
    ConnectorElement,
    TextElement,
    ImageElement,
    GroupElement,
    PolygonElement,
    PathElement,
]
