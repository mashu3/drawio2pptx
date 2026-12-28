"""
Intermediate model: what to draw on each slide.

The loader fills it in from draw.io, and the writer needs nothing else. All lengths are in px, colors are
RRGGBB, and None means "no color". The model can be stored as JSON (see serialize.py).
"""
from dataclasses import dataclass, field, replace
from typing import List, Literal, Optional, Tuple, Union

# Colors of a VectorPart that stand for the fill and stroke of its shape
SHAPE_FILL = "shape-fill"
GLASS_FILL = "glass"  # White that fades out towards the bottom
SHAPE_STROKE = "shape-stroke"


@dataclass
class TextRun:
    """Text with the same format."""
    text: str
    font_family: Optional[str] = None
    font_size: Optional[float] = None  # px as in draw.io, 12 if None
    font_color: Optional[str] = None  # Black if None
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    baseline: int = 0  # Superscript (positive) or subscript (negative), in percent of the font size
    link: Optional[str] = None  # URL
    background: Optional[str] = None
    letter_spacing: float = 0.0  # px
    language: Optional[str] = None  # Of East Asian text, such as "ja-JP"
    formula: Optional[str] = None  # In MathML. The text is its source
    image: Optional["InlineImage"] = None  # Drawn on top of the text, which is a space of the same size


@dataclass
class TextParagraph:
    """A line of a label, before wrapping."""
    runs: List[TextRun] = field(default_factory=list)
    align: Literal["left", "center", "right", "justify"] = "center"
    bullet_style: Optional[Literal[
        "bullet", "circle", "square", "number", "lower-alpha", "upper-alpha", "lower-roman", "upper-roman"
    ]] = None  # Only for the first line of a list item
    bullet_number: int = 1  # Number of the item, if it has one
    list_level: int = 0  # Nesting depth, 0 outside lists
    space_after_pt: Optional[float] = None
    space_before_pt: float = 0.0
    indent: float = 0.0  # px
    line_spacing: float = 1.0  # Relative to normal lines
    line_height: Optional[float] = None  # px, instead of the line spacing
    rule: bool = False  # A horizontal line instead of text


@dataclass
class Label:
    """Text and the box it is in. The position counts from the top left of the element."""
    paragraphs: List[TextParagraph] = field(default_factory=list)
    x: float = 0.0
    y: float = 0.0
    w: float = 0.0
    h: float = 0.0
    inside: bool = True  # The text belongs to the shape itself. Otherwise it has a box of its own
    insets: Tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0)  # top, left, bottom, right
    vertical_align: Literal["top", "middle", "bottom"] = "middle"
    word_wrap: bool = True
    shrink: bool = False  # Make the text smaller if it does not fit
    scale: float = 1.0  # How much smaller it has to be
    vertical: bool = False  # Turned counterclockwise by 90 degrees
    rotation: float = 0.0  # Of the box, in addition to the one of the shape (degrees, clockwise)
    background: Optional[str] = None
    fill: Optional[str] = None  # Of the box, if it is not the one of the shape
    border: Optional[str] = None  # Color of a line around the box
    border_width: float = 1.0
    border_dash: Optional[Literal["dashed", "dotted"]] = None
    opacity: float = 1.0
    shadow: Optional["Shadow"] = None
    direction: Literal["ltr", "rtl", "vertical-rl", "vertical-lr"] = "ltr"


@dataclass
class Transform:
    """Rotation and mirroring around the center."""
    rotation: float = 0.0  # degrees, clockwise
    flip_h: bool = False
    flip_v: bool = False


@dataclass
class Shadow:
    """Shadow behind a shape or connector."""
    color: str = "000000"
    dx: float = 2.0
    dy: float = 3.0
    blur: float = 2.0
    opacity: float = 0.25


@dataclass
class Style:
    """How shapes and connectors are painted."""
    fill: Optional[str] = None
    gradient_color: Optional[str] = None  # Color at the end of a gradient that starts with the fill
    gradient_direction: Optional[str] = None  # north, south, east, west or radial
    fill_pattern: Optional[str] = None  # Hatching instead of a plain fill, named as in draw.io
    stroke: Optional[str] = None
    stroke_width: float = 1.0
    dash: Optional[str] = None  # Dash pattern, named as in draw.io
    dash_pattern: List[float] = field(default_factory=list)  # Its dashes and gaps in turn, in line widths
    line_cap: Optional[Literal["round", "square"]] = None
    line_join: Optional[Literal["round", "bevel", "miter"]] = None
    sketch: bool = False  # Whether lines look as if drawn by hand
    fill_opacity: float = 1.0  # 0 to 1
    stroke_opacity: float = 1.0
    shadow: Optional[Shadow] = None


@dataclass
class Picture:
    """An image on a shape. The position counts from the top left of the shape."""
    source: str = ""  # data URI, URL or path
    x: float = 0.0
    y: float = 0.0
    w: float = 0.0
    h: float = 0.0
    stretch: bool = False  # Fill the area, instead of fitting into it with the same aspect ratio
    opacity: float = 1.0
    rotation: int = 0  # Quarter turns of the image within its area (degrees, clockwise)
    framed: bool = False  # The line of the shape is in front of the image
    covered_by: int = 0  # How many parts of the shape, counted from the last one, are in front of the image
    # Hidden at the left, top, right and bottom (0 to 1), before it is turned
    crop: Tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0)
    clip: List[tuple] = field(default_factory=list)  # Outline of the visible part, as in VectorPart. A box if empty


@dataclass
class InlineImage(Picture):
    """An image in a text. The position counts from the top left of the box of its label."""
    rise: float = 0.0  # From the baseline of the text to the top of the image


@dataclass
class Header:
    """Header of a swimlane. The fill of the shape is the one of the header."""
    size: float
    horizontal: bool = True  # At the top. Otherwise it is on the left
    line: bool = True  # Draw a line below the header
    body_fill: Optional[str] = None
    body_pattern: Optional[str] = None  # Hatching (draw.io name)


@dataclass
class Gradient:
    """How the fill of a part changes into another color, from one side of its outline to the other."""
    color: str  # At its end. It starts with the fill
    direction: str = "south"  # Towards its end: north, south, east or west
    start_opacity: float = 1.0
    end_opacity: float = 1.0


@dataclass
class VectorPart:
    """
    A path painted with one fill and stroke, relative to the top left of the shape.

    Commands are ("M", x, y), ("L", x, y), ("C", x1, y1, x2, y2, x3, y3) and ("Z",).
    Colors are RRGGBB, SHAPE_FILL, SHAPE_STROKE, GLASS_FILL, or None for no paint.
    """
    commands: List[tuple] = field(default_factory=list)
    fill: Optional[str] = None
    stroke: Optional[str] = None
    stroke_width: float = 1.0
    dashed: bool = False
    fill_alpha: float = 1.0
    stroke_alpha: float = 1.0
    gradient: Optional[Gradient] = None
    pattern: Optional[str] = None  # Hatching instead of a plain fill, named as in draw.io

    def same_paint(self, other: "VectorPart") -> bool:
        return replace(self, commands=[]) == replace(other, commands=[])


@dataclass
class Arrow:
    """Arrowhead at the end of a connector."""
    type: str  # Named as in draw.io
    filled: bool = True
    pattern: Optional[str] = None  # Hatching instead of a plain fill, named as in draw.io
    size: Optional[float] = None
    fill: Optional[str] = None  # The color of the line if None
    stroke: Optional[str] = None  # The color of the line if None
    fill_opacity: Optional[float] = None  # 0 to 1. The one of the line if None
    line_width: Optional[float] = None  # Its shape is for a line of this width, if it is not the one of the line


@dataclass
class BaseElement:
    """What all elements have in common."""
    id: Optional[str] = None
    link: Optional[str] = None  # URL, or data:page/id, and the id of a page
    description: Optional[str] = None  # Alternative text


@dataclass
class ShapeElement(BaseElement):
    """A shape. It looks like its parts or, if there are none, like the preset."""
    x: float = 0.0
    y: float = 0.0
    w: float = 0.0
    h: float = 0.0
    preset: str = "rect"  # Name of a PowerPoint shape (DrawingML), "line" or "upright-line"
    adjustments: List[float] = field(default_factory=list)  # Adjustments of the preset, as fractions
    parts: List[VectorPart] = field(default_factory=list)
    texts: List[Label] = field(default_factory=list)  # Texts that the parts contain, besides the label
    transform: Transform = field(default_factory=Transform)
    style: Style = field(default_factory=Style)
    label: Optional[Label] = None
    picture: Optional[Picture] = None
    header: Optional[Header] = None


@dataclass
class TableCell:
    """A cell of a table, or several that are merged into one. The lines around it have no fill."""
    row: int = 0
    column: int = 0
    row_span: int = 1
    column_span: int = 1
    style: Style = field(default_factory=Style)  # Only the fill
    label: Optional[Label] = None
    top: Optional[Style] = None
    left: Optional[Style] = None
    bottom: Optional[Style] = None
    right: Optional[Style] = None


@dataclass
class TableElement(BaseElement):
    """A table of PowerPoint."""
    x: float = 0.0
    y: float = 0.0
    columns: List[float] = field(default_factory=list)  # Widths
    rows: List[float] = field(default_factory=list)  # Heights
    cells: List[TableCell] = field(default_factory=list)
    shadow: Optional[Shadow] = None


@dataclass
class LineJumps:
    """Where a connector jumps over others."""
    kind: str  # "arc", "sharp" or "line". Anything else is a gap
    size: float = 0.0  # From the middle of a jump to its ends
    points: List[Tuple[float, float]] = field(default_factory=list)  # In the order of the path


@dataclass
class ConnectorElement(BaseElement):
    """A line between two shapes or points."""
    points: List[Tuple[float, float]] = field(default_factory=list)
    curved: bool = False
    bezier: bool = False  # Two of three points are the control points of a curve
    corner_radius: float = 0.0
    source_id: Optional[str] = None
    target_id: Optional[str] = None
    start_arrow: Optional[Arrow] = None
    end_arrow: Optional[Arrow] = None
    jumps: Optional[LineJumps] = None
    style: Style = field(default_factory=Style)


@dataclass
class TextElement(BaseElement):
    """Text without a shape, such as the label of a connector."""
    x: float = 0.0
    y: float = 0.0
    label: Label = field(default_factory=Label)
    rotation: float = 0.0  # degrees, clockwise, around the position of the element


@dataclass
class GroupElement(BaseElement):
    """Elements that move together, such as a container and its contents."""
    elements: List["Element"] = field(default_factory=list)


Element = Union[ShapeElement, ConnectorElement, TextElement, GroupElement, TableElement]


@dataclass
class Page:
    """One page. Later elements are in front of earlier ones."""
    id: Optional[str] = None  # For links to the page
    name: Optional[str] = None
    width: Optional[float] = None  # None if the page has no size of its own
    height: Optional[float] = None
    background: Optional[str] = None
    elements: List[Element] = field(default_factory=list)
