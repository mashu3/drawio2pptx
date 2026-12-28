"""
Adds arrowheads that PowerPoint does not have for lines. They are drawn as shapes.
"""
from ..geom.arrowheads import Marker, Point, place_marker
from ..model.intermediate import SHAPE_STROKE, Arrow, Style, VectorPart
from .shape_ids import add_group
from .vector_shape import add_vector_part
from .xml import set_shadow


def add_marker(
    shapes, name: str, arrow: Arrow, marker: Marker, end: Point, direction: Point, style: Style
) -> None:
    """Draw an arrowhead at the end of a line with the given direction (a vector of length 1)."""
    paths = place_marker(marker, end, direction)
    xs = [value for commands, _ in paths for command in commands for value in command[1::2]]
    ys = [value for commands, _ in paths for command in commands for value in command[2::2]]
    left, top = min(xs), min(ys)
    w, h = max(xs) - left, max(ys) - top

    if len(paths) > 1:
        group, shapes = add_group(shapes)
        group.name = name
    for index, (commands, fill) in enumerate(paths):
        moved = [
            (op, *(value - (top if position % 2 else left) for position, value in enumerate(values)))
            for op, *values in commands
        ]
        part = VectorPart(moved, fill=fill, stroke=SHAPE_STROKE, stroke_width=style.stroke_width)
        painted = Style(
            fill=arrow.fill or style.stroke, fill_pattern=arrow.pattern, stroke=arrow.stroke or style.stroke,
            fill_opacity=style.stroke_opacity if arrow.fill_opacity is None else arrow.fill_opacity,
            stroke_opacity=style.stroke_opacity,
        )
        shape = add_vector_part(shapes, part, painted, left, top, w, h)
        shape.name = f"{name}:{index}" if len(paths) > 1 else name
        set_shadow(shape, None)
    if len(paths) > 1:
        group._element.recalculate_extents()
