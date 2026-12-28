"""
Numbers the shapes of a slide.

python-pptx looks at all shapes of the slide again whenever it needs an id, which takes most of the time for large
diagrams. These collections share a counter instead. Its own functions for groups and freeforms do not use the
numbers of the collection, so they are replaced here.
"""
from itertools import count
from typing import Iterator, Optional

from pptx.oxml.shapes.autoshape import CT_Shape
from pptx.oxml.shapes.groupshape import CT_GroupShape
from pptx.shapes.group import GroupShape
from pptx.shapes.shapetree import GroupShapes, SlideShapes

from ..geom.units import MAX_EMU
from .xml import a


class _Numbered:
    """Mixed into the collections of shapes of python-pptx."""

    _ids: Iterator[int]

    @property
    def _next_shape_id(self) -> int:
        return next(self._ids)


class _NumberedGroupShapes(_Numbered, GroupShapes):
    def _recalculate_extents(self) -> None:
        """Does nothing, because looking at all shapes of the group after each new one takes long."""


class NumberedShapes(_Numbered, SlideShapes):
    """The shapes of a slide. Everything has to be added with the same object, or ids are not unique."""

    def __init__(self, slide):
        super().__init__(slide.shapes._spTree, slide)
        self._ids = count(self._spTree.max_shape_id + 1)


def add_group(shapes) -> tuple[GroupShape, GroupShapes]:
    """
    Add an empty group. Returns it, and the collection to add its shapes to.

    Call fit_group when all shapes are in it.
    """
    shape_id = shapes._next_shape_id
    node = CT_GroupShape.new_grpSp(shape_id, f"Group {shape_id - 1}")
    shapes._element.insert_element_before(node, "p:extLst")
    group = GroupShape(node, shapes)
    members = _NumberedGroupShapes(node, group)
    members._ids = shapes._ids
    return group, members


def fit_group(group: CT_GroupShape) -> None:
    """Give the element of a group the size of its shapes. PowerPoint cannot open files with larger ones."""
    group.recalculate_extents()
    for name in ("ext", "chExt"):
        size = group.xfrm.find(a(name))
        for side in ("cx", "cy"):
            size.set(side, str(min(int(size.get(side)), MAX_EMU)))


def add_freeform(shapes, left: int, top: int, width: int, height: int, shape_id: Optional[int] = None):
    """Add a freeform with an empty path. It can take over the id of a shape that was removed."""
    shape_id = shape_id or shapes._next_shape_id
    node = CT_Shape.new_freeform_sp(shape_id, f"Freeform {shape_id - 1}", left, top, width, height)
    shapes._element.insert_element_before(node, "p:extLst")
    node.add_path(w=width, h=height)
    return shapes._shape_factory(node)
