"""
Puts shapes that contain others into groups, so that they move together in PowerPoint as in draw.io.
"""
from collections import defaultdict
from typing import DefaultDict, List, Optional, Tuple

from lxml import etree as ET

from ..model.intermediate import Element, GroupElement, ShapeElement


def group_elements(items: List[Tuple[ET._Element, List[Element]]], cells: List[ET._Element]) -> List[Element]:
    """
    Return the elements of a page, with a group for every shape that has contents.

    Args:
        items: The cells that are drawn, from back to front, and what is drawn for them
        cells: All cells of the page
    """
    parents = {cell.get("id"): cell.get("parent") for cell in cells}
    shapes = {cell.get("id") for cell, elements in items if isinstance(elements[0], ShapeElement)} - {None}
    contents: DefaultDict[Optional[str], List[Tuple[ET._Element, List[Element]]]] = defaultdict(list)
    for item in items:
        container = item[0].get("parent")
        while container is not None and container not in shapes:
            container = parents.get(container)
        contents[container].append(item)

    def build(container: Optional[str]) -> List[Element]:
        result: List[Element] = []
        for cell, elements in contents.pop(container, []):
            inner = build(cell.get("id")) if cell.get("id") in shapes else []
            result += [GroupElement(id=cell.get("id"), elements=[*elements, *inner])] if inner else elements
        return result

    return build(None)
