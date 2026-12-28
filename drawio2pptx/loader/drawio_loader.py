"""
Reads draw.io files into the intermediate model.
"""
import json
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from lxml import etree as ET

from ..config import ConversionConfig, default_config
from ..geom.perimeter import Outline, outline_of_line
from ..logger import ConversionLogger
from ..media.image_utils import normalize_image_path
from ..model.intermediate import ConnectorElement, Element, GroupElement, Page, Picture, ShapeElement
from .bounds import fit_page
from .connectors import ConnectorReader, is_label, sort_connectors
from .decorations import decorate
from .formulas import mark_formulas
from .geometry import PageCells, extract_page_size, get_draw_order, repair_geometry
from .groups import group_elements
from .languages import set_languages
from .line_jumps import add_line_jumps
from .pages import read_pages
from .resolver import ShapeResolver
from .shapes import ShapeReader
from .style import StyleExtractor, resolve_color_references
from .tables import convert_tables
from .text import TextReader
from .wide_connectors import widen

_LABEL_IMAGE = re.compile(r"<img\b", re.IGNORECASE)

# Id of the image or page behind a diagram
_BACKGROUND = "background"


def _prefix_ids(elements: List[Element]) -> None:
    """Make the ids of a page in the background different from those of the page in front of it."""
    for element in elements:
        names = ("id", "source_id", "target_id") if isinstance(element, ConnectorElement) else ("id",)
        for name in names:
            if getattr(element, name):
                setattr(element, name, f"{_BACKGROUND}:{getattr(element, name)}")
        if isinstance(element, GroupElement):
            _prefix_ids(element.elements)


class DrawIOLoader:
    """Reads the pages of draw.io files."""

    def __init__(self, logger: Optional[ConversionLogger] = None, config: Optional[ConversionConfig] = None):
        """
        Args:
            logger: ConversionLogger instance
            config: ConversionConfig instance (uses default_config if None)
        """
        self.logger = logger
        self.style_extractor = StyleExtractor(logger=logger)
        text_reader = TextReader(self.style_extractor, logger)
        resolver = ShapeResolver(config or default_config, logger)
        self.shape_reader = ShapeReader(self.style_extractor, text_reader, resolver)
        self.connector_reader = ConnectorReader(self.style_extractor, text_reader)

    def load(self, path: Path) -> List[Page]:
        """Return the pages of a file. The list is empty if the file has no diagram."""
        pages = [self.extract_page(*page) for page in read_pages(path, self.logger)]
        set_languages(pages)
        return pages

    def _has_vertical_image(self, cell: ET.Element) -> bool:
        if not _LABEL_IMAGE.search(cell.get("value") or ""):
            return False
        style = self.style_extractor.extract_style_values(cell.get("style") or "")
        return style.get("html") == "1" and style.get("textDirection", "").startswith("vertical")

    def _prepare_labels(self, xml: ET.Element, cells: List[ET.Element]) -> None:
        """Warn about images that cannot be placed, and find the formulas."""
        if self.logger and any(self._has_vertical_image(cell) for cell in cells):
            self.logger.warning("Images in vertical text were left out")
        if xml.get("math") != "1":
            return
        for cell in cells:
            if cell.get("value"):
                is_html = self.style_extractor.extract_style_value(cell.get("style") or "", "html") == "1"
                parse_color = self.style_extractor.color_parser.parse
                cell.set("value", mark_formulas(cell.get("value"), is_html, parse_color, self.logger))

    def _read_elements(self, xml: ET.Element) -> List[Element]:
        """Return what is drawn for the cells of a page, from back to front."""
        repair_geometry(xml)
        cells, draw_order = get_draw_order(xml)
        self._prepare_labels(xml, cells)
        for cell in cells:
            is_edge = cell.get("edge") == "1"
            if cell.get("style") or is_edge:
                cell.set("style", self.style_extractor.expand_named_style(cell.get("style") or "", is_edge))

        resolve_color_references(cells)

        page_cells = PageCells(xml)
        # Shapes come first, because connectors depend on them
        items: List[Tuple[ET.Element, List[Element]]] = []
        outlines: Dict[str, Outline] = {}
        edges = {cell.get("id") for cell in cells if cell.get("edge") == "1"}
        for cell in cells:
            result = self.shape_reader.read(cell, page_cells) if cell.get("vertex") == "1" else None
            if result:
                shape, outline = result
                if shape and not (cell.get("parent") in edges and is_label(cell)):
                    caption = self.shape_reader.read_caption(shape, outline)
                    items.append((cell, [shape, caption] if caption else [shape]))
                if cell.get("id"):
                    outlines[cell.get("id")] = outline
        lines: Dict[ET.Element, Tuple[Dict[str, str], List[Tuple[float, float]]]] = {}
        for cell in sort_connectors([cell for cell in cells if cell.get("edge") == "1"]):
            connector, labels = self.connector_reader.read(cell, page_cells, outlines)
            if connector:
                values = self.style_extractor.extract_style_values(cell.get("style", ""))
                points = connector.points  # Widening may shorten the ones of the connector
                lines[cell] = (values, points)
                # The labels are in front of the line
                drawn = [*widen(connector, values.get("shape", ""), values), *labels]
                if drawn:
                    items.append((cell, drawn))
                if connector.id:
                    outlines[connector.id] = outline_of_line(points)

        items.sort(key=lambda item: draw_order.get(item[0].get("id"), 0))
        items = convert_tables(items, cells, outlines)
        for cell, (element, *_) in items:
            element.description = cell.get("tooltip")
        add_line_jumps(items, lines, cells)
        return group_elements(decorate(items, self.style_extractor.extract_style_values, lines), cells)

    def extract_page(self, xml: ET.Element, background_xml: Optional[ET.Element] = None) -> Page:
        """Convert the <mxGraphModel> element of a page, and of the one that is drawn behind it."""
        elements = self._read_elements(xml)
        if background_xml is not None:
            behind = self._read_elements(background_xml)
            _prefix_ids(behind)
            behind = [GroupElement(id=_BACKGROUND, elements=behind)] if behind else []
        else:
            behind = self._read_background_image(xml)
        width, height = extract_page_size(xml)
        background = self.style_extractor.color_parser.parse(xml.get("background"))
        page = Page(
            id=xml.get("diagramId") or None, name=xml.get("diagramName") or None, width=width, height=height,
            background=None if background == "FFFFFF" else background,
            elements=[*behind, *elements],
        )
        fit_page(page)
        return page

    def _read_background_image(self, xml: ET.Element) -> List[Element]:
        """Return a list with the image behind the diagram, or an empty one."""
        try:
            image = json.loads(xml.get("backgroundImage") or "null")
            source = str(image["src"])
            if source.startswith("data:page/"):
                if self.logger:
                    self.logger.warning("The page in the background was left out")
                return []
            w, h = float(image["width"]), float(image["height"])
        except (ValueError, TypeError, KeyError):
            return []
        return [ShapeElement(
            id=_BACKGROUND, w=w, h=h, picture=Picture(normalize_image_path(source), w=w, h=h),
        )]
