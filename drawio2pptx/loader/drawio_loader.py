"""
Reads draw.io files into the intermediate model.
"""
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from lxml import etree as ET

from ..config import ConversionConfig, default_config
from ..geom.perimeter import Outline, outline_of_line
from ..logger import ConversionLogger
from ..model.intermediate import Element, Page
from .bounds import fit_page
from .connectors import ConnectorReader, sort_connectors
from .geometry import extract_page_size, get_draw_order
from .pages import read_pages
from .resolver import ShapeResolver
from .shapes import ShapeReader
from .style import StyleExtractor
from .text import TextReader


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
        return [self.extract_page(page) for page in read_pages(path, self.logger)]

    def extract_page(self, xml: ET.Element) -> Page:
        """Convert the <mxGraphModel> element of a page."""
        cells, draw_order = get_draw_order(xml)
        for cell in cells:
            if cell.get("style"):
                cell.set("style", self.style_extractor.expand_named_style(cell.get("style")))

        # Shapes come first, because connectors depend on them
        elements: List[Tuple[int, Element]] = []
        outlines: Dict[str, Outline] = {}
        for cell in cells:
            result = self.shape_reader.read(cell, xml) if cell.get("vertex") == "1" else None
            if result:
                shape, outline = result
                if shape:
                    caption = self.shape_reader.read_caption(shape, outline)
                    elements += [(draw_order.get(shape.id, 0), element) for element in (shape, caption) if element]
                if cell.get("id"):
                    outlines[cell.get("id")] = outline
        for cell in sort_connectors([cell for cell in cells if cell.get("edge") == "1"]):
            connector, labels = self.connector_reader.read(cell, xml, outlines)
            if connector:
                # The labels are in front of the line
                elements += [(draw_order.get(connector.id, 0), element) for element in (connector, *labels)]
                if connector.id:
                    outlines[connector.id] = outline_of_line(connector.points)

        elements.sort(key=lambda item: item[0])
        width, height = extract_page_size(xml)
        page = Page(width, height, [element for _, element in elements])
        fit_page(page)
        return page
