"""
Writes the intermediate model to a PowerPoint presentation.
"""
from typing import List, Optional, Tuple

from lxml import etree as ET
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE

from ..config import MAX_SLIDE_SIZE_PX, ConversionConfig, default_config
from ..geom.units import px_to_emu
from ..logger import ConversionLogger
from ..model.intermediate import ConnectorElement, Element, ShapeElement
from .connector_shape import attach_connector
from .connectors import add_connector
from .shapes import ShapeWriter, add_text_box
from .text import is_web_link
from .xml import RELATION_ID, a, p

_BLANK_LAYOUT = 6


class PPTXWriter:
    """PowerPoint presentation writer"""

    def __init__(self, logger: Optional[ConversionLogger] = None, config: Optional[ConversionConfig] = None):
        """
        Args:
            logger: ConversionLogger instance
            config: ConversionConfig instance (uses default_config if None)
        """
        self.config = config or default_config
        self.logger = logger
        self.shape_writer = ShapeWriter(self.config, logger)

    def create_presentation(self, page_size: Optional[Tuple[float, float]] = None) -> Tuple[Presentation, object]:
        """
        Create a presentation with slides of the given size (width and height in px, or None for the default).

        Returns:
            Tuple of (Presentation, blank layout)
        """
        presentation = Presentation()
        if page_size and page_size[0] and page_size[1]:
            if max(page_size) > MAX_SLIDE_SIZE_PX and self.logger:
                self.logger.warning("The diagram is larger than the largest slide of PowerPoint, so part of it is cut off")
            presentation.slide_width = px_to_emu(min(page_size[0], MAX_SLIDE_SIZE_PX))
            presentation.slide_height = px_to_emu(min(page_size[1], MAX_SLIDE_SIZE_PX))
        return presentation, presentation.slide_layouts[_BLANK_LAYOUT]

    def add_slide(self, presentation: Presentation, layout, elements: List[Element]):
        """Add a slide with the given elements. Later elements are in front of earlier ones."""
        slide = presentation.slides.add_slide(layout)
        shapes, connectors = {}, []
        for element in elements:
            count = len(slide.shapes)
            if isinstance(element, ShapeElement):
                shape = self.shape_writer.add(slide.shapes, element)
                if shape is not None and shape._element.tag != p("cxnSp"):
                    shapes[element.id] = shape
            elif isinstance(element, ConnectorElement):
                line = add_connector(slide.shapes, element)
                if line._element.tag == p("cxnSp"):
                    connectors.append((line, element))
            else:
                box = add_text_box(slide.shapes, element.label, element.x, element.y, self.config)
                if element.id:
                    box.name = f"drawio2pptx:text:{element.id}"
            if element.link:
                self._add_link(slide, element, list(slide.shapes)[count:])

        # Shapes can be in front of their connectors, so attach connectors when all shapes exist
        for line, element in connectors:
            attach_connector(line, element.points, shapes.get(element.source_id), shapes.get(element.target_id))
        return slide

    def _add_link(self, slide, element: Element, shapes: list) -> None:
        """Link everything that was drawn for an element to its URL."""
        if not is_web_link(element.link):
            if self.logger:
                self.logger.warning(f"[{element.id}] Link '{element.link[:60]}' was left out")
            return
        relation = slide.part.relate_to(element.link, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
        for shape in shapes:
            for properties in shape._element.iter(p("cNvPr")):
                if properties.getparent().tag != p("nvGrpSpPr"):
                    ET.SubElement(properties, a("hlinkClick"), {RELATION_ID: relation})
