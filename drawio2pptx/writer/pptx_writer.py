"""
Writes the intermediate model to a PowerPoint presentation.
"""
from dataclasses import replace
from typing import Dict, List, Optional, Tuple

from lxml import etree as ET
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TYPE

from ..config import MAX_SLIDE_SIZE_PX, MIN_SLIDE_SIZE_PX, ConversionConfig, default_config
from ..geom.units import px_to_emu
from ..logger import ConversionLogger
from ..model.intermediate import ConnectorElement, Element, GroupElement, Page, ShapeElement, TableElement, TextElement
from ..untrusted import clean_text
from .connector_shape import attach_connector
from .connectors import add_connector
from .images import rotate_with
from .shape_ids import NumberedShapes, add_group
from .shapes import ShapeWriter, add_text_box
from .tables import add_table
from .text import has_images, is_web_link
from .xml import RELATION_ID, a, p

_BLANK_LAYOUT = 6
# How draw.io links to a page: this and the id of the page
_PAGE_LINK = "data:page/id,"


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
        self._page_links: List[Tuple[object, Element, List[ET._Element]]] = []

    def write(self, pages: List[Page]) -> Presentation:
        """Create a presentation with a slide for each page."""
        # PowerPoint has one slide size per file, so use one that fits every page
        sizes = [(page.width, page.height) for page in pages if page.width and page.height]
        presentation, layout = self.create_presentation(tuple(map(max, zip(*sizes))) if sizes else None)
        names = set()
        for page in pages:
            slide = self.add_slide(presentation, layout, page.elements)
            if page.name and page.name not in names:  # The names of slides are unique
                names.add(page.name)
                slide._element.cSld.set("name", page.name)
            if page.background:
                fill = slide.background.fill
                fill.solid()
                fill.fore_color.rgb = RGBColor.from_string(page.background)
        self._link_pages(pages, list(presentation.slides))
        return presentation

    def create_presentation(self, page_size: Optional[Tuple[float, float]] = None) -> Tuple[Presentation, object]:
        """
        Create a presentation with slides of the given size (width and height in px, or None for the default).

        Returns:
            Tuple of (Presentation, blank layout)
        """
        presentation = Presentation()
        # The template of python-pptx has the name of its author, and dates of its own
        del presentation.core_properties._element[:]
        if page_size and page_size[0] and page_size[1]:
            if max(page_size) > MAX_SLIDE_SIZE_PX and self.logger:
                self.logger.warning("The diagram is larger than the largest slide of PowerPoint, so part of it is cut off")
            presentation.slide_width, presentation.slide_height = (
                px_to_emu(min(max(length, MIN_SLIDE_SIZE_PX), MAX_SLIDE_SIZE_PX)) for length in page_size
            )
        return presentation, presentation.slide_layouts[_BLANK_LAYOUT]

    def add_slide(self, presentation: Presentation, layout, elements: List[Element]):
        """Add a slide with the given elements. Later elements are in front of earlier ones."""
        slide = presentation.slides.add_slide(layout)
        shapes: Dict[Optional[str], object] = {}
        connectors: List[Tuple[object, ConnectorElement]] = []
        self._add_elements(NumberedShapes(slide), elements, shapes, connectors)

        # Shapes can be in front of their connectors, so attach connectors when all shapes exist
        sites: Dict[int, List[Tuple[float, float]]] = {}
        for line, element in connectors:
            ends = shapes.get(element.source_id), shapes.get(element.target_id)
            attach_connector(line, element.points, *ends, sites)
        return slide

    def _add_elements(
        self, slide_shapes: NumberedShapes, elements: List[Element], shapes: dict, connectors: list,
    ) -> None:
        """Add elements to a slide, and collect the shapes and connectors to attach to each other."""
        tree = slide_shapes._spTree
        for element in elements:
            count = len(tree)
            if isinstance(element, GroupElement):
                self._add_elements(slide_shapes, element.elements, shapes, connectors)
                self._add_group(slide_shapes, "group", element.id, tree[count:])
            elif isinstance(element, ShapeElement):
                shape = self.shape_writer.add(slide_shapes, element)
                if shape is not None and shape._element.tag != p("cxnSp"):
                    shapes[element.id] = shape
            elif isinstance(element, TableElement):
                shapes[element.id] = add_table(slide_shapes, element, self.config)
                for cell in element.cells:
                    if cell.label:
                        x = element.x + sum(element.columns[:cell.column])
                        y = element.y + sum(element.rows[:cell.row])
                        area = replace(element, x=x, y=y)
                        self.shape_writer.add_label_images(slide_shapes, cell.label, area)
            elif isinstance(element, ConnectorElement):
                line = add_connector(slide_shapes, element)
                if line is not None:
                    connectors.append((line, element))
                if element.jumps and len(tree) > count + 1:
                    self._add_group(slide_shapes, "connector-group", element.id, tree[count:])
            else:
                label = element.label
                if element.rotation:
                    x, y = rotate_with(label.x, label.y, label.w, label.h, 0.0, 0.0, element.rotation)
                    label = replace(label, x=x, y=y)
                box = add_text_box(slide_shapes, label, element.x, element.y, self.config)
                box.rotation = element.rotation
                if element.id:
                    box.name = f"drawio2pptx:text:{element.id}"
                self.shape_writer.add_label_images(slide_shapes, element.label, element, element.rotation)
            # Images move with their text, and the texts of a drawing with the shape
            has_parts = isinstance(element, ShapeElement) and bool(element.texts)
            has_parts |= isinstance(element, (ShapeElement, TextElement)) and has_images(element.label)
            if has_parts and len(tree) > count + 1:
                self._add_group(slide_shapes, "label-group", element.id, tree[count:])
            nodes = tree[count:]
            if element.description and nodes:
                next(nodes[0].iter(p("cNvPr"))).set("descr", element.description)
            if element.link:
                self._add_link(slide_shapes, element, nodes)

    @staticmethod
    def _add_group(
        slide_shapes: NumberedShapes, kind: str, element_id: Optional[str], nodes: List[ET._Element],
    ) -> None:
        """Put what was drawn for a group, or for an element with several parts, into a group of PowerPoint."""
        if not nodes:
            return
        group, _ = add_group(slide_shapes)
        if element_id:
            group.name = f"drawio2pptx:{kind}:{element_id}"
        group._element.extend(nodes)
        group._element.recalculate_extents()

    def _add_link(self, slide_shapes: NumberedShapes, element: Element, nodes: List[ET._Element]) -> None:
        """Link everything that was drawn for an element to its URL. Links to pages follow when all slides exist."""
        if element.link.startswith(_PAGE_LINK):
            self._page_links.append((slide_shapes.part, element, nodes))
            return
        if not is_web_link(element.link):
            if self.logger:
                self.logger.warning(f"Link '{element.link[:60]}' was left out", element.id)
            return
        relation = slide_shapes.part.relate_to(clean_text(element.link), RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
        self._set_link(nodes, {RELATION_ID: relation})

    def _link_pages(self, pages: List[Page], slides: list) -> None:
        """Add the links from shapes to other pages."""
        targets = {page.id: slide for page, slide in zip(pages, slides)}
        for part, element, nodes in self._page_links:
            target = targets.get(element.link[len(_PAGE_LINK):])
            if target is not None:
                relation = part.relate_to(target.part, RELATIONSHIP_TYPE.SLIDE)
                self._set_link(nodes, {RELATION_ID: relation, "action": "ppaction://hlinksldjump"})
            elif self.logger:
                self.logger.warning(f"Link '{element.link[:60]}' was left out", element.id)
        self._page_links = []

    @staticmethod
    def _set_link(nodes: List[ET._Element], attributes: Dict[str, str]) -> None:
        for node in nodes:
            for properties in node.iter(p("cNvPr")):
                if properties.getparent().tag != p("nvGrpSpPr"):
                    ET.SubElement(properties, a("hlinkClick"), attributes)
