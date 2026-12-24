"""
draw.io file loading and parsing module

Provides loading of .drawio/.xml/.mxfile files, page selection, layer extraction,
parsing of mxGraphModel → mxCell (vertex/edge), and style string parsing
"""
import base64
import html as html_module
import math
import re
import zlib
from pathlib import Path
from typing import List, Optional, Dict, Any
from urllib.parse import unquote
from lxml import etree as ET
from lxml import html as lxml_html
from pptx.dml.color import RGBColor  # type: ignore[import]

from ..model.intermediate import (
    ShapeElement, ConnectorElement, BaseElement, TextElement, PolygonElement,
    Transform, Style, TextParagraph, TextRun, ImageData
)
from ..logger import ConversionLogger
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..mapping.color import ColorParser
from ..mapping.text_map import html_to_paragraphs
from ..config import DEFAULT_SLIDE_SIZE_PX, SLIDE_MARGIN_PX, ConversionConfig, default_config
from ..geom.perimeter import Rect, anchor_point, perimeter_point
from ..geom.routing import End, elbow_bends, orthogonal_bends, relation_bends, tidy, waypoint_bends

# Where a line may break: at white space, and next to any Chinese, Japanese or Korean character
_LINE_BREAK_RE = re.compile("[\\s\u3000-\u30ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef\U00020000-\U0003ffff]")


def normalize_image_path(image_path: str) -> str:
    """
    Return the URL of an image that belongs to draw.io (img/...), and any other path unchanged.

    Other paths can be local files. They must never be sent to a server, because they can
    contain names of users and folders.
    """
    relative_path = image_path.lstrip("/")
    if relative_path.startswith("img/") and not image_path.startswith("//"):
        return f"https://app.diagrams.net/{relative_path}"
    return image_path


class StyleExtractor:
    """Extract style properties from mxCell elements"""
    
    # Mapping dictionary: draw.io shape type -> normalized shape type
    _SHAPE_TYPE_MAP: dict[str, str] = {
        # Basic shapes
        'rect': 'rectangle',
        'rectangle': 'rectangle',
        'square': 'rectangle',
        'ellipse': 'ellipse',
        'circle': 'ellipse',
        'line': 'line',
        # mxgraph.basic shapes
        'mxgraph.basic.pentagon': 'pentagon',
        'mxgraph.basic.octagon2': 'octagon',
        'mxgraph.basic.acute_triangle': 'isosceles_triangle',
        'mxgraph.basic.orthogonal_triangle': 'right_triangle',
        'mxgraph.basic.4_point_star_2': '4_point_star',
        'mxgraph.basic.star': '5_point_star',
        'mxgraph.basic.6_point_star': '6_point_star',
        'mxgraph.basic.8_point_star': '8_point_star',
        'mxgraph.basic.smiley': 'smiley',
        # mxgraph.flowchart shapes
        'mxgraph.flowchart.decision': 'decision',
        'mxgraph.flowchart.data': 'data',
        'mxgraph.flowchart.document': 'document',
        'mxgraph.flowchart.process': 'process',
        'mxgraph.flowchart.predefined_process': 'predefinedprocess',
        'mxgraph.flowchart.paper_tape': 'tape',
        'mxgraph.flowchart.manual_input': 'manualinput',
        'mxgraph.flowchart.extract': 'extract',
        'mxgraph.flowchart.merge_or_storage': 'merge',
        # mxgraph.bpmn shapes (gateways are typically diamond-shaped)
        'mxgraph.bpmn.shape': 'rhombus',
        # Arrows (as vertex shapes)
        'mxgraph.arrows2.arrow': 'right_arrow',
        # diagrams.net "Stylised Arrow" is closer to PPTX's notched block arrow than a plain right arrow.
        'mxgraph.arrows2.stylisedarrow': 'notched_right_arrow',
        # mxgraph.infographic: 3D shaded cube -> PowerPoint 3D box (cuboid)
        'mxgraph.infographic.shadedcube': 'cube',
    }
    
    # Font style bit flags: bit position -> attribute name
    _FONT_STYLE_BITS: dict[int, str] = {
        0: 'bold',
        1: 'italic',
        2: 'underline',
        3: 'strike',
    }
    
    def __init__(self, color_parser: Optional[ColorParser] = None, logger: Optional[ConversionLogger] = None):
        """
        Args:
            color_parser: ColorParser instance (creates new one if None)
            logger: ConversionLogger instance (optional)
        """
        self.color_parser = color_parser or ColorParser()
        self.logger = logger
    
    def extract_style_value(self, style_str: str, key: str) -> Optional[str]:
        """Extract value for specified key from style string"""
        if not style_str:
            return None
        for part in style_str.split(";"):
            if "=" in part:
                k, v = part.split("=", 1)
                if k.strip() == key:
                    return v.strip()
        return None

    def extract_style_values(self, style_str: str) -> Dict[str, str]:
        """Return all key=value entries of a style string."""
        entries = (part.split("=", 1) for part in (style_str or "").split(";") if "=" in part)
        return {key.strip(): value.strip() for key, value in entries}

    def is_text_style(self, style_str: str) -> bool:
        """Return True when the cell is a draw.io text shape."""
        if not style_str:
            return False
        parts = [p.strip().lower() for p in style_str.split(";") if p.strip()]
        if parts and parts[0] == "text":
            return True
        shape_type = self.extract_style_value(style_str, "shape")
        return bool(shape_type and shape_type.strip().lower() == "text")
    
    def is_group_style(self, style_str: str) -> bool:
        """Return True for draw.io's "group" style, which has no fill and no border by default."""
        return "group" in (part.strip() for part in (style_str or "").split(";"))

    def extract_style_float(self, style_str: str, key: str, default: Optional[float] = None) -> Optional[float]:
        """Extract float value from style string"""
        value_str = self.extract_style_value(style_str, key)
        if value_str:
            try:
                return float(value_str)
            except ValueError:
                pass
        return default
    
    def _parse_font_style(self, font_style_str: Optional[str]) -> dict[str, bool]:
        """
        Parse font style bit flags
        
        Args:
            font_style_str: Font style string (integer as string)
        
        Returns:
            Dictionary with 'bold', 'italic', 'underline', 'strike' keys
        """
        result = dict.fromkeys(self._FONT_STYLE_BITS.values(), False)
        if font_style_str:
            try:
                font_style_int = int(font_style_str) if font_style_str.isdigit() else 0
                for bit_pos, attr_name in self._FONT_STYLE_BITS.items():
                    if (font_style_int & (1 << bit_pos)) != 0:
                        result[attr_name] = True
            except (ValueError, TypeError):
                pass
        return result

    def _get_attr_or_style_value(self, cell: ET.Element, key: str) -> Optional[str]:
        """Get key from cell attribute or from style string. Returns None if missing."""
        val = cell.attrib.get(key)
        if val is not None:
            return val
        style = cell.attrib.get("style", "")
        return self.extract_style_value(style, key)

    def _parse_color_value(self, value: Optional[str], allow_default: bool = True) -> Optional[Any]:
        """
        Parse a color string to RGBColor, "default", or None.
        When allow_default is False, only "none" and parse are considered (no "default" string).
        """
        if not value:
            return None
        low = value.strip().lower()
        if low == "none":
            return None
        if allow_default and low in ("default", "auto"):
            return "default"
        return self.color_parser.parse(value.strip())

    def extract_fill_color(self, cell: ET.Element) -> Optional[Any]:
        """
        Extract fillColor. Returns RGBColor, "default", or None.
        """
        raw = self._get_attr_or_style_value(cell, "fillColor")
        result = self._parse_color_value(raw)
        if result is not None:
            return result
        if (raw or "").strip().lower() == "none":
            return None
        style = cell.attrib.get("style", "")
        try:
            if self.is_text_style(style) or self.is_group_style(style):
                return None
        except Exception as e:
            if self.logger:
                self.logger.debug(f"Failed to check text style for fill: {e}")
        try:
            if cell.attrib.get("vertex") == "1" and cell.attrib.get("edge") != "1":
                return "default"
        except Exception as e:
            if self.logger:
                self.logger.debug(f"Failed to check vertex attribute: {e}")
        return None

    def extract_gradient_color(self, cell: ET.Element) -> Optional[Any]:
        """Extract gradientColor. Returns RGBColor, "default", or None."""
        raw = self._get_attr_or_style_value(cell, "gradientColor")
        return self._parse_color_value(raw)

    def extract_gradient_direction(self, cell: ET.Element) -> Optional[str]:
        """Extract gradientDirection (e.g., north/south/east/west)"""
        style = cell.attrib.get("style", "")
        if not style:
            return None
        value = self.extract_style_value(style, "gradientDirection")
        return value.strip() if value else None

    def extract_swimlane_fill_color(self, cell: ET.Element) -> Optional[Any]:
        """Extract swimlaneFillColor (body area fill). Returns RGBColor, "default", or None."""
        raw = self.extract_style_value(cell.attrib.get("style", ""), "swimlaneFillColor")
        return self._parse_color_value(raw) if raw else None

    def extract_stroke_color(self, cell: ET.Element) -> Optional[RGBColor]:
        """Extract strokeColor. Returns RGBColor or None."""
        return self._parse_color_value(self._get_attr_or_style_value(cell, "strokeColor"), allow_default=False)

    def extract_no_stroke(self, cell: ET.Element) -> bool:
        """Detect strokeColor=none, set on the cell or implied by the group style."""
        raw = self._get_attr_or_style_value(cell, "strokeColor")
        if not raw and self.is_group_style(cell.attrib.get("style", "")):
            return True
        return raw is not None and raw.strip().lower() == "none"

    def extract_font_color(self, cell: ET.Element) -> Optional[RGBColor]:
        """Extract fontColor (also checks inside HTML tags)."""
        raw = self._get_attr_or_style_value(cell, "fontColor")
        if raw:
            parsed = self.color_parser.parse(raw)
            if parsed:
                return parsed
        # Get from style attribute in HTML tags (for Square/Circle support)
        value = cell.attrib.get("value", "")
        if value and "<font" in value:
            try:
                wrapped = f"<div>{value}</div>"
                parsed = lxml_html.fromstring(wrapped)
                font_tags = parsed.findall(".//font")
                for font_tag in font_tags:
                    font_style = font_tag.get("style", "")
                    if font_style and "color:" in font_style:
                        color_match = re.search(r'color:\s*([^;]+)', font_style)
                        if color_match:
                            color_value = color_match.group(1).strip()
                            parsed_color = self.color_parser.parse(color_value)
                            if parsed_color:
                                return parsed_color
            except Exception as e:
                if self.logger:
                    self.logger.debug(f"Failed to parse font color from HTML: {e}")
        
        return None

    def extract_label_background_color(self, cell: ET.Element) -> Optional[RGBColor]:
        """Extract labelBackgroundColor (draw.io label background color; equivalent to highlight)."""
        return self._parse_color_value(self._get_attr_or_style_value(cell, "labelBackgroundColor"), allow_default=False)

    def extract_shadow(self, cell: ET.Element, mgm_root: Optional[ET.Element]) -> bool:
        """Extract shadow setting."""
        val = self._get_attr_or_style_value(cell, "shadow")
        if val is not None and val.strip() == "1":
            return True
        if mgm_root is not None:
            mgm_shadow = mgm_root.attrib.get("shadow")
            if mgm_shadow == "1":
                return True
        
        return False
    
    def extract_shape_type(self, cell: ET.Element) -> str:
        """Extract and normalize shape type"""
        style = cell.attrib.get("style", "")

        # Prefer explicit "shape=..." when present.
        # draw.io sometimes emits e.g. "ellipse;shape=cloud;..." where the first token is generic.
        shape_type = self.extract_style_value(style, "shape")
        if shape_type:
            shape_type = shape_type.lower()
            if shape_type == "swimlane":
                return "swimlane"
            # draw.io flowchart: "Predefined process" is often represented as shape=process with backgroundOutline=1.
            # Map it to a dedicated pseudo-type so we can use PowerPoint's predefined-process shape.
            if shape_type == "process":
                try:
                    bg_outline = self.extract_style_value(style, "backgroundOutline")
                    if (bg_outline or "").strip() == "1":
                        return "predefinedprocess"
                    # Some diagrams.net exports omit backgroundOutline for predefined process,
                    # but keep a non-zero "size" parameter. Treat it as predefined process
                    # to better match the expected appearance in PowerPoint.
                    size_value = self.extract_style_value(style, "size")
                    if size_value is not None:
                        try:
                            if float(size_value) > 0:
                                return "predefinedprocess"
                        except ValueError:
                            pass
                except Exception as e:
                    if self.logger:
                        self.logger.debug(f"Failed to check backgroundOutline: {e}")
            # Use dictionary mapping
            normalized = self._SHAPE_TYPE_MAP.get(shape_type)
            if normalized:
                return normalized
            # Keep rhombus/parallelogram/cloud/trapezoid/etc. as-is.
            return shape_type

        if style:
            parts = style.split(";")
            first_part = (parts[0].strip().lower() if parts else "")
            if first_part == "swimlane":
                return "swimlane"
            # Use dictionary mapping
            normalized = self._SHAPE_TYPE_MAP.get(first_part)
            if normalized:
                return normalized
            # Keep rhombus/process as-is (process not in _SHAPE_TYPE_MAP key; value is mxgraph.flowchart.process)
            if first_part == "rhombus":
                return "rhombus"
            if first_part == "process":
                return "process"
            # Other shapes that draw.io can name without "shape=".
            if first_part in ("triangle", "hexagon", "cloud", "cylinder", "actor", "doubleellipse"):
                return first_part

        return "rectangle"


class DrawIOLoader:
    """draw.io file loading and parsing"""
    
    def __init__(self, logger: Optional[ConversionLogger] = None, config: Optional[ConversionConfig] = None):
        """
        Args:
            logger: ConversionLogger instance
            config: ConversionConfig instance (uses default_config if None)
        """
        self.config = config or default_config
        self.logger = logger
        self.color_parser = ColorParser()
        self.style_extractor = StyleExtractor(self.color_parser, logger)
    
    def load_file(self, path: Path) -> List[ET.Element]:
        """
        Load draw.io file and return list of diagrams
        
        Args:
            path: File path
        
        Returns:
            List of mxGraphModel elements (corresponding to each diagram)
        """
        tree = ET.parse(path)
        root = tree.getroot()
        
        diagrams = []
        # Process <diagram> elements
        for d in root.findall(".//diagram"):
            mgm = d.find(".//mxGraphModel")
            if mgm is None and (d.text or "").strip():
                mgm = self._parse_page_text(d.text.strip())
                if mgm is None:
                    if self.logger:
                        self.logger.warning(f"Page '{d.get('name') or len(diagrams) + 1}' could not be read")
                    # Keep an empty page, so that the other pages keep their numbers
                    mgm = ET.Element("mxGraphModel")
            if mgm is not None:
                diagrams.append(mgm)
        
        # If <diagram> tag is not present
        if not diagrams:
            mgm_global = root.find(".//mxGraphModel")
            if mgm_global is not None:
                diagrams.append(mgm_global)
            else:
                diagrams.append(root)
        
        for diagram in diagrams:
            self._unwrap_objects(diagram)
            self._remove_hidden_cells(diagram)
        return diagrams

    @staticmethod
    def _unwrap_objects(mgm_root: ET.Element) -> None:
        """
        Copy id, label and link to the cell of shapes with a link, tooltip or custom data.
        draw.io stores these as <UserObject id="…" label="…"><mxCell …/></UserObject>.
        """
        for wrapper in mgm_root.iter("UserObject", "object"):
            cell = wrapper.find("mxCell")
            if cell is not None:
                cell.set("id", wrapper.get("id", ""))
                cell.set("value", wrapper.get("label", ""))
                if wrapper.get("link"):
                    cell.set("link", wrapper.get("link"))

    @staticmethod
    def _remove_hidden_cells(mgm_root: ET.Element) -> None:
        """Remove hidden layers and shapes, their contents, and the connectors attached to them."""
        cells = list(mgm_root.iter("mxCell"))
        hidden = {cell.get("id") for cell in cells if cell.get("visible") == "0"}
        if not hidden:
            return
        found = True
        while found:
            found = {
                cell.get("id") for cell in cells
                if any(cell.get(key) in hidden for key in ("parent", "source", "target"))
            } - hidden
            hidden |= found
        for cell in cells:
            if cell.get("id") in hidden:
                cell.getparent().remove(cell)
    
    def _parse_page_text(self, text: str) -> Optional[ET.Element]:
        """
        Read a page stored as text: plain XML, or compressed XML (raw deflate of URL-encoded
        XML in Base64), which draw.io writes when "Compressed" is on. Returns None if unreadable.
        """
        try:
            if text.startswith("&lt;"):
                text = html_module.unescape(text)
            if not text.startswith("<"):
                text = unquote(zlib.decompress(base64.b64decode(text), -15).decode("utf-8"))
            page = ET.fromstring(text)
        except (ValueError, zlib.error, ET.ParseError) as e:
            if self.logger:
                self.logger.debug(f"Failed to read page: {e}")
            return None
        if page.tag == "mxGraphModel":
            return page
        nested = page.find(".//mxGraphModel")
        return page if nested is None else nested
    
    def extract_page_size(self, mgm_root: ET.Element) -> tuple:
        """
        Extract page size
        
        Returns:
            (width, height) tuple (px), or (None, None)
        """
        page_width = mgm_root.attrib.get("pageWidth")
        page_height = mgm_root.attrib.get("pageHeight")
        page_scale_str = mgm_root.attrib.get("pageScale") or mgm_root.attrib.get("scale")
        page_scale = 1.0
        if page_scale_str:
            try:
                page_scale = float(page_scale_str)
                if page_scale <= 0:
                    page_scale = 1.0
            except ValueError:
                page_scale = 1.0
        
        if page_width and page_height:
            try:
                width = float(page_width)
                height = float(page_height)
                # diagrams.net stores pageWidth/pageHeight in "page units" and uses pageScale
                # to derive the effective canvas size. Without this, diagrams authored with
                # pageScale != 1 can appear shifted/clipped in PowerPoint.
                return (width * page_scale, height * page_scale)
            except ValueError:
                pass
        
        return (None, None)
    
    def _build_cell_index_and_draw_order(
        self, mgm_root: ET.Element
    ) -> tuple[List[ET.Element], Dict[str, ET.Element], Dict[str, int], Dict[str, List[str]], set, Dict[str, int]]:
        """
        Build cell index, parent->children map, container set, and z-order from mxGraphModel.
        Returns (cells, cell_by_id, document_order, children_by_parent, container_vertex_ids, cell_order).
        """
        cells = list(mgm_root.findall(".//mxCell"))
        cell_by_id: Dict[str, ET.Element] = {}
        document_order: Dict[str, int] = {}
        children_by_parent: Dict[str, List[str]] = {}
        for idx, cell in enumerate(cells):
            cid = cell.attrib.get("id")
            if cid is None:
                continue
            if cid not in cell_by_id:
                cell_by_id[cid] = cell
            if cid not in document_order:
                document_order[cid] = idx
            parent_id = cell.attrib.get("parent")
            if parent_id:
                children_by_parent.setdefault(parent_id, []).append(cid)
        parent_ids = {cell.attrib.get("parent") for cell in cells if cell.attrib.get("parent") and cell.attrib.get("parent") not in ("0", "1")}
        container_vertex_ids: set = set()
        # 1) Structural containers: cells that are parents of other vertex/edge cells.
        for pid in parent_ids:
            pcell = cell_by_id.get(pid)
            if pcell is None:
                continue
            if pcell.attrib.get("vertex") == "1" and pcell.attrib.get("edge") != "1":
                container_vertex_ids.add(pid)
        # 2) Style-based containers: vertex cells with style container=1 (e.g. dashed boundary boxes
        #    that visually act as containers but may not be XML parents of their contents).
        for cell in cells:
            cid = cell.attrib.get("id")
            if not cid or cid in container_vertex_ids:
                continue
            if cell.attrib.get("vertex") == "1" and cell.attrib.get("edge") != "1":
                style_str = cell.attrib.get("style", "")
                try:
                    container_flag = self.style_extractor.extract_style_value(style_str, "container")
                except Exception:
                    container_flag = None
                if container_flag and container_flag.strip() == "1":
                    container_vertex_ids.add(cid)
        draw_order_ids: List[str] = []
        visited: set[str] = set()

        def _append_draw_order(parent_id: str) -> None:
            for cid in children_by_parent.get(parent_id, []):
                if cid in visited:
                    continue
                visited.add(cid)
                cell = cell_by_id.get(cid)
                if cell is None:
                    continue
                if cell.attrib.get("vertex") == "1" or cell.attrib.get("edge") == "1":
                    draw_order_ids.append(cid)
                _append_draw_order(cid)

        if "0" in children_by_parent:
            _append_draw_order("0")
        elif "1" in children_by_parent:
            _append_draw_order("1")
        if not draw_order_ids:
            for cid, _ in sorted(document_order.items(), key=lambda x: x[1]):
                cell = cell_by_id.get(cid)
                if cell is None:
                    continue
                if cell.attrib.get("vertex") == "1" or cell.attrib.get("edge") == "1":
                    draw_order_ids.append(cid)
        cell_order: Dict[str, int] = {cid: idx for idx, cid in enumerate(draw_order_ids)}
        return (cells, cell_by_id, document_order, children_by_parent, container_vertex_ids, cell_order)

    def extract_elements(self, mgm_root: ET.Element) -> List[BaseElement]:
        """
        Extract elements from mxGraphModel and convert to intermediate model.
        Preserves draw.io stacking order via z_index; shapes are extracted first for connector routing.
        """
        elements: List[BaseElement] = []
        cells, cell_by_id, _document_order, _children_by_parent, container_vertex_ids, cell_order = self._build_cell_index_and_draw_order(mgm_root)

        # First extract shapes
        shapes_dict = {}
        for cell in cells:
            if cell.attrib.get("vertex") == "1":
                shape = self._extract_shape(cell, mgm_root)
                if shape:
                    try:
                        if shape.id is not None:
                            shape.z_index = cell_order.get(shape.id, 0)
                            # Containers should stay behind their contents and connectors.
                            if shape.id in container_vertex_ids:
                                shape.z_index -= 100000
                    except Exception as e:
                        if self.logger:
                            self.logger.debug(f"Failed to set z_index for shape {shape.id}: {e}")
                    elements.append(shape)
                    if shape.id:
                        shapes_dict[shape.id] = shape
        
        # Then extract edges
        for cell in cells:
            if cell.attrib.get("edge") == "1":
                connector, labels = self._extract_connector(cell, mgm_root, shapes_dict)
                if connector:
                    connector.link = cell.get("link")
                    connector.curved = connector.edge_style == "curved" or (
                        self.style_extractor.extract_style_value(cell.get("style", ""), "curved") == "1"
                    )
                    try:
                        if connector.id is not None:
                            connector.z_index = cell_order.get(connector.id, 0)
                    except Exception as e:
                        if self.logger:
                            self.logger.debug(f"Failed to set z_index for connector {connector.id}: {e}")
                    elements.append(connector)
                    if labels:
                        for label in labels:
                            # Keep label above the connector line.
                            label.z_index = connector.z_index
                            elements.append(label)
        
        self._move_onto_page(elements, mgm_root)

        # Sort by Z-order
        elements.sort(key=lambda e: e.z_index)
        
        return elements

    def extract_slide_size(self, mgm_root: ET.Element, elements: List[BaseElement]) -> tuple:
        """
        Size of the slide for the elements of a page: the page, or more if the diagram is larger.

        Returns:
            (width, height) tuple (px), or (None, None) if the default slide is fine
        """
        page_size = self.extract_page_size(mgm_root)
        bounds = self._get_elements_bounds(elements)
        if bounds is None:
            return page_size
        width, height = page_size if page_size[0] and page_size[1] else DEFAULT_SLIDE_SIZE_PX
        # Lines and rounding may touch the edge
        fits_x, fits_y = bounds[2] <= width + 1, bounds[3] <= height + 1
        if fits_x and fits_y:
            return page_size
        return (
            width if fits_x else bounds[2] + SLIDE_MARGIN_PX,
            height if fits_y else bounds[3] + SLIDE_MARGIN_PX,
        )

    def _move_onto_page(self, elements: List[BaseElement], mgm_root: ET.Element) -> None:
        """Move a diagram that is off the page, or continues past its left or top edge."""
        page_width, page_height = self.extract_page_size(mgm_root)
        bounds = self._get_elements_bounds(elements)
        if bounds is None:
            return
        if not page_width or not page_height:
            page_width, page_height = DEFAULT_SLIDE_SIZE_PX

        min_x, min_y, max_x, max_y = bounds
        off_page = max_x < 0 or max_y < 0 or min_x > page_width or min_y > page_height

        def offset(low: float, high: float, page: float) -> float:
            if not off_page and low >= -1:
                return 0.0
            if high - low > page:
                return SLIDE_MARGIN_PX - low  # the slide grows, see extract_slide_size
            return (page - (high - low)) / 2.0 - low if off_page else -low

        self._apply_translation(
            elements, offset(min_x, max_x, page_width), offset(min_y, max_y, page_height)
        )

    def _get_elements_bounds(self, elements: List[BaseElement]) -> Optional[tuple[float, float, float, float]]:
        """Compute bounding box for a list of elements."""
        min_x = float("inf")
        min_y = float("inf")
        max_x = float("-inf")
        max_y = float("-inf")

        for element in elements:
            bounds = self._get_element_bounds(element)
            if bounds is None:
                continue
            e_min_x, e_min_y, e_max_x, e_max_y = bounds
            min_x = min(min_x, e_min_x)
            min_y = min(min_y, e_min_y)
            max_x = max(max_x, e_max_x)
            max_y = max(max_y, e_max_y)

        if min_x == float("inf"):
            return None

        return (min_x, min_y, max_x, max_y)

    def _get_element_bounds(self, element: BaseElement) -> Optional[tuple[float, float, float, float]]:
        """Get bounding box for a single element."""
        if isinstance(element, (ConnectorElement, PolygonElement)) and element.points:
            xs = [p[0] for p in element.points]
            ys = [p[1] for p in element.points]
            return (min(xs), min(ys), max(xs), max(ys))
        if isinstance(element, ShapeElement) and (element.w <= 0 or element.h <= 0):
            return None  # not drawn

        x0, y0 = element.x, element.y
        x1, y1 = x0 + element.w, y0 + element.h
        if isinstance(element, ShapeElement) and element.text and element.label_side != (0, 0):
            # Include the label. It is next to the shape and can be larger than it.
            (side_x, side_y), (width, height) = element.label_side, self._estimate_text_box_size(element.text)
            if element.style.word_wrap:
                width = element.w
            center_x = x0 + element.w / 2 + side_x * (element.w + width) / 2
            center_y = y0 + element.h / 2 + side_y * (element.h + height) / 2
            x0, x1 = min(x0, center_x - width / 2), max(x1, center_x + width / 2)
            y0, y1 = min(y0, center_y - height / 2), max(y1, center_y + height / 2)
        return (min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))

    def _apply_translation(self, elements: List[BaseElement], dx: float, dy: float) -> None:
        """Apply translation to element coordinates and point lists."""
        if dx == 0 and dy == 0:
            return

        for element in elements:
            element.x += dx
            element.y += dy
            if isinstance(element, (ConnectorElement, PolygonElement)) and element.points:
                element.points = [(x + dx, y + dy) for x, y in element.points]
    
    @staticmethod
    def _find_cell(cell_id: Optional[str], mgm_root: ET.Element) -> Optional[ET.Element]:
        return next((cell for cell in mgm_root.iter("mxCell") if cell.get("id") == cell_id), None)

    def _get_parent_coordinates(self, parent_id: Optional[str], mgm_root: ET.Element) -> tuple[float, float]:
        """Absolute position of the parent of a cell. The layers ("0" and "1") are at the origin."""
        if not parent_id or parent_id in ("0", "1"):
            return (0.0, 0.0)
        parent_cell = self._find_cell(parent_id, mgm_root)
        rect = self._parse_geometry_from_cell(parent_cell) if parent_cell is not None else None
        if rect is None:
            return (0.0, 0.0)
        return self._get_absolute_position(parent_cell, rect[0], rect[1], mgm_root)

    def _get_absolute_position(
        self, cell: ET.Element, x: float, y: float, mgm_root: ET.Element
    ) -> tuple[float, float]:
        """
        Absolute position of a cell from the x and y of its geometry.

        These count from the parent in px or, if the geometry is relative, as fractions of the
        parent's size plus an offset in px. (Labels of connectors are placed along the line instead.)
        """
        parent_id = cell.get("parent")
        parent_x, parent_y = self._get_parent_coordinates(parent_id, mgm_root)
        geometry = cell.find("mxGeometry")
        parent = self._find_cell(parent_id, mgm_root)
        if geometry is not None and geometry.get("relative") == "1" and parent is not None and parent.get("edge") != "1":
            _, _, width, height = self._parse_geometry_from_cell(parent) or (0.0, 0.0, 0.0, 0.0)
            offset = geometry.find('mxPoint[@as="offset"]')
            offset_x, offset_y = (
                float(offset.get(key) or 0) if offset is not None else 0.0 for key in ("x", "y")
            )
            x, y = x * width + offset_x, y * height + offset_y
        return (parent_x + x, parent_y + y)

    def _parse_geometry_from_cell(self, cell: ET.Element) -> Optional[tuple[float, float, float, float]]:
        """Parse (x, y, width, height) from mxGeometry. Returns None if missing or invalid."""
        geo = cell.find(".//mxGeometry")
        if geo is None:
            return None
        try:
            x = float(geo.attrib.get("x", "0") or 0)
            y = float(geo.attrib.get("y", "0") or 0)
            w = float(geo.attrib.get("width", "0") or 0)
            h = float(geo.attrib.get("height", "0") or 0)
            return (x, y, w, h)
        except ValueError:
            return None

    def _build_shape_transform(self, style_str: str, shape_type: Optional[str]) -> Transform:
        """Build Transform (rotation, flip_h, flip_v) from style and shape type (arrow direction folded in)."""
        try:
            rotation = float(self.style_extractor.extract_style_float(style_str, "rotation", 0.0) or 0.0)
        except Exception:
            rotation = 0.0
        flip_h = (self.style_extractor.extract_style_value(style_str, "flipH") or "").strip() == "1"
        flip_v = (self.style_extractor.extract_style_value(style_str, "flipV") or "").strip() == "1"
        if shape_type in ("right_arrow", "notched_right_arrow"):
            direction = (self.style_extractor.extract_style_value(style_str, "direction") or "").strip().lower()
            if direction:
                dir_to_angle = {"north": 270.0, "south": 90.0, "east": 0.0, "west": 180.0}
                if direction in dir_to_angle:
                    rotation = dir_to_angle[direction]
                    if flip_v:
                        rotation = (rotation + 180.0) % 360.0
                    if flip_h:
                        rotation = (rotation + 180.0) % 360.0
                    flip_h = False
                    flip_v = False
        return Transform(rotation=rotation, flip_h=flip_h, flip_v=flip_v)

    def _extract_word_wrap_from_style(self, style_str: str) -> bool:
        """Extract word wrap from whiteSpace style. wrap -> True, nowrap/unspecified -> False."""
        white_space = self.style_extractor.extract_style_value(style_str, "whiteSpace")
        if white_space is None:
            return False
        ws = white_space.lower().strip()
        return ws == "wrap"

    def _extract_image_data(self, style_str: str) -> Optional[ImageData]:
        """
        Extract image data from style string
        
        Args:
            style_str: Style string from draw.io cell
        
        Returns:
            ImageData object if image is found, None otherwise
        """
        if not style_str:
            return None
        
        # Extract image attribute from style
        image_path = self.style_extractor.extract_style_value(style_str, "image")
        if not image_path:
            return None
        
        # Normalize image path (convert relative paths to full URLs)
        normalized_path = normalize_image_path(image_path)
        
        if self.logger:
            self.logger.debug(f"Extracted image path: {image_path} -> normalized: {normalized_path}")
        
        # Check if it's a data URI
        if normalized_path.startswith('data:'):
            return ImageData(data_uri=normalized_path)
        
        # Otherwise, it's a file path (URL)
        return ImageData(file_path=normalized_path)

    def _build_style_for_shape_cell(
        self, cell: ET.Element, mgm_root: ET.Element, w: float, h: float, word_wrap: bool
    ) -> Style:
        """Build Style for a shape from cell attributes. word_wrap is passed after caller's heuristic."""
        style_str = cell.attrib.get("style", "") or ""
        fill_color = self.style_extractor.extract_fill_color(cell)
        gradient_color = self.style_extractor.extract_gradient_color(cell)
        gradient_direction = self.style_extractor.extract_gradient_direction(cell)
        stroke_color = self.style_extractor.extract_stroke_color(cell)
        label_bg_color = self.style_extractor.extract_label_background_color(cell)
        has_shadow = self.style_extractor.extract_shadow(cell, mgm_root)

        original_shape = self.style_extractor.extract_style_value(style_str, "shape")
        bpmn_symbol = None
        if original_shape and "mxgraph.bpmn.shape" in original_shape.lower():
            bpmn_symbol = self.style_extractor.extract_style_value(style_str, "symbol")

        shape_type = self.style_extractor.extract_shape_type(cell)
        stroke_width = self.style_extractor.extract_style_float(style_str, "strokeWidth", 1.0)
        is_text_style = self.style_extractor.is_text_style(style_str)
        no_stroke = is_text_style or self.style_extractor.extract_no_stroke(cell)

        overflow_value = self.style_extractor.extract_style_value(style_str, "overflow")
        clip_text = (overflow_value or "").strip().lower() == "hidden"
        
        # Extract rounded attribute (corner radius)
        # draw.io: rounded=1 enables corner radius, rounded=0 disables it
        corner_radius = None
        rounded_str = self.style_extractor.extract_style_value(style_str, "rounded")
        if rounded_str and rounded_str.strip() == "1":
            # Calculate default corner radius (approximately 10% of min dimension)
            if min(w, h) > 0:
                corner_radius = min(w, h) * 0.1
        
        # Extract step size (draw.io style: size) for step shapes
        step_size = None
        try:
            if shape_type and shape_type.lower() == "step":
                step_size = self.style_extractor.extract_style_float(style_str, "size")
        except Exception as e:
            if self.logger:
                self.logger.debug(f"Failed to extract step size: {e}")

        def position(key: str) -> Optional[str]:
            value = self.style_extractor.extract_style_value(style_str, key)
            return value.strip().lower() if value else None

        # Extract dashed style for vertex shapes (e.g. containers/boundaries).
        # draw.io style key "dashed":
        #   - "1" / "true" → standard dashed line
        #   - other values (e.g. "dash", "dotted", "dashDot") → named dash pattern
        dash_pattern = None
        dashed_value = self.style_extractor.extract_style_value(style_str, "dashed")
        if dashed_value:
            dash_pattern = "dashed" if dashed_value in ("1", "true") else dashed_value

        style = Style(
            fill=fill_color,
            gradient_color=gradient_color,
            gradient_direction=gradient_direction,
            stroke=stroke_color,
            stroke_width=stroke_width,
            dash=dash_pattern,
            **self._extract_opacity(style_str),
            corner_radius=corner_radius,
            label_background_color=label_bg_color,
            has_shadow=has_shadow,
            word_wrap=word_wrap,
            clip_text=clip_text,
            no_stroke=no_stroke,
            bpmn_symbol=bpmn_symbol,
            step_size_px=step_size,
            label_position=position("labelPosition"),
            vertical_label_position=position("verticalLabelPosition"),
        )

        try:
            if shape_type and shape_type.lower() == "swimlane":
                style.is_swimlane = True
                start_size = self.style_extractor.extract_style_float(style_str, "startSize", 0.0)
                style.swimlane_start_size = float(start_size or 0.0)
                horizontal_str = self.style_extractor.extract_style_value(style_str, "horizontal")
                style.swimlane_horizontal = horizontal_str is None or horizontal_str.strip() == "1"
                swimlane_line_str = self.style_extractor.extract_style_value(style_str, "swimlaneLine")
                style.swimlane_line = swimlane_line_str is None or swimlane_line_str.strip() != "0"
                style.swimlane_fill_color = self.style_extractor.extract_swimlane_fill_color(cell)
        except Exception as e:
            if self.logger:
                self.logger.debug(f"Failed to extract swimlane metadata: {e}")

        return style

    def _extract_shape(self, cell: ET.Element, mgm_root: ET.Element) -> Optional[ShapeElement]:
        """Extract a shape from an mxCell vertex."""
        geo_rect = self._parse_geometry_from_cell(cell)
        if geo_rect is None:
            return None
        x, y, w, h = geo_rect
        x, y = self._get_absolute_position(cell, x, y, mgm_root)

        shape_id = cell.attrib.get("id")
        text_raw = cell.attrib.get("value", "") or ""
        style_str = cell.attrib.get("style", "") or ""
        shape_type = self.style_extractor.extract_shape_type(cell)
        font_color = self.style_extractor.extract_font_color(cell)

        transform = self._build_shape_transform(style_str, shape_type)
        word_wrap = self._extract_word_wrap_from_style(style_str)
        text_paragraphs = self._extract_text(text_raw, font_color, style_str)

        # A label of single words stays on one line, because PowerPoint would break within a long word
        if word_wrap and text_paragraphs:
            word_wrap = any(
                _LINE_BREAK_RE.search("".join(run.text or "" for run in paragraph.runs or []))
                for paragraph in text_paragraphs
            )

        style = self._build_style_for_shape_cell(cell, mgm_root, w, h, word_wrap)
        style_values = self.style_extractor.extract_style_values(style_str)
        style.container_text_padding = (
            (shape_type or "").startswith("mxgraph.aws4.group")
            or style_values.get("verticalAlign", "").lower() == "top"
        )
        
        # Extract image data
        image_data = self._extract_image_data(style_str)
        
        shape = ShapeElement(
            id=shape_id,
            x=x,
            y=y,
            w=w,
            h=h,
            shape_type=shape_type,
            text=text_paragraphs,
            style=style,
            transform=transform,
            z_index=0,
            image=image_data,
            style_values=style_values,
            link=cell.get("link"),
        )
        return shape

    def _parse_connector_edge_style(self, style_str: str) -> tuple[str, bool]:
        """Parse edgeStyle from connector style string. Returns (edge_style, is_elbow_edge)."""
        edge_style = "straight"
        edge_style_str = self.style_extractor.extract_style_value(style_str, "edgeStyle")
        edge_style_lower = edge_style_str.lower() if edge_style_str else ""
        is_elbow_edge = False
        if edge_style_str:
            if "orthogonal" in edge_style_lower or "elbow" in edge_style_lower:
                edge_style = "orthogonal"
            elif "curved" in edge_style_lower:
                edge_style = "curved"
        if "elbow" in edge_style_lower:
            is_elbow_edge = True
        return (edge_style, is_elbow_edge)

    def _extract_opacity(self, style_str: str) -> Dict[str, float]:
        """Extract the opacity fields of Style (draw.io uses percent)."""
        opacity, fill, stroke = (
            min(max(self.style_extractor.extract_style_float(style_str, key, 100.0) / 100, 0.0), 1.0)
            for key in ("opacity", "fillOpacity", "strokeOpacity")
        )
        return {"fill_opacity": opacity * fill, "stroke_opacity": opacity * stroke, "image_opacity": opacity}

    def _build_connector_style(self, cell: ET.Element, mgm_root: ET.Element, style_str: str) -> Style:
        """Build Style for a connector from cell and mgm_root (stroke, arrows, dash, shadow)."""
        stroke_color = self.style_extractor.extract_stroke_color(cell)
        stroke_width = self.style_extractor.extract_style_float(style_str, "strokeWidth", 1.0)
        has_shadow = self.style_extractor.extract_shadow(cell, mgm_root)
        start_arrow = self.style_extractor.extract_style_value(style_str, "startArrow")
        end_arrow = self.style_extractor.extract_style_value(style_str, "endArrow")
        start_fill = self.style_extractor.extract_style_value(style_str, "startFill") != "0"
        end_fill = self.style_extractor.extract_style_value(style_str, "endFill") != "0"
        start_size = self.style_extractor.extract_style_float(style_str, "startSize", None)
        end_size = self.style_extractor.extract_style_float(style_str, "endSize", None)
        dash_pattern = None
        dashed_value = self.style_extractor.extract_style_value(style_str, "dashed")
        if dashed_value:
            dash_pattern = "dashed" if dashed_value in ("1", "true") else dashed_value
        if end_arrow is None and mgm_root is not None and mgm_root.attrib.get("arrows") == "1":
            end_arrow = "classic"
        return Style(
            stroke=stroke_color,
            stroke_width=stroke_width,
            dash=dash_pattern,
            arrow_start=start_arrow,
            arrow_end=end_arrow,
            arrow_start_fill=start_fill,
            arrow_end_fill=end_fill,
            arrow_start_size_px=start_size,
            arrow_end_size_px=end_size,
            has_shadow=has_shadow,
            **self._extract_opacity(style_str),
        )

    def _parse_connector_geometry(
        self, cell: ET.Element, mgm_root: ET.Element
    ) -> tuple[List[tuple], Optional[tuple], Optional[tuple]]:
        """
        Parse connector mxGeometry: waypoints, sourcePoint, targetPoint.
        Returns (points_raw, source_point, target_point) in absolute coordinates.
        """
        points_raw: List[tuple] = []
        points_raw_offset_flags: List[bool] = []
        source_point: Optional[tuple] = None
        target_point: Optional[tuple] = None
        geo = cell.find(".//mxGeometry")
        if geo is None:
            return (points_raw, source_point, target_point)
        
        # First, parse sourcePoint and targetPoint (these can exist alongside Array[@as="points"])
        for point_elem in geo.findall("./mxPoint"):
            role = (point_elem.attrib.get("as") or "").strip()
            if role == "sourcePoint":
                px = float(point_elem.attrib.get("x", "0") or 0)
                py = float(point_elem.attrib.get("y", "0") or 0)
                source_point = (px, py)
                continue
            if role == "targetPoint":
                px = float(point_elem.attrib.get("x", "0") or 0)
                py = float(point_elem.attrib.get("y", "0") or 0)
                target_point = (px, py)
                continue
        
        # Then parse waypoints (Array[@as="points"] or individual mxPoint elements)
        array_elem = geo.find('./Array[@as="points"]')
        if array_elem is not None:
            for point_elem in array_elem.findall("./mxPoint"):
                px = float(point_elem.attrib.get("x", "0") or 0)
                py = float(point_elem.attrib.get("y", "0") or 0)
                points_raw.append((px, py))
                points_raw_offset_flags.append(False)
        else:
            for point_elem in geo.findall("./mxPoint"):
                role = (point_elem.attrib.get("as") or "").strip()
                if role in ("sourcePoint", "targetPoint", "offset"):
                    continue
                px = float(point_elem.attrib.get("x", "0") or 0)
                py = float(point_elem.attrib.get("y", "0") or 0)
                points_raw.append((px, py))
                points_raw_offset_flags.append(False)
        parent_id = cell.attrib.get("parent")
        if parent_id and parent_id not in ("0", "1") and (points_raw or source_point or target_point):
            parent_x, parent_y = self._get_parent_coordinates(parent_id, mgm_root)
            if points_raw_offset_flags and len(points_raw_offset_flags) == len(points_raw):
                points_raw = [
                    (px + parent_x, py + parent_y) if not is_off else (px, py)
                    for (px, py), is_off in zip(points_raw, points_raw_offset_flags)
                ]
            else:
                points_raw = [(px + parent_x, py + parent_y) for px, py in points_raw]
            if source_point:
                source_point = (source_point[0] + parent_x, source_point[1] + parent_y)
            if target_point:
                target_point = (target_point[0] + parent_x, target_point[1] + parent_y)
        return (points_raw, source_point, target_point)

    def _resolve_connector_points(
        self,
        source: Optional[ShapeElement],
        target: Optional[ShapeElement],
        waypoints: List[tuple],
        source_point: Optional[tuple],
        target_point: Optional[tuple],
        style_str: str,
    ) -> List[tuple]:
        """
        The path of a connector as draw.io draws it. An end without a shape stays at its point.

        First come the ends that are fixed, then the bends, and last the ends that are free to
        move along the outline of their shape, because these depend on the bends.
        """
        values = self.style_extractor.extract_style_values(style_str)

        def number(key: str, default: Optional[float] = None) -> Optional[float]:
            return self.style_extractor.extract_style_float(style_str, key, default)

        fixed: List[Optional[tuple]] = []
        for shape, point, name in ((source, source_point, "exit"), (target, target_point, "entry")):
            rel_x, rel_y = number(f"{name}X"), number(f"{name}Y")
            if shape is None:
                fixed.append(point)
            elif rel_x is None or rel_y is None:
                fixed.append(None)
            else:
                fixed.append(anchor_point(
                    shape, rel_x, rel_y, number(f"{name}Dx", 0.0), number(f"{name}Dy", 0.0),
                    on_outline=values.get(f"{name}Perimeter") != "0",
                ))
        ends = [
            End(Rect(shape.x, shape.y, shape.w, shape.h), point,
                values.get(f"{name}PortConstraint") or shape.style_values.get("portConstraint", ""))
            if shape is not None else End(None, point)
            for shape, point, name in zip((source, target), fixed, ("source", "target"))
        ]

        edge_style = values.get("edgeStyle", "").lower()
        orthogonal = any(name in edge_style for name in ("elbow", "orthogonal", "segment", "entityrelation"))
        if "elbow" in edge_style:
            bends = elbow_bends(*ends, waypoints[0] if waypoints else None, values.get("elbow") == "vertical")
        elif orthogonal and waypoints:
            bends = waypoint_bends(*ends, waypoints)
        elif "entityrelation" in edge_style:
            bends = relation_bends(*ends, stub=number("segment", 30.0))
        elif orthogonal:
            bends = orthogonal_bends(*ends, buffers=(
                self._jetty_size(values, "source", "start"), self._jetty_size(values, "target", "end"),
            ))
        else:
            bends = list(waypoints)

        path: List[Optional[tuple]] = [fixed[0], *bends, fixed[1]]
        for index, neighbor, shape, other, name in (
            (-1, -2, target, ends[0], "target"), (0, 1, source, ends[1], "source"),
        ):
            if path[index] is None:
                spacing = number("perimeterSpacing", 0.0) + number(f"{name}PerimeterSpacing", 0.0)
                towards = path[neighbor] or other.area.center
                path[index] = perimeter_point(shape, towards, orthogonal, spacing)
        return tidy(path)

    @staticmethod
    def _jetty_size(values: Dict[str, str], end: str, marker: str) -> float:
        """How far an orthogonal connector runs straight before its first bend."""
        size = values.get(f"{end}JettySize", values.get("jettySize", "10"))
        try:
            if size != "auto":
                return float(size)
            arrow = values.get(f"{marker}Arrow", "none" if marker == "start" else "classic")
            if arrow == "none":
                return 20.0
            return max(2, math.ceil((float(values.get(f"{marker}Size", 6)) + 10) / 10)) * 10.0
        except ValueError:
            return 10.0

    def _find_shape_at_point(self, point: tuple, shapes_dict: Dict[str, ShapeElement], tolerance: float = 20.0) -> Optional[str]:
        """
        Find the shape ID that contains or is closest to the given point.
        Returns the shape ID if found within tolerance, None otherwise.
        """
        if not point or len(point) < 2:
            return None
        px, py = point[0], point[1]
        best_shape_id = None
        min_distance = float('inf')
        
        for shape_id, shape in shapes_dict.items():
            # Check if point is inside shape bounds (with tolerance)
            shape_left = shape.x - tolerance
            shape_right = shape.x + shape.w + tolerance
            shape_top = shape.y - tolerance
            shape_bottom = shape.y + shape.h + tolerance
            
            if shape_left <= px <= shape_right and shape_top <= py <= shape_bottom:
                # Point is within shape bounds (with tolerance)
                # Calculate distance to shape center
                center_x = shape.x + shape.w / 2.0
                center_y = shape.y + shape.h / 2.0
                distance = ((px - center_x) ** 2 + (py - center_y) ** 2) ** 0.5
                if distance < min_distance:
                    min_distance = distance
                    best_shape_id = shape_id
        
        return best_shape_id

    def _extract_connector(self, cell: ET.Element, mgm_root: ET.Element, shapes_dict: Dict[str, ShapeElement]) -> tuple[Optional[ConnectorElement], List[TextElement]]:
        """Extract connector and its labels (if present)"""
        source_id = cell.attrib.get("source")
        target_id = cell.attrib.get("target")
        source_shape = shapes_dict.get(source_id) if source_id else None
        target_shape = shapes_dict.get(target_id) if target_id else None
        connector_id = cell.attrib.get("id")
        style_str = cell.attrib.get("style", "") or ""

        font_color = self.style_extractor.extract_font_color(cell)
        label_bg_color = self.style_extractor.extract_label_background_color(cell)
        edge_style, _ = self._parse_connector_edge_style(style_str)
        style = self._build_connector_style(cell, mgm_root, style_str)
        points_raw, source_point, target_point = self._parse_connector_geometry(cell, mgm_root)
        has_explicit_floating_endpoints = (
            (source_id is None or source_id == "")
            and (target_id is None or target_id == "")
            and source_point is not None
            and target_point is not None
        )

        # Ends that only touch a shape are attached to it below, but the line stays where it was drawn
        bound_source, bound_target = source_shape, target_shape

        # If target is missing but target_point exists, try to infer target from point coordinates
        # Check both None and empty string cases
        if (
            not has_explicit_floating_endpoints
            and not target_shape
            and target_point
            and (target_id is None or target_id == "")
        ):
            inferred_target_id = self._find_shape_at_point(target_point, shapes_dict, tolerance=30.0)
            if inferred_target_id:
                target_id = inferred_target_id
                target_shape = shapes_dict.get(target_id)
        
        # Similarly, if source is missing but source_point exists, try to infer source from point coordinates
        if (
            not has_explicit_floating_endpoints
            and not source_shape
            and source_point
            and (source_id is None or source_id == "")
        ):
            inferred_source_id = self._find_shape_at_point(source_point, shapes_dict, tolerance=30.0)
            if inferred_source_id:
                source_id = inferred_source_id
                source_shape = shapes_dict.get(source_id)

        if (bound_source or source_point) and (bound_target or target_point):
            points = self._resolve_connector_points(
                bound_source, bound_target, points_raw, source_point, target_point, style_str,
            )
        elif len(points_raw) >= 2:
            points = list(points_raw)
        else:
            return None, []

        connector = ConnectorElement(
            id=connector_id,
            source_id=source_id,
            target_id=target_id,
            points=points,
            edge_style=edge_style,
            style=style,
            z_index=0,
        )

        # Extract label text (edge value)
        labels: List[TextElement] = []

        label_element = self._extract_connector_label(cell, connector, font_color, label_bg_color, style_str)
        if label_element is not None:
            labels.append(label_element)

        # Edge labels can also be stored as child mxCell nodes (edgeLabel style).
        if connector_id and mgm_root is not None:
            try:
                child_cells = mgm_root.findall(f".//mxCell[@parent='{connector_id}']")
            except Exception:
                child_cells = []
            for label_cell in child_cells:
                if label_cell.attrib.get("vertex") != "1":
                    continue
                style_val = label_cell.attrib.get("style", "") or ""
                is_edge_label = "edgeLabel" in style_val
                if not is_edge_label and label_cell.attrib.get("connectable") != "0":
                    continue
                child_label = self._extract_edge_label_cell(
                    label_cell=label_cell,
                    connector=connector,
                    default_font_color=font_color,
                    default_label_bg_color=label_bg_color,
                    source_shape=source_shape,
                    target_shape=target_shape,
                )
                if child_label is not None:
                    labels.append(child_label)

        return connector, labels

    def _extract_connector_label(
        self,
        cell: ET.Element,
        connector: ConnectorElement,
        font_color: Optional[RGBColor],
        label_bg_color: Optional[RGBColor],
        style_str: str,
    ) -> Optional[TextElement]:
        """Extract edge label as a standalone text element."""
        text_raw = cell.attrib.get("value", "") or ""
        if not text_raw.strip():
            return None

        text_paragraphs = self._extract_text(text_raw, font_color, style_str)
        if not text_paragraphs:
            return None

        label_x, label_y = self._calculate_connector_label_position(cell, connector.points, connector.edge_style, style_str)
        label_w, label_h = self._estimate_text_box_size(text_paragraphs)

        return TextElement(
            x=label_x - label_w / 2.0,
            y=label_y - label_h / 2.0,
            w=label_w,
            h=label_h,
            text=text_paragraphs,
            style=Style(
                label_background_color=label_bg_color,
                word_wrap=False,
            ),
        )

    def _adjust_label_outside_shape(
        self,
        text_x: float,
        text_y: float,
        label_w: float,
        label_h: float,
        shape: ShapeElement,
        push_to_right: bool,
    ) -> tuple[float, float]:
        """If label overlaps shape, move it outside (right/left of shape, or below). Returns (text_x, text_y)."""
        label_right = text_x + label_w
        label_bottom = text_y + label_h
        shape_right = shape.x + shape.w
        shape_bottom = shape.y + shape.h
        gap = 5.0
        if shape.x <= text_x <= shape_right and shape.y <= text_y <= shape_bottom:
            text_x = shape_right + gap if push_to_right else shape.x - label_w - gap
        elif shape.x <= label_right <= shape_right and shape.y <= label_bottom <= shape_bottom:
            text_x = shape_right + gap if push_to_right else shape.x - label_w - gap
        elif text_x <= shape.x <= label_right and text_y <= shape.y <= label_bottom:
            text_y = shape_bottom + gap
        return (text_x, text_y)

    def _extract_edge_label_cell(
        self,
        label_cell: ET.Element,
        connector: ConnectorElement,
        default_font_color: Optional[RGBColor],
        default_label_bg_color: Optional[RGBColor],
        source_shape: Optional[ShapeElement] = None,
        target_shape: Optional[ShapeElement] = None,
    ) -> Optional[TextElement]:
        """Extract edge label from a child mxCell (edgeLabel style)."""
        text_raw = label_cell.attrib.get("value", "") or ""
        if not text_raw.strip():
            return None

        label_style_str = label_cell.attrib.get("style", "") or ""
        label_font_color = self.style_extractor.extract_font_color(label_cell) or default_font_color
        label_bg_color = self.style_extractor.extract_label_background_color(label_cell) or default_label_bg_color

        text_paragraphs = self._extract_text(text_raw, label_font_color, label_style_str)
        if not text_paragraphs:
            return None

        label_x, label_y = self._calculate_connector_label_position(
            label_cell, connector.points, connector.edge_style, label_style_str
        )
        label_w, label_h = self._estimate_text_box_size(text_paragraphs)

        vertical_align = self.style_extractor.extract_style_value(label_style_str, "verticalAlign")
        is_start_label, is_end_label = self._parse_edge_label_start_end(label_cell, label_style_str)

        # Adjust position based on alignment
        if is_start_label:
            # Start label: align to left
            text_x = label_x
        elif is_end_label:
            # End label: align to right
            text_x = label_x - label_w
        else:
            # Center label: center align
            text_x = label_x - label_w / 2.0

        # Adjust vertical position based on verticalAlign
        if vertical_align == "bottom":
            # Place above the line (label's bottom edge aligns with the line)
            text_y = label_y - label_h
        elif vertical_align == "top":
            # Place above the line (label's top edge aligns with the line)
            text_y = label_y - label_h
        else:
            # Center vertically
            text_y = label_y - label_h / 2.0

        if is_start_label and source_shape:
            text_x, text_y = self._adjust_label_outside_shape(
                text_x, text_y, label_w, label_h, source_shape, push_to_right=True
            )
        elif is_end_label and target_shape:
            text_x, text_y = self._adjust_label_outside_shape(
                text_x, text_y, label_w, label_h, target_shape, push_to_right=False
            )

        return TextElement(
            x=text_x,
            y=text_y,
            w=label_w,
            h=label_h,
            text=text_paragraphs,
            style=Style(
                label_background_color=label_bg_color,
                word_wrap=False,
            ),
        )

    def _polyline_segment_lengths(self, points: List[tuple]) -> tuple[float, List[float]]:
        """Return (total_length, list of segment lengths) for a polyline."""
        if not points or len(points) < 2:
            return (0.0, [])
        total = 0.0
        seg_lengths: List[float] = []
        for i in range(len(points) - 1):
            dx = points[i + 1][0] - points[i][0]
            dy = points[i + 1][1] - points[i][1]
            L = (dx * dx + dy * dy) ** 0.5
            seg_lengths.append(L)
            total += L
        return (total, seg_lengths)

    def _point_along_polyline(
        self, points: List[tuple], seg_lengths: List[float], total_len: float, t_rel: float
    ) -> tuple[float, float, float, float]:
        """Return (base_x, base_y, seg_dx, seg_dy) at position t_rel (0..1) along the polyline."""
        if not points or len(points) < 2 or total_len <= 1e-6:
            sx, sy = points[0] if points else (0.0, 0.0)
            tx, ty = points[-1] if points else (0.0, 0.0)
            return (sx, sy, tx - sx, ty - sy)
        t_rel = min(max(t_rel, 0.0), 1.0)
        target_len = total_len * t_rel
        acc = 0.0
        for i in range(len(points) - 1):
            seg_len = seg_lengths[i]
            if acc + seg_len >= target_len:
                t = (target_len - acc) / max(seg_len, 1e-6)
                base_x = points[i][0] + (points[i + 1][0] - points[i][0]) * t
                base_y = points[i][1] + (points[i + 1][1] - points[i][1]) * t
                seg_dx = points[i + 1][0] - points[i][0]
                seg_dy = points[i + 1][1] - points[i][1]
                return (base_x, base_y, seg_dx, seg_dy)
            acc += seg_len
        base_x, base_y = points[-1][0], points[-1][1]
        seg_dx = points[-1][0] - points[-2][0]
        seg_dy = points[-1][1] - points[-2][1]
        return (base_x, base_y, seg_dx, seg_dy)

    def _segment_normal_for_label(self, seg_dx: float, seg_dy: float, edge_style: str) -> tuple[float, float]:
        """Return (n_x, n_y) unit normal for label offset (right-hand side of segment direction)."""
        if edge_style == "orthogonal" and abs(seg_dx) + abs(seg_dy) > 1e-6:
            if abs(seg_dx) >= abs(seg_dy):
                return (0.0, -1.0) if seg_dx >= 0 else (0.0, 1.0)
            return (1.0, 0.0) if seg_dy >= 0 else (-1.0, 0.0)
        seg_len = (seg_dx * seg_dx + seg_dy * seg_dy) ** 0.5
        if seg_len <= 1e-6:
            return (0.0, 1.0)
        return (-seg_dy / seg_len, seg_dx / seg_len)

    def _calculate_connector_label_position(
        self,
        cell: ET.Element,
        points: List[tuple],
        edge_style: str,
        style_str: str = "",
    ) -> tuple:
        """Return label anchor position (px) for a connector."""
        if not points or len(points) < 2:
            return (0.0, 0.0)

        total_len, seg_lengths = self._polyline_segment_lengths(points)
        is_start_label, is_end_label = self._parse_edge_label_start_end(cell, style_str)

        if total_len <= 1e-6:
            sx, sy = points[0]
            tx, ty = points[-1]
            if is_start_label:
                base_x, base_y = sx, sy
            elif is_end_label:
                base_x, base_y = tx, ty
            else:
                base_x, base_y = (sx + tx) / 2.0, (sy + ty) / 2.0
            seg_dx, seg_dy = (tx - sx), (ty - sy)
        else:
            rel_pos, _, _ = self._extract_edge_label_geometry(cell)
            if is_start_label:
                rel_pos = 0.0
            elif is_end_label:
                rel_pos = 1.0
            t_rel = min(max(rel_pos, 0.0), 1.0)
            base_x, base_y, seg_dx, seg_dy = self._point_along_polyline(points, seg_lengths, total_len, t_rel)

        rel_pos, rel_offset, abs_offset = self._extract_edge_label_geometry(cell)
        rel_x, rel_y = rel_offset
        abs_x, abs_y = abs_offset
        n_x, n_y = self._segment_normal_for_label(seg_dx, seg_dy, edge_style)
        pos_x = base_x + n_x * rel_y + abs_x
        pos_y = base_y + n_y * rel_y + abs_y
        if not self._edge_label_is_relative(cell):
            pos_x += rel_x
            pos_y += rel_y
        return (pos_x, pos_y)

    def _edge_label_is_relative(self, cell: ET.Element) -> bool:
        geo = cell.find(".//mxGeometry")
        if geo is None:
            return False
        return (geo.attrib.get("relative") or "").strip() == "1"

    def _parse_edge_label_start_end(self, cell: ET.Element, style_str: str) -> tuple[bool, bool]:
        """Determine if edge label is start/end from geometry and align. Returns (is_start_label, is_end_label)."""
        is_start_label = False
        is_end_label = False
        geo = cell.find(".//mxGeometry")
        if geo is not None and (geo.attrib.get("relative") or "").strip() == "1":
            try:
                rel_x = float(geo.attrib.get("x", "0") or 0)
                align = self.style_extractor.extract_style_value(style_str, "align") if style_str else None
                if align == "left" and rel_x <= -0.5:
                    is_start_label = True
                elif align == "right" and rel_x >= 0.5:
                    is_end_label = True
            except ValueError:
                pass
        return (is_start_label, is_end_label)

    def _extract_edge_label_geometry(self, cell: ET.Element) -> tuple:
        """Extract edge label geometry (relative position, relative offset, absolute offset)."""
        geo = cell.find(".//mxGeometry")
        rel_pos = 0.5
        rel_x = 0.0
        rel_y = 0.0
        abs_x = 0.0
        abs_y = 0.0
        has_rel_x = False

        if geo is not None:
            if "x" in geo.attrib:
                try:
                    rel_x = float(geo.attrib.get("x", "0") or 0)
                    has_rel_x = True
                except ValueError:
                    rel_x = 0.0
            if "y" in geo.attrib:
                try:
                    rel_y = float(geo.attrib.get("y", "0") or 0)
                except ValueError:
                    rel_y = 0.0

            # For relative geometries, x is a position along the edge.
            # mxGraph uses -1..1 where 0 is center, -1 is source, +1 is target.
            # Some exports may store values outside that range; fall back to treating
            # them as offsets from the center.
            if (geo.attrib.get("relative") or "").strip() == "1":
                if has_rel_x:
                    if -1.0 <= rel_x <= 1.0:
                        rel_pos = 0.5 + (rel_x / 2.0)
                    else:
                        rel_pos = 0.5 + rel_x
                else:
                    rel_pos = 0.5

            offset_point = geo.find('./mxPoint[@as="offset"]')
            if offset_point is not None:
                try:
                    if offset_point.attrib.get("x") is not None:
                        abs_x = float(offset_point.attrib.get("x") or 0)
                except ValueError:
                    pass
                try:
                    if offset_point.attrib.get("y") is not None:
                        abs_y = float(offset_point.attrib.get("y") or 0)
                except ValueError:
                    pass

        return (rel_pos, (rel_x, rel_y), (abs_x, abs_y))

    def _estimate_text_box_size(self, paragraphs: List[TextParagraph]) -> tuple:
        """Estimate text box size (px) from text content and font size."""
        if not paragraphs:
            return (10.0, 10.0)

        lines: List[str] = []
        font_size = None
        for para in paragraphs:
            text = "".join(run.text for run in para.runs if run.text)
            if text:
                lines.extend(text.splitlines() or [text])
            if font_size is None:
                for run in para.runs:
                    if run.font_size:
                        font_size = run.font_size
                        break

        if not lines:
            lines = [""]
        if font_size is None:
            font_size = 12.0

        max_len = max(len(line) for line in lines)
        avg_char_px = float(font_size) * 0.6
        padding = float(font_size) * 0.6
        width = max(max_len * avg_char_px + padding, float(font_size) * 1.5)
        height = max(len(lines) * float(font_size) * 1.4, float(font_size) * 1.2)
        return (width, height)

    def _extract_text(self, text_raw: str, font_color: Optional[RGBColor], style_str: str) -> List[TextParagraph]:
        """Extract text and convert to paragraph list"""
        # Decode HTML entities. Labels without html=1 are plain text, where "&nbsp;" stays as typed.
        is_html = self.style_extractor.extract_style_value(style_str, "html") == "1"
        if is_html or "&lt;" in text_raw or "&gt;" in text_raw or "&amp;" in text_raw:
            text_raw = html_module.unescape(text_raw)
        text_raw = text_raw.replace("\r\n", "\n")
        
        # If HTML tags exist, extract from HTML
        if "<" in text_raw and ">" in text_raw:
            try:
                # draw.io shows new lines in HTML labels as line breaks unless nl2Br=0
                breaks = self.style_extractor.extract_style_value(style_str, "nl2Br") != "0"
                wrapped = f"<div>{text_raw.replace(chr(10), '<br>') if breaks else text_raw}</div>"
                parsed = lxml_html.fromstring(wrapped)
                # Extract paragraphs from HTML
                paragraphs = self._extract_text_from_html(parsed, font_color, style_str)
                if paragraphs:
                    return paragraphs
            except Exception as e:
                if self.logger:
                    self.logger.debug(f"Failed to parse HTML text: {e}")
        
        # Process as plain text if HTML is not present or parsing fails
        plain_text = text_raw
        if "<" in plain_text and ">" in plain_text:
            try:
                wrapped = f"<div>{plain_text}</div>"
                parsed = lxml_html.fromstring(wrapped)
                plain_text = parsed.text_content()
            except Exception as e:
                if self.logger:
                    self.logger.debug(f"Failed to extract text content from HTML: {e}")
        
        if not plain_text:
            return []
        
        # Extract text properties from style
        fontSize = self.style_extractor.extract_style_float(style_str, "fontSize")
        fontFamily = self.style_extractor.extract_style_value(style_str, "fontFamily")
        # Treat empty string as None
        if fontFamily == "":
            fontFamily = None
        # Use draw.io's default font if font is not specified
        if fontFamily is None:
            fontFamily = DRAWIO_DEFAULT_FONT_FAMILY
        fontStyle_str = self.style_extractor.extract_style_value(style_str, "fontStyle")
        font_style_flags = self.style_extractor._parse_font_style(fontStyle_str)
        bold = font_style_flags['bold']
        italic = font_style_flags['italic']
        underline = font_style_flags['underline']
        
        align = self.style_extractor.extract_style_value(style_str, "align")
        vertical_align = self.style_extractor.extract_style_value(style_str, "verticalAlign")
        spacing_top = self.style_extractor.extract_style_float(style_str, "spacingTop")
        spacing_left = self.style_extractor.extract_style_float(style_str, "spacingLeft")
        spacing_bottom = self.style_extractor.extract_style_float(style_str, "spacingBottom")
        spacing_right = self.style_extractor.extract_style_float(style_str, "spacingRight")
        
        # One paragraph per line: PowerPoint ignores new line characters inside a run
        return [
            TextParagraph(
                runs=[TextRun(
                    text=line,
                    font_family=fontFamily,
                    font_size=fontSize,
                    font_color=font_color,
                    bold=bold,
                    italic=italic,
                    underline=underline,
                    strike=font_style_flags['strike'],
                )],
                align=align.lower() if align else None,
                vertical_align=vertical_align.lower() if vertical_align else None,
                spacing_top=spacing_top,
                spacing_left=spacing_left,
                spacing_bottom=spacing_bottom,
                spacing_right=spacing_right
            )
            for line in plain_text.split("\n")
        ]
    
    def _extract_text_from_html(self, root_elem, default_font_color: Optional[RGBColor], style_str: str) -> List[TextParagraph]:
        """Extract text paragraphs from HTML element"""
        
        # Convert HTML back to string
        html_text = lxml_html.tostring(root_elem, encoding='unicode', method='html')
        # Remove <div> tags
        if html_text.startswith('<div>') and html_text.endswith('</div>'):
            html_text = html_text[5:-6]
        
        # Extract default font information
        default_font_size = self.style_extractor.extract_style_float(style_str, "fontSize")
        default_font_family = self.style_extractor.extract_style_value(style_str, "fontFamily")
        # Treat empty string as None
        if default_font_family == "":
            default_font_family = None
        # Use draw.io's default font if font is not specified
        if default_font_family is None:
            default_font_family = DRAWIO_DEFAULT_FONT_FAMILY
        default_font_style = self.style_extractor.extract_style_value(style_str, "fontStyle")
        default_font_style_flags = self.style_extractor._parse_font_style(default_font_style)
        # Note: bold/italic/underline are extracted from HTML, so defaults are not used
        
        # Extract paragraphs from HTML (using text_map)
        paragraphs = html_to_paragraphs(html_text, default_font_color,
                                       default_font_family, default_font_size)
        
        # Apply default font information to each run
        for para in paragraphs:
            for run in para.runs:
                # Also treat empty string as None
                if not run.font_family:
                    run.font_family = default_font_family
                # If still None, use draw.io's default font
                if run.font_family is None:
                    run.font_family = DRAWIO_DEFAULT_FONT_FAMILY
                if run.font_size is None:
                    run.font_size = default_font_size
                if run.font_color is None:
                    run.font_color = default_font_color
                # Apply default bold/italic/underline from style attribute if not set in HTML
                # If bold/italic/underline are not extracted from HTML, apply fontStyle from style attribute as default
                if not run.bold and default_font_style_flags['bold']:
                    run.bold = True
                if not run.italic and default_font_style_flags['italic']:
                    run.italic = True
                if not run.underline and default_font_style_flags['underline']:
                    run.underline = True
                run.strike = run.strike or default_font_style_flags['strike']
        
        # Set paragraph alignment information
        # Mapping: style key -> (para attribute, extractor method, transform function)
        para_attr_map = {
            'align': ('align', self.style_extractor.extract_style_value, lambda v: v.lower() if v else None),
            'verticalAlign': ('vertical_align', self.style_extractor.extract_style_value, lambda v: v.lower() if v else None),
            'spacingTop': ('spacing_top', self.style_extractor.extract_style_float, lambda v: v),
            'spacingLeft': ('spacing_left', self.style_extractor.extract_style_float, lambda v: v),
            'spacingBottom': ('spacing_bottom', self.style_extractor.extract_style_float, lambda v: v),
            'spacingRight': ('spacing_right', self.style_extractor.extract_style_float, lambda v: v),
        }
        
        extracted_values = {}
        for style_key, (attr_name, extractor, transform) in para_attr_map.items():
            value = extractor(style_str, style_key)
            extracted_values[attr_name] = transform(value)
        
        for para in paragraphs:
            for attr_name, value in extracted_values.items():
                if getattr(para, attr_name) is None:
                    setattr(para, attr_name, value)
        
        return paragraphs
