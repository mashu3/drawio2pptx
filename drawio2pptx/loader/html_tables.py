"""
Places labels in HTML that are more than lines of text: those with tables, or with margins on the right.

A text of PowerPoint cannot contain a table, so each cell gets a text box of its own. The columns and rows are as
large as in a browser, as far as the size of the text can be estimated.
"""
import copy
import re
from dataclasses import dataclass, replace
from typing import Callable, Dict, List, Optional, Sequence, Tuple, Union

from lxml import html as lxml_html

from ..model.intermediate import Label, TextParagraph, TextRun
from ..numbers import parse_count, parse_number
from .color import ColorParser
from .html_text import (
    ALIGNMENTS, BLOCK_TAGS, ParagraphBuilder, get_block_margin, get_line_spacing, get_margin, parse_css, parse_length,
)
from .label_images import longest_word, measure_text

# What browsers use if a table does not say anything else (px)
_CELL_SPACING = 2.0
_CELL_PADDING = 1.0
_BORDER_COLOR = "808080"
_BORDER_WIDTHS = {"thin": 1.0, "medium": 3.0, "thick": 5.0}
_NO_BORDER = {"none", "hidden"}
_MAX_SPAN = 100

Sides = Tuple[float, float, float, float]  # top, right, bottom, left
Border = Tuple[float, str, Optional[str]]  # Width (px), color and "dashed" or "dotted"
_NO_SIDES: Sides = (0.0, 0.0, 0.0, 0.0)
_NAMES = ("top", "right", "bottom", "left")
# Which of these sides is above, to the right of, below and to the left of lines that run downwards
_VERTICAL_SIDES = {"vertical-rl": (1, 2, 3, 0), "vertical-lr": (3, 2, 1, 0)}


@dataclass
class _Format:
    """What the elements in an element inherit."""
    run: TextRun
    align: str
    line_spacing: float = 1.0
    can_wrap: bool = True
    table_share: float = 0.0  # Where narrow tables are: 0 for left, 0.5 for the center and 1 for right


@dataclass
class _Length:
    value: float
    is_share: bool = False  # Of the size of what is around it

    def resolve(self, whole: Optional[float]) -> Optional[float]:
        if not self.is_share:
            return self.value
        return None if whole is None else self.value * whole


def _read_length(elem, css: Dict[str, str], name: str, font_size: float) -> Optional[_Length]:
    for text in (css.get(name), elem.get(name)):
        text = (text or "").strip()
        if text.endswith("%"):
            share = parse_number(text[:-1])
            if share is None:
                continue
            return _Length(max(share, 0.0) / 100, True)
        length = parse_length(text, font_size)
        if length is not None:
            return _Length(max(length, 0.0))
    return None


def _read_padding(css: Dict[str, str], font_size: float, default: float = 0.0) -> Sides:
    values = [parse_length(value, font_size) or 0.0 for value in css.get("padding", "").split()[:4]] or [default]
    # Browsers use the opposite side, or the first one, for what is left out
    sides = [values[index] if index < len(values) else values[index - 2 if 0 <= index - 2 < len(values) else 0]
             for index in range(4)]
    for index, name in enumerate(_NAMES):
        own = parse_length(css.get(f"padding-{name}"), font_size)
        sides[index] = sides[index] if own is None else own
    return tuple(max(side, 0.0) for side in sides)


# Browsers ignore a border with such a color, for example "1px solid #12345"
_WRONG_COLOR = re.compile(r"#(?!(?:[\da-f]{3,4}|[\da-f]{6}|[\da-f]{8})(?:[\s,)]|$))", re.IGNORECASE)


def _read_borders(css: Dict[str, str], font_size: float, default: Optional[Border] = None) -> List[Optional[Border]]:
    """The borders of an element at the top, right, bottom and left."""
    borders: List[Optional[Border]] = []
    for name in _NAMES:
        width, color, style = (*default[:2], "solid") if default else (_BORDER_WIDTHS["medium"], "000000", "none")
        for key in ("border", f"border-{name}"):
            if key not in css or _WRONG_COLOR.search(css[key]):
                continue
            width, color, style = _BORDER_WIDTHS["medium"], "000000", "none"
            # Colors such as "rgb(0, 0, 0)" contain spaces
            for part in css[key].replace(", ", ",").split():
                length = _BORDER_WIDTHS.get(part.lower(), parse_length(part, font_size))
                parsed = ColorParser.parse(part)
                if length is not None:
                    width = length
                elif part.lower() in _NO_BORDER or part.lower() in ("solid", "dashed", "dotted", "double"):
                    style = part.lower()
                elif parsed:
                    color = parsed
        for prefix in ("border", f"border-{name}"):
            style = css.get(f"{prefix}-style", style).lower()
            length = css.get(f"{prefix}-width", "").lower()
            width = _BORDER_WIDTHS.get(length, parse_length(length, font_size) or (0.0 if length == "0" else width))
            color = ColorParser.parse(css.get(f"{prefix}-color")) or color
        dash = style if style in ("dashed", "dotted") else None
        borders.append((width, color, dash) if style not in _NO_BORDER and width > 0 else None)
    return borders


def _read_fill(elem, css: Dict[str, str]) -> Optional[str]:
    return ColorParser.parse(css.get("background-color") or css.get("background") or elem.get("bgcolor"))


class _Text:
    """Lines of text."""

    def __init__(self, paragraphs: List[TextParagraph], can_wrap: bool):
        self.paragraphs = paragraphs
        self.can_wrap = can_wrap
        self.max_width = measure_text(paragraphs)[0]
        self.min_width = min(longest_word(paragraphs), self.max_width) if can_wrap else self.max_width
        self.above = paragraphs[0].space_before_pt / 0.75
        self.below = (paragraphs[-1].space_after_pt or 0.0) / 0.75

    def wraps(self, width: float) -> bool:
        return self.can_wrap and self.max_width > width + 0.01

    def get_height(self, width: float, _: Optional[float] = None) -> float:
        lines = measure_text(self.paragraphs, width if self.wraps(width) else float("inf"))
        return self.above + lines[1] + self.below

    def place(self, x: float, y: float, width: float, height: float, _: Optional[float], result: List[Label]) -> None:
        result.append(Label(
            self.paragraphs, x, y + self.above, width, max(height - self.above - self.below, 1.0),
            inside=False, word_wrap=self.wraps(width),
        ))


class _Block:
    """Texts and tables on top of each other, in a box that can have a fill and borders."""

    def __init__(
        self, children: Sequence["_Node"], padding: Sides = _NO_SIDES,
        borders: Sequence[Optional[Border]] = (None,) * 4, fill: Optional[str] = None,
        own_height: Optional[_Length] = None, share: float = 0.0, is_collapsed: bool = False,
    ):
        self.children = children
        self.padding = padding
        self.borders = borders
        self.fill = fill
        self.own_height = own_height
        self.share = share  # Where the content is if the box is higher: 0 for the top and 1 for the bottom
        # Neighbours share their border, so that a half of it belongs to each of them
        self.outside = 0.5 if is_collapsed else 0.0
        self.edges = tuple(
            space + (border[0] * (1 - self.outside) if border else 0.0) for space, border in zip(padding, borders)
        )
        sides = self.edges[1] + self.edges[3]
        self.min_width = max((child.min_width for child in children), default=0.0) + sides
        self.max_width = max((child.max_width for child in children), default=0.0) + sides

    def _get_heights(self, width: float, available: Optional[float]) -> List[float]:
        inner = max(width - self.edges[1] - self.edges[3], 0.0)
        return [child.get_height(inner, available) for child in self.children]

    def get_height(self, width: float, available: Optional[float] = None) -> float:
        own = self.own_height.resolve(available) if self.own_height else None
        return max(sum(self._get_heights(width, available)) + self.edges[0] + self.edges[2], own or 0.0)

    def place(
        self, x: float, y: float, width: float, height: float, available: Optional[float], result: List[Label],
    ) -> None:
        top, right, bottom, left = self.edges
        content = Label()
        if len(self.children) == 1 and isinstance(self.children[0], _Text):
            # The text goes into the box itself
            text = self.children[0]
            content = Label(
                text.paragraphs, insets=(top + text.above, left, bottom + text.below, right),
                vertical_align={0.0: "top", 1.0: "bottom"}.get(self.share, "middle"),
                word_wrap=text.wraps(max(width - left - right, 0.0)),
            )
        self._place_box(x, y, width, height, content, result)
        if content.paragraphs:
            return
        heights = self._get_heights(width, available)
        y += top + max(height - top - bottom - sum(heights), 0.0) * self.share
        for child, own in zip(self.children, heights):
            child.place(x + left, y, max(width - left - right, 0.0), own, available, result)
            y += own

    def _place_box(self, x: float, y: float, w: float, h: float, label: Label, result: List[Label]) -> None:
        """Add the fill, the borders and the text of the box, if there are any."""
        first = self.borders[0]
        has_frame = first is not None and all(border == first for border in self.borders)
        if has_frame:
            # Lines are drawn around the middle of the border
            inset = first[0] * (0.5 - self.outside)
            x, y, w, h = x + inset, y + inset, w - 2 * inset, h - 2 * inset
            label.insets = tuple(max(value - inset, 0.0) for value in label.insets)
            label.border_width, label.border, label.border_dash = first
        label.x, label.y, label.w, label.h, label.inside, label.fill = x, y, max(w, 1.0), max(h, 1.0), False, self.fill
        if label.paragraphs or label.fill or label.border:
            result.append(label)
        for index, border in enumerate([] if has_frame else self.borders):
            if border:
                size, color = border[:2]
                shift = size * self.outside
                line = (
                    (x, y - shift, w, size), (x + w - size + shift, y, size, h),
                    (x, y + h - size + shift, w, size), (x - shift, y, size, h),
                )[index]
                result.append(Label([], *line, inside=False, fill=color))


@dataclass
class _Cell:
    block: _Block
    row: int
    column: int
    row_span: int
    column_span: int
    width: Optional[_Length]
    height: Optional[_Length]


def _spread(amount: float, weights: Sequence[float]) -> List[float]:
    """Divide an amount in proportion to the weights, or into equal parts if there are none."""
    total = sum(weights)
    return [amount * weight / total if total > 0 else amount / len(weights) for weight in weights]


def _add_spread(sizes: List[float], amount: float, indexes: Sequence[int], weights: Sequence[float]) -> None:
    for index, share in zip(indexes, _spread(amount, [weights[index] for index in indexes])):
        sizes[index] += share


class _Table:
    """The cells of a table, and the size of its columns and rows."""

    def __init__(
        self, cells: List[_Cell], row_heights: List[Optional[_Length]], columns: Dict[int, _Length], spacing: float,
        frame: _Block, width: Optional[_Length], height: Optional[_Length], share: float, is_rtl: bool,
    ):
        self.is_rtl = is_rtl
        self.cells = cells
        self.row_heights = row_heights
        self.spacing = spacing
        self.frame = frame
        self.width, self.height, self.share = width, height, share
        self.layouts: Dict[Tuple[float, Optional[float]], Tuple[List[float], List[float]]] = {}
        count = max(cell.column + cell.column_span for cell in cells)
        self.lengths: List[Optional[_Length]] = [columns.get(index) for index in range(count)]
        self.mins, self.maxs = [0.0] * count, [0.0] * count
        for cell in sorted(cells, key=lambda cell: cell.column_span):
            index = cell.column
            if cell.column_span == 1:
                self.mins[index] = max(self.mins[index], cell.block.min_width)
                self.maxs[index] = max(self.maxs[index], cell.block.max_width)
                self.lengths[index] = self.lengths[index] or cell.width
                continue
            span = range(index, index + cell.column_span)
            gaps = spacing * (cell.column_span - 1)
            for sizes, needed in ((self.mins, cell.block.min_width), (self.maxs, cell.block.max_width)):
                missing = needed - gaps - sum(sizes[i] for i in span)
                if missing > 0:
                    _add_spread(sizes, missing, span, self.maxs)
        self.sides = spacing * (count + 1) + frame.edges[1] + frame.edges[3]
        self.maxs = [max(sizes) for sizes in zip(self.mins, self.maxs)]
        wanted = [
            max(low, length.value) if length and not length.is_share else high
            for low, high, length in zip(self.mins, self.maxs, self.lengths)
        ]
        self.min_width = sum(self.mins) + self.sides
        self.max_width = self._get_natural_width(wanted) + self.sides
        if width and not width.is_share:
            self.min_width = self.max_width = max(self.min_width, width.value)

    def _get_natural_width(self, wanted: List[float]) -> float:
        """The width at which nothing wraps and columns have their share of the table."""
        shares = [length.value if length and length.is_share else 0.0 for length in self.lengths]
        rest = 1 - sum(shares)
        sizes = [size / share for size, share in zip(wanted, shares) if share > 0]
        if sizes and rest > 0.01:
            sizes.append(sum(size for size, share in zip(wanted, shares) if share == 0) / rest)
        return max([sum(wanted), *sizes])

    def _get_width(self, available: float) -> float:
        own = self.width.resolve(available) if self.width else None
        return max(min(self.max_width, available) if own is None else own, self.min_width)

    def _get_columns(self, space: float) -> List[float]:
        sizes = [
            max(low, length.resolve(space)) if length else low for low, length in zip(self.mins, self.lengths)
        ]
        free = space - sum(sizes)
        if free < 0:
            more = [size - low for size, low in zip(sizes, self.mins)]
            _add_spread(sizes, max(free, -sum(more)), range(len(sizes)), more)
            return sizes
        plain = [index for index, length in enumerate(self.lengths) if not length]
        if not plain:
            fixed = [index for index, length in enumerate(self.lengths) if not length.is_share]
            _add_spread(sizes, free, fixed or range(len(sizes)), sizes)
            return sizes
        wanted = [high - low for low, high in zip(self.mins, self.maxs)]
        needed = min(free, sum(wanted[index] for index in plain))
        if needed > 0:
            _add_spread(sizes, needed, plain, wanted)
        _add_spread(sizes, free - needed, plain, self.maxs)
        return sizes

    def _get_rows(self, columns: List[float], available: Optional[float]) -> List[float]:
        count = len(self.row_heights)
        sizes = [0.0] * count
        shares: List[Optional[float]] = [None] * count
        fixed = set()
        for cell in sorted(self.cells, key=lambda cell: cell.row_span):
            width = self._get_size(columns, cell.column, cell.column_span)
            height = cell.block.get_height(width)
            if cell.row_span == 1:
                for length in (cell.height, self.row_heights[cell.row]):
                    if length and length.is_share:
                        shares[cell.row] = max(shares[cell.row] or 0.0, length.value)
                    elif length:
                        height = max(height, length.value)
                        fixed.add(cell.row)
                sizes[cell.row] = max(sizes[cell.row], height)
            else:
                missing = height - self._get_size(sizes, cell.row, cell.row_span)
                sizes[cell.row + cell.row_span - 1] += max(missing, 0.0)
        whole = self.height.resolve(available) if self.height else None
        edges = self.spacing * (count + 1) + self.frame.edges[0] + self.frame.edges[2]
        free = (whole or 0.0) - edges - sum(sizes)
        if free <= 0:
            return sizes
        # Rows with a share of the height come first, and the others take what is left
        wanted = [max((share or 0.0) * (whole - edges) - size, 0.0) for share, size in zip(shares, sizes)]
        given = min(free, sum(wanted))
        if given > 0:
            _add_spread(sizes, given, range(count), wanted)
        plain = [index for index, share in enumerate(shares) if share is None and index not in fixed] or range(count)
        _add_spread(sizes, free - given, plain, sizes)
        return sizes

    def _get_size(self, sizes: List[float], start: int, span: int) -> float:
        return sum(sizes[start:start + span]) + self.spacing * (span - 1)

    def _lay_out(self, width: float, available: Optional[float]) -> Tuple[List[float], List[float]]:
        key = (width, available)
        if key not in self.layouts:
            columns = self._get_columns(self._get_width(width) - self.sides)
            self.layouts[key] = columns, self._get_rows(columns, available)
        return self.layouts[key]

    def get_height(self, width: float, available: Optional[float] = None) -> float:
        rows = self._lay_out(width, available)[1]
        return sum(rows) + self.spacing * (len(rows) + 1) + self.frame.edges[0] + self.frame.edges[2]

    def place(
        self, x: float, y: float, width: float, height: float, available: Optional[float], result: List[Label],
    ) -> None:
        columns, rows = self._lay_out(width, available)
        own = sum(columns) + self.sides
        x += max(width - own, 0.0) * self.share
        self.frame.place(x, y, own, height, None, result)
        x, y = x + self.frame.edges[3], y + self.frame.edges[0]
        inner = sum(columns) + self.spacing * (len(columns) + 1)
        for cell in self.cells:
            left = sum(columns[:cell.column]) + self.spacing * (cell.column + 1)
            size = self._get_size(columns, cell.column, cell.column_span)
            cell.block.place(
                x + (inner - left - size if self.is_rtl else left),
                y + sum(rows[:cell.row]) + self.spacing * (cell.row + 1),
                size, self._get_size(rows, cell.row, cell.row_span), None, result,
            )


_Node = Union[_Text, _Block, _Table]


def has_table(elem) -> bool:
    return any(True for _ in elem.iter("table"))


def _find_strays(elem) -> List:
    """What is between the rows and cells of a table. Browsers show it above the table."""
    if elem.tag != "table":
        return []
    parts = [elem, *(part for part in elem if part.tag in ("thead", "tbody", "tfoot", "tr"))]
    parts += [row for part in parts[1:] for row in part if row.tag == "tr"]
    known = ("thead", "tbody", "tfoot", "tr", "td", "th", "colgroup", "col")
    return [child for part in parts for child in part if isinstance(child.tag, str) and child.tag not in known]


def _read_span(elem, name: str) -> int:
    count = parse_count((elem.get(name) or "").strip())
    return 1 if count is None else min(max(count, 1), _MAX_SPAN)


def _get_share(elem, css: Dict[str, str], default: float) -> float:
    """Where the content of a cell is: 0 for the top and 1 for the bottom."""
    value = (css.get("vertical-align") or elem.get("valign") or "").lower()
    return {"top": 0.0, "baseline": 0.0, "middle": 0.5, "bottom": 1.0}.get(value, default)


class _Reader:
    """Turns HTML into texts and tables."""

    def __init__(self, finish: Callable[[List[TextParagraph]], List[TextParagraph]], direction: str):
        self.finish = finish
        self.is_rtl = direction == "rtl"
        self.sides = _VERTICAL_SIDES.get(direction, (0, 1, 2, 3))
        # What HTML calls width is across the lines if these run downwards
        self.width, self.height = ("height", "width") if direction in _VERTICAL_SIDES else ("width", "height")

    def _order(self, sides: Sequence) -> tuple:
        """The sides of a box in the order that they have for its lines."""
        return tuple(sides[index] for index in self.sides)

    def _enter(self, elem, outer: _Format) -> Tuple[_Format, Dict[str, str], float]:
        """The format in an element, its CSS and its font size."""
        run, css, font_size = ParagraphBuilder(outer.run).read_style(elem, outer.run)
        run.background = outer.run.background  # Boxes have a fill instead
        align = (css.get("text-align") or "").lower()
        inner = replace(outer, run=run)
        given = (elem.get("align") or ("center" if elem.tag == "center" else "")).lower()
        if elem.tag != "table":
            align = align or given
            if elem.tag in ("div", "center", "td", "th", "tr", "p"):
                inner.table_share = {"left": 0.0, "center": 0.5, "right": 1.0}.get(given, inner.table_share)
        inner.align = ALIGNMENTS.get(align, outer.align)
        inner.line_spacing = get_line_spacing(css.get("line-height"), font_size) or outer.line_spacing
        if "white-space" in css:
            inner.can_wrap = css["white-space"].lower() not in ("nowrap", "pre")
        return inner, css, font_size

    def read_content(self, elem, outer: _Format) -> List[_Node]:
        """The texts and tables in an element, from top to bottom."""
        nodes: List[_Node] = []
        text = lxml_html.Element("div")

        def end_text() -> None:
            nonlocal text
            builder = ParagraphBuilder(
                outer.run, replace(TextParagraph(), align=outer.align, line_spacing=outer.line_spacing)
            )
            builder.walk(text, outer.run)
            if builder.paragraphs:
                nodes.append(_Text(self.finish(builder.paragraphs), outer.can_wrap))
            text = lxml_html.Element("div")

        def add_text(content: Optional[str]) -> None:
            if len(text):
                text[-1].tail = (text[-1].tail or "") + (content or "")
            else:
                text.text = (text.text or "") + (content or "")

        add_text(elem.text)
        for child in elem:
            if isinstance(child.tag, str):
                for stray in _find_strays(child):
                    text.append(copy.deepcopy(stray))
                node = self._read_box(child, outer)
                if node:
                    end_text()
                    nodes.append(node)
                else:
                    text.append(copy.deepcopy(child))  # With the text after it
                    continue
            add_text(child.tail)
        end_text()
        return nodes

    def _read_box(self, elem, outer: _Format) -> Optional[_Node]:
        """An element that is more than text, or None."""
        if elem.tag == "table":
            return self._read_table(elem, outer)
        is_container = has_table(elem)
        if not is_container and elem.tag not in BLOCK_TAGS:
            return None
        inner, css, font_size = self._enter(elem, outer)
        padding = self._order(_read_padding(css, font_size))
        borders = self._order(_read_borders(css, font_size))
        fill = _read_fill(elem, css) if elem.tag in BLOCK_TAGS else None
        margins: Sides = self._order([
            max(get_margin(css, name, font_size) or 0.0, 0.0) if name in ("left", "right")
            else max(get_block_margin(elem.tag, css, name, font_size), 0.0) for name in _NAMES
        ])
        has_box = bool(fill) or any(padding) or any(borders) or margins[1] > 0
        if not is_container and (elem.tag not in ("div", "p") or not has_box):
            return None
        block = _Block(
            self.read_content(elem, inner), padding, borders, fill, _read_length(elem, css, self.height, font_size)
        )
        return _Block([block], margins) if any(margins) else block

    def _read_table(self, elem, outer: _Format) -> Optional[_Node]:
        table, css, font_size = self._enter(elem, outer)
        table.table_share = 1.0 if self.is_rtl else 0.0
        groups = [(part, part.tag, table) for part in elem if part.tag in ("thead", "tbody", "tfoot", "tr")]
        groups.sort(key=lambda group: {"thead": 0, "tfoot": 2}.get(group[1], 1))
        rows = []
        for part, tag, style in groups:
            if tag == "tr":
                rows.append((part, style))
            else:
                inner = self._enter(part, table)[0]
                rows += [(row, inner) for row in part if row.tag == "tr"]

        is_collapsed = css.get("border-collapse", "").lower() == "collapse"
        spacing = _read_length(
            elem, {"cellspacing": css.get("border-spacing", "").split(" ")[0]}, "cellspacing", font_size,
        )
        padding = _read_length(elem, {}, "cellpadding", font_size)
        line = parse_length(elem.get("border") or ("1" if elem.get("border") == "" else None), font_size) or 0.0
        color = ColorParser.parse(elem.get("bordercolor")) or (
            table.run.font_color or "000000" if is_collapsed else _BORDER_COLOR
        )
        cells: List[_Cell] = []
        heights: List[Optional[_Length]] = []
        taken = set()
        for index, (row, style) in enumerate(rows):
            style, row_css, size = self._enter(row, style)
            heights.append(_read_length(row, row_css, self.height, size))
            row_fill, row_share = _read_fill(row, row_css), _get_share(row, row_css, 0.5)
            column = 0
            for cell in (cell for cell in row if cell.tag in ("td", "th")):
                while (index, column) in taken:
                    column += 1
                inner, cell_css, size = self._enter(cell, style)
                row_span = min(_read_span(cell, "rowspan"), len(rows) - index)
                column_span = _read_span(cell, "colspan")
                taken.update((index + r, column + c) for r in range(row_span) for c in range(column_span))
                block = _Block(
                    self.read_content(cell, inner),
                    self._order(_read_padding(cell_css, size, padding.value if padding else _CELL_PADDING)),
                    self._order(_read_borders(cell_css, size, (1.0, color, None) if line > 0 else None)),
                    _read_fill(cell, cell_css) or row_fill, share=_get_share(cell, cell_css, row_share),
                    is_collapsed=is_collapsed,
                )
                cells.append(_Cell(
                    block, index, column, row_span, column_span,
                    _read_length(cell, cell_css, self.width, size), _read_length(cell, cell_css, self.height, size),
                ))
                column += column_span
        if not cells:
            return None
        columns: Dict[int, _Length] = {}
        parts = [part for group in elem for part in ([group] if group.tag == "col" else group)]
        for index, column in enumerate(part for part in parts if part.tag == "col"):
            length = _read_length(column, parse_css(column.get("style", "")), self.width, font_size)
            if length:
                columns[index] = length
        borders = self._order(_read_borders(css, font_size, (line, color, None) if line > 0 else None))
        if is_collapsed and any(any(cell.block.borders) for cell in cells):
            borders = [None] * 4  # The cells have the same lines
        margins = css.get("margin", "").split() + [css.get("margin-left"), css.get("margin-right")]
        share = {"center": 0.5, "right": 1.0}.get((elem.get("align") or "").lower(), outer.table_share)
        return _Table(
            cells, heights, columns, 0.0 if is_collapsed else spacing.value if spacing else _CELL_SPACING,
            _Block([], self._order(_read_padding(css, font_size)), borders, _read_fill(elem, css)),
            _read_length(elem, css, self.width, font_size), _read_length(elem, css, self.height, font_size),
            0.5 if "auto" in margins else share, self.is_rtl,
        )


@dataclass
class Area:
    """Where the content of a label goes, and how."""
    w: float
    h: float
    align: str = "center"
    vertical_align: str = "middle"
    wraps: bool = False
    fills_width: bool = False  # The content is as wide as the area. Otherwise it is as large as needed
    fills_height: bool = False
    direction: str = "ltr"  # As in labels
    is_turned: bool = False  # Counterclockwise by 90 degrees
    fill: Optional[str] = None  # Of the whole content
    border: Optional[Border] = None


def _turn(label: Label, area: Area) -> None:
    """Move what was placed as if lines ran from left to right to where it is if they run up or down."""
    x, y, w, h = label.x, label.y, label.w, label.h
    top, left, bottom, right = label.insets
    if area.is_turned:
        label.x, label.y, label.insets = y, area.h - x - w, (right, top, left, bottom)
    elif area.direction == "vertical-rl":
        label.x, label.y, label.insets = area.w - y - h, x, (left, bottom, right, top)
    else:
        label.x, label.y, label.insets = y, x, (left, top, right, bottom)
    label.w, label.h = h, w
    label.vertical = area.is_turned


def lay_out_html(
    root, run: TextRun, area: Area, finish: Callable[[List[TextParagraph]], List[TextParagraph]],
) -> List[Label]:
    """
    Place the content of an element in an area.

    Args:
        run: Format of what HTML does not format
        finish: What to do with all paragraphs before they are measured
    """
    is_vertical = area.direction.startswith("vertical") and not area.is_turned
    is_rtl = area.direction == "rtl"
    reader = _Reader(finish, area.direction if is_vertical or is_rtl else "ltr")
    nodes = reader.read_content(
        root, _Format(run, area.align, can_wrap=area.wraps, table_share=1.0 if is_rtl else 0.0)
    )
    content = _Block(nodes, borders=[area.border] * 4, fill=area.fill)
    # Along the lines and across them, as if they ran from left to right
    w, h = (area.h, area.w) if area.is_turned or is_vertical else (area.w, area.h)
    x_share = {"left": 0.0, "right": 1.0}.get(area.align, 0.5)
    y_share = {"top": 0.0, "bottom": 1.0}.get(area.vertical_align, 0.5)
    fills_width, fills_height = area.fills_width, area.fills_height
    if is_vertical:
        fills_width, fills_height = fills_height, fills_width
        x_share, y_share = y_share, 1 - x_share if area.direction == "vertical-rl" else x_share
    if fills_width:
        width = w
    elif is_vertical:
        width = max(min(content.max_width, w), content.min_width) if area.wraps else content.max_width
    else:
        # draw.io makes labels that do not wrap as narrow as possible
        width = max(min(content.max_width, w), content.min_width) if area.wraps else content.min_width
    height = h if fills_height else content.get_height(width)
    result: List[Label] = []
    content.place((w - width) * x_share, (h - height) * y_share, width, height, h if fills_height else None, result)
    for label in result:
        if area.is_turned or is_vertical:
            _turn(label, area)
        label.direction = area.direction
    return result
