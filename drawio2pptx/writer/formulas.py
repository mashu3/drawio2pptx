"""
Writes formulas as equations of Office.
"""
import copy
import math
import re
from typing import Callable, List, Optional, Tuple

from lxml import etree as ET

from ..formula.mathml import APPLY
from ..formula.size import FONT_SCALE, measure_nodes
from .xml import RELATION_ID, a

_MAX_FONT_SIZE = 400000  # PowerPoint cannot open files with larger ones (hundredths of a point)
_NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"

# Operators that have what they apply to inside of them
_LARGE = set("∑∏∐⋃⋂⋁⋀⨁⨂⨀⨄⨆∫∬∭⨌∮∯∰")
# What they apply to ends at one of these
_LOOSE = set("=≠<>≤≥≈≡∼≃≅∝→⇒⇔⟹⟺∈∉⊂⊆+−±∓,;:")
_OPENING, _CLOSING = set("([{⟨⌊⌈"), set(")]}⟩⌋⌉")

# Marks above or below that become as wide as what they belong to
_WIDE_MARKS = set("⏞⏟⎴⎵⏜⏝→←↔")

_STRIKES = (
    ("horizontalstrike", "strikeH"), ("verticalstrike", "strikeV"),
    ("updiagonalstrike", "strikeBLTR"), ("downdiagonalstrike", "strikeTLBR"),
)

_PAIRS = "⇌⇄"  # Arrows in both directions

# With its marks
_LAST_CHARACTER = re.compile(".[\u0300-\u036f\u20d0-\u20ff]*\\Z", re.DOTALL)

_SCRIPT = 0.73  # Size of characters above something

Relate = Callable[[str], Optional[str]]

# Alphabets that are a style of the letters. All others have a value of their own.
_STYLES = {"normal": "p", "bold": "b", "bold-italic": "bi"}

_LEAVES = ("mi", "mn", "mo", "mtext")
_NOTHING = "\u200b"  # Keeps PowerPoint from showing a box for something missing


def _m(tag: str) -> str:
    return f"{{{_NS_M}}}{tag}"


def _element(tag: str, *children: ET._Element, **attributes: str) -> ET._Element:
    result = ET.Element(_m(tag), {_m(name): value for name, value in attributes.items()})
    result.extend(children)
    return result


def _value(tag: str, value: str) -> ET._Element:
    return _element(tag, val=value)


def _get_variant(node: ET._Element) -> str:
    """The alphabet of a symbol, "normal" if it is upright."""
    is_variable = node.tag == "mi" and len(node.text) == 1
    return node.get("mathvariant") or ("italic" if is_variable else "normal")


def _space(width: float) -> str:
    """A character that is about as wide (em)."""
    for limit, char in ((0.2, "\u2009"), (0.24, "\u205f"), (0.4, "\u2005"), (0.8, "\u2002"), (1.5, "\u2003")):
        if width < limit:
            return char
    return "\u2003" * round(width)


def _make_symbol(text: str) -> ET._Element:
    result = ET.Element("mo")
    result.text = text
    return result


def _make_node(tag: str, children: List[ET._Element], **attributes: str) -> ET._Element:
    """Create an element with copies of the given ones."""
    result = ET.Element(tag, attributes)
    result.extend(copy.deepcopy(children))
    return result


def _make_mark(base: ET._Element, mark: str) -> ET._Element:
    """Something with a line above or below."""
    if mark == "‾":
        return _make_node("mover", [base, _make_symbol(mark)], accent="true")
    return _make_node("munder", [base, _make_symbol(mark)], accentunder="true")


def _pad(nodes: List[ET._Element], **size: str) -> ET._Element:
    """Something that is drawn as if it had no width or height."""
    return _make_node("mpadded", nodes, **size)


def _make_strut(nodes: List[ET._Element]) -> ET._Element:
    """Something invisible without a width, which is as high as the given nodes."""
    return _pad([_make_node("mphantom", nodes)], width="0")


def _align(cells: List[List[ET._Element]], sides: List[str], has_gaps: bool) -> List[ET._Element]:
    """
    Join the cells of a line of a table. PowerPoint centers all columns of a real table, but it can align lines
    at every other character &. Those in between only separate the columns.
    """
    result: List[ET._Element] = []
    for index, (cell, side) in enumerate(zip(cells, sides)):
        if index:
            # Without gaps, only pairs of columns have some space between them
            result.append(_make_symbol("&\u2003" if has_gaps else "&\u2003\u2003" if side == "right" else "&"))
        if has_gaps:
            result += [_make_symbol("&"), *cell] if side == "left" else [*cell, _make_symbol("&")]
        else:
            result += cell
    return result


class _FormulaWriter:
    def __init__(self, run_format: ET._Element, relate: Relate):
        self.run_format = run_format
        self.relate = relate
        self.link: Optional[str] = None
        self.shift = 0.0  # How far characters are moved up, relative to the font size
        self.color: Optional[str] = None
        self.background: Optional[str] = None

    # ---- text ----
    def make_format(self, variant: str = "normal") -> ET._Element:
        """The format of the characters."""
        result = copy.deepcopy(self.run_format)
        result.set("b", str(int("bold" in variant)))
        result.set("i", str(int("italic" in variant)))
        if self.color:
            result.find(f"{a('solidFill')}/{a('srgbClr')}").set("val", self.color)
        if self.background:
            highlight = result.find(a("highlight"))
            if highlight is not None:
                result.remove(highlight)
            highlight = ET.Element(a("highlight"))
            color = ET.SubElement(highlight, a("srgbClr"), val=self.background)
            # As transparent as the characters
            color.extend(copy.deepcopy(result.findall(f"{a('solidFill')}/{a('srgbClr')}/{a('alpha')}")))
            result.find(a("latin")).addprevious(highlight)
        return result

    def write_text(
        self, text: str, variant: str = "normal", is_formula: bool = True, spacing: float = 0.0, line: str = "",
    ) -> ET._Element:
        """
        Write characters with an alphabet, as a part of the formula or as a text in it. They can have space after
        each of them, relative to the font size, and a line below.
        """
        if not is_formula:
            properties = [_element("rPr", _element("nor"))]
        elif variant == "italic":
            properties = []
        elif variant in _STYLES:
            properties = [_element("rPr", _value("sty", _STYLES[variant]))]
        else:
            properties = [_element("rPr", _value("scr", variant), _value("sty", "p"))]
        content = _element("t")
        content.text = text
        text_format = self.make_format(variant)
        size = int(text_format.get("sz"))
        if spacing:
            text_format.set("spc", str(math.floor(spacing * size + 0.5)))
        if line:
            text_format.set("u", line)
        if self.shift:  # This also makes characters smaller, by a third
            text_format.set("sz", str(math.floor(size * 1.5 + 0.5)))
            text_format.set("baseline", str(math.floor(self.shift / 1.5 * 100000 + 0.5)))
        if self.link:
            ET.SubElement(text_format, a("hlinkClick"), {RELATION_ID: self.link})
        return _element("r", *properties, text_format, content)

    def write_leaf_group(self, nodes: List[ET._Element]) -> List[ET._Element]:
        """Write symbols and spaces, together if they have the same format."""
        groups: List[Tuple[str, str, bool, float]] = []
        for node in nodes:
            width = float(node.get("width")[:-2]) if node.tag == "mspace" else 0.0
            if width < 0:
                if groups:  # Only a character can have less space after it
                    text, *kind, spacing = groups.pop()
                    start = _LAST_CHARACTER.search(text).start()
                    if start:
                        groups.append((text[:start], *kind, 0.0))
                    groups.append((text[start:], *kind, spacing + width))
                continue
            text = _space(width) if node.tag == "mspace" else (node.text or "").replace(APPLY, "")
            group = (_get_variant(node), node.tag != "mtext", 0.0)
            if groups and groups[-1][1:] == group:
                groups[-1] = (groups[-1][0] + text, *group)
            elif text:
                groups.append((text, *group))
        return [self.write_text(*group) for group in groups]

    # ---- rows ----
    def write_row(self, nodes: List[ET._Element]) -> List[ET._Element]:
        result: List[ET._Element] = []
        leaves: List[ET._Element] = []
        position = 0
        while position < len(nodes):
            node = nodes[position]
            position += 1
            following = nodes[position] if position < len(nodes) else None
            is_function = following is not None and following.text == APPLY and position + 1 < len(nodes)
            if node.tag in (*_LEAVES, "mspace") and not is_function and node.text not in _LARGE:
                leaves.append(node)
                continue
            result += self.write_leaf_group(leaves)
            leaves = []
            if is_function:
                # The next one may be a function itself
                end = position + 2
                while end + 1 < len(nodes) and nodes[end].text == APPLY:
                    end += 2
                result.append(self.structure(
                    "func", [], ("fName", [node]), ("e", nodes[position + 1:end]),
                ))
                position = end
            elif self.is_large(node):
                end = self.find_operand(nodes, position)
                result.append(self.write_large(node, nodes[position:end]))
                position = end
            else:
                result += self.write_node(node)
        return result + self.write_leaf_group(leaves)

    @staticmethod
    def is_large(node: ET._Element) -> bool:
        base = node[0] if node.tag in ("msub", "msup", "msubsup", "munder", "mover", "munderover") else node
        return base.tag == "mo" and (base.text or "") in _LARGE

    @staticmethod
    def find_operand(nodes: List[ET._Element], start: int) -> int:
        """Return where the part ends that a large operator applies to."""
        depth = 0
        for index in range(start, len(nodes)):
            text = nodes[index].text if nodes[index].tag == "mo" else None
            if text in _OPENING:
                depth += 1
            elif text in _CLOSING:
                depth -= 1
            if depth < 0 or depth == 0 and text in _LOOSE and index > start:
                return index
        return len(nodes)

    # ---- structures ----
    def structure(self, tag: str, properties: List[ET._Element], *parts) -> ET._Element:
        """Create an element with properties, which also set the color of its lines, and with named parts."""
        control = _element("ctrlPr", self.make_format())
        result = _element(tag, _element(f"{tag}Pr", *properties, control))
        for name, nodes in parts:
            result.append(_element(name, *(self.write_row(nodes) or [self.write_text(_NOTHING)])))
        return result

    def write_large(self, node: ET._Element, operand: List[ET._Element]) -> ET._Element:
        has_scripts = node.tag != "mo"
        lower = [node[1]] if has_scripts and node.tag not in ("msup", "mover") else []
        upper = [node[-1]] if has_scripts and node.tag not in ("msub", "munder") else []
        result = self.structure("nary", [
            _value("chr", node[0].text if has_scripts else node.text),
            _value("limLoc", "undOvr" if node.tag.startswith(("mu", "mo")) and has_scripts else "subSup"),
            _value("subHide", str(int(not lower))), _value("supHide", str(int(not upper))),
        ], ("sub", lower), ("sup", upper), ("e", operand))
        for name, nodes in (("sub", lower), ("sup", upper)):
            if not nodes:
                part = result.find(_m(name))
                part[:] = []
        return result

    def write_node(self, node: ET._Element) -> List[ET._Element]:
        """Write one element of MathML."""
        children = list(node)
        tag = node.tag
        if tag in _LEAVES or tag == "mspace":
            return self.write_leaf_group([node])
        if tag == "mrow":
            return [self.write_fence(children)] if children and children[0].get("fence") else self.write_row(children)
        if tag == "mstyle":
            before = self.color, self.background, self.link
            self.color = (node.get("mathcolor") or "")[1:] or self.color
            self.background = (node.get("mathbackground") or "")[1:] or self.background
            self.link = self.relate(node.get("href")) if node.get("href") else self.link
            result = self.write_row(children)
            self.color, self.background, self.link = before
            return result
        if tag == "mfrac":
            kind = [_value("type", "noBar")] if node.get("linethickness") == "0" else []
            return [self.structure("f", kind, ("num", children[:1]), ("den", children[1:]))]
        if tag in ("msqrt", "mroot"):
            hidden = [_value("degHide", "1")] if tag == "msqrt" else []
            result = self.structure("rad", hidden, ("deg", children[1:]), ("e", children[:1]))
            if hidden:
                result.find(_m("deg"))[:] = []
            return [result]
        if tag == "msub":
            return [self.structure("sSub", [], ("e", children[:1]), ("sub", children[1:]))]
        if tag == "msup":
            return [self.structure("sSup", [], ("e", children[:1]), ("sup", children[1:]))]
        if tag == "msubsup":
            return [self.structure("sSubSup", [], ("e", children[:1]), ("sub", children[1:2]), ("sup", children[2:]))]
        if tag == "mtable":
            return self.write_table(node)
        if tag == "menclose":
            return [self.write_box(node)]
        if tag == "mpadded" and node.get("voffset"):
            # Only characters can be moved up or down
            before, inside = self.shift, {part.tag for child in children for part in child.iter()}
            if inside <= {*_LEAVES, "mspace", "mrow", "mstyle"}:
                self.shift += float(node.get("voffset")[:-2])
            result = self.write_row(children)
            self.shift = before
            return result
        if tag == "dashes":
            # As wide as the given width. Above something, characters are smaller
            count = max(math.floor(float(node.get("width")) / _SCRIPT * 4 + 0.5), 1)
            return [self.write_text("\u2003" * (count // 4) + "\u2005" * (count % 4), line="dash")]
        if tag == "mpadded":
            is_hidden = len(children) == 1 and children[0].tag == "mphantom"
            sizes = [("width", "zeroWid"), ("height", "zeroAsc"), ("depth", "zeroDesc")]
            properties = [_value("show", str(int(not is_hidden)))]
            properties += [_value(name, "1") for size, name in sizes if node.get(size)]
            return [self.structure("phant", properties, ("e", list(children[0]) if is_hidden else children))]
        if tag == "mphantom":
            return [self.structure("phant", [_value("show", "0")], ("e", children))]
        return [self.write_limits(node)]

    def write_fence(self, children: List[ET._Element]) -> ET._Element:
        separators = [child.text for child in children if child.get("separator")]
        properties = [_value("begChr", children[0].text or "")]
        if separators:
            properties.append(_value("sepChr", separators[0]))
        properties.append(_value("endChr", children[-1].text or ""))
        parts = [("e", [child]) for child in children[1:-1] if not child.get("separator")]
        return self.structure("d", properties, *parts)

    def write_limits(self, node: ET._Element) -> ET._Element:
        """Write something with marks or other things above or below."""
        base, *marks = node
        if node.get("accent") or node.get("accentunder"):
            return self.write_mark(base, marks[0].text, node.tag == "mover")
        lower = marks[0] if node.tag != "mover" else None
        upper = marks[-1] if node.tag != "munder" else None
        if base.get("stretchy") and base.text in _PAIRS:
            return self.write_pair(upper, lower)
        if base.get("stretchy"):
            # An arrow that is as long as the text above it
            space = ET.Element("mspace", width="0.5em")
            label = [space, upper if upper is not None else ET.Element("mrow"), copy.deepcopy(space)]
            result = self.write_group(label, base.text, "bot", "bot")
        else:
            result = None if upper is None else self.structure("limUpp", [], ("e", [base]), ("lim", [upper]))
        if lower is None:
            return result
        if base.get("accentunder") and base[1].text in _WIDE_MARKS:
            # PowerPoint for Mac draws braces lower than it thinks, so an invisible line keeps the text below them
            lower = ET.Element("mtable")
            for cell in (_make_strut([_make_symbol("x")]), marks[0]):
                ET.SubElement(ET.SubElement(lower, "mtr"), "mtd").append(copy.deepcopy(cell))
        outer = self.structure("limLow", [], ("e", [base]), ("lim", [lower]))
        if result is not None:
            outer.find(_m("e"))[:] = [result]
        return outer

    def write_pair(self, upper: Optional[ET._Element], lower: Optional[ET._Element]) -> ET._Element:
        """Write arrows in both directions as two of them, since only single arrows become as long as their text."""
        labels = [[] if label is None else [label] for label in (upper, lower)]
        width, other = (measure_nodes(label)[0] for label in labels)
        space = ET.Element("mspace", width=f"{max(other - width, 0) / 2 + 0.5:.3f}em")
        inner = self.write_group([space, *labels[0], copy.deepcopy(space)], "→", "bot", "bot")
        arrows = self.write_group([], "←", "bot", "bot")
        arrows.find(_m("e"))[:] = [inner]
        if lower is None:
            return arrows
        result = self.structure("limLow", [], ("e", []), ("lim", labels[1]))
        result.find(_m("e"))[:] = [arrows]
        return result

    def write_group(self, nodes: List[ET._Element], char: str, position: str, line: str) -> ET._Element:
        """Write something with a wide character above ("top") or below ("bot"). One of them is on the line."""
        properties = [_value("chr", char), _value("pos", position), _value("vertJc", line)]
        return self.structure("groupChr", properties, ("e", nodes))

    def write_mark(self, base: ET._Element, mark: str, is_above: bool) -> ET._Element:
        position = "top" if is_above else "bot"
        if mark in ("‾", "_"):
            return self.structure("bar", [_value("pos", position)], ("e", [base]))
        if mark in _WIDE_MARKS:
            return self.write_group([base], mark, position, "bot" if is_above else "top")
        return self.structure("acc", [_value("chr", mark)], ("e", [base]))

    def write_box(self, node: ET._Element) -> ET._Element:
        notation = node.get("notation").split()
        properties = []
        if "box" not in notation:
            sides = [("top", "Top"), ("bottom", "Bot"), ("left", "Left"), ("right", "Right")]
            properties = [_value(f"hide{name}", "1") for side, name in sides if side not in notation]
        properties += [_value(name, "1") for strike, name in _STRIKES if strike in notation]
        content = self.write_row(list(node)) or [self.write_text(_NOTHING)]
        before, self.color = self.color, (node.get("mathcolor") or "")[1:] or self.color
        result = self.structure("borderBox", properties, ("e", []))
        self.color = before
        result.find(_m("e"))[:] = content
        return result

    def write_table_with_lines(
        self, rows: List[List[List[ET._Element]]], sides: List[str], lines: List[int],
    ) -> ET._Element:
        """Write a table with vertical lines as tables next to each other. In each, rows are as high as in all."""
        gap = ET.Element("mspace", width="0.25em")
        parts = []
        for start, end in zip([0, *lines], [*lines, len(sides)]):
            part = ET.Element("mtable", columnalign=" ".join(sides[start:end]))
            for cells in rows:
                line = ET.SubElement(part, "mtr")
                for index in range(start, end):
                    ET.SubElement(line, "mtd").extend(copy.deepcopy(cells[index] if index < len(cells) else []))
                others = [node for cell in (*cells[:start], *cells[end:]) for node in cell]
                line[-1].append(_make_strut(others))
            parts.append(("e", [gap, part, gap]))
        properties = [_value("begChr", ""), _value("sepChr", "|"), _value("endChr", "")]
        return self.structure("d", properties, *parts)

    def write_table(self, node: ET._Element) -> List[ET._Element]:
        """Write a table. Its horizontal lines are drawn over it."""
        lines = ["none", *(node.get("rowlines") or "").split()]
        lines += ["none"] * (len(node) + 1 - len(lines))
        if set(lines) == {"none"}:
            return [self.write_columns(node)]
        size = {"height": "0", "depth": "0"}
        plain = _make_node("mtable", list(node), **node.attrib)
        plain.attrib.pop("rowlines")
        for index, line in enumerate(plain):  # Rows next to a line are higher, to have some space around it
            height = _make_node("mrow", [part for cell in line for part in cell])
            if lines[index] != "none":
                height = _make_mark(height, "‾")
            if lines[index + 1] != "none":
                height = _make_mark(height, "_")
            line[-1].append(_make_strut([height]))
        content = self.write_columns(plain)
        width = _pad([_make_node("mphantom", [plain])], **size)
        rows = []
        for index, line in enumerate(plain):
            strut = line[-1][-1]
            rows.append([strut])
            if lines[index] == "none":
                continue
            bar = _make_node("mrow", [strut, width])
            if lines[index] == "dashed":  # Lines of texts can be dashed, but they are not as wide as something else
                dashes = ET.Element("dashes", width=str(measure_nodes([plain])[0]))
                bar = _make_node("mover", [bar, dashes])
            else:
                bar = _make_mark(bar, "‾")
            rows[-1].append(_pad([bar], width="0", **size))
        if content.tag == _m("m"):
            overlay = self.write_matrix([[cell] for cell in rows], 1)
        else:
            overlay = self.structure("eqArr", [], *(("e", cell) for cell in rows))
        result = self.structure("phant", [_value("show", "1"), _value("zeroWid", "1")], ("e", []))
        result.find(_m("e"))[:] = [overlay]
        return [result, content]

    def write_columns(self, node: ET._Element) -> ET._Element:
        rows = [[list(cell) for cell in line] for line in node]
        count = max(map(len, rows))
        sides = (node.get("columnalign") or "center").split()
        sides += sides[-1:] * (count - len(sides))
        lines = [index for index, line in enumerate((node.get("columnlines") or "").split(), 1) if line == "solid"]
        if lines:
            return self.write_table_with_lines(rows, sides, [index for index in lines if index < count])
        if count == 1 and sides[0] == "center":
            return self.structure("eqArr", [], *(("e", cells[0]) for cells in rows))
        if "center" not in sides or node.get("columnspacing"):
            has_gaps = not node.get("columnspacing")
            return self.structure("eqArr", [], *(("e", _align(cells, sides, has_gaps)) for cells in rows))
        return self.write_matrix(rows, count)

    def write_matrix(self, rows: List[List[List[ET._Element]]], count: int) -> ET._Element:
        columns = _element("mc", _element("mcPr", _value("count", str(count)), _value("mcJc", "center")))
        result = self.structure("m", [_value("plcHide", "1"), _element("mcs", columns)])
        for cells in rows:
            cells += [[]] * (count - len(cells))
            result.append(_element("mr", *(
                _element("e", *(self.write_row(cell) or [self.write_text(_NOTHING)])) for cell in cells
            )))
        return result


def write_formula(run: ET._Element, formula: str, align: str, relate: Relate, margin: float = 0.0) -> None:
    """
    Replace a run by a formula. Programs that cannot show it keep the run, which has its source.

    Args:
        run: The run, with the size and color for the formula
        formula: The formula in MathML
        align: Position of formulas with a line of their own
        relate: Returns the ID of the relation to a link, or None if the link is not supported
        margin: Space before the formula, relative to the font size
    """
    run_format = copy.deepcopy(run.find(a("rPr")))
    for name in ("u", "strike", "spc", "baseline"):
        run_format.attrib.pop(name, None)
    for child in list(run_format):
        if child.tag not in (a("solidFill"), a("effectLst"), a("highlight")):
            run_format.remove(child)
    run_format.set("sz", str(min(math.floor(int(run_format.get("sz")) * FONT_SCALE + 0.5), _MAX_FONT_SIZE)))
    ET.SubElement(run_format, a("latin"), typeface="Cambria Math")

    tree = ET.fromstring(formula)
    if margin:
        tree.insert(0, ET.Element("mspace", width=f"{margin / FONT_SCALE}em"))
    content = _element("oMath", *_FormulaWriter(run_format, relate).write_row(list(tree)))
    if tree.get("display") == "block":
        side = align if align in ("left", "right") else "center"
        content = _element("oMathPara", _element("oMathParaPr", _value("jc", side)), content)

    alternatives = ET.Element(f"{{{_NS_MC}}}AlternateContent", nsmap={"mc": _NS_MC, "a14": _NS_A14, "m": _NS_M})
    run.addprevious(alternatives)
    choice = ET.SubElement(alternatives, f"{{{_NS_MC}}}Choice", Requires="a14")
    ET.SubElement(choice, f"{{{_NS_A14}}}m").append(content)
    ET.SubElement(alternatives, f"{{{_NS_MC}}}Fallback").append(run)
