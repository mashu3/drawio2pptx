"""
Fills in placeholders such as %name% in the labels and tooltips of shapes with custom data.
"""
import datetime
import re
from typing import Dict, Optional

from lxml import etree as ET

from .geometry import parse_geometry

_OBJECT_TAGS = ("UserObject", "object")
_PLACEHOLDER = re.compile("%(date{[^{}\n\r\u2028\u2029]*}|[^%{}\"'=;]+)%")
_PAGE_COUNTER = re.compile(r"(pagecount|pagenumber)\s*([+-])\s*([0-9]{1,9})")
_DATE_PART = re.compile(r"d{1,4}|m{1,4}|yy(?:yy)?|HH?|hh?|MM?|ss?|TT?|tt?|\"[^\"]*\"|'[^']*'")


def _format_date(now: datetime.datetime, pattern: str) -> str:
    """Format a date like draw.io, for example yyyy-mm-dd or dddd, mmmm d, yyyy."""
    parts = {
        "d": now.day, "dd": f"{now.day:02}", "ddd": now.strftime("%A")[:3], "dddd": now.strftime("%A"),
        "m": now.month, "mm": f"{now.month:02}", "mmm": now.strftime("%B")[:3], "mmmm": now.strftime("%B"),
        "yy": f"{now.year % 100:02}", "yyyy": now.year, "H": now.hour, "HH": f"{now.hour:02}",
        "h": now.hour % 12 or 12, "hh": f"{now.hour % 12 or 12:02}", "M": now.minute, "MM": f"{now.minute:02}",
        "s": now.second, "ss": f"{now.second:02}", "tt": "am" if now.hour < 12 else "pm",
    }
    parts.update(t=parts["tt"][0], T=parts["tt"][0].upper(), TT=parts["tt"].upper())
    return _DATE_PART.sub(lambda match: str(parts.get(match[0], match[0][1:-1])), pattern)


def _get_variable(name: str, variables: Dict[str, str]) -> Optional[str]:
    """The value of a name that does not depend on the shape."""
    counter = _PAGE_COUNTER.fullmatch(name)
    if counter and counter[1] in variables:
        return str(int(variables[counter[1]]) + int(counter[2] + counter[3]))
    now = datetime.datetime.now()
    if name.startswith("date{"):
        return _format_date(now, name[5:-1])
    formats = {"date": "%x", "time": "%X", "timestamp": "%x %X"}
    return now.strftime(formats[name]) if name in formats else variables.get(name)


def fill_in_placeholders(page: ET._Element, variables: Dict[str, str]) -> None:
    """
    Replace the placeholders of all shapes that have them turned on.

    A name is looked up in the data of the shape, then in that of its parents, and then in the variables.
    """
    cells = {cell.get("id"): cell for cell in page.iter("mxCell")}

    def look_up(cell: ET._Element, name: str) -> Optional[str]:
        if name == "id":
            return cell.get("id")
        if name in ("width", "height") and cell.get("vertex") == "1":
            geometry = parse_geometry(cell)
            return f"{round(geometry[2 if name == 'width' else 3], 2):.12g}" if geometry else None
        current, seen = cell, set()
        while current is not None and current not in seen:
            seen.add(current)
            data = current.getparent()
            if data.tag in _OBJECT_TAGS and name in data.attrib:
                return data.get(name)
            current = cells.get(current.get("parent"))
        return _get_variable(name, variables)

    for wrapper in page.iter(*_OBJECT_TAGS):
        cell = wrapper.find("mxCell")
        if cell is None or wrapper.get("placeholders") != "1":
            continue

        def replace(match: "re.Match[str]", cell: ET._Element = cell) -> str:
            text, name = match[0], match[1]
            if name in ("label", "tooltip"):
                return text
            if match.string[:match.start()].endswith("%"):
                return text[1:]  # %%name% stands for %name%
            value = look_up(cell, name)
            return text if value is None else value

        for key in ("value", "tooltip"):
            if cell.get(key):
                cell.set(key, _PLACEHOLDER.sub(replace, cell.get(key)))
