"""
Finds the XML of draw.io in files: .drawio files, and images and pages that contain a copy of their diagram.
"""
import base64
import json
import re
import struct
import zlib
from typing import Iterator, Optional
from urllib.parse import unquote

from lxml import etree as ET
from lxml import html as lxml_html

from ..untrusted import MAX_INFLATED_BYTES, clean_text, inflate, parse_xml

_PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"
_KEYWORDS = (b"mxfile", b"mxGraphModel")
_EMPTY = b"<mxfile/>"
_STREAM = re.compile(rb"(?<!end)stream\r?\n")
_ENCODED_END = b"%3C%2Fmxfile%3E"
_MAX_STREAM_BYTES = 5 * MAX_INFLATED_BYTES  # Of all streams of a PDF file together


def _inflate(data: bytes) -> Optional[bytes]:
    """Decompress data with or without the header of zlib. Anything after it is ignored."""
    for window in (15, -15):
        try:
            return inflate(data, window)
        except zlib.error:
            continue
        except ValueError:
            return None  # Too large
    return None


def _decode_percent(text: str) -> str:
    """Remove the percent-encoding, which some versions of draw.io have used twice."""
    for _ in range(2):
        if text.startswith("%"):
            text = unquote(text)
    return text


def _read_png(data: bytes) -> Optional[str]:
    position = len(_PNG_SIGNATURE)
    while position + 8 <= len(data):
        size, kind = struct.unpack(">I4s", data[position:position + 8])
        content = data[position + 8:position + 8 + size]
        position += size + 12
        keyword, _, value = content.partition(b"\0")
        if kind not in (b"tEXt", b"zTXt") or keyword not in _KEYWORDS:
            continue
        if kind == b"zTXt":
            value = (_inflate(value[1:]) or b"").replace(b"+", b" ")
        return _decode_percent(value.decode("utf-8", "replace"))
    return None


def _find_streams(data: bytes) -> Iterator[bytes]:
    """The decompressed streams of a PDF file."""
    total = 0
    match = _STREAM.search(data)
    while match and total < _MAX_STREAM_BYTES:
        end = data.find(b"endstream", match.end())
        if end < 0:
            return
        content = _inflate(data[match.end():end])
        total += len(content or b"")
        if content:
            yield content
        match = _STREAM.search(data, end)


def _read_pdf(data: bytes) -> Optional[str]:
    # An attached file, or the subject of the document: as text, or as UTF-16 in hexadecimal digits
    start = data.find(b"%3Cmxfile")
    end = data.find(_ENCODED_END, start) if start >= 0 else -1
    if end >= 0:
        text = data[start:end + len(_ENCODED_END)]
        return _decode_percent(re.sub(rb"\\([^\r\n])|\\?[\r\n]", rb"\1", text).decode("latin-1"))
    for content in _find_streams(data):
        if content.lstrip().startswith((b"<mxfile", b"<mxGraphModel")):
            return content.decode("utf-8", "replace")
        match = re.search(rb"/Subject\s*<FEFF([0-9A-Fa-f\s]+)>", content)
        subject = bytes.fromhex(match.group(1).decode()).decode("utf-16-be", "replace") if match else ""
        if subject.startswith("%3Cmx"):
            return _decode_percent(subject)
    return None


def _read_svg(root: ET._Element) -> Optional[str]:
    content = (root.get("content") or "").strip()
    if content and content[0] not in "<%":
        try:
            content = base64.b64decode(content).decode("utf-8", "replace")
        except ValueError:
            return None
    return _decode_percent(content) or None


def _read_html(data: bytes) -> Optional[str]:
    try:
        root = lxml_html.fromstring(data, parser=lxml_html.HTMLParser(huge_tree=True, encoding="utf-8"))
    except (ET.ParserError, ValueError):
        return None
    for element in root.xpath("//*[@data-mxgraph]"):
        try:
            xml = json.loads(element.get("data-mxgraph")).get("xml")
        except (ValueError, AttributeError):
            continue
        if xml:
            return xml
    return None


def read_root(data: bytes) -> ET._Element:
    """
    Return the root element of the draw.io XML in the content of a file.

    It is an empty <mxfile> for an image without a diagram. Raises ParseError if the file is something else.
    """
    text: Optional[str]
    if data.startswith(_PNG_SIGNATURE):
        text = _read_png(data)
    elif data.startswith(b"%PDF-"):
        text = _read_pdf(data)
    else:
        error = None
        try:
            root = parse_xml(data)
            if not isinstance(root.tag, str) or ET.QName(root).localname not in ("svg", "html"):
                return root
            text = _read_svg(root) if ET.QName(root).localname == "svg" else _read_html(data)
        except ET.ParseError as e:
            error, text = e, _read_html(data)
        if text is None and error:
            raise error
    return parse_xml(clean_text(text).encode("utf-8") if text else _EMPTY)
