"""
draw.io stencil library access.

draw.io describes most library icons (AWS, Azure, Cisco, ...) as vector stencils and
ships all of them in one file, ``stencils.min.js``. This module downloads that file,
caches it locally and looks up single stencils by their draw.io shape name. The scripts
of the shapes that draw.io draws in code are downloaded in the same way, one file for each
library. No stencil data and no script is distributed with drawio2pptx.

A fixed, tested release is used first. Only shapes missing from it are looked up in the
current draw.io version, so a format change there cannot break shapes that already work.
"""
import base64
import binascii
import hashlib
import logging
import re
import struct
import time
import urllib.request
import zlib
from pathlib import Path
from typing import Callable, Dict, List, Optional
from urllib.parse import unquote

from lxml import etree as ET

from ..config import ConversionConfig, default_config
from ..logger import ConversionLogger
from ..untrusted import inflate, parse_xml
from .script import ScriptError
from .shape_scripts import ShapeScripts, find_script

DRAWIO_VERSION = "v32.8.2"
_BUNDLE_URL = "https://raw.githubusercontent.com/jgraph/drawio/{ref}/src/main/webapp/js/stencils.min.js"
_SCRIPT_URL = f"https://raw.githubusercontent.com/jgraph/drawio/{DRAWIO_VERSION}/src/main/webapp/shapes/{{name}}.js"
PINNED_URL = _BUNDLE_URL.format(ref=DRAWIO_VERSION)
LATEST_URL = _BUNDLE_URL.format(ref="dev")
_MAX_INLINE_BYTES = 10 * 2 ** 20  # Of a stencil in a style
_LATEST_MAX_AGE_SECONDS = 24 * 60 * 60
_DOWNLOAD_TIMEOUT_SECONDS = 30

_ENTRY_RE = re.compile(r"f\['([^']+)'\]\s*=\s*'([^']*)'")
_DRAW_TAGS = frozenset({
    "move", "line", "quad", "curve", "arc", "rect", "roundrect",
    "ellipse", "text", "image", "include-shape",
})
_X_ATTRS = frozenset({"x", "x1", "x2", "x3"})
_Y_ATTRS = frozenset({"y", "y1", "y2", "y3"})

_log = logging.getLogger("drawio2pptx")


def _normalize_name(name: str) -> str:
    return name.strip().lower().replace(" ", "_")


def decode_stencils(data: bytes, root_only: bool = False) -> ET._Element:
    """
    Decode one library of the bundle into its ``<shapes>`` element.

    The layout follows ``decode`` in draw.io's stencils.min.js: five streams (operations,
    x values, y values, other numbers, strings). Numbers are zigzag varints in 1/1000
    units, stored as the difference from the previous value.
    """
    sizes = struct.unpack(">5I", data[:20])
    streams = []
    offset = 20
    for size in sizes:
        streams.append(data[offset:offset + size])
        offset += size
    ops = streams[0]
    strings = streams[4].decode("utf-8").split("\0")
    positions = [0, 0, 0, 0]
    next_string = 0
    tag_names: List[str] = []
    attr_names: List[str] = []
    root = ET.Element("root")
    current = root
    x = y = 0
    previous: Dict[tuple, int] = {}

    def read_number(stream: int) -> int:
        value = shift = 0
        while True:
            byte = streams[stream][positions[stream]]
            positions[stream] += 1
            value |= (byte & 127) << shift
            shift += 7
            if not byte & 128:
                return -(value + 1) // 2 if value & 1 else value // 2

    while positions[0] < len(ops):
        op = ops[positions[0]]
        positions[0] += 1
        if op == 255:
            current = current.getparent()
            continue
        if op >> 1 == len(tag_names):
            tag_names.append(strings[next_string])
            next_string += 1
        tag = tag_names[op >> 1]
        element = ET.SubElement(current, tag)
        attr_count = ops[positions[0]]
        positions[0] += 1
        if tag == "shape":
            x = y = 0
            previous = {}
        for _ in range(attr_count):
            attr_id = ops[positions[0]]
            is_number = ops[positions[0] + 1] if attr_id < len(attr_names) else None
            positions[0] += 1
            if attr_id == len(attr_names):
                attr_names.append(strings[next_string])
                next_string += 1
                is_number = ops[positions[0]]
            positions[0] += 1
            attr = attr_names[attr_id]
            if not is_number:
                element.set(attr, strings[next_string])
                next_string += 1
                continue
            if tag in _DRAW_TAGS and attr in _X_ATTRS:
                x += read_number(1)
                value = x
            elif tag in _DRAW_TAGS and attr in _Y_ATTRS:
                y += read_number(2)
                value = y
            else:
                value = previous.get((tag, attr), 0) + read_number(3)
                previous[(tag, attr)] = value
            element.set(attr, str(value // 1000) if value % 1000 == 0 else str(value / 1000))
        if root_only:
            return element
        if not op & 1:
            current = element
    return root[0]


def read_inline_stencil(shape: str) -> Optional[ET._Element]:
    """Read a stencil that is part of a style: stencil(…) with compressed XML. Returns None if unreadable."""
    try:
        data = base64.b64decode(shape[len("stencil("):].rstrip(")"))
        stencil = parse_xml(unquote(inflate(data, limit=_MAX_INLINE_BYTES).decode("utf-8")))
    except (ValueError, zlib.error, ET.ParseError):
        return None
    return stencil if stencil.tag == "shape" else None


class StencilBundle:
    """All stencil libraries of one draw.io version. Libraries are decoded on first use."""

    def __init__(self, text: str):
        self._data: Dict[str, bytes] = {}
        self._shapes: Dict[str, Dict[str, ET._Element]] = {}
        for _, encoded in _ENTRY_RE.findall(text):
            data = zlib.decompress(base64.b64decode(encoded), -15)
            name = decode_stencils(data, root_only=True).get("name")
            if name:
                self._data[name.lower()] = data
        if not self._data:
            raise ValueError("no stencil libraries found")

    def find(self, shape_name: str) -> Optional[ET._Element]:
        words = shape_name.lower().split(".")
        # Names of shapes can contain dots themselves, e.g. "last.fm"
        for count in range(len(words) - 1, 0, -1):
            library, name = ".".join(words[:count]), ".".join(words[count:])
            if library not in self._data:
                continue
            if library not in self._shapes:
                self._shapes[library] = {
                    _normalize_name(shape.get("name") or ""): shape
                    for shape in decode_stencils(self._data[library]).iter("shape")
                }
            stencil = self._shapes[library].get(_normalize_name(name))
            if stencil is not None:
                return stencil
        return None


# Parsed bundles are shared between conversions in the same process.
_bundles: Dict[str, StencilBundle] = {}
_scripts: Dict[str, ShapeScripts] = {}


def _download(url: str) -> bytes:
    request = urllib.request.Request(url, headers={"User-Agent": "drawio2pptx/1.0"})
    with urllib.request.urlopen(request, timeout=_DOWNLOAD_TIMEOUT_SECONDS) as response:
        return response.read()


def _check_bundle(data: bytes) -> None:
    StencilBundle(data.decode("utf-8"))


def _check_script(data: bytes) -> None:
    if not data.strip():
        raise ScriptError("the file is empty")


class StencilLibrary:
    """Finds stencils by draw.io shape name (e.g. ``mxgraph.aws4.s3``)."""

    def __init__(self, config: Optional[ConversionConfig] = None, logger: Optional[ConversionLogger] = None):
        self._config = config or default_config
        self._logger = logger
        self._unavailable = set()

    def find(self, shape_name: Optional[str]) -> Optional[ET._Element]:
        if not shape_name or not shape_name.lower().startswith("mxgraph."):
            return None
        for url, max_age in ((PINNED_URL, None), (LATEST_URL, _LATEST_MAX_AGE_SECONDS)):
            bundle = self._bundle(url, max_age)
            stencil = bundle.find(shape_name) if bundle else None
            if stencil is not None:
                return stencil
        return None

    def find_scripts(self, shape_type: str) -> Optional[ShapeScripts]:
        """The scripts that draw this shape, or None if draw.io has none for it."""
        file = find_script(shape_type)
        if file is None or file in self._unavailable:
            return None
        if file not in _scripts:
            scripts = ShapeScripts()
            try:
                scripts.load(self._load(_SCRIPT_URL.format(name=file), None, _check_script).decode("utf-8"))
            except (OSError, ValueError, ScriptError) as e:
                self._unavailable.add(file)
                if self._logger:
                    self._logger.warning(f"Could not load the draw.io shapes '{file}': {e}")
                return None
            _scripts[file] = scripts
        return _scripts[file] if shape_type in _scripts[file].shapes else None

    def _bundle(self, url: str, max_age: Optional[float]) -> Optional[StencilBundle]:
        if url in _bundles:
            return _bundles[url]
        if url in self._unavailable:
            return None
        try:
            _bundles[url] = StencilBundle(self._load(url, max_age, _check_bundle).decode("utf-8"))
            return _bundles[url]
        except (OSError, ValueError, IndexError, struct.error, zlib.error, binascii.Error) as e:
            self._unavailable.add(url)
            if self._logger:
                self._logger.warning(f"Could not load the draw.io stencils from {url}: {e}")
            return None

    def _load(self, url: str, max_age: Optional[float], check: Callable[[bytes], None]) -> bytes:
        if not self._config.image_cache_enabled:
            return _download(url)
        name = hashlib.sha256(url.encode("utf-8")).hexdigest()[:16]
        path = Path(self._config.image_cache_dir).expanduser() / "stencils" / f"{name}.js"
        cached = path.is_file()
        if cached and (max_age is None or time.time() - path.stat().st_mtime < max_age):
            return path.read_bytes()
        try:
            data = _download(url)
            check(data)  # Do not cache a file that cannot be read.
        except (OSError, ValueError, ScriptError, IndexError, struct.error, zlib.error, binascii.Error):
            if cached:
                return path.read_bytes()
            raise
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            temporary = path.with_suffix(".tmp")
            temporary.write_bytes(data)
            temporary.replace(path)
        except OSError as e:
            _log.debug("Could not cache the draw.io stencils: %s", e)
        return data
