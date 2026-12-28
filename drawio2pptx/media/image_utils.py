"""
Image processing module

Loads images, draws SVG images as PNG with resvg, and caches the results.
"""
from typing import Optional, Tuple
import base64
import io
import math
import os
import re
import hashlib
import string
import threading
from pathlib import Path
from urllib.parse import quote, unquote, urlsplit
from urllib.request import url2pathname

import resvg_py
from lxml import etree as ET

from ..config import ConversionConfig, default_config
from ..untrusted import download, parse_xml
from .svg_limits import SvgCosts

_MIN_SHORT_EDGE_PX = 100
_MAX_LONG_EDGE_PX = 8192  # Of drawn SVG images. More would need gigabytes of memory
_SVG_STACK_BYTES = 64 * 2 ** 20  # resvg ends the whole process if groups in groups fill it
_stack_size_lock = threading.Lock()
_DEFAULT_SVG_SIZE = (300.0, 150.0)  # As in browsers
_PX_PER_UNIT = {"": 1.0, "px": 1.0, "pt": 96 / 72, "pc": 16.0, "in": 96.0, "cm": 96 / 2.54, "mm": 96 / 25.4}
_MAX_PIXELS = 8192 ** 2  # Of images that have to be converted
# Of the setting in photos that tells how the camera was held
_ORIENTATION_TAG = 0x0112
_PHOTO_QUALITY = 95
_CACHED_IMAGE = re.compile(r"[0-9a-f]{64}\.(png|tmp)")
_CACHED_STENCIL = re.compile(r"[0-9a-f]{16}\.(js|tmp)")
_IMAGE_CACHE_STATS = {"hits": 0, "misses": 0, "writes": 0}


def _get_view_box_size(root: ET._Element) -> Optional[Tuple[float, float]]:
    try:
        view_box = [float(value) for value in re.split(r"[\s,]+", root.get("viewBox", "").strip()) if value]
    except ValueError:
        return None
    return tuple(view_box[2:]) if len(view_box) == 4 and min(view_box[2:]) > 0 else None


def _get_length(root: ET._Element, name: str) -> float:
    """The width or height of an SVG image in px, or 0 if it has none."""
    match = re.fullmatch(r"\s*\+?([\d.]+(?:e[+-]?\d+)?)\s*(?:([a-z]+)\s*)?", root.get(name, ""), re.IGNORECASE)
    return float(match[1]) * _PX_PER_UNIT.get((match[2] or "").lower(), 0.0) if match else 0.0


def _get_svg_size(root: ET._Element, default: Tuple[float, float] = _DEFAULT_SVG_SIZE) -> Tuple[float, float]:
    """Return the size of an SVG image in px. The default is for what it does not tell."""
    view_box = _get_view_box_size(root)

    width, height = _get_length(root, "width"), _get_length(root, "height")
    if view_box:
        box_width, box_height = view_box
        if not width and not height:
            width, height = box_width, box_height
        width, height = width or height * box_width / box_height, height or width * box_height / box_width
    return (width or default[0], height or default[1])


def _get_svg_size_in_html(
    root: ET._Element, width: Optional[float], height: Optional[float]
) -> Tuple[float, float]:
    """The size that browsers give an SVG image in HTML that has the given width or height, or neither."""
    size = _get_svg_size(root)
    if not all(_get_length(root, name) for name in ("width", "height")):
        if _get_view_box_size(root) and not root.get("preserveAspectRatio", "").strip().startswith("none"):
            return _complete_size(size, width, height)
        # Without an aspect ratio, what is not given has a default
        if root.get("viewBox"):
            size = _DEFAULT_SVG_SIZE
        return (size[0] if width is None else width, size[1] if height is None else height)
    return _complete_size(size, width, height)


def _complete_size(
    size: Tuple[float, float], width: Optional[float], height: Optional[float]
) -> Tuple[float, float]:
    """The size of an image with the given width or height, or neither, that keeps its aspect ratio."""
    if width is None:
        width = size[0] if height is None else height * size[0] / size[1]
    return (width, width * size[1] / size[0] if height is None else height)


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


def _drop_file_references(root: ET._Element) -> None:
    """
    Remove references to files from an SVG image, except for images inside the SVG itself.

    A diagram from someone else could otherwise pull files of the person who converts it into the presentation.
    """
    for element in root.iter(ET.Element):
        for name, value in element.items():
            if ET.QName(name).localname == "href" and not value.strip().startswith(("#", "data:")):
                del element.attrib[name]
            else:
                element.set(name, value)  # writes out entities, whose declarations svg_to_png leaves out


def _is_too_complex(root: ET._Element) -> bool:
    """Whether an SVG image, or one inside of it, would take too long or too much stack to draw."""
    if SvgCosts(root).is_too_complex():
        return True
    for element in root.iter("{*}image"):
        for name, value in element.items():
            content = extract_data_uri_image(value.strip()) if ET.QName(name).localname == "href" else None
            if content and content.startswith(b"\x1f\x8b"):  # Compressed, which only resvg can show
                return True
            if content and is_svg_image(content, value.strip()):
                try:
                    if _is_too_complex(parse_xml(content)):
                        return True
                except (ValueError, SyntaxError):
                    continue
    return False


def _draw_svg(svg: str, width: int, height: int) -> bytes:
    """Draw an SVG image in a thread of its own, because the main one of Windows has little space for its stack."""
    results = []

    def draw() -> None:
        try:
            results.append(resvg_py.svg_to_bytes(svg_string=svg, width=width, height=height, dpi=96))
        except Exception as e:
            results.append(e)

    thread = threading.Thread(target=draw)
    with _stack_size_lock:
        previous = threading.stack_size(_SVG_STACK_BYTES)
        try:
            thread.start()
        finally:
            threading.stack_size(previous)
    thread.join()
    if isinstance(results[0], Exception):
        raise results[0]
    return results[0]


def svg_to_png(
    svg: bytes, width: Optional[int] = None, height: Optional[int] = None, dpi: float = 192.0, fills_area: bool = False
) -> Optional[bytes]:
    """
    Draw an SVG image as PNG, or return None if it is broken or takes too long to draw.

    Args:
        svg: SVG file contents
        width: Width (px at 96 DPI) of the area the image has to fit in; the aspect ratio of its size is kept
        height: Height of this area
        dpi: Resolution. It is raised for small areas, so that their short edge has at least 100 pixels,
            and lowered for large ones, whose long edge has at most 8192 pixels
        fills_area: Give the image the size of the area instead, as browsers do. What it shows keeps its aspect
            ratio only if it has a viewBox, whose empty space becomes a part of the image
    """
    try:
        root = parse_xml(svg)
        if _is_too_complex(root):
            return None
        _drop_file_references(root)
        area = (width, height) if width and height else _DEFAULT_SVG_SIZE
        size = _get_svg_size(root, area)
        if fills_area and not _get_view_box_size(root):
            root.set("preserveAspectRatio", "none")
        if not root.get("viewBox"):
            root.set("viewBox", f"0 0 {size[0]} {size[1]}")
        # resvg-py rounds the size before it enlarges the image, which would cut off the edges of small ones
        size = area if fills_area else size
        root.set("width", str(size[0] * 100))
        root.set("height", str(size[1] * 100))

        area = area if width and height else size
        scale = max(dpi / 96.0, _MIN_SHORT_EDGE_PX / min(area))
        scale = min(scale, _MAX_LONG_EDGE_PX / max(area), math.sqrt(SvgCosts(root).get_max_pixels() / math.prod(area)))
        return _draw_svg(
            ET.tostring(root, encoding="unicode", with_tail=False),
            max(round(area[0] * scale), 1), max(round(area[1] * scale), 1),
        )
    except (ValueError, SyntaxError, OSError):  # XML errors are syntax errors
        return None


def _decode_base64(text: str) -> bytes:
    """Decode base64 as browsers do: without padding too, but not with other characters."""
    text = re.sub(r"[\t\n\f\r ]", "", text)
    if "=" not in text:
        text += "=" * (-len(text) % 4)
    return base64.b64decode(text, validate=True)


def extract_data_uri_image(data_uri: str) -> Optional[bytes]:
    """
    Extract image data from data URI
    
    Args:
        data_uri: data URI string (data:image/png;base64,... or data:image/svg+xml,...)
    
    Returns:
        Image data (bytes), or None
    """
    if not data_uri or not data_uri.startswith('data:'):
        return None
    
    try:
        # data URI format: data:[<mediatype>][;base64],<data>
        header, data = data_uri.split(',', 1)
        if 'base64' in header:
            return _decode_base64(unquote(data))
        
        # draw.io leaves out ";base64", because ";" separates style entries
        text = unquote(data)
        try:
            decoded = base64.b64decode(text, validate=True)
        except ValueError:
            return text.encode('utf-8')
        if 'svg' in header and b'<svg' not in decoded.replace(b'\0', b''):  # UTF-16 has zeros between the letters
            return text.encode('utf-8')
        return decoded
    except Exception:
        return None


def _get_web_image_size(content: bytes) -> Optional[Tuple[float, float]]:
    """Return the size of a WebP, AVIF or ICO image, or None if it is something else or broken."""
    def number(start: int, length: int, order: str = "little") -> int:
        return int.from_bytes(content[start:start + length], order)

    size = (0, 0)
    if content[:4] == b"RIFF" and content[8:12] == b"WEBP" and len(content) >= 30:
        kind = content[12:16]
        if kind == b"VP8 ":
            size = (number(26, 2) & 0x3FFF, number(28, 2) & 0x3FFF)
        elif kind == b"VP8L":
            size = ((number(21, 4) & 0x3FFF) + 1, (number(21, 4) >> 14 & 0x3FFF) + 1)
        elif kind == b"VP8X":
            size = (number(24, 3) + 1, number(27, 3) + 1)
    elif content[4:8] == b"ftyp" and re.search(b"avi[fs]", content[8:40]):
        # The parts of an image that consists of several ones have a size too, but a smaller one
        starts = [match.end() + 4 for match in re.finditer(b"ispe", content[:10000])]
        size = max(((number(start, 4, "big"), number(start + 4, 4, "big")) for start in starts), default=size)
        turn = content.find(b"irot", 0, 10000)
        if turn >= 0 and number(turn + 4, 1) % 2:
            size = size[::-1]
    elif content[:4] == b"\0\0\1\0":
        # It has the same picture in several sizes. 0 stands for 256
        starts = range(6, min(6 + 16 * number(4, 2), len(content) - 15), 16)
        size = max(
            ((content[start] or 256, content[start + 1] or 256) for start in starts), key=math.prod, default=size,
        )
    return size if all(size) else None


def get_data_uri_size(
    data_uri: str, width: Optional[float] = None, height: Optional[float] = None
) -> Optional[Tuple[float, float]]:
    """Return the size of an image in a data URI in HTML with the given width or height, or None if it is broken."""
    content = extract_data_uri_image(data_uri)
    if not content:
        return None
    if not is_svg_image(content, data_uri):
        size = _get_web_image_size(content) or get_image_size(content)
        return _complete_size(size, width, height) if size[0] and size[1] else None
    try:
        root = parse_xml(content)
        return _get_svg_size_in_html(root, width, height) if ET.QName(root).localname == "svg" else None
    except (ValueError, SyntaxError):
        return None


def _cache_file_path(cache_key: str, config: ConversionConfig) -> Path:
    return Path(config.image_cache_dir).expanduser() / f"{cache_key}.png"


def _build_cache_key(*parts: object) -> str:
    raw = "|".join("" if p is None else str(p) for p in parts)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _read_cached_png(cache_key: str, config: ConversionConfig) -> Optional[bytes]:
    if not config.image_cache_enabled:
        return None
    path = _cache_file_path(cache_key, config)
    try:
        if path.exists() and path.is_file():
            _IMAGE_CACHE_STATS["hits"] += 1
            return path.read_bytes()
    except Exception:
        return None
    _IMAGE_CACHE_STATS["misses"] += 1
    return None


def _write_cached_png(cache_key: str, png_bytes: bytes, config: ConversionConfig) -> None:
    if not config.image_cache_enabled:
        return
    path = _cache_file_path(cache_key, config)
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp_path = path.with_suffix(".tmp")
        tmp_path.write_bytes(png_bytes)
        os.replace(tmp_path, path)
        _IMAGE_CACHE_STATS["writes"] += 1
    except Exception:
        # Cache write failures must not affect conversion behavior.
        return


def clear_image_cache(cache_dir: str) -> None:
    """
    Remove converted images and draw.io stencils from the cache directory, but no other files that are in it.
    """
    folder = Path(cache_dir).expanduser()
    for path, pattern in ((folder / "stencils", _CACHED_STENCIL), (folder, _CACHED_IMAGE)):
        try:
            for file in list(path.iterdir()):
                if pattern.fullmatch(file.name) and file.is_file():
                    file.unlink()
            path.rmdir()  # Fails if anything is left
        except OSError:
            continue


def reset_image_cache_stats() -> None:
    _IMAGE_CACHE_STATS["hits"] = 0
    _IMAGE_CACHE_STATS["misses"] = 0
    _IMAGE_CACHE_STATS["writes"] = 0


def get_image_cache_stats() -> dict:
    return dict(_IMAGE_CACHE_STATS)


def _read_local_image(source: str, image_dir: str) -> Optional[bytes]:
    """Read an image from a path or a file URL, if it is in the given folder. Relative paths start there."""
    try:
        if source.lower().startswith("file:"):
            url = urlsplit(source)
            if url.netloc not in ("", "localhost"):
                return None
            source = url2pathname(url.path)
        if source.replace("\\", "/").startswith("//"):  # Windows sends credentials to other computers it looks at
            return None
        folder = Path(image_dir).expanduser().resolve()
        path = (folder / source).resolve()  # Without links, which could lead out of the folder
        if not path.is_relative_to(folder) or not path.is_file():
            return None
        content = path.read_bytes()
    except (OSError, RuntimeError, ValueError):
        return None
    # Nothing else than images gets into the presentation
    return content if is_svg_image(content) or get_image_size(content)[0] else None


def load_image_bytes(
    data_uri: Optional[str] = None, file_path: Optional[str] = None, image_dir: Optional[str] = None,
) -> Optional[bytes]:
    """
    Load image bytes from a data URI, an HTTP(S) URL or a file in the given folder.

    Other local files are not read: a diagram from someone else could otherwise pull files of the
    person who converts it into the presentation.
    """
    if data_uri:
        return extract_data_uri_image(data_uri)
    if not file_path:
        return None
    if not file_path.startswith(("http://", "https://")):
        return _read_local_image(file_path, image_dir) if image_dir else None
    try:
        return download(quote(file_path, safe=string.punctuation))  # Such as spaces and Japanese names
    except Exception:
        return None


def is_svg_image(image_bytes: bytes, data_uri: Optional[str] = None, file_path: Optional[str] = None) -> bool:
    """
    Detect whether image bytes/source represent an SVG image.
    """
    if file_path and file_path.lower().endswith(".svg"):
        return True
    if data_uri and "svg" in data_uri.partition(",")[0].lower():
        return True
    # It can start with a byte order mark, and UTF-16 has zeros between the letters
    start = re.sub(rb"^(\xef\xbb\xbf|\xff\xfe|\xfe\xff)", b"", image_bytes[:2000]).replace(b"\0", b"")
    return start.startswith((b"<svg", b"<?xml")) and b"<svg" in start


def _get_photo_orientation(image) -> int:
    """How the camera was held, as in Exif: 1 is upright. Browsers only turn photos."""
    return image.getexif().get(_ORIENTATION_TAG, 1) if image.format in ("JPEG", "MPO") else 1


def get_image_size(image_bytes: bytes) -> Tuple[Optional[int], Optional[int]]:
    """
    Get raster image dimensions (width, height) in pixels, as browsers show the image.
    """
    try:
        from PIL import Image

        with Image.open(io.BytesIO(image_bytes)) as image:
            size = int(image.width), int(image.height)
            return size[::-1] if 5 <= _get_photo_orientation(image) <= 8 else size
    except Exception:
        return None, None


def _straighten_photo(content: bytes) -> bytes:
    """
    Turn a photo as the camera was held, because PowerPoint ignores this.

    It also drops everything but the first image of files with several ones, as many phones write them.
    """
    from PIL import Image, ImageOps

    with Image.open(io.BytesIO(content)) as image:
        if image.format != "MPO" and not 2 <= _get_photo_orientation(image) <= 8:
            return content
        if math.prod(image.size) > _MAX_PIXELS:  # Read it smaller, which takes less memory
            part = math.ceil(math.sqrt(math.prod(image.size) / _MAX_PIXELS))
            image.draft(None, (image.width // part, image.height // part))
        result = io.BytesIO()
        profile = image.info.get("icc_profile")
        ImageOps.exif_transpose(image).save(result, "JPEG", quality=_PHOTO_QUALITY, icc_profile=profile)
        return result.getvalue()


def _web_image_to_png(content: bytes) -> Optional[bytes]:
    """Convert a WebP, AVIF or ICO image, which PowerPoint cannot show, to PNG. Returns None if it is broken or huge."""
    from PIL import Image, ImageOps

    if math.prod(_get_web_image_size(content) or (0, 0)) > _MAX_PIXELS:
        return None
    try:
        with Image.open(io.BytesIO(content)) as image:
            has_alpha = "A" in image.getbands() or "transparency" in image.info
            result = io.BytesIO()
            if image.format == "AVIF":
                image = ImageOps.exif_transpose(image)
            image.convert("RGBA" if has_alpha else "RGB").save(result, "PNG")
        return result.getvalue()
    except Exception:  # Broken images raise all kinds of errors
        return None


def prepare_image_for_pptx(
    *,
    data_uri: Optional[str] = None,
    file_path: Optional[str] = None,
    target_width_px: Optional[int] = None,
    target_height_px: Optional[int] = None,
    config: Optional[ConversionConfig] = None,
    fills_area: bool = False,
) -> Tuple[Optional[bytes], Optional[int], Optional[int], bool]:
    """
    End-to-end image preparation for PPTX placement.

    Steps:
      1) Load bytes from data URI / URL / local file.
      2) Convert SVG -> PNG with high-resolution settings, WebP, AVIF and ICO -> PNG, and turn photos.
      3) Return final bytes and pixel dimensions.

    fills_area is the one of svg_to_png.
    """
    config = config or default_config
    cache_key = None
    if file_path and file_path.startswith(("http://", "https://")):
        if not config.web_images:
            return None, None, None, False
        lower_path = file_path.lower()
        looks_like_svg_url = (
            lower_path.endswith(".svg")
            or ".svg?" in lower_path
            or ".svg#" in lower_path
        )
        if looks_like_svg_url:
            cache_key = _build_cache_key(
                "prepared-image",
                file_path,
                target_width_px,
                target_height_px,
                config.dpi,
                "filled" if fills_area else "resvg",
            )
            cached_png = _read_cached_png(cache_key, config)
            if cached_png:
                w_cached, h_cached = get_image_size(cached_png)
                return cached_png, w_cached, h_cached, True

    image_bytes = load_image_bytes(data_uri=data_uri, file_path=file_path, image_dir=config.image_dir)
    if not image_bytes:
        return None, None, None, False

    svg = is_svg_image(image_bytes, data_uri=data_uri, file_path=file_path)
    if svg:
        image_bytes = svg_to_png(image_bytes, target_width_px, target_height_px, config.dpi, fills_area)
        if not image_bytes:
            return None, None, None, True
    elif _get_web_image_size(image_bytes):
        image_bytes = _web_image_to_png(image_bytes)
        if not image_bytes:
            return None, None, None, False
    elif image_bytes.startswith(b"\xff\xd8\xff"):
        try:
            image_bytes = _straighten_photo(image_bytes)
        except Exception:  # Broken images raise all kinds of errors
            return None, None, None, False

    if cache_key and image_bytes:
        _write_cached_png(cache_key, image_bytes, config)

    w, h = get_image_size(image_bytes)
    return image_bytes, w, h, svg


