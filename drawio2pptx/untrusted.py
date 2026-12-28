"""
Reads data that can come from anyone, without letting it fill the memory or read other files.
"""
import re
import time
import urllib.request
import zlib
from typing import Union

from lxml import etree as ET

MAX_INFLATED_BYTES = 100 * 2 ** 20
_MAX_DOWNLOAD_BYTES = 50 * 2 ** 20
_MAX_DOWNLOAD_SECONDS = 60
_CHUNK_BYTES = 2 ** 16


def clean_text(text: str) -> str:
    """Leave out the characters that XML does not allow. Halves of characters become the sign for unknown ones."""
    return re.sub("[\ud800-\udfff]", "\ufffd", re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", text))


def parse_xml(data: Union[str, bytes]) -> ET._Element:
    """
    Read XML without loading what it refers to, such as other files. Raises a ParseError if it is broken.

    lxml before version 5 would put the content of files into it by default.
    """
    # Images inside a diagram can make an attribute longer than lxml allows by default
    return ET.fromstring(data, ET.XMLParser(huge_tree=True, resolve_entities=False, no_network=True))


def inflate(data: bytes, window: int = -15, limit: int = MAX_INFLATED_BYTES) -> bytes:
    """
    Decompress data. Anything after its end is ignored.

    Raises a ValueError if there would be more than the limit, and a zlib.error if the data is broken.

    Args:
        window: -15 for raw deflate data, 15 for data with the header of zlib
    """
    result = zlib.decompressobj(window).decompress(data, limit + 1)
    if len(result) > limit:
        raise ValueError("the compressed data is too large")
    return result


def download(url: str, timeout: float = 10) -> bytes:
    """
    Return the content of a web page. Raises an OSError if that is not possible, takes too long or is too large.

    Args:
        timeout: How long to wait for an answer (seconds)
    """
    end = time.monotonic() + _MAX_DOWNLOAD_SECONDS
    request = urllib.request.Request(url, headers={"User-Agent": "drawio2pptx/1.0"})
    content = bytearray()
    with urllib.request.urlopen(request, timeout=timeout) as response:
        while True:
            chunk = response.read1(_CHUNK_BYTES)
            if not chunk:
                return bytes(content)
            content += chunk
            if len(content) > _MAX_DOWNLOAD_BYTES:
                raise OSError("the file is too large")
            if time.monotonic() > end:
                raise TimeoutError("the download takes too long")
