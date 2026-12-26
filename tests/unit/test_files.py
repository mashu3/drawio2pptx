"""Tests for the files that a diagram can be in."""
import base64
import html
import json
import struct
import zlib
from urllib.parse import quote

import pytest
from lxml import etree as ET

from drawio2pptx.loader.files import read_root

DIAGRAM = '<mxfile><diagram name="Größe + 1%"><mxGraphModel><root/></mxGraphModel></diagram></mxfile>'
ENCODED = quote(DIAGRAM, safe="")


def _png(kind: bytes, content: bytes) -> bytes:
    def chunk(name: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + name + data + struct.pack(">I", zlib.crc32(name + data))

    header = chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 0, 0, 0, 0))
    return b"\x89PNG\r\n\x1a\n" + header + chunk(kind, content) + chunk(b"IEND", b"")


def _pdf(content: bytes) -> bytes:
    return b"%PDF-1.7\n1 0 obj\n<</Length 9>>\nstream\nnot zlib\nendstream\nendobj\n" + content


def _pdf_stream(content: bytes) -> bytes:
    return _pdf(b"2 0 obj\n<</Type /EmbeddedFile>>\nstream\r\n" + zlib.compress(content) + b"\r\nendstream\nendobj")


def _raw_deflate(data: bytes) -> bytes:
    return zlib.compress(data)[2:-4]


def _page(config: dict) -> str:
    return f'<!DOCTYPE html><html><body><br><div class="mxgraph" data-mxgraph="{html.escape(json.dumps(config))}"></div></body></html>'


FILES = {
    "drawio": DIAGRAM.encode(),
    "utf-16": ('<?xml version="1.0" encoding="utf-16"?>' + DIAGRAM).encode("utf-16"),
    "png-text": _png(b"tEXt", b"mxfile\0" + ENCODED.encode()),
    "png-encoded-twice": _png(b"tEXt", b"mxfile\0" + quote(ENCODED, safe="").encode()),
    "png-compressed": _png(b"zTXt", b"mxfile\0\0" + zlib.compress(ENCODED.replace("%20", "+").encode())),
    "png-raw-deflate": _png(b"zTXt", b"mxGraphModel\0\0" + _raw_deflate(ENCODED.encode())),
    "svg": f'<svg xmlns="http://www.w3.org/2000/svg" content="{html.escape(DIAGRAM)}"/>'.encode(),
    "svg-encoded": f'<svg xmlns="http://www.w3.org/2000/svg" content="{ENCODED}"/>'.encode(),
    "svg-base64": f'<svg xmlns="http://www.w3.org/2000/svg" content="{base64.b64encode(ENCODED.encode()).decode()}"/>'.encode(),
    "html": _page({"xml": DIAGRAM}).encode(),
    "pdf-attachment": _pdf_stream(DIAGRAM.encode()),
    "pdf-subject": _pdf_stream(b"<</Subject <FEFF" + ENCODED.encode("utf-16-be").hex().upper().encode() + b">>>"),
    "pdf-plain-subject": _pdf(b"3 0 obj\n<</Subject (" + ENCODED.replace("Gr", "\\\nGr").encode() + b")>>"),
}


@pytest.mark.parametrize("name", FILES)
def test_diagram_is_found(name: str) -> None:
    root = read_root(FILES[name])
    assert root.tag == "mxfile"
    assert root.find("diagram").get("name") == "Größe + 1%"


@pytest.mark.parametrize("data", [
    _png(b"tEXt", b"Comment\0text"), _pdf(b""), b'<svg xmlns="http://www.w3.org/2000/svg"/>', b"<html><body/></html>",
])
def test_images_and_pages_without_a_diagram_are_empty(data: bytes) -> None:
    root = read_root(data)
    assert root.tag == "mxfile" and len(root) == 0


@pytest.mark.parametrize("data", [b"", b"plain text", b"<mxfile><diagram></mxfile>"])
def test_other_files_are_an_error(data: bytes) -> None:
    with pytest.raises(ET.ParseError):
        read_root(data)
