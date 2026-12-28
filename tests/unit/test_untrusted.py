"""Tests for reading data that can come from anyone."""
import base64
import zlib
from http.server import BaseHTTPRequestHandler, HTTPServer
from threading import Thread

import pytest
from lxml import etree as ET

from drawio2pptx import untrusted
from drawio2pptx.loader.files import read_root
from drawio2pptx.stencil.library import read_inline_stencil


def _deflate(data: bytes) -> bytes:
    compressor = zlib.compressobj(9, zlib.DEFLATED, -15)
    return compressor.compress(data) + compressor.flush()


def test_xml_does_not_load_files(tmp_path):
    (tmp_path / "secret.txt").write_text("private")
    text = f'<!DOCTYPE a [<!ENTITY b SYSTEM "{(tmp_path / "secret.txt").as_uri()}">]><a>&b;</a>'
    for data in (text, text.encode()):
        assert b"private" not in ET.tostring(untrusted.parse_xml(data), with_tail=False)


def test_characters_that_xml_does_not_allow_are_left_out():
    assert untrusted.clean_text("a\0b\uffffc\td\n") == "abc\td\n"
    assert untrusted.clean_text("\ud83d \U0001f600") == "\ufffd \U0001f600"


def test_decompressed_data_has_a_limit():
    assert untrusted.inflate(_deflate(b"a" * 1000), limit=1000) == b"a" * 1000
    with pytest.raises(ValueError):
        untrusted.inflate(_deflate(b"a" * 1001), limit=1000)


def test_files_with_too_much_compressed_data_are_not_read():
    large = b" " * (untrusted.MAX_INFLATED_BYTES + 1)
    pdf = b"%PDF-1.7\nstream\n" + zlib.compress(large) + b"\nendstream\n"
    assert read_root(pdf).tag == "mxfile"
    stencil = b"<shape/>" + b" " * (10 * 2 ** 20)
    assert read_inline_stencil(f"stencil({base64.b64encode(_deflate(stencil)).decode()})") is None


@pytest.fixture
def server():
    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            self.send_response(200)
            self.end_headers()
            self.wfile.write(b"a" * 1000)

        def log_message(self, *_):
            pass

    server = HTTPServer(("127.0.0.1", 0), Handler)
    Thread(target=server.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{server.server_port}/"
    server.shutdown()
    server.server_close()


def test_downloads_have_a_limit(server, monkeypatch):
    assert untrusted.download(server) == b"a" * 1000
    monkeypatch.setattr(untrusted, "_MAX_DOWNLOAD_BYTES", 999)
    with pytest.raises(OSError):
        untrusted.download(server)


def test_downloads_do_not_take_forever(server, monkeypatch):
    monkeypatch.setattr(untrusted, "_MAX_DOWNLOAD_SECONDS", -1)
    with pytest.raises(OSError):
        untrusted.download(server)
