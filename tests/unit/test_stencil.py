"""Unit tests for stencil loading and drawing."""
import pytest
from lxml import etree as ET

from drawio2pptx.config import ConversionConfig
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.stencil import library as library_module
from drawio2pptx.stencil.drawing import COMPOSITES, SHAPE_FILL, SHAPE_STROKE, draw_stencil
from drawio2pptx.stencil.library import LATEST_URL, PINNED_URL, StencilLibrary, decode_stencils
from drawio2pptx.stencil.winding import _contains, flatten
from tests.stencil_data import SHAPES_XML, bundle, encode

EXTRA_XML = """<shapes name="mxgraph.new"><shape name="Icon" w="1" h="1"><foreground>
<rect x="0" y="0" w="1" h="1"/><fill/></foreground></shape></shapes>"""


@pytest.fixture
def downloads(monkeypatch):
    """Serve self-made bundles and record the requested URLs."""
    served = {PINNED_URL: bundle(), LATEST_URL: bundle(EXTRA_XML)}
    requested = []

    def download(url):
        requested.append(url)
        if url not in served:
            raise OSError("offline")
        return served[url]

    monkeypatch.setattr(library_module, "_bundles", {})
    monkeypatch.setattr(library_module, "_download", download)
    download.served = served
    download.requested = requested
    return download


@pytest.fixture
def config(tmp_path):
    config = ConversionConfig()
    config.image_cache_dir = str(tmp_path)
    return config


def bounds(part):
    values = [v for command in part.commands for v in command[1:]]
    return min(values[::2]), min(values[1::2]), max(values[::2]), max(values[1::2])


def test_decode_restores_the_xml():
    decoded = decode_stencils(encode(SHAPES_XML))
    expected = ET.fromstring(SHAPES_XML, ET.XMLParser(remove_blank_text=True))
    assert [(e.tag, dict(e.attrib)) for e in decoded.iter()] == [(e.tag, dict(e.attrib)) for e in expected.iter()]


def test_find_uses_the_pinned_version_first(downloads, config):
    library = StencilLibrary(config)
    assert library.find("mxgraph.test.icons.two_tone").get("name") == "Two Tone"
    assert library.find("mxgraph.test.icons.10700") is not None
    assert downloads.requested == [PINNED_URL]


def test_find_falls_back_to_the_latest_version(downloads, config):
    library = StencilLibrary(config)
    assert library.find("mxgraph.new.icon") is not None
    assert library.find("mxgraph.test.icons.unknown") is None
    assert downloads.requested == [PINNED_URL, LATEST_URL]


def test_other_shapes_do_not_cause_a_download(downloads, config):
    assert StencilLibrary(config).find("rectangle") is None
    assert downloads.requested == []


def test_bundles_are_cached_on_disk(downloads, config, monkeypatch):
    StencilLibrary(config).find("mxgraph.test.icons.glyph")
    monkeypatch.setattr(library_module, "_bundles", {})
    assert StencilLibrary(config).find("mxgraph.test.icons.glyph") is not None
    assert downloads.requested == [PINNED_URL]


def test_disabled_cache_writes_nothing(downloads, config, tmp_path):
    config.image_cache_enabled = False
    assert StencilLibrary(config).find("mxgraph.test.icons.glyph") is not None
    assert list(tmp_path.iterdir()) == []


@pytest.mark.parametrize("content", [None, b"not a stencil file"])
def test_unavailable_stencils_are_tried_once(downloads, config, tmp_path, content):
    downloads.served.clear()
    if content:
        downloads.served.update({PINNED_URL: content, LATEST_URL: content})
    logger = ConversionLogger(config=config)
    library = StencilLibrary(config, logger)
    assert library.find("mxgraph.test.icons.glyph") is None
    assert library.find("mxgraph.test.icons.glyph") is None
    messages = [warning.message for warning in logger.get_warnings()]
    assert [f"stencils from {url}: " in message for url, message in zip((PINNED_URL, LATEST_URL), messages)] == [True] * 2
    assert downloads.requested == [PINNED_URL, LATEST_URL]
    assert not list(tmp_path.rglob("*.js"))


def test_draw_scales_and_keeps_colors(downloads, config):
    stencil = StencilLibrary(config).find("mxgraph.test.icons.two_tone")
    background, glyph = draw_stencil(stencil, {"strokeWidth": "3"}, 0, 0, 200, 50)
    assert (background.fill, background.stroke, background.stroke_width) == (SHAPE_FILL, SHAPE_STROKE, 3)
    assert bounds(background) == (0, 0, 200, 50)
    assert (glyph.fill, glyph.stroke) == ("FF0000", None)
    assert bounds(glyph) == pytest.approx((20, 5, 140, 25), abs=0.1)


def test_draw_centers_fixed_aspect_and_joins_separate_outlines(downloads, config):
    stencil = StencilLibrary(config).find("mxgraph.test.icons.glyph")
    (part,) = draw_stencil(stencil, {}, 0, 0, 100, 100)
    assert bounds(part) == pytest.approx((24.75, 0, 75.25, 100))
    assert [c[0] for c in part.commands].count("M") == 2


def test_overlapping_outlines_are_not_joined():
    stencil = ET.fromstring(
        '<shape w="10" h="10"><foreground><rect x="0" y="0" w="8" h="8"/><fill/>'
        '<rect x="4" y="4" w="6" h="6"/><fill/></foreground></shape>'
    )
    assert len(draw_stencil(stencil, {}, 0, 0, 10, 10)) == 2


@pytest.mark.parametrize("direction, expected", [
    ("east", (0, 0, 20, 5)), ("south", (10, 0, 20, 10)), ("west", (0, 5, 20, 10)), ("north", (0, 0, 10, 10)),
])
def test_direction_turns_the_stencil(direction, expected):
    stencil = ET.fromstring(
        '<shape w="10" h="10"><foreground><rect x="0" y="0" w="10" h="5"/><fill/></foreground></shape>'
    )
    (part,) = draw_stencil(stencil, {"direction": direction}, 0, 0, 20, 10)
    assert bounds(part) == pytest.approx(expected)


def test_aws_resource_icon_draws_the_glyph_on_a_tile(downloads, config):
    library = StencilLibrary(config)
    style = {"resIcon": "mxgraph.test.icons.glyph"}
    tile, glyph = COMPOSITES["mxgraph.aws4.resourceicon"](library.find, style, 100, 100)
    assert (tile.fill, tile.stroke) == (SHAPE_FILL, None)
    assert glyph.fill == SHAPE_STROKE
    assert bounds(glyph) == pytest.approx((29.8, 10, 70.2, 90))


def test_every_outline_starts_with_a_move():
    """PowerPoint does not show shapes that draw or close again after a close."""
    stencil = ET.fromstring(
        '<shape w="10" h="10"><foreground><path><move x="1" y="1"/><line x="5" y="1"/><line x="5" y="5"/>'
        '<close/><close/><line x="9" y="9"/><line x="9" y="1"/><close/><move x="3" y="3"/><close/>'
        '</path><fill/></foreground></shape>'
    )
    (part,) = draw_stencil(stencil, {}, 0, 0, 10, 10)
    assert part.commands == [
        ("M", 1, 1), ("L", 5, 1), ("L", 5, 5), ("Z",),
        ("M", 1, 1), ("L", 9, 9), ("L", 9, 1), ("Z",),
    ]


SQUARE = '<move x="{0}" y="{0}"/><line x="{1}" y="{0}"/><line x="{1}" y="{1}"/><line x="{0}" y="{1}"/><close/>'
REVERSED = '<move x="{0}" y="{0}"/><line x="{0}" y="{1}"/><line x="{1}" y="{1}"/><line x="{1}" y="{0}"/><close/>'
STAR = (
    '<move x="50" y="0"/><line x="79" y="90"/><line x="2" y="35"/><line x="98" y="35"/><line x="21" y="90"/><close/>'
)


def is_filled(parts, x, y):
    """Tell whether PowerPoint fills a point: any part may cover it, each with the even-odd rule."""
    return any(
        sum(_contains(outline, (x, y)) for outline in flatten(part.commands)) % 2 for part in parts if part.fill
    )


@pytest.mark.parametrize("path, center_is_filled, outer_is_filled", [
    (SQUARE.format(0, 100) + SQUARE.format(30, 70), True, True),
    (SQUARE.format(0, 100) + REVERSED.format(30, 70), False, True),
    (STAR, True, False),
])
def test_overlaps_are_filled_as_in_drawio(path, center_is_filled, outer_is_filled):
    stencil = ET.fromstring(
        f'<shape w="100" h="100"><foreground><path>{path}</path><fillstroke/></foreground></shape>'
    )
    parts = draw_stencil(stencil, {}, 0, 0, 100, 100)
    assert is_filled(parts, 50.5, 50.5) is center_is_filled
    assert is_filled(parts, 5, 5) is outer_is_filled
    # The outline is drawn once, unchanged.
    (outline,) = [part for part in parts if part.stroke]
    assert [c[0] for c in outline.commands].count("L") == path.count("<line")
