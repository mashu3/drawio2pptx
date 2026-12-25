"""Image shapes from the intermediate model to PowerPoint."""
import io

import pytest
from lxml import etree as ET
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE_TYPE

from drawio2pptx.config import ConversionConfig, default_config
from drawio2pptx.loader import DrawIOLoader
from drawio2pptx.writer import PPTXWriter
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.model.intermediate import Picture, ShapeElement


@pytest.mark.parametrize("image, name", [
    ("/nonexistent/icon.png", "/nonexistent/icon.png"),
    ("data:image/svg+xml,broken", "data:image/svg+xml,broken..."),
])
def test_failed_image_is_reported(image, name):
    logger = ConversionLogger()
    writer = PPTXWriter(logger=logger)
    presentation, blank = writer.create_presentation((100, 100))
    shape = ShapeElement(id="v", w=50, h=50, picture=Picture(image, w=50, h=50))
    writer.add_slide(presentation, blank, [shape])

    (warning,) = logger.get_warnings()
    assert (warning.element_id, warning.warning_type) == ("v", "image_failed")
    assert warning.message.endswith(name)


def test_logger_records_other_warnings(caplog):
    logger = ConversionLogger()
    logger.warning("careful", "a")
    assert "[a] careful" in caplog.text
    assert [(warning.element_id, warning.message) for warning in logger.get_warnings()] == [("a", "careful")]


@pytest.fixture
def requested(monkeypatch):
    """URLs requested from the network."""
    urls = []

    def urlopen(request, timeout=None):
        urls.append(request.full_url)
        raise OSError

    monkeypatch.setattr("urllib.request.urlopen", urlopen)
    monkeypatch.setattr(default_config, "image_cache_enabled", False)
    return urls


def convert_image(path):
    root = ET.fromstring(
        '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/><mxCell id="v" vertex="1" parent="1">'
        '<mxGeometry width="50" height="50" as="geometry"/></mxCell></root></mxGraphModel>'
    )
    root.find(".//mxCell[@id='v']").set("style", f"shape=image;image={path};")
    logger = ConversionLogger()
    writer = PPTXWriter(logger=logger)
    presentation, blank = writer.create_presentation((100, 100))
    writer.add_slide(presentation, blank, DrawIOLoader(logger=logger).extract_page(root).elements)
    return logger.get_warnings()


@pytest.mark.parametrize("prefix", ["", "file://"])
def test_local_image_is_neither_sent_nor_read(requested, tmp_path, prefix):
    image = tmp_path / "plan.png"
    Image.new("RGB", (2, 2)).save(image)
    (warning,) = convert_image(f"{prefix}{image}")
    assert requested == []
    assert warning.message.endswith(str(image))


@pytest.mark.parametrize("path", [
    "C:\\Users\\name\\plan.png", "C:/Users/name/plan.png", "project/plan.png", "~/plan.svg", "//server/img/plan.png",
    "file:///img/plan.png",
])
def test_other_local_paths_are_not_sent(requested, path):
    assert len(convert_image(path)) == 1
    assert requested == []


@pytest.mark.parametrize("path, url", [
    ("img/lib/a.png", "https://app.diagrams.net/img/lib/a.png"),
    ("/img/lib/a.png", "https://app.diagrams.net/img/lib/a.png"),
    ("https://example.com/a.png", "https://example.com/a.png"),
])
def test_images_of_drawio_and_the_web_are_requested(requested, path, url):
    convert_image(path)
    assert requested == [url]


def test_each_conversion_has_its_own_settings(monkeypatch, tmp_path):
    """The settings of a writer apply to its images, and do not change those of another one."""
    svg = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 9 9"><rect width="9" height="9"/></svg>'
    monkeypatch.setattr("urllib.request.urlopen", lambda *args, **options: io.BytesIO(svg))
    shape = ShapeElement(id="v", w=200, h=200, picture=Picture("https://example.com/a.svg", w=200, h=200))
    before = ConversionConfig(**vars(default_config))

    def convert(name, **settings):
        writer = PPTXWriter(config=ConversionConfig(image_cache_dir=str(tmp_path / name), **settings))
        presentation, blank = writer.create_presentation((300, 300))
        writer.add_slide(presentation, blank, [shape])
        picture, = [s for s in presentation.slides[0].shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
        return picture.image.size, len(list(tmp_path.glob(f"{name}/*.png")))

    assert convert("a", dpi=96.0) == ((200, 200), 1)
    assert convert("b", dpi=288.0) == ((600, 600), 1)
    assert convert("c", image_cache_enabled=False) == ((400, 400), 0)
    assert default_config == before
