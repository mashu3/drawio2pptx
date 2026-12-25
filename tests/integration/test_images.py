"""Image shapes from the intermediate model to PowerPoint."""
import pytest
from lxml import etree as ET
from PIL import Image

from drawio2pptx.config import default_config
from drawio2pptx.io.drawio_loader import DrawIOLoader
from drawio2pptx.io.pptx_writer import PPTXWriter
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.model.intermediate import ImageData, ShapeElement


@pytest.mark.parametrize("image, source", [
    (ImageData(file_path="/nonexistent/icon.png"), "/nonexistent/icon.png"),
    (ImageData(data_uri="data:image/svg+xml,broken"), "data:image/svg+xml,broken..."),
])
def test_failed_image_is_reported(image, source):
    if image.data_uri:
        pytest.importorskip("cairosvg", reason="The Cairo library is not installed", exc_type=OSError)
    logger = ConversionLogger()
    writer = PPTXWriter(logger=logger)
    presentation, blank = writer.create_presentation((100, 100))
    shape = ShapeElement(id="v", x=0, y=0, w=50, h=50, shape_type="image", image=image)
    writer.add_slide(presentation, blank, [shape])

    (warning,) = logger.get_warnings()
    assert (warning.element_id, warning.warning_type) == ("v", "image_failed")
    assert warning.message.endswith(source)


def test_logger_accepts_plain_warnings(caplog):
    ConversionLogger().warning("careful")
    assert "careful" in caplog.text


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
    writer.add_slide(presentation, blank, DrawIOLoader(logger=logger).extract_elements(root))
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
