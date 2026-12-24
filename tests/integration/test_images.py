"""Image shapes from the intermediate model to PowerPoint."""
import pytest

from drawio2pptx.io.pptx_writer import PPTXWriter
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.model.intermediate import ImageData, ShapeElement


@pytest.mark.parametrize("image, source", [
    (ImageData(file_path="/nonexistent/icon.png"), "/nonexistent/icon.png"),
    (ImageData(data_uri="data:image/svg+xml,broken"), "data:image/svg+xml,broken..."),
])
def test_failed_image_is_reported(image, source):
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
