"""
Tests for CLI entry point (drawio2pptx.main).
"""
from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from drawio2pptx import ConversionConfig, NoDiagramError, convert
from drawio2pptx.main import main


def test_main_success_creates_pptx(sample_drawio_path: Path, tmp_path: Path) -> None:
    """Running main with valid input creates the output pptx file."""
    out_pptx = tmp_path / "out.pptx"
    argv = ["drawio2pptx", str(sample_drawio_path), str(out_pptx)]

    with patch("sys.argv", argv):
        main()  # success path does not call sys.exit()

    assert out_pptx.exists()
    assert out_pptx.stat().st_size > 0


def test_main_missing_input_exits_with_error(tmp_path: Path) -> None:
    """Main exits with code 1 when input file does not exist."""
    out_pptx = tmp_path / "out.pptx"
    argv = ["drawio2pptx", str(tmp_path / "nonexistent.drawio"), str(out_pptx)]

    with patch("sys.argv", argv):
        with pytest.raises(SystemExit) as exc_info:
            main()

    assert exc_info.value.code == 1
    assert not out_pptx.exists()


def test_main_slide_size_fits_every_page(tmp_path: Path) -> None:
    """The slide is as wide and as high as the largest pages."""
    pages = "".join(
        f'<diagram><mxGraphModel {size}><root><mxCell id="0"/></root></mxGraphModel></diagram>'
        for size in ('pageWidth="800" pageHeight="600"', 'pageWidth="400" pageHeight="1000"', "")
    )
    source, target = tmp_path / "in.drawio", tmp_path / "out.pptx"
    source.write_text(f"<mxfile>{pages}</mxfile>")

    with patch("sys.argv", ["drawio2pptx", str(source), str(target)]):
        main()

    presentation = Presentation(target)
    assert (presentation.slide_width, presentation.slide_height) == (800 * 9525, 1000 * 9525)
    assert len(presentation.slides) == 3


def _page(*boxes: tuple, size: str = 'pageWidth="800" pageHeight="600"') -> str:
    cells = "".join(
        f'<mxCell id="b{i}" vertex="1" parent="1">'
        f'<mxGeometry x="{x}" y="{y}" width="{w}" height="{h}" as="geometry"/></mxCell>'
        for i, (x, y, w, h) in enumerate(boxes)
    )
    return (
        f'<diagram><mxGraphModel {size}><root><mxCell id="0"/><mxCell id="1" parent="0"/>'
        f"{cells}</root></mxGraphModel></diagram>"
    )


@pytest.mark.parametrize(
    "page, slide_size, first_box",
    [
        (_page((10, 10, 100, 50), (700, 550, 100, 50)), (800, 600), (10, 10)),
        (_page((10, 10, 100, 50), (1500, 30, 100, 50)), (1620, 600), (10, 10)),  # too wide
        (_page((10, 10, 100, 50), (10, 900, 100, 50)), (800, 970), (10, 10)),  # too high
        (_page((-50, 10, 100, 50), (300, 30, 100, 50)), (800, 600), (0, 10)),  # fits after a move
        (_page((-900, 10, 100, 50), (300, 30, 100, 50)), (1340, 600), (20, 10)),  # both
        (_page((-50, -50, 0, 0), (10, 10, 100, 50)), (800, 600), (10, 10)),  # not drawn
        (_page((10, 10, 100, 50), size=""), (960, 720), (10, 10)),
        (_page((10, 10, 100, 50), (1500, 30, 100, 50), size=""), (1620, 720), (10, 10)),
        (_page((10, 10, 100, 50), (9000, 30, 100, 50)), (5376, 600), (10, 10)),  # limit of PowerPoint
    ],
)
def test_main_slide_fits_diagram(tmp_path: Path, page: str, slide_size: tuple, first_box: tuple) -> None:
    """The slide grows if the diagram is larger than the page."""
    source, target = tmp_path / "in.drawio", tmp_path / "out.pptx"
    source.write_text(f"<mxfile>{page}</mxfile>")

    with patch("sys.argv", ["drawio2pptx", str(source), str(target)]):
        main()

    presentation = Presentation(target)
    assert (presentation.slide_width / 9525, presentation.slide_height / 9525) == slide_size
    shape = presentation.slides[0].shapes[0]
    assert (shape.left / 9525, shape.top / 9525) == first_box


def write(path: Path, content: str) -> Path:
    path.write_text(content)
    return path


UNKNOWN_SHAPE = _page((10, 10, 100, 50)).replace('id="b0"', 'id="b0" style="shape=unknownBlob;"')


def test_convert_returns_what_it_could_not_draw(tmp_path: Path) -> None:
    source, target = write(tmp_path / "in.drawio", f"<mxfile>{UNKNOWN_SHAPE}</mxfile>"), tmp_path / "out.pptx"

    message, = convert(str(source), str(target))
    assert "unknownblob" in message
    assert len(Presentation(target).slides) == 1
    assert convert(source, target, ConversionConfig(warn_unsupported_effects=False)) == []


def test_convert_reports_bad_input(tmp_path: Path) -> None:
    target = tmp_path / "out.pptx"
    with pytest.raises(FileNotFoundError):
        convert(tmp_path / "missing.drawio", target)
    with pytest.raises(NoDiagramError):
        convert(write(tmp_path / "empty.drawio", "<mxfile/>"), target)
    assert not target.exists()


def test_main_prints_warnings(tmp_path: Path, capsys) -> None:
    source = write(tmp_path / "in.drawio", f"<mxfile>{UNKNOWN_SHAPE}</mxfile>")
    with patch("sys.argv", ["drawio2pptx", str(source), str(tmp_path / "out.pptx")]):
        main()
    output = capsys.readouterr().out
    assert "1 slides" in output and "Warnings (1):" in output and "unknownblob" in output


@pytest.mark.parametrize("content, message", [("<mxfile/>", "No diagrams found in file"), ("not XML", "it is no valid XML")])
def test_main_exits_with_error_for_bad_files(tmp_path: Path, capsys, content: str, message: str) -> None:
    source, target = write(tmp_path / "in.drawio", content), tmp_path / "out.pptx"
    with patch("sys.argv", ["drawio2pptx", str(source), str(target)]), pytest.raises(SystemExit) as error:
        main()
    output = capsys.readouterr()
    assert error.value.code == 1 and message in output.out and "Traceback" not in output.err
    assert not target.exists()


def test_file_without_mxfile_is_converted(tmp_path: Path) -> None:
    model = '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/></root></mxGraphModel>'
    target = tmp_path / "out.pptx"
    assert convert(write(tmp_path / "in.xml", model), target) == []
    assert len(Presentation(target).slides) == 1


def test_main_reads_local_images_of_a_folder(tmp_path: Path, capsys) -> None:
    source, target = tmp_path / "in.drawio", tmp_path / "out.pptx"
    source.write_text(
        '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>'
        '<mxCell id="v" style="shape=image;image=plan.png;" vertex="1" parent="1">'
        '<mxGeometry width="50" height="50" as="geometry"/></mxCell></root></mxGraphModel>'
    )
    Image.new("RGB", (2, 2), "red").save(tmp_path / "plan.png")

    def count_pictures(*options: str) -> int:
        with patch("sys.argv", ["drawio2pptx", str(source), str(target), *options]):
            main()
        return sum(shape.shape_type == MSO_SHAPE_TYPE.PICTURE for shape in Presentation(target).slides[0].shapes)

    assert count_pictures() == 0
    assert "Image could not be loaded and was left out: plan.png" in capsys.readouterr().out
    assert count_pictures("--image-dir", str(tmp_path)) == 1
    assert "Warnings" not in capsys.readouterr().out
    with pytest.raises(SystemExit):
        count_pictures("--image-dir", str(tmp_path / "missing"))
