"""Native connectors: the path drawn by PowerPoint must be the path of draw.io."""
import math
import random

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Emu

from drawio2pptx.geom.units import px_to_emu
from drawio2pptx.writer.connector_shape import attach_connector, set_elbow_geometry


@pytest.fixture
def slide():
    presentation = Presentation()
    return presentation.slides.add_slide(presentation.slide_layouts[6])


def add_line(slide):
    return slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 1, 1)


def drawn_points(connector) -> list:
    """Corners of an elbow connector in px, computed as PowerPoint does."""
    transform = connector._element.spPr.xfrm
    w, h = transform.ext.cx, transform.ext.cy
    adjust = [int(gd.get("fmla").split()[1]) / 100000 for gd in connector._element.spPr.xpath("a:prstGeom/a:avLst/a:gd")]
    segments = int(connector._element.spPr.xpath("a:prstGeom/@prst")[0][-1])
    points = [(0, 0)]
    for index in range(1, segments):
        x, y = points[-1]
        size = (w, h)[1 - index % 2]
        value = adjust[index - 1] * size if index <= len(adjust) else size
        points.append((value, y) if index % 2 else (x, value))
    points.append((w, h))
    angle = math.radians(int(transform.get("rot", 0)) / 60000)
    result = []
    for x, y in points:
        x = (w - x if transform.get("flipH") == "1" else x) - w / 2
        y = (h - y if transform.get("flipV") == "1" else y) - h / 2
        result.append((
            (transform.off.x + w / 2 + x * math.cos(angle) - y * math.sin(angle)) / px_to_emu(1),
            (transform.off.y + h / 2 + x * math.sin(angle) + y * math.cos(angle)) / px_to_emu(1),
        ))
    return result


def orthogonal_paths():
    """Paths with two to five segments in all directions, also with ends at the same x or y."""
    generator = random.Random(1)
    for segments in range(2, 6):
        for index in range(60):
            axis = index % 2
            point = [300, 300]
            path = [tuple(point)]
            for _ in range(segments):
                point[axis] += generator.choice([-1, 1]) * generator.choice([20, 40, 75])
                path.append(tuple(point))
                axis = 1 - axis
            yield path


def test_elbow_connectors_follow_the_path(slide):
    for path in orthogonal_paths():
        line = add_line(slide)
        assert set_elbow_geometry(line, path, curved=False)
        for drawn, expected in zip(drawn_points(line), path):
            assert drawn == pytest.approx(expected, abs=0.2), path


@pytest.mark.parametrize("path", [
    [(0, 0), (50, 0)],
    [(0, 0), (50, 20), (50, 80)],
    [(0, 0), (10, 0), (10, 10), (20, 10), (20, 20), (30, 20), (30, 30)],
])
def test_other_paths_are_refused(slide, path):
    line = add_line(slide)
    assert not set_elbow_geometry(line, path, curved=False)
    assert line._element.spPr.xpath("a:prstGeom/@prst") == ["line"]


@pytest.mark.parametrize("shape_type, rotation, end, site", [
    (MSO_SHAPE.RECTANGLE, 0, (100, 0), 0),
    (MSO_SHAPE.RECTANGLE, 0, (0, 40), 1),
    (MSO_SHAPE.RECTANGLE, 0, (200, 60), 3),
    (MSO_SHAPE.OVAL, 0, (100, 100), 4),
    (MSO_SHAPE.OVAL, 0, (200, 50), 6),
    (MSO_SHAPE.RECTANGLE, 180, (100, 0), 2),
])
def test_ends_are_attached_to_the_nearest_site(slide, shape_type, rotation, end, site):
    shape = slide.shapes.add_shape(shape_type, 0, 0, Emu(px_to_emu(200)), Emu(px_to_emu(100)))
    shape.rotation = rotation
    line = add_line(slide)
    attach_connector(line, [(500, 500), end], None, shape, {})
    assert line._element.xpath("p:nvCxnSpPr/p:cNvCxnSpPr/a:stCxn") == []
    (attached,) = line._element.xpath("p:nvCxnSpPr/p:cNvCxnSpPr/a:endCxn")
    assert (attached.get("id"), attached.get("idx")) == (str(shape.shape_id), str(site))
