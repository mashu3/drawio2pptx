"""Where the cells of tables in labels go."""
import pytest
from lxml import html

from drawio2pptx.loader.html_tables import Area, lay_out_html
from drawio2pptx.model.intermediate import TextRun


def lay_out(text, w=200.0, h=100.0, fills=True, wraps=False, align="left", **others):
    root = html.fromstring(f"<div>{text}</div>")
    run = TextRun("", "Helvetica", 10.0)
    area = Area(w, h, align, "middle", wraps, fills, fills, **others)
    return lay_out_html(root, run, area, lambda paragraphs: paragraphs)


def texts_of(labels):
    return {label.paragraphs[0].runs[0].text: label for label in labels if label.paragraphs}


def test_rows_and_columns_share_the_size():
    cells = texts_of(lay_out(
        '<table cellspacing="0" cellpadding="0" style="width:100%;height:100%">'
        '<tr height="30%"><td width="25%">a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>'
    ))
    assert {name: (label.x, label.y, label.w, label.h) for name, label in cells.items()} == {
        "a": pytest.approx((0, 0, 50, 30)), "b": pytest.approx((50, 0, 150, 30)),
        "c": pytest.approx((0, 30, 50, 70)), "d": pytest.approx((50, 30, 150, 70)),
    }


def test_fixed_rows_keep_their_height():
    cells = texts_of(lay_out(
        '<table cellspacing="0" height="100%"><tr><td height="25">a</td></tr><tr><td height="25">b</td></tr>'
        "<tr><td></td></tr></table>"
    ))
    assert (cells["a"].h, cells["b"].y, cells["b"].h) == (25, 25, 25)


def test_spans():
    cells = texts_of(lay_out(
        '<table cellspacing="0" width="100%"><tr><td rowspan="2">a</td><td colspan="2">b</td></tr>'
        "<tr><td>c</td><td>d</td></tr></table>"
    ))
    assert cells["a"].h == pytest.approx(cells["b"].h + cells["c"].h)
    assert cells["b"].w == pytest.approx(cells["c"].w + cells["d"].w)
    assert cells["c"].x == cells["b"].x


def test_spans_that_are_too_large_are_limited():
    assert len(lay_out('<table><tr><td rowspan="999999" colspan="99999999">a</td></tr></table>')) == 1


def test_text_wraps_in_its_column_only_if_it_has_to():
    row = "<table><tr><td>some words that are long</td><td>b</td></tr></table>"
    assert texts_of(lay_out(row, w=60, fills=False, wraps=True))["some words that are long"].word_wrap
    assert not texts_of(lay_out(row, w=300, fills=False, wraps=True))["some words that are long"].word_wrap


def test_narrow_label_is_aligned():
    table = "<table><tr><td>a</td></tr></table>"
    left, center, right = (lay_out(table, fills=False, align=align)[0].x for align in ("left", "center", "right"))
    assert left == 2 < center < right < 200


def test_lines_and_fills():
    (cell,) = lay_out(
        '<table cellspacing="0"><tr><td style="border:2px solid red" bgcolor="#00FF00">a</td></tr></table>'
    )
    assert (cell.border, cell.border_width, cell.fill) == ("FF0000", 2, "00FF00")
    line, _ = sorted(
        lay_out('<table><tr><td style="border-bottom:1px solid blue">a</td></tr></table>'), key=lambda item: item.h
    )
    assert (line.fill, line.h, line.paragraphs) == ("0000FF", 1, [])


def test_text_between_cells_goes_above_the_table():
    labels = lay_out("<table><tr>stray<td>a</td></tr><caption>title</caption></table>", fills=False)
    assert labels[0].paragraphs[0].runs[0].text == "title"


def test_empty_table():
    assert lay_out("<table></table>") == []


def test_deeply_nested_tables_are_quick():
    text = "a"
    for _ in range(15):
        text = f"<table><tr><td>{text}</td></tr></table>"
    assert len(lay_out(text)) == 1


SMALL = (
    '<table cellspacing="0" cellpadding="0" style="width:100%;height:100%">'
    '<tr><td width="25%" height="30%">a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>'
)


@pytest.mark.parametrize("others, a, d", [
    ({"direction": "rtl"}, (150, 0, 50, 30), (0, 30, 150, 70)),
    # Turned counterclockwise: lines start at the bottom, and the first row is on the left
    ({"is_turned": True}, (0, 75, 60, 25), (60, 0, 140, 75)),
    # The width is still the one from left to right if lines run downwards
    ({"direction": "vertical-rl"}, (150, 0, 50, 30), (0, 30, 150, 70)),
    ({"direction": "vertical-lr"}, (0, 0, 50, 30), (50, 30, 150, 70)),
])
def test_direction_of_the_lines(others, a, d):
    cells = texts_of(lay_out(SMALL, **others))
    assert (cells["a"].x, cells["a"].y, cells["a"].w, cells["a"].h) == pytest.approx(a)
    assert (cells["d"].x, cells["d"].y, cells["d"].w, cells["d"].h) == pytest.approx(d)
    assert cells["a"].vertical == others.get("is_turned", False)
    assert cells["a"].direction == others.get("direction", "ltr")


@pytest.mark.parametrize("others", [{"is_turned": True}, {"direction": "vertical-rl"}, {"direction": "vertical-lr"}])
def test_padding_and_lines_of_text_that_is_not_horizontal(others):
    cell = 'style="padding-left:9px;border-right:2px solid red"'
    labels = lay_out(f"<table><tr><td {cell}>a</td></tr></table>", **others)
    line, text = sorted(labels, key=lambda item: item.w * item.h)
    top, left, bottom, right = text.insets
    if "is_turned" in others:
        # What was on the left is at the bottom
        assert bottom == 9 and line.h == 2 and line.y == text.y
    else:
        assert left == 9 and line.w == 2 and line.x + line.w == pytest.approx(text.x + text.w)


def test_box_around_all():
    box, cell = lay_out("<table><tr><td>a</td></tr></table>", fills=False, border=(1.0, "FF0000", None), fill="00FF00")
    assert (box.border, box.fill, cell.border, cell.fill) == ("FF0000", "00FF00", None, None)
    assert box.x < cell.x and box.x + box.w > cell.x + cell.w


def test_label_of_a_connector_is_around_its_point():
    (cell,) = lay_out("<table><tr><td>a</td></tr></table>", w=0, h=0, fills=False, align="center")
    assert (cell.x + cell.w / 2, cell.y + cell.h / 2) == pytest.approx((0, 0))
