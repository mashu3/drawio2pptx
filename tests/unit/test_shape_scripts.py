"""The interpreter of the scripts that draw shapes, and the canvas they draw on."""
import pytest
from lxml import etree as ET

from drawio2pptx.stencil.script import Machine, ScriptError, native
from drawio2pptx.stencil.shape_scripts import ShapeScripts, find_script

SHAPE = """
function Test() { mxShape.call(this); }
mxUtils.extend(Test, mxShape);
Test.prototype.paintVertexShape = function(c, x, y, w, h) { %s };
mxCellRenderer.registerShape('mxgraph.test.shape', Test);
"""


def evaluate(text, **names):
    """Return what a script passes to the function "show"."""
    shown = []
    machine = Machine({"show": native(lambda *values: shown.extend(values)), **names})
    machine.start()
    machine.run(text)
    return shown


def draw(body, style=None, w=100, h=50):
    scripts = ShapeScripts()
    scripts.load(SHAPE % body)
    return scripts.draw("mxgraph.test.shape", style or {}, w, h, lambda name: None)


@pytest.mark.parametrize("text, expected", [
    ("1 + 2 * 3 - 4 / 2 % 3", 5),
    ("(1 + 2) * -3", -9),
    ("'a' + 1 + 2", "a12"),
    ("1 + 2 + 'a'", "3a"),
    ("'3' * '4'", 12),
    ("1 / 0 > 1e300", True),
    ("'5' == 5 && '5' !== 5", True),
    ("null == undefined", True),
    ("0 || 'other'", "other"),
    ("1 ? 2 ? 'a' : 'b' : 'c'", "a"),
    ("!'' && !!'0'", True),
    ("0x1F + .5", 31.5),
    ("[1, 2, 3].length", 3),
    ("({a: {b: [4]}}).a['b'][0]", 4),
    ("(function(a, b) { return a - b; })(5, 3)", 2),
    ("((a, b) => a * b)(5, 3)", 15),
    ("'it\\'s' + \"\\u0041\"", "it'sA"),
])
def test_expressions(text, expected):
    assert evaluate(f"show({text});") == [expected]


@pytest.mark.parametrize("text, expected", [
    ("for (var i = 0, n = 0; i < 5; i++) { if (i == 1) continue; if (i == 4) break; n += i; } show(n);", [5]),
    ("var i = 0; while (i < 3) i++; do { i += 10; } while (i < 5); show(i);", [13]),
    ("switch (2) { case 1: show(1); case 2: show(2); case 3: show(3); break; default: show(4); }", [2, 3]),
    ("function f() { return later; var later = 1; } show(f() == null);", [True]),
    ("var add = function(n) { return function(m) { return n + m; }; }; show(add(1)(2));", [3]),
    ("function A() { this.n = 1; } A.prototype.get = function() { return this.n; }; show(new A().get());", [1]),
    ("var a = 1 // comment\nvar b = 2 /* another\n one */\nshow(a, b)", [1, 2]),
])
def test_statements(text, expected):
    assert evaluate(text) == expected


def test_a_statement_that_fails_does_not_stop_the_others():
    assert evaluate("show(1); missing.value = 1; show(2); var = ; show(3); class X {} show(4);") == [1, 2, 3, 4]


def test_a_function_after_a_failing_statement_without_semicolon_is_read():
    text = "Missing.handler = function(a) { return [a]; }\n\nfunction f() { return 1; }\nshow(f());"
    assert evaluate(text) == [1]


@pytest.mark.parametrize("body, message", [
    ("while (true) {}", "too many steps"),
    ("var f = function() { f(); }; f();", None),
    ("var s = 'aaaaaaaaaa'; while (true) s += s;", "too long"),
    ("var a = [1]; while (true) a = a.concat(a);", "too long"),
    ("var a = ['']; while (true) a = [a, a, a]; ", "too many steps"),
    ("var a = ['']; for (var i = 0; i < 60; i++) a = [a, a]; a.join('');", "too long"),
    ("var a = ['']; for (var i = 0; i < 60; i++) a = [a, a]; a.join() + 1;", "too long"),
    ("var a = []; a.push(a); a.join();", None),
    ("a.b.c();", "unknown name"),
    ("eval('1');", "unknown name"),
    ("c.missing();", "not a function"),
    ("c.moveTo.constructor('return 1')();", None),
    ("this.__class__.x();", None),
    ("c.begin(); c.moveTo(0 / 0, 1);", "not a position"),
])
def test_scripts_that_cannot_run(body, message):
    with pytest.raises(ScriptError, match=message):
        draw(body)


def test_path_without_begin_is_not_drawn():
    parts, _ = draw("c.rect(x, y, w, h); c.fill(); c.moveTo(0, 0); c.lineTo(w, h); c.stroke();")
    assert [(part.fill, part.stroke) for part in parts] == [("shape-fill", None)]


def test_every_outline_begins_with_a_move():
    parts, _ = draw("c.begin(); c.moveTo(0, 0); c.lineTo(9, 0); c.close(); c.lineTo(9, 9); c.stroke();")
    assert [command[0] for command in parts[0].commands] == ["M", "L", "Z", "M", "L"]


def test_random_numbers_are_the_same_each_time():
    body = "c.rect(0, 0, w * Math.random(), h); c.stroke();"
    assert draw(body) == draw(body)


def test_text():
    _, (text,) = draw("c.setFontSize(10); c.setFontColor('#ff0000'); c.text(w, 5, 0, 0, 'a\\u0000b', 'right', 'top');")
    (run,) = text.paragraphs[0].runs
    assert (run.text, run.font_size, run.font_color, text.x + text.w, text.y) == ("ab", 10, "FF0000", 100, 5)


@pytest.mark.parametrize("shape_type, expected", [
    ("mxgraph.electrical.logic_gates.logic_gate", "mxElectrical"),
    ("mxgraph.mockup.forms.checkbox", "mockup/mxMockupForms"),
    ("mxgraph.aws4.lambda", None),
    ("ellipse", None),
])
def test_script_of_a_shape(shape_type, expected):
    assert find_script(shape_type) == expected


@pytest.mark.parametrize("direction, box", [
    ("east", (0, 0, 60, 20)), ("south", (60, 20, 120, 40)), ("north", (-20, 10, 40, 30)),
])
def test_stencils_in_turned_shapes(direction, box):
    """draw.io lays out a stencil that is part of a shape for the direction of the shape, although this is turned"""
    icon = ET.fromstring('<shape w="10" h="10"><foreground><rect x="0" y="0" w="10" h="10"/><fill/></foreground></shape>')
    scripts = ShapeScripts()
    scripts.load(SHAPE % "mxStencilRegistry.getStencil('icon').drawShape(c, this, x, y, 60, 20);")
    parts, _ = scripts.draw("mxgraph.test.shape", {"direction": direction}, 100, 50, lambda name: icon)
    points = [command[-2:] for command in parts[0].commands if len(command) > 1]
    xs, ys = zip(*points)
    assert (min(xs), min(ys), max(xs), max(ys)) == pytest.approx(box)
