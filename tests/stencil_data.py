"""Self-made stencil data in the file format used by draw.io (no draw.io assets)."""
import base64
import struct
import zlib

from lxml import etree as ET

SHAPES_XML = """
<shapes name="mxgraph.test.icons">
  <shape name="Two Tone" w="100" h="100" aspect="variable" strokewidth="inherit">
    <background><rect x="0" y="0" w="100" h="100"/></background>
    <foreground>
      <fillstroke/>
      <fillcolor color="#ff0000"/>
      <path><move x="10" y="10"/><line x="50" y="10"/><arc rx="20" ry="20" x-axis-rotation="0" large-arc-flag="0" sweep-flag="1" x="50" y="50"/><close/></path>
      <fill/>
    </foreground>
  </shape>
  <shape name="Glyph" w="50.5" h="100" aspect="fixed" strokewidth="inherit">
    <foreground>
      <rect x="0" y="0" w="20" h="100"/><fill/>
      <rect x="30.5" y="0" w="20" h="100"/><fill/>
    </foreground>
  </shape>
  <shape name="10700" w="10" h="10" aspect="variable" strokewidth="inherit">
    <foreground><ellipse x="0" y="0" w="10" h="10"/><fill/></foreground>
  </shape>
  <shape name="Example.org" w="10" h="10" aspect="variable" strokewidth="inherit">
    <foreground><rect x="2" y="2" w="6" h="6"/><fillstroke/></foreground>
  </shape>
  <shape name="Labelled" w="10" h="10" aspect="variable" strokewidth="inherit">
    <foreground><rect x="0" y="0" w="10" h="10"/><fill/><text str="Hi" x="5" y="5"/></foreground>
  </shape>
</shapes>
"""
KUBERNETES_XML = """
<shapes name="mxgraph.kubernetes{0}">
  <shape name="frame" w="20" h="20" aspect="fixed" strokewidth="inherit">
    <foreground><path><move x="10" y="0"/><line x="20" y="10"/><line x="10" y="20"/><line x="0" y="10"/><close/></path><fill/></foreground>
  </shape>
  <shape name="svc" w="10" h="10" aspect="fixed" strokewidth="inherit">
    <foreground><rect x="0" y="4" w="10" h="2"/><fill/></foreground>
  </shape>
  <shape name="hpa" w="10" h="10" aspect="fixed" strokewidth="inherit">
    <foreground><rect x="4" y="0" w="2" h="10"/><fill/></foreground>
  </shape>
</shapes>
"""
LIBRARIES = (SHAPES_XML, KUBERNETES_XML.format(""), KUBERNETES_XML.format("2"))

_DRAW_TAGS = {"move", "line", "quad", "curve", "arc", "rect", "roundrect", "ellipse", "text"}


def encode(xml: str) -> bytes:
    """Encode a <shapes> element; the inverse of decode_stencils."""
    ops, xs, ys, numbers = bytearray(), bytearray(), bytearray(), bytearray()
    strings, tags, attrs = [], [], []
    state = {}

    def varint(stream, value):
        value = value * 2 if value >= 0 else -value * 2 - 1
        while value > 127:
            stream.append(value & 127 | 128)
            value >>= 7
        stream.append(value)

    def index(names, name):
        if name not in names:
            names.append(name)
            strings.append(name)
        return names.index(name)

    def visit(element):
        if element.tag == "shape":
            state.clear()
        children = list(element)
        ops.append(index(tags, element.tag) << 1 | (not children))
        ops.append(len(element.attrib))
        for name, text in element.attrib.items():
            ops.append(index(attrs, name))
            try:
                value = round(float(text) * 1000)
            except ValueError:
                ops.append(0)
                strings.append(text)
                continue
            ops.append(1)
            key, stream = (element.tag, name), numbers
            if element.tag in _DRAW_TAGS and name[0] in "xy" and name[1:] in ("", "1", "2", "3"):
                key, stream = name[0], xs if name[0] == "x" else ys
            varint(stream, value - state.get(key, 0))
            state[key] = value
        for child in children:
            visit(child)
        if children:
            ops.append(255)

    visit(ET.fromstring(xml, ET.XMLParser(remove_blank_text=True)))
    text = "\0".join(strings).encode()
    streams = [bytes(ops), bytes(xs), bytes(ys), bytes(numbers), text]
    return struct.pack(">5I", *map(len, streams)) + b"".join(streams)


def bundle(*libraries: str) -> bytes:
    """Return the content of a stencils.min.js file."""
    entries = ""
    for index, xml in enumerate(libraries or LIBRARIES):
        compressor = zlib.compressobj(9, zlib.DEFLATED, -15)
        data = compressor.compress(encode(xml)) + compressor.flush()
        entries += f"f['test{index}.xml'] = '{base64.b64encode(data).decode()}';"
    return f"(function(f){{{entries}}})();".encode()
