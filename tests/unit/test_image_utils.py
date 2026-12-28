"""Test module for image utilities"""
import base64
import io
from urllib.parse import quote

import pytest
from PIL import Image

from drawio2pptx.config import ConversionConfig
from drawio2pptx.media import image_utils
from drawio2pptx.media.image_utils import (
    extract_data_uri_image, get_data_uri_size, get_image_size, is_svg_image, load_image_bytes,
    prepare_image_for_pptx, svg_to_png,
)


def test_extract_data_uri_image_base64():
    """Test extracting image from base64 data URI"""
    # Create a simple test image data
    test_data = b"test image data"
    encoded = base64.b64encode(test_data).decode('utf-8')
    data_uri = f"data:image/png;base64,{encoded}"
    
    result = extract_data_uri_image(data_uri)
    assert result == test_data


def test_extract_data_uri_image_url_encoded():
    """Test extracting image from URL-encoded data URI"""
    test_data = "test image data"
    data_uri = f"data:image/png,{test_data}"
    
    result = extract_data_uri_image(data_uri)
    assert result == test_data.encode('utf-8')


def test_extract_data_uri_image_invalid():
    """Test extract_data_uri_image with invalid input"""
    assert extract_data_uri_image(None) is None
    assert extract_data_uri_image("") is None
    assert extract_data_uri_image("not a data uri") is None
    assert extract_data_uri_image("data:") is None


def test_extract_data_uri_image_malformed():
    """Test extract_data_uri_image with malformed data URI"""
    # Missing comma
    result = extract_data_uri_image("data:image/png;base64")
    assert result is None


def svg(content: str, size: str = 'viewBox="0 0 40 20"') -> bytes:
    links = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"'
    return f"<svg {links} {size}>{content}</svg>".encode()


def draw(data: bytes, *args) -> Image.Image:
    return Image.open(io.BytesIO(svg_to_png(data, *args))).convert("RGBA")


RED = '<rect width="40" height="20" fill="red"/>'


@pytest.mark.parametrize("area, size", [
    ((200, 200), (400, 200)), ((200, 60), (240, 120)), ((60, 40), (150, 75)), ((None, None), (200, 100)),
])
def test_svg_fits_its_area(area, size):
    """192 DPI are 2 pixels per px, and more if the short edge of the area had less than 100 pixels."""
    image = draw(svg(RED), *area)
    assert (image.size, image.getpixel((5, 5))) == (size, (255, 0, 0, 255))


@pytest.mark.parametrize("size", [
    'viewBox="0 0 9 6.75"', 'viewBox="0,0,9,6.75" width="100%" height="100%"', 'width="9px" height="6.75"',
    'width="1in" height="19.05mm" viewBox="0 0 9 6.75"', 'width="3" viewBox="0 0 9 6.75"',
    'height="6.75pt" viewBox="0 0 9 6.75"',
])
def test_svg_is_complete_at_any_size(size):
    """The size may have units or fractions, and the image is not cut off."""
    image = draw(svg('<rect width="9" height="6.75"/><rect x="8" y="6" width="1" height="0.75" fill="red"/>', size), 200, 200)
    assert image.size == (400, 300)
    assert (image.getpixel((399, 299)), image.getpixel((340, 299))) == ((255, 0, 0, 255), (0, 0, 0, 255))


@pytest.mark.parametrize("size, corner, middle", [
    ('width="40" height="20"', 255, 255),  # Without a viewBox, it is stretched
    ('viewBox="0 0 40 20"', 0, 255),  # Fits into the area, with empty space around it
    ('width="10" height="10" viewBox="0 0 40 20"', 0, 255),  # Its size does not matter then
    ('viewBox="0 0 40 20" preserveAspectRatio="none"', 255, 255),
    ('viewBox="0 0 40 20" preserveAspectRatio="xMinYMin meet"', 255, 0),
])
def test_svg_that_fills_its_area(size, corner, middle):
    image = Image.open(io.BytesIO(svg_to_png(svg(RED, size), 100, 100, fills_area=True))).convert("RGBA")
    assert image.size == (200, 200)
    assert (image.getpixel((5, 5))[3], image.getpixel((100, 120))[3]) == (corner, middle)


@pytest.mark.parametrize("attributes, sizes", [  # Without a size in HTML, with a width of 50 and with a height of 50
    ("", [(300, 150), (50, 150), (300, 50)]),
    ('width="60"', [(60, 150), (50, 150), (60, 50)]),
    ('width="60" height="40"', [(60, 40), (50, 100 / 3), (75, 50)]),
    ('viewBox="0 0 60 30"', [(60, 30), (50, 25), (100, 50)]),
    ('width="100%" height="40" viewBox="0 0 60 30" preserveAspectRatio="none"', [(300, 150), (50, 150), (300, 50)]),
])
def test_size_of_svg_in_html(attributes, sizes):
    uri = "data:image/svg+xml;base64," + base64.b64encode(svg(RED, attributes)).decode()
    assert [get_data_uri_size(uri, *given) for given in ((None, None), (50, None), (None, 50))] == [
        pytest.approx(size) for size in sizes
    ]


def test_svg_without_size():
    assert draw(svg(RED, ""), 50, 50).size == (100, 100)


@pytest.mark.parametrize("data", [b"broken", b"", b"<svg", b"\xff\xfe"])
def test_broken_svg(data):
    assert svg_to_png(data, 50, 50) is None


def test_svg_with_entities():
    data = b'<!DOCTYPE svg [<!ENTITY color "red">]>' + svg(RED.replace("red", "&color;"))
    assert draw(data).getpixel((5, 5)) == (255, 0, 0, 255)


def test_svg_shows_only_images_it_contains(tmp_path):
    """Files of the person who converts a diagram must not get into the presentation."""
    path = tmp_path / "private.png"
    Image.new("RGB", (4, 4), (0, 255, 0)).save(path)
    embedded = "data:image/png;base64," + base64.b64encode(path.read_bytes()).decode()

    def color(attribute, target, wrap=svg):
        image = f'<image {attribute}="{target}" width="40" height="20" preserveAspectRatio="none"/>'
        return draw(wrap(image)).getpixel((20, 10))

    def inside_svg(image):
        inner = base64.b64encode(svg(image)).decode()
        return svg(f'<image href="data:image/svg+xml;base64,{inner}" width="40" height="20"/>')

    def inside_entity(image):
        return f"<!DOCTYPE svg [<!ENTITY image '{image}'>]>".encode() + svg(RED + "&image;")

    for attribute in ("href", "xlink:href"):
        assert color(attribute, embedded) == (0, 255, 0, 255)
        for target in (path, path.as_uri()):
            assert color(attribute, target) == (0, 0, 0, 0)
            assert color(attribute, target, inside_svg) == (0, 0, 0, 0)
    image = f'<image href="{path}" width="40" height="20"/>'
    assert svg_to_png(inside_entity(image)) is None


@pytest.mark.parametrize("data", [b"\x89PNG binary", b"\xff\xd8\xff JPEG", b"<svg/>"])
def test_base64_images_without_the_base64_marker(data):
    """draw.io writes data:image/png,<base64>, because ";" separates style entries."""
    mime = "svg+xml" if data.startswith(b"<svg") else "png"
    encoded = base64.b64encode(data).decode()
    assert extract_data_uri_image(f"data:image/{mime},{encoded}") == data
    assert extract_data_uri_image(f"data:image/{mime},{quote(encoded, safe='')}") == data


@pytest.mark.parametrize("size", [(100000, 100000), (100000, 1), (3, 100000)])
def test_large_svg_images_do_not_fill_the_memory(size):
    svg = b'<svg xmlns="http://www.w3.org/2000/svg" width="40" height="40"><rect width="40" height="40"/></svg>'
    for fills_area in (True, False):
        width, height = get_image_size(svg_to_png(svg, *size, fills_area=fills_area))
        assert width * height <= 8192 ** 2


def test_web_images_can_be_left_out(monkeypatch):
    monkeypatch.setattr("drawio2pptx.media.image_utils.download", lambda url: pytest.fail("It was loaded"))
    for name in ("a.png", "a.svg"):
        content = prepare_image_for_pptx(
            file_path=f"https://example.com/{name}", config=ConversionConfig(web_images=False),
        )[0]
        assert content is None


def test_url_encoded_svg():
    assert extract_data_uri_image("data:image/svg+xml,%3Csvg%2F%3E") == b"<svg/>"


def test_svg_is_recognized_by_type_not_by_chance():
    """Base64 data can contain the letters "svg"."""
    assert not is_svg_image(b"\x89PNG", data_uri="data:image/png,aaSVGaaa")
    assert is_svg_image(b"x", data_uri="data:image/svg+xml,aaaa")


@pytest.fixture
def images(tmp_path):
    """A folder with images, next to an image that is not in it."""
    folder = tmp_path / "images"
    (folder / "sub").mkdir(parents=True)
    for path in (folder / "a b.png", folder / "sub" / "c.png", tmp_path / "secret.png"):
        Image.new("RGB", (2, 2), "red").save(path)
    (folder / "d.svg").write_text('<svg xmlns="http://www.w3.org/2000/svg" width="2" height="2"/>')
    (folder / "notes.txt").write_text("private")
    return folder


def test_local_images_in_the_folder_are_read(images):
    paths = ["a b.png", "sub/c.png", "sub/../d.svg", str(images / "a b.png"), (images / "a b.png").as_uri()]
    for path in paths:
        assert load_image_bytes(file_path=path, image_dir=str(images)), path
        assert load_image_bytes(file_path=path) is None, path


def test_other_local_files_are_not_read(images):
    secret = images.parent / "secret.png"
    paths = [
        "../secret.png", str(secret), secret.as_uri(), "notes.txt", "missing.png", "sub", "", "a\0b.png",
        "//server/a.png", "\\\\server\\a.png", "file://server/a.png", "file:////server/a.png", "file://[/a.png",
    ]
    for path in paths:
        assert load_image_bytes(file_path=path, image_dir=str(images)) is None, path


def test_links_out_of_the_folder_are_not_followed(images):
    try:
        (images / "link.png").symlink_to(images.parent / "secret.png")
    except OSError:
        pytest.skip("Links cannot be created here")
    assert load_image_bytes(file_path="link.png", image_dir=str(images)) is None


@pytest.mark.parametrize("kind", ["webp", "avif"])
def test_web_images_become_png(kind):
    """PowerPoint cannot show WebP and AVIF images"""
    source = io.BytesIO()
    Image.new("RGBA", (30, 20), (200, 40, 40, 0)).save(source, kind, lossless=True, quality=100)
    data = source.getvalue()
    content, width, height, is_svg = prepare_image_for_pptx(
        data_uri=f"data:image/{kind};base64,{base64.b64encode(data).decode()}"
    )
    assert content.startswith(b"\x89PNG") and (width, height, is_svg) == (30, 20, False)
    assert Image.open(io.BytesIO(content)).getpixel((15, 10))[3] == 0
    broken = base64.b64encode(data[:-1]).decode()
    assert prepare_image_for_pptx(data_uri=f"data:image/{kind};base64,{broken}")[0] is None


def test_avif_with_a_general_brand_becomes_png():
    """Some programs name AVIF only as one of the compatible formats"""
    source = io.BytesIO()
    Image.new("RGB", (30, 20), "red").save(source, "avif")
    data = source.getvalue()
    data = data[:8] + b"mif1" + data[12:]
    assert prepare_image_for_pptx(
        data_uri=f"data:image/avif;base64,{base64.b64encode(data).decode()}"
    )[0].startswith(b"\x89PNG")


@pytest.mark.parametrize("kind, orientation, size, top_left", [
    ("JPEG", 1, (30, 20), "red"), ("JPEG", 3, (30, 20), "blue"), ("JPEG", 6, (20, 30), "red"),
    ("JPEG", 8, (20, 30), "blue"), ("MPO", 1, (30, 20), "red"),
])
def test_photos_are_upright(kind, orientation, size, top_left):
    """PowerPoint ignores how the camera was held, and python-pptx does not know files with several images"""
    photo = Image.new("RGB", (30, 20), "red")
    photo.paste("blue", (15, 0, 30, 20))
    exif = Image.Exif()
    exif[0x0112] = orientation
    more = {"save_all": True, "append_images": [Image.new("RGB", (3, 2))]} if kind == "MPO" else {"exif": exif}
    source = io.BytesIO()
    photo.save(source, kind, **more)
    data_uri = f"data:image/jpeg;base64,{base64.b64encode(source.getvalue()).decode()}"
    assert get_data_uri_size(data_uri) == size
    content, width, height, _ = prepare_image_for_pptx(data_uri=data_uri)
    result = Image.open(io.BytesIO(content))
    assert (width, height) == size and result.format == "JPEG"
    red, _, blue = result.getpixel((3, 3))
    assert (red > blue) == (top_left == "red")


def test_icons_become_png():
    """The largest picture of an ICO file"""
    source = io.BytesIO()
    Image.new("RGBA", (48, 48), "red").save(source, "ico", sizes=[(16, 16), (48, 48), (32, 32)])
    data_uri = f"data:image/x-icon;base64,{base64.b64encode(source.getvalue()).decode()}"
    assert get_data_uri_size(data_uri) == (48, 48)
    content, *size = prepare_image_for_pptx(data_uri=data_uri)
    assert content.startswith(b"\x89PNG") and size == [48, 48, False]


def _svg(content: str) -> bytes:
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="50" height="50">'
        f'{content}</svg>'
    ).encode()


def _nest(depth: int) -> str:
    return "<g>" * depth + '<rect width="50" height="50"/>' + "</g>" * depth


@pytest.mark.parametrize("content", [
    _nest(5000),
    '<g id="u0"/>' + "".join(f'<g id="u{i}"><use xlink:href="#u{i - 1}"/></g>' for i in range(1, 1000)),
    "<style>" + "".join(f".m{i}{{mask:url(#u{i - 1})}}" for i in range(1, 1000)) + "</style>"
    + "".join(f'<mask id="u{i}"><rect class="m{i}" width="9" height="9"/></mask>' for i in range(1000)),
    f'<image width="50" height="50" href="data:image/svg+xml;base64,{base64.b64encode(_svg(_nest(1000))).decode()}"/>',
    '<image href="data:image/svg+xml;base64,H4sIAAAAAAAAAwMAAAAAAAAAAAA="/>',
    f'<text y="20">{"a" * 100000}</text>',
], ids=["groups", "uses", "masks-in-css", "image", "compressed-image", "text"])
def test_svg_that_takes_too_long_is_left_out(content):
    """resvg would end the whole process if groups are nested too deeply."""
    assert svg_to_png(_svg(content)) is None


@pytest.mark.parametrize("content", [
    _nest(250),
    '<mask id="a"><rect width="9" height="9" mask="url(#a)"/></mask><rect width="50" height="50"/>',
], ids=["groups", "loop"])
def test_svg_with_much_nesting_is_drawn(content):
    with Image.open(io.BytesIO(svg_to_png(_svg(content)))) as image:
        assert image.convert("RGBA").getpixel((image.width // 2, image.height // 2)) == (0, 0, 0, 255)


def test_svg_with_many_effects_gets_fewer_pixels():
    def draw(count: int) -> int:
        content = '<g opacity="0.9">' * count + '<rect width="9" height="9"/>' + "</g>" * count
        with Image.open(io.BytesIO(svg_to_png(_svg(content), 3000, 3000))) as image:
            return image.width

    assert draw(1) == 6000
    assert draw(200) < 1200


def test_huge_images_do_not_fill_the_memory(monkeypatch):
    monkeypatch.setattr(image_utils, "_MAX_PIXELS", 100 * 100)
    content = io.BytesIO()
    Image.new("RGB", (120, 100)).save(content, "WEBP")
    assert prepare_image_for_pptx(data_uri=_data_uri(content.getvalue(), "webp"))[0] is None
    content, exif = io.BytesIO(), Image.Exif()
    exif[0x0112] = 6
    Image.new("RGB", (160, 80)).save(content, "JPEG", exif=exif)
    assert prepare_image_for_pptx(data_uri=_data_uri(content.getvalue(), "jpeg"))[1:3] == (40, 80)


def _data_uri(content: bytes, kind: str) -> str:
    return f"data:image/{kind};base64,{base64.b64encode(content).decode()}"


def test_clearing_the_cache_keeps_other_files(tmp_path):
    (tmp_path / "stencils").mkdir()
    cached = [tmp_path / f"{'a1' * 32}.png", tmp_path / "stencils" / f"{'b2' * 8}.js"]
    for path in cached:
        path.write_text("x")
    other = tmp_path / "photo.png"
    other.write_text("x")
    image_utils.clear_image_cache(str(tmp_path))
    assert list(tmp_path.iterdir()) == [other]
    other.unlink()
    image_utils.clear_image_cache(str(tmp_path))
    assert not tmp_path.exists()
    tmp_path.mkdir()
