"""Tests for AWS icon resolution (no network access)."""
import base64
import logging

import pytest

from drawio2pptx.media import image_utils
from drawio2pptx.stencil import aws_icons

STENCIL_XML = b"""<shapes name="mxgraph.aws4">
<shape name="illustration users" w="10" h="20"><foreground><path>
<move x="0" y="0"/><line x="10" y="0"/><line x="10" y="20"/><close/>
</path></foreground></shape>
<shape name="brand new service" w="10" h="10"><foreground><path>
<move x="1" y="2"/><line x="3" y="4"/><close/>
</path></foreground></shape>
</shapes>"""


@pytest.fixture(autouse=True)
def _fresh_stencil_cache():
    aws_icons._reset_aws4_stencil_cache()
    yield
    aws_icons._reset_aws4_stencil_cache()


@pytest.fixture
def fetches(monkeypatch):
    """Replace downloads; set ``result`` to choose what they return."""

    class Fetches:
        result = STENCIL_XML

    state = Fetches()
    state.urls = []

    def fake_load(data_uri=None, file_path=None):
        state.urls.append(file_path)
        return state.result

    monkeypatch.setattr(image_utils, "load_image_bytes", fake_load)
    return state


def _svg(image):
    return base64.b64decode(image.data_uri.split(",", 1)[1]).decode("utf-8")


def test_stencil_url_is_pinned_to_a_release():
    """draw.io deleted aws4.xml from its dev branch, so a moving ref must not be used."""
    assert "/jgraph/drawio/v31.4.5/" in aws_icons._AWS4_STENCIL_XML_URL


def test_mapped_stencil_icon_is_drawn(fetches):
    image = aws_icons.get_aws_icon_image_data("mxgraph.aws4.illustration_users")
    assert "M 0 0 L 10 0 L 10 20 Z" in _svg(image)


def test_unmapped_resource_icon_falls_back_to_stencil(fetches):
    image = aws_icons.get_aws_icon_image_data(
        "mxgraph.aws4.resourceIcon",
        "shape=mxgraph.aws4.resourceIcon;resIcon=mxgraph.aws4.brand_new_service;fillColor=#7AA116;",
    )
    svg = _svg(image)
    assert "M 1 2 L 3 4 Z" in svg
    assert "#7AA116" in svg


def test_url_icon_does_not_need_stencil_file(fetches):
    image = aws_icons.get_aws_icon_image_data("mxgraph.aws4.lambda_function")
    assert image.file_path.startswith("https://")
    assert fetches.urls == []


def test_failed_download_warns_once_and_is_not_repeated(fetches, caplog):
    fetches.result = None
    with caplog.at_level(logging.WARNING, logger="drawio2pptx"):
        for _ in range(3):
            assert aws_icons.get_aws_icon_image_data("mxgraph.aws4.illustration_users") is None
    assert len(fetches.urls) == 1
    assert [r.levelname for r in caplog.records] == ["WARNING"]
    assert aws_icons._AWS4_STENCIL_XML_URL in caplog.text


def test_download_is_retried_after_wait(fetches, monkeypatch):
    fetches.result = None
    assert aws_icons.get_aws_icon_image_data("mxgraph.aws4.illustration_users") is None
    fetches.result = STENCIL_XML
    monkeypatch.setattr(aws_icons, "_AWS4_XML_RETRY_SECONDS", 0.0)
    assert aws_icons.get_aws_icon_image_data("mxgraph.aws4.illustration_users") is not None


def test_icon_urls_use_fixed_versions():
    """A moving version such as @latest can drop or rename files."""
    urls = [spec[1] for spec in aws_icons._AWS4_ICON_MAP.values() if spec[0] == "url"]
    assert urls
    assert not [url for url in urls if "@latest" in url]


@pytest.mark.parametrize(
    "res_icon, expected",
    [
        ("s3", "AmazonSimpleStorageService.svg"),
        ("rds", "AmazonRDS.svg"),
        ("vpc", "AmazonVirtualPrivateCloud.svg"),
        ("cloudfront", "AmazonCloudFront.svg"),
        ("ecs", "AmazonElasticContainerService.svg"),
        ("eks", "AmazonElasticKubernetesService.svg"),
        ("key_management_service", "AWSKeyManagementService.svg"),
    ],
)
def test_common_service_tiles_use_official_icons(fetches, res_icon, expected):
    image = aws_icons.get_aws_icon_image_data(
        "mxgraph.aws4.resourceIcon",
        f"shape=mxgraph.aws4.resourceIcon;resIcon=mxgraph.aws4.{res_icon};",
    )
    assert image.file_path.endswith(f"/architecture-service/{expected}")


@pytest.mark.parametrize(
    "shape, expected",
    [
        ("bucket", "AmazonSimpleStorageServiceBucket.svg"),
        ("rule", "AWSIoTRule.svg"),
        # draw.io's names for these two are swapped relative to the official files.
        ("archive", "AmazonSimpleStorageServiceGlacierVault.svg"),
        ("vault", "AmazonSimpleStorageServiceGlacierArchive.svg"),
    ],
)
def test_resource_shapes_match_the_drawn_icon(fetches, shape, expected):
    image = aws_icons.get_aws_icon_image_data(f"mxgraph.aws4.{shape}")
    assert image.file_path.endswith(f"/resource/{expected}")
