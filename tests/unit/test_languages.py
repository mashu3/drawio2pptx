"""Language and font of East Asian text."""
import pytest

from drawio2pptx.fonts import east_asian_font
from drawio2pptx.loader.languages import set_languages
from drawio2pptx.model.intermediate import GroupElement, Label, Page, ShapeElement, TextElement, TextParagraph, TextRun


@pytest.mark.parametrize("texts, languages", [
    (["設計", "plain", "これ"], ["ja-JP", None, "ja-JP"]),
    (["設計", "한국어"], ["ko-KR", "ko-KR"]),
    (["设计", "→ é"], ["zh-CN", None]),
    (["設計", "構成図"], ["ja-JP", "ja-JP"]),
    (["한국어", "カナ", "設計"], ["ko-KR", "ja-JP", "ja-JP"]),
])
def test_chinese_characters_follow_the_other_text(texts, languages):
    labels = [Label([TextParagraph([TextRun(text)])]) for text in texts]
    first, *others = labels
    shape = ShapeElement(label=first, texts=others[:1])
    set_languages([Page(elements=[GroupElement(elements=[shape]), *(TextElement(label=item) for item in others[1:])])])
    assert [label.paragraphs[0].runs[0].language for label in labels] == languages


@pytest.mark.parametrize("family, language, font", [
    ("Helvetica", "ja-JP", None), ("Helvetica", "zh-CN", "Microsoft YaHei"), ("Yu Gothic", "ja-JP", "Yu Gothic"),
    ("ＭＳ Ｐゴシック", "ja-JP", "ＭＳ Ｐゴシック"), ("Century Gothic", "ja-JP", None),
    ("Noto Serif JP", "ja-JP", "Noto Serif JP"),
])
def test_only_fonts_with_the_characters_are_used(family, language, font):
    assert east_asian_font(family, language) == font
