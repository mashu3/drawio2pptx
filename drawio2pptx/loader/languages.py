"""
Finds the language of East Asian text, without which PowerPoint shows it in a font that does not fit.
"""
import re
from typing import Iterable, Iterator, List, Optional

from ..model.intermediate import Element, GroupElement, Label, Page, ShapeElement, TableElement, TextElement, TextRun

# Kana, and common characters that only Japanese writes in this way
_JAPANESE = re.compile(
    "[\u3041-\u30fa\u31f0-\u31ff\uff66-\uff9f"
    "図対応処発変検験総続読売権様帰気広駅択圧価単営実関転経済録鉄両囲拡継縦収証剰戻込働枠辺毎]"
)
_HANGUL = re.compile("[\u1100-\u11ff\u3131-\u318e\uac00-\ud7a3]")
_EAST_ASIAN = re.compile("[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7a3\uf900-\ufaff\uff01-\uffef\U00020000-\U0003ffff]")


def _get_labels(elements: Iterable[Element]) -> Iterator[Optional[Label]]:
    for element in elements:
        if isinstance(element, GroupElement):
            yield from _get_labels(element.elements)
        elif isinstance(element, ShapeElement):
            yield from (element.label, *element.texts)
        elif isinstance(element, TableElement):
            yield from (cell.label for cell in element.cells)
        elif isinstance(element, TextElement):
            yield element.label


def _find_language(text: str) -> Optional[str]:
    return "ja-JP" if _JAPANESE.search(text) else "ko-KR" if _HANGUL.search(text) else None


def set_languages(pages: List[Page]) -> None:
    """Set the language of all East Asian text. Other Chinese characters are in the language of the other text."""
    runs: List[TextRun] = [
        run for page in pages for label in _get_labels(page.elements) if label
        for paragraph in label.paragraphs for run in paragraph.runs if _EAST_ASIAN.search(run.text)
    ]
    main = _find_language("".join(run.text for run in runs)) or "zh-CN"
    for run in runs:
        run.language = _find_language(run.text) or main
