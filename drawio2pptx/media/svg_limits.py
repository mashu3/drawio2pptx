"""
Finds SVG images that would take too long, too much memory or too much stack to draw.
"""
import math
import re
from typing import Callable, Dict, Iterator, List, Set

from lxml import etree as ET

_MAX_DEPTH = 300  # Of elements in others, counting what they refer to as inside of them
_MAX_TEXT_LENGTH = 20_000
# Each effect needs another picture of the same size
_MAX_PIXELS_AT_ONCE = 2 ** 28
_MAX_PIXELS = 2 ** 31

_REFERENCE = re.compile(r"url\(\s*[\"']?#([^)\"']+)")
_CSS_RULE = re.compile(r"([^{}]+)\{([^{}]*)\}")
_SELECTOR = re.compile(r"[.#]?[\w-]+")
_EFFECTS = ("opacity", "filter", "mask", "clip-path", "mix-blend-mode")
_CSS_EFFECT = re.compile(r"(?<![\w-])(?:%s)\s*:" % "|".join(_EFFECTS))


def _local_name(name: str) -> str:
    return name.rpartition("}")[2]


class SvgCosts:
    """What it takes to draw an SVG image."""

    def __init__(self, root: ET._Element):
        self._root = root
        self._elements = list(root.iter(ET.Element))
        self._by_id: Dict[str, ET._Element] = {}
        for element in self._elements:
            self._by_id.setdefault(element.get("id", ""), element)
        self._css: Dict[str, str] = {}
        for element in self._elements:
            if _local_name(element.tag) == "style":
                for selectors, rule in _CSS_RULE.findall(element.text or ""):
                    if _REFERENCE.search(rule) or _CSS_EFFECT.search(rule):
                        for selector in set(_SELECTOR.findall(selectors)):
                            self._css[selector] = self._css.get(selector, "") + ";" + rule

    def _find_css(self, element: ET._Element) -> str:
        """The CSS of an element, as far as it matters here."""
        if not self._css:
            return element.get("style", "")
        names = [_local_name(element.tag), "#" + element.get("id", "")]
        names += ["." + name for name in element.get("class", "").split()]
        return ";".join([element.get("style", ""), *(self._css.get(name, "") for name in names)])

    def _find_references(self, element: ET._Element) -> Iterator[ET._Element]:
        texts = [self._find_css(element)]
        for name, value in element.items():
            if _local_name(name) == "href" and value.strip().startswith("#"):
                target = self._by_id.get(value.strip()[1:])
                if target is not None:
                    yield target
            elif "url(" in value and name != "style":
                texts.append(value)
        for text in texts:
            for target_id in _REFERENCE.findall(text):
                target = self._by_id.get(target_id.strip())
                if target is not None:
                    yield target

    def _has_effect(self, element: ET._Element) -> bool:
        return any(element.get(name) for name in _EFFECTS) or bool(_CSS_EFFECT.search(self._find_css(element)))

    def _get_depth(self, weigh: Callable[[ET._Element], int]) -> int:
        """The largest total weight of an element with all that it is in."""
        depths: Dict[ET._Element, int] = {}
        path: Set[ET._Element] = set()
        stack: List[ET._Element] = [self._root]
        while stack:
            element = stack[-1]
            if element in depths:
                stack.pop()
                continue
            inner = [child for child in element if isinstance(child.tag, str)] + list(self._find_references(element))
            if element not in path:
                path.add(element)
                stack += [other for other in inner if other not in depths and other not in path]
                continue
            depths[element] = weigh(element) + max((depths.get(other, 0) for other in inner), default=0)
            path.discard(element)
            stack.pop()
        return depths[self._root]

    def is_too_complex(self) -> bool:
        """Whether it is made to be hard to draw, as nobody draws by hand or with a program."""
        texts = [element for element in self._elements if _local_name(element.tag) == "text"]
        letters = sum(len("".join(element.itertext())) for element in texts)
        return letters > _MAX_TEXT_LENGTH or self._get_depth(lambda _: 1) > _MAX_DEPTH

    def get_max_pixels(self) -> float:
        """How many pixels its picture can have."""
        count = 1
        for element in self._elements:
            name = _local_name(element.tag)
            count += name.startswith("fe") or self._has_effect(element)
            if name == "feConvolveMatrix":
                sizes = re.findall(r"\d{1,6}", element.get("order", "3"))[:2] or ["3"]
                count += math.prod(int(size) for size in (sizes * 2)[:2])
        at_once = 1 + self._get_depth(lambda element: int(self._has_effect(element)))
        return min(_MAX_PIXELS / count, _MAX_PIXELS_AT_ONCE / at_once)
