"""
Stores the intermediate model as JSON, and reads it again.

Values that are equal to the default are left out, so that the files stay short.
"""
import json
from dataclasses import MISSING, fields, is_dataclass
from functools import lru_cache
from typing import Any, Dict, List, Union, get_args, get_origin, get_type_hints

from .intermediate import ConnectorElement, GroupElement, Page, ShapeElement, TableElement, TextElement

_ELEMENT_TYPES = {
    "shape": ShapeElement, "connector": ConnectorElement, "text": TextElement, "group": GroupElement,
    "table": TableElement,
}
_TYPE_NAMES = {cls: name for name, cls in _ELEMENT_TYPES.items()}
_get_type_hints = lru_cache(maxsize=None)(get_type_hints)


def _encode(value: Any) -> Any:
    if is_dataclass(value):
        result: Dict[str, Any] = {"type": _TYPE_NAMES[type(value)]} if type(value) in _TYPE_NAMES else {}
        for item in fields(value):
            content = getattr(value, item.name)
            default = item.default_factory() if item.default_factory is not MISSING else item.default
            if content != default:
                result[item.name] = _encode(content)
        return result
    if isinstance(value, (list, tuple)):
        return [_encode(item) for item in value]
    return value


def _decode(hint: Any, value: Any) -> Any:
    if value is None:
        return None
    if is_dataclass(hint):
        hints = _get_type_hints(hint)
        return hint(**{name: _decode(hints[name], content) for name, content in value.items()})
    origin, arguments = get_origin(hint), get_args(hint)
    if origin is Union:
        if isinstance(value, dict) and "type" in value and ShapeElement in arguments:
            return _decode(_ELEMENT_TYPES[value["type"]], {k: v for k, v in value.items() if k != "type"})
        return _decode(arguments[0], value)  # Optional[...]
    if origin is list:
        return [_decode(arguments[0], item) for item in value]
    if hint is tuple or origin is tuple:
        return tuple(value)
    return value


def pages_to_json(pages: List[Page]) -> str:
    """Return the pages as JSON text."""
    return json.dumps({"pages": _encode(pages)}, ensure_ascii=False, indent=2) + "\n"


def pages_from_json(text: str) -> List[Page]:
    """Read pages written by pages_to_json."""
    return _decode(List[Page], json.loads(text)["pages"])
