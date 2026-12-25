"""Converts a draw.io file to a PowerPoint file."""
import os
from pathlib import Path
from typing import List, Optional, Union

from .config import ConversionConfig, default_config
from .loader import DrawIOLoader
from .logger import ConversionLogger
from .writer import PPTXWriter

PathLike = Union[str, "os.PathLike[str]"]


class NoDiagramError(ValueError):
    """The file has no diagram to convert."""


def create_presentation(source: PathLike, config: ConversionConfig, logger: ConversionLogger):
    """Return a python-pptx presentation with one slide for each page of a draw.io file."""
    path = Path(source)
    if not path.is_file():
        raise FileNotFoundError(f"Input file not found: {path}")
    pages = DrawIOLoader(logger=logger, config=config).load(path)
    if not pages:
        raise NoDiagramError("No diagrams found in file")

    # PowerPoint has one slide size per file, so use one that fits every page
    sizes = [(page.width, page.height) for page in pages if page.width and page.height]
    writer = PPTXWriter(logger=logger, config=config)
    presentation, layout = writer.create_presentation(tuple(map(max, zip(*sizes))) if sizes else None)
    for page in pages:
        writer.add_slide(presentation, layout, page.elements)
    return presentation


def convert(source: PathLike, target: PathLike, config: Optional[ConversionConfig] = None) -> List[str]:
    """
    Convert a draw.io file to a PowerPoint file.

    Args:
        source: Path of the draw.io file
        target: Path of the PowerPoint file to write
        config: Settings such as the resolution of images

    Returns:
        A message for everything that could not be drawn as in draw.io

    Raises:
        FileNotFoundError: The draw.io file does not exist
        NoDiagramError: The draw.io file has no diagram (a ValueError)
    """
    config = config or default_config
    logger = ConversionLogger(config=config)
    create_presentation(source, config, logger).save(os.fspath(target))
    return [warning.message for warning in logger.get_warnings()]
