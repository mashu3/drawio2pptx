"""Converts a draw.io file to a PowerPoint file."""
import os
from pathlib import Path
from typing import List, Optional, Union

from .config import ConversionConfig, default_config
from .io.drawio_loader import DrawIOLoader
from .io.pptx_writer import PPTXWriter
from .logger import ConversionLogger

PathLike = Union[str, "os.PathLike[str]"]


class NoDiagramError(ValueError):
    """The file has no diagram to convert."""


def create_presentation(source: PathLike, config: ConversionConfig, logger: ConversionLogger):
    """Return a python-pptx presentation with one slide for each page of a draw.io file."""
    path = Path(source)
    if not path.is_file():
        raise FileNotFoundError(f"Input file not found: {path}")
    loader = DrawIOLoader(logger=logger, config=config)
    diagrams = loader.load_file(path)
    if not diagrams:
        raise NoDiagramError("No diagrams found in file")
    pages = [loader.extract_elements(diagram) for diagram in diagrams]

    # PowerPoint has one slide size per file, so use one that fits every page
    slide_sizes = [size for size in map(loader.extract_slide_size, diagrams, pages) if size[0] and size[1]]
    slide_size = tuple(map(max, zip(*slide_sizes))) if slide_sizes else (None, None)

    writer = PPTXWriter(logger=logger, config=config)
    presentation, blank_layout = writer.create_presentation(slide_size)
    for elements in pages:
        writer.add_slide(presentation, blank_layout, elements)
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
