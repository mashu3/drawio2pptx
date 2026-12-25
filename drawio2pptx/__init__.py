"""Converts draw.io files to PowerPoint presentations"""
from .config import ConversionConfig
from .converter import NoDiagramError, convert

__version__ = '0.0.11'
__all__ = ["ConversionConfig", "NoDiagramError", "convert"]
