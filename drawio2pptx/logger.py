"""
Logging and QA module

Collects warnings about what could not be drawn as in draw.io, and writes the log
"""
import logging
import re
from typing import List, Dict, Any, Optional
from dataclasses import dataclass, field
from .config import ConversionConfig, default_config

_CONTROL_CHARACTERS = re.compile(r"[\x00-\x1f\x7f-\x9f]+")


def _make_printable(text: str) -> str:
    """Replace control characters, with which a diagram could change what a terminal shows."""
    return _CONTROL_CHARACTERS.sub(" ", text)


@dataclass
class ConversionWarning:
    """Warning during conversion"""
    element_id: Optional[str]
    warning_type: str  # 'unsupported_shape', 'image_failed' or 'other'
    message: str
    details: Dict[str, Any] = field(default_factory=dict)


class ConversionLogger:
    """Logger for conversion process"""
    
    def __init__(self, warn_unsupported: bool = None, config: Optional[ConversionConfig] = None):
        """
        Args:
            warn_unsupported: Whether to warn about unsupported effects (deprecated: use config instead)
            config: ConversionConfig instance (uses default_config if None)
        """
        self.config = config or default_config
        
        # Use config.warn_unsupported_effects if warn_unsupported is not explicitly provided
        if warn_unsupported is None:
            self.warn_unsupported = self.config.warn_unsupported_effects
        else:
            self.warn_unsupported = warn_unsupported
        
        self.warnings: List[ConversionWarning] = []
        self.logger = logging.getLogger('drawio2pptx')
        
        # Logger configuration (default)
        if not self.logger.handlers:
            handler = logging.StreamHandler()
            formatter = logging.Formatter(
                '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
            )
            handler.setFormatter(formatter)
            self.logger.addHandler(handler)
            self.logger.setLevel(logging.INFO)
    
    def warn_unsupported_shape(self, element_id: Optional[str], shape_type: str, message: str):
        """Record warning for a shape that cannot be drawn as in draw.io"""
        if not self.warn_unsupported:
            return

        message = _make_printable(message)
        self.warnings.append(ConversionWarning(
            element_id=element_id,
            warning_type='unsupported_shape',
            message=message,
            details={'shape_type': shape_type}
        ))
        self.logger.warning(_make_printable(f"[{element_id}] {message}"))

    def warn_image_failed(self, element_id: Optional[str], source: str):
        """Record warning for an image that could not be loaded or converted"""
        message = f"Image could not be loaded and was left out: {_make_printable(source)}"
        self.warnings.append(ConversionWarning(
            element_id=element_id,
            warning_type='image_failed',
            message=message,
            details={'source': source}
        ))
        self.logger.warning(_make_printable(f"[{element_id}] {message}"))

    def warning(self, message: str, element_id: Optional[str] = None):
        """Record any other warning"""
        message = _make_printable(message)
        self.warnings.append(ConversionWarning(element_id=element_id, warning_type='other', message=message))
        self.logger.warning(_make_printable(f"[{element_id}] {message}") if element_id else message)

    def info(self, message: str):
        """Info log"""
        self.logger.info(message)
    
    def debug(self, message: str):
        """Debug log"""
        self.logger.debug(message)
    
    def error(self, message: str):
        """Error log"""
        self.logger.error(message)
    
    def get_warnings(self) -> List[ConversionWarning]:
        """Get warning list"""
        return self.warnings
    
# Global logger instance
_default_logger = ConversionLogger()


def get_logger() -> ConversionLogger:
    """Get default logger"""
    return _default_logger
