"""DocSeeker — file-to-Markdown converter with safety flags (stdlib only)."""

from .converters import (
    SUPPORTED_EXTENSIONS,
    UNSUPPORTED_EXTENSIONS,
    ConversionResult,
    UnsupportedFormatError,
    convert_bytes,
    convert_file,
)
from .core import BatchItem, BatchResult, batch_convert
from .safety import Finding, SafetyReport

__version__ = "1.0.0"

__all__ = [
    "__version__",
    "SUPPORTED_EXTENSIONS",
    "UNSUPPORTED_EXTENSIONS",
    "ConversionResult",
    "UnsupportedFormatError",
    "convert_bytes",
    "convert_file",
    "BatchItem",
    "BatchResult",
    "batch_convert",
    "Finding",
    "SafetyReport",
]
