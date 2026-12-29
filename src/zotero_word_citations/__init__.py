"""Create active Zotero citation fields in Microsoft Word documents."""

__version__ = "0.4.1"

from .api import ConversionResult, DoiOutcome, cite_document

__all__ = ["ConversionResult", "DoiOutcome", "cite_document"]
