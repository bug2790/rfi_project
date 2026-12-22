"""RFI-Flight ASCII Processor: match Airtrack RFI rows against ASCII sensor pings."""

from .processor import ProcessResult, process_files
from .readers import SUPPORTED_SUFFIXES

__all__ = ["ProcessResult", "process_files", "SUPPORTED_SUFFIXES"]
