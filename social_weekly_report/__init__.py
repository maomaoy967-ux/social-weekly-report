"""Cross-platform social content weekly report generator."""

__version__ = "0.1.0"

from .core import (
    DataError,
    GroupingError,
    PLATFORMS,
    PLATFORM_ORDER,
    load_input,
    load_groups,
    build_groups,
    compute_platform_stats,
    compare_periods,
)
from .report import build_excel

__all__ = [
    "__version__",
    "DataError",
    "GroupingError",
    "PLATFORMS",
    "PLATFORM_ORDER",
    "load_input",
    "load_groups",
    "build_groups",
    "compute_platform_stats",
    "compare_periods",
    "build_excel",
]
