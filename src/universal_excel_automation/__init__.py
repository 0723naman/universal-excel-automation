"""Universal Excel Automation: zero-config analytical reports for any Excel file."""
from .core import detect_column_types, generate_report

__version__ = "0.1.0"
__all__ = ["detect_column_types", "generate_report", "__version__"]
