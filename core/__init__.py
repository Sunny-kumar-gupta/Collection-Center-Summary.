"""Core package: framework-agnostic Excel summary logic."""
from .summary_generator import (
    generate_summary,
    summarize_dataframe,
    read_and_clean,
    WALKIN_LABEL,
)

__all__ = ["generate_summary", "summarize_dataframe", "read_and_clean", "WALKIN_LABEL"]
