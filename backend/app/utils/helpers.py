"""
General-purpose utility functions used across the application.
"""

import os
import re
import uuid
from pathlib import Path


def generate_unique_filename(original_name: str) -> str:
    """Return a collision-free filename by prepending a short UUID.

    Example
    -------
    >>> generate_unique_filename("report.pdf")
    'a1b2c3d4_report.pdf'
    """
    stem = Path(original_name).stem
    suffix = Path(original_name).suffix
    short_id = uuid.uuid4().hex[:8]
    safe_stem = sanitize_filename(stem)
    return f"{short_id}_{safe_stem}{suffix}"


def get_file_type(filename: str) -> str:
    """Classify a filename into 'pdf', 'image', 'word', 'presentation', 'tabular', or 'unknown'."""
    ext = Path(filename).suffix.lower()
    if ext == ".pdf":
        return "pdf"
    if ext in {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".webp"}:
        return "image"
    if ext in {".docx", ".doc"}:
        return "word"
    if ext == ".pptx":
        return "presentation"
    if ext in {".xlsx", ".xls", ".xlsm", ".csv"}:
        return "tabular"
    if ext in {".txt", ".md", ".log", ".tsv"}:
        return "text"
    return "document"


def format_file_size(size_bytes: int) -> str:
    """Human-readable file size string.

    Examples
    --------
    >>> format_file_size(0)
    '0 B'
    >>> format_file_size(1536)
    '1.50 KB'
    >>> format_file_size(104857600)
    '100.00 MB'
    """
    if size_bytes == 0:
        return "0 B"
    units = ("B", "KB", "MB", "GB", "TB")
    i = 0
    size = float(size_bytes)
    while size >= 1024.0 and i < len(units) - 1:
        size /= 1024.0
        i += 1
    return f"{size:.2f} {units[i]}"


def sanitize_filename(name: str) -> str:
    """Strip or replace characters unsafe for filesystem paths.

    - Removes anything that is not alphanumeric, hyphen, underscore, or dot.
    - Collapses consecutive underscores.
    - Strips leading/trailing underscores and dots.
    """
    # Replace spaces with underscores
    name = name.replace(" ", "_")
    # Keep only safe characters
    name = re.sub(r"[^\w\-.]", "_", name)
    # Collapse multiple underscores
    name = re.sub(r"_+", "_", name)
    # Strip leading/trailing underscores and dots
    name = name.strip("_.")
    return name or "unnamed"


def ensure_directory(path: str | Path) -> Path:
    """Create a directory (and parents) if it doesn't already exist.

    Returns the resolved ``Path`` object.
    """
    p = Path(path).resolve()
    p.mkdir(parents=True, exist_ok=True)
    return p
