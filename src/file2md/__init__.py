__version__ = "0.2.0"


def convert(filepath: str) -> str:
    """Convert a file to Markdown and return it as a string."""
    from .converter import convert as _convert

    return _convert(filepath)
