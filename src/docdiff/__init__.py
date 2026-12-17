"""ATG DocDiff - readable, semantic diffs for Excel, Word and PowerPoint files."""

__version__ = "1.1.0"

__all__ = ["__version__", "load", "diff_documents"]


def __getattr__(name):  # lazy re-exports keep `import docdiff` cheap
    if name == "load":
        from .loader import load

        return load
    if name == "diff_documents":
        from .diff import diff_documents

        return diff_documents
    raise AttributeError(name)
