def extract_vba(filepath: str) -> str:
    """Return the VBA modules of an Office file as Markdown code blocks."""
    from oletools.olevba import VBA_Parser, filter_vba  # slow to import

    try:
        parser = VBA_Parser(filepath)
    except Exception:
        return "_(VBA macros could not be read)_"
    modules = {}
    try:
        for _, stream_path, name, code in parser.extract_all_macros() or ():
            code = filter_vba(code).strip()
            if code:
                modules.setdefault((name, stream_path), code)
    except Exception:
        pass  # keep the modules read so far
    finally:
        parser.close()
    return "\n\n".join(
        f"### `{name}` ({stream_path})\n\n```vba\n{code}\n```"
        for (name, stream_path), code in modules.items()
    )
