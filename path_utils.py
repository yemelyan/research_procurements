from pathlib import Path, PureWindowsPath

def resolve_doc_path(inventory_path: str, docs_base: Path, tender_id=None):
    """
    Convert a Windows inventory path like:
      G:\\My Drive\\...\\downloads\\156048\\ID156048_file.docx
    to a local path: docs_base / 156048 / ID156048_file.docx

    If the path does not contain 'downloads', falls back to:
      docs_base / filename   (if tender_id is None)
      docs_base / tender_id / filename   (if tender_id is given — for numbered subfolders)
    """
    if not inventory_path or not isinstance(inventory_path, str):
        return None
    try:
        parts = PureWindowsPath(inventory_path).parts
        lower_parts = [p.lower() for p in parts]
        idx = next(i for i, p in enumerate(lower_parts) if 'downloads' in p)
        relative = Path(*parts[idx + 1:])
        return docs_base / relative
    except (StopIteration, Exception):
        # Fallback: filename only; if tender_id given, use docs_base/tender_id/filename
        filename = PureWindowsPath(inventory_path).name
        if tender_id is not None:
            return docs_base / str(tender_id) / filename
        return docs_base / filename
