"""Format registry: extension + content sniff, then the matching reader.

Files are system-generated reports, so the sniff trusts content over the
extension: an .xls that is really a .xlsx still reads, and a text file that
claims to be a workbook is reported instead of half-parsed.
"""

from __future__ import annotations

ZIP_MAGIC = b"PK\x03\x04"
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xb1\x1a"
PDF_MAGIC = b"%PDF"
TEXT_EXTS = {"csv", "tsv", "txt"}
KNOWN = {"xlsx", "xlsm", "xls", "csv", "tsv", "txt", "pdf", "pptx"}


def sniff(name: str, payload: bytes) -> str:
    """What format is this really? Reads the first bytes, not just the name."""
    ext = name.lower().rsplit(".", 1)[-1] if "." in name else ""
    if payload.startswith(ZIP_MAGIC):
        # xlsx and pptx are both zip; the extension tells them apart.
        return "pptx" if ext == "pptx" else "xlsx"
    if payload.startswith(OLE_MAGIC):
        return "xls"
    if payload.startswith(PDF_MAGIC):
        return "pdf"
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            payload[:4096].decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        return "binary"
    if ext in TEXT_EXTS or ext == "":
        return "text"
    if ext in ("xlsx", "xlsm", "xls", "pptx", "pdf"):
        # Claims to be a workbook/PDF but is text: the user should know.
        return "corrupt"
    return "binary"


def unknown(name: str, kind: str):
    from ..model import FileRead

    read = FileRead(name=name, fmt=kind, ok=False)
    if kind == "corrupt":
        read.warnings.append(
            f"{name}: does not look like a {name.rsplit('.', 1)[-1]} file "
            "(the contents do not match the extension) - nothing was read."
        )
    else:
        read.warnings.append(f"{name}: unsupported file type, ignored.")
    return read


def read_any(name: str, payload: bytes):
    """Read one uploaded file in whatever format it really is."""
    kind = sniff(name, payload)
    if kind == "xlsx":
        from . import sheets

        return sheets.read_zip(name, payload)
    if kind == "xls":
        from . import sheets

        return sheets.read_ole(name, payload)
    if kind == "pdf":
        from . import pdf_file

        return pdf_file.read_pdf(name, payload)
    if kind == "pptx":
        from . import deck_file

        return deck_file.read_pptx(name, payload)
    if kind == "text":
        from . import delimited

        return delimited.read_delimited(name, payload)
    return unknown(name, kind)
