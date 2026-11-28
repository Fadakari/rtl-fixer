"""Magic-byte and container-aware document format detection."""

from __future__ import annotations

import zipfile
from pathlib import Path

from .models import FileType

OLE2_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
ZIP_MAGIC = b"PK\x03\x04"
ZIP_EMPTY_MAGIC = b"PK\x05\x06"

SUPPORTED_EXTENSIONS = {".docx", ".pptx", ".xlsx", ".odt", ".odp", ".ods", ".srt", ".vtt"}
LEGACY_EXTENSIONS = {".doc", ".ppt", ".xls"}

_ODF_MIMETYPE_MAP = {
    "application/vnd.oasis.opendocument.text": FileType.ODT,
    "application/vnd.oasis.opendocument.presentation": FileType.ODP,
    "application/vnd.oasis.opendocument.spreadsheet": FileType.ODS,
}


def detect_file_type(path: str | Path) -> FileType:
    """Detect file type from magic bytes, container XML structure, or subtitle syntax."""
    file_path = Path(path)
    if not file_path.is_file():
        return FileType.UNKNOWN

    try:
        with file_path.open("rb") as fh:
            header = fh.read(256)
    except OSError:
        return FileType.UNKNOWN

    ext = file_path.suffix.lower()

    if header.startswith(ZIP_MAGIC) or header.startswith(ZIP_EMPTY_MAGIC):
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                names = set(zf.namelist())
                if "word/document.xml" in names:
                    return FileType.DOCX
                if "ppt/presentation.xml" in names:
                    return FileType.PPTX
                if "xl/workbook.xml" in names:
                    return FileType.XLSX
                if "mimetype" in names:
                    mime = zf.read("mimetype").decode("utf-8", errors="ignore").strip()
                    if mime in _ODF_MIMETYPE_MAP:
                        return _ODF_MIMETYPE_MAP[mime]
                if "[Content_Types].xml" in names:
                    ct = zf.read("[Content_Types].xml").decode("utf-8", errors="ignore")
                    if "wordprocessingml" in ct:
                        return FileType.DOCX
                    if "presentationml" in ct:
                        return FileType.PPTX
                    if "spreadsheetml" in ct:
                        return FileType.XLSX
        except (zipfile.BadZipFile, OSError):
            pass

    if header.startswith(OLE2_MAGIC):
        if ext == ".ppt":
            return FileType.LEGACY_PPT
        if ext == ".xls":
            return FileType.LEGACY_XLS
        return FileType.LEGACY_DOC

    # Text-based subtitle formats
    if ext == ".vtt":
        return FileType.VTT
    if ext == ".srt":
        return FileType.SRT

    stripped_head = header.lstrip(b"\xef\xbb\xbf\xff\xfe\xfe\xff \t\r\n")
    if stripped_head.startswith(b"WEBVTT"):
        return FileType.VTT
    if b"-->" in header and not header.startswith(b"%PDF-"):
        return FileType.SRT

    fallback_map = {
        ".docx": FileType.DOCX,
        ".pptx": FileType.PPTX,
        ".xlsx": FileType.XLSX,
        ".odt": FileType.ODT,
        ".odp": FileType.ODP,
        ".ods": FileType.ODS,
        ".doc": FileType.LEGACY_DOC,
        ".ppt": FileType.LEGACY_PPT,
        ".xls": FileType.LEGACY_XLS,
    }
    return fallback_map.get(ext, FileType.UNKNOWN)


def collect_supported_files(
    paths: list[str | Path],
    recursive: bool = True,
) -> list[Path]:
    """Expand files and directories into a deduplicated ordered list of supported files."""
    seen: set[Path] = set()
    collected: list[Path] = []

    for raw in paths:
        p = Path(raw)
        if p.is_file():
            resolved = p.resolve()
            if resolved not in seen:
                seen.add(resolved)
                collected.append(p)
        elif p.is_dir():
            iterator = p.rglob("*") if recursive else p.glob("*")
            for item in sorted(iterator):
                if not item.is_file():
                    continue
                if item.name.startswith(("~$", ".~lock.")):
                    continue
                if "_RTL." in item.name or "_Fix." in item.name or "_fixed." in item.name:
                    continue
                if item.suffix.lower() in SUPPORTED_EXTENSIONS:
                    resolved = item.resolve()
                    if resolved not in seen:
                        seen.add(resolved)
                        collected.append(item)

    return collected
