"""Unified document processing orchestrator for Office, OpenDocument, and Subtitles."""

from __future__ import annotations

from pathlib import Path
from typing import Callable, Iterable

from .detector import collect_supported_files, detect_file_type
from .docx_fixer import DocxFixer
from .models import FileType, FixOptions, FixReport
from .odf_fixer import OdfFixer
from .pptx_fixer import PptxFixer
from .subtitle_fixer import SubtitleFixer
from .xlsx_fixer import XlsxFixer

ProgressCallback = Callable[[int, int, Path], None]

_SUPPORTED_OVERWRITE_TYPES = {
    FileType.DOCX,
    FileType.PPTX,
    FileType.XLSX,
    FileType.ODT,
    FileType.ODP,
    FileType.ODS,
    FileType.SRT,
    FileType.VTT,
}


def build_output_path(
    input_path: Path,
    file_type: FileType,
    options: FixOptions,
    output_dir: Path | None = None,
) -> Path:
    """Compute a non-destructive output path based on detected document type."""
    target_dir = output_dir if output_dir is not None else input_path.parent
    target_ext = input_path.suffix or f".{file_type.value}"

    if options.overwrite and file_type in _SUPPORTED_OVERWRITE_TYPES and output_dir is None:
        return input_path

    stem = input_path.stem
    suffix = options.output_suffix or "_RTL"
    return target_dir / f"{stem}{suffix}{target_ext}"


def fix_file(
    input_path: str | Path,
    output_path: str | Path | None = None,
    options: FixOptions | None = None,
    output_dir: str | Path | None = None,
) -> FixReport:
    """Detect file type (DOCX/PPTX/XLSX/ODT/ODP/ODS/SRT/VTT) and apply RTL fixes."""
    src = Path(input_path)
    opts = options or FixOptions()
    out_dir = Path(output_dir) if output_dir is not None else None

    if not src.is_file():
        return FixReport(
            input_path=src,
            output_path=None,
            file_type=FileType.UNKNOWN,
            success=False,
            error=f"فایل پیدا نشد: {src}",
        )

    ftype = detect_file_type(src)
    dst = Path(output_path) if output_path is not None else build_output_path(src, ftype, opts, out_dir)

    if ftype == FileType.DOCX:
        return DocxFixer().fix(src, dst, opts)

    if ftype == FileType.PPTX:
        return PptxFixer().fix(src, dst, opts)

    if ftype == FileType.XLSX:
        return XlsxFixer().fix(src, dst, opts)

    if ftype in {FileType.ODT, FileType.ODP, FileType.ODS}:
        return OdfFixer().fix(src, dst, ftype, opts)

    if ftype in {FileType.SRT, FileType.VTT}:
        return SubtitleFixer().fix(src, dst, ftype, opts)

    if ftype in {FileType.LEGACY_DOC, FileType.LEGACY_PPT, FileType.LEGACY_XLS}:
        modern_map = {
            FileType.LEGACY_DOC: ".docx",
            FileType.LEGACY_PPT: ".pptx",
            FileType.LEGACY_XLS: ".xlsx",
        }
        return FixReport(
            input_path=src,
            output_path=None,
            file_type=ftype,
            success=False,
            error=f"فرمت قدیمی ({src.suffix}) پشتیبانی نمی‌شود؛ لطفاً فایل را با فرمت {modern_map[ftype]} ذخیره کنید.",
        )

    return FixReport(
        input_path=src,
        output_path=None,
        file_type=FileType.UNKNOWN,
        success=False,
        error=(
            f"فرمت فایل پشتیبانی نمی‌شود ({src.suffix or 'بدون پسوند'}). "
            "فرمت‌های پشتیبانی‌شده: DOCX, PPTX, XLSX, ODT, ODP, ODS, SRT, VTT"
        ),
    )


def fix_batch(
    inputs: Iterable[str | Path],
    options: FixOptions | None = None,
    output_dir: str | Path | None = None,
    recursive: bool = True,
    on_progress: ProgressCallback | None = None,
) -> list[FixReport]:
    """Process multiple files or folders and return a list of `FixReport` results."""
    files = collect_supported_files(list(inputs), recursive=recursive)
    opts = options or FixOptions()
    total = len(files)
    reports: list[FixReport] = []

    for idx, fpath in enumerate(files, start=1):
        if on_progress is not None:
            on_progress(idx, total, fpath)
        reports.append(fix_file(fpath, options=opts, output_dir=output_dir))

    return reports
