"""Core data models, options, and reporting structures for RTL Fixer."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Optional


class FileType(str, Enum):
    """Supported and detected document formats."""

    DOCX = "docx"
    PPTX = "pptx"
    XLSX = "xlsx"
    ODT = "odt"
    ODP = "odp"
    ODS = "ods"
    SRT = "srt"
    VTT = "vtt"
    LEGACY_DOC = "doc"
    LEGACY_PPT = "ppt"
    LEGACY_XLS = "xls"
    UNKNOWN = "unknown"


@dataclass
class FixOptions:
    """Configurable options controlling how RTL and text fixes are applied."""

    preserve_center: bool = True
    preserve_justify: bool = True
    fix_stretched_justify: bool = True
    preserve_pure_ltr: bool = True
    fix_table_direction: bool = True
    fix_section_direction: bool = True
    fix_punctuation: bool = True
    strip_bidi_controls: bool = True
    normalize_presentation_forms: bool = True
    normalize_persian_chars: bool = True
    sync_cs_formatting: bool = True
    fix_headers_footers: bool = True
    fix_notes_comments: bool = True
    fix_numbering_styles: bool = True
    wrap_subtitle_rtl: bool = True
    persian_font: Optional[str] = None
    output_suffix: str = "_RTL"
    overwrite: bool = False


@dataclass
class FixReport:
    """Detailed report of changes made while processing a single document."""

    input_path: Path
    output_path: Optional[Path]
    file_type: FileType
    success: bool
    paragraphs_total: int = 0
    paragraphs_fixed: int = 0
    justify_fixed: int = 0
    ltr_paragraphs_preserved: int = 0
    runs_fixed: int = 0
    runs_split: int = 0
    tables_fixed: int = 0
    sheets_fixed: int = 0
    cues_fixed: int = 0
    sections_fixed: int = 0
    headers_footers_fixed: int = 0
    notes_comments_fixed: int = 0
    bidi_controls_removed: int = 0
    presentation_forms_normalized: int = 0
    persian_chars_normalized: int = 0
    punctuation_fixes: int = 0
    cs_formatting_synced: int = 0
    slides_processed: int = 0
    backend_used: str = "ooxml-lxml"
    elapsed_ms: float = 0.0
    warnings: list[str] = field(default_factory=list)
    error: Optional[str] = None

    @property
    def total_changes(self) -> int:
        """Total number of discrete fixes applied to the document."""
        return (
            self.paragraphs_fixed
            + self.runs_fixed
            + self.tables_fixed
            + self.sheets_fixed
            + self.cues_fixed
            + self.sections_fixed
            + self.bidi_controls_removed
            + self.presentation_forms_normalized
            + self.persian_chars_normalized
            + self.punctuation_fixes
            + self.cs_formatting_synced
        )

    def summary_persian(self) -> str:
        """Return a concise Persian summary string for UI/CLI logs."""
        if not self.success:
            return f"خطا ({self.file_type.value.upper()}): {self.error or 'نامشخص'}"

        parts = [f"نوع: {self.file_type.value.upper()}"]
        if self.slides_processed:
            parts.append(f"اسلاید: {self.slides_processed}")
        if self.sheets_fixed:
            parts.append(f"شیت راست‌چین‌شده: {self.sheets_fixed}")
        if self.cues_fixed:
            parts.append(f"خط زیرنویس اصلاح‌شده: {self.cues_fixed}/{self.paragraphs_total}")
        elif self.paragraphs_total:
            parts.append(f"پاراگراف/سلول اصلاح‌شده: {self.paragraphs_fixed}/{self.paragraphs_total}")
        if self.justify_fixed:
            parts.append(f"اصلاح Justify/فاصله‌دار: {self.justify_fixed}")
        if self.ltr_paragraphs_preserved:
            parts.append(f"بخش انگلیسی حفظ‌شده: {self.ltr_paragraphs_preserved}")
        if self.tables_fixed:
            parts.append(f"جدول: {self.tables_fixed}")
        if self.runs_fixed:
            parts.append(f"بخش متن (Run): {self.runs_fixed}")
        if self.punctuation_fixes:
            parts.append(f"علائم/پرانتز: {self.punctuation_fixes}")
        if self.bidi_controls_removed:
            parts.append(f"کاراکتر مخفی حذف‌شده: {self.bidi_controls_removed}")
        if self.presentation_forms_normalized or self.persian_chars_normalized:
            norm_count = self.presentation_forms_normalized + self.persian_chars_normalized
            parts.append(f"نرمال‌سازی حروف: {norm_count}")
        if self.cs_formatting_synced:
            parts.append(f"همگام‌سازی استایل فارسی: {self.cs_formatting_synced}")
        parts.append(f"زمان: {self.elapsed_ms:.0f}ms")
        return " | ".join(parts)
