"""Smart RTL & BiDi fixer for Word, PowerPoint, Excel, LibreOffice, and Subtitles."""

from .detector import collect_supported_files, detect_file_type
from .docx_fixer import DocxFixer
from .models import FileType, FixOptions, FixReport
from .odf_fixer import OdfFixer
from .pptx_fixer import PptxFixer
from .processor import build_output_path, fix_batch, fix_file
from .subtitle_fixer import SubtitleFixer
from .xlsx_fixer import XlsxFixer

__version__ = "2.2.0"

__all__ = [
    "__version__",
    "FileType",
    "FixOptions",
    "FixReport",
    "DocxFixer",
    "PptxFixer",
    "XlsxFixer",
    "OdfFixer",
    "SubtitleFixer",
    "detect_file_type",
    "collect_supported_files",
    "build_output_path",
    "fix_file",
    "fix_batch",
]
