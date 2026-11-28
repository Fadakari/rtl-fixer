"""Zero-dependency RTL & encoding fixer for SRT and WebVTT (.vtt) subtitle files."""

from __future__ import annotations

import os
import re
import tempfile
import time
from pathlib import Path

from .models import FileType, FixOptions, FixReport
from .text_fixer import (
    clean_text,
    count_script_chars,
)

# Match SRT/VTT HTML tags (<i>, </font>, <c.cls>, <00:01:02.000>) or ASS override tags ({\an8})
_TAG_SPLIT_RE = re.compile(r"(<[^>]+>|\{\\[^}]+\})")
_LEADING_ASS_RE = re.compile(r"^((?:\{\\[^}]+\})+)")
_VTT_ALIGN_RE = re.compile(r"\balign:(left|start|end|right|center|middle)\b")

_RLE = "\u202b"
_PDF = "\u202c"


def _decode_subtitle_bytes(raw: bytes) -> str:
    """Decode subtitle bytes cleanly supporting UTF-8, UTF-16, and Windows-1256 (Persian/Arabic)."""
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")) or (b"\x00" in raw[:64]):
        for enc in ("utf-16", "utf-16-le", "utf-16-be"):
            try:
                return raw.decode(enc)
            except UnicodeDecodeError:
                continue

    for enc in ("utf-8-sig", "utf-8"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue

    return raw.decode("cp1256", errors="replace")


class SubtitleFixer:
    """Lossless BiDi, punctuation, and UTF-8 fixer for `.srt` and `.vtt` subtitles."""

    def fix(
        self,
        input_path: Path,
        output_path: Path,
        file_type: FileType,
        options: FixOptions,
    ) -> FixReport:
        t0 = time.perf_counter()
        report = FixReport(
            input_path=input_path,
            output_path=output_path,
            file_type=file_type,
            success=False,
            backend_used="python-stdlib",
        )

        try:
            raw_bytes = input_path.read_bytes()
            text = _decode_subtitle_bytes(raw_bytes)
            newline = "\r\n" if "\r\n" in text else "\n"
            lines = text.splitlines()

            if file_type == FileType.VTT:
                fixed_lines = self._process_vtt_lines(lines, options, report)
            else:
                fixed_lines = self._process_srt_lines(lines, options, report)

            out_text = newline.join(fixed_lines)
            if text.endswith(("\n", "\r")):
                out_text += newline

            self._write_utf8_atomic(output_path, out_text.encode("utf-8"))
            report.success = True
        except Exception as exc:
            report.error = str(exc)

        report.elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return report

    def _process_srt_lines(
        self,
        lines: list[str],
        options: FixOptions,
        report: FixReport,
    ) -> list[str]:
        out: list[str] = []
        in_cue_text = False

        for line in lines:
            stripped = line.strip()
            if not stripped:
                in_cue_text = False
                out.append(line)
                continue

            if "-->" in line:
                in_cue_text = True
                out.append(line)
                continue

            if not in_cue_text and stripped.isdigit():
                out.append(line)
                continue

            in_cue_text = True
            out.append(self._fix_cue_line(line, options, report))

        return out

    def _process_vtt_lines(
        self,
        lines: list[str],
        options: FixOptions,
        report: FixReport,
    ) -> list[str]:
        out: list[str] = []
        in_header_or_special = True
        in_cue_text = False
        pending_cue_idx_or_settings = False

        for i, line in enumerate(lines):
            stripped = line.strip()
            if i == 0 and stripped.startswith("WEBVTT"):
                out.append(line)
                in_header_or_special = True
                continue

            if not stripped:
                in_header_or_special = False
                in_cue_text = False
                pending_cue_idx_or_settings = False
                out.append(line)
                continue

            if in_header_or_special:
                out.append(line)
                continue

            if not in_cue_text and (stripped.startswith("NOTE") or stripped.startswith("STYLE") or stripped.startswith("REGION")):
                in_header_or_special = True
                out.append(line)
                continue

            if "-->" in line:
                in_cue_text = True
                pending_cue_idx_or_settings = False
                # Adjust VTT align setting if cue block contains RTL text
                if self._next_cue_has_rtl(lines, i + 1):
                    line = self._fix_vtt_timing_line(line, options)
                out.append(line)
                continue

            if not in_cue_text and not pending_cue_idx_or_settings:
                # Could be an optional cue identifier before timestamp line
                if i + 1 < len(lines) and "-->" in lines[i + 1]:
                    pending_cue_idx_or_settings = True
                    out.append(line)
                    continue

            in_cue_text = True
            out.append(self._fix_cue_line(line, options, report))

        return out

    @staticmethod
    def _next_cue_has_rtl(lines: list[str], start_idx: int) -> bool:
        for j in range(start_idx, len(lines)):
            if not lines[j].strip():
                break
            rtl_c, _ = count_script_chars(lines[j])
            if rtl_c > 0:
                return True
        return False

    @staticmethod
    def _fix_vtt_timing_line(line: str, options: FixOptions) -> str:
        def _repl(m: re.Match[str]) -> str:
            val = m.group(1)
            if val in {"center", "middle"} and options.preserve_center:
                return m.group(0)
            if val in {"left", "start"}:
                return "align:right"
            return m.group(0)

        return _VTT_ALIGN_RE.sub(_repl, line)

    def _fix_cue_line(
        self,
        line: str,
        options: FixOptions,
        report: FixReport,
    ) -> str:
        report.paragraphs_total += 1
        visible_only = _TAG_SPLIT_RE.sub("", line)
        rtl_c, ltr_c = count_script_chars(visible_only)

        if rtl_c == 0 and ltr_c > 0 and options.preserve_pure_ltr:
            report.ltr_paragraphs_preserved += 1
            return line

        if rtl_c == 0:
            return line

        parts = _TAG_SPLIT_RE.split(line)
        cleaned_parts: list[str] = []
        removed_bidi = 0
        norm_pf = 0
        norm_fa = 0
        punct = 0

        for idx, part in enumerate(parts):
            if idx % 2 == 1:
                # HTML/ASS tag — keep verbatim
                cleaned_parts.append(part)
            else:
                cleaned, stats = clean_text(
                    part,
                    strip_bidi=options.strip_bidi_controls,
                    norm_presentation=options.normalize_presentation_forms,
                    norm_persian=options.normalize_persian_chars,
                    fix_punct=options.fix_punctuation,
                    is_rtl_context=True,
                )
                removed_bidi += stats.bidi_controls_removed
                norm_pf += stats.presentation_forms_normalized
                norm_fa += stats.persian_chars_normalized
                punct += stats.punctuation_fixes
                cleaned_parts.append(cleaned)

        result = "".join(cleaned_parts)

        # Wrap with RLE..PDF (after any leading {\an8} ASS tag) so LTR players render '.', '-', '؟', '(' cleanly
        if options.wrap_subtitle_rtl:
            m_ass = _LEADING_ASS_RE.match(result)
            prefix = m_ass.group(1) if m_ass else ""
            body = result[len(prefix) :]
            if body.strip():
                result = f"{prefix}{_RLE}{body}{_PDF}"

        if result != line:
            report.cues_fixed += 1
            report.paragraphs_fixed += 1
            # Only attribute stripped controls if line wasn't just already wrapped RLE..PDF
            if not (line == result):
                # Subtract the 2 chars if original already had matching RLE..PDF wrapper
                if options.wrap_subtitle_rtl and line.startswith(_RLE) and line.endswith(_PDF):
                    removed_bidi = max(0, removed_bidi - 2)
            report.bidi_controls_removed += removed_bidi
            report.presentation_forms_normalized += norm_pf
            report.persian_chars_normalized += norm_fa
            report.punctuation_fixes += punct

        return result

    @staticmethod
    def _write_utf8_atomic(dst_path: Path, payload: bytes) -> None:
        dst_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(
            prefix=".rtlsub_", suffix=dst_path.suffix, dir=str(dst_path.parent)
        )
        os.close(fd)
        tmp_path = Path(tmp_name)
        try:
            tmp_path.write_bytes(payload)
            os.replace(str(tmp_path), str(dst_path))
        finally:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
