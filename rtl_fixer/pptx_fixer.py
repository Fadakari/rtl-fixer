"""Pure lxml surgical RTL/BiDi fixer for Microsoft PowerPoint (.pptx) presentations."""

from __future__ import annotations

import time
import zipfile
from pathlib import Path

from lxml import etree

from .models import FileType, FixOptions, FixReport
from .ooxml_utils import (
    A_NS,
    iter_matching_zip_parts,
    parse_xml_bytes,
    qn,
    rewrite_zip_with_updates,
    serialize_xml,
)
from .text_fixer import (
    clean_text,
    count_script_chars,
    fix_punctuation_in_text,
    is_paragraph_rtl,
)

_A_P = qn(A_NS, "p")
_A_PPR = qn(A_NS, "pPr")
_A_R = qn(A_NS, "r")
_A_RPR = qn(A_NS, "rPr")
_A_T = qn(A_NS, "t")
_A_BR = qn(A_NS, "br")
_A_FLD = qn(A_NS, "fld")
_A_TBL = qn(A_NS, "tbl")
_A_TBLPR = qn(A_NS, "tblPr")
_A_LATIN = qn(A_NS, "latin")
_A_CS = qn(A_NS, "cs")

_STRETCHED_ALGN_VALUES = frozenset({"dist", "thaiDist", "justLow"})
_JUSTIFY_ALGN_VALUES = frozenset({"just"}) | _STRETCHED_ALGN_VALUES


class PptxFixer:
    """Lossless DrawingML RTL fixer for `.pptx` presentations."""

    def fix(self, input_path: Path, output_path: Path, options: FixOptions) -> FixReport:
        t0 = time.perf_counter()
        report = FixReport(
            input_path=input_path,
            output_path=output_path,
            file_type=FileType.PPTX,
            success=False,
            backend_used="ooxml-lxml",
        )

        try:
            with zipfile.ZipFile(input_path, "r") as zf:
                names = zf.namelist()
                if "ppt/presentation.xml" not in names:
                    raise ValueError("فایل انتخاب‌شده یک ارائه معتبر PowerPoint (.pptx) نیست.")

                updates: dict[str, bytes] = {}

                # 1. Process slides
                slide_parts = iter_matching_zip_parts(names, "ppt/slides/slide")
                for part in slide_parts:
                    report.slides_processed += 1
                    root = parse_xml_bytes(zf.read(part))
                    if self._process_drawingml_part(root, options, report, only_with_rtl=False):
                        updates[part] = serialize_xml(root)

                # 2. Process speaker notes
                if options.fix_notes_comments:
                    notes_parts = iter_matching_zip_parts(names, "ppt/notesSlides/notesSlide")
                    for part in notes_parts:
                        root = parse_xml_bytes(zf.read(part))
                        if self._process_drawingml_part(root, options, report, only_with_rtl=False):
                            updates[part] = serialize_xml(root)
                            report.notes_comments_fixed += 1

                # 3. Process SmartArt / diagrams if present
                diagram_parts = iter_matching_zip_parts(names, "ppt/diagrams/data")
                for part in diagram_parts:
                    root = parse_xml_bytes(zf.read(part))
                    if self._process_drawingml_part(root, options, report, only_with_rtl=True):
                        updates[part] = serialize_xml(root)

                # 4. Process Persian-containing paragraphs in layouts/masters without touching English templates
                layout_master_parts = iter_matching_zip_parts(
                    names, "ppt/slideLayouts/slideLayout"
                ) + iter_matching_zip_parts(names, "ppt/slideMasters/slideMaster")
                for part in layout_master_parts:
                    root = parse_xml_bytes(zf.read(part))
                    if self._process_drawingml_part(root, options, report, only_with_rtl=True):
                        updates[part] = serialize_xml(root)

            rewrite_zip_with_updates(input_path, output_path, updates)
            report.success = True
        except Exception as exc:
            report.error = str(exc)

        report.elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return report

    def _process_drawingml_part(
        self,
        root: etree._Element,
        options: FixOptions,
        report: FixReport,
        only_with_rtl: bool,
    ) -> bool:
        """Fix DrawingML tables, paragraphs, and runs inside a slide/notes/diagram part."""
        changed = False

        # Fix PowerPoint tables (<a:tblPr rtl="1">)
        if options.fix_table_direction:
            for tbl in root.iter(_A_TBL):
                tbl_text = "".join(t.text or "" for t in tbl.iter(_A_T))
                rtl_c, ltr_c = count_script_chars(tbl_text)
                if (only_with_rtl and rtl_c == 0) or (options.preserve_pure_ltr and rtl_c == 0 and ltr_c > 0):
                    continue
                tblPr = tbl.find(_A_TBLPR)
                if tblPr is None:
                    tblPr = etree.Element(_A_TBLPR)
                    tbl.insert(0, tblPr)
                if tblPr.get("rtl") != "1":
                    tblPr.set("rtl", "1")
                    report.tables_fixed += 1
                    changed = True

        for p in root.iter(_A_P):
            t_nodes = self._collect_paragraph_t_nodes(p)
            p_text = "".join(t.text or "" for t in t_nodes)
            rtl_c, ltr_c = count_script_chars(p_text)

            if only_with_rtl and rtl_c == 0:
                continue

            report.paragraphs_total += 1

            # Empty paragraphs in slides usually act as spacers; avoid inflating fixed counts
            if rtl_c == 0 and ltr_c == 0 and not p_text.strip():
                continue

            para_is_rtl = is_paragraph_rtl(p_text, preserve_pure_ltr=options.preserve_pure_ltr)
            if not para_is_rtl:
                if options.preserve_pure_ltr and ltr_c > 0:
                    report.ltr_paragraphs_preserved += 1
                continue

            if self._fix_drawingml_paragraph(p, t_nodes, options, report):
                changed = True

        return changed

    @staticmethod
    def _collect_paragraph_t_nodes(p: etree._Element) -> list[etree._Element]:
        """Collect `<a:t>` elements across `<a:r>` and `<a:fld>` children of `<a:p>`."""
        nodes: list[etree._Element] = []
        for child in p:
            if child.tag in (_A_R, _A_FLD):
                t = child.find(_A_T)
                if t is not None:
                    nodes.append(t)
        return nodes

    def _fix_drawingml_paragraph(
        self,
        p: etree._Element,
        t_nodes: list[etree._Element],
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        """Fix `<a:pPr>` attributes, text cleaning, cross-run brackets, and `<a:rPr>`."""
        changed = False
        pPr_changed = False

        pPr = p.find(_A_PPR)
        if pPr is None:
            pPr = etree.Element(_A_PPR)
            p.insert(0, pPr)

        was_rtl = pPr.get("rtl") == "1"
        if not was_rtl:
            pPr.set("rtl", "1")
            pPr_changed = True
            # Mirror margins when flipping from LTR -> RTL
            marL = pPr.get("marL")
            marR = pPr.get("marR")
            if marL != marR and (marL is not None or marR is not None):
                if marR is not None:
                    pPr.set("marL", marR)
                elif "marL" in pPr.attrib:
                    del pPr.attrib["marL"]
                if marL is not None:
                    pPr.set("marR", marL)
                elif "marR" in pPr.attrib:
                    del pPr.attrib["marR"]

        algn = pPr.get("algn")
        has_soft_br = p.find(_A_BR) is not None
        is_stretched = (algn in _STRETCHED_ALGN_VALUES) or (algn == "just" and has_soft_br)

        should_set_right = True
        if algn == "ctr" and options.preserve_center:
            should_set_right = False
        elif algn == "r":
            should_set_right = False
        elif is_stretched and options.fix_stretched_justify:
            should_set_right = True
        elif algn in _JUSTIFY_ALGN_VALUES and options.preserve_justify:
            should_set_right = False

        if should_set_right:
            if algn in _JUSTIFY_ALGN_VALUES:
                report.justify_fixed += 1
            pPr.set("algn", "r")
            pPr_changed = True

        if pPr_changed:
            report.paragraphs_fixed += 1
            changed = True

        # Clean individual text nodes
        for t_elem in t_nodes:
            orig = t_elem.text or ""
            if not orig:
                continue
            cleaned, stats = clean_text(
                orig,
                strip_bidi=options.strip_bidi_controls,
                norm_presentation=options.normalize_presentation_forms,
                norm_persian=options.normalize_persian_chars,
                fix_punct=False,
                is_rtl_context=True,
            )
            if cleaned != orig:
                t_elem.text = cleaned
                report.bidi_controls_removed += stats.bidi_controls_removed
                report.presentation_forms_normalized += stats.presentation_forms_normalized
                report.persian_chars_normalized += stats.persian_chars_normalized
                changed = True

        # Cross-run bracket & punctuation fixes
        if options.fix_punctuation and t_nodes:
            full_parts = [t.text or "" for t in t_nodes]
            full_text = "".join(full_parts)
            fixed_text, fixes = fix_punctuation_in_text(full_text, is_rtl_context=True)
            if fixes and fixed_text != full_text:
                if len(fixed_text) == len(full_text):
                    offset = 0
                    for t_elem, part in zip(t_nodes, full_parts):
                        length = len(part)
                        t_elem.text = fixed_text[offset : offset + length]
                        offset += length
                    report.punctuation_fixes += fixes
                    changed = True
                else:
                    for t_elem in t_nodes:
                        part = t_elem.text or ""
                        new_part, part_fixes = fix_punctuation_in_text(part, is_rtl_context=True)
                        if part_fixes and new_part != part:
                            t_elem.text = new_part
                            report.punctuation_fixes += part_fixes
                            changed = True

        # Update run properties (<a:rPr>)
        for child in p:
            if child.tag not in (_A_R, _A_FLD):
                continue
            t = child.find(_A_T)
            if t is None or not t.text:
                continue
            rtl_c, ltr_c = count_script_chars(t.text)
            is_rtl_run = rtl_c > 0 or ltr_c == 0
            rPr = child.find(_A_RPR)
            if rPr is None:
                if not is_rtl_run and not options.persian_font:
                    continue
                rPr = etree.Element(_A_RPR)
                child.insert(0, rPr)

            run_changed = False
            if is_rtl_run and options.sync_cs_formatting:
                if rPr.get("lang") != "fa-IR":
                    rPr.set("lang", "fa-IR")
                    run_changed = True
            elif not is_rtl_run and options.sync_cs_formatting:
                if rPr.get("lang") in {"fa-IR", "ar-SA"}:
                    rPr.set("lang", "en-US")
                    run_changed = True

            if is_rtl_run and options.persian_font:
                cs_elem = rPr.find(_A_CS)
                if cs_elem is None:
                    cs_elem = etree.Element(_A_CS)
                    rPr.append(cs_elem)
                if cs_elem.get("typeface") != options.persian_font:
                    cs_elem.set("typeface", options.persian_font)
                    run_changed = True

            if run_changed:
                report.runs_fixed += 1
                changed = True

        return changed
