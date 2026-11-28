"""Pure lxml surgical RTL/BiDi fixer for Microsoft Excel (.xlsx) workbooks."""

from __future__ import annotations

import copy
import time
import zipfile
from pathlib import Path

from lxml import etree

from .models import FileType, FixOptions, FixReport
from .ooxml_utils import (
    insert_ordered,
    iter_matching_zip_parts,
    parse_xml_bytes,
    qn,
    rewrite_zip_with_updates,
    serialize_xml,
    set_xml_text_preserving_spaces,
)
from .text_fixer import (
    clean_text,
    count_script_chars,
    fix_punctuation_in_text,
    is_paragraph_rtl,
)

S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

_WORKSHEET_ORDER = [
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios",
    "autoFilter", "sortState", "dataConsolidate", "customSheetViews",
    "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations",
    "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter",
    "rowBreaks", "colBreaks", "customProperties", "cellWatches",
    "ignoredErrors", "smartTags", "drawing", "drawingHF", "picture",
    "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
]

_STRETCHED_XL_H = frozenset({"distributed"})
_JUSTIFY_XL_H = frozenset({"justify"}) | _STRETCHED_XL_H


class XlsxFixer:
    """Lossless SpreadsheetML RTL fixer for `.xlsx` files."""

    def fix(self, input_path: Path, output_path: Path, options: FixOptions) -> FixReport:
        t0 = time.perf_counter()
        report = FixReport(
            input_path=input_path,
            output_path=output_path,
            file_type=FileType.XLSX,
            success=False,
            backend_used="ooxml-lxml",
        )

        try:
            with zipfile.ZipFile(input_path, "r") as zf:
                names = zf.namelist()
                if "xl/workbook.xml" not in names:
                    raise ValueError("فایل انتخاب‌شده یک فایل معتبر Excel (.xlsx) نیست.")

                updates: dict[str, bytes] = {}
                si_is_rtl: list[bool] = []
                si_is_pure_ltr: list[bool] = []

                # 1. Clean sharedStrings.xml and classify each shared string
                if "xl/sharedStrings.xml" in names:
                    ss_root = parse_xml_bytes(zf.read("xl/sharedStrings.xml"))
                    ss_changed, si_is_rtl, si_is_pure_ltr = self._process_shared_strings(
                        ss_root, options, report
                    )
                    if ss_changed:
                        updates["xl/sharedStrings.xml"] = serialize_xml(ss_root)

                # 2. Process worksheets: inline strings, RTL sheetViews, and cell style usage
                sheet_parts = iter_matching_zip_parts(names, "xl/worksheets/sheet")
                sheet_trees: dict[str, etree._Element] = {}
                rtl_cells: list[tuple[str, etree._Element, int]] = []
                used_by_rtl: set[int] = set()
                used_by_non_rtl: set[int] = set()

                for part in sheet_parts:
                    root = parse_xml_bytes(zf.read(part))
                    sheet_trees[part] = root
                    sheet_changed, s_rtl_cells, s_used_rtl, s_used_non_rtl = self._process_worksheet(
                        part, root, si_is_rtl, si_is_pure_ltr, options, report
                    )
                    rtl_cells.extend(s_rtl_cells)
                    used_by_rtl.update(s_used_rtl)
                    used_by_non_rtl.update(s_used_non_rtl)
                    if sheet_changed:
                        updates[part] = serialize_xml(root)

                # 3. Update cellXfs alignment & readingOrder="2" safely in xl/styles.xml
                if "xl/styles.xml" in names and rtl_cells:
                    styles_root = parse_xml_bytes(zf.read("xl/styles.xml"))
                    styles_changed, remapped = self._update_styles_xml(
                        styles_root, used_by_rtl, used_by_non_rtl, options, report
                    )
                    if remapped:
                        for part, cell, orig_s in rtl_cells:
                            if orig_s in remapped:
                                cell.set("s", str(remapped[orig_s]))
                                updates[part] = serialize_xml(sheet_trees[part])
                    if styles_changed:
                        updates["xl/styles.xml"] = serialize_xml(styles_root)

                # 4. Clean worksheet comments if present
                if options.fix_notes_comments:
                    for part in iter_matching_zip_parts(names, "xl/comments"):
                        c_root = parse_xml_bytes(zf.read(part))
                        if self._process_comments_xml(c_root, options, report):
                            updates[part] = serialize_xml(c_root)
                            report.notes_comments_fixed += 1

            rewrite_zip_with_updates(input_path, output_path, updates)
            report.success = True
        except Exception as exc:
            report.error = str(exc)

        report.elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return report

    def _process_shared_strings(
        self,
        root: etree._Element,
        options: FixOptions,
        report: FixReport,
    ) -> tuple[bool, list[bool], list[bool]]:
        changed = False
        si_is_rtl: list[bool] = []
        si_is_pure_ltr: list[bool] = []

        t_tag = qn(S_NS, "t")
        for si in root.findall(qn(S_NS, "si")):
            t_nodes = list(si.iter(t_tag))
            full_text = "".join(t.text or "" for t in t_nodes)
            rtl_c, ltr_c = count_script_chars(full_text)
            has_rtl = rtl_c > 0
            pure_ltr = ltr_c > 0 and rtl_c == 0
            si_is_rtl.append(has_rtl)
            si_is_pure_ltr.append(pure_ltr)

            if not t_nodes or not full_text:
                continue

            report.paragraphs_total += 1
            if pure_ltr and options.preserve_pure_ltr:
                report.ltr_paragraphs_preserved += 1
                continue

            if self._clean_t_nodes(t_nodes, is_rtl_context=has_rtl or not pure_ltr, options=options, report=report):
                changed = True
                report.paragraphs_fixed += 1

        return changed, si_is_rtl, si_is_pure_ltr

    def _process_worksheet(
        self,
        part_name: str,
        root: etree._Element,
        si_is_rtl: list[bool],
        si_is_pure_ltr: list[bool],
        options: FixOptions,
        report: FixReport,
    ) -> tuple[bool, list[tuple[str, etree._Element, int]], set[int], set[int]]:
        changed = False
        rtl_cells: list[tuple[str, etree._Element, int]] = []
        used_rtl: set[int] = set()
        used_non_rtl: set[int] = set()

        rtl_cell_count = 0
        pure_ltr_cell_count = 0

        c_tag = qn(S_NS, "c")
        v_tag = qn(S_NS, "v")
        is_tag = qn(S_NS, "is")
        t_tag = qn(S_NS, "t")

        for cell in root.iter(c_tag):
            ctype = cell.get("t", "n")
            style_raw = cell.get("s", "0")
            try:
                style_idx = int(style_raw)
            except ValueError:
                style_idx = 0

            is_cell_rtl = False
            is_cell_pure_ltr = False

            if ctype == "s":
                v = cell.find(v_tag)
                if v is not None and v.text and v.text.isdigit():
                    idx = int(v.text)
                    if 0 <= idx < len(si_is_rtl):
                        is_cell_rtl = si_is_rtl[idx]
                        is_cell_pure_ltr = si_is_pure_ltr[idx]
            elif ctype == "inlineStr":
                is_el = cell.find(is_tag)
                if is_el is not None:
                    t_nodes = list(is_el.iter(t_tag))
                    txt = "".join(t.text or "" for t in t_nodes)
                    rtl_c, ltr_c = count_script_chars(txt)
                    is_cell_rtl = rtl_c > 0
                    is_cell_pure_ltr = ltr_c > 0 and rtl_c == 0
                    if txt:
                        report.paragraphs_total += 1
                        if is_cell_pure_ltr and options.preserve_pure_ltr:
                            report.ltr_paragraphs_preserved += 1
                        elif self._clean_t_nodes(
                            t_nodes, is_rtl_context=is_cell_rtl or not is_cell_pure_ltr, options=options, report=report
                        ):
                            changed = True
                            report.paragraphs_fixed += 1
            elif ctype == "str":
                # Formula string result: never alter formula/cached string text, only style if RTL
                v = cell.find(v_tag)
                if v is not None and v.text:
                    rtl_c, ltr_c = count_script_chars(v.text)
                    is_cell_rtl = rtl_c > 0
                    is_cell_pure_ltr = ltr_c > 0 and rtl_c == 0

            if is_cell_rtl:
                rtl_cell_count += 1
                used_rtl.add(style_idx)
                rtl_cells.append((part_name, cell, style_idx))
            else:
                if is_cell_pure_ltr:
                    pure_ltr_cell_count += 1
                used_non_rtl.add(style_idx)

        # Flip sheetView rightToLeft="1" when sheet has RTL text (or when force-all-RTL)
        should_rtl_sheet = options.fix_table_direction and (
            rtl_cell_count > 0 or not options.preserve_pure_ltr
        )
        if should_rtl_sheet:
            sheetViews = root.find(qn(S_NS, "sheetViews"))
            if sheetViews is None:
                sheetViews = etree.Element(qn(S_NS, "sheetViews"))
                insert_ordered(root, sheetViews, _WORKSHEET_ORDER)
                changed = True
            sheetView = sheetViews.find(qn(S_NS, "sheetView"))
            if sheetView is None:
                sheetView = etree.SubElement(sheetViews, qn(S_NS, "sheetView"))
                sheetView.set("workbookViewId", "0")
                changed = True
            if sheetView.get("rightToLeft") != "1":
                sheetView.set("rightToLeft", "1")
                report.sheets_fixed += 1
                changed = True

        return changed, rtl_cells, used_rtl, used_non_rtl

    def _update_styles_xml(
        self,
        root: etree._Element,
        used_rtl: set[int],
        used_non_rtl: set[int],
        options: FixOptions,
        report: FixReport,
    ) -> tuple[bool, dict[int, int]]:
        cellXfs = root.find(qn(S_NS, "cellXfs"))
        if cellXfs is None:
            return False, {}

        xfs = cellXfs.findall(qn(S_NS, "xf"))
        changed = False
        remapped: dict[int, int] = {}

        for idx in sorted(used_rtl):
            if not (0 <= idx < len(xfs)):
                continue
            orig_xf = xfs[idx]
            if self._xf_already_rtl_ok(orig_xf, options):
                continue

            # If style 0 (default) or shared with numeric/English cells, clone into a dedicated RTL xf
            if idx == 0 or idx in used_non_rtl:
                new_xf = copy.deepcopy(orig_xf)
                if self._apply_rtl_to_xf(new_xf, options, report):
                    new_idx = len(xfs)
                    cellXfs.append(new_xf)
                    xfs.append(new_xf)
                    remapped[idx] = new_idx
                    changed = True
            else:
                if self._apply_rtl_to_xf(orig_xf, options, report):
                    changed = True

        if changed:
            cellXfs.set("count", str(len(xfs)))

        return changed, remapped

    @staticmethod
    def _xf_already_rtl_ok(xf: etree._Element, options: FixOptions) -> bool:
        algn = xf.find(qn(S_NS, "alignment"))
        if algn is None:
            return False
        if algn.get("readingOrder") != "2":
            return False
        h = algn.get("horizontal")
        if h == "center" or h == "centerContinuous":
            return options.preserve_center
        if h in _STRETCHED_XL_H and options.fix_stretched_justify:
            return False
        if h in _JUSTIFY_XL_H and not options.preserve_justify:
            return False
        if h in {"left", None, "general"}:
            return False
        return True

    @staticmethod
    def _apply_rtl_to_xf(xf: etree._Element, options: FixOptions, report: FixReport) -> bool:
        changed = False
        algn = xf.find(qn(S_NS, "alignment"))
        if algn is None:
            algn = etree.Element(qn(S_NS, "alignment"))
            # <alignment> precedes <protection> inside <xf>
            xf.insert(0, algn)
            changed = True

        if algn.get("readingOrder") != "2":
            algn.set("readingOrder", "2")
            changed = True

        h = algn.get("horizontal")
        should_set_right = True
        if h in {"center", "centerContinuous"} and options.preserve_center:
            should_set_right = False
        elif h == "right":
            should_set_right = False
        elif h in _STRETCHED_XL_H and options.fix_stretched_justify:
            should_set_right = True
        elif h in _JUSTIFY_XL_H and options.preserve_justify:
            should_set_right = False

        if should_set_right and h != "right":
            if h in _JUSTIFY_XL_H:
                report.justify_fixed += 1
            algn.set("horizontal", "right")
            changed = True

        if changed:
            xf.set("applyAlignment", "1")
            report.cs_formatting_synced += 1

        return changed

    def _process_comments_xml(
        self,
        root: etree._Element,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        changed = False
        t_tag = qn(S_NS, "t")
        for text_el in root.iter(qn(S_NS, "text")):
            t_nodes = list(text_el.iter(t_tag))
            full = "".join(t.text or "" for t in t_nodes)
            if not full:
                continue
            rtl = is_paragraph_rtl(full, preserve_pure_ltr=options.preserve_pure_ltr)
            if rtl and self._clean_t_nodes(t_nodes, is_rtl_context=True, options=options, report=report):
                changed = True
        return changed

    @staticmethod
    def _clean_t_nodes(
        t_nodes: list[etree._Element],
        is_rtl_context: bool,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        changed = False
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
                is_rtl_context=is_rtl_context,
            )
            if cleaned != orig:
                set_xml_text_preserving_spaces(t_elem, cleaned)
                report.bidi_controls_removed += stats.bidi_controls_removed
                report.presentation_forms_normalized += stats.presentation_forms_normalized
                report.persian_chars_normalized += stats.persian_chars_normalized
                changed = True

        if options.fix_punctuation and is_rtl_context:
            parts = [t.text or "" for t in t_nodes]
            full = "".join(parts)
            fixed, fixes = fix_punctuation_in_text(full, is_rtl_context=True)
            if fixes and fixed != full:
                if len(fixed) == len(full):
                    offset = 0
                    for t_elem, part in zip(t_nodes, parts):
                        length = len(part)
                        new_part = fixed[offset : offset + length]
                        if new_part != part:
                            set_xml_text_preserving_spaces(t_elem, new_part)
                        offset += length
                    report.punctuation_fixes += fixes
                    changed = True
                else:
                    for t_elem in t_nodes:
                        part = t_elem.text or ""
                        new_part, p_fixes = fix_punctuation_in_text(part, is_rtl_context=True)
                        if p_fixes and new_part != part:
                            set_xml_text_preserving_spaces(t_elem, new_part)
                            report.punctuation_fixes += p_fixes
                            changed = True

        return changed
