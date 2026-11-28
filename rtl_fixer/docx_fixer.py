"""Pure lxml surgical RTL/BiDi fixer for Microsoft Word (.docx) OOXML documents."""

from __future__ import annotations

import copy
import time
import zipfile
from pathlib import Path

from lxml import etree

from .models import FileType, FixOptions, FixReport
from .ooxml_utils import (
    W_NS,
    W_PPR_ORDER,
    W_RPR_ORDER,
    W_SECTPR_ORDER,
    W_TBLPR_ORDER,
    get_or_insert_ordered,
    insert_ordered,
    iter_matching_zip_parts,
    ooxml_bool_value,
    parse_xml_bytes,
    qn,
    rewrite_zip_with_updates,
    serialize_xml,
    set_ooxml_bool_tag,
    set_xml_text_preserving_spaces,
)
from .text_fixer import (
    clean_text,
    count_script_chars,
    fix_punctuation_in_text,
    is_paragraph_rtl,
    split_run_by_direction,
)

# Tags inside <w:r> that indicate non-plain-text run content (must not split!)
_NON_SPLITTABLE_RUN_CHILDREN = {
    qn(W_NS, "drawing"),
    qn(W_NS, "pict"),
    qn(W_NS, "object"),
    qn(W_NS, "tab"),
    qn(W_NS, "br"),
    qn(W_NS, "cr"),
    qn(W_NS, "sym"),
    qn(W_NS, "fldChar"),
    qn(W_NS, "instrText"),
    qn(W_NS, "delText"),
    qn(W_NS, "footnoteReference"),
    qn(W_NS, "endnoteReference"),
    qn(W_NS, "commentReference"),
    qn(W_NS, "pgNum"),
}

_W_P = qn(W_NS, "p")
_W_PPR = qn(W_NS, "pPr")
_W_R = qn(W_NS, "r")
_W_RPR = qn(W_NS, "rPr")
_W_T = qn(W_NS, "t")
_W_TBL = qn(W_NS, "tbl")
_W_TBLPR = qn(W_NS, "tblPr")
_W_SECTPR = qn(W_NS, "sectPr")
_W_JC = qn(W_NS, "jc")
_W_IND = qn(W_NS, "ind")
_W_VAL = qn(W_NS, "val")
_W_BIDI = qn(W_NS, "bidi")
_W_RTL = qn(W_NS, "rtl")
_W_RFONTS = qn(W_NS, "rFonts")
_W_LANG = qn(W_NS, "lang")
_W_SZ = qn(W_NS, "sz")
_W_SZCS = qn(W_NS, "szCs")
_W_B = qn(W_NS, "b")
_W_BCS = qn(W_NS, "bCs")
_W_I = qn(W_NS, "i")
_W_ICS = qn(W_NS, "iCs")
_W_BR = qn(W_NS, "br")
_W_CR = qn(W_NS, "cr")
_W_TYPE = qn(W_NS, "type")

_STRETCHED_JC_VALUES = frozenset(
    {
        "distribute",
        "thaiDistribute",
        "highKashida",
        "mediumKashida",
        "lowKashida",
    }
)
_JUSTIFY_JC_VALUES = frozenset({"both"}) | _STRETCHED_JC_VALUES


class DocxFixer:
    """Lossless OOXML RTL fixer for `.docx` files."""

    def fix(self, input_path: Path, output_path: Path, options: FixOptions) -> FixReport:
        t0 = time.perf_counter()
        report = FixReport(
            input_path=input_path,
            output_path=output_path,
            file_type=FileType.DOCX,
            success=False,
            backend_used="ooxml-lxml",
        )

        try:
            with zipfile.ZipFile(input_path, "r") as zf:
                names = zf.namelist()
                if "word/document.xml" not in names:
                    raise ValueError("فایل انتخاب‌شده یک سند معتبر Word (.docx) نیست.")

                updates: dict[str, bytes] = {}

                # 1. Process main document body
                doc_root = parse_xml_bytes(zf.read("word/document.xml"))
                doc_is_rtl, body_changed = self._process_story_xml(
                    doc_root, options, report, is_main_body=True
                )
                if body_changed:
                    updates["word/document.xml"] = serialize_xml(doc_root)

                # 2. Process headers & footers
                if options.fix_headers_footers:
                    hf_parts = iter_matching_zip_parts(names, "word/header") + iter_matching_zip_parts(
                        names, "word/footer"
                    )
                    for part in hf_parts:
                        root = parse_xml_bytes(zf.read(part))
                        _, changed = self._process_story_xml(root, options, report, default_rtl=doc_is_rtl)
                        if changed:
                            updates[part] = serialize_xml(root)
                            report.headers_footers_fixed += 1

                # 3. Process footnotes, endnotes, comments
                if options.fix_notes_comments:
                    for part in ("word/footnotes.xml", "word/endnotes.xml", "word/comments.xml"):
                        if part in names:
                            root = parse_xml_bytes(zf.read(part))
                            _, changed = self._process_story_xml(root, options, report, default_rtl=doc_is_rtl)
                            if changed:
                                updates[part] = serialize_xml(root)
                                report.notes_comments_fixed += 1

                # 4. Fix numbering & styles when document has RTL content
                if options.fix_numbering_styles and doc_is_rtl:
                    if "word/numbering.xml" in names:
                        num_root = parse_xml_bytes(zf.read("word/numbering.xml"))
                        if self._fix_numbering_xml(num_root):
                            updates["word/numbering.xml"] = serialize_xml(num_root)

                    if "word/styles.xml" in names:
                        styles_root = parse_xml_bytes(zf.read("word/styles.xml"))
                        if self._fix_styles_xml(styles_root, options):
                            updates["word/styles.xml"] = serialize_xml(styles_root)

            rewrite_zip_with_updates(input_path, output_path, updates)
            report.success = True
        except Exception as exc:
            report.error = str(exc)

        report.elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return report

    def _process_story_xml(
        self,
        root: etree._Element,
        options: FixOptions,
        report: FixReport,
        is_main_body: bool = False,
        default_rtl: bool = True,
    ) -> tuple[bool, bool]:
        """Process paragraphs, tables, and sections inside one XML part."""
        changed = False
        rtl_para_count = 0
        ltr_para_count = 0

        # Fix tables first (w:tblPr -> w:bidiVisual)
        if options.fix_table_direction:
            for tbl in root.iter(_W_TBL):
                tbl_text = "".join(t.text or "" for t in tbl.iter(_W_T))
                if options.preserve_pure_ltr:
                    rtl_c, ltr_c = count_script_chars(tbl_text)
                    if rtl_c == 0 and ltr_c > 0:
                        continue
                tblPr, created = get_or_insert_ordered(tbl, W_NS, "tblPr", W_TBLPR_ORDER)
                if created:
                    changed = True
                if set_ooxml_bool_tag(tblPr, W_NS, "bidiVisual", W_TBLPR_ORDER, True):
                    report.tables_fixed += 1
                    changed = True

        # Collect paragraphs (including paragraphs inside tables & textboxes)
        paragraphs = list(root.iter(_W_P))
        for p in paragraphs:
            report.paragraphs_total += 1
            p_text = self._extract_paragraph_text(p)

            # Determine direction for this paragraph
            rtl_c, ltr_c = count_script_chars(p_text)
            if rtl_c == 0 and ltr_c == 0:
                para_is_rtl = default_rtl
            else:
                para_is_rtl = is_paragraph_rtl(p_text, preserve_pure_ltr=options.preserve_pure_ltr)

            if para_is_rtl:
                rtl_para_count += 1
            else:
                ltr_para_count += 1
                if options.preserve_pure_ltr and ltr_c > 0:
                    report.ltr_paragraphs_preserved += 1

            if self._fix_paragraph(p, para_is_rtl, options, report):
                changed = True

        doc_is_rtl = rtl_para_count >= ltr_para_count if is_main_body else default_rtl

        # Fix section direction (multi-column flow, footnote separator, RTL page flow)
        if options.fix_section_direction and doc_is_rtl:
            for sectPr in root.iter(_W_SECTPR):
                if set_ooxml_bool_tag(sectPr, W_NS, "bidi", W_SECTPR_ORDER, True):
                    report.sections_fixed += 1
                    changed = True

        return doc_is_rtl, changed

    @staticmethod
    def _has_soft_line_break(p: etree._Element) -> bool:
        """Return True if paragraph contains inline `<w:br>` (non-page/col) or `<w:cr>`."""
        for elem in p:
            if elem.tag == _W_R:
                for child in elem:
                    if child.tag == _W_CR:
                        return True
                    if child.tag == _W_BR and child.get(_W_TYPE) not in {"page", "column"}:
                        return True
        return False

    @staticmethod
    def _extract_paragraph_text(p: etree._Element) -> str:
        """Extract visible text across runs in a paragraph (without descending into nested textboxes)."""
        parts: list[str] = []
        for elem in p:
            if elem.tag == _W_R:
                for child in elem:
                    if child.tag == _W_T and child.text:
                        parts.append(child.text)
            elif elem.tag == qn(W_NS, "hyperlink"):
                for sub in elem:
                    if sub.tag == _W_R:
                        for child in sub:
                            if child.tag == _W_T and child.text:
                                parts.append(child.text)
        return "".join(parts)

    def _fix_paragraph(
        self,
        p: etree._Element,
        para_is_rtl: bool,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        """Fix `<w:pPr>`, text content, `<w:r>` splitting, and `<w:rPr>` for one paragraph."""
        para_changed = False
        pPr_changed = False

        pPr, created_pPr = get_or_insert_ordered(p, W_NS, "pPr", W_PPR_ORDER)

        if para_is_rtl:
            existing_bidi = ooxml_bool_value(pPr.find(_W_BIDI), _W_VAL)
            was_explicitly_ltr = existing_bidi is False or existing_bidi is None

            if set_ooxml_bool_tag(pPr, W_NS, "bidi", W_PPR_ORDER, True):
                pPr_changed = True

            # Mirror left/right indents ONLY when flipping an LTR paragraph to RTL
            if was_explicitly_ltr:
                ind = pPr.find(_W_IND)
                if ind is not None:
                    left_attr = qn(W_NS, "left")
                    right_attr = qn(W_NS, "right")
                    start_attr = qn(W_NS, "start")
                    end_attr = qn(W_NS, "end")
                    if left_attr in ind.attrib or right_attr in ind.attrib:
                        l_val = ind.attrib.get(left_attr)
                        r_val = ind.attrib.get(right_attr)
                        if l_val != r_val:
                            if r_val is not None:
                                ind.set(left_attr, r_val)
                            elif left_attr in ind.attrib:
                                del ind.attrib[left_attr]
                            if l_val is not None:
                                ind.set(right_attr, l_val)
                            elif right_attr in ind.attrib:
                                del ind.attrib[right_attr]
                            pPr_changed = True
                    elif start_attr in ind.attrib or end_attr in ind.attrib:
                        # start/end automatically follow bidi; no manual swap needed
                        pass

            # Fix paragraph horizontal alignment (<w:jc>)
            jc = pPr.find(_W_JC)
            jc_val = jc.get(_W_VAL) if jc is not None else None
            has_soft_line_break = self._has_soft_line_break(p)
            is_stretched = (jc_val in _STRETCHED_JC_VALUES) or (
                jc_val == "both" and has_soft_line_break
            )

            should_set_right = True
            if jc_val == "center" and options.preserve_center:
                should_set_right = False
            elif jc_val == "right":
                should_set_right = False
            elif is_stretched and options.fix_stretched_justify:
                should_set_right = True
            elif jc_val in _JUSTIFY_JC_VALUES and options.preserve_justify:
                should_set_right = False

            if should_set_right:
                jc_elem, _ = get_or_insert_ordered(pPr, W_NS, "jc", W_PPR_ORDER)
                if jc_elem.get(_W_VAL) != "right":
                    if jc_val in _JUSTIFY_JC_VALUES:
                        report.justify_fixed += 1
                    jc_elem.set(_W_VAL, "right")
                    pPr_changed = True

            # Sync paragraph default run properties (<w:pPr>/<w:rPr>) if present
            p_rPr = pPr.find(_W_RPR)
            if p_rPr is not None:
                if self._sync_rpr(p_rPr, is_rtl_run=True, options=options, report=report, count_sync=True):
                    pPr_changed = True
        else:
            # Pure LTR paragraph preserved as LTR
            if created_pPr and len(pPr) == 0:
                p.remove(pPr)

        if pPr_changed:
            report.paragraphs_fixed += 1
            para_changed = True
        elif created_pPr and len(pPr) == 0 and pPr.getparent() is p:
            p.remove(pPr)

        # Clean run text nodes (per-run normalization + strip BiDi marks)
        t_nodes = self._collect_direct_t_nodes(p)
        for t_elem in t_nodes:
            orig = t_elem.text or ""
            if not orig:
                continue
            cleaned, stats = clean_text(
                orig,
                strip_bidi=options.strip_bidi_controls,
                norm_presentation=options.normalize_presentation_forms,
                norm_persian=options.normalize_persian_chars,
                fix_punct=False,  # Done across full paragraph below for cross-run brackets!
                is_rtl_context=para_is_rtl,
            )
            if cleaned != orig:
                set_xml_text_preserving_spaces(t_elem, cleaned)
                report.bidi_controls_removed += stats.bidi_controls_removed
                report.presentation_forms_normalized += stats.presentation_forms_normalized
                report.persian_chars_normalized += stats.persian_chars_normalized
                para_changed = True

        # Cross-run punctuation & inverted bracket repair across the paragraph
        if options.fix_punctuation and para_is_rtl and t_nodes:
            if self._fix_paragraph_punctuation_across_runs(t_nodes, report):
                para_changed = True

        # Split mixed runs & fix <w:rtl> + Complex-Script properties on runs inside RTL paragraphs
        if para_is_rtl:
            if self._fix_runs_in_paragraph(p, options, report):
                para_changed = True

        return para_changed

    @staticmethod
    def _collect_direct_t_nodes(p: etree._Element) -> list[etree._Element]:
        """Collect `<w:t>` nodes belonging directly to `p` (or `<w:hyperlink>` inside `p`)."""
        nodes: list[etree._Element] = []
        for elem in p:
            if elem.tag == _W_R:
                for child in elem:
                    if child.tag == _W_T:
                        nodes.append(child)
            elif elem.tag == qn(W_NS, "hyperlink"):
                for sub in elem:
                    if sub.tag == _W_R:
                        for child in sub:
                            if child.tag == _W_T:
                                nodes.append(child)
        return nodes

    @staticmethod
    def _fix_paragraph_punctuation_across_runs(
        t_nodes: list[etree._Element],
        report: FixReport,
    ) -> bool:
        """Apply punctuation/bracket fixes across concatenated `<w:t>` elements cleanly.

        When an edit preserves per-character positions (e.g. swapping `)` and `(` or `.1` -> `1.`),
        updates only the affected `<w:t>` nodes while keeping all run styles intact!
        """
        full_parts = [t.text or "" for t in t_nodes]
        full_text = "".join(full_parts)
        if not full_text:
            return False

        fixed_text, fixes = fix_punctuation_in_text(full_text, is_rtl_context=True)
        if fixes == 0 or fixed_text == full_text:
            return False

        if len(fixed_text) == len(full_text):
            offset = 0
            for t_elem, part in zip(t_nodes, full_parts):
                length = len(part)
                new_part = fixed_text[offset : offset + length]
                if new_part != part:
                    set_xml_text_preserving_spaces(t_elem, new_part)
                offset += length
            report.punctuation_fixes += fixes
            return True

        # Fallback per-node if length unexpectedly differed
        changed = False
        for t_elem in t_nodes:
            part = t_elem.text or ""
            new_part, part_fixes = fix_punctuation_in_text(part, is_rtl_context=True)
            if part_fixes and new_part != part:
                set_xml_text_preserving_spaces(t_elem, new_part)
                report.punctuation_fixes += part_fixes
                changed = True
        return changed

    def _fix_runs_in_paragraph(
        self,
        p: etree._Element,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        """Split mixed LTR/RTL-punctuation runs and fix `<w:rtl>` & CS font/size tags."""
        changed = False
        containers = [p] + [c for c in p if c.tag == qn(W_NS, "hyperlink")]

        for container in containers:
            children = list(container)
            for elem in children:
                if elem.tag != _W_R:
                    continue

                if self._can_split_run(elem):
                    t_elem = elem.find(_W_T)
                    text = t_elem.text if t_elem is not None and t_elem.text else ""
                    segments = split_run_by_direction(text)
                    if len(segments) > 1:
                        idx = list(container).index(elem)
                        container.remove(elem)
                        for offset, (direction, seg_text) in enumerate(segments):
                            cloned = copy.deepcopy(elem)
                            cloned_t = cloned.find(_W_T)
                            if cloned_t is not None:
                                set_xml_text_preserving_spaces(cloned_t, seg_text)
                            self._apply_run_direction(cloned, direction == "rtl", options, report)
                            container.insert(idx + offset, cloned)
                        report.runs_split += 1
                        report.runs_fixed += len(segments)
                        changed = True
                        continue

                # Single / non-splittable run
                run_text = "".join(t.text or "" for t in elem.findall(_W_T))
                rtl_c, ltr_c = count_script_chars(run_text)
                is_rtl_run = True if rtl_c > 0 or ltr_c == 0 else False
                if self._apply_run_direction(elem, is_rtl_run, options, report):
                    report.runs_fixed += 1
                    changed = True

        return changed

    @staticmethod
    def _can_split_run(r_elem: etree._Element) -> bool:
        """Return True if `<w:r>` has only optional `<w:rPr>` and a single `<w:t>`."""
        t_count = 0
        for child in r_elem:
            if child.tag in _NON_SPLITTABLE_RUN_CHILDREN:
                return False
            if child.tag == _W_T:
                t_count += 1
            elif child.tag != _W_RPR:
                return False
        return t_count == 1

    def _apply_run_direction(
        self,
        r_elem: etree._Element,
        is_rtl_run: bool,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        """Apply `<w:rtl>` and sync CS formatting on a single `<w:r>` element."""
        rPr = r_elem.find(_W_RPR)
        if rPr is None:
            if not is_rtl_run and not options.sync_cs_formatting:
                return False
            rPr = etree.Element(_W_RPR)
            r_elem.insert(0, rPr)
            created_rPr = True
        else:
            created_rPr = False

        changed = False
        if set_ooxml_bool_tag(rPr, W_NS, "rtl", W_RPR_ORDER, is_rtl_run, explicit_val=True):
            changed = True

        if self._sync_rpr(rPr, is_rtl_run=is_rtl_run, options=options, report=report, count_sync=True):
            changed = True

        if created_rPr and len(rPr) == 0:
            r_elem.remove(rPr)
            return False

        return changed

    @staticmethod
    def _sync_rpr(
        rPr: etree._Element,
        is_rtl_run: bool,
        options: FixOptions,
        report: FixReport,
        count_sync: bool,
    ) -> bool:
        """Synchronize Complex Script size/bold/italic, language, and optional Persian font."""
        changed = False

        if is_rtl_run:
            # Set lang bidi="fa-IR" if missing or defaulting to non-Persian (e.g. ar-SA)
            if options.sync_cs_formatting:
                sz = rPr.find(_W_SZ)
                szCs = rPr.find(_W_SZCS)
                if sz is not None and szCs is None and _W_VAL in sz.attrib:
                    new_szCs = etree.Element(_W_SZCS)
                    new_szCs.set(_W_VAL, sz.get(_W_VAL))
                    insert_ordered(rPr, new_szCs, W_RPR_ORDER)
                    if count_sync:
                        report.cs_formatting_synced += 1
                    changed = True

                b = rPr.find(_W_B)
                bCs = rPr.find(_W_BCS)
                if b is not None and bCs is None:
                    new_bCs = etree.Element(_W_BCS)
                    if _W_VAL in b.attrib:
                        new_bCs.set(_W_VAL, b.get(_W_VAL))
                    insert_ordered(rPr, new_bCs, W_RPR_ORDER)
                    if count_sync:
                        report.cs_formatting_synced += 1
                    changed = True

                i_tag = rPr.find(_W_I)
                iCs = rPr.find(_W_ICS)
                if i_tag is not None and iCs is None:
                    new_iCs = etree.Element(_W_ICS)
                    if _W_VAL in i_tag.attrib:
                        new_iCs.set(_W_VAL, i_tag.get(_W_VAL))
                    insert_ordered(rPr, new_iCs, W_RPR_ORDER)
                    if count_sync:
                        report.cs_formatting_synced += 1
                    changed = True

                lang = rPr.find(_W_LANG)
                bidi_attr = qn(W_NS, "bidi")
                if lang is None:
                    new_lang = etree.Element(_W_LANG)
                    new_lang.set(bidi_attr, "fa-IR")
                    insert_ordered(rPr, new_lang, W_RPR_ORDER)
                    changed = True
                elif lang.get(bidi_attr) != "fa-IR":
                    lang.set(bidi_attr, "fa-IR")
                    changed = True

            if options.persian_font:
                rFonts, _ = get_or_insert_ordered(rPr, W_NS, "rFonts", W_RPR_ORDER)
                cs_attr = qn(W_NS, "cs")
                cstheme_attr = qn(W_NS, "cstheme")
                if rFonts.get(cs_attr) != options.persian_font:
                    rFonts.set(cs_attr, options.persian_font)
                    if cstheme_attr in rFonts.attrib:
                        del rFonts.attrib[cstheme_attr]
                    changed = True

        return changed

    @staticmethod
    def _fix_numbering_xml(root: etree._Element) -> bool:
        """Ensure list levels (`<w:lvl>`) have `<w:bidi/>` so bullets/numbers don't reverse."""
        changed = False
        for lvl in root.iter(qn(W_NS, "lvl")):
            pPr = lvl.find(_W_PPR)
            if pPr is None:
                pPr = etree.Element(_W_PPR)
                lvl.append(pPr)
            if set_ooxml_bool_tag(pPr, W_NS, "bidi", W_PPR_ORDER, True):
                changed = True
        return changed

    @staticmethod
    def _fix_styles_xml(root: etree._Element, options: FixOptions) -> bool:
        """Update Normal and Heading styles to default to RTL without breaking centered titles."""
        changed = False
        target_ids = {"Normal", "Heading1", "Heading2", "Heading3", "Heading4", "ListParagraph"}
        style_id_attr = qn(W_NS, "styleId")
        type_attr = qn(W_NS, "type")

        for style in root.findall(qn(W_NS, "style")):
            if style.get(type_attr) != "paragraph":
                continue
            sid = style.get(style_id_attr, "")
            if sid not in target_ids:
                continue
            pPr = style.find(_W_PPR)
            if pPr is None:
                pPr = etree.Element(_W_PPR)
                style.append(pPr)
            if set_ooxml_bool_tag(pPr, W_NS, "bidi", W_PPR_ORDER, True):
                changed = True
            jc = pPr.find(_W_JC)
            jc_val = jc.get(_W_VAL) if jc is not None else None
            convert_style_justify = (
                (jc_val in _STRETCHED_JC_VALUES and options.fix_stretched_justify)
                or (jc_val in _JUSTIFY_JC_VALUES and not options.preserve_justify)
            )
            if jc_val in {"left", "start", "end"} or convert_style_justify or (jc is None and sid == "Normal"):
                jc_elem, _ = get_or_insert_ordered(pPr, W_NS, "jc", W_PPR_ORDER)
                if jc_elem.get(_W_VAL) != "right":
                    jc_elem.set(_W_VAL, "right")
                    changed = True

            if options.persian_font:
                rPr = style.find(_W_RPR)
                if rPr is None:
                    rPr = etree.Element(_W_RPR)
                    style.append(rPr)
                rFonts, _ = get_or_insert_ordered(rPr, W_NS, "rFonts", W_RPR_ORDER)
                cs_attr = qn(W_NS, "cs")
                cstheme_attr = qn(W_NS, "cstheme")
                if rFonts.get(cs_attr) != options.persian_font:
                    rFonts.set(cs_attr, options.persian_font)
                    if cstheme_attr in rFonts.attrib:
                        del rFonts.attrib[cstheme_attr]
                    changed = True

        return changed
