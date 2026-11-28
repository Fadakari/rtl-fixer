"""Pure lxml surgical RTL/BiDi fixer for OpenDocument (.odt, .odp, .ods) files."""

from __future__ import annotations

import copy
import time
import zipfile
from pathlib import Path

from lxml import etree

from .models import FileType, FixOptions, FixReport
from .ooxml_utils import parse_xml_bytes, qn, rewrite_zip_with_updates, serialize_xml
from .text_fixer import (
    clean_text,
    count_script_chars,
    fix_punctuation_in_text,
    is_paragraph_rtl,
)

OFFICE_NS = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
STYLE_NS = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
FO_NS = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
TEXT_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
TABLE_NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"

_TEXT_P = qn(TEXT_NS, "p")
_TEXT_H = qn(TEXT_NS, "h")
_TEXT_STYLE_NAME = qn(TEXT_NS, "style-name")
_TABLE_TABLE = qn(TABLE_NS, "table")
_TABLE_STYLE_NAME = qn(TABLE_NS, "style-name")
_TABLE_CELL = qn(TABLE_NS, "table-cell")
_STYLE_STYLE = qn(STYLE_NS, "style")
_STYLE_NAME = qn(STYLE_NS, "name")
_STYLE_FAMILY = qn(STYLE_NS, "family")
_STYLE_PARENT = qn(STYLE_NS, "parent-style-name")
_STYLE_PPR = qn(STYLE_NS, "paragraph-properties")
_STYLE_TPR = qn(STYLE_NS, "text-properties")
_STYLE_TBLPR = qn(STYLE_NS, "table-properties")
_STYLE_WRITING_MODE = qn(STYLE_NS, "writing-mode")
_FO_TEXT_ALIGN = qn(FO_NS, "text-align")
_FO_MARGIN_LEFT = qn(FO_NS, "margin-left")
_FO_MARGIN_RIGHT = qn(FO_NS, "margin-right")
_OFFICE_AUTO_STYLES = qn(OFFICE_NS, "automatic-styles")
_OFFICE_STYLES = qn(OFFICE_NS, "styles")


class OdfFixer:
    """Lossless OpenDocument RTL fixer for `.odt`, `.odp`, and `.ods` files."""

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
            backend_used="odf-lxml",
        )

        try:
            with zipfile.ZipFile(input_path, "r") as zf:
                names = zf.namelist()
                if "content.xml" not in names:
                    raise ValueError(f"فایل انتخاب‌شده یک سند معتبر OpenDocument ({file_type.value}) نیست.")

                updates: dict[str, bytes] = {}
                content_root = parse_xml_bytes(zf.read("content.xml"))
                styles_root = parse_xml_bytes(zf.read("styles.xml")) if "styles.xml" in names else None

                content_changed = False
                styles_changed = False

                # 1. Process tables (ODT/ODP tables and ODS spreadsheets)
                if options.fix_table_direction:
                    if self._fix_odf_tables(content_root, styles_root, file_type, options, report):
                        content_changed = True

                # 2. Process all <text:p> and <text:h> paragraphs in content.xml
                c_changed = self._process_paragraphs_in_tree(
                    content_root,
                    auto_styles_parent=self._ensure_auto_styles(content_root),
                    external_styles=styles_root,
                    options=options,
                    report=report,
                )
                if c_changed:
                    content_changed = True

                # 3. Process headers/footers/master-styles in styles.xml (if Persian paragraphs exist there)
                if styles_root is not None and options.fix_headers_footers:
                    s_changed = self._process_paragraphs_in_tree(
                        styles_root,
                        auto_styles_parent=self._ensure_auto_styles(styles_root),
                        external_styles=None,
                        options=options,
                        report=report,
                        only_with_rtl=True,
                    )
                    if s_changed:
                        styles_changed = True

                if content_changed:
                    updates["content.xml"] = serialize_xml(content_root)
                if styles_changed and styles_root is not None:
                    updates["styles.xml"] = serialize_xml(styles_root)

            rewrite_zip_with_updates(input_path, output_path, updates)
            report.success = True
        except Exception as exc:
            report.error = str(exc)

        report.elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return report

    @staticmethod
    def _ensure_auto_styles(root: etree._Element) -> etree._Element:
        auto = root.find(_OFFICE_AUTO_STYLES)
        if auto is None:
            auto = etree.Element(_OFFICE_AUTO_STYLES)
            # Insert before <office:body> or <office:master-styles>
            body = root.find(qn(OFFICE_NS, "body"))
            if body is not None:
                root.insert(list(root).index(body), auto)
            else:
                root.append(auto)
        return auto

    @staticmethod
    def _collect_style_map(
        root: etree._Element | None,
        family: str,
    ) -> dict[str, etree._Element]:
        mapping: dict[str, etree._Element] = {}
        if root is None:
            return mapping
        for container_tag in (_OFFICE_AUTO_STYLES, _OFFICE_STYLES):
            container = root.find(container_tag)
            if container is None:
                continue
            for st in container.findall(_STYLE_STYLE):
                if st.get(_STYLE_FAMILY) == family and _STYLE_NAME in st.attrib:
                    mapping[st.get(_STYLE_NAME)] = st
        return mapping

    def _fix_odf_tables(
        self,
        content_root: etree._Element,
        styles_root: etree._Element | None,
        file_type: FileType,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        changed = False
        auto_styles = self._ensure_auto_styles(content_root)
        table_styles = self._collect_style_map(styles_root, "table")
        table_styles.update(self._collect_style_map(content_root, "table"))

        existing_names = set(table_styles.keys())
        counter = 1

        for tbl in content_root.iter(_TABLE_TABLE):
            tbl_text = "".join(tbl.itertext())
            rtl_c, ltr_c = count_script_chars(tbl_text)
            if options.preserve_pure_ltr and rtl_c == 0 and ltr_c > 0:
                continue

            sname = tbl.get(_TABLE_STYLE_NAME)
            target_style = table_styles.get(sname) if sname else None

            # Update existing automatic table style in content.xml or create new automatic style
            if target_style is not None and target_style.getparent() is auto_styles:
                tbl_pr = target_style.find(_STYLE_TBLPR)
                if tbl_pr is None:
                    tbl_pr = etree.SubElement(target_style, _STYLE_TBLPR)
                if tbl_pr.get(_STYLE_WRITING_MODE) != "rl-tb":
                    tbl_pr.set(_STYLE_WRITING_MODE, "rl-tb")
                    if file_type == FileType.ODS:
                        report.sheets_fixed += 1
                    else:
                        report.tables_fixed += 1
                    changed = True
            else:
                new_name = f"RTL_TBL_{counter}"
                while new_name in existing_names:
                    counter += 1
                    new_name = f"RTL_TBL_{counter}"
                existing_names.add(new_name)
                new_style = etree.SubElement(auto_styles, _STYLE_STYLE)
                new_style.set(_STYLE_NAME, new_name)
                new_style.set(_STYLE_FAMILY, "table")
                if sname:
                    new_style.set(_STYLE_PARENT, sname)
                tbl_pr = etree.SubElement(new_style, _STYLE_TBLPR)
                tbl_pr.set(_STYLE_WRITING_MODE, "rl-tb")
                tbl.set(_TABLE_STYLE_NAME, new_name)
                table_styles[new_name] = new_style
                if file_type == FileType.ODS:
                    report.sheets_fixed += 1
                else:
                    report.tables_fixed += 1
                changed = True

        return changed

    def _process_paragraphs_in_tree(
        self,
        root: etree._Element,
        auto_styles_parent: etree._Element,
        external_styles: etree._Element | None,
        options: FixOptions,
        report: FixReport,
        only_with_rtl: bool = False,
    ) -> bool:
        changed = False
        local_styles = self._collect_style_map(root, "paragraph")
        ext_styles = self._collect_style_map(external_styles, "paragraph")
        all_names = set(local_styles.keys()) | set(ext_styles.keys())

        paras = [el for el in root.iter() if el.tag in (_TEXT_P, _TEXT_H)]
        para_info: list[tuple[etree._Element, bool, str | None]] = []
        style_rtl_usage: dict[str, set[bool]] = {}

        for p in paras:
            text = self._extract_odf_paragraph_text(p)
            rtl_c, ltr_c = count_script_chars(text)
            if only_with_rtl and rtl_c == 0:
                continue

            report.paragraphs_total += 1
            if rtl_c == 0 and ltr_c == 0 and not text.strip():
                continue

            p_is_rtl = is_paragraph_rtl(text, preserve_pure_ltr=options.preserve_pure_ltr)
            if not p_is_rtl and options.preserve_pure_ltr and ltr_c > 0:
                report.ltr_paragraphs_preserved += 1

            sname = p.get(_TEXT_STYLE_NAME)
            if sname:
                style_rtl_usage.setdefault(sname, set()).add(p_is_rtl)
            para_info.append((p, p_is_rtl, sname))

        cloned_rtl_styles: dict[str, str] = {}
        clone_counter = 1

        for p, p_is_rtl, sname in para_info:
            # 1. Clean text slots & cross-run punctuation inside <text:p>/<text:h>
            if self._clean_odf_paragraph_text(p, p_is_rtl, options, report):
                changed = True

            if not p_is_rtl:
                continue

            # 2. Apply RTL paragraph style safely (clone if shared with LTR or external style)
            style_obj = local_styles.get(sname) if sname else None
            is_local_auto = style_obj is not None and style_obj.getparent() is auto_styles_parent
            is_shared_with_ltr = sname in style_rtl_usage and False in style_rtl_usage[sname]

            if is_local_auto and not is_shared_with_ltr:
                if self._apply_rtl_to_odf_style(style_obj, options, report):
                    report.paragraphs_fixed += 1
                    changed = True
            else:
                cache_key = sname or "__NONE__"
                if cache_key not in cloned_rtl_styles:
                    new_name = f"RTL_P_{clone_counter}"
                    while new_name in all_names:
                        clone_counter += 1
                        new_name = f"RTL_P_{clone_counter}"
                    all_names.add(new_name)

                    base_style = style_obj if style_obj is not None else (
                        ext_styles.get(sname) if sname else None
                    )
                    if base_style is not None and base_style.getparent() is auto_styles_parent:
                        new_style = copy.deepcopy(base_style)
                        new_style.set(_STYLE_NAME, new_name)
                    else:
                        new_style = etree.Element(_STYLE_STYLE)
                        new_style.set(_STYLE_NAME, new_name)
                        new_style.set(_STYLE_FAMILY, "paragraph")
                        if sname:
                            new_style.set(_STYLE_PARENT, sname)

                    self._apply_rtl_to_odf_style(new_style, options, report)
                    auto_styles_parent.append(new_style)
                    local_styles[new_name] = new_style
                    cloned_rtl_styles[cache_key] = new_name

                target_name = cloned_rtl_styles[cache_key]
                if p.get(_TEXT_STYLE_NAME) != target_name:
                    p.set(_TEXT_STYLE_NAME, target_name)
                    report.paragraphs_fixed += 1
                    changed = True

        return changed

    @staticmethod
    def _apply_rtl_to_odf_style(
        style_el: etree._Element,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        changed = False
        p_pr = style_el.find(_STYLE_PPR)
        if p_pr is None:
            p_pr = etree.SubElement(style_el, _STYLE_PPR)
            changed = True

        was_rtl = p_pr.get(_STYLE_WRITING_MODE) == "rl-tb"
        if not was_rtl:
            p_pr.set(_STYLE_WRITING_MODE, "rl-tb")
            changed = True
            # Mirror margin-left/margin-right when flipping from LTR -> RTL
            ml = p_pr.get(_FO_MARGIN_LEFT)
            mr = p_pr.get(_FO_MARGIN_RIGHT)
            if ml != mr and (ml is not None or mr is not None):
                if mr is not None:
                    p_pr.set(_FO_MARGIN_LEFT, mr)
                elif _FO_MARGIN_LEFT in p_pr.attrib:
                    del p_pr.attrib[_FO_MARGIN_LEFT]
                if ml is not None:
                    p_pr.set(_FO_MARGIN_RIGHT, ml)
                elif _FO_MARGIN_RIGHT in p_pr.attrib:
                    del p_pr.attrib[_FO_MARGIN_RIGHT]

        align = p_pr.get(_FO_TEXT_ALIGN)
        should_set_right = True
        if align == "center" and options.preserve_center:
            should_set_right = False
        elif align in {"right", "end"} and was_rtl:
            should_set_right = False
        elif align == "justify" and options.preserve_justify:
            should_set_right = False

        if should_set_right and align != "right":
            if align == "justify":
                report.justify_fixed += 1
            p_pr.set(_FO_TEXT_ALIGN, "right")
            changed = True

        if options.persian_font or options.sync_cs_formatting:
            t_pr = style_el.find(_STYLE_TPR)
            if t_pr is None:
                t_pr = etree.SubElement(style_el, _STYLE_TPR)
            if options.persian_font and t_pr.get(qn(STYLE_NS, "font-name-complex")) != options.persian_font:
                t_pr.set(qn(STYLE_NS, "font-name-complex"), options.persian_font)
                changed = True
            if options.sync_cs_formatting:
                if t_pr.get(qn(STYLE_NS, "language-complex")) != "fa":
                    t_pr.set(qn(STYLE_NS, "language-complex"), "fa")
                    t_pr.set(qn(STYLE_NS, "country-complex"), "IR")
                    changed = True

        return changed

    @staticmethod
    def _iter_paragraph_text_slots(p: etree._Element) -> list[tuple[etree._Element, str]]:
        """Collect `(element, attr)` pairs ('text' / 'tail') belonging to this paragraph."""
        slots: list[tuple[etree._Element, str]] = []
        if p.text:
            slots.append((p, "text"))

        def _walk(node: etree._Element) -> None:
            for child in node:
                if not isinstance(child.tag, str):
                    continue
                if child.tag in (_TEXT_P, _TEXT_H, _TABLE_TABLE):
                    if child.tail:
                        slots.append((child, "tail"))
                    continue
                if child.text:
                    slots.append((child, "text"))
                _walk(child)
                if child.tail:
                    slots.append((child, "tail"))

        _walk(p)
        return slots

    def _extract_odf_paragraph_text(self, p: etree._Element) -> str:
        return "".join(getattr(el, attr) or "" for el, attr in self._iter_paragraph_text_slots(p))

    def _clean_odf_paragraph_text(
        self,
        p: etree._Element,
        para_is_rtl: bool,
        options: FixOptions,
        report: FixReport,
    ) -> bool:
        slots = self._iter_paragraph_text_slots(p)
        if not slots:
            return False

        changed = False
        for el, attr in slots:
            orig = getattr(el, attr) or ""
            if not orig:
                continue
            cleaned, stats = clean_text(
                orig,
                strip_bidi=options.strip_bidi_controls,
                norm_presentation=options.normalize_presentation_forms,
                norm_persian=options.normalize_persian_chars,
                fix_punct=False,
                is_rtl_context=para_is_rtl,
            )
            if cleaned != orig:
                setattr(el, attr, cleaned)
                report.bidi_controls_removed += stats.bidi_controls_removed
                report.presentation_forms_normalized += stats.presentation_forms_normalized
                report.persian_chars_normalized += stats.persian_chars_normalized
                changed = True

        if options.fix_punctuation and para_is_rtl:
            parts = [getattr(el, attr) or "" for el, attr in slots]
            full = "".join(parts)
            fixed, fixes = fix_punctuation_in_text(full, is_rtl_context=True)
            if fixes and fixed != full:
                if len(fixed) == len(full):
                    offset = 0
                    for (el, attr), part in zip(slots, parts):
                        length = len(part)
                        new_part = fixed[offset : offset + length]
                        if new_part != part:
                            setattr(el, attr, new_part)
                        offset += length
                    report.punctuation_fixes += fixes
                    changed = True
                else:
                    for el, attr in slots:
                        part = getattr(el, attr) or ""
                        new_part, p_fixes = fix_punctuation_in_text(part, is_rtl_context=True)
                        if p_fixes and new_part != part:
                            setattr(el, attr, new_part)
                            report.punctuation_fixes += p_fixes
                            changed = True

        return changed
