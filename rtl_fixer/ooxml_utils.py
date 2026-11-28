"""Shared lxml / ZIP OOXML utilities for schema-safe DOCX and PPTX editing."""

from __future__ import annotations

import os
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Iterable

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"

XML_SPACE_ATTR = f"{{{XML_NS}}}space"

# ECMA-376 WordprocessingML child element ordering sequences
W_PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]

W_RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w",
    "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr",
    "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath", "rPrChange",
]

W_TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
    "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
    "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout",
    "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange",
]

W_SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "borders", "lnNumType", "pgNumType", "cols",
    "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi",
    "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
]


def qn(ns: str, local: str) -> str:
    """Return Clark-notation qualified XML name."""
    return f"{{{ns}}}{local}"


def local_name(tag: str) -> str:
    """Extract local tag name from Clark-notation tag."""
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def get_or_insert_ordered(
    parent: etree._Element,
    ns: str,
    tag_name: str,
    order: list[str],
) -> tuple[etree._Element, bool]:
    """Return existing child or insert a new one at its schema-ordered position."""
    qtag = qn(ns, tag_name)
    existing = parent.find(qtag)
    if existing is not None:
        return existing, False

    new_elem = etree.Element(qtag)
    insert_ordered(parent, new_elem, order)
    return new_elem, True


def insert_ordered(
    parent: etree._Element,
    new_elem: etree._Element,
    order: list[str],
) -> None:
    """Insert `new_elem` into `parent` respecting the OOXML child sequence."""
    new_local = local_name(new_elem.tag)
    try:
        target_idx = order.index(new_local)
    except ValueError:
        parent.append(new_elem)
        return

    for idx, child in enumerate(parent):
        if not isinstance(child.tag, str):
            continue
        child_local = local_name(child.tag)
        try:
            child_idx = order.index(child_local)
        except ValueError:
            continue
        if child_idx > target_idx:
            parent.insert(idx, new_elem)
            return

    parent.append(new_elem)


def ooxml_bool_value(elem: etree._Element | None, val_attr: str) -> bool | None:
    """Interpret an OOXML toggle element (`None` if absent, else True/False)."""
    if elem is None:
        return None
    raw = elem.get(val_attr)
    if raw is None:
        return True
    return raw.strip().lower() not in {"0", "false", "off"}


def set_ooxml_bool_tag(
    parent: etree._Element,
    ns: str,
    tag_name: str,
    order: list[str],
    enabled: bool,
    explicit_val: bool = False,
) -> bool:
    """Ensure a boolean toggle child (`w:bidi`, `w:rtl`, etc.) matches `enabled`.

    Returns True if the XML was modified.
    """
    qtag = qn(ns, tag_name)
    val_attr = qn(ns, "val")
    existing = parent.find(qtag)

    if enabled:
        if existing is None:
            elem = etree.Element(qtag)
            if explicit_val:
                elem.set(val_attr, "1")
            insert_ordered(parent, elem, order)
            return True
        cur = ooxml_bool_value(existing, val_attr)
        if not cur:
            if explicit_val:
                existing.set(val_attr, "1")
            elif val_attr in existing.attrib:
                del existing.attrib[val_attr]
            return True
        return False

    # Disabling
    if existing is not None:
        parent.remove(existing)
        return True
    return False


def set_xml_text_preserving_spaces(t_elem: etree._Element, text: str) -> None:
    """Set text on `<w:t>` or `<a:t>` with `xml:space='preserve'` when needed."""
    t_elem.text = text
    if text and (text[0].isspace() or text[-1].isspace()):
        t_elem.set(XML_SPACE_ATTR, "preserve")
    elif XML_SPACE_ATTR in t_elem.attrib:
        del t_elem.attrib[XML_SPACE_ATTR]


def parse_xml_bytes(data: bytes) -> etree._Element:
    """Parse XML bytes safely (disabling external entity resolution)."""
    parser = etree.XMLParser(resolve_entities=False, remove_blank_text=False)
    return etree.fromstring(data, parser=parser)


def serialize_xml(root: etree._Element) -> bytes:
    """Serialize an XML tree back to UTF-8 with standard OOXML declaration."""
    return etree.tostring(
        root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone=True,
    )


def rewrite_zip_with_updates(
    src_path: Path,
    dst_path: Path,
    updates: dict[str, bytes],
) -> None:
    """Copy `src_path` ZIP archive to `dst_path`, replacing entries in `updates` atomically."""
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".rtlfix_", suffix=dst_path.suffix, dir=str(dst_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)

    try:
        with zipfile.ZipFile(src_path, "r") as zin, zipfile.ZipFile(tmp_path, "w") as zout:
            seen: set[str] = set()
            for info in zin.infolist():
                seen.add(info.filename)
                new_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                new_info.compress_type = info.compress_type
                new_info.external_attr = info.external_attr
                new_info.comment = info.comment
                new_info.extra = info.extra
                if info.filename in updates:
                    zout.writestr(new_info, updates[info.filename], compress_type=info.compress_type)
                else:
                    zout.writestr(new_info, zin.read(info.filename), compress_type=info.compress_type)

            # Write any brand-new archive members if provided
            for name, payload in updates.items():
                if name not in seen:
                    zout.writestr(name, payload, compress_type=zipfile.ZIP_DEFLATED)

        shutil.move(str(tmp_path), str(dst_path))
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def iter_matching_zip_parts(namelist: Iterable[str], prefix: str, suffix: str = ".xml") -> list[str]:
    """Return sorted ZIP entry names matching `prefix` and `suffix`."""
    return sorted(n for n in namelist if n.startswith(prefix) and n.endswith(suffix))
