"""Comprehensive test suite for rtl_fixer across DOCX, PPTX, XLSX, ODT, ODP, ODS, SRT, and VTT."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree

from rtl_fixer import (
    FileType,
    FixOptions,
    collect_supported_files,
    detect_file_type,
    fix_file,
)
from rtl_fixer.cli import main as cli_main
from rtl_fixer.odf_fixer import FO_NS, STYLE_NS, TABLE_NS, TEXT_NS
from rtl_fixer.ooxml_utils import A_NS, P_NS, W_NS, qn
from rtl_fixer.text_fixer import (
    clean_text,
    fix_punctuation_in_text,
    fix_unbalanced_brackets,
    split_run_by_direction,
)
from rtl_fixer.xlsx_fixer import S_NS


def _make_sample_docx(path: Path) -> None:
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>"""

    document_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r><w:t>عنوان وسط‌چین</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:bidi w:val="0"/><w:ind w:left="720"/><w:jc w:val="left"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>\u200eاین \u200fمتن )تست( با نیم\u200cفاصله ي ك و</w:t></w:r>
      <w:r><w:t> (How should one live?).</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="both"/></w:pPr>
      <w:r><w:t>.1 مقدمه و »نقل قول« و (a)(b)</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="distribute"/></w:pPr>
      <w:r><w:t>متن کشیده با فاصله زیاد بین کلمات</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="both"/></w:pPr>
      <w:r><w:t>خط اول با شکست دستی</w:t><w:br/><w:t>خط دوم</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="left"/></w:pPr>
      <w:r><w:t>This is a pure English paragraph (with valid parentheses).</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>ستون اول</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>ستون دوم</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>"""

    header_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>سرصفحه فارسی</w:t></w:r></w:p>
</w:hdr>"""

    footnotes_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:t>پاورقی )مثال(</w:t></w:r></w:p></w:footnote>
</w:footnotes>"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>"""

    numbering_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
</w:numbering>"""

    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/header1.xml", header_xml)
        zf.writestr("word/footnotes.xml", footnotes_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/numbering.xml", numbering_xml)


def _make_sample_pptx(path: Path) -> None:
    presentation_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"""

    slide_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:txBody>
          <a:p>
            <a:pPr algn="ctr"/>
            <a:r><a:t>تیتر وسط‌چین اسلاید</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr algn="l" marL="457200"/>
            <a:r><a:t>\u200eمورد )تست( با ك و ي</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr algn="dist"/>
            <a:r><a:t>متن فاصله‌دار اسلاید</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr algn="just"/>
            <a:r><a:t>متن جاستیفای معمولی اسلاید</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr algn="l"/>
            <a:r><a:t>Pure English Slide Bullet</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>
        <a:tbl>
          <a:tblPr firstRow="1"/>
          <a:tr><a:tc><a:txBody><a:p><a:r><a:t>سلول جدول</a:t></a:r></a:p></a:txBody></a:tc></a:tr>
        </a:tbl>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>"""

    notes_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>یادداشت )سخنران(</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>
</p:notes>"""

    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("ppt/presentation.xml", presentation_xml)
        zf.writestr("ppt/slides/slide1.xml", slide_xml)
        zf.writestr("ppt/notesSlides/notesSlide1.xml", notes_xml)


def _make_sample_xlsx(path: Path) -> None:
    workbook_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheets><sheet name="گزارش" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets>
</workbook>"""

    shared_strings_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
  <si><t>\u200eگزارش )فروش( ي ك</t></si>
  <si><t>English Header</t></si>
</sst>"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf>
  </cellXfs>
</styleSheet>"""

    sheet1_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:D2"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetData>
    <row r="1">
      <c r="A1" t="s" s="0"><v>0</v></c>
      <c r="B1" t="s" s="1"><v>0</v></c>
      <c r="C1" t="s" s="0"><v>1</v></c>
      <c r="D1" t="inlineStr" s="0"><is><t>متن )خطی(</t></is></c>
    </row>
    <row r="2">
      <c r="A2" s="0"><v>100</v></c>
      <c r="B2" s="0"><f>A2*2</f><v>200</v></c>
    </row>
  </sheetData>
</worksheet>"""

    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)


def _make_sample_odt(path: Path, mime: str = "application/vnd.oasis.opendocument.text") -> None:
    content_xml = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
  <office:automatic-styles>
    <style:style style:name="P1" style:family="paragraph">
      <style:paragraph-properties fo:text-align="center"/>
    </style:style>
    <style:style style:name="Shared" style:family="paragraph">
      <style:paragraph-properties fo:text-align="left"/>
    </style:style>
    <style:style style:name="T1" style:family="table">
      <style:table-properties style:width="15cm"/>
    </style:style>
  </office:automatic-styles>
  <office:body>
    <office:text>
      <text:p text:style-name="P1">تیتر وسط‌چین</text:p>
      <text:p text:style-name="Shared">\u200eپاراگراف )فارسی( با <text:span>ي و ك</text:span></text:p>
      <text:p text:style-name="Shared">Pure English Paragraph</text:p>
      <table:table table:name="Table1" table:style-name="T1">
        <table:table-row><table:table-cell><text:p text:style-name="Shared">سلول )جدول(</text:p></table:table-cell></table:table-row>
      </table:table>
    </office:text>
  </office:body>
</office:document-content>"""

    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", mime)
        zf.writestr("content.xml", content_xml)


class TextFixerTests(unittest.TestCase):
    def test_preserves_zwnj_and_strips_lrm_rlm(self) -> None:
        raw = "می\u200cشود\u200e و \u200fکتاب\u202a"
        cleaned, stats = clean_text(raw)
        self.assertEqual(cleaned, "می\u200cشود و کتاب")
        self.assertEqual(stats.bidi_controls_removed, 3)
        self.assertIn("\u200c", cleaned)

    def test_presentation_forms_and_persian_chars(self) -> None:
        raw = "ﺳﻼﻡ ك ي ى"
        cleaned, stats = clean_text(raw)
        self.assertEqual(cleaned, "سلام ک ی ی")
        self.assertGreater(stats.presentation_forms_normalized, 0)
        self.assertEqual(stats.persian_chars_normalized, 3)

    def test_unbalanced_brackets_never_break_valid_pairs(self) -> None:
        valid = "تابع (a)(b) و [1][2] و (مثال اول)(مثال دوم)"
        out, fixes = fix_unbalanced_brackets(valid)
        self.assertEqual(out, valid)
        self.assertEqual(fixes, 0)

        valid_lists = "الف) مورد اول؛ ب) مورد دوم؛ ج) مورد سوم و ۱) بند یک؛ ۲) بند دو؛ ۳) بند سه"
        out_lists, fixes_lists = fix_unbalanced_brackets(valid_lists)
        self.assertEqual(out_lists, valid_lists)
        self.assertEqual(fixes_lists, 0)

        broken = "این )تست( و »نقل قول« و (متن نیمه‌کاره( است"
        fixed, fixes2 = fix_unbalanced_brackets(broken)
        self.assertEqual(fixed, "این (تست) و «نقل قول» و (متن نیمه‌کاره) است")
        self.assertEqual(fixes2, 3)

    def test_leading_list_and_abjad_without_breaking_decimals(self) -> None:
        text = ".1 مقدمه با عدد 3.14 و -5\nالف( گزینه اول"
        fixed, fixes = fix_punctuation_in_text(text)
        self.assertIn("1. مقدمه", fixed)
        self.assertIn("3.14", fixed)
        self.assertIn("-5", fixed)
        self.assertIn("الف) گزینه اول", fixed)
        self.assertEqual(fixes, 2)

    def test_split_mixed_english_parenthetical_run(self) -> None:
        segs = split_run_by_direction(" (How should one live?).")
        self.assertEqual(
            segs,
            [("rtl", " "), ("ltr", "(How should one live?)"), ("rtl", ".")],
        )


class DetectorTests(unittest.TestCase):
    def test_magic_byte_detection_ignores_wrong_extension(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            docx_file = td_path / "doc.bin"
            pptx_file = td_path / "slides.dat"
            xlsx_file = td_path / "sheet.bin"
            odt_file = td_path / "writer.bin"
            vtt_file = td_path / "sub.txt"
            pdf_file = td_path / "doc.pdf"

            _make_sample_docx(docx_file)
            _make_sample_pptx(pptx_file)
            _make_sample_xlsx(xlsx_file)
            _make_sample_odt(odt_file)
            vtt_file.write_text("WEBVTT\n\n00:00:01.000 --> 00:00:02.000\nسلام\n", encoding="utf-8")
            pdf_file.write_bytes(b"%PDF-1.7\n%...")

            self.assertEqual(detect_file_type(docx_file), FileType.DOCX)
            self.assertEqual(detect_file_type(pptx_file), FileType.PPTX)
            self.assertEqual(detect_file_type(xlsx_file), FileType.XLSX)
            self.assertEqual(detect_file_type(odt_file), FileType.ODT)
            self.assertEqual(detect_file_type(vtt_file), FileType.VTT)
            self.assertEqual(detect_file_type(pdf_file), FileType.UNKNOWN)

    def test_collect_supported_files_includes_all_supported_and_skips_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            for name in ("a.docx", "b.pptx", "c.xlsx", "d.odt", "e.srt", "f.vtt", "g.pdf", "a_RTL.docx", "~$a.docx"):
                (td_path / name).write_bytes(b"test")
            found = collect_supported_files([td_path])
            self.assertEqual([p.name for p in found], ["a.docx", "b.pptx", "c.xlsx", "d.odt", "e.srt", "f.vtt"])


class DocxAndPptxFixerTests(unittest.TestCase):
    def test_docx_comprehensive_fix_justify_modes_and_idempotency(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            src = td_path / "test.docx"
            out_default = td_path / "test_RTL.docx"
            out_all_right = td_path / "test_ALLRIGHT.docx"
            _make_sample_docx(src)

            rep = fix_file(src, out_default, FixOptions())
            self.assertTrue(rep.success, rep.error)
            self.assertEqual(rep.file_type, FileType.DOCX)
            self.assertEqual(rep.tables_fixed, 1)
            self.assertEqual(rep.sections_fixed, 1)
            self.assertEqual(rep.justify_fixed, 2)
            self.assertEqual(rep.ltr_paragraphs_preserved, 1)

            with zipfile.ZipFile(out_default, "r") as zf:
                doc_root = etree.fromstring(zf.read("word/document.xml"))
            paras = doc_root.findall(f".//{qn(W_NS, 'body')}/{qn(W_NS, 'p')}")
            self.assertEqual(paras[0].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "center")
            self.assertEqual(paras[1].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "right")
            self.assertEqual(paras[2].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "both")
            self.assertEqual(paras[3].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "right")
            self.assertEqual(paras[4].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "right")
            self.assertEqual(paras[5].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "left")

            rep_all = fix_file(src, out_all_right, FixOptions(preserve_justify=False))
            self.assertEqual(rep_all.justify_fixed, 3)

            out2 = td_path / "test_RTL2.docx"
            rep2 = fix_file(out_default, out2, FixOptions())
            self.assertEqual(rep2.total_changes, 0)

    def test_real_workspace_sample_docx(self) -> None:
        sample = Path("examples/نمونه فایل.docx")
        if not sample.exists():
            sample = Path("نمونه فایل.docx")
        if not sample.exists():
            self.skipTest("Sample docx not present")
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "sample_RTL.docx"
            rep = fix_file(sample, out, FixOptions())
            self.assertTrue(rep.success, rep.error)
            with zipfile.ZipFile(out, "r") as zf:
                root = etree.fromstring(zf.read("word/document.xml"))
            paras = root.findall(f".//{qn(W_NS, 'body')}/{qn(W_NS, 'p')}")
            self.assertEqual(paras[0].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "center")
            self.assertEqual(paras[11].find(f"{qn(W_NS, 'pPr')}/{qn(W_NS, 'jc')}").get(qn(W_NS, "val")), "right")
            p11_text = "".join(t.text or "" for t in paras[11].iter(qn(W_NS, "t")))
            self.assertIn("الف)", p11_text)
            self.assertIn("ج)", p11_text)

    def test_pptx_comprehensive_fix_justify_and_idempotency(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            src = td_path / "deck.pptx"
            out = td_path / "deck_RTL.pptx"
            _make_sample_pptx(src)

            rep = fix_file(src, out, FixOptions())
            self.assertTrue(rep.success, rep.error)
            self.assertEqual(rep.justify_fixed, 1)
            with zipfile.ZipFile(out, "r") as zf:
                slide_root = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
            paras = slide_root.findall(f".//{qn(P_NS, 'txBody')}/{qn(A_NS, 'p')}")
            self.assertEqual(paras[0].find(qn(A_NS, "pPr")).get("algn"), "ctr")
            self.assertEqual(paras[2].find(qn(A_NS, "pPr")).get("algn"), "r")
            self.assertEqual(paras[3].find(qn(A_NS, "pPr")).get("algn"), "just")
            self.assertEqual(paras[4].find(qn(A_NS, "pPr")).get("algn"), "l")

            out2 = td_path / "deck_RTL2.pptx"
            rep2 = fix_file(out, out2, FixOptions())
            self.assertEqual(rep2.total_changes, 0)


class XlsxOdfSubtitleTests(unittest.TestCase):
    def test_xlsx_rtl_sheet_cloned_styles_formulas_preserved_and_idempotent(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            src = td_path / "book.xlsx"
            out = td_path / "book_RTL.xlsx"
            _make_sample_xlsx(src)

            rep = fix_file(src, out, FixOptions())
            self.assertTrue(rep.success, rep.error)
            self.assertEqual(rep.file_type, FileType.XLSX)
            self.assertEqual(rep.sheets_fixed, 1)

            with zipfile.ZipFile(out, "r") as zf:
                ss = etree.fromstring(zf.read("xl/sharedStrings.xml"))
                s1 = etree.fromstring(zf.read("xl/worksheets/sheet1.xml"))
                st = etree.fromstring(zf.read("xl/styles.xml"))

            # Shared string & inline string cleaned
            t0 = ss.findall(f".//{qn(S_NS, 't')}")[0].text
            self.assertEqual(t0, "گزارش (فروش) ی ک")
            inline_t = s1.find(f".//{qn(S_NS, 'is')}/{qn(S_NS, 't')}").text
            self.assertEqual(inline_t, "متن (خطی)")

            # Sheet flipped rightToLeft="1"
            self.assertEqual(s1.find(f".//{qn(S_NS, 'sheetView')}").get("rightToLeft"), "1")

            # Formula untouched
            self.assertEqual(s1.find(f".//{qn(S_NS, 'f')}").text, "A2*2")

            # Numeric cell A2 and English cell C1 kept s="0", while Persian A1 got cloned RTL style
            cells = {c.get("r"): c for c in s1.iter(qn(S_NS, "c"))}
            self.assertEqual(cells["A2"].get("s"), "0")
            self.assertEqual(cells["C1"].get("s"), "0")
            a1_style_idx = int(cells["A1"].get("s"))
            self.assertGreater(a1_style_idx, 1)
            xfs = st.findall(f".//{qn(S_NS, 'xf')}")
            a1_algn = xfs[a1_style_idx].find(qn(S_NS, "alignment"))
            self.assertEqual(a1_algn.get("readingOrder"), "2")
            self.assertEqual(a1_algn.get("horizontal"), "right")

            # Centered B1 preserved center + readingOrder="2"
            b1_algn = xfs[int(cells["B1"].get("s"))].find(qn(S_NS, "alignment"))
            self.assertEqual(b1_algn.get("horizontal"), "center")
            self.assertEqual(b1_algn.get("readingOrder"), "2")

            # Idempotent on second run
            out2 = td_path / "book_RTL2.xlsx"
            rep2 = fix_file(out, out2, FixOptions())
            self.assertTrue(rep2.success)
            self.assertEqual(rep2.total_changes, 0)

    def test_odf_odt_ods_preserves_shared_english_and_flips_tables(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            src = td_path / "doc.odt"
            out = td_path / "doc_RTL.odt"
            _make_sample_odt(src)

            rep = fix_file(src, out, FixOptions())
            self.assertTrue(rep.success, rep.error)
            self.assertEqual(rep.file_type, FileType.ODT)
            self.assertEqual(rep.tables_fixed, 1)

            with zipfile.ZipFile(out, "r") as zf:
                c_root = etree.fromstring(zf.read("content.xml"))

            styles = {s.get(qn(STYLE_NS, "name")): s for s in c_root.iter(qn(STYLE_NS, "style"))}
            # P1 stayed centered + rl-tb
            p1_pr = styles["P1"].find(qn(STYLE_NS, "paragraph-properties"))
            self.assertEqual(p1_pr.get(qn(FO_NS, "text-align")), "center")
            self.assertEqual(p1_pr.get(qn(STYLE_NS, "writing-mode")), "rl-tb")

            # Shared style kept LTR for English paragraph while Persian paragraph got cloned RTL style!
            paras = list(c_root.iter(qn(TEXT_NS, "p")))
            fa_style_name = paras[1].get(qn(TEXT_NS, "style-name"))
            en_style_name = paras[2].get(qn(TEXT_NS, "style-name"))
            self.assertEqual(en_style_name, "Shared")
            self.assertNotEqual(fa_style_name, "Shared")
            fa_pr = styles[fa_style_name].find(qn(STYLE_NS, "paragraph-properties"))
            self.assertEqual(fa_pr.get(qn(STYLE_NS, "writing-mode")), "rl-tb")
            self.assertEqual(fa_pr.get(qn(FO_NS, "text-align")), "right")

            # Table style set to rl-tb
            tbl_name = c_root.find(f".//{qn(TABLE_NS, 'table')}").get(qn(TABLE_NS, "style-name"))
            self.assertEqual(styles[tbl_name].find(qn(STYLE_NS, "table-properties")).get(qn(STYLE_NS, "writing-mode")), "rl-tb")

            # Idempotent
            out2 = td_path / "doc_RTL2.odt"
            rep2 = fix_file(out, out2, FixOptions())
            self.assertEqual(rep2.total_changes, 0)

    def test_srt_cp1256_and_vtt_subtitles(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            srt_src = td_path / "movie.srt"
            srt_out = td_path / "movie_RTL.srt"
            raw_srt = (
                "1\r\n"
                "00:00:01,000 --> 00:00:03,500\r\n"
                "{\\an8}<i>- سلام )خوبي( ك ي؟</i>\r\n"
                "English line (stays intact).\r\n"
            )
            srt_src.write_bytes(raw_srt.encode("cp1256"))

            rep = fix_file(srt_src, srt_out, FixOptions())
            self.assertTrue(rep.success, rep.error)
            self.assertEqual(rep.file_type, FileType.SRT)
            self.assertEqual(rep.cues_fixed, 1)

            fixed_text = srt_out.read_text(encoding="utf-8")
            self.assertIn("{\\an8}\u202b<i>- سلام (خوبی) ک ی؟</i>\u202c", fixed_text)
            self.assertIn("English line (stays intact).", fixed_text)

            # Second pass idempotent
            srt_out2 = td_path / "movie_RTL2.srt"
            rep2 = fix_file(srt_out, srt_out2, FixOptions())
            self.assertEqual(rep2.total_changes, 0)

            # VTT test
            vtt_src = td_path / "clip.vtt"
            vtt_out = td_path / "clip_RTL.vtt"
            vtt_src.write_text(
                "WEBVTT\n\n"
                "STYLE\n::cue { color: white; }\n\n"
                "00:00:01.000 --> 00:00:03.000 align:left\n"
                "متن )تست( زیرنویس.\n",
                encoding="utf-8",
            )
            rep_vtt = fix_file(vtt_src, vtt_out, FixOptions())
            self.assertTrue(rep_vtt.success)
            vtt_text = vtt_out.read_text(encoding="utf-8")
            self.assertIn("align:right", vtt_text)
            self.assertIn("\u202bمتن (تست) زیرنویس.\u202c", vtt_text)
            self.assertIn("::cue { color: white; }", vtt_text)


class CliAndErrorTests(unittest.TestCase):
    def test_unsupported_pdf_gives_honest_error(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "doc.pdf"
            pdf_path.write_bytes(b"%PDF-1.7\n")
            rep = fix_file(pdf_path)
            self.assertFalse(rep.success)
            self.assertIn("DOCX", rep.error or "")

    def test_batch_and_cli_execution_all_formats(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            out_dir = td_path / "fixed"
            _make_sample_docx(td_path / "one.docx")
            _make_sample_pptx(td_path / "two.pptx")
            _make_sample_xlsx(td_path / "three.xlsx")
            _make_sample_odt(td_path / "four.odt")
            (td_path / "five.srt").write_text("1\n00:00:01,000 --> 00:00:02,000\nسلام!\n", encoding="utf-8")

            code = cli_main([str(td_path), "-o", str(out_dir), "--justify-to-right"])
            self.assertEqual(code, 0)
            for fname in ("one_RTL.docx", "two_RTL.pptx", "three_RTL.xlsx", "four_RTL.odt", "five_RTL.srt"):
                self.assertTrue((out_dir / fname).exists(), f"Missing {fname}")


class WebUiTests(unittest.TestCase):
    def test_web_ui_rtl_html_upload_download_and_local_path(self) -> None:
        import base64
        import json
        import threading
        import urllib.request
        from rtl_fixer.web_ui import create_web_server

        server, state = create_web_server(idle_auto_exit=False)
        port = server.server_address[1]
        t = threading.Thread(target=server.serve_forever, daemon=True)
        t.start()
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))

        try:
            # 1. Verify HTML page declares lang="fa" dir="rtl" and renders clean UTF-8
            with opener.open(f"http://127.0.0.1:{port}/", timeout=5) as r:
                page = r.read().decode("utf-8")
            self.assertIn('<html lang="fa" dir="rtl">', page)
            self.assertIn("https://github.com/Fadakari/rtl-fixer", page)

            with tempfile.TemporaryDirectory() as td:
                td_path = Path(td)
                doc_path = td_path / "demo.docx"
                srt_path = td_path / "sub.srt"
                _make_sample_docx(doc_path)
                srt_path.write_text("1\n00:00:01,000 --> 00:00:02,000\nسلام )تست(\n", encoding="utf-8")

                # 2. Upload two files via /api/process-upload -> returns download links + ZIP link
                payload = json.dumps(
                    {
                        "files": [
                            {"name": "demo.docx", "data_b64": base64.b64encode(doc_path.read_bytes()).decode("ascii")},
                            {"name": "sub.srt", "data_b64": base64.b64encode(srt_path.read_bytes()).decode("ascii")},
                        ],
                        "options": {"preserve_justify": False},
                    }
                ).encode("utf-8")
                req = urllib.request.Request(
                    f"http://127.0.0.1:{port}/api/process-upload",
                    data=payload,
                    headers={"Content-Type": "application/json"},
                )
                with opener.open(req, timeout=10) as resp:
                    res_data = json.loads(resp.read().decode("utf-8"))

                self.assertEqual(len(res_data["results"]), 2)
                self.assertTrue(all(x["success"] for x in res_data["results"]))
                self.assertIsNotNone(res_data["zip_url"])

                # 3. Download single processed file and ZIP archive
                with opener.open(f"http://127.0.0.1:{port}{res_data['results'][0]['download_url']}", timeout=5) as dl:
                    self.assertTrue(dl.read().startswith(b"PK"))
                with opener.open(f"http://127.0.0.1:{port}{res_data['zip_url']}", timeout=5) as zdl:
                    with zipfile.ZipFile(io_bytes := __import__("io").BytesIO(zdl.read()), "r") as zf:
                        self.assertEqual(sorted(zf.namelist()), ["demo_RTL.docx", "sub_RTL.srt"])
                        del io_bytes

                # 4. Process local path directly -> writes demo_RTL.docx beside demo.docx
                local_req = urllib.request.Request(
                    f"http://127.0.0.1:{port}/api/process-local",
                    data=json.dumps({"path": str(doc_path), "options": {}}).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                )
                with opener.open(local_req, timeout=10) as lresp:
                    ldata = json.loads(lresp.read().decode("utf-8"))
                self.assertTrue(ldata["results"][0]["success"])
                self.assertTrue((td_path / "demo_RTL.docx").exists())
        finally:
            server.shutdown()
            server.server_close()
            state.cleanup()


if __name__ == "__main__":
    unittest.main()
