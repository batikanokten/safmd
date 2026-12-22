#!/usr/bin/env python3
"""Standard-library-only automated tests for to_md_saf.py."""

from __future__ import annotations

import io
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib

import to_md_saf

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _make_docx(
    path: Path,
    document_body_xml: str,
    styles_xml: str | None = None,
    numbering_xml: str | None = None,
) -> Path:
    doc_xml = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="{W_NS}"><w:body>{document_body_xml}</w:body></w:document>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
        if styles_xml is not None:
            zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        if numbering_xml is not None:
            zf.writestr("word/numbering.xml", numbering_xml.encode("utf-8"))
    return path


def _build_pdf(objects: list[tuple[int, bytes]], root_id: int = 1, extra_trailer: bytes = b"") -> bytes:
    out = bytearray(b"%PDF-1.5\n%\xe2\xe3\xcf\xd3\n")
    offsets: dict[int, int] = {}
    for obj_id, body in objects:
        offsets[obj_id] = len(out)
        out.extend(f"{obj_id} 0 obj\n".encode("ascii"))
        out.extend(body)
        if not body.endswith(b"\n"):
            out.extend(b"\n")
        out.extend(b"endobj\n")

    xref_pos = len(out)
    max_id = max(offsets) if offsets else 0
    out.extend(f"xref\n0 {max_id + 1}\n".encode("ascii"))
    out.extend(b"0000000000 65535 f \n")
    for i in range(1, max_id + 1):
        off = offsets.get(i, 0)
        flag = b"n" if i in offsets else b"f"
        out.extend(f"{off:010d} 00000 ".encode("ascii") + flag + b" \n")
    out.extend(
        f"trailer\n<< /Size {max_id + 1} /Root {root_id} 0 R ".encode("ascii")
        + extra_trailer
        + f" >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return bytes(out)


def _stream_obj(header: bytes, payload: bytes) -> bytes:
    return b"<< " + header + f" /Length {len(payload)} >>\nstream\n".encode("ascii") + payload + b"\nendstream"


class TestDocxExtraction(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_styles_inheritance_turkish_and_cycle(self) -> None:
        styles = f'''<w:styles xmlns:w="{W_NS}">
          <w:style w:type="paragraph" w:styleId="BaseH">
            <w:name w:val="BaseHeading"/>
            <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
          </w:style>
          <w:style w:type="paragraph" w:styleId="ChildH">
            <w:name w:val="ChildHeading"/>
            <w:basedOn w:val="BaseH"/>
          </w:style>
          <w:style w:type="paragraph" w:styleId="Baslik3">
            <w:name w:val="Başlık 3"/>
          </w:style>
          <w:style w:type="paragraph" w:styleId="CycleA">
            <w:name w:val="CycleA"/>
            <w:basedOn w:val="CycleB"/>
          </w:style>
          <w:style w:type="paragraph" w:styleId="CycleB">
            <w:name w:val="CycleB"/>
            <w:basedOn w:val="CycleA"/>
          </w:style>
          <w:style w:type="paragraph" w:styleId="TitleStyle">
            <w:name w:val="Title"/>
          </w:style>
          <w:style w:type="paragraph" w:styleId="SubtitleStyle">
            <w:name w:val="Subtitle"/>
          </w:style>
          <w:style w:type="paragraph" w:styleId="NoOutline">
            <w:name w:val="NormalBody"/>
            <w:basedOn w:val="BaseH"/>
            <w:pPr><w:outlineLvl w:val="9"/></w:pPr>
          </w:style>
        </w:styles>'''
        body = '''
          <w:p><w:pPr><w:pStyle w:val="TitleStyle"/></w:pPr><w:r><w:t>Türkçe Başlık</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="SubtitleStyle"/></w:pPr><w:r><w:t>Alt Başlık</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="ChildH"/></w:pPr><w:r><w:t>Inherited H2</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="Baslik3"/></w:pPr><w:r><w:t>ç Ç ğ Ğ ı İ ö Ö ş Ş ü Ü</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="CycleA"/></w:pPr><w:r><w:t>Safe cycle text</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="NoOutline"/></w:pPr><w:r><w:t>Override to body</w:t></w:r></w:p>
        '''
        docx = _make_docx(self.dir / "styles.docx", body, styles_xml=styles)
        res = to_md_saf.convert_file(docx)
        self.assertTrue(res.ok, res.error)
        md = res.output.read_text(encoding="utf-8")
        self.assertIn("# Türkçe Başlık\n", md)
        self.assertIn("## Alt Başlık\n", md)
        self.assertIn("## Inherited H2\n", md)
        self.assertIn("### ç Ç ğ Ğ ı İ ö Ö ş Ş ü Ü\n", md)
        self.assertIn("\nSafe cycle text\n", md)
        self.assertIn("\nOverride to body\n", md)

    def test_interleaved_lists_tables_sdt_and_revisions(self) -> None:
        numbering = f'''<w:numbering xmlns:w="{W_NS}">
          <w:abstractNum w:abstractNumId="1">
            <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl>
            <w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/></w:lvl>
          </w:abstractNum>
          <w:num w:numId="10"><w:abstractNumId w:val="1"/></w:num>
        </w:numbering>'''
        styles = f'''<w:styles xmlns:w="{W_NS}">
          <w:style w:type="paragraph" w:styleId="ListStyle">
            <w:name w:val="List Bullet"/>
            <w:pPr><w:numPr><w:numId w:val="10"/><w:ilvl w:val="0"/></w:numPr></w:pPr>
          </w:style>
        </w:styles>'''
        body = '''
          <w:p><w:r><w:t>Intro </w:t></w:r><w:ins><w:r><w:t>inserted</w:t></w:r></w:ins><w:del><w:r><w:delText>deleted</w:delText></w:r></w:del>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText> HYPERLINK "https://example.com" </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t> Link</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>
          <w:p><w:pPr><w:numPr><w:numId w:val="10"/><w:ilvl w:val="0"/></w:numPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>
          <w:p><w:pPr><w:numPr><w:numId w:val="10"/><w:ilvl w:val="1"/></w:numPr></w:pPr><w:r><w:t>Nested</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="ListStyle"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>Not a list</w:t></w:r></w:p>
          <w:tbl>
            <w:tr>
              <w:tc><w:p><w:r><w:t>A|B</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Header 2</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Header 3</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Top</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Mid</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>Ignored</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
          <w:sdt><w:sdtContent><w:p><w:r><w:t>Inside SDT</w:t></w:r></w:p></w:sdtContent></w:sdt>
        '''
        docx = _make_docx(self.dir / "complex.docx", body, styles_xml=styles, numbering_xml=numbering)
        res = to_md_saf.convert_file(docx)
        self.assertTrue(res.ok, res.error)
        md = res.output.read_text(encoding="utf-8")
        self.assertIn("Intro inserted Link", md)
        self.assertNotIn("deleted", md)
        self.assertNotIn("HYPERLINK", md)
        self.assertIn("- First\n  1. Nested\n", md)
        self.assertIn("\n\nNot a list\n\n", md)
        self.assertIn("| A\\|B | Header 2 | Header 3 |", md)
        self.assertIn("| Span |  | Top |", md)
        self.assertIn("|  | Mid |  |", md)
        self.assertNotIn("Ignored", md)
        self.assertTrue(md.endswith("Inside SDT\n"))

    def test_corrupt_and_empty_docx_rejected(self) -> None:
        bad = self.dir / "bad.docx"
        bad.write_bytes(b"not a zip")
        r1 = to_md_saf.convert_file(bad)
        self.assertFalse(r1.ok)
        self.assertFalse((self.dir / "bad.md").exists())

        empty = _make_docx(self.dir / "empty.docx", "<w:p><w:r><w:t>   </w:t></w:r></w:p>")
        r2 = to_md_saf.convert_file(empty)
        self.assertFalse(r2.ok)
        self.assertFalse((self.dir / "empty.md").exists())


class TestPdfExtraction(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_flate_out_of_order_literals_and_hex(self) -> None:
        c1 = b"BT /F1 12 Tf 1 0 0 1 10 100 Tm (Page 1 \\(nested (ok)\\) \\101) Tj 0 -14 Td <48656C6C6F> Tj ET"
        c2 = zlib.compress(b"BT /F1 12 Tf [(Hello)-200(World)] TJ ET")
        objects = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [4 0 R 3 0 R] /Count 2 >>"),
            # Intentionally reversed object order in file
            (3, b"<< /Type /Page /Parent 2 0 R /Contents 6 0 R >>"),
            (4, b"<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>"),
            (5, _stream_obj(b"", c1)),
            (6, _stream_obj(b"/Filter /FlateDecode", c2)),
        ]
        pdf = self.dir / "basic.pdf"
        pdf.write_bytes(_build_pdf(objects))
        res = to_md_saf.convert_file(pdf)
        self.assertTrue(res.ok, res.error)
        md = res.output.read_text(encoding="utf-8")
        self.assertIn("Page 1 (nested (ok)) A", md)
        self.assertIn("Hello", md)
        self.assertIn("Hello World", md)
        self.assertLess(md.index("Page 1"), md.index("Hello World"))

    def test_objstm_compressed_page_tree(self) -> None:
        # Store catalog (1) and pages (2) inside /ObjStm object 10
        header = b"1 0 2 35 "
        obj1 = b"<< /Type /Catalog /Pages 2 0 R >> "
        obj2 = b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"
        objstm_payload = zlib.compress(header + obj1 + obj2)
        c1 = zlib.compress(b"BT /F1 12 Tf (From ObjStm!) Tj ET")
        objects = [
            (3, b"<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>"),
            (4, _stream_obj(b"/Filter /FlateDecode", c1)),
            (10, _stream_obj(f"/Type /ObjStm /N 2 /First {len(header)} /Filter /FlateDecode".encode("ascii"), objstm_payload)),
        ]
        pdf = self.dir / "objstm.pdf"
        pdf.write_bytes(_build_pdf(objects, root_id=1))
        res = to_md_saf.convert_file(pdf)
        self.assertTrue(res.ok, res.error)
        self.assertEqual(res.output.read_text(encoding="utf-8"), "From ObjStm!\n")

    def test_multiple_fonts_conflicting_cmaps_and_differences(self) -> None:
        cmap1 = (
            b"beginbfchar\n<01> <011F>\nendbfchar\n"
            b"beginbfrange\n<02> <03> <015E>\nendbfrange\n"
        )
        cmap2 = b"beginbfchar\n<01> <0058>\nendbfchar\n"
        content = b"BT /F1 12 Tf <010203> Tj 0 -14 Td /F2 12 Tf <01> Tj 0 -14 Td /F3 12 Tf (abc) Tj ET"
        objects = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
            (3, b"<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 4 0 R /F2 5 0 R /F3 6 0 R >> >> /Contents 9 0 R >>"),
            (4, b"<< /Type /Font /Subtype /Type0 /ToUnicode 7 0 R >>"),
            (5, b"<< /Type /Font /Subtype /Type0 /ToUnicode 8 0 R >>"),
            (6, b"<< /Type /Font /Subtype /Type1 /Encoding << /Differences [97 /gbreve /scedilla /dotlessi] >> >>"),
            (7, _stream_obj(b"", cmap1)),
            (8, _stream_obj(b"", cmap2)),
            (9, _stream_obj(b"", content)),
        ]
        pdf = self.dir / "fonts.pdf"
        pdf.write_bytes(_build_pdf(objects))
        res = to_md_saf.convert_file(pdf)
        self.assertTrue(res.ok, res.error)
        md = res.output.read_text(encoding="utf-8")
        # <01>=ğ, <02>=Ş, <03>=ş
        self.assertIn("ğŞş", md)
        # /F2 <01>=X (does not collide with /F1)
        self.assertIn("\nX\n", md)
        # /F3 a/b/c mapped via /Differences to ğşı
        self.assertIn("ğşı", md)

    def test_corrupt_stream_warning_and_rejections(self) -> None:
        good = zlib.compress(b"BT (Valid text) Tj ET")
        objects = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
            (3, b"<< /Type /Page /Parent 2 0 R /Contents [4 0 R 5 0 R] >>"),
            (4, _stream_obj(b"/Filter /FlateDecode", b"not-valid-zlib")),
            (5, _stream_obj(b"/Filter /FlateDecode", good)),
        ]
        pdf = self.dir / "partial_corrupt.pdf"
        pdf.write_bytes(_build_pdf(objects))
        res = to_md_saf.convert_file(pdf)
        self.assertTrue(res.ok, res.error)
        self.assertTrue(any("corrupt" in w.lower() for w in res.warnings))
        self.assertEqual(res.output.read_text(encoding="utf-8"), "Valid text\n")

        # Image-only PDF rejected
        img_objs = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
            (3, b"<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>"),
            (4, _stream_obj(b"/Subtype /Image /Filter /DCTDecode", b"\xff\xd8\xff\xe0fakejpeg")),
        ]
        img_pdf = self.dir / "image_only.pdf"
        img_pdf.write_bytes(_build_pdf(img_objs))
        r_img = to_md_saf.convert_file(img_pdf)
        self.assertFalse(r_img.ok)
        self.assertFalse((self.dir / "image_only.md").exists())

        # Encrypted PDF rejected
        enc_pdf = self.dir / "encrypted.pdf"
        enc_pdf.write_bytes(_build_pdf(objects, extra_trailer=b"/Encrypt 99 0 R"))
        r_enc = to_md_saf.convert_file(enc_pdf)
        self.assertFalse(r_enc.ok)
        self.assertIn("encrypt", (r_enc.error or "").lower())

    def test_fragmented_bt_et_same_line_rejoins_words_and_numbers(self) -> None:
        # Separate BT...ET blocks on the same Y coordinate simulating kerning/font-switch splits
        content = (
            b"BT /F1 10 Tf 1 0 0 1 50 700 Tm (\\366rn) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 63 700 Tm (ekler) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 688 Tm (1) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 55 688 Tm (2.3) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 67 688 Tm (45.678,90) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 676 Tm (Example) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 90 676 Tm (2025) Tj ET\n"
        )
        objects = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
            (3, b"<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>"),
            (4, _stream_obj(b"", content)),
        ]
        pdf = self.dir / "fragmented.pdf"
        pdf.write_bytes(_build_pdf(objects))
        res = to_md_saf.convert_file(pdf)
        self.assertTrue(res.ok, res.error)
        md = res.output.read_text(encoding="utf-8")
        self.assertIn("örnekler", md)
        self.assertIn("12.345.678,90", md)
        self.assertIn("Example 2025", md)
        self.assertNotIn("\n\n", md)

    def test_paragraph_spacing_bullets_and_tables(self) -> None:
        content = (
            b"BT /F1 10 Tf 1 0 0 1 50 700 Tm (Line one) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 688 Tm (Line two) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 660 Tm (New paragraph) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 630 Tm (\\225) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 65 630 Tm (Bullet item) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 580 Tm (Col A) Tj 1 0 0 1 200 580 Tm (Col B) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 566 Tm (Val 1) Tj 1 0 0 1 200 566 Tm (100) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 552 Tm (Val 2) Tj 1 0 0 1 200 552 Tm (200) Tj ET\n"
        )
        # Map byte 0x95 (octal 225) via Encoding Differences to bullet
        objects = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
            (3, b"<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>"),
            (4, b"<< /Type /Font /Subtype /Type1 /Encoding << /Differences [149 /bullet] >> >>"),
            (5, _stream_obj(b"", content)),
        ]
        pdf = self.dir / "layout.pdf"
        pdf.write_bytes(_build_pdf(objects))
        res = to_md_saf.convert_file(pdf)
        self.assertTrue(res.ok, res.error)
        md = res.output.read_text(encoding="utf-8")
        self.assertIn("Line one\nLine two\n\nNew paragraph", md)
        self.assertIn("- Bullet item", md)
        self.assertIn("| Col A | Col B |\n| --- | --- |\n| Val 1 | 100 |\n| Val 2 | 200 |", md)

    def test_ctm_cm_positioning_and_repeated_header_removal(self) -> None:
        p1 = (
            b"BT /F1 10 Tf 1 0 0 1 50 780 Tm (Company Annual Report 2025) Tj ET\n"
            b"q 1 0 0 1 50 700 cm BT /F1 10 Tf (Hel) Tj ET Q\n"
            b"q 1 0 0 1 65 700 cm BT /F1 10 Tf (lo) Tj ET Q\n"
        )
        p2 = (
            b"BT /F1 10 Tf 1 0 0 1 50 780 Tm (Company Annual Report 2025) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 700 Tm (Page two body text) Tj ET\n"
        )
        p3 = (
            b"BT /F1 10 Tf 1 0 0 1 50 780 Tm (Company Annual Report 2025) Tj ET\n"
            b"BT /F1 10 Tf 1 0 0 1 50 700 Tm (Page three body text) Tj ET\n"
        )
        objects = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 >>"),
            (3, b"<< /Type /Page /Parent 2 0 R /Contents 6 0 R >>"),
            (4, b"<< /Type /Page /Parent 2 0 R /Contents 7 0 R >>"),
            (5, b"<< /Type /Page /Parent 2 0 R /Contents 8 0 R >>"),
            (6, _stream_obj(b"", p1)),
            (7, _stream_obj(b"", p2)),
            (8, _stream_obj(b"", p3)),
        ]
        pdf = self.dir / "headers_ctm.pdf"
        pdf.write_bytes(_build_pdf(objects))
        res = to_md_saf.convert_file(pdf)
        self.assertTrue(res.ok, res.error)
        md = res.output.read_text(encoding="utf-8")
        self.assertNotIn("Company Annual Report 2025", md)
        self.assertIn("Hello", md)
        self.assertIn("Page two body text", md)
        self.assertIn("Page three body text", md)


class TestCliAndIO(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_collisions_overwrite_unicode_paths_and_batch_partial(self) -> None:
        sub = self.dir / "Türkçe Klasör"
        sub.mkdir()
        docx = _make_docx(sub / "report.docx", "<w:p><w:r><w:t>From DOCX</w:t></w:r></w:p>")
        pdf_objs = [
            (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
            (2, b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
            (3, b"<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>"),
            (4, _stream_obj(b"", b"BT (From PDF) Tj ET")),
        ]
        pdf = sub / "report.pdf"
        pdf.write_bytes(_build_pdf(pdf_objs))
        bad = sub / "notes.txt"
        bad.write_text("unsupported", encoding="utf-8")

        rc = to_md_saf.main([str(docx), str(pdf), str(bad)])
        self.assertEqual(rc, 1)

        out1 = sub / "report.md"
        out2 = sub / "report_2.md"
        self.assertTrue(out1.exists())
        self.assertTrue(out2.exists())
        self.assertEqual(out1.read_bytes(), b"From DOCX\n")  # UTF-8 no BOM, LF
        self.assertEqual(out2.read_bytes(), b"From PDF\n")

        # --overwrite replaces report.md
        rc2 = to_md_saf.main(["--overwrite", str(pdf)])
        self.assertEqual(rc2, 0)
        self.assertEqual(out1.read_bytes(), b"From PDF\n")

    def test_cli_does_not_import_tkinter(self) -> None:
        docx = _make_docx(self.dir / "no_tk.docx", "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>")
        script = (
            "import sys, to_md_saf; "
            f"rc = to_md_saf.main([{str(docx)!r}]); "
            "assert rc == 0; "
            "assert 'tkinter' not in sys.modules"
        )
        proc = subprocess.run([sys.executable, "-c", script], cwd=Path(__file__).parent, capture_output=True, text=True)
        self.assertEqual(proc.returncode, 0, proc.stderr)


if __name__ == "__main__":
    unittest.main(verbosity=2)
