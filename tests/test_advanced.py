# -*- coding: utf-8 -*-
"""Advanced tests: complex UDF structure parsing, validation, PDF/TXT generation."""
import shutil
import tempfile
import zipfile
from pathlib import Path

import pytest

from uyap_udf.models import Paragraph, Table, PageBreak
from uyap_udf.parser import parse_udf, validate_udf_structure, udf_content_to_plain_text


@pytest.fixture
def tmp():
    d = Path(tempfile.mkdtemp())
    yield d
    shutil.rmtree(d)


@pytest.fixture
def complex_udf(tmp):
    """Create a UDF with full structure: header, footer, paragraphs, table, page-break, styles."""
    content = (
        "Bu bir baslik metnidir."
        "Tablo icerik."
        "Hucre 1Hucre 2Hucre 3"
        "Footer metni"
    )
    xml = f'''<?xml version="1.0" encoding="UTF-8" ?>
<template format_id="1.8">
<content><![CDATA[{content}]]></content>
<properties>
<pageFormat mediaSizeName="A4" leftMargin="42.5" rightMargin="28.3"
  topMargin="14.2" bottomMargin="14.2" paperOrientation="1" />
</properties>
<elements resolver="hvl-default">
<header>
<paragraph Alignment="1">
<content startOffset="0" length="22" family="Times New Roman" size="12" bold="true" />
</paragraph>
</header>
<paragraph Alignment="1" LineSpacing="1.5">
<content startOffset="0" length="22" family="Arial" size="14" bold="true" />
</paragraph>
<table tableName="Test" columnCount="3" columnSpans="100,100,100" border="borderCell">
<row>
<cell><paragraph Alignment="0"><content startOffset="22" length="13" /></paragraph></cell>
<cell><paragraph><content startOffset="35" length="7" /></paragraph></cell>
<cell><paragraph><content startOffset="42" length="7" /></paragraph></cell>
</row>
</table>
<page-break />
<paragraph Alignment="3" LeftIndent="36.0">
<content startOffset="49" length="12" family="Times New Roman" size="10" italic="true" />
</paragraph>
<footer>
<paragraph Alignment="2"><content startOffset="49" length="12" size="9" /></paragraph>
</footer>
</elements>
<styles>
<style name="default" family="Dialog" size="12" />
<style name="hvl-default" family="Times New Roman" size="12" />
</styles>
</template>'''
    path = tmp / "complex.udf"
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("content.xml", xml.encode("utf-8"))
    return path


class TestComplexUDFParsing:
    def test_parse_full_structure(self, complex_udf):
        doc, err = parse_udf(complex_udf)
        assert doc is not None, f"Parse failed: {err}"
        assert len(doc.content_buffer) > 0
        assert len(doc.elements) >= 3

        types = [type(e).__name__ for e in doc.elements]
        assert "Paragraph" in types
        assert "Table" in types
        assert "PageBreak" in types

    def test_header_footer(self, complex_udf):
        doc, err = parse_udf(complex_udf)
        assert doc is not None
        assert doc.header is not None, "Header not parsed"
        assert doc.footer is not None, "Footer not parsed"
        assert len(doc.header.paragraphs) == 1
        assert len(doc.footer.paragraphs) == 1

    def test_styles(self, complex_udf):
        doc, err = parse_udf(complex_udf)
        assert doc is not None
        assert len(doc.styles) >= 1
        assert doc.styles[0].name == "default"

    def test_page_format(self, complex_udf):
        doc, err = parse_udf(complex_udf)
        assert doc is not None
        assert doc.page_format.leftMargin == 42.5
        assert doc.page_format.rightMargin == 28.3
        assert doc.page_format.paperOrientation == 1

    def test_table_content(self, complex_udf):
        doc, err = parse_udf(complex_udf)
        assert doc is not None
        tables = [e for e in doc.elements if isinstance(e, Table)]
        assert len(tables) == 1
        tbl = tables[0]
        assert tbl.columnCount == 3
        assert len(tbl.rows) == 1
        assert len(tbl.rows[0].cells) == 3
        cell_text = tbl.rows[0].cells[0].paragraphs[0].collect_text(doc.content_buffer)
        assert "Tablo icerik" in cell_text

    def test_plain_text_output(self, complex_udf):
        doc, err = parse_udf(complex_udf)
        assert doc is not None
        plain = udf_content_to_plain_text(doc)
        assert "baslik" in plain
        assert "Tablo icerik" in plain
        assert "PAGE BREAK" in plain

    def test_validation_no_errors(self, complex_udf):
        doc, err = parse_udf(complex_udf)
        assert doc is not None
        errors, warnings = validate_udf_structure(doc)
        assert len(errors) == 0, f"Validation errors: {errors}"

    def test_udf_to_pdf(self, complex_udf, tmp):
        pytest.importorskip("reportlab")
        from uyap_udf import to_pdf
        hedef = tmp / "out.pdf"
        to_pdf(complex_udf, hedef)
        assert hedef.read_bytes()[:5] == b"%PDF-" and hedef.stat().st_size > 100

    def test_invalid_udf(self, tmp):
        invalid = tmp / "invalid.udf"
        invalid.write_text("not a zip file")
        doc, err = parse_udf(invalid)
        assert doc is None and err


class TestDocxRoundtrip:
    def test_docx_to_udf(self, tmp):
        from uyap_udf.docx_import import docx_to_udf
        from docx import Document

        doc = Document()
        doc.add_heading("Test", level=1)
        doc.add_paragraph("Merhaba dunya")
        table = doc.add_table(rows=2, cols=2)
        table.style = "Table Grid"
        table.cell(0, 0).text = "A1"
        table.cell(0, 1).text = "B1"

        docx_path = tmp / "test.docx"
        doc.save(str(docx_path))

        udf_path = tmp / "test.udf"
        result = docx_to_udf(docx_path, udf_path)
        assert result, "DOCX->UDF failed"

        doc_model, err = parse_udf(udf_path)
        assert doc_model is not None
        assert len(doc_model.elements) > 0

    def test_udf_to_docx(self, complex_udf, tmp):
        from uyap_udf.docx_export import udf_to_docx

        docx_path = tmp / "output.docx"
        result = udf_to_docx(complex_udf, docx_path)
        assert result, "UDF->DOCX failed"
        assert docx_path.exists()
        assert docx_path.stat().st_size > 1000

    def test_markdown_conversion(self, complex_udf):
        from uyap_udf.markdown import udf_to_markdown

        md = udf_to_markdown(complex_udf)
        assert md is not None
        assert len(md) > 10

    def test_roundtrip(self, tmp):
        from uyap_udf.docx_import import docx_to_udf
        from uyap_udf.docx_export import udf_to_docx
        from docx import Document

        doc = Document()
        p = doc.add_paragraph("Roundtrip test")
        p.add_run(" bold").bold = True
        p.add_run(" italic").italic = True
        docx_path = tmp / "source.docx"
        doc.save(str(docx_path))

        udf_path = tmp / "roundtrip.udf"
        docx2_path = tmp / "roundtrip.docx"

        assert docx_to_udf(docx_path, udf_path), "DOCX->UDF failed"
        assert udf_to_docx(udf_path, docx2_path), "UDF->DOCX failed"

        doc2 = Document(str(docx2_path))
        texts = [p.text for p in doc2.paragraphs]
        combined = " ".join(texts)
        assert "Roundtrip" in combined
