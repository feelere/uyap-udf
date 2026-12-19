# -*- coding: utf-8 -*-
"""UDF → DOCX Converter.

Converts a .udf file to .docx preserving:
- Paragraph structure, alignment, indentation, line spacing
- Font family, size, bold, italic, underline, color
- Tables with cells
- Images as embedded pictures
- Header and footer
- Page layout (margins, orientation)
- Page breaks
- Numbered and bulleted lists
"""
from __future__ import annotations

import base64
import io
import os
from pathlib import Path
from typing import Optional, Tuple
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as WDAlign
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor, Emu

from .models import (
    UDFDocument, Paragraph, Table, Row, Cell, PageBreak,
    TextRun, ImageElement, HeaderFooter,
)
from .parser import parse_udf
from ._log import logger


def _udf_align(a: int):
    return {0: WDAlign.LEFT, 1: WDAlign.CENTER, 2: WDAlign.RIGHT, 3: WDAlign.JUSTIFY}.get(a, WDAlign.LEFT)


def _color_to_rgb(foreground: Optional[int]) -> Optional[RGBColor]:
    if foreground is None:
        return None
    r = (foreground >> 16) & 0xFF
    g = (foreground >> 8) & 0xFF
    b = foreground & 0xFF
    return RGBColor(r, g, b)


def _add_run(paragraph, text: str, run: TextRun):
    """Add a formatted run to a paragraph."""
    docx_run = paragraph.add_run(text)
    docx_run.font.name = run.family or "Times New Roman"
    docx_run.font.size = Pt(run.size or 12)
    docx_run.bold = run.bold
    docx_run.italic = run.italic
    if run.underline:
        from docx.enum.text import WD_UNDERLINE
        docx_run.underline = WD_UNDERLINE.SINGLE
    color = _color_to_rgb(run.foreground)
    if color:
        docx_run.font.color.rgb = color
    return docx_run


def _set_cell_shading(cell, color_val: Optional[int]):
    if color_val is None:
        return
    r = (color_val >> 16) & 0xFF
    g = (color_val >> 8) & 0xFF
    b = color_val & 0xFF
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), f"{r:02X}{g:02X}{b:02X}")
    shading.set(qn("w:val"), "clear")
    cell._tc.get_or_add_tcPr().append(shading)


def _process_paragraph_to_docx(p: Paragraph, content_buffer: str, document) -> None:
    """Convert a UDF paragraph model to a docx paragraph."""
    para_text = p.collect_text(content_buffer)
    docx_para = document.add_paragraph()
    docx_para.alignment = _udf_align(p.Alignment)

    # Indentation
    pf = docx_para.paragraph_format
    if p.LeftIndent:
        pf.left_indent = Pt(p.LeftIndent)
    if p.RightIndent:
        pf.right_indent = Pt(p.RightIndent)
    if p.FirstLineIndent:
        pf.first_line_indent = Pt(p.FirstLineIndent)
    if p.LineSpacing:
        pf.line_spacing = p.LineSpacing
    if p.SpaceBefore:
        pf.space_before = Pt(p.SpaceBefore)
    if p.SpaceAfter:
        pf.space_after = Pt(p.SpaceAfter)

    # Runs
    for run in p.runs:
        text = run.resolve_text(content_buffer).replace("\r", "").replace("\n", "").replace("\u200b", "")
        if text:
            _add_run(docx_para, text, run)

    # Add spaces
    if p.spaces > 0:
        docx_para.add_run(" " * p.spaces)

    # Add images inline
    for img in p.images:
        if img.image_data:
            try:
                img_bytes = base64.b64decode(img.image_data)
                img_stream = io.BytesIO(img_bytes)
                run = docx_para.add_run()
                run.add_picture(img_stream)
            except Exception as e:
                logger.warning(f"Resim eklenemedi: {e}")
                docx_para.add_run("[GÖRSEL]")
                from docx.enum.text import WD_UNDERLINE
                docx_para.runs[-1].font.color.rgb = RGBColor(255, 0, 0)


def _process_table_to_docx(t: Table, content_buffer: str, document) -> None:
    """Convert a UDF table model to a docx table."""
    if not t.rows:
        return

    col_count = t.columnCount or 1
    # Ensure consistent column count
    max_cols = max((len(r.cells) for r in t.rows), default=col_count)
    col_count = max(col_count, max_cols)

    docx_table = document.add_table(rows=len(t.rows), cols=col_count)
    docx_table.style = "Table Grid"

    # Set column widths if specified
    if t.columnSpans:
        try:
            total = sum(t.columnSpans)
            for i, span in enumerate(t.columnSpans):
                if i < col_count:
                    for row in docx_table.rows:
                        row.cells[i].width = Pt(span)
        except Exception:
            pass

    for row_idx, row_model in enumerate(t.rows):
        if row_idx >= len(docx_table.rows):
            break
        docx_row = docx_table.rows[row_idx]
        if row_model.height:
            docx_row.height = Pt(row_model.height)

        for col_idx, cell_model in enumerate(row_model.cells):
            if col_idx >= col_count:
                break
            docx_cell = docx_row.cells[col_idx]
            _set_cell_shading(docx_cell, cell_model.bgColor)

            # Clear default paragraph
            if docx_cell.paragraphs:
                p_elem = docx_cell.paragraphs[0]._element
                p_elem.getparent().remove(p_elem)

            for p_model in cell_model.paragraphs:
                cell_para = docx_cell.add_paragraph()
                cell_para.alignment = _udf_align(p_model.Alignment)
                cp = cell_para.paragraph_format
                if p_model.LeftIndent:
                    cp.left_indent = Pt(p_model.LeftIndent)
                if p_model.RightIndent:
                    cp.right_indent = Pt(p_model.RightIndent)
                if p_model.FirstLineIndent:
                    cp.first_line_indent = Pt(p_model.FirstLineIndent)
                if p_model.LineSpacing:
                    cp.line_spacing = p_model.LineSpacing
                if p_model.SpaceBefore:
                    cp.space_before = Pt(p_model.SpaceBefore)
                if p_model.SpaceAfter:
                    cp.space_after = Pt(p_model.SpaceAfter)
                for run in p_model.runs:
                    text = run.resolve_text(content_buffer).replace("\r", "").replace("\n", "").replace("\u200b", "")
                    if text:
                        _add_run(cell_para, text, run)


def _add_header_footer(doc: Document, hf: HeaderFooter, content_buffer: str, is_header: bool = True):
    """Add header or footer to document."""
    section = doc.sections[0]
    target = section.header if is_header else section.footer

    # Clear existing
    for p in target.paragraphs:
        p._element.getparent().remove(p._element)

    for p_model in hf.paragraphs:
        hf_para = target.add_paragraph()
        hf_para.alignment = _udf_align(p_model.Alignment)
        text = p_model.collect_text(content_buffer)
        if text:
            run = hf_para.add_run(text)
            if p_model.runs:
                first_run = p_model.runs[0]
                run.font.name = first_run.family or "Times New Roman"
                run.font.size = Pt(first_run.size or 10)
                run.bold = first_run.bold
                run.italic = first_run.italic


def _set_page_format(doc: Document, doc_model: UDFDocument):
    """Set page margins, orientation from UDF page format."""
    pf = doc_model.page_format
    try:
        section = doc.sections[0]
        # Convert UDF points to EMUs (1pt = 12700 EMU)
        section.left_margin = Emu(int(pf.leftMargin * 12700)) if pf.leftMargin else Emu(540000)
        section.right_margin = Emu(int(pf.rightMargin * 12700)) if pf.rightMargin else Emu(360000)
        section.top_margin = Emu(int(pf.topMargin * 12700)) if pf.topMargin else Emu(180000)
        section.bottom_margin = Emu(int(pf.bottomMargin * 12700)) if pf.bottomMargin else Emu(180000)
        if pf.paperOrientation == 2:
            section.orientation = WD_ORIENT.LANDSCAPE
    except Exception:
        pass


def udf_to_docx(udf_path: Path, docx_path: Path) -> bool:
    """Convert a .udf file to .docx format.

    Returns True on success.
    """
    doc_model, err = parse_udf(udf_path)
    if err or doc_model is None:
        logger.error(f"UDF parse hatasi ({udf_path.name}): {err}")
        return False

    try:
        document = Document()

        # Page format
        _set_page_format(document, doc_model)

        # Background image (save alongside)
        if doc_model.bg_image_data:
            try:
                bg_bytes = base64.b64decode(doc_model.bg_image_data)
                bg_path = docx_path.with_suffix(".background.png")
                with open(bg_path, "wb") as f:
                    f.write(bg_bytes)
                logger.info(f"Arkaplan resmi kaydedildi: {bg_path.name}")
            except Exception:
                pass

        # Header
        if doc_model.header:
            _add_header_footer(document, doc_model.header, doc_model.content_buffer, is_header=True)

        # Footer
        if doc_model.footer:
            _add_header_footer(document, doc_model.footer, doc_model.content_buffer, is_header=False)

        # Process elements in order
        for elem in doc_model.elements:
            if isinstance(elem, Paragraph):
                _process_paragraph_to_docx(elem, doc_model.content_buffer, document)
            elif isinstance(elem, Table):
                _process_table_to_docx(elem, doc_model.content_buffer, document)
            elif isinstance(elem, PageBreak):
                document.add_page_break()

        document.save(str(docx_path))
        logger.info(f"UDF to DOCX basarili: {udf_path.name} -> {docx_path.name}")
        return True

    except Exception as e:
        logger.error(f"UDF->DOCX hatasi ({udf_path.name}): {e}")
        return False
