"""DOCX → UDF Converter.

Reads a .docx file and produces a proper .udf (ZIP + content.xml) with:
- Content buffer (all text in a CDATA block)
- Elements with startOffset/length references
- Paragraph formatting (alignment, indentation, line spacing)
- Text formatting (font, size, bold, italic, underline, color)
- Tables with cells
- Images as base64
- Header/footer support
- Page format from section properties
- Style definitions
"""
from __future__ import annotations

import base64
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import RGBColor

from ._log import logger

# ── helpers ─────────────────────────────────────────────────────────

def _alignment_to_udf(align) -> int:
    mapping = {
        WD_ALIGN_PARAGRAPH.LEFT: 0,
        WD_ALIGN_PARAGRAPH.CENTER: 1,
        WD_ALIGN_PARAGRAPH.RIGHT: 2,
        WD_ALIGN_PARAGRAPH.JUSTIFY: 3,
    }
    return mapping.get(align, 0)


def _color_to_int(color: RGBColor | None) -> int | None:
    if color is None:
        return None
    return (color[0] << 16) | (color[1] << 8) | color[2]


def _twips_to_points(length: float | None) -> float:
    """python-docx uzunluğu (Length = EMU tamsayısı) → punto. Ad tarihseldir: girdi twip değil EMU'dur
    (önceden 20'ye bölünüyordu; 36 pt girinti 22860 pt çıkıyordu)."""
    if length is None:
        return 0.0
    return round(length / 12700.0, 2)


def _line_spacing(value) -> float:
    """Satır aralığı: çarpan (1.5) olduğu gibi; kesin aralık (Length, EMU) 12 puntoya göre çarpana çevrilir."""
    from docx.shared import Length
    if value is None:
        return 1.2
    if isinstance(value, Length):
        return round(value.pt / 12.0, 2) or 1.2
    return float(value)


def _emu_to_points(emu: int | None) -> float:
    if emu is None:
        return 0.0
    return emu / 12700.0


def _resolve_font(run) -> str:
    """Get the font family from a run element."""
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is not None:
            return rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi")) or "Times New Roman"
    return "Times New Roman"


def _resolve_size(run) -> float:
    """Get font size in points."""
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        sz = rPr.find(qn("w:sz"))
        if sz is not None:
            try:
                return int(sz.get(qn("w:val"), "20")) / 2.0
            except (ValueError, TypeError):
                pass
    return 12.0


def _is_bold(run) -> bool:
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        b = rPr.find(qn("w:b"))
        if b is not None:
            val = b.get(qn("w:val"), "true")
            return val != "false" and val != "0"
    return False


def _is_italic(run) -> bool:
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        i = rPr.find(qn("w:i"))
        if i is not None:
            val = i.get(qn("w:val"), "true")
            return val != "false" and val != "0"
    return False


def _is_underline(run) -> bool:
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        u = rPr.find(qn("w:u"))
        if u is not None:
            val = u.get(qn("w:val"), "single")
            return val != "none" and val != ""
    return False


def _get_color(run) -> int | None:
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        color_elem = rPr.find(qn("w:color"))
        if color_elem is not None:
            hex_val = color_elem.get(qn("w:val"))
            if hex_val and len(hex_val) == 6:
                try:
                    r = int(hex_val[0:2], 16)
                    g = int(hex_val[2:4], 16)
                    b = int(hex_val[4:6], 16)
                    return (r << 16) | (g << 8) | b
                except ValueError:
                    pass
    return None


# ── main converter ───────────────────────────────────────────────────

def _heading_level(para) -> int:
    """Word başlık stili düzeyi (Heading 1 / Başlık 1 / Title → 1); başlık değilse 0. UDF'de başlık türü yok:
    başlık kalın ve büyük punto olarak taşınır."""
    try:
        ad = (para.style.name or "").strip().lower()
    except Exception:
        return 0
    if ad in ("title", "konu başlığı", "başlık"):
        return 1
    for on in ("heading ", "başlık "):
        if ad.startswith(on) and ad[len(on):].isdigit():
            return int(ad[len(on):])
    return 0


def docx_to_udf(docx_path: Path, udf_path: Path) -> bool:
    """Convert a .docx file to .udf format.

    Returns True on success.
    """
    docx_path, udf_path = Path(docx_path), Path(udf_path)
    try:
        document = Document(str(docx_path))
    except Exception as e:
        logger.error(f"DOCX yuklenemedi ({docx_path.name}): {e}")
        return False

    content_buffer: list[str] = []
    elements: list[str] = []
    current_offset = 0

    def newline_run(family: str = "Times New Roman", size: float = 12) -> str:
        """UYAP yapısı: her paragraf 1 karakterlik satır sonu run'ıyla biter (Doküman Editörü böyle yazar)."""
        nonlocal current_offset
        content_buffer.append("\n")
        elem = f'<content startOffset="{current_offset}" length="1" family="{escape(family)}" size="{size}" />'
        current_offset += 1
        return elem

    # ── process a single run ──
    def process_run(run, heading: int = 0) -> tuple[str, str]:
        nonlocal current_offset
        # <w:br/> python-docx'te "\n" olur; paragraf içinde satır sonu UYAP yapısını bozar → boşluk.
        text = run.text.replace("\r", " ").replace("\n", " ")
        if not text:
            return "", ""

        family = _resolve_font(run)
        size = _resolve_size(run)
        if heading:
            size = max(size, {1: 16, 2: 14}.get(heading, 13))
        bold = _is_bold(run) or bool(heading)
        italic = _is_italic(run)
        underline = _is_underline(run)
        color = _get_color(run)

        attrs = [
            f'family="{escape(family)}"',
            f'size="{size}"',
        ]
        if bold:
            attrs.append('bold="true"')
        if italic:
            attrs.append('italic="true"')
        if underline:
            attrs.append('underline="true"')
        if color is not None:
            attrs.append(f'foreground="{color}"')

        element = (
            f'<content startOffset="{current_offset}" '
            f'length="{len(text)}" {" ".join(attrs)} />'
        )
        content_buffer.append(text)
        current_offset += len(text)
        return text, element

    # ── process images in a run ──
    def process_run_images(run) -> str:
        nonlocal current_offset
        img_elements: list[str] = []
        for drawing in run._r.findall(qn("w:drawing")):
            blip = drawing.find(".//" + qn("a:blip"))
            if blip is not None:
                rId = blip.get(qn("r:embed"))
                if rId and rId in document.part.rels:
                    try:
                        img_part = document.part.rels[rId].target_part
                        img_bytes = img_part.blob
                        img_b64 = base64.b64encode(img_bytes).decode("utf-8")

                        # Get size from extent
                        extent = drawing.find(".//" + qn("wp:extent"))
                        width = _emu_to_points(int(extent.get("cx"))) if extent is not None else 100
                        height = _emu_to_points(int(extent.get("cy"))) if extent is not None else 100

                        placeholder = "\uFFFC"
                        content_buffer.append(placeholder)
                        img_elements.append(
                            f'<image family="Times New Roman" size="10" '
                            f'imageData="{img_b64}" '
                            f'startOffset="{current_offset}" length="1" '
                            f'width="{width}" height="{height}" />'
                        )
                        current_offset += 1
                    except Exception:
                        pass
        return "".join(img_elements)

    # ── process a paragraph ──
    def process_paragraph(para) -> str:
        nonlocal current_offset
        alignment = _alignment_to_udf(para.alignment)
        left_indent = _twips_to_points(para.paragraph_format.left_indent)
        right_indent = _twips_to_points(para.paragraph_format.right_indent)
        first_line = _twips_to_points(para.paragraph_format.first_line_indent)
        line_spacing = _line_spacing(para.paragraph_format.line_spacing)
        space_before = _twips_to_points(para.paragraph_format.space_before)
        space_after = _twips_to_points(para.paragraph_format.space_after)

        child_elems: list[str] = []
        text_parts: list[str] = []
        heading = _heading_level(para)
        last_family, last_size = "Times New Roman", 12
        for run in para.runs:
            # Check for images
            drawings = run._r.findall(qn("w:drawing"))
            if drawings:
                img_elements = process_run_images(run)
                if img_elements:
                    child_elems.append(img_elements)
            # Process text
            t, elem = process_run(run, heading)
            if t:
                text_parts.append(t)
                child_elems.append(elem)
                last_family, last_size = _resolve_font(run), _resolve_size(run)

        child_elems.append(newline_run(last_family, last_size))

        para_attrs = (
            f'Alignment="{alignment}" '
            f'LeftIndent="{left_indent}" '
            f'RightIndent="{right_indent}" '
            f'FirstLineIndent="{first_line}" '
            f'LineSpacing="{line_spacing}" '
            f'SpaceBefore="{space_before}" '
            f'SpaceAfter="{space_after}"'
        )
        return f"<paragraph {para_attrs}>{''.join(child_elems)}</paragraph>"

    # ── process a table ──
    def process_table(table) -> str:
        nonlocal current_offset
        # Get grid columns
        grid_cols = table._tbl.findall(".//" + qn("w:gridCol"))
        col_count = len(grid_cols) or 1
        col_widths = []
        for gc in grid_cols:
            w = gc.get(qn("w:w"), "0")
            col_widths.append(float(w))

        # Determine border style
        tbl_borders = table._tbl.find(qn("w:tblBorders"))
        border_type = "borderCell"
        if tbl_borders is not None:
            all_none = all(
                tbl_borders.find(qn(f"w:{b}")) is None
                or tbl_borders.find(qn(f"w:{b}")).get(qn("w:val"), "") in ("none", "nil", "0")
                for b in ("top", "left", "bottom", "right", "insideH", "insideV")
            )
            if all_none:
                border_type = "borderNone"

        # Calculate column spans as relative widths
        total_w = sum(col_widths) or 1
        col_spans = ",".join(str(int((w / total_w) * 300)) for w in col_widths)

        rows_out: list[str] = []
        for row_idx, row in enumerate(table.rows):
            cells_out: list[str] = []
            for cell in row.cells:
                cell_elems: list[str] = []
                for para in cell.paragraphs:
                    cell_elems.append(process_paragraph(para))
                # Ensure at least one paragraph
                if not cell_elems:
                    cell_elems.append(f'<paragraph Alignment="0">{newline_run()}</paragraph>')
                cells_out.append(f"<cell>{''.join(cell_elems)}</cell>")
            rows_out.append(
                f'<row rowName="row{row_idx + 1}" rowType="dataRow">'
                f'{"".join(cells_out)}</row>'
            )

        return (
            f'<table tableName="Tablo" columnCount="{col_count}" '
            f'columnSpans="{col_spans}" border="{border_type}">'
            f'{"".join(rows_out)}</table>'
        )

    # ── process document body ──
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxPara

    def process_block(container) -> None:
        for element in container:
            tag = element.tag
            if tag == qn("w:p"):
                elements.append(process_paragraph(DocxPara(element, document)))
            elif tag == qn("w:tbl"):
                elements.append(process_table(DocxTable(element, document)))
            elif tag == qn("w:sdt"):  # içerik denetimi (şablon alanları): içindeki bloklar da taşınır
                icerik = element.find(qn("w:sdtContent"))
                if icerik is not None:
                    process_block(icerik)

    process_block(document.element.body)

    # Ensure at least one element
    if not content_buffer:
        elements.append(f'<paragraph Alignment="0">{newline_run()}</paragraph>')

    # ── get section properties for page format ──
    left_margin = 42.5
    right_margin = 28.3
    top_margin = 14.2
    bottom_margin = 14.2
    orientation = "1"
    try:
        section = document.sections[0]
        left_margin = section.left_margin / 914400 * 72 if section.left_margin else 42.5
        right_margin = section.right_margin / 914400 * 72 if section.right_margin else 28.3
        top_margin = section.top_margin / 914400 * 72 if section.top_margin else 14.2
        bottom_margin = section.bottom_margin / 914400 * 72 if section.bottom_margin else 14.2
        orientation = "2" if section.orientation == 1 else "1"  # 1=portrait, 2=landscape in UDF
    except Exception:
        pass

    # ── build UDF XML ──
    # mediaSizeName sayıdır (1 = A4): "A4" yazılırsa editör NullPointerException ile belgeyi AÇMAZ (22.12.2026 ölçümü).
    udf_xml = f'''<?xml version="1.0" encoding="UTF-8" ?>
<template format_id="1.8">
<content><![CDATA[{"".join(content_buffer)}]]></content>
<properties>
<pageFormat mediaSizeName="1"
  leftMargin="{left_margin}" rightMargin="{right_margin}"
  topMargin="{top_margin}" bottomMargin="{bottom_margin}"
  paperOrientation="{orientation}"
  headerFOffset="20.0" footerFOffset="20.0" />
</properties>
<elements resolver="hvl-default">
{"".join(elements)}
</elements>
<styles>
<style name="default" description="Gecerli" family="Dialog" size="12"
  bold="false" italic="false" foreground="-13421773" />
<style name="hvl-default" family="Times New Roman" size="12" description="Govde" />
</styles>
</template>'''
    # Stil sarmalayıcısı UYAP biçiminde <styles>.
    # CDATA sonlandırıcısı metinde varsa XML bozulur: üretim reddedilir.
    if "]]>" in "".join(content_buffer):
        logger.error("DOCX metninde ']]>' var; UDF üretilemez (CDATA bozulur)")
        return False

    # ── write UDF (ZIP) ──
    try:
        with zipfile.ZipFile(udf_path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("content.xml", udf_xml.encode("utf-8"))
        logger.info(f"DOCX to UDF basarili: {docx_path.name} -> {udf_path.name}")
        return True
    except Exception as e:
        logger.error(f"UDF ZIP yazma hatasi: {e}")
        return False
