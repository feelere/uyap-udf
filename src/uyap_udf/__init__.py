"""uyap_udf — UYAP UDF belge biçimi için okuma, yazma, doğrulama ve dönüştürme.

Read, write, validate and convert UYAP UDF documents (the ZIP + content.xml format used by
Turkey's national judiciary network, UYAP Doküman Editörü).
"""
from .models import (Cell, HeaderFooter, ImageElement, PageBreak, PageFormat, Paragraph, Row, StyleDef, Table,
                     TextRun, UDFDocument)
from .parser import parse_udf, udf_content_to_plain_text, validate_udf_structure
from .checker import DogrulamaSonucu, udf_dogrula
from .writer import (IKI_YANA, ORTA, SAG, SOL, Paragraf, Parca, UdfYazimHatasi, content_xml_uret, kesme_birlestir,
                     metinden_paragraflar, udf_yaz)

__version__ = "0.1.0"

# English aliases
parse = parse_udf
to_plain_text = udf_content_to_plain_text
validate = udf_dogrula
write = udf_yaz
Run = Parca
Para = Paragraf
UDFWriteError = UdfYazimHatasi


def to_pdf(udf_path, pdf_path) -> None:
    """UDF → PDF (ReportLab). Requires the ``pdf`` extra."""
    from pathlib import Path
    from .render import udf_pdf_olustur
    doc, err = parse_udf(Path(udf_path))
    if err or doc is None:
        raise ValueError(err or "UDF okunamadı / could not parse UDF")
    udf_pdf_olustur(doc, Path(pdf_path))


def to_docx(udf_path, docx_path) -> bool:
    """UDF → DOCX (python-docx). Requires the ``docx`` extra."""
    from .docx_export import udf_to_docx
    return udf_to_docx(udf_path, docx_path)


def from_docx(docx_path, udf_path) -> bool:
    """DOCX → UDF (python-docx). Requires the ``docx`` extra."""
    from .docx_import import docx_to_udf
    return docx_to_udf(docx_path, udf_path)


def to_markdown(udf_path) -> str:
    """UDF → Markdown."""
    from .markdown import udf_to_markdown
    return udf_to_markdown(udf_path)


__all__ = [n for n in dir() if not n.startswith("_")]
