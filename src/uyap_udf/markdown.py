"""UDF → Markdown Converter.

Converts a .udf file to Markdown, preserving:
- Paragraph structure with alignment
- Bold/italic text
- Tables
- Headings (based on font size / style)
- Images as placeholders
- Page breaks as HR
"""
from __future__ import annotations

from pathlib import Path

from ._log import logger
from .models import PageBreak, Paragraph, Table
from .parser import parse_udf


def _isaretle(t: str, run) -> str:
    """Run metnini kalın/italik işaretiyle sarar; satır sonu ve kenar boşlukları işaretin dışında kalır
    (\"**metin\\n**\" ya da \"** metin**\" geçersiz Markdown'dır)."""
    t = t.replace("\r", "").replace("\n", " ").replace("\u200b", "")
    govde = t.strip()
    if not govde:
        return t
    if run.bold and run.italic:
        isaret = "***"
    elif run.bold:
        isaret = "**"
    elif run.italic:
        isaret = "*"
    else:
        return t
    bas = t[:len(t) - len(t.lstrip())]
    son = t[len(t.rstrip()):]
    return f"{bas}{isaret}{govde}{isaret}{son}"


def _satir_metni(p: Paragraph, content_buffer: str) -> str:
    parts = [_isaretle(run.resolve_text(content_buffer), run) for run in p.runs]
    metin = "".join(parts).strip()
    # Bitişik aynı işaretleri birleştir: "**A****B**" → "**AB**"
    for isaret in ("***", "**"):
        metin = metin.replace(isaret + isaret, "")
    return f"{p.isaret} {metin}" if p.isaret else metin


def _para_to_md(p: Paragraph, content_buffer: str, indent: int = 0, hucre: bool = False) -> str:
    text = _satir_metni(p, content_buffer)
    for _ in p.images:
        text += " ![görsel/image]" if hucre else "\n\n![görsel/image]"
    if not text:
        return ""
    if hucre:
        return text.replace("|", "\\|")
    text = ("  " * indent) + text
    # Yalnız orta ve sağa hizalama korunur; iki yana yaslı (3) dilekçe gövdesinin varsayılanıdır, gürültü olur.
    if p.Alignment == 1:
        return f'<div align="center">\n\n{text}\n\n</div>'
    if p.Alignment == 2:
        return f'<div align="right">\n\n{text}\n\n</div>'
    return text


def _table_to_md(t: Table, content_buffer: str) -> str:
    if not t.rows:
        return ""
    col_count = max((len(r.cells) for r in t.rows), default=t.columnCount) or 1
    satirlar = []
    for row in t.rows:
        cells = []
        for cell in row.cells:
            parcalar = [x for x in (_para_to_md(p, content_buffer, hucre=True) for p in cell.paragraphs) if x]
            cells.append("<br>".join(parcalar))
        cells += [""] * (col_count - len(cells))
        satirlar.append("| " + " | ".join(cells) + " |")
    # İlk satır başlık satırıdır (UDF'de ayrı başlık türü yok; dilekçe tablolarında ilk satır başlık olur).
    return "\n".join([satirlar[0], "| " + " | ".join(["---"] * col_count) + " |"] + satirlar[1:])


def udf_to_markdown(udf_path: Path) -> str:
    """Convert a .udf file to Markdown string."""
    udf_path = Path(udf_path)
    doc, err = parse_udf(udf_path)
    if err or doc is None:
        logger.error(f"UDF parse hatasi ({udf_path.name}): {err}")
        return f"*UDF parse hatasi: {err}*"

    lines = []

    # Header
    if doc.header:
        for p in doc.header.paragraphs:
            t = _para_to_md(p, doc.content_buffer, hucre=True)
            if t:
                lines.append(f"*{t}*")
        if doc.header.paragraphs:
            lines.append("---")

    # Elements
    for elem in doc.elements:
        if isinstance(elem, Paragraph):
            t = _para_to_md(elem, doc.content_buffer)
            if t:
                lines.append(t)
                lines.append("")
        elif isinstance(elem, Table):
            md_table = _table_to_md(elem, doc.content_buffer)
            if md_table:
                lines.append(md_table)
                lines.append("")
        elif isinstance(elem, PageBreak):
            lines.append("\n---\n")

    # Footer
    if doc.footer:
        lines.append("---")
        for p in doc.footer.paragraphs:
            t = _para_to_md(p, doc.content_buffer, hucre=True)
            if t:
                lines.append(f"_{t}_")

    return "\n".join(lines).strip()
