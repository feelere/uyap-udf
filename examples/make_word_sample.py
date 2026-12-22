"""Uydurma metinli örnek Word dosyası üretir / builds a FICTITIOUS sample Word file.

    python examples/make_word_sample.py       # -> examples/ilk_dilekce.docx
"""
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as HIZA
from docx.shared import Pt, RGBColor

HEDEF = Path(__file__).with_name("ilk_dilekce.docx")


def uret(hedef: Path) -> Path:
    d = Document()
    d.core_properties.author = "uyap-udf"
    govde, baslik = d.styles["Normal"], d.styles["Heading 1"]
    govde.font.name, govde.font.size = "Times New Roman", Pt(12)
    govde.paragraph_format.space_after = Pt(6)
    baslik.font.size, baslik.font.color.rgb = Pt(13), RGBColor(0, 0, 0)
    baslik.paragraph_format.alignment = HIZA.CENTER
    d.add_heading("ÖRNEK 1. ASLİYE HUKUK MAHKEMESİ’NE", 1)
    t = d.add_table(rows=2, cols=2, style="Table Grid")
    for satir, (a, b) in zip(t.rows, (("DAVACI", "Deneme Örnekoğlu (uydurma kişi)"), ("KONU", "Örnek dilekçedir.")), strict=True):
        satir.cells[0].text, satir.cells[1].text = a, b
    d.add_heading("AÇIKLAMALAR", 1)
    for m in ("Bu metin uydurmadır; hiçbir kişi, kurum ya da dava ile ilgisi yoktur.", "Liste numaraları UDF’e metin olarak geçer."):
        d.add_paragraph(m, style="List Number")
    d.add_heading("SONUÇ VE İSTEM", 1)
    d.add_paragraph("Davanın kabulüne karar verilmesini saygılarımla arz ve talep ederim.").alignment = HIZA.JUSTIFY
    d.save(str(hedef))
    return hedef


if __name__ == "__main__":
    print(uret(HEDEF))
