"""Dönüşüm hatalarına karşı gerileme testleri (yalnız uydurma, sentetik metin).

Regression tests for conversion bugs (synthetic, made-up text only):
- DOCX → UDF used to emit paragraphs without the trailing line-break run (strict validation failed),
- Word headings lost their emphasis,
- UDF → DOCX leaked the paragraph "\\n" into every paragraph,
- UDF → Markdown emitted a blank header row for tables and broke bold markers around line breaks.
"""
from pathlib import Path

import pytest

import uyap_udf as U
from uyap_udf.writer import IKI_YANA, ORTA, Paragraf, Parca

docx = pytest.importorskip("docx")

TURKCE = "Çağrı Şükrü Işıl İĞÜŞÖÇ ığüşöç âîû “tırnak” ’kesme’ — €"


def _ornek_docx(yol: Path) -> Path:
    d = docx.Document()
    d.add_heading("ÖRNEK İSTİNAF BAŞVURU DİLEKÇESİ", level=1)
    d.add_paragraph(TURKCE)
    p = d.add_paragraph("Satır bir")
    p.add_run().add_break()          # <w:br/> paragraf içi satır sonu
    p.add_run("satır iki")
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "Taraf", "Ad Soyad"
    t.cell(1, 0).text, t.cell(1, 1).text = "Davacı", "Deneme Örnekoğlu"
    d.add_paragraph("")
    d.add_paragraph("Son paragraf")
    d.save(str(yol))
    return yol


def test_docx_to_udf_passes_strict_validation(tmp_path: Path):
    udf = tmp_path / "a.udf"
    assert U.from_docx(_ornek_docx(tmp_path / "a.docx"), udf)
    r = U.validate(udf, siki=True)
    assert r.gecerli, r.hatalar


def test_docx_to_udf_keeps_turkish_text_table_and_heading(tmp_path: Path):
    udf = tmp_path / "a.udf"
    U.from_docx(_ornek_docx(tmp_path / "a.docx"), udf)
    doc, err = U.parse(udf)
    assert err is None
    metin = U.to_plain_text(doc)
    assert TURKCE in metin and "Deneme Örnekoğlu" in metin and "Satır bir\nsatır iki" in metin
    tablolar = [e for e in doc.elements if isinstance(e, U.Table)]
    assert len(tablolar) == 1 and tablolar[0].columnCount == 2
    baslik = doc.elements[0]
    assert all(r.bold for r in baslik.runs if r.length > 1)
    assert {(r.size, r.bold) for r in baslik.runs if r.length > 1} == {(14, True)}, "Heading 1 stilinin kendi biçimi"


def test_udf_to_docx_has_no_stray_newlines(tmp_path: Path):
    udf = U.write([Paragraf.duz("Birinci ğüş"), Paragraf.duz(""), Paragraf.duz("İkinci ÇÖİ")], tmp_path / "s.udf")
    assert U.to_docx(udf, tmp_path / "s.docx")
    metinler = [p.text for p in docx.Document(str(tmp_path / "s.docx")).paragraphs]
    assert metinler == ["Birinci ğüş", "", "İkinci ÇÖİ"]


def test_docx_udf_docx_roundtrip_preserves_turkish(tmp_path: Path):
    udf, geri = tmp_path / "a.udf", tmp_path / "geri.docx"
    U.from_docx(_ornek_docx(tmp_path / "a.docx"), udf)
    assert U.to_docx(udf, geri)
    d = docx.Document(str(geri))
    assert TURKCE in [p.text for p in d.paragraphs]
    assert d.tables[0].cell(1, 1).text == "Deneme Örnekoğlu"


def test_markdown_table_uses_first_row_as_header(tmp_path: Path):
    udf = tmp_path / "a.udf"
    U.from_docx(_ornek_docx(tmp_path / "a.docx"), udf)
    md = U.to_markdown(udf)
    assert "| Taraf | Ad Soyad |\n| --- | --- |\n| Davacı | Deneme Örnekoğlu |" in md
    assert "|   |" not in md


def test_markdown_bold_markers_wrap_text_not_newlines(tmp_path: Path):
    ps = [Paragraf([Parca("DAVACI", kalin=True), Parca("\t: Deneme Örnekoğlu")]),
          Paragraf.duz("ÖRNEK MAHKEMESİ'NE", ORTA, kalin=True),
          Paragraf([Parca("Vurgu", italik=True), Parca(" ve "), Parca("kalın", kalin=True)], IKI_YANA)]
    md = U.to_markdown(U.write(ps, tmp_path / "m.udf"))
    assert "**DAVACI**" in md and "*Vurgu* ve **kalın**" in md
    assert '<div align="center">\n\n**ÖRNEK MAHKEMESİ’NE**\n\n</div>' in md
    assert "\n**" not in md.replace("\n\n**", "") and "**\n" not in md.replace("**\n\n", "")


def test_pdf_keeps_turkish_glyphs(tmp_path: Path):
    pytest.importorskip("reportlab")
    pypdf = pytest.importorskip("pypdf")
    from uyap_udf.render import font_adi
    if font_adi("Times New Roman", False, False).startswith("Helvetica"):
        pytest.skip("no TrueType font with Turkish glyphs installed (install fonts-liberation)")
    udf = U.write([Paragraf.duz(TURKCE)], tmp_path / "p.udf")
    U.to_pdf(udf, tmp_path / "p.pdf")
    metin = pypdf.PdfReader(str(tmp_path / "p.pdf")).pages[0].extract_text()
    for harf in "ğşıİĞŞ":
        assert harf in metin


def test_cli_roundtrip(tmp_path: Path, capsys):
    from uyap_udf.cli import main
    kaynak = tmp_path / "girdi.txt"
    kaynak.write_text("ÖRNEK BAŞLIK\n\n\tGövde: ğüşıöç\n", encoding="utf-8")
    assert main(["from-text", str(kaynak), str(tmp_path / "c.udf")]) == 0
    assert main(["check", "--strict", str(tmp_path / "c.udf")]) == 0
    capsys.readouterr()
    assert main(["text", str(tmp_path / "c.udf")]) == 0
    assert capsys.readouterr().out == "ÖRNEK BAŞLIK\n\n\tGövde: ğüşıöç\n"
    (tmp_path / "bozuk.udf").write_bytes(b"zip degil")
    assert main(["check", str(tmp_path / "bozuk.udf")]) == 1


def test_docx_content_controls_are_not_dropped(tmp_path: Path):
    """Word içerik denetimi (w:sdt) içindeki paragraf UDF'ye taşınmalı (şablonlarda yaygın)."""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    d = docx.Document()
    d.add_paragraph("Önce")
    sdt = parse_xml(f'<w:sdt {nsdecls("w")}><w:sdtContent><w:p><w:r><w:t>Alan içi ğüş</w:t></w:r></w:p>'
                    '</w:sdtContent></w:sdt>')
    d.element.body.insert(1, sdt)
    d.save(str(tmp_path / "s.docx"))
    assert U.from_docx(tmp_path / "s.docx", tmp_path / "s.udf")
    doc, _ = U.parse(tmp_path / "s.udf")
    assert U.to_plain_text(doc).split("\n")[:2] == ["Önce", "Alan içi ğüş"]


def test_from_docx_page_size_is_numeric(tmp_path):
    """UYAP editörü mediaSizeName="A4" yazılmış belgeyi açmaz (NullPointerException); sayı olmalı."""
    docx = pytest.importorskip("docx")
    import zipfile

    import uyap_udf as U
    d = docx.Document()
    d.add_paragraph("Örnek")
    d.save(str(tmp_path / "a.docx"))
    assert U.from_docx(tmp_path / "a.docx", tmp_path / "a.udf")
    xml = zipfile.ZipFile(tmp_path / "a.udf").read("content.xml")
    assert b'mediaSizeName="1"' in xml and U.validate(tmp_path / "a.udf").gecerli
    with zipfile.ZipFile(tmp_path / "b.udf", "w") as z:
        z.writestr("content.xml", xml.replace(b'mediaSizeName="1"', b'mediaSizeName="A4"'))
    assert any("mediaSizeName" in h for h in U.validate(tmp_path / "b.udf").hatalar)


def test_first_steps_guide_files_and_errors(tmp_path: Path, capsys):
    """docs/ILK_ADIM.md'deki komutlar: örnek metin ve Word dosyası sıkı geçerli UDF verir; hatalar tek satırdır."""
    from uyap_udf.cli import main
    ornek = Path(__file__).resolve().parents[1] / "examples"
    a, b = str(tmp_path / "ilk.udf"), str(tmp_path / "word.udf")
    assert main(["from-text", "--markup", str(ornek / "ilk_dilekce.txt"), a]) == 0
    assert main(["from-docx", str(ornek / "ilk_dilekce.docx"), b]) == 0
    assert main(["check", "--strict", a, b]) == 0
    capsys.readouterr()
    assert main(["from-text", str(ornek / "ilk_dilekce.txt"), a]) == 1, "var olan hedefin üstüne yazılmaz"
    assert main(["from-text", str(tmp_path / "yok.txt"), str(tmp_path / "c.udf")]) == 1
    assert capsys.readouterr().err.count("HATA/ERROR") == 2
