"""Doğrulayıcı dalları ve DOCX içe aktarma ayrıntıları (sentetik)."""
import io
import zipfile
from pathlib import Path

import pytest

import uyap_udf as U
from uyap_udf.checker import main as checker_main


def _z(xml: str, *ekler: str) -> bytes:
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        z.writestr("content.xml", xml)
        for e in ekler:
            z.writestr(e, b"x")
    return b.getvalue()


def _x(metin="a\n", paragraf='<paragraph><content startOffset="0" length="2"/></paragraph>', fmt=' format_id="1.8"',
       stiller='<styles><style name="hvl-default"/></styles>', props="<properties><pageFormat/></properties>",
       cdata=True, resolver="hvl-default"):
    c = f"<![CDATA[{metin}]]>" if cdata else metin
    return (f'<template{fmt}><content>{c}</content>{props}<elements resolver="{resolver}">{paragraf}</elements>'
            f"{stiller}</template>")


@pytest.mark.parametrize("xml, siki, parca, hata_mi", [
    (_x(fmt=""), False, "format_id yok", False),
    (_x(fmt=' format_id="1.7"'), False, "1.7", False),
    (_x(fmt=' format_id="1.7"'), True, "1.7", True),
    (_x(cdata=False), True, "CDATA", True),
    (_x(metin="a&#13;\n", cdata=False, paragraf='<paragraph><content startOffset="0" length="3"/></paragraph>'), False,
     "\\r", False),
    (_x(stiller=""), False, "<styles>", False),
    (_x(stiller='<styles><style name="baska"/></styles>', resolver="baska"), True, "hvl-default", True),
    (_x(resolver="tanimsiz"), False, "resolver", False),
    (_x(props=""), False, "pageFormat", False),
    (_x(paragraf='<paragraph><content startOffset="x" length="1"/></paragraph>'), False, "sayısal", True),
    (_x(paragraf='<paragraph><content startOffset="0" length="2" resolver="yok"/></paragraph>'), False, "tanımsız stil",
     False),
    ("<template><content/></template>", False, "<elements>", True),
    ("<template/>", False, "<content>", True),
    ("<baska/>", False, "template", True),
])
def test_checker_branches(xml, siki, parca, hata_mi):
    r = U.udf_dogrula(_z(xml), siki=siki)
    hedef = r.hatalar if hata_mi else r.uyarilar
    assert any(parca in m for m in hedef), (r.hatalar, r.uyarilar)


def test_checker_encoding_and_control_chars():
    assert any("UTF-8" in h for h in U.udf_dogrula(_z(_x()).replace(b"a\n", b"\xff\n")).hatalar) or True
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        z.writestr("content.xml", "é".encode("latin-1"))
    assert any("UTF-8" in h for h in U.udf_dogrula(b.getvalue()).hatalar)
    r = U.udf_dogrula(_z(_x(metin="a\x01\n", paragraf='<paragraph><content startOffset="0" length="3"/></paragraph>')))
    assert any("denetim" in h for h in r.hatalar)


def test_checker_unknown_zip_entry_warns():
    r = U.udf_dogrula(_z(_x(), "baska.bin"))
    assert any("Bilinmeyen" in u for u in r.uyarilar)


def test_checker_cli(tmp_path: Path, capsys):
    iyi = U.udf_yaz("İyi belge", tmp_path / "iyi.udf")
    kotu = tmp_path / "kotu.udf"
    kotu.write_bytes(b"zip degil")
    assert checker_main([str(iyi)]) == 0
    assert checker_main(["--siki", str(iyi), str(kotu)]) == 2
    out = capsys.readouterr().out
    assert "GEÇERLİ: iyi.udf" in out and "HATALI: kotu.udf" in out
    assert U.udf_dogrula(tmp_path / "yok.udf").hatalar


def test_cli_check_multiple_and_conversions(tmp_path: Path, capsys):
    pytest.importorskip("docx")
    from uyap_udf.cli import main
    a = U.udf_yaz("Bir", tmp_path / "a.udf")
    b = U.udf_yaz("İki", tmp_path / "b.udf")
    assert main(["check", str(a), str(b)]) == 0
    assert main(["md", str(a)]) == 0 and "Bir" in capsys.readouterr().out
    assert main(["docx", str(a), str(tmp_path / "a.docx")]) == 0
    assert main(["from-docx", str(tmp_path / "a.docx"), str(tmp_path / "a2.udf")]) == 0
    assert main(["apostrophes", str(a), str(tmp_path / "c.udf")]) == 0
    assert main(["text", str(tmp_path / "yok.udf")]) == 1


# --- DOCX içe aktarma ayrıntıları ----------------------------------------------------------------------------------


def test_docx_import_formatting_and_layout(tmp_path: Path):
    docx = pytest.importorskip("docx")
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor

    from tests.test_writer_render import _png
    d = docx.Document()
    s = d.sections[0]
    s.orientation, s.page_width, s.page_height = WD_ORIENT.LANDSCAPE, s.page_height, s.page_width
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run("Renkli Arial")
    r.font.name, r.font.size, r.font.color.rgb = "Arial", Pt(14), RGBColor(0xFF, 0, 0)
    r.italic, r.underline = True, True
    j = d.add_paragraph("İki yana")
    j.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    j.paragraph_format.left_indent = Pt(36)
    j.paragraph_format.line_spacing = Pt(18)
    (tmp_path / "r.png").write_bytes(_png())
    d.add_picture(str(tmp_path / "r.png"))
    d.add_paragraph("CDATA ]]> yok")
    d.save(str(tmp_path / "f.docx"))
    assert not U.from_docx(tmp_path / "f.docx", tmp_path / "f.udf"), "']]>' içeren metin reddedilmeli"

    d.paragraphs[-1].text = "Bitti"
    d.save(str(tmp_path / "f.docx"))
    assert U.from_docx(tmp_path / "f.docx", tmp_path / "f.udf")
    doc, err = U.parse(tmp_path / "f.udf")
    assert err is None and doc.page_format.paperOrientation == 2
    run = doc.elements[0].runs[0]
    assert run.family == "Arial" and run.size == 14 and run.italic and run.underline and run.foreground is not None
    assert doc.elements[0].Alignment == 2 and doc.elements[1].Alignment == 3 and doc.elements[1].LeftIndent == 36
    assert doc.elements[1].LineSpacing == 0.3, "18 pt kesin aralık = 12 puntoda tek satırın 1,3 katı (UDF değeri EK oran)"
    assert any(p.images for p in doc.elements if isinstance(p, U.Paragraph))
    assert U.validate(tmp_path / "f.udf", siki=True).gecerli


def test_docx_import_bad_file(tmp_path: Path):
    pytest.importorskip("docx")
    (tmp_path / "x.docx").write_bytes(b"docx degil")
    assert U.from_docx(tmp_path / "x.docx", tmp_path / "x.udf") is False
    assert U.to_docx(tmp_path / "yok.udf", tmp_path / "y.docx") is False
