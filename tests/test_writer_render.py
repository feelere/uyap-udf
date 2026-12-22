"""Yazıcı işaretlemesi, kesme düzeltme, PDF çizici ve DOCX dışa aktarım ayrıntıları (sentetik veri)."""
import base64
import io
import struct
import zipfile
import zlib
from pathlib import Path

import pytest

import uyap_udf as U
from uyap_udf.writer import IKI_YANA, ORTA, SAG, SOL, Paragraf, Parca, UdfYazimHatasi

# --- işaretleme / markup -------------------------------------------------------------------------------------------


def test_markup_alignment_and_inline_styles():
    ps = U.isaretli_paragraflar("[ORTA]**BAŞLIK**\n[SAĞ]Tarih\n[İKİ YANA]Düz __altı__ ~~eğik~~ **kalın**\n\nSon")
    assert [p.hizalama for p in ps] == [ORTA, SAG, IKI_YANA, SOL, SOL]
    assert ps[0].parcalar[0].kalin and ps[0].metin == "BAŞLIK"
    stiller = [(x.metin, x.kalin, x.alti_cizili, x.italik) for x in ps[2].parcalar]
    assert ("altı", False, True, False) in stiller and ("eğik", False, False, True) in stiller
    assert ("kalın", True, False, False) in stiller


def test_markup_escapes_and_signature_lines():
    ps = U.isaretli_paragraflar(r"Yıldız \** kalmalı; imza: ________ ve *** ayraç")
    assert ps[0].metin == "Yıldız ** kalmalı; imza: ________ ve *** ayraç"
    assert all(not x.kalin for x in ps[0].parcalar)


def test_markup_unclosed_marker_raises():
    with pytest.raises(UdfYazimHatasi, match="Kapatılmamış"):
        U.isaretli_paragraflar("**açık kaldı")


def test_markup_to_udf_via_cli(tmp_path: Path):
    from uyap_udf.cli import main
    (tmp_path / "t.txt").write_text("[ORTA]**ÖRNEK MAHKEMESİ'NE**\nGövde\n", encoding="utf-8")
    assert main(["from-text", "--markup", str(tmp_path / "t.txt"), str(tmp_path / "t.udf")]) == 0
    doc, _ = U.parse(tmp_path / "t.udf")
    assert doc.elements[0].Alignment == ORTA and doc.elements[0].runs[0].bold
    assert U.to_plain_text(doc) == "ÖRNEK MAHKEMESİ’NE\nGövde"
    assert main(["from-text", "--markup", "--force", str(tmp_path / "t.txt"), str(tmp_path / "t.udf")]) == 0


# --- kesme / apostrophes --------------------------------------------------------------------------------------------


@pytest.mark.parametrize("girdi, beklenen", [
    ("Re'sen", "Re’sen"), ("EK-1'in", "EK-1’in"), ("ANKARA'NIN", "ANKARA’NIN"), ("(a)'da", "(a)’da"),
    ("'TALEP' edildi", "'TALEP' edildi"), ("o ' bu", "o ' bu"), ("sonda'", "sonda'"),
])
def test_apostrophe_rule(girdi, beklenen):
    yeni, _ = U.kesme_birlestir([Paragraf.duz(girdi)])
    assert yeni[0].metin == beklenen


def test_apostrophe_across_run_boundary_keeps_styles():
    yeni, n = U.kesme_birlestir([Paragraf([Parca("YILMAZ", kalin=True), Parca("'a teslim")])])
    assert n == 1 and yeni[0].parcalar[0].kalin and yeni[0].parcalar[1].metin == "’a teslim"


def test_fix_apostrophes_file(tmp_path: Path):
    kaynak = U.udf_yaz([Paragraf.duz("Re'sen ve ANKARA'NIN")], tmp_path / "k.udf", kesme=False)
    hedef = tmp_path / "h.udf"
    assert U.udf_kesme_duzelt(kaynak, hedef) == 2
    doc, _ = U.parse(hedef)
    assert U.to_plain_text(doc) == "Re’sen ve ANKARA’NIN"
    assert U.udf_kesme_duzelt(hedef, tmp_path / "h2.udf") == 0          # değişecek yer yok → dosya yazılmaz
    assert not (tmp_path / "h2.udf").exists()
    with pytest.raises(UdfYazimHatasi, match="zaten var"):
        U.udf_kesme_duzelt(kaynak, hedef)
    with pytest.raises(UdfYazimHatasi, match=".udf"):
        U.udf_kesme_duzelt(kaynak, tmp_path / "h.txt")


def test_fix_apostrophes_refuses_signed(tmp_path: Path):
    k = U.udf_yaz([Paragraf.duz("Re'sen")], tmp_path / "k.udf", kesme=False)
    imzali = tmp_path / "imzali.udf"
    with zipfile.ZipFile(k) as a, zipfile.ZipFile(imzali, "w") as b:
        b.writestr("content.xml", a.read("content.xml"))
        b.writestr("sign.sgn", b"sentetik-imza")
    with pytest.raises(UdfYazimHatasi, match="e-imzalı"):
        U.udf_kesme_duzelt(imzali, tmp_path / "x.udf")


def test_writer_rejects_bad_input(tmp_path: Path):
    with pytest.raises(UdfYazimHatasi, match="Boş"):
        U.content_xml_uret([])
    with pytest.raises(UdfYazimHatasi, match="hizalama"):
        U.content_xml_uret([Paragraf.duz("a", 9)])
    with pytest.raises(UdfYazimHatasi, match="Left="):
        U.content_xml_uret([Paragraf([Parca("a")], SOL, {"Left": 'x"y'})])
    with pytest.raises(UdfYazimHatasi, match=".udf"):
        U.udf_yaz("a", tmp_path / "a.txt")


def test_paragraph_attributes_are_written(tmp_path: Path):
    h = U.udf_yaz([Paragraf([Parca("girintili")], IKI_YANA, {"LeftIndent": "36.0", "LineSpacing": "1.5"})],
                  tmp_path / "g.udf")
    doc, _ = U.parse(h)
    assert doc.elements[0].LeftIndent == 36.0 and doc.elements[0].Alignment == IKI_YANA


# --- zengin UDF: üst/alt bilgi, tablo, resim, sayfa sonu, renk, alan değerleri ------------------------------------


def _png(gen=4, yuk=3) -> bytes:
    satir = b"\x00" + b"\xff\x00\x00" * gen
    ham = zlib.compress(satir * yuk)

    def parca(tur, veri):
        return struct.pack(">I", len(veri)) + tur + veri + struct.pack(">I", zlib.crc32(tur + veri) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + parca(b"IHDR", struct.pack(">IIBBBBB", gen, yuk, 8, 2, 0, 0, 0))
            + parca(b"IDAT", ham) + parca(b"IEND", b""))


@pytest.fixture
def zengin_udf(tmp_path: Path) -> Path:
    metin = "ÜST BİLGİ\nAlan: \nKırmızı vurgu\nHücre ğ\nHücre ş\n\uFFFC\nSonraki sayfa\nAlt bilgi\n"
    o = {s: metin.index(s) for s in ("ÜST", "Alan", "Kırmızı", "Hücre ğ", "Hücre ş", "\uFFFC", "Sonraki", "Alt")}
    img = base64.b64encode(_png()).decode()
    resim = o["\uFFFC"]
    xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<template format_id="1.8"><content><![CDATA[{metin}]]></content>
<properties><pageFormat mediaSizeName="1" leftMargin="42.5" rightMargin="28.3" topMargin="14.2" bottomMargin="14.2"
 paperOrientation="2"/></properties>
<elements resolver="hvl-default">
<header><paragraph Alignment="1"><content startOffset="{o["ÜST"]}" length="10" bold="true"/></paragraph></header>
<paragraph Alignment="0" TabSet="72.0:0:0"><content startOffset="{o["Alan"]}" length="7" family="Arial" size="11"
 underline="true"/></paragraph>
<paragraph Alignment="2" LeftIndent="20.0" FirstLineIndent="10.0" SpaceAbove="4.0" SpaceBelow="4.0">
<content startOffset="{o["Kırmızı"]}" length="14" foreground="-65536" background="-256" italic="true"
 strikethrough="true" family="Courier New"/></paragraph>
<table tableName="T" columnCount="2" columnSpans="150,150" border="borderCell"><row rowName="r1" rowType="dataRow">
<cell><paragraph><content startOffset="{o["Hücre ğ"]}" length="8"/></paragraph></cell>
<cell><paragraph><content startOffset="{o["Hücre ş"]}" length="8" bold="true"/></paragraph></cell></row></table>
<paragraph><image startOffset="{resim}" length="1" width="40" height="30" imageData="{img}"/>
<content startOffset="{resim + 1}" length="1"/></paragraph>
<page-break><content startOffset="{o["Sonraki"] - 1}" length="1"/></page-break>
<paragraph Alignment="3"><content startOffset="{o["Sonraki"]}" length="14"/></paragraph>
<footer><paragraph Alignment="2"><content startOffset="{o["Alt"]}" length="9" size="9"/></paragraph></footer>
</elements>
<styles><style name="default" family="Dialog" size="12"/><style name="hvl-default" family="Times New Roman" size="12"/>
</styles></template>'''
    p = tmp_path / "zengin.udf"
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("content.xml", xml)
    return p


def test_rich_document_parses(zengin_udf):
    doc, err = U.parse(zengin_udf)
    assert err is None and doc.header and doc.footer and doc.page_format.paperOrientation == 2
    tipler = [type(e).__name__ for e in doc.elements]
    assert tipler.count("Table") == 1 and "PageBreak" in tipler
    assert any(p.images for p in doc.elements if isinstance(p, U.Paragraph))
    run = doc.elements[1].runs[0]
    assert run.italic and run.foreground == -65536
    assert not U.validate_udf_structure(doc)[0]


def test_rich_document_to_pdf(zengin_udf, tmp_path: Path):
    pytest.importorskip("reportlab")
    pypdf = pytest.importorskip("pypdf")
    U.to_pdf(zengin_udf, tmp_path / "z.pdf")
    r = pypdf.PdfReader(str(tmp_path / "z.pdf"))
    assert len(r.pages) == 2, "etkin sayfa sonu ikinci sayfa açmalı"
    ilk = r.pages[0].extract_text()
    assert "Kırmızı vurgu" in ilk and "Hücre" in ilk and "ÜST BİLGİ" in ilk
    assert "Sonraki sayfa" in r.pages[1].extract_text()
    assert r.pages[0].mediabox.width > r.pages[0].mediabox.height, "yatay sayfa"


def test_rich_document_to_docx_and_markdown(zengin_udf, tmp_path: Path):
    docx = pytest.importorskip("docx")
    assert U.to_docx(zengin_udf, tmp_path / "z.docx")
    d = docx.Document(str(tmp_path / "z.docx"))
    assert d.tables[0].cell(0, 1).text == "Hücre ş"
    assert any("Kırmızı vurgu" in p.text for p in d.paragraphs)
    assert d.sections[0].header.paragraphs[0].text.startswith("ÜST BİLGİ")
    with zipfile.ZipFile(tmp_path / "z.docx") as z:
        assert any(n.startswith("word/media/") for n in z.namelist()), "resim taşınmalı"
    md = U.to_markdown(zengin_udf)
    assert "| Hücre ğ | **Hücre ş** |" in md and "![görsel/image]" in md and "_Alt bilgi_" in md


def test_parse_accepts_path_str_bytes_stream(zengin_udf):
    veri = zengin_udf.read_bytes()
    for kaynak in (zengin_udf, str(zengin_udf), veri, io.BytesIO(veri)):
        doc, err = U.parse(kaynak)
        assert err is None and doc is not None
    assert U.parse(12345)[0] is None
    assert "bulunamadi" in U.parse(zengin_udf.with_name("yok.udf"))[1]


# --- yazı tipi bulma: macOS adları ve Türkçe glif yoksa açık uyarı ------------------------------------------------


def _yeni_font_ortami(monkeypatch, dizinler):
    from uyap_udf import render
    monkeypatch.setattr(render, "_font_dizinleri", lambda: list(dizinler))
    monkeypatch.setattr(render, "_kayitli", {})
    monkeypatch.setattr(render, "_uyarildi", False)
    monkeypatch.setattr(render, "_vera", lambda idx: None)     # ReportLab'in kendi yedeği de yok
    monkeypatch.setattr(render.pdfmetrics, "getRegisteredFontNames", lambda: [])
    return render


def test_font_macos_name_is_found(tmp_path, monkeypatch):
    pytest.importorskip("reportlab")
    from uyap_udf import render
    kaynak = render._font_bul("LiberationSerif-Bold.ttf") or render._font_bul("timesbd.ttf") \
        or render._font_bul("Times New Roman Bold.ttf")
    if kaynak is None:
        pytest.skip("sınamak için kalın serif yazı tipi yok")
    (tmp_path / "Times New Roman Bold.ttf").write_bytes(kaynak.read_bytes())   # macOS Supplemental adı
    render = _yeni_font_ortami(monkeypatch, [tmp_path])
    assert render.font_adi("Times New Roman", True, False) == "udf-timesnewroman-1"


def test_font_missing_turkish_glyphs_warns_once(tmp_path, monkeypatch):
    pytest.importorskip("reportlab")
    render = _yeni_font_ortami(monkeypatch, [tmp_path])          # boş dizin: hiçbir yazı tipi yok
    with pytest.warns(RuntimeWarning, match="Turkish glyphs"):
        assert render.font_adi("Times New Roman", False, False) == "Helvetica"
    import warnings as w
    with w.catch_warnings():
        w.simplefilter("error")
        assert render.font_adi("Arial", True, False) == "Helvetica-Bold"   # ikinci kez uyarmaz


def test_font_missing_falls_back_to_reportlab_vera(tmp_path, monkeypatch, recwarn):
    pytest.importorskip("reportlab")
    from uyap_udf import render
    vera = render._vera
    _yeni_font_ortami(monkeypatch, [tmp_path])
    monkeypatch.setattr(render, "_vera", vera)
    assert render.font_adi("Times New Roman", False, False) == "udf-timesnewroman-0"     # gömülür, uyarı yok
    assert not [x for x in recwarn if x.category is RuntimeWarning]


def test_font_without_turkish_glyphs_is_skipped(tmp_path, monkeypatch):
    pytest.importorskip("reportlab")
    render = _yeni_font_ortami(monkeypatch, [tmp_path])
    (tmp_path / "times.ttf").write_bytes(b"bozuk yazi tipi")
    assert render._turkce_destekli(tmp_path / "times.ttf") is False
    with pytest.warns(RuntimeWarning):
        assert render.font_adi("Times New Roman", False, False) == "Helvetica"
