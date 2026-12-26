"""Dönüştürülen belge kaynağıyla aynı görünür: sekme sütunları, tablo çizgileri, üst/alt bilgi (26.12.2026).

Beklenen değerler UYAP editörünün kendi PDF'inde ölçüldü. Bütün metinler uydurmadır."""
import base64
import re
import zipfile

import pytest

import uyap_udf as U

docx = pytest.importorskip("docx")
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Pt  # noqa: E402

PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")


def _udf(yol, *ogeler):
    """ogeler: ("p", metin, öznitelikler) ya da {} yer tutuculu ham XML ("ham", kalıp, metinler)."""
    tampon, govde = "", ""
    for tur, a, b in ogeler:
        kalip, metinler = (f"<paragraph {b}>{{}}</paragraph>", [a]) if tur == "p" else (a, b)
        parca = []
        for m in metinler:
            parca.append(f'<content startOffset="{len(tampon)}" length="{len(m) + 1}" family="Times New Roman" size="12"/>')
            tampon += m + "\n"
        govde += kalip.format(*parca)
    xml = (f'<template format_id="1.8"><content><![CDATA[{tampon}]]></content><properties><pageFormat mediaSizeName="1" leftMargin="42.5" '
           f'rightMargin="42.5" topMargin="42.5" bottomMargin="42.5" paperOrientation="1" headerFOffset="15" footerFOffset="25"/></properties>'
           f'<elements>{govde}</elements></template>')
    with zipfile.ZipFile(yol, "w") as z:
        z.writestr("content.xml", xml.encode("utf-8"))


def _docxe(tmp_path, *ogeler):
    _udf(tmp_path / "a.udf", *ogeler)
    assert U.to_docx(tmp_path / "a.udf", tmp_path / "a.docx")
    return docx.Document(str(tmp_path / "a.docx"))


def _xmle(d, tmp_path) -> str:
    d.save(str(tmp_path / "b.docx"))
    assert U.from_docx(tmp_path / "b.docx", tmp_path / "b.udf")
    with zipfile.ZipFile(tmp_path / "b.udf") as z:
        return z.read("content.xml").decode("utf-8")


def _duraklar(p):
    return [(round(t.position.pt, 1), str(t.alignment).split()[0]) for t in p.paragraph_format.tab_stops]


def test_sekme_duraklari_ve_asili_girinti_worde_tasinir(tmp_path):
    d = _docxe(tmp_path, ("p", "Ad\t:\tdeğer", 'TabSet="150.0:0:0,165.0:0:0"'), ("p", "Toplam\t1,00", 'TabSet="400.0:1:0"'),
               ("p", "1-\tmadde", 'LeftIndent="10" Hanging="28.0" TabSet="28.0:0:0"'), ("p", "x\ty", ""), ("p", "x\ty", 'LeftIndent="36"'))
    p = d.paragraphs
    assert _duraklar(p[0]) == [(150, "LEFT"), (165, "LEFT")] and _duraklar(p[1]) == [(400, "RIGHT")]
    assert (p[2].paragraph_format.left_indent.pt, p[2].paragraph_format.first_line_indent.pt) == (38, -28)
    assert _duraklar(p[2]) == [(38, "LEFT")], "durak editörde sol girintiden ölçülür"
    assert _duraklar(p[3]) == [] and _duraklar(p[4]) == [(108, "LEFT")]
    assert d.settings.element.find(qn("w:defaultTabStop")).get(qn("w:val")) == "1440", "editörün aralığı 72 punto"


def test_saga_yasli_imza_satirinda_sondaki_bosluk_yer_tutar(tmp_path):
    d = _docxe(tmp_path, ("p", "Davacı Vekili    ", 'Alignment="2"'), ("p", "düz  ", ""))
    assert d.paragraphs[0].text == "Davacı Vekili" + "\u00a0" * 4 and d.paragraphs[1].text == "düz  "


@pytest.mark.parametrize("kenar, cizili", [("borderCell", 6), ("borderRow", 5), ("borderTable", 4), ("borderNone", 0)])
def test_tablo_cizgileri_gidis_donus(tmp_path, kenar, cizili):
    d = _docxe(tmp_path, ("ham", f'<table columnCount="2" border="{kenar}"><row><cell><paragraph>{{}}</paragraph></cell>'
                                 '<cell><paragraph>{}</paragraph></cell></row></table>', ["a", "b"]))
    k = d.tables[0]._tbl.tblPr.find(qn("w:tblBorders"))
    assert sum(x.get(qn("w:val")) == "single" for x in k) == cizili
    assert re.findall(r'<table[^>]* border="(\w+)"', _xmle(d, tmp_path)) == [kenar]


def test_wordde_cizgisiz_tablo_udfte_cizgisiz(tmp_path):
    d = docx.Document()
    d.add_table(1, 2)
    d.add_table(1, 2).style = "Table Grid"
    c = d.add_table(1, 2).cell(0, 0)
    kenar = "".join(f'<w:{x} w:val="single" w:sz="4"/>' for x in ("top", "left", "bottom", "right"))
    c._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcBorders {nsdecls("w")}>{kenar}</w:tcBorders>'))
    x = _xmle(d, tmp_path)
    assert re.findall(r'<table[^>]* border="(\w+)"', x) == ["borderNone", "borderCell", "borderNone"]
    assert x.count('<cell border="borderCell"') == 1


def test_word_sekmeleri_tabset_olur(tmp_path):
    d = docx.Document()
    p = d.add_paragraph("Ad\t:")
    p.paragraph_format.tab_stops.add_tab_stop(Pt(100))
    d.add_paragraph("\tgirintili")
    d.add_paragraph("sekmesiz")
    t = re.findall(r"<paragraph ([^>]*)>", _xmle(d, tmp_path))
    assert 'TabSet="100.0:0:0,108.0:0:0,144.0:0:0' in t[0]
    assert 'TabSet="36.0:0:0,72.0:0:0' in t[1], "Word'ün varsayılan aralığı 36, editörünki 72 punto"
    assert "TabSet" not in t[2]


def _alan(p, komut):
    for x in ('<w:fldChar w:fldCharType="begin"/>', f"<w:instrText>{komut}</w:instrText>", '<w:fldChar w:fldCharType="separate"/>',
              "<w:t>9</w:t>", '<w:fldChar w:fldCharType="end"/>'):
        p._p.append(parse_xml(f'<w:r {nsdecls("w")}>{x}</w:r>'))


def test_ust_alt_bilgi_worddan(tmp_path):
    """Yalnız resimli antet kaybolmaz; sayfa numarası her sayfaya aynı basılan metin değil editörün numarası olur."""
    (tmp_path / "r.png").write_bytes(PNG)
    d = docx.Document()
    s = d.sections[0]
    s.header.paragraphs[0].add_run().add_picture(str(tmp_path / "r.png"), width=Pt(40))
    p = s.footer.paragraphs[0]
    p.add_run("Büro\t\tSayfa ")
    _alan(p, "PAGE")
    p.add_run("/")
    _alan(p, "NUMPAGES")
    x = _xmle(d, tmp_path)
    assert re.search(r"<header>.*?<image .*?</header>", x, re.S)
    assert 'pageNumber-spec="BSP32_2120"' in x and 'pageNumber-foreStr="Sayfa "' in x
    assert "Büro" in x and "9" not in re.search(r"CDATA\[(.*?)\]\]", x, re.S)[1]


def test_ust_alt_bilgi_worde(tmp_path):
    ust = ('<header startPage="2"><paragraph>{}</paragraph><table columnCount="1" border="borderNone"><row><cell><paragraph>{}</paragraph>'
           '</cell></row></table></header>')
    alt = '<footer pageNumber-spec="BSP32_2120" pageNumber-seperator="/"><paragraph>{}</paragraph></footer>'
    d = _docxe(tmp_path, ("ham", ust, ["ANTET", "hücre"]), ("p", "gövde", ""), ("ham", alt, ["alt"]))
    s = d.sections[0]
    assert (s.header_distance.pt, s.footer_distance.pt) == (15, 25) and s.different_first_page_header_footer
    assert s.header.tables[0].cell(0, 0).text == "hücre" and not s.first_page_header.paragraphs[0].text
    for f in (s.footer, s.first_page_footer):
        assert [e.text.strip() for e in f._element.iter(qn("w:instrText"))] == ["PAGE", "NUMPAGES"]
    d.save(str(tmp_path / "c.docx"))
    assert U.from_docx(tmp_path / "c.docx", tmp_path / "c.udf")
    h = U.parse(tmp_path / "c.udf")[0]
    assert h.header.start_page == 2 and h.footer.sayfa_no.hiza == 2 and h.footer.sayfa_no.toplam


def test_pdf_ciziminde_sekme_sol_girintiden_ve_72_puntoda(tmp_path):
    pytest.importorskip("reportlab")
    fitz = pytest.importorskip("fitz")
    _udf(tmp_path / "a.udf", ("p", "x\tBIR", ""), ("p", "x\tIKI", 'LeftIndent="36" TabSet="100.0:0:0"'))
    U.to_pdf(tmp_path / "a.udf", tmp_path / "a.pdf")
    with fitz.open(tmp_path / "a.pdf") as b:
        assert b[0].search_for("BIR")[0].x0 == pytest.approx(42.5 + 72, abs=1.5)
        assert b[0].search_for("IKI")[0].x0 == pytest.approx(42.5 + 136, abs=1.5)


def test_liste_numarasi_resim_araligi_ve_sondaki_bosluk(tmp_path):
    (tmp_path / "r.png").write_bytes(PNG)
    d = docx.Document()
    d.add_paragraph("madde", style="List Number")
    p = d.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.add_run().add_picture(str(tmp_path / "r.png"), width=Pt(200))
    p = d.add_paragraph("ilk  ")
    p.add_run().add_break()
    p.add_run("Av. Örnek\u00a0  ")
    p.add_run("   ")
    p.alignment = 2
    d.add_paragraph("sola yaslı  ").paragraph_format.line_spacing = 1.5
    x = _xmle(d, tmp_path)
    assert re.search(r"CDATA\[(.*?)\]\]", x, re.S)[1].split("\n")[:5] == ["1.\tmadde", "\ufffc", "ilk", "Av. Örnek\u00a0", "sola yaslı  "]
    b = U.parse(tmp_path / "b.udf")[0].elements
    assert b[0].tabset and b[1].LineSpacing == 0 and b[4].LineSpacing == 0.5


def test_ust_simge(tmp_path):
    d = docx.Document()
    p = d.add_paragraph("m")
    p.add_run("2").font.superscript = True
    p.add_run(" x")
    p.add_run("n").font.superscript = True
    x = _xmle(d, tmp_path)
    assert "m² xn" in x and x.count('superscript="true"') == 1
    assert U.to_docx(tmp_path / "b.udf", tmp_path / "c.docx")
    assert [r.text for r in docx.Document(str(tmp_path / "c.docx")).paragraphs[0].runs if r.font.superscript] == ["n"]


def test_taranmis_resim_editorun_dogru_bastigi_kipe_cevrilir(tmp_path):
    """Editör gri resmi soluk, az renkli paleti siyah beyaz, CMYK'yı açık basar; tonlar korunarak başka kipe yazılmalı."""
    Image = pytest.importorskip("PIL.Image")
    import io

    from uyap_udf.resim import basilir_kopya, basilir_resim

    def kodla(im, bicim="PNG", **a):
        b = io.BytesIO()
        im.save(b, bicim, **a)
        return b.getvalue()
    gri = Image.linear_gradient("L")
    renkli = Image.merge("RGB", (gri, gri.rotate(90), gri.rotate(180)))
    for aynen in (kodla(renkli), kodla(renkli, "JPEG"), kodla(renkli.convert("RGBA")), kodla(gri.convert("1")), kodla(renkli.quantize(200)),
                  b"\x89PNG bozuk"):
        assert basilir_resim(aynen) == aynen
    onalti = gri.point(lambda v: v // 16 * 17)
    for veri, beklenen, pay in ((kodla(gri), gri, 0), (kodla(gri, "TIFF"), gri, 0), (kodla(gri, "JPEG", quality=75), gri, 4),
                                (kodla(gri.convert("LA")), gri, 0), (kodla(onalti.quantize(16)), onalti, 1),
                                (kodla(gri.convert("I").point(lambda v: v * 257).convert("I;16")), gri, 0),
                                (kodla(renkli.convert("CMYK"), "JPEG", quality=95), renkli.convert("L"), 6)):
        yeni = basilir_resim(veri)
        im = Image.open(io.BytesIO(yeni))
        assert im.mode in ("RGB", "RGBA", "P") and (yeni[:4] != b"\x89PNG" or yeni[24] == 8)
        assert max(abs(a - b) for a, b in zip(im.convert("L").tobytes(), beklenen.tobytes(), strict=True)) <= pay

    def udf(ad, *resimler):                              # hazır UDF: yalnız kopyası düzelir, öteki parçalar ve metin aynı kalır
        ogeler = "".join(f'<image imageData="{base64.b64encode(r).decode()}" startOffset="{i}" length="1" />' for i, r in enumerate(resimler))
        with zipfile.ZipFile(tmp_path / ad, "w") as z:
            z.writestr("content.xml", f"<template><content><![CDATA[ş]]></content><elements>{ogeler}</elements></template>")
            z.writestr("sign.sgn", b"kurgu")
        return tmp_path / ad
    kaynak, kopya = udf("a.udf", kodla(gri), kodla(renkli), kodla(gri)), tmp_path / "k.udf"
    once = kaynak.read_bytes()
    assert basilir_kopya(kaynak, kopya) == 2 and kaynak.read_bytes() == once
    with zipfile.ZipFile(kopya) as z:
        veriler = [base64.b64decode(v) for v in re.findall(r'imageData="([^"]*)"', z.read("content.xml").decode())]
        assert z.read("sign.sgn") == b"kurgu"
    assert veriler[1] == kodla(renkli) and veriler[0] == veriler[2] and Image.open(io.BytesIO(veriler[0])).mode == "P"
    assert basilir_kopya(udf("b.udf", kodla(renkli)), tmp_path / "yok.udf") == 0 and not (tmp_path / "yok.udf").exists()
