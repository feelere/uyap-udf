"""Kötü niyetli / bozuk girdi ve rastgele gidiş-dönüş testleri (sentetik).

Hostile or malformed input must yield an error value, never an exception, a hang or a file read;
random Turkish text must survive write -> parse -> text unchanged.
"""
import io
import random
import zipfile
from pathlib import Path

import pytest

import uyap_udf as U
from uyap_udf._safety import UnsafeInputError
from uyap_udf.writer import Paragraf, Parca

ISKELET = ('<?xml version="1.0" encoding="UTF-8"?>{dtd}<template format_id="1.8"><content><![CDATA[{metin}]]>'
           '</content><properties><pageFormat/></properties><elements resolver="hvl-default"><paragraph>'
           '<content startOffset="0" length="{n}"/></paragraph></elements><styles><style name="hvl-default"/>'
           '</styles></template>')


def _udf(xml: str, ad: str = "content.xml") -> bytes:
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(ad, xml)
    return b.getvalue()


def test_xxe_is_rejected_and_file_not_read(tmp_path: Path):
    gizli = tmp_path / "gizli.txt"
    gizli.write_text("GIZLI-ICERIK", encoding="utf-8")
    dtd = f'<!DOCTYPE t [<!ENTITY x SYSTEM "{gizli.as_uri()}">]>'
    xml = ISKELET.format(dtd=dtd, metin="a", n=1).replace("<![CDATA[a]]>", "&x;")
    doc, err = U.parse_udf(_udf(xml))
    assert doc is None and "DOCTYPE" in err
    r = U.udf_dogrula(_udf(xml))
    assert not r.gecerli and any("DOCTYPE" in h for h in r.hatalar)


def test_billion_laughs_is_rejected_quickly():
    dtd = '<!DOCTYPE t [<!ENTITY a "aaaaaaaaaa">' + "".join(
        f'<!ENTITY {chr(98 + i)} "{("&" + chr(97 + i) + ";") * 10}">' for i in range(9)) + "]>"
    xml = ISKELET.format(dtd=dtd, metin="a", n=1).replace("<![CDATA[a]]>", "&j;")
    doc, err = U.parse_udf(_udf(xml))
    assert doc is None and ("DOCTYPE" in err or "ENTITY" in err)
    _, err2 = U.parse_udf(xml.encode())              # ZIP'siz ham XML yolu da korumalı
    assert "DOCTYPE" in err2


def test_zip_bomb_limit(monkeypatch):
    monkeypatch.setenv("UYAP_UDF_MAX_XML_BYTES", "4096")
    metin = "a" * 100_000                               # ~100 KB açılır, birkaç yüz bayta sıkışır
    veri = _udf(ISKELET.format(dtd="", metin=metin, n=len(metin)))
    assert len(veri) < 4096
    doc, err = U.parse_udf(veri)
    assert doc is None and "UYAP_UDF_MAX_XML_BYTES" in err
    assert any("UYAP_UDF_MAX_XML_BYTES" in h for h in U.udf_dogrula(veri).hatalar)
    with pytest.raises(UnsafeInputError):
        from uyap_udf._safety import content_oku
        content_oku(zipfile.ZipFile(io.BytesIO(veri)))


@pytest.mark.parametrize("veri, parca", [
    (b"", "XML"), (b"PK\x03\x04bozuk", "XML"), (_udf("<a/>", ad="baska.xml"), "content.xml"),
    (_udf("<template><content>"), "XML"), (_udf("<baska/>"), "template"),
    (_udf(ISKELET.format(dtd="", metin="ab", n=99)), None),          # taşan ofset: ayrıştırılır, doğrulayıcı yakalar
    (_udf(ISKELET.format(dtd="", metin="ab", n=2).replace('length="2"', 'length=""')), None),
])
def test_malformed_input_never_raises(veri, parca):
    doc, err = U.parse_udf(veri)
    if parca:
        assert doc is None and parca in err
    r = U.udf_dogrula(veri)                                          # istisna fırlatmamalı
    assert isinstance(r.hatalar, list)


def test_overflowing_offset_flagged_by_validator():
    r = U.udf_dogrula(_udf(ISKELET.format(dtd="", metin="ab", n=99)))
    assert not r.gecerli and any("aşıyor" in h for h in r.hatalar)


HARFLER = ("abcçdefgğhıijklmnoöprsştuüvyzABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ0123456789 "
           ".,;:!?()[]{}'\"’“”–—-/\\&<>%€§°\t")


@pytest.mark.parametrize("tohum", range(250))
def test_random_turkish_roundtrip(tmp_path: Path, tohum):
    rnd = random.Random(tohum)
    ps = []
    for _ in range(rnd.randint(1, 8)):
        parcalar = [Parca("".join(rnd.choice(HARFLER) for _ in range(rnd.randint(0, 40))),
                          kalin=rnd.random() < .3, italik=rnd.random() < .2, alti_cizili=rnd.random() < .1)
                    for _ in range(rnd.randint(1, 4))]
        ps.append(Paragraf(parcalar, rnd.randint(0, 3)))
    hedef = U.udf_yaz(ps, tmp_path / "r.udf", kesme=False)
    assert U.udf_dogrula(hedef, siki=True).gecerli
    doc, err = U.parse_udf(hedef)
    assert err is None
    assert U.udf_content_to_plain_text(doc) == "\n".join(p.metin for p in ps)


def _yaz(tmp_path: Path, xml: str) -> str:
    p = tmp_path / "a.udf"
    p.write_bytes(_udf(xml))
    return str(p)


@pytest.mark.parametrize("eski, yeni", [
    ('<content startOffset="0" length="2"/>', '<content startOffset="0" length="2" size="nan"/>'),
    ("<paragraph>", '<paragraph LeftIndent="inf" SpaceAbove="nan" TabSet="nan:0:0">'),
    ("<pageFormat/>", '<pageFormat leftMargin="nan" topMargin="inf"/>'),
])
def test_non_finite_measurements_fall_back_to_defaults(tmp_path: Path, eski, yeni):
    yol = _yaz(tmp_path, ISKELET.format(dtd="", metin="ab", n=2).replace(eski, yeni))
    U.to_pdf(yol, str(tmp_path / "a.pdf"))
    assert U.to_docx(yol, str(tmp_path / "a.docx"))              # düz metin yol da kabul edilir / plain string paths


def test_huge_table_counts_do_not_hang(tmp_path: Path):
    xml = ISKELET.format(dtd="", metin="ab", n=2)
    p = xml[xml.index("<paragraph>"):xml.index("</elements>")]
    yol = _yaz(tmp_path, xml.replace(p, '<table columnCount="100000000"><row><cell colspan="99999999" rowspan="99999999">'
                                        f"{p}</cell></row></table>"))
    t = U.parse_udf(yol)[0].elements[0]
    assert (t.columnCount, t.rows[0].cells[0].colspan, t.rows[0].cells[0].rowspan) == (256, 256, 1)
    U.to_pdf(yol, tmp_path / "a.pdf")


def test_impossible_margins_give_a_clear_error(tmp_path: Path):
    xml = ISKELET.format(dtd="", metin="ab", n=2).replace("<pageFormat/>", '<pageFormat leftMargin="99999"/>')
    with pytest.raises(ValueError, match="do not fit the page"):
        U.to_pdf(_yaz(tmp_path, xml), tmp_path / "a.pdf")


def test_docx_with_doctype_or_oversized_parts_is_rejected(tmp_path: Path, monkeypatch):
    from docx import Document
    d = Document()
    d.add_paragraph("metin")
    d.save(str(tmp_path / "iyi.docx"))
    assert U.from_docx(tmp_path / "iyi.docx", tmp_path / "iyi.udf")
    with zipfile.ZipFile(tmp_path / "iyi.docx") as a, zipfile.ZipFile(tmp_path / "dtd.docx", "w") as b:
        for n in a.namelist():
            v = a.read(n)
            b.writestr(n, v.replace(b"<w:document", b'<!DOCTYPE t [<!ENTITY x "y">]><w:document', 1) if n == "word/document.xml" else v)
    assert not U.from_docx(tmp_path / "dtd.docx", tmp_path / "dtd.udf")
    monkeypatch.setenv("UYAP_UDF_MAX_XML_BYTES", "1000")
    assert not U.from_docx(tmp_path / "iyi.docx", tmp_path / "buyuk.udf")
