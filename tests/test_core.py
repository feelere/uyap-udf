# -*- coding: utf-8 -*-
"""UDF çekirdeği: açılabilir UDF yazıcı + yapı doğrulayıcı + ayrıştırıcı gidiş-dönüş (yalnız sentetik veri)."""
import zipfile
from pathlib import Path

import pytest

from uyap_udf.checker import udf_dogrula
from uyap_udf.parser import parse_udf, udf_content_to_plain_text
from uyap_udf.writer import (IKI_YANA, ORTA, SAG, Paragraf, Parca, UdfYazimHatasi, content_xml_uret,
                             metinden_paragraflar, udf_yaz)

ORNEK = [
    Paragraf.duz("T.C.", ORTA, kalin=True),
    Paragraf.duz("ÖRNEK 1. ASLİYE HUKUK MAHKEMESİ'NE", ORTA, kalin=True),
    Paragraf.duz(""),
    Paragraf([Parca("DOSYA NO", kalin=True, alti_cizili=True), Parca("\t\t: 2026/1 E.")]),
    Paragraf([Parca("DAVACI", kalin=True, alti_cizili=True), Parca("\t\t: Örnek Kişi (ğüşıöç İĞÜŞÖÇ â î û)")]),
    Paragraf.duz(""),
    Paragraf.duz("\t\tAçıklama: \"tırnak\" & <köşeli> ’kesme’ — uzun tire.", IKI_YANA),
    Paragraf([Parca("Vurgu ", italik=True), Parca("kalın", kalin=True), Parca(" düz")], IKI_YANA),
    Paragraf.duz("Av. Örnek Avukat", SAG, kalin=True),
]


def test_gidis_donus_ve_sikidogrulama(tmp_path: Path):
    hedef = udf_yaz(ORNEK, tmp_path / "dilekce.udf")
    r = udf_dogrula(hedef, siki=True)
    assert r.gecerli, r.hatalar
    assert r.format_id == "1.8" and r.paragraf == len(ORNEK) and not r.imzali
    doc, hata = parse_udf(hedef)
    assert hata is None
    assert udf_content_to_plain_text(doc) == "\n".join(p.metin for p in ORNEK)
    # Biçim öznitelikleri ayrıştırıcıdan geri okunabilmeli
    ikinci = doc.elements[1]
    assert ikinci.Alignment == ORTA and ikinci.runs[0].bold
    vurgu = doc.elements[7]
    assert vurgu.runs[0].italic and vurgu.runs[1].bold and not vurgu.runs[2].bold
    with zipfile.ZipFile(hedef) as z:
        assert z.namelist() == ["content.xml"]
        xml = z.read("content.xml").decode("utf-8")
    assert "<styles>" in xml and 'format_id="1.8"' in xml and "<![CDATA[" in xml


def test_kanitli_yapi_kurallari():
    """Editör'de açıldığı bilinen örneklerden çıkarılan yapı: her paragraf satır sonu run'ıyla biter,
    sekmeler metnin içindedir (ayrı <tab> düğümü yok), run'lar metni boşluksuz kapsar."""
    xml = content_xml_uret([Paragraf.duz("A\tB"), Paragraf.duz("C")])
    assert "<tab" not in xml
    assert xml.count('length="1" />') >= 2
    assert 'startOffset="0" length="3"' in xml and 'startOffset="3" length="1"' in xml
    assert 'startOffset="4" length="1"' in xml and 'startOffset="5" length="1"' in xml


@pytest.mark.parametrize("kotu, parca", [("a]]>b", "CDATA"), ("a\x01b", "denetim"), ("a\U0001F600b", "UTF-16"),
                                          ("a\nb", "satır sonu")])
def test_tehlikeli_metin_reddedilir(tmp_path: Path, kotu, parca):
    with pytest.raises(UdfYazimHatasi, match=parca):
        udf_yaz([Paragraf([Parca(kotu)])], tmp_path / "x.udf")
    assert not list(tmp_path.iterdir()), "yarım/geçici dosya kalmamalı"


def test_duz_metinden_ve_uzerine_yazma_korumasi(tmp_path: Path):
    metin = "BAŞLIK\r\n\r\n\t\tGövde satırı\rSon satır\n"
    ps = metinden_paragraflar(metin)
    assert [p.metin for p in ps] == ["BAŞLIK", "", "\t\tGövde satırı", "Son satır"]
    h = udf_yaz(metin, tmp_path / "m.udf")
    with pytest.raises(UdfYazimHatasi, match="zaten var"):
        udf_yaz(metin, h)
    udf_yaz("Yeni", h, uzerine_yaz=True)
    doc, _ = parse_udf(h)
    assert udf_content_to_plain_text(doc) == "Yeni"


def _zip(yol: Path, xml: str, ekler=()):
    with zipfile.ZipFile(yol, "w") as z:
        z.writestr("content.xml", xml)
        for ad in ekler:
            z.writestr(ad, b"x")
    return yol


def test_dogrulayici_hatalari_yakalar(tmp_path: Path):
    assert "ZIP değil" in udf_dogrula(b"duz metin").hatalar[0]
    r = udf_dogrula(_zip(tmp_path / "a.udf", "<template><content>x</content></template>"))
    assert any("<elements>" in h for h in r.hatalar)
    tasan = ('<template format_id="1.8"><content><![CDATA[abc]]></content><properties><pageFormat/></properties>'
             '<elements resolver="hvl-default"><paragraph><content startOffset="2" length="5"/></paragraph></elements>'
             '<styles><style name="hvl-default"/></styles></template>')
    assert any("aşıyor" in h for h in udf_dogrula(_zip(tmp_path / "b.udf", tasan)).hatalar)
    eski_stil = tasan.replace('length="5"', 'length="1"').replace("<styles>", "<style>").replace("</styles>", "</style>")
    r = udf_dogrula(_zip(tmp_path / "c.udf", eski_stil))
    assert r.gecerli and any("<styles>" in u for u in r.uyarilar), "olağan modda uyarı"
    assert not udf_dogrula(_zip(tmp_path / "c2.udf", eski_stil), siki=True).gecerli, "sıkı modda hata"
    imzali = _zip(tmp_path / "d.udf", tasan.replace('length="5"', 'length="1"'), ekler=["sign.sgn"])
    r = udf_dogrula(imzali)
    assert r.imzali and r.gecerli


def _sablon(metin: str, paragraflar: str) -> str:
    return ('<?xml version="1.0" encoding="UTF-8" ?>\n<template format_id="1.8"><content><![CDATA[' + metin +
            ']]></content><properties><pageFormat mediaSizeName="1"/></properties><elements resolver="hvl-default">' +
            paragraflar + '</elements><styles><style name="hvl-default"/></styles></template>')


def _r(so, ln, **oz):
    ek = "".join(f' {k}="true"' for k in oz)
    return f'<content resolver="hvl-default"{ek} startOffset="{so}" length="{ln}"/>'


def test_siki_uyap_editor_yapisini_kabul_eder(tmp_path: Path):
    """UYAP Doküman Editörü'nün gerçek çıktısında görülen, sıkı modun kabul etmesi gereken yapılar (sentetik): e-imza sign.sgn, satır sonu son run'ın içinde (": değer⏎"), metnin son '\\n'i kapsanmıyor."""
    xml = _sablon("DAVACI\t\t: Ad SOYAD\n\nSon\n\n",
                  "<paragraph>" + _r(0, 8, bold=1, underline=1) + _r(8, 11) + "</paragraph>"   # ': Ad SOYAD\n' run içinde
                  "<paragraph>" + _r(19, 1) + "</paragraph>"
                  "<paragraph>" + _r(20, 3) + _r(23, 1) + "</paragraph>")                       # metnin son '\n'i boşta
    r = udf_dogrula(_zip(tmp_path / "e.udf", xml, ekler=["sign.sgn"]), siki=True)
    assert r.gecerli and r.imzali, r.hatalar


@pytest.mark.parametrize("metin, paragraflar, beklenen", [
    ("ab\n\n\n", "<paragraph>" + _r(0, 3) + "</paragraph>", "kapsıyor"),                   # iki karakter boşta
    ("ab\ncd\n", "<paragraph>" + _r(0, 6) + "</paragraph>", "içinde satır sonu"),            # iki satır tek paragraf
    ("ab", "<paragraph>" + _r(0, 2) + "</paragraph>", "satır sonuyla bitmiyor"),             # hiç satır sonu yok
    # son paragrafın satır sonu run'ı yok, metnin son '\n'i boşta: yazıcı hatası gizlenmemeli
    ("a\nb\n", "<paragraph>" + _r(0, 2) + "</paragraph><paragraph>" + _r(2, 1) + "</paragraph>", "satır sonuyla bitmiyor"),
])
def test_siki_gevsetmenin_siniri(tmp_path: Path, metin, paragraflar, beklenen):
    r = udf_dogrula(_zip(tmp_path / "f.udf", _sablon(metin, paragraflar)), siki=True)
    assert any(beklenen in h for h in r.hatalar), r.hatalar


def test_siki_bilinmeyen_zip_girdisini_reddeder(tmp_path: Path):
    xml = _sablon("a\n", "<paragraph>" + _r(0, 2) + "</paragraph>")
    assert udf_dogrula(_zip(tmp_path / "g.udf", xml, ekler=["sign.sgn"]), siki=True).gecerli
    assert not udf_dogrula(_zip(tmp_path / "h.udf", xml, ekler=["baska.bin"]), siki=True).gecerli


def test_docx_to_udf_styles_sarmalayicisi(tmp_path: Path):
    docx = pytest.importorskip("docx")
    d = docx.Document()
    d.add_paragraph("Deneme paragrafı ğüşıöç")
    d.save(str(tmp_path / "a.docx"))
    from uyap_udf.docx_import import docx_to_udf
    assert docx_to_udf(tmp_path / "a.docx", tmp_path / "a.udf")
    r = udf_dogrula(tmp_path / "a.udf")
    assert r.gecerli and not any("<styles>" in u for u in r.uyarilar), (r.hatalar, r.uyarilar)


def test_duz_metin_satir_sonlari_ikiye_katlanmaz(tmp_path: Path):
    h = udf_yaz([Paragraf.duz("bir"), Paragraf.duz(""), Paragraf.duz("iki")], tmp_path / "s.udf")
    doc, _ = parse_udf(h)
    assert udf_content_to_plain_text(doc) == "bir\n\niki"
