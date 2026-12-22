"""Açılabilir UDF yazıcı (dilekçe metni → UYAP UDF).

Biçim, UYAP Doküman Editörü 5.4.17'de açıldığı doğrulanmış UDF'lerden çıkarılan yapıdır:
- ZIP (deflate) içinde yalnız content.xml
- <template format_id="1.8">; metin <content> içinde CDATA
- her satır bir <paragraph resolver="hvl-default" [Alignment]>; satırın her parçası bir <content> run'ı
  (family/size/resolver, isteğe bağlı bold/italic/underline); sekmeler ayrı düğüm değil, metnin içinde
- her paragraf 1 karakterlik satır sonu run'ıyla biter; run'lar metni boşluksuz ve örtüşmesiz kapsar
- <properties><pageFormat .../></properties> ve <styles> içinde "default" + "hvl-default"

Güvenlik: CDATA sonlandırıcısı (]]>), XML'de geçersiz denetim karakterleri ve BMP dışı karakterler (UYAP offset'leri
UTF-16 birimiyle sayar) REDDEDİLİR. Yazımdan sonra dosya sıkı doğrulayıcıdan ve ayrıştırıcıdan geçirilip metin
karşılaştırılır; uyuşmazlıkta dosya bırakılmaz. UYAP Editör'de açılma ayrıca elle denetlenmelidir.
"""
from __future__ import annotations

import os
import re
import zipfile
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field, replace
from html import escape
from pathlib import Path

from .basilir import basilir, tam_punto

SOL, ORTA, SAG, IKI_YANA = 0, 1, 2, 3
KENAR_PT = 42.525000000000006            # kanıtlı örnekteki kenar boşlukları (1,5 cm)
GECERSIZ = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
BMP_DISI = re.compile("[\U00010000-\U0010ffff]")


class UdfYazimHatasi(ValueError):
    pass


@dataclass
class Parca:
    metin: str
    kalin: bool = False
    italik: bool = False
    alti_cizili: bool = False


@dataclass
class Paragraf:
    """Bir satır. Satır sonu varsayılan olarak ayrı 1 karakterlik düz run'dır; son parçanın metni "\\n" ile bitiyorsa
    satır sonu o run'ın içindedir (UYAP Editör'ün etiket satırlarında yaptığı ": değer⏎").
    Yalnız satır sonundan oluşan son parça (Parca("\\n", kalin=True)) satır sonu run'ının biçimini belirler.
    oznitelikler: paragrafın ek UDF öznitelikleri (ör. {"LeftIndent": "0.0"})."""
    parcalar: list[Parca] = field(default_factory=list)
    hizalama: int = SOL
    oznitelikler: dict = field(default_factory=dict)

    @classmethod
    def duz(cls, metin: str, hizalama: int = SOL, kalin: bool = False) -> Paragraf:
        return cls([Parca(metin, kalin=kalin)] if metin else [], hizalama)

    @property
    def metin(self) -> str:
        """Satır sonu hariç metin."""
        m = "".join(p.metin for p in self.parcalar)
        return m[:-1] if m.endswith("\n") else m


def metni_denetle(metin: str) -> None:
    if "]]>" in metin:
        raise UdfYazimHatasi("Metinde CDATA sonlandırıcısı (]]>) var; UDF bozulur. Bu üç karakteri değiştirin.")
    m = GECERSIZ.search(metin)
    if m:
        raise UdfYazimHatasi(f"Metinde XML'de geçersiz denetim karakteri var (kod {ord(m.group()):#04x}, konum {m.start()}).")
    m = BMP_DISI.search(metin)
    if m:
        raise UdfYazimHatasi(f"Metinde UYAP'ın desteklemediği karakter var ({m.group()!r}, konum {m.start()}); "
                             "UYAP offset'leri UTF-16 birimiyle sayar, belge bozulur.")


# Gerçek dilekçelerde aynı belgede çoğu zaman iki tür kesme bulunur — gövde tipografik
# (ANKARA’NIN, Mahkemesi’ne), kalıp ve taslak parçaları düz ("Re'sen", "EK-1'in", "YILMAZ'a"). Ek ayıran kesme tek türe (’)
# getirilir. Yalnız harf/rakam/kapanış ayracı + ' + küçük harf; tırnak olarak kullanılan 'başka' gibi açılışlar
# (önünde boşluk) ve kapanışlar (ardında boşluk) değişmez. Uzunluk korunur (1 karakter → 1 karakter, UTF-16 BMP).
# Harf/rakam/kapanış parantezinden sonra, harften önce gelen düz kesme ek ayırır: "Re'sen", "EK-1'in", "ANKARA'NIN".
# Tırnak olarak kullanılan kesme bir yanında boşluk taşıdığından eşleşmez ("'TALEP' edilen" değişmez).
_EK_KESMESI = re.compile(r"(?<=[0-9A-Za-zÇĞİÖŞÜÂÎÛçğıöşüâîû)\]])'(?=[A-Za-zÇĞİÖŞÜÂÎÛçğıöşüâîû])")


def kesme_birlestir(paragraflar: Iterable[Paragraf]) -> tuple:
    """Ek ayıran düz kesmeyi (') tipografik kesmeye (’) çevirir; parça sınırını aşan durumda da ("**YILMAZ**'a").
    Dönüş: (yeni paragraf listesi, değişen yer sayısı). Biçim (kalın/altı çizili) ve parça sınırları korunur."""
    yeni, toplam = [], 0
    for p in paragraflar:
        tum = "".join(x.metin for x in p.parcalar)
        duz, n = _EK_KESMESI.subn("’", tum)
        if not n:
            yeni.append(p)
            continue
        toplam += n
        parcalar, i = [], 0
        for x in p.parcalar:
            parcalar.append(Parca(duz[i:i + len(x.metin)], x.kalin, x.italik, x.alti_cizili))
            i += len(x.metin)
        yeni.append(Paragraf(parcalar, p.hizalama, dict(p.oznitelikler)))
    return yeni, toplam


def metinden_paragraflar(metin: str) -> list[Paragraf]:
    """Düz metni satır satır paragraflara böler (sekmeler korunur). \\r\\n ve \\r normalleştirilir."""
    metin = metin.replace("\r\n", "\n").replace("\r", "\n")
    if metin.endswith("\n"):
        metin = metin[:-1]
    return [Paragraf.duz(satir) for satir in metin.split("\n")]


def _run(baslangic: int, uzunluk: int, p: Parca, yazi_tipi: str, boyut: float) -> str:
    oz = [f'family="{escape(yazi_tipi, quote=True)}"', f'size="{tam_punto(boyut)}"', 'resolver="hvl-default"']
    if p.kalin:
        oz.append('bold="true"')
    if p.italik:
        oz.append('italic="true"')
    if p.alti_cizili:
        oz.append('underline="true"')
    return f'<content {" ".join(oz)} startOffset="{baslangic}" length="{uzunluk}" />'


def content_xml_uret(paragraflar: Sequence[Paragraf], yazi_tipi: str = "Times New Roman", boyut: float = 12,
                     kenar: float = KENAR_PT) -> str:
    if not paragraflar:
        raise UdfYazimHatasi("Boş belge")
    tampon: list[str] = []
    elemanlar: list[str] = ['<elements resolver="hvl-default">']
    ofs = 0
    for p in paragraflar:
        if p.hizalama not in (SOL, ORTA, SAG, IKI_YANA):
            raise UdfYazimHatasi(f"Geçersiz hizalama: {p.hizalama}")
        hiz = f' Alignment="{p.hizalama}"' if p.hizalama else ""
        for k, v in p.oznitelikler.items():
            if not re.fullmatch(r"[A-Za-z]+", str(k)) or not re.fullmatch(r"[0-9A-Za-z.\-]+", str(v)):
                raise UdfYazimHatasi(f"Geçersiz paragraf özniteliği: {k}={v!r}")
            hiz += f' {k}="{v}"'
        parca = [f'<paragraph resolver="hvl-default"{hiz}>']
        dolu = [r for r in p.parcalar if r.metin]
        ici_satir_sonu = bool(dolu) and dolu[-1].metin.endswith("\n")
        for i, r in enumerate(dolu):
            govde = r.metin[:-1] if (ici_satir_sonu and i == len(dolu) - 1) else r.metin
            if "\n" in govde or "\r" in r.metin:
                raise UdfYazimHatasi("Paragraf parçası satır sonu içeremez (yalnız son parça '\\n' ile bitebilir); "
                                     "metni paragraflara bölün")
            metni_denetle(govde)
            parca.append(_run(ofs, len(r.metin), r, yazi_tipi, boyut))
            tampon.append(r.metin)
            ofs += len(r.metin)
        if not ici_satir_sonu:
            parca.append(_run(ofs, 1, Parca("\n"), yazi_tipi, boyut))   # satır sonu run'ı
            tampon.append("\n")
            ofs += 1
        parca.append("</paragraph>")
        elemanlar.append("".join(parca))
    elemanlar.append("</elements>")
    metin = "".join(tampon)
    if len(metin) != ofs:   # savunma: kapsam tutarlılığı
        raise UdfYazimHatasi(f"İç hata: offset'ler {ofs}, metin {len(metin)} karakter")
    ozellikler = (f'<properties><pageFormat mediaSizeName="1" leftMargin="{kenar!r}" rightMargin="{kenar!r}" '
                  f'topMargin="{kenar!r}" bottomMargin="{kenar!r}" paperOrientation="1" '
                  'headerFOffset="20.0" footerFOffset="20.0" /></properties>')
    stiller = ('<styles><style name="default" description="Geçerli" family="Dialog" size="12" bold="false" '
               'italic="false" foreground="-13421773" '
               'FONT_ATTRIBUTE_KEY="javax.swing.plaf.FontUIResource[family=Dialog,name=Dialog,style=plain,size=12]" />'
               f'<style name="hvl-default" family="{escape(yazi_tipi, quote=True)}" size="{tam_punto(boyut)}" description="Gövde" /></styles>')
    return ('<?xml version="1.0" encoding="UTF-8" ?>\n\n<template format_id="1.8" >\n<content><![CDATA['
            + metin + "]]></content>\n" + ozellikler + "\n" + "\n".join(elemanlar) + "\n" + stiller + "\n</template>\n")


def udf_yaz(icerik: str | Iterable[Paragraf], hedef: str | Path, yazi_tipi: str = "Times New Roman",
            boyut: float = 12, uzerine_yaz: bool = False, kesme: bool = True,
            basilabilir: bool = True) -> Path:
    """Paragrafları (veya düz metni) UDF olarak yazar ve doğrular. Dönüş: hedef yol.
    kesme=True: ek ayıran düz kesme (') tipografik kesmeye (’) çevrilir (kesme_birlestir).
    basilabilir=True: editörün "?" bastığı karakterler okunur karşılığına çevrilir (₺ → TL; bkz. basilir)."""
    from .checker import udf_dogrula
    from .parser import parse_udf, udf_content_to_plain_text

    paragraflar = metinden_paragraflar(icerik) if isinstance(icerik, str) else list(icerik)
    if kesme:
        paragraflar, _ = kesme_birlestir(paragraflar)
    if basilabilir:
        paragraflar = [replace(p, parcalar=[x if BMP_DISI.search(x.metin) else replace(x, metin=basilir(x.metin))   # emoji reddi sürer
                                         for x in p.parcalar]) for p in paragraflar]
    xml = content_xml_uret(paragraflar, yazi_tipi, boyut)
    hedef = Path(hedef)
    if hedef.suffix.lower() != ".udf":
        raise UdfYazimHatasi("Hedef dosya .udf uzantılı olmalı")
    if hedef.exists() and not uzerine_yaz:
        raise UdfYazimHatasi(f"Hedef zaten var: {hedef.name} (uzerine_yaz=True verilmedi)")
    gecici = hedef.with_name(f".{hedef.name}.yaziliyor")
    try:
        with zipfile.ZipFile(gecici, "w", compression=zipfile.ZIP_DEFLATED) as z:
            z.writestr("content.xml", xml.encode("utf-8"))
        sonuc = udf_dogrula(gecici, siki=True)
        if not sonuc.gecerli:
            raise UdfYazimHatasi("Üretilen UDF sıkı doğrulamadan geçmedi: " + "; ".join(sonuc.hatalar[:3]))
        doc, hata = parse_udf(gecici)
        if doc is None:
            raise UdfYazimHatasi(f"Üretilen UDF ayrıştırılamadı: {hata}")
        beklenen = "\n".join(p.metin for p in paragraflar)
        if doc.content_buffer != beklenen + "\n" or udf_content_to_plain_text(doc) != beklenen:
            raise UdfYazimHatasi("Üretilen UDF'nin metni girdiyle birebir aynı değil")
        os.replace(gecici, hedef)
    finally:
        if gecici.exists():
            gecici.unlink()
    return hedef


# ---------------------------------------------------------------------------------------------------------------
# Basit işaretleme (dilekçe taslağı -> paragraflar)
#   Satır başı hizalama etiketleri: [ORTA] [SAĞ]/[SAG] [İKİ YANA]/[IKI YANA]/[YASLA] [SOL]
#   Satır içi: **kalın**  __altı çizili__  ~~italik~~   (işaretin kendisini yazmak için önüne \ koyun: \** \__ \~~)
#   Aynı işaret karakterinin 3 veya daha fazla tekrarı ("________" imza çizgisi, "***") işaret değil, düz metindir.
# ---------------------------------------------------------------------------------------------------------------
_HIZA_ETIKETI = re.compile(r"^\[(ORTA|SAĞ|SAG|İKİ YANA|IKI YANA|YASLA|SOL)\]\s?")
_HIZA = {"ORTA": ORTA, "SAĞ": SAG, "SAG": SAG, "İKİ YANA": IKI_YANA, "IKI YANA": IKI_YANA, "YASLA": IKI_YANA, "SOL": SOL}
_ISARET = {"**": "kalin", "__": "alti_cizili", "~~": "italik"}


def _satir_parcalari(satir: str) -> list[Parca]:
    parcalar: list[Parca] = []
    durum = {"kalin": False, "alti_cizili": False, "italik": False}
    tampon: list[str] = []

    def bosalt():
        if tampon:
            parcalar.append(Parca("".join(tampon), **durum))
            tampon.clear()

    i = 0
    while i < len(satir):
        iki = satir[i:i + 2]
        if satir[i] == "\\" and satir[i + 1:i + 3] in _ISARET:
            tampon.append(satir[i + 1:i + 3])
            i += 3
            continue
        if iki in _ISARET:
            j = i
            while j < len(satir) and satir[j] == satir[i]:
                j += 1
            if j - i >= 3:                 # "________" imza/doldurma çizgisi, "***" ayraç: işaret değil, METİN
                tampon.append(satir[i:j])
                i = j
                continue
            bosalt()
            durum[_ISARET[iki]] = not durum[_ISARET[iki]]
            i += 2
            continue
        tampon.append(satir[i])
        i += 1
    bosalt()
    acik = [k for k, v in durum.items() if v]
    if acik:
        raise UdfYazimHatasi(f"Kapatılmamış biçim işareti ({', '.join(acik)}): {satir[:60]!r}")
    # Aynı biçimli komşu parçaları birleştir
    birlesik: list[Parca] = []
    for p in parcalar:
        if birlesik and (birlesik[-1].kalin, birlesik[-1].alti_cizili, birlesik[-1].italik) == (p.kalin, p.alti_cizili, p.italik):
            birlesik[-1] = Parca(birlesik[-1].metin + p.metin, p.kalin, p.italik, p.alti_cizili)
        else:
            birlesik.append(p)
    return birlesik


def isaretli_paragraflar(metin: str, varsayilan_hizalama: int = SOL) -> list[Paragraf]:
    """İşaretli dilekçe metnini paragraflara çevirir (bkz. yukarıdaki işaretleme kuralları)."""
    metin = metin.lstrip("﻿").replace("\r\n", "\n").replace("\r", "\n")
    if metin.endswith("\n"):
        metin = metin[:-1]
    sonuc: list[Paragraf] = []
    for satir in metin.split("\n"):
        hiza = varsayilan_hizalama if satir.strip() else SOL
        m = _HIZA_ETIKETI.match(satir)
        if m:
            hiza = _HIZA[m.group(1)]
            satir = satir[m.end():]
        sonuc.append(Paragraf(_satir_parcalari(satir), hiza))
    return sonuc


def udf_kesme_duzelt(kaynak: str | Path, hedef: str | Path) -> int:
    """Hazır bir UDF'te ek ayıran düz kesmeyi (') tipografik kesmeye (’) çevirip YENİ dosyaya yazar.
    Kaynağa asla yazılmaz; hedef varsa ya da kaynakla aynıysa hata. E-imzalı UDF (sign.sgn) reddedilir: içerik değişince
    imza geçersiz olur. Değişim 1 karakter → 1 karakter (BMP) olduğundan biçim konumları (startOffset/length) aynen
    geçerlidir; content.xml'in yalnız CDATA metni değişir, diğer zip girdileri bayt bayt kopyalanır. Dönüş: değişen yer."""
    from .checker import udf_dogrula
    kaynak, hedef = Path(kaynak), Path(hedef)
    if hedef.suffix.lower() != ".udf":
        raise UdfYazimHatasi("Hedef dosya .udf uzantılı olmalı")
    if hedef.exists() or hedef.resolve() == kaynak.resolve():
        raise UdfYazimHatasi(f"Hedef zaten var ya da kaynakla aynı: {hedef.name} (teslim edilmiş dosyaya yazılmaz)")
    with zipfile.ZipFile(kaynak) as z:
        adlar = z.namelist()
        if any(a.lower().endswith(".sgn") for a in adlar):
            raise UdfYazimHatasi("UDF e-imzalı (sign.sgn); içerik değişirse imza geçersiz olur. Taslaktan yeniden üretin.")
        girdiler = {a: z.read(a) for a in adlar}
    xml = girdiler["content.xml"].decode("utf-8")
    m = re.search(r"<content>\s*<!\[CDATA\[(.*?)\]\]>\s*</content>", xml, re.S)
    if not m:
        raise UdfYazimHatasi("content.xml içinde CDATA metni bulunamadı")
    yeni, n = _EK_KESMESI.subn("’", m.group(1))
    if not n:
        return 0
    girdiler["content.xml"] = (xml[:m.start(1)] + yeni + xml[m.end(1):]).encode("utf-8")
    gecici = hedef.with_name(f".{hedef.name}.yaziliyor")
    try:
        with zipfile.ZipFile(gecici, "w", compression=zipfile.ZIP_DEFLATED) as z:
            for a in adlar:
                z.writestr(a, girdiler[a])
        sonuc = udf_dogrula(gecici, siki=True)
        if not sonuc.gecerli:
            raise UdfYazimHatasi("Düzeltilen UDF sıkı doğrulamadan geçmedi: " + "; ".join(sonuc.hatalar[:3]))
        os.replace(gecici, hedef)
    finally:
        if gecici.exists():
            gecici.unlink()
    return n
