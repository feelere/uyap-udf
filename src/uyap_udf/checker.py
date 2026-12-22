"""UDF yapı doğrulayıcı (çevrimdışı, salt okunur).

İki düzey:
- Olağan: gerçek UYAP UDF'lerinin geçmesi beklenen yapısal kurallar (ZIP, content.xml, <template>, CDATA metni,
  offset sınırları, stil başvuruları, XML'de geçersiz karakter yok).
- Sıkı (`siki=True`): bu paketteki yazıcının (uyap_udf.writer) ürettiği ve UYAP Doküman Editörü'nde açıldığı
  doğrulanmış UDF'lerin biçimi: her paragrafın run'ları metni boşluksuz ve örtüşmesiz, baştan sona tam
  kapsar (yalnız metnin son '\n'i kapsanmayabilir); her paragraf satır sonuyla biter (ayrı 1 karakterlik run'da veya
  son run'ın içinde) ve içinde başka satır sonu yoktur; ZIP'te content.xml (+ e-imza sign.sgn); <styles> içinde
  "hvl-default"; format_id 1.8. Editörün kendi kaydettiği e-imzalı belgelerin yapısı da (sign.sgn, satır sonunun son
  run'ın içinde olması, metnin kapsanmayan son '\n'i) kabul edilir.

Doğrulayıcı UYAP Editör'de açılmayı GARANTİ ETMEZ; yalnız bilinen yapısal hataları yakalar.

Kalibrasyon (yalnız toplu sayım, belge içeriği kullanılmadan): 800 gerçek UYAP UDF'sinden oluşan bir örneklemin
tamamı olağan modda geçerli ve ayrıştırılabilir çıktı (10'unda negatif run uzunluğu -> uyarı); %93'ü e-imzalı, %24'ü
format_id 1.7. UYAP'ın ürettiği her dosyanın sıkı modu geçmesi beklenmez: sıkı = bu paketteki yazıcının biçimi.
"""
from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from .basilir import basilmayan
from ._safety import content_oku

try:
    from lxml import etree as ET
    _AYRISTIRICI = ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True,
                                 strip_cdata=False)
except ImportError:  # pragma: no cover
    import xml.etree.ElementTree as ET
    _AYRISTIRICI = None

# XML 1.0'da geçersiz karakterler (sekme, satır sonu, satır başı hariç denetim karakterleri, vekil çiftler)
GECERSIZ_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
BMP_DISI = re.compile("[\U00010000-\U0010ffff]")
BILINEN_GIRDILER = {"content.xml", "sign.sgn", "documentproperties.xml"}


@dataclass
class DogrulamaSonucu:
    yol: str
    hatalar: list[str] = field(default_factory=list)
    uyarilar: list[str] = field(default_factory=list)
    format_id: str = ""
    imzali: bool = False
    paragraf: int = 0
    tablo: int = 0
    metin_uzunlugu: int = 0

    @property
    def gecerli(self) -> bool:
        return not self.hatalar


def _run_araliklari(p) -> list:
    """Bir <paragraph> öğesindeki metin başvurulu run'ların (başlangıç, uzunluk) listesi."""
    araliklar = []
    for c in p:
        etiket = c.tag if isinstance(c.tag, str) else ""
        if etiket in ("content", "tab", "space", "field", "image"):  # resim metinde 1 yer tutucu kaplar
            so, ln = c.get("startOffset"), c.get("length")
            if so is None or ln is None:
                continue
            try:
                araliklar.append((int(so), int(ln), etiket))
            except ValueError:
                araliklar.append((None, None, etiket))
    return araliklar


def udf_dogrula(kaynak: str | Path | bytes, siki: bool = False) -> DogrulamaSonucu:
    yol = str(kaynak) if not isinstance(kaynak, bytes) else "<bellek>"
    s = DogrulamaSonucu(yol=yol)
    try:
        veri = kaynak if isinstance(kaynak, bytes) else Path(kaynak).read_bytes()
    except OSError as e:
        s.hatalar.append(f"Dosya okunamadı: {e}")
        return s

    # 1) ZIP kabı
    try:
        z = zipfile.ZipFile(io.BytesIO(veri))
    except zipfile.BadZipFile:
        s.hatalar.append("ZIP değil (UDF bir ZIP arşividir)")
        return s
    with z:
        adlar = z.namelist()
        if "content.xml" not in adlar:
            s.hatalar.append("ZIP içinde content.xml yok")
            return s
        s.imzali = "sign.sgn" in adlar
        bilinmeyen = [a for a in adlar if a not in BILINEN_GIRDILER]
        if bilinmeyen:
            s.uyarilar.append(f"Bilinmeyen ZIP girdileri: {', '.join(bilinmeyen[:5])}")
        # Sıkı: content.xml (+ UYAP'a sunulmuş belgede e-imza dosyası sign.sgn).
        if siki and not set(adlar) <= {"content.xml", "sign.sgn"}:
            s.hatalar.append("Sıkı biçim: ZIP yalnız content.xml (ve e-imza sign.sgn) içermeli")
        try:
            xml = content_oku(z)
        except Exception as e:  # bozuk sıkıştırma
            s.hatalar.append(f"content.xml okunamadı: {e}")
            return s

    # 2) XML
    try:
        metin_xml = xml.decode("utf-8")
    except UnicodeDecodeError:
        s.hatalar.append("content.xml UTF-8 değil")
        return s
    if GECERSIZ_XML.search(metin_xml):
        s.hatalar.append("content.xml'de XML 1.0'da geçersiz denetim karakteri var")
    try:
        kok = ET.fromstring(xml, parser=_AYRISTIRICI) if _AYRISTIRICI is not None else ET.fromstring(xml)
    except Exception as e:
        s.hatalar.append(f"XML ayrıştırılamadı: {e}")
        return s
    if kok.tag != "template":
        s.hatalar.append(f"Kök öğe <template> değil: <{kok.tag}>")
        return s
    s.format_id = kok.get("format_id") or ""
    if not s.format_id:
        s.uyarilar.append("format_id yok")
    elif s.format_id != "1.8":
        (s.hatalar if siki else s.uyarilar).append(f"format_id={s.format_id} (sınanan sürüm 1.8)")

    sayfa = kok.find("properties/pageFormat")
    boyut = sayfa.get("mediaSizeName") if sayfa is not None else None
    if boyut is not None and not boyut.strip().isdigit():
        # Editör sayı bekler (1 = A4); "A4" yazılmış belge NullPointerException ile hiç açılmaz.
        s.hatalar.append(f"pageFormat mediaSizeName sayı değil: {boyut!r} (A4 için 1); UYAP editörü belgeyi açmaz")

    # 3) Metin tamponu
    icerik = kok.find("content")
    if icerik is None:
        s.hatalar.append("<content> öğesi yok")
        return s
    tampon = icerik.text or ""
    s.metin_uzunlugu = len(tampon)
    if siki and "<![CDATA[" not in metin_xml:
        s.hatalar.append("Sıkı biçim: metin CDATA içinde olmalı")
    if BMP_DISI.search(tampon):
        # UYAP (Java) offset'leri UTF-16 birimiyle sayar; BMP dışı karakter (ör. emoji) offset kaymasına yol açar
        (s.hatalar if siki else s.uyarilar).append("Metinde BMP dışı karakter (ör. emoji) var: offset kayması riski")
    if soru := basilmayan(tampon):
        s.uyarilar.append(f"Editörün PDF'te '?' basacağı karakterler: {' '.join(soru[:12])}")
    if "\r" in tampon:
        (s.hatalar if siki else s.uyarilar).append("Metinde satır başı (\\r) karakteri var")

    # 4) Öğeler ve offset'ler
    elemanlar = kok.find("elements")
    if elemanlar is None:
        s.hatalar.append("<elements> öğesi yok")
        return s
    stiller = kok.find("styles")
    stil_adlari = {st.get("name") for st in stiller.findall("style")} if stiller is not None else set()
    if stiller is None:
        (s.hatalar if siki else s.uyarilar).append("<styles> öğesi yok" + (" (<style> sarmalayıcı yanlış etiket)" if kok.find("style") is not None else ""))
    elif siki and "hvl-default" not in stil_adlari:
        s.hatalar.append("Sıkı biçim: 'hvl-default' stili yok")
    resolver = elemanlar.get("resolver")
    if resolver and stil_adlari and resolver not in stil_adlari:
        s.uyarilar.append(f"elements resolver '{resolver}' stillerde tanımlı değil")
    if kok.find("properties") is None or kok.find("properties").find("pageFormat") is None:
        (s.hatalar if siki else s.uyarilar).append("<properties>/<pageFormat> yok")

    n = len(tampon)
    kapsam_imleci = 0
    paragraflar = list(elemanlar.iter("paragraph"))
    s.paragraf = len(paragraflar)
    s.tablo = len(list(elemanlar.iter("table")))
    # Sayfa sonunun içeriği (page-break > content) de metin kaplar: sayılmazsa sayfa sonlu geçerli belge "boşluklu" görünür.
    paragraflar = [p for p in elemanlar.iter() if p.tag == "paragraph" or (p.tag == "page-break" and _run_araliklari(p))]
    for i, p in enumerate(paragraflar):
        for so, ln, etiket in _run_araliklari(p):
            if so is None:
                s.hatalar.append(f"Paragraf {i}: sayısal olmayan offset ({etiket})")
                continue
            if ln < 0 and not siki:
                # Gerçek UYAP dosyalarında görülüyor (kalibrasyon: 800 dosyada 10); UYAP bunları açıyor
                s.uyarilar.append(f"Paragraf {i}: {etiket} negatif uzunluk ({ln})")
            elif so < 0 or ln < 0 or so + ln > n:
                s.hatalar.append(f"Paragraf {i}: {etiket} offset {so}+{ln} metin uzunluğunu ({n}) aşıyor")
            elif siki:
                if so != kapsam_imleci:
                    s.hatalar.append(f"Sıkı biçim: paragraf {i} run'ı {so}'dan başlıyor, beklenen {kapsam_imleci} (boşluk/örtüşme)")
                kapsam_imleci = so + ln
        for c in p:
            r = c.get("resolver")
            if r and stil_adlari and r not in stil_adlari:
                s.uyarilar.append(f"Paragraf {i}: tanımsız stil '{r}'")
                break
    if kesirli := sorted({c.get("size") for c in elemanlar.iter() if "." in (c.get("size") or "")}):
        s.uyarilar.append(f"Tamsayı olmayan punto ({', '.join(kesirli[:5])}): editör 12 punto çizer")
    if siki:
        # UYAP Editör'ün kaydettiği belgede metnin son satır sonu hiçbir run'a bağlı olmayabilir (kapsanmayan tek
        # karakter '\n'). Yalnız bu tek son '\n' tolere edilir.
        if not (kapsam_imleci == n or (kapsam_imleci == n - 1 and tampon.endswith("\n"))):
            s.hatalar.append(f"Sıkı biçim: run'lar metnin {kapsam_imleci}/{n} karakterini kapsıyor")
        for i, p in enumerate(paragraflar):
            runs = _run_araliklari(p)
            # Satır sonu ayrı 1 karakterlik run'da (yazıcının varsayılanı) VEYA son run'ın içinde (UYAP Editör'ün
            # etiket satırlarında yaptığı: ": değer⏎"). Son paragraf da kendi satır sonunu taşımalı: editör
            # çıktısında kapsanmayan '\n' son paragrafın satır sonuna EK bir karakterdir ("son paragraf açık"
            # istisnası yazıcının son satır sonunu unutmasını gizlerdi).
            son = tampon[runs[-1][0]:runs[-1][0] + runs[-1][1]] if runs and runs[-1][0] is not None else ""
            if not runs or not son.endswith("\n"):
                s.hatalar.append(f"Sıkı biçim: paragraf {i} satır sonuyla bitmiyor")
                break
            if "\n" in son[:-1] or any("\n" in tampon[a:a + b] for a, b, _ in runs[:-1] if a is not None):
                s.hatalar.append(f"Sıkı biçim: paragraf {i} içinde satır sonu var (her satır ayrı paragraf olmalı)")
                break
    if len(s.hatalar) > 50:
        s.hatalar = s.hatalar[:50] + [f"... ve {len(s.hatalar) - 50} hata daha"]
    return s


def main(argv: list | None = None) -> int:
    import argparse
    import sys
    for akis in (sys.stdout, sys.stderr):
        try:
            akis.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="UDF yapı doğrulayıcı (çevrimdışı)")
    ap.add_argument("dosyalar", nargs="+", type=Path)
    ap.add_argument("--siki", action="store_true", help="Bu depodaki yazıcının kanıtlı biçimini zorunlu tut")
    a = ap.parse_args(argv)
    kod = 0
    for d in a.dosyalar:
        r = udf_dogrula(d, siki=a.siki)
        durum = "GEÇERLİ" if r.gecerli else "HATALI"
        print(f"{durum}: {d.name} (format {r.format_id or '-'}, {r.paragraf} paragraf, {r.tablo} tablo"
              f"{', e-imzalı' if r.imzali else ''})")
        for h in r.hatalar:
            print(f"  HATA: {h}")
        for u in r.uyarilar:
            print(f"  uyarı: {u}")
        if not r.gecerli:
            kod = 2
    return kod


if __name__ == "__main__":
    raise SystemExit(main())
