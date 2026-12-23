"""Güvenli okuma sınırları / safe-reading limits for untrusted UDF input.

- Zip bombası: content.xml açılmış hâliyle en çok ``UYAP_UDF_MAX_XML_BYTES`` bayt (varsayılan 256 MiB) okunur;
  ZIP başlığındaki boyut yalan söyleyebileceği için okuma akış hâlinde sınırlanır.
- DTD / varlık (entity): UDF'de DOCTYPE kullanılmaz. ``<!DOCTYPE`` ya da ``<!ENTITY`` içeren belge reddedilir; böylece
  XXE ve "billion laughs" lxml kurulu olmasa (standart kütüphane yedeği) da kapalıdır.
"""
from __future__ import annotations

import os
import re
import zipfile

VARSAYILAN_SINIR = 256 * 1024 * 1024
_DTD = re.compile(rb"<!\s*(?:DOCTYPE|ENTITY)", re.IGNORECASE)


class UnsafeInputError(ValueError):
    """Girdi güvenlik sınırını aşıyor / input exceeds a safety limit."""


def xml_siniri() -> int:
    try:
        return max(1, int(os.environ.get("UYAP_UDF_MAX_XML_BYTES", VARSAYILAN_SINIR)))
    except ValueError:
        return VARSAYILAN_SINIR


def dtd_reddet(xml: bytes) -> bytes:
    if _DTD.search(xml[:65536]) or _DTD.search(xml):
        raise UnsafeInputError("DOCTYPE/ENTITY bildirimi içeren XML reddedildi (UDF'de kullanılmaz; XXE koruması)")
    return xml


def docx_denetle(yol) -> None:
    """DOCX'i açmadan önce aynı sınırlar: XML parçalarının açılmış toplamı ve DOCTYPE/ENTITY. Word ikisini de yazmaz;
    lxml varlığı çözmez ama metni varlığın olduğu yerde sessizce keser, bu yüzden belge baştan reddedilir."""
    sinir = toplam = xml_siniri()
    with zipfile.ZipFile(yol) as zf:
        for bilgi in zf.infolist():
            if not bilgi.filename.lower().endswith((".xml", ".rels")):
                continue
            toplam -= bilgi.file_size
            if toplam < 0:
                raise UnsafeInputError(f"DOCX açılmış boyutu sınırı aşıyor ({sinir} bayt; UYAP_UDF_MAX_XML_BYTES)")
            dtd_reddet(zf.read(bilgi))


def content_oku(zf: zipfile.ZipFile, ad: str = "content.xml") -> bytes:
    """content.xml'i boyut sınırıyla ve DTD denetimiyle okur."""
    sinir = xml_siniri()
    if zf.getinfo(ad).file_size > sinir:
        raise UnsafeInputError(f"{ad} açılmış boyutu sınırı aşıyor ({sinir} bayt; UYAP_UDF_MAX_XML_BYTES)")
    with zf.open(ad) as f:
        veri = f.read(sinir + 1)
    if len(veri) > sinir:
        raise UnsafeInputError(f"{ad} açılmış boyutu sınırı aşıyor ({sinir} bayt; UYAP_UDF_MAX_XML_BYTES)")
    return dtd_reddet(veri)
