"""Editörün doğru bastığı resim kipleri / picture modes the UYAP editor prints correctly.

Ölçüm (26.12.2026): UYAP Doküman Editörü gri tonlu resmi soluk basar (koyuluk %62 → %37), 16 ya da daha az renkli paleti yalnız siyah
ve beyaza indirir (açık yazı kaybolur), CMYK JPEG'in rengini kaydırır. RGB, 256 renkli palet ve 1 bit resim doğru basılır.
UDF'e resim koyan ve UDF'i editöre bastıran her yol bu modülü kullanır."""
from __future__ import annotations

import base64
import io
import re
import zipfile
from pathlib import Path

from ._log import logger
from ._safety import content_oku

_TANINAN = (b"\x89PNG", b"\xff\xd8", b"GIF8", b"BM")
_TIFF = (b"II*\0", b"MM\0*")
_VERI = re.compile(rb"""(\b(?:image|bgImage)Data\s*=\s*)(["'])([^"']+)\2""")
_KACIS = re.compile(rb"&#\w+;")                        # base64 içindeki satır sonu kaçışı (&#10;)


def basilir_resim(veri: bytes, sikistirma: int = 6) -> bytes | None:
    """Editörün doğru çizdiği resimler aynen; ötekiler aynı görünüm ve çözünürlükle yeniden kodlanır, çevrilemezse None."""
    taninan = veri.startswith(_TANINAN)
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(veri))
        kip, jpeg, cikti = im.mode, im.format == "JPEG", io.BytesIO()
        if taninan and (kip in ("RGB", "RGBA", "1") or (kip == "P" and len(im.getcolors(256) or range(17)) > 16)):
            return veri
        png = {"format": "PNG", "compress_level": sikistirma}
        if jpeg:                                         # gri taramada kaynağın kendi sıkıştırma tablosu: kalite ve boyut korunur
            tablo = im.quantization.get(0)
            ek = {"qtables": [tablo, tablo]} if kip == "L" and tablo else {"quality": 95}
            im.convert("RGB").save(cikti, "JPEG", dpi=im.info.get("dpi", (96, 96)), **ek)
        elif kip == "1":
            im.save(cikti, **png)
        elif kip == "L" and "transparency" not in im.info:       # kayıpsız ve küçük: 256 tonluk gri palet
            im.convert("P").save(cikti, **png)
        elif kip.startswith("I") or kip == "F":          # 16 bit gri; PIL'in doğrudan çevirmesi tonları kırpar
            im.convert("I").point(lambda v: v / 257).convert("L").convert("P").save(cikti, **png)
        else:
            saydam = kip in ("LA", "PA", "RGBA", "La", "RGBa") or "transparency" in im.info
            im.convert("RGBA" if saydam else "RGB").save(cikti, **png)
        return cikti.getvalue()
    except Exception as e:
        if taninan:                                      # Pillow yok ya da okuyamadı: resim yine de taşınır
            logger.warning(f"Resim yeniden kodlanamadı, aynen bırakıldı: {type(e).__name__}")
            return veri
        return None


def _kip(veri: bytes) -> str | None:
    try:
        from PIL import Image
        return Image.open(io.BytesIO(veri)).mode
    except Exception:
        return None


def basilir_kopya(kaynak: Path, hedef: Path, atla: tuple = ()) -> int:
    """Hazır UDF'in, soluk basılacak resimleri düzeltilmiş kopyasını `hedef`e yazar; kaç resmin düzeltildiğini döndürür.
    Düzeltilecek resim yoksa 0 döner ve dosya yazılmaz. Kaynak UDF değişmez; kopya yalnız PDF basmak içindir (imzası geçmez).
    atla: çağıranın metin içindeki resimlerde kendisinin düzelttiği Pillow kipleri (sayfa zemini resmi yine çevrilir)."""
    with zipfile.ZipFile(kaynak) as z:
        xml = content_oku(z)
        if b"mageData" not in xml:
            return 0
        yapilan: dict[bytes, bytes] = {}                 # her sayfada yinelenen antet resmi bir kez çevrilir
        sayi = 0

        def degistir(m):
            nonlocal sayi
            ham, atlanan = m[3], () if m[1].startswith(b"bg") else atla
            if ham not in yapilan:
                yapilan[ham] = ham
                try:
                    veri = base64.b64decode(_KACIS.sub(b"", ham))
                except ValueError:
                    veri = b""
                if veri.startswith(_TANINAN + _TIFF) and not (atlanan and _kip(veri) in atlanan):
                    yeni = basilir_resim(veri, 1)
                    if yeni and yeni != veri:
                        yapilan[ham] = base64.b64encode(yeni)
            sayi += yapilan[ham] is not ham
            return m[1] + m[2] + yapilan[ham] + m[2]

        yeni_xml = _VERI.sub(degistir, xml)
        if not sayi:
            return 0
        with zipfile.ZipFile(hedef, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as y:
            for b in z.infolist():
                y.writestr(b.filename, yeni_xml if b.filename == "content.xml" else z.read(b))
    return sayi
