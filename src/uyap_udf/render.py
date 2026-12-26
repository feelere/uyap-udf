"""UDF -> PDF: UYAP Doküman Editörü'ndeki görünüme yakın çizim (ReportLab).

Saf Python çizicidir; editörün kendisi değildir, piksel eşliği iddia etmez. Alan değerleri (form alanları) belgenin
<data> bölümünden okunur; alan adı yerine değeri basılır.

Editör davranışından çıkarılan kurallar:
- Yazı tipi/punto/kalın/italik/altı çizili/renk run'lardan; eksikse resolver stilinden (edf_*, hvl-default) alınır.
- Sekme: TabSet'teki duraklardan sonraki ilk durağa gider; durak kalmadıysa Swing gibi 5 birim ilerler.
- Satır yüksekliği ~ punto x 1,19; boş paragraf bir satır yüksekliğidir.
- Alan değerinde satır sonu varsa devam satırları sol kenardan başlar.
Bilinen sınırlar: yan yana resim/metin akışı, editörün ekran filigranı ve e-imza paneli çizilmez.
Yazı tipi: Windows yazı tipleri yoksa ölçüsü aynı Liberation/DejaVu yedeklerine düşer (Linux: fonts-liberation).
"""
from __future__ import annotations

import base64
import os
import tempfile
import warnings
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab import rl_config
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate, Spacer, TableStyle
from reportlab.platypus import Image as RLImage
from reportlab.platypus import PageBreak as RLPageBreak
from reportlab.platypus import Paragraph as RLParagraph
from reportlab.platypus import Table as RLTable
from reportlab.platypus.doctemplate import LayoutError

from .models import ImageElement, PageBreak, Paragraph, Table, UDFDocument
from .parser import EN_COK_SUTUN

LEADING_ORANI = 1.19          # Times New Roman satır yüksekliği / punto (editörde ölçüldü)
ALT_BILGI_YER = 84.0          # UYAP alt bilgisi (çizgi, doğrulama metni, QR, n/N) için sayfa altından ayrılan yer
SEKME_VARSAYILAN = 5.0        # Swing: son duraktan sonra sekme 5 birim ilerler
SEKME_ARALIGI = 72.0          # TabSet'i olmayan paragrafta duraklar 72 birimde bir (editörde ölçüldü)
NBSP = "\u00a0"

_FONT_DOSYALARI = {
    # aile (küçük harf): (normal, kalın, italik, kalın-italik)
    "times new roman": ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
    "arial": ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
    "calibri": ("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
    "courier new": ("cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf"),
    "tahoma": ("tahoma.ttf", "tahomabd.ttf", "tahoma.ttf", "tahomabd.ttf"),
    "verdana": ("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"),
    "georgia": ("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"),
    "segoe ui": ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"),
}
# macOS (/System/Library/Fonts/Supplemental) aynı yazı tiplerini "Aile Stil.ttf" adıyla taşır.
_MAC_STIL = ("", " Bold", " Italic", " Bold Italic")
# Ölçüsü aynı açık yedekler (metric-compatible fallbacks): Liberation Serif = Times New Roman, Sans = Arial,
# Mono = Courier New; o da yoksa DejaVu. Helvetica'ya düşmek Türkçe harfleri (ğ ş ı İ) siler, bu yüzden son çaredir.
_YEDEK_DOSYALAR = {
    "times new roman": [("LiberationSerif-Regular.ttf", "LiberationSerif-Bold.ttf", "LiberationSerif-Italic.ttf",
                         "LiberationSerif-BoldItalic.ttf"),
                        ("DejaVuSerif.ttf", "DejaVuSerif-Bold.ttf", "DejaVuSerif-Italic.ttf", "DejaVuSerif-BoldItalic.ttf")],
    "arial": [("LiberationSans-Regular.ttf", "LiberationSans-Bold.ttf", "LiberationSans-Italic.ttf",
               "LiberationSans-BoldItalic.ttf"),
              ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf", "DejaVuSans-Oblique.ttf", "DejaVuSans-BoldOblique.ttf")],
    "courier new": [("LiberationMono-Regular.ttf", "LiberationMono-Bold.ttf", "LiberationMono-Italic.ttf",
                     "LiberationMono-BoldItalic.ttf"),
                    ("DejaVuSansMono.ttf", "DejaVuSansMono-Bold.ttf", "DejaVuSansMono-Oblique.ttf",
                     "DejaVuSansMono-BoldOblique.ttf")],
}


def _font_dizinleri() -> list:
    """Aranacak yazı tipi dizinleri; UYAP_UDF_FONT_DIR (os.pathsep ile ayrılmış) önce gelir."""
    ek = [Path(x) for x in os.environ.get("UYAP_UDF_FONT_DIR", "").split(os.pathsep) if x]
    return ek + [Path(r"C:\Windows\Fonts"), Path("/usr/share/fonts/truetype/msttcorefonts"),
                 Path("/usr/share/fonts/truetype/liberation"), Path("/usr/share/fonts/truetype/liberation2"),
                 Path("/usr/share/fonts/truetype/dejavu"), Path("/usr/share/fonts/liberation"),
                 Path("/usr/share/fonts/dejavu"), Path("/usr/share/fonts/liberation-serif"),
                 Path("/usr/share/fonts/liberation-sans"), Path("/usr/share/fonts/liberation-mono"),
                 Path("/System/Library/Fonts/Supplemental"), Path("/System/Library/Fonts"),
                 Path("/Library/Fonts"), Path.home() / "Library/Fonts", Path.home() / ".fonts",
                 Path.home() / ".local/share/fonts"]


_TURKCE = "ğĞşŞıİçÇöÖüÜ"
_uyarildi = False


def _turkce_destekli(p: Path) -> bool:
    """Dosya Türkçe harflerin hepsinin glifini taşıyor mu (taşımayan yazı tipi PDF'te '■' basar)."""
    try:
        yuz = TTFont("udf-sinama", str(p)).face
        harita = getattr(yuz, "charToGlyph", None)
        return harita is None or all(ord(h) in harita for h in _TURKCE)
    except Exception:
        return False


def _adaylar(a: str, idx: int) -> list:
    """Bir aile ve stil için sırayla denenecek dosya adları: Windows adı, macOS adı, sonra açık yedekler."""
    liste = []
    if a in _FONT_DOSYALARI:
        aile = " ".join(w.capitalize() for w in a.split())
        liste += [_FONT_DOSYALARI[a][idx], f"{aile}{_MAC_STIL[idx]}.ttf", _FONT_DOSYALARI[a][0], f"{aile}.ttf"]
    for yedek in _YEDEK_DOSYALAR.get(a, []):
        liste += [yedek[idx], yedek[0]]
    return liste


_kayitli: dict[tuple[str, bool, bool], str] = {}


def _font_bul(dosya: str) -> Path | None:
    for d in _font_dizinleri():
        p = d / dosya
        if p.exists():
            return p
    return None


def _vera(idx: int) -> Path | None:
    """ReportLab ile her kurulumda gelen Vera: Türkçe harfleri tam, son gömülebilir yedek."""
    import reportlab
    p = Path(reportlab.__file__).parent / "fonts" / ("Vera.ttf", "VeraBd.ttf", "VeraIt.ttf", "VeraBI.ttf")[idx]
    return p if p.exists() else None


def font_adi(aile: str, kalin: bool, italik: bool) -> str:
    """ReportLab'e kayıtlı yazı tipi adı. Bilinmeyen aile Times New Roman'a düşer (UDF varsayılanı)."""
    anahtar = (aile.lower().strip(), bool(kalin), bool(italik))
    if anahtar in _kayitli:
        return _kayitli[anahtar]
    a = anahtar[0] if anahtar[0] in _FONT_DOSYALARI else "times new roman"
    idx = (1 if kalin else 0) + (2 if italik else 0)
    ad = f"udf-{a.replace(' ', '')}-{idx}"
    if ad not in pdfmetrics.getRegisteredFontNames():
        p = next((x for x in map(_font_bul, _adaylar(a, idx)) if x is not None and _turkce_destekli(x)), None)
        if p is None and a != "times new roman":
            return font_adi("Times New Roman", kalin, italik)
        if p is None:
            p = _vera(idx)
        if p is None:
            # Türkçe glifli hiçbir yazı tipi yok: PDF yine üretilir ama ğ ş ı İ '■' çıkar. Sessiz kalmaz, bir kez uyarır.
            global _uyarildi
            if not _uyarildi:
                _uyarildi = True
                warnings.warn("uyap-udf: Türkçe harfli TrueType yazı tipi bulunamadı (Times New Roman, Liberation, "
                              "DejaVu); PDF'te ğ ş ı İ görünmeyecek. Linux: `apt install fonts-liberation`; ya da "
                              "UYAP_UDF_FONT_DIR ile yazı tipi dizini verin. / No TrueType font with Turkish glyphs "
                              "found; set UYAP_UDF_FONT_DIR or install fonts-liberation.", RuntimeWarning, stacklevel=3)
            ad = "Helvetica-Bold" if kalin else "Helvetica"
        else:
            pdfmetrics.registerFont(TTFont(ad, str(p)))
    _kayitli[anahtar] = ad
    return ad


def _stil_anahtari(r) -> tuple:
    return (r.family, r.size, bool(r.bold), bool(r.italic), bool(r.underline), bool(getattr(r, "strikethrough", False)), r.superscript, r.subscript,
            r.foreground, r.background)


def _renk(v: int | None) -> str | None:
    if v is None:
        return None
    v &= 0xFFFFFF
    return f"#{v:06x}"


def _hizala(a: int):
    return {0: TA_LEFT, 1: TA_CENTER, 2: TA_RIGHT, 3: TA_JUSTIFY}.get(a, TA_LEFT)


def _sonraki_durak_hizali(x: float, tabset: list[tuple[float, int]]):
    """x ve duraklar paragrafın sol girintisinden ölçülür (editörde ölçüldü, 26.12.2026)."""
    if not tabset:
        return (x + 0.01) // SEKME_ARALIGI * SEKME_ARALIGI + SEKME_ARALIGI, 0
    for konum, hiza in tabset:
        if konum > x + 0.01:
            return konum, hiza
    return None


def _bosluklari_koru(metin: str) -> str:
    """ReportLab ardışık boşlukları tek yapar; UDF'te hizalama için çok boşluk kullanılır: tek boşluk dışındakileri NBSP yap."""
    cikti: list[str] = []
    i = 0
    n = len(metin)
    while i < n:
        if metin[i] == " ":
            j = i
            while j < n and metin[j] == " ":
                j += 1
            uzun = j - i
            cikti.append(" " if (uzun == 1 and i > 0 and j < n) else NBSP * uzun)
            i = j
        else:
            cikti.append(metin[i])
            i += 1
    return "".join(cikti)


class Cizici:
    def __init__(self, doc: UDFDocument, gecici: Path):
        self.doc = doc
        self.gecici = gecici
        self._resim_no = 0
        pf = doc.page_format
        yatay = pf.paperOrientation == 2
        self.sayfa = landscape(A4) if yatay else A4
        self.sol = pf.leftMargin if pf.leftMargin else 42.5
        self.sag = pf.rightMargin if pf.rightMargin else 28.3
        self.ust = pf.topMargin if pf.topMargin else 28.3
        self.alt = pf.bottomMargin if pf.bottomMargin else 28.3
        self.genislik = self.sayfa[0] - self.sol - self.sag
        self.uyap_alt = bool(doc.web_id or doc.dogrulama_kodu)
        if self.uyap_alt:
            self.alt = max(self.alt, ALT_BILGI_YER)     # UYAP doğrulama alt bilgisi için yer

    # ------------------------------------------------------------------ paragraf
    def _punto(self, p: Paragraph) -> float:
        boyutlar = [r.size for r in p.runs if r.size]
        return max(boyutlar) if boyutlar else 12.0

    def paragraf_isaretle(self, p: Paragraph) -> tuple[str, float]:
        """Paragrafı ReportLab işaretlemesine çevirir. Dönüş: (işaretleme, en büyük punto)."""
        buf = self.doc.content_buffer
        # 1) run'ları sekme/satır sonu ayraçlarında parçala: (parça, run)
        jeton: list[tuple[str, object]] = []
        for r in p.runs:
            metin = r.resolve_text(buf)
            if not metin:
                continue
            for parca in _bol(metin):
                jeton.append((parca, r))
        # Aynı biçimli komşu metin parçalarını birleştir: ReportLab parça (<font>) sınırında kelimeyi ortadan bölebiliyor
        # ("keli" / "me"); UDF'te bir kelime birden çok run'a bölünmüş olabilir (yazım denetimi/düzenleme izi).
        birlesik: list[tuple[str, object]] = []
        for parca, r in jeton:
            if birlesik and parca not in ("\t", "\n") and birlesik[-1][0] not in ("\t", "\n") and _stil_anahtari(birlesik[-1][1]) == _stil_anahtari(r):
                birlesik[-1] = (birlesik[-1][0] + parca, birlesik[-1][1])
            else:
                birlesik.append((parca, r))
        jeton = birlesik
        x = p.FirstLineIndent or 0          # sol girintiden ölçülür: sekme durakları da oradan başlar
        sol_x = p.Hanging or 0
        en_buyuk = 0.0
        cikti: list[str] = []
        for k, (parca, r) in enumerate(jeton):
            fn = font_adi(r.family, r.bold, r.italic)
            en_buyuk = max(en_buyuk, r.size)
            if parca == "\t":
                hedef = _sonraki_durak_hizali(x, p.tabset)
                if hedef is None:
                    adv = SEKME_VARSAYILAN
                else:
                    durak, hiza = hedef
                    adv = durak - x
                    if hiza in (1, 2):    # sağ / orta: sonraki parçanın genişliği kadar geri
                        w = 0.0
                        for p2, r2 in jeton[k + 1:]:
                            if p2 in ("\t", "\n"):
                                break
                            w += pdfmetrics.stringWidth(p2, font_adi(r2.family, r2.bold, r2.italic), r2.size)
                        adv = durak - x - (w if hiza == 1 else w / 2)
                        if adv < 0.5:
                            adv = SEKME_VARSAYILAN
                adv = max(adv, 0.5)
                # Sekme = NBSP dizisi: tam sayıda normal boşluk + kalan için küçültülmüş tek boşluk (punto hiç büyütülmez,
                # aksi halde satır yüksekliği/taban çizgisi kayar).
                bw = pdfmetrics.stringWidth(NBSP, fn, r.size) or r.size * 0.25
                tam = int(adv // bw)
                kalan = adv - tam * bw
                parca_isaret = (NBSP * tam) if tam else ""
                if kalan > 0.3:
                    parca_isaret += f'</font><font name="{fn}" size="{kalan / bw * r.size:.3f}">{NBSP}'
                cikti.append(f'<font name="{fn}" size="{r.size:g}">{parca_isaret}</font>')
                x += adv
                continue
            if parca == "\n":
                cikti.append("<br/>")
                x = sol_x
                continue
            aci, kapa = [], []
            ozel = f'<font name="{fn}" size="{r.size:g}"'
            renk = _renk(r.foreground) if r.foreground is not None else None
            if renk and renk != "#000000":
                ozel += f' color="{renk}"'
            arka = _renk(r.background) if r.background is not None else None
            if arka and arka != "#ffffff":
                ozel += f' backColor="{arka}"'
            ozel += ">"
            aci.append(ozel)
            kapa.insert(0, "</font>")
            if r.underline:
                aci.append("<u>")
                kapa.insert(0, "</u>")
            if r.strikethrough:
                aci.append("<strike>")
                kapa.insert(0, "</strike>")
            if r.superscript or r.subscript:
                aci.append("<super>" if r.superscript else "<sub>")
                kapa.insert(0, "</super>" if r.superscript else "</sub>")
            cikti.append("".join(aci) + escape(_bosluklari_koru(parca)) + "".join(kapa))
            x += pdfmetrics.stringWidth(parca, fn, r.size)
        return "".join(cikti), en_buyuk

    def paragraf_akisi(self, p: Paragraph, genislik: float) -> list:
        """Bir UDF paragrafı -> flowable listesi."""
        akis: list = []
        metin, buyuk = self.paragraf_isaretle(p)
        # paragraf sonundaki satır sonu run'ı metne <br/> eklememeli (stripping: baştaki/sondaki)
        while metin.endswith("<br/>"):
            metin = metin[:-5]
        for img in p.images:
            f = self._resim(img, genislik)
            if f is not None:
                akis.append(f)
        punto = buyuk or self._satir_sonu_punto(p)
        ls = p.LineSpacing if (p.LineSpacing and 0 < p.LineSpacing < 3) else 0.0
        leading = punto * LEADING_ORANI * (1.0 + ls)
        onde = (p.SpaceBefore or 0)
        sonda = (p.SpaceAfter or 0)
        if not metin.strip() or not _gorunur(metin):
            if not p.images:
                akis.append(Spacer(1, leading + onde + sonda))
            return akis
        stil = ParagraphStyle("udf", fontName=font_adi("Times New Roman", False, False), fontSize=punto, leading=leading,
                              alignment=_hizala(p.Alignment), leftIndent=(p.LeftIndent or 0) + (p.Hanging or 0), rightIndent=p.RightIndent or 0,
                              firstLineIndent=(p.FirstLineIndent or 0) - (p.Hanging or 0), spaceBefore=onde, spaceAfter=sonda,
                              allowWidows=1, allowOrphans=1, splitLongWords=1)
        if p.isaret:        # editör numarayı sol girintinin 17 pt gerisine yazar (ölçüldü)
            stil.bulletFontName, stil.bulletFontSize = font_adi("Times New Roman", False, False), punto
            stil.bulletIndent = max(0.0, (p.LeftIndent or 0) - 17)
        akis.append(RLParagraph(metin, stil, bulletText=p.isaret or None))
        return akis

    def _satir_sonu_punto(self, p: Paragraph) -> float:
        for r in p.runs:
            if r.size:
                return r.size
        return 12.0

    def _resim(self, img: ImageElement, azami: float):
        try:
            veri = base64.b64decode(img.image_data)
            self._resim_no += 1
            yol = self.gecici / f"r{self._resim_no}.bin"
            yol.write_bytes(veri)
            r = RLImage(str(yol))
            w = img.width or r.imageWidth
            h = img.height or r.imageHeight
            if w > azami:
                h, w = h * azami / w, azami
            boy = self.sayfa[1] - self.ust - self.alt - 20    # sayfadan uzun resim çizimi LayoutError ile durdururdu
            if h > boy:
                w, h = w * boy / h, boy
            r.drawWidth, r.drawHeight = w, h
            r.hAlign = "LEFT"
            return r
        except Exception:
            return RLParagraph("[GÖRSEL]", ParagraphStyle("g", fontName=font_adi("Times New Roman", False, False), fontSize=10))

    # -------------------------------------------------------------------- tablo
    def tablolar(self, t: Table) -> list:
        """UDF satırı kendi columnSpans'ını taşıyabilir (birleşik hücre, gerçek belgelerde sık): sütun düzeni değişen her
        satır öbeği ayrı tablo olarak alt alta çizilir. Dikey birleşme varsa bölünmez."""
        obekler: list = []
        bolunur = all(c.rowspan == 1 for r in t.rows for c in r.cells)
        for r in t.rows:
            oran = r.columnSpans if bolunur and len(r.columnSpans) == len(r.cells) else t.columnSpans
            if not obekler or obekler[-1].columnSpans != oran:
                obekler.append(Table(columnCount=len(oran) if oran is not t.columnSpans else t.columnCount,
                                     columnSpans=oran, border=t.border))
            obekler[-1].rows.append(r)
        return [x for x in map(self.tablo, obekler) if x is not None]

    def tablo(self, t: Table) -> RLTable | None:
        if not t.rows:
            return None
        n = max(t.columnCount or 1, max((max(min(sum(c.colspan for c in r.cells), EN_COK_SUTUN), len(r.cells)) for r in t.rows), default=1))
        gen = [w for w in (t.columnSpans or []) if w and w > 0]
        if len(gen) == n:
            toplam = sum(gen)      # columnSpans yüzde (toplam ~100) olarak gelir; orantılı dağıt
            sutun = [w * self.genislik / toplam for w in gen]
        else:
            sutun = [self.genislik / n] * n
        dolgu = min(3.0, min(sutun) / 4)      # çok dar sütunda iç boşluk sütundan geniş olmasın (ReportLab durur)
        veri: list[list] = []
        komut = [("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), dolgu), ("RIGHTPADDING", (0, 0), (-1, -1), dolgu),
                 ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
        if t.border == "borderCell" and not any(c.border == "borderNone" for r in t.rows for c in r.cells):
            komut.append(("GRID", (0, 0), (-1, -1), 0.5, colors.black))
        elif t.border in ("borderTable", "borderRow"):
            komut.append(("BOX", (0, 0), (-1, -1), 0.5, colors.black))
            if t.border == "borderRow":
                komut.append(("LINEBELOW", (0, 0), (-1, -2), 0.5, colors.black))
        ayrilmis = set()
        for ri, row in enumerate(t.rows):
            satir: list = []
            ci = 0
            for cell in row.cells:
                while (ri, ci) in ayrilmis:
                    satir.append("")
                    ci += 1
                if ci >= n:
                    break
                gen_h = sum(sutun[ci:ci + cell.colspan]) - 2 * dolgu
                ic: list = []
                for p in cell.paragraphs:
                    ic.extend(self.paragraf_akisi(p, gen_h))
                satir.append(ic or "")
                if (cell.border or t.border) == "borderCell":
                    komut.append(("BOX", (ci, ri), (min(ci + cell.colspan - 1, n - 1), min(ri + cell.rowspan, len(t.rows)) - 1), 0.5, colors.black))
                if cell.bgColor is not None:
                    komut.append(("BACKGROUND", (ci, ri), (ci, ri), colors.HexColor(_renk(cell.bgColor))))
                if cell.colspan > 1 or cell.rowspan > 1:
                    komut.append(("SPAN", (ci, ri), (min(ci + cell.colspan - 1, n - 1), min(ri + cell.rowspan, len(t.rows)) - 1)))
                    for dr in range(cell.rowspan):
                        for dc in range(cell.colspan):
                            if dr or dc:
                                ayrilmis.add((ri + dr, ci + dc))
                for _ in range(cell.colspan - 1):
                    satir.append("")
                ci += cell.colspan
            while len(satir) < n:
                satir.append("")
            veri.append(satir[:n])
        tbl = RLTable(veri, colWidths=sutun, repeatRows=0, hAlign="LEFT", splitInRow=1)   # sayfadan uzun satır bölünür
        tbl.setStyle(TableStyle(komut))
        return tbl

    # ------------------------------------------------------------ üst/alt bilgi
    def _ustalt_akis(self, hf) -> list:
        akis: list = []
        if hf is None:
            return akis
        for e in hf.elements or hf.paragraphs:
            akis.extend(self.tablolar(e) if isinstance(e, Table) else self.paragraf_akisi(e, self.genislik))
        return akis

    def _sayfa_no_ciz(self, canvas, hf, taban: float) -> None:
        no = hf.sayfa_no
        metin = f"{no.on_metin}{canvas.getPageNumber()}" + (f"{no.ayrac}{self._toplam_sayfa or '?'}" if no.toplam else "")
        fn = font_adi(no.run.family, no.run.bold, no.run.italic)
        canvas.setFont(fn, no.run.size)
        canvas.setFillColor(colors.HexColor(_renk(no.run.foreground) or "#000000"))
        bos = self.genislik - pdfmetrics.stringWidth(metin, fn, no.run.size)
        canvas.drawString(self.sol + bos * (0, 0.5, 1)[no.hiza], taban, metin)

    def _uyap_alt_bilgi(self, canvas) -> None:
        """UYAP'ın kendi PDF'indeki alt bilgi: ince çizgi, 6 pt doğrulama metni (kod daktilo yazısı), sağda QR, çizgi üstünde n/N."""
        sw, sh = self.sayfa
        sol, sag = self.sol, sw - self.sag
        canvas.saveState()
        y_cizgi = 40.0
        canvas.setLineWidth(0.5)
        canvas.setStrokeColor(colors.black)
        canvas.line(sol, y_cizgi, sag, y_cizgi)
        qr_boy = 40.0
        # doğrulama metni (QR'ın solunda, çizginin altında)
        if self.doc.web_id:
            x = sol
            y = y_cizgi - 8.0
            parcalar = [("UYAP Bilişim Sistemindeki bu dokümana http://vatandas.uyap.gov.tr adresinden ", "Times New Roman", 6.0),
                        (self.doc.web_id, "Courier New", 8.0),
                        (" ile erişebilirsiniz", "Times New Roman", 6.0)]
            for metin, aile, boyut in parcalar:
                fn = font_adi(aile, False, False)
                canvas.setFont(fn, boyut)
                canvas.drawString(x, y, metin)
                x += pdfmetrics.stringWidth(metin, fn, boyut)
        # sayfa numarası n/N (N bilinmiyor: sayfa sonunda ikinci geçişte doldurulur -> yer tutucu)
        canvas.setFont(font_adi("Arial", False, False), 11)
        canvas.drawRightString(sag, y_cizgi + 36.0, f"{canvas.getPageNumber()}/{self._toplam_sayfa or '?'}")
        # QR
        if self.doc.dogrulama_kodu:
            try:
                from reportlab.graphics import renderPDF
                from reportlab.graphics.barcode import qr
                from reportlab.graphics.shapes import Drawing
                w = qr.QrCodeWidget("https://evrakdogrula.uyap.gov.tr/" + self.doc.dogrulama_kodu, barLevel="L", barBorder=0)
                x0, y0, x1, y1 = w.getBounds()
                d = Drawing(qr_boy, qr_boy, transform=[qr_boy / (x1 - x0), 0, 0, qr_boy / (y1 - y0), 0, 0])
                d.add(w)
                renderPDF.draw(d, canvas, sag - qr_boy, y_cizgi - 16.0)
            except Exception:
                pass
        canvas.restoreState()

    def olustur(self, hedef: Path) -> None:
        self._toplam_sayfa = 0
        self._olustur_bir(hedef)
        if self._toplam_sayfa and (self.uyap_alt or any(b and b.sayfa_no and b.sayfa_no.toplam for b in (self.doc.header, self.doc.footer))):   # N artık biliniyor: yeniden çiz
            self._olustur_bir(hedef)

    def _olustur_bir(self, hedef: Path) -> None:
        story: list = []
        for e in self.doc.elements:
            if isinstance(e, Paragraph):
                story.extend(self.paragraf_akisi(e, self.genislik))
            elif isinstance(e, Table):
                story.extend(self.tablolar(e))
            elif isinstance(e, PageBreak):
                if e.etkin:                      # editör etkisiz page-break'te sayfa kesmez (bkz. PageBreak.etkin)
                    # Spacer: yeni sayfa boş kalsa da sayılır (editör sondaki ve ardışık kesmede boş sayfa üretir; ölçüldü).
                    story.extend([RLPageBreak(), Spacer(1, 0.01)])
            elif isinstance(e, ImageElement):
                f = self._resim(e, self.genislik)
                if f is not None:
                    story.append(f)
        if not story:
            story.append(Spacer(1, 12))
        ust = self._ustalt_akis(self.doc.header)
        alt = self._ustalt_akis(self.doc.footer)
        sayfa = self.sayfa
        genislik = self.genislik
        sol = self.sol

        def ciz_ustalt(canvas, _d):
            canvas.saveState()
            y = sayfa[1] - (self.doc.page_format.headerFOffset or 20)
            baslik_var = canvas.getPageNumber() >= (self.doc.header.start_page if self.doc.header else 1)
            for f in (ust if baslik_var else []):
                w, h = f.wrap(genislik, sayfa[1])
                y -= h
                f.drawOn(canvas, sol, y)
            if ust and baslik_var and self.doc.header.sayfa_no:
                self._sayfa_no_ciz(canvas, self.doc.header, y + 3)
            # UYAP alt bilgisi varsa belgenin kendi alt bilgi paragrafları (ör. 'Bu Evrak, 5070 Sayılı…') çizginin üstüne gelir
            y = 46.0 if self.uyap_alt else (self.doc.page_format.footerFOffset or 20)
            if alt and self.doc.footer.sayfa_no and not self.uyap_alt:       # UYAP alt bilgisi kendi numarasını çizer
                self._sayfa_no_ciz(canvas, self.doc.footer, y + 3)
            gen_alt = genislik - 48 if self.uyap_alt else genislik
            for f in reversed(alt):
                w, h = f.wrap(gen_alt, sayfa[1])
                f.drawOn(canvas, sol, y)
                y += h
            canvas.restoreState()
            if self.uyap_alt:
                self._uyap_alt_bilgi(canvas)

        d = BaseDocTemplate(str(hedef), pagesize=sayfa, leftMargin=self.sol, rightMargin=self.sag, topMargin=self.ust,
                            bottomMargin=self.alt, title="", author="")
        def sablon(ad: str, tepe: float, sonraki: str) -> PageTemplate:
            c = Frame(self.sol, self.alt, genislik, sayfa[1] - tepe - self.alt, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f")
            return PageTemplate(id=ad, frames=[c], onPage=ciz_ustalt, autoNextPageTemplate=sonraki)

        # Üst bilgi kenar boşluğuna sığmıyorsa gövde onun altından başlar (editör ve Word gibi); en çok sayfanın yarısı.
        boy = (self.doc.page_format.headerFOffset or 20) + sum(f.wrap(genislik, sayfa[1])[1] for f in ust) if ust else 0
        tepe = max(self.ust, min(boy, sayfa[1] / 2 - self.alt))
        ilk_bos = bool(self.doc.header and self.doc.header.start_page > 1)
        d.addPageTemplates([sablon("ilk", self.ust if ilk_bos else tepe, "p"), sablon("p", tepe, "p")])
        eski, rl_config.useA85 = rl_config.useA85, 0     # ReportLab resmi saf Python'la metne çevirip yazar: taramada dakikalar sürüyordu
        try:
            d.build(story)
        finally:
            rl_config.useA85 = eski
        self._toplam_sayfa = d.page


def _bol(metin: str):
    """Metni '\\t' ve '\\n' ayraçlarında böler; ayraçlar kendi parçası olur."""
    cikti: list[str] = []
    tampon: list[str] = []
    for ch in metin:
        if ch in "\t\n":
            if tampon:
                cikti.append("".join(tampon))
                tampon = []
            cikti.append(ch)
        elif ch == "\r":
            continue
        else:
            tampon.append(ch)
    if tampon:
        cikti.append("".join(tampon))
    return cikti


def _gorunur(isaret: str) -> bool:
    """İşaretleme yalnız boşluk/NBSP/sekme/etiketten mi oluşuyor? (boş paragraf = yalnız satır yüksekliği)"""
    import re
    if "<u>" in isaret and (NBSP in isaret or " " in isaret):
        return True          # altı çizili boşluk = doldurma çizgisi
    duz = re.sub(r"<[^>]+>", "", isaret).replace(NBSP, "").replace("&nbsp;", "").strip()
    return bool(duz)


def udf_pdf_olustur(doc: UDFDocument, hedef: Path) -> None:
    with tempfile.TemporaryDirectory(prefix="udfpdf_") as g:
        try:
            Cizici(doc, Path(g)).olustur(Path(hedef))
        except LayoutError as e:         # ör. kenar boşlukları sayfadan büyük: yığın dökümü yerine tek satır neden
            raise ValueError("belgedeki ölçüler sayfaya sığmıyor / measurements do not fit the page: "
                             + str(e).splitlines()[0][:200]) from e
