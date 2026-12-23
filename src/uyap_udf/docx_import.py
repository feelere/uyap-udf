"""DOCX → UDF Converter.

Reads a .docx file and produces a proper .udf (ZIP + content.xml) with:
- Content buffer (all text in a CDATA block)
- Elements with startOffset/length references
- Paragraph formatting (alignment, indentation, line spacing)
- Text formatting (font, size, bold, italic, underline, color)
- Tables with cells
- Images as base64
- Header/footer support
- Page format from section properties
- Style definitions
"""
from __future__ import annotations

import base64
import io
import re
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph as DocxPara
from docx.text.run import Run

from ._docx_bicim import Bicimler, _par_ozellikleri
from ._log import logger
from ._safety import docx_denetle
from .basilir import basilir, tam_punto

BOS_PARAGRAF = '<paragraph Alignment="0">{}</paragraph>'

# ── helpers ─────────────────────────────────────────────────────────

def _pt(twip: float) -> float:
    return round(twip / 20.0, 2)


def _line_spacing(line: float | None, kural: str) -> float:
    """Word satır aralığı → UDF LineSpacing. UDF'te değer EK orandır (0.0 = tek, 0.5 = bir buçuk satır); Word çarpanı (1.5)
    aynen yazılırsa satırlar iki buçuk kat açılır. Kesin aralık (punto) 12 puntonun tek satır yüksekliğine oranlanır."""
    if line is None:
        return 0.0
    carpan = line / 240.0 if kural == "auto" else line / 20.0 / (12.0 * 1.15)
    return round(max(0.0, carpan - 1.0), 2)


def _oge_metni(oge) -> str:
    """Run içindeki tek öğenin görünen metni (sekme, bölünmez tire ve simge dahil)."""
    ad = oge.tag.rsplit("}", 1)[-1] if isinstance(oge.tag, str) else ""
    if ad == "t":
        return (oge.text or "").replace("\r", " ").replace("\n", " ")
    if ad == "sym":                                      # Wingdings vb. özel alan kodu: harf karşılığı yok
        return "•"
    return {"tab": "\t", "ptab": "\t", "noBreakHyphen": "-"}.get(ad, "")


def _emu_to_points(emu: int | None) -> float:
    if emu is None:
        return 0.0
    return emu / 12700.0


# ── main converter ───────────────────────────────────────────────────

def _tek(deger: str) -> str:
    """Öznitelik değeri: tırnak da kaçar (yazı tipi adında tırnak geçen belge bozuk XML üretiyordu)."""
    return escape(deger, {'"': "&quot;"})


_HIZALAR = {"start": "left", "end": "right", "left": "left", "right": "right", "center": "center"}
_OLCULER = {"ind": ("left", "right", "start", "end", "firstLine", "hanging"), "spacing": ("before", "after", "line"),
            "pgMar": ("left", "right", "top", "bottom", "header", "footer", "gutter"), "pgSz": ("w", "h")}
_BIRIM = {"": 1, "pt": 20, "in": 1440, "cm": 1440 / 2.54, "mm": 1440 / 25.4, "pc": 240, "pi": 240}


def _onar(document) -> None:
    """python-docx'in tanımadığı ama Word'ün açtığı değerler bellekte düzeltilir. Gerçek büro belgesinde jc="start" bütün
    çevirmeyi durduruyordu; ondalıklı ya da birimli ölçü de aynı hatayı verir. Dosyaya yazılmaz."""
    kokler = [document.element] + [k._element for b in document.sections for k in (b.header, b.footer) if not k.is_linked_to_previous]
    kokler += [document.styles.element] + [r.target_part._element for r in document.part.rels.values()
                                           if r.reltype.endswith("/numbering") and hasattr(r.target_part, "_element")]
    for kok in kokler:
        for jc in kok.iter(qn("w:jc")):
            deger = jc.get(qn("w:val"), "")
            jc.set(qn("w:val"), _HIZALAR.get(deger, "both" if deger else "left"))
        for etiket, adlar in _OLCULER.items():
            for e in kok.iter(qn(f"w:{etiket}")):
                for ad in adlar:
                    v = e.get(qn(f"w:{ad}"))
                    if v is None:
                        continue
                    m = re.fullmatch(r"\s*(-?\d+(?:\.\d+)?)(pt|in|cm|mm|pc|pi|)\s*", v)
                    if m is None:
                        del e.attrib[qn(f"w:{ad}")]
                    else:
                        e.set(qn(f"w:{ad}"), str(round(float(m[1]) * _BIRIM[m[2]])))
                for yeni, eski in (("start", "left"), ("end", "right")):
                    v = e.get(qn(f"w:{yeni}"))
                    if v is not None and e.get(qn(f"w:{eski}")) is None:
                        e.set(qn(f"w:{eski}"), v)


_SARAN = ("w:hyperlink", "w:ins", "w:moveTo", "w:smartTag", "w:fldSimple", "w:customXml")


def _runlar(kap):
    """Paragrafın görünen run'ları: köprü, izlenen ekleme, alan ve içerik denetimi içindekiler dahil; silinen metin hariç
    (python-docx'in `paragraph.runs` listesi yalnız doğrudan çocukları verir, köprü metni kaybolurdu)."""
    for c in kap:
        if c.tag == qn("w:r"):
            yield c
        elif c.tag in {qn(x) for x in _SARAN}:
            yield from _runlar(c)
        elif c.tag == qn("w:sdt"):
            icerik = c.find(qn("w:sdtContent"))
            if icerik is not None:
                yield from _runlar(icerik)


def _sayi_yaz(n: int, bicim: str) -> str:
    if bicim in ("lowerLetter", "upperLetter"):
        s = chr(97 + (n - 1) % 26) * ((n - 1) // 26 + 1)
        return s.upper() if bicim == "upperLetter" else s
    if bicim in ("lowerRoman", "upperRoman"):
        s = ""
        for d, h in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
                     (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            s += h * (n // d)
            n %= d
        return s.upper() if bicim == "upperRoman" else s
    return f"{n:02d}" if bicim == "decimalZero" else str(n)


class _Numara:
    """Word numaralandırması paragraf metninde yoktur (numbering.xml'dedir); numara metin olarak yazılmazsa «1.» kaybolur."""

    def __init__(self, document):
        self.soyut, self.num, self.sayac, self.gorulen = {}, {}, {}, set()
        kok = next((r.target_part._element for r in document.part.rels.values()
                    if r.reltype.endswith("/numbering") and hasattr(r.target_part, "_element")), None)
        if kok is None:
            return
        for a in kok.findall(qn("w:abstractNum")):
            self.soyut[a.get(qn("w:abstractNumId"))] = {lv.get(qn("w:ilvl")): lv for lv in a.findall(qn("w:lvl"))}
        for n in kok.findall(qn("w:num")):
            basla = {o.get(qn("w:ilvl")): int(o.find(qn("w:startOverride")).get(qn("w:val")))
                     for o in n.findall(qn("w:lvlOverride")) if o.find(qn("w:startOverride")) is not None}
            self.num[n.get(qn("w:numId"))] = (n.find(qn("w:abstractNumId")).get(qn("w:val")), basla)

    @staticmethod
    def _deger(ust, ad, varsayilan):
        e = ust.find(qn(ad)) if ust is not None else None
        return e.get(qn("w:val"), varsayilan) if e is not None else varsayilan

    def _numpr(self, para):
        """(numId, düzey): paragrafın kendisinden, yoksa stil zincirinden."""
        ppr, stil = para._p.pPr, para.style
        numid = duzey = None
        for _ in range(50):                              # kendine dayanan stil (basedOn döngüsü) çevirmeyi kilitliyordu
            np = ppr.find(qn("w:numPr")) if ppr is not None else None
            if np is not None:
                duzey = duzey or self._deger(np, "w:ilvl", None)
                numid = numid or self._deger(np, "w:numId", None)
            if numid is not None or stil is None:
                return numid, duzey or "0"
            ppr, stil = stil._element.find(qn("w:pPr")), stil.base_style
        return numid, duzey or "0"

    def al(self, para) -> tuple[str, dict]:
        """(paragraf başına yazılacak numara, numara düzeyinin girintisi). Liste değilse ("", {})."""
        if not self.num:
            return "", {}
        numid, duzey = self._numpr(para)
        if numid not in self.num:                       # numId=0: numara kaldırılmış
            return "", {}
        soyut, basla = self.num[numid]
        duzeyler = self.soyut.get(soyut, {})
        lv = duzeyler.get(duzey)
        if lv is None:
            return "", {}
        sayac = self.sayac.setdefault(soyut, {})
        if numid not in self.gorulen:
            self.gorulen.add(numid)
            for d in basla:
                sayac.pop(d, None)
        ilk = basla.get(duzey, int(self._deger(lv, "w:start", "1")))
        sayac[duzey] = sayac[duzey] + 1 if duzey in sayac else ilk
        for d in [d for d in sayac if int(d) > int(duzey)]:
            del sayac[d]
        ind = lv.find(qn("w:pPr") + "/" + qn("w:ind"))
        # Numaralandırma stilden geliyorsa stilin kendi girintisi düzeyinkinden önce gelir.
        kendi = para._p.pPr is not None and para._p.pPr.find(qn("w:numPr")) is not None
        stil = para.style._element.find(qn("w:pPr") + "/" + qn("w:ind")) if para.style is not None else None
        sol = _par_ozellikleri(ind.getparent()) if ind is not None and (kendi or stil is None) else {}
        sol = {k: v for k, v in sol.items() if k in ("left", "right", "firstLine", "hanging")}
        if self._deger(lv, "w:numFmt", "decimal") == "bullet":
            return "• ", sol
        metin = self._deger(lv, "w:lvlText", "")
        for d, dl in duzeyler.items():
            metin = metin.replace(f"%{int(d) + 1}", _sayi_yaz(sayac.get(d, int(self._deger(dl, "w:start", "1"))),
                                                             self._deger(dl, "w:numFmt", "decimal")))
        return (metin + " " if metin else ""), sol


def _notlar(document) -> dict:
    """{("footnote"|"endnote", id): metin} — ayraç notları hariç."""
    sonuc = {}
    for r in document.part.rels.values():
        tur = r.reltype.rsplit("/", 1)[-1]
        if tur not in ("footnotes", "endnotes"):
            continue
        for n in parse_xml(r.target_part.blob).findall(qn("w:" + tur[:-1])):
            if n.get(qn("w:type")) in (None, "normal"):
                sonuc[tur[:-1], n.get(qn("w:id"))] = " ".join(
                    s for s in ("".join(Run(x, None).text for x in _runlar(p)).strip() for p in n.iter(qn("w:p"))) if s)
    return sonuc


def _resim_verisi(veri: bytes) -> bytes | None:
    """Editörün çizebildiği türler aynen; ötekiler (TIFF, WEBP, EMF…) PNG'ye çevrilir, çevrilemezse None."""
    if veri.startswith((b"\x89PNG", b"\xff\xd8", b"GIF8", b"BM")):
        return veri
    try:
        from PIL import Image
        cikti = io.BytesIO()
        Image.open(io.BytesIO(veri)).convert("RGB").save(cikti, "PNG")
        return cikti.getvalue()
    except Exception:
        return None


def _oran(genislikler: list) -> str:
    """Sütun genişlikleri → tamsayı oranlar. Genişlik yazılmamışsa (0) eşit: sıfır oranlı tabloyu editör BOŞ çizer."""
    if not all(w > 0 for w in genislikler):
        genislikler = [1.0] * len(genislikler)
    toplam = sum(genislikler)
    return ",".join(str(max(1, round(w / toplam * 300))) for w in genislikler)


def docx_to_udf(docx_path: Path, udf_path: Path) -> bool:
    """Convert a .docx file to .udf format.

    Returns True on success.
    """
    docx_path, udf_path = Path(docx_path), Path(udf_path)
    try:
        docx_denetle(docx_path)
        document = Document(str(docx_path))
        _onar(document)
    except Exception as e:
        logger.error(f"DOCX yuklenemedi ({docx_path.name}): {e}")
        return False

    content_buffer: list[str] = []
    elements: list[str] = []
    current_offset = 0
    numara, not_metni, bicimler = _Numara(document), _notlar(document), Bicimler(document)
    kullanilan_notlar: list[str] = []

    # ── page format (section properties) ──
    left_margin, right_margin, top_margin, bottom_margin, orientation = 42.5, 28.3, 14.2, 14.2, "1"
    section = document.sections[0] if len(document.sections) else None
    if section is not None:
        left_margin = _emu_to_points(section.left_margin) or 42.5
        right_margin = _emu_to_points(section.right_margin) or 28.3
        top_margin = _emu_to_points(section.top_margin) or 14.2
        bottom_margin = _emu_to_points(section.bottom_margin) or 14.2
        orientation = "2" if section.orientation == 1 else "1"  # 1=portrait, 2=landscape in UDF
    sayfa_g, sayfa_y = (841.9, 595.3) if orientation == "2" else (595.3, 841.9)
    azami_g = max(50.0, sayfa_g - left_margin - right_margin)
    azami_y = max(50.0, sayfa_y - top_margin - bottom_margin - 40)

    def yaz(metin: str, ozellik: str, etiket: str = "content") -> str:
        """Metni tampona ekler, ona başvuran öğeyi döndürür (offset yalnız burada ilerler)."""
        nonlocal current_offset
        content_buffer.append(metin)
        elem = f'<{etiket} startOffset="{current_offset}" length="{len(metin)}" {ozellik} />'
        current_offset += len(metin)
        return elem

    def bicim(p=None, run=None) -> str:
        """Word'ün hesapladığı biçim; paragraf verilmezse (ek satırlar) dilekçe varsayılanı."""
        if p is None:
            return 'family="Times New Roman" size="12"'
        b = bicimler.run(p, run)
        s = f'family="{_tek(b["family"])}" size="{tam_punto(b["size"])}"'
        for ad, oz in (("b", "bold"), ("i", "italic"), ("u", "underline")):
            if b.get(ad):
                s += f' {oz}="true"'
        renk = b.get("renk")
        # Beyaza yakın yazı Word'de koyu hücre dolgusunun üstündedir; dolgu UDF'e taşınmadığından görünmez kalırdı.
        if renk is None or min(renk >> 16 & 255, renk >> 8 & 255, renk & 255) >= 0xD0:
            return s
        # İşaretli 32 bit ARGB: opaklık baytı yazılmazsa editör rengi saydam sayar ve yazı hiç görünmez.
        return s + f' foreground="{renk - 0x1000000}"'

    def resimler(r, part) -> list[str]:
        """Run'daki resimler (DrawingML ve eski VML). Sayfaya sığmayan resim oranı korunarak küçültülür: editör sığmayan
        resimle aynı paragraftaki metni hiç çizmiyor."""
        sonuc = []
        for cizim in r.findall(qn("w:drawing")) + r.findall(qn("w:pict")):
            blip = cizim.find(".//" + qn("a:blip"))
            rid = blip.get(qn("r:embed")) if blip is not None else None
            if rid is None:
                v = cizim.find(".//{urn:schemas-microsoft-com:vml}imagedata")
                rid = v.get(qn("r:id")) if v is not None else None
            if rid is None:
                continue
            try:
                veri = _resim_verisi(part.rels[rid].target_part.blob)
            except (KeyError, ValueError):               # bağlantılı/dış resim: belgede verisi yok
                veri = None
            if veri is None:
                logger.warning("DOCX'teki bir resim taşınamadı; yerine [GÖRSEL] yazıldı")
                sonuc.append(yaz("[GÖRSEL]", bicim()))
                continue
            extent = cizim.find(".//" + qn("wp:extent"))
            g = _emu_to_points(int(extent.get("cx"))) if extent is not None else 100.0
            y = _emu_to_points(int(extent.get("cy"))) if extent is not None else 100.0
            oran = min(1.0, azami_g / g if g else 1.0, azami_y / y if y else 1.0)
            b64 = base64.b64encode(veri).decode("ascii")
            sonuc.append(yaz("\uFFFC", f'family="Times New Roman" size="10" imageData="{b64}" '
                                       f'width="{g * oran:.2f}" height="{y * oran:.2f}"', "image"))
        return sonuc

    def sayfa_sonu() -> str:
        # Editör page-break'i yalnız içinde uzunluğu > 0 içerik varsa sayfa sonu sayar.
        return f"<page-break>{yaz(chr(10), bicim())}</page-break>"

    # ── process a paragraph ──
    def process_paragraph(para, hucrede: bool = False) -> str:
        """Bir Word paragrafı → UDF paragrafı. Satır sonu (<w:br/>) yeni paragraf, sayfa sonu <page-break> olur;
        metin kutusundaki paragraflar arkasından gelir."""
        p = para._p
        on_ek, liste_ind = numara.al(para)
        oz = bicimler.paragraf(p, liste_ind)
        asili = oz.get("hanging", 0.0)
        ilk_satir = -asili if asili else oz.get("firstLine", 0.0)
        ustunde, altinda = (14.0 if oz.get(f"{y}Autospacing") else _pt(oz.get(y, 0.0)) for y in ("before", "after"))
        if oz.get("contextualSpacing"):                  # aynı stildeki komşu paragrafla arada boşluk bırakılmaz
            onceki, sonraki = p.getprevious(), p.getnext()
            ayni = [k is not None and k.tag == p.tag and bicimler.stil_kimligi(k) == bicimler.stil_kimligi(p) for k in (onceki, sonraki)]
            ustunde, altinda = 0.0 if ayni[0] else ustunde, 0.0 if ayni[1] else altinda
        cikti: list[str] = []
        parcalar: list[str] = []
        kutular: list = []
        son_bicim = bicim(p)

        def kapat() -> None:
            para_attrs = (
                f'Alignment="{oz.get("jc", 0)}" '
                f'LeftIndent="{_pt(oz.get("left", 0.0))}" '
                f'RightIndent="{_pt(oz.get("right", 0.0))}" '
                f'FirstLineIndent="{_pt(ilk_satir) if not cikti else 0.0}" '
                f'LineSpacing="{_line_spacing(oz.get("line"), oz.get("lineRule", "auto"))}" '
                f'SpaceAbove="{ustunde if not cikti else 0.0}" '
                f'SpaceBelow="{altinda}"'
            )
            # UYAP yapısı: her paragraf 1 karakterlik satır sonu run'ıyla biter (Doküman Editörü böyle yazar).
            cikti.append(f"<paragraph {para_attrs}>{''.join(parcalar)}{yaz(chr(10), son_bicim)}</paragraph>")
            parcalar.clear()

        if oz.get("pageBreakBefore") and not hucrede and elements:
            cikti.append(sayfa_sonu())
        for r in _runlar(para._p):
            run = Run(r, para)
            parcalar += resimler(r, para.part)
            b = bicim(p, r)
            if on_ek and run.text:
                parcalar.append(yaz(basilir(on_ek), b))
                on_ek = ""
            for c in r:                                  # öğe sırasıyla: metin, sekme, satır/sayfa sonu, dipnot
                if c.tag == qn("w:br") and c.get(qn("w:type")) == "page":
                    if not hucrede:
                        kapat()
                        cikti.append(sayfa_sonu())
                    continue
                if c.tag in (qn("w:br"), qn("w:cr")):
                    son_bicim = b
                    kapat()
                    continue
                if c.tag in (qn("w:footnoteReference"), qn("w:endnoteReference")):
                    n = not_metni.get((c.tag.rsplit("}", 1)[1][:-9], c.get(qn("w:id"))))
                    if n is None:
                        continue
                    kullanilan_notlar.append(n)
                    metin = f"[{len(kullanilan_notlar)}]"
                else:
                    kutu = c.find(".//" + qn("w:txbxContent"))
                    if kutu is not None:
                        kutular.append(kutu)
                    metin = basilir(_oge_metni(c))
                if metin:
                    parcalar.append(yaz(metin, b))
                    son_bicim = b
        if on_ek:                                        # metinsiz liste maddesi de numarasını taşır
            parcalar.append(yaz(basilir(on_ek), son_bicim))
        kapat()
        for kutu in kutular:
            cikti.append(paragraflar(kutu, para))
        return "".join(cikti)

    def paragraflar(kap, ust) -> str:
        """Hücre/kutu içeriği: paragraflar ve iç içe tablonun hücreleri sırayla (UDF hücresi tablo taşımaz)."""
        s = []
        for c in kap:
            if c.tag == qn("w:p"):
                s.append(process_paragraph(DocxPara(c, ust), hucrede=True))
            elif c.tag == qn("w:tbl"):
                s += [paragraflar(tc, ust) for tc in c.iter(qn("w:tc")) if tc.getparent().getparent() is c]
            elif c.tag == qn("w:sdt") and c.find(qn("w:sdtContent")) is not None:
                s.append(paragraflar(c.find(qn("w:sdtContent")), ust))
        return "".join(s)

    # ── process a table ──
    def process_table(table) -> str:
        izgara = table._tbl.find(qn("w:tblGrid"))
        genislik = [float(g.get(qn("w:w"), "0")) for g in (izgara if izgara is not None else [])] or [1.0]
        tbl_pr = table._tbl.tblPr
        kenar = tbl_pr.find(qn("w:tblBorders")) if tbl_pr is not None else None
        border_type = "borderCell"
        if kenar is not None and all(k is None or k.get(qn("w:val"), "") in ("none", "nil", "0") for k in
                                     (kenar.find(qn(f"w:{b}")) for b in ("top", "left", "bottom", "right", "insideH", "insideV"))):
            border_type = "borderNone"

        rows_out: list[str] = []
        for no, tr in enumerate(table._tbl.iter(qn("w:tr")), 1):
            if next(a for a in tr.iterancestors(qn("w:tbl"))) is not table._tbl:
                continue                                 # iç içe tablonun satırı
            hucreler: list[str] = []
            genler: list[float] = []
            sutun = 0
            for tc in tr.iter(qn("w:tc")):
                if next(a for a in tc.iterancestors(qn("w:tr"))) is not tr:
                    continue
                pr = tc.find(qn("w:tcPr"))
                yay = pr.find(qn("w:gridSpan")) if pr is not None else None
                dik = pr.find(qn("w:vMerge")) if pr is not None else None
                n = int(yay.get(qn("w:val"), "1")) if yay is not None else 1
                # Birleşik hücre metni BİR kez yazılır: yatay birleşme satırın kendi columnSpans'ıyla (gerçek UYAP
                # belgelerindeki gibi), dikey birleşmenin devamı boş hücreyle gösterilir.
                devam = dik is not None and dik.get(qn("w:val"), "continue") == "continue"
                ic = "" if devam else paragraflar(tc, table)
                hucreler.append(f'<cell>{ic or BOS_PARAGRAF.format(yaz(chr(10), bicim()))}</cell>')
                genler.append(sum(genislik[sutun:sutun + n]) or 0.0)
                sutun += n
            if not hucreler:
                continue
            ozel = f' columnSpans="{_oran(genler)}"' if len(hucreler) != len(genislik) else ""
            rows_out.append(f'<row rowName="row{no}" rowType="dataRow"{ozel}>{"".join(hucreler)}</row>')
        if not rows_out:
            return ""
        return (f'<table tableName="Tablo" columnCount="{len(genislik)}" columnSpans="{_oran(genislik)}" '
                f'border="{border_type}">{"".join(rows_out)}</table>')

    def ust_alt(etiket: str, kisim) -> None:
        if kisim is not None and not kisim.is_linked_to_previous and "".join(kisim._element.itertext()).strip():
            elements.append(f"<{etiket}>{paragraflar(kisim._element, kisim)}</{etiket}>")

    # ── process document body ──
    def process_block(container) -> None:
        for element in container:
            tag = element.tag
            if tag == qn("w:p"):
                elements.append(process_paragraph(DocxPara(element, document)))
            elif tag == qn("w:tbl"):
                elements.append(process_table(DocxTable(element, document)))
            elif tag == qn("w:sdt"):  # içerik denetimi (şablon alanları): içindeki bloklar da taşınır
                icerik = element.find(qn("w:sdtContent"))
                if icerik is not None:
                    process_block(icerik)

    if section is not None:
        ust_alt("header", section.header)
    process_block(document.element.body)
    for no, n in enumerate(kullanilan_notlar, 1):        # UDF'te dipnot yok: metin sonunda numarasıyla verilir
        elements.append(BOS_PARAGRAF.format(yaz(f"[{no}] {basilir(n)}", 'family="Times New Roman" size="10"') + yaz(chr(10), bicim())))
    if section is not None:
        ust_alt("footer", section.footer)

    # Ensure at least one element
    if not content_buffer:
        elements.append(BOS_PARAGRAF.format(yaz(chr(10), bicim())))

    # ── build UDF XML ──
    # mediaSizeName sayıdır (1 = A4): "A4" yazılırsa editör NullPointerException ile belgeyi AÇMAZ (22.12.2026 ölçümü).
    udf_xml = f'''<?xml version="1.0" encoding="UTF-8" ?>
<template format_id="1.8">
<content><![CDATA[{"".join(content_buffer)}]]></content>
<properties>
<pageFormat mediaSizeName="1"
  leftMargin="{left_margin}" rightMargin="{right_margin}"
  topMargin="{top_margin}" bottomMargin="{bottom_margin}"
  paperOrientation="{orientation}"
  headerFOffset="20.0" footerFOffset="20.0" />
</properties>
<elements resolver="hvl-default">
{"".join(elements)}
</elements>
<styles>
<style name="default" description="Gecerli" family="Dialog" size="12"
  bold="false" italic="false" foreground="-13421773" />
<style name="hvl-default" family="Times New Roman" size="12" description="Govde" />
</styles>
</template>'''
    # Stil sarmalayıcısı UYAP biçiminde <styles>.
    # CDATA sonlandırıcısı metinde varsa XML bozulur: üretim reddedilir.
    if "]]>" in "".join(content_buffer):
        logger.error("DOCX metninde ']]>' var; UDF üretilemez (CDATA bozulur)")
        return False

    # ── write UDF (ZIP) ──
    try:
        with zipfile.ZipFile(udf_path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("content.xml", udf_xml.encode("utf-8"))
        logger.info(f"DOCX to UDF basarili: {docx_path.name} -> {udf_path.name}")
        return True
    except Exception as e:
        logger.error(f"UDF ZIP yazma hatasi: {e}")
        return False
