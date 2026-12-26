"""UDF → DOCX Converter.

Converts a .udf file to .docx preserving:
- Paragraph structure, alignment, indentation (hanging too), tab stops, line spacing
- Font family, size, bold, italic, underline, strikethrough, color, text background
- Tables with cells, including merged ones, with the lines the editor draws
- Images as embedded pictures
- Header and footer with images, formats, tables and page numbers
- Page layout (margins, orientation)
- Page breaks
- Numbered and bulleted lists
"""
from __future__ import annotations

import base64
import io
import re
from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as WDAlign
from docx.enum.text import WD_TAB_ALIGNMENT as WDTab
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Pt, RGBColor
from docx.table import _Cell as DocxCell

from ._log import logger
from .models import (
    Cell,
    HeaderFooter,
    PageBreak,
    Paragraph,
    SayfaNo,
    Table,
    TextRun,
    UDFDocument,
)
from .parser import parse_udf


def _udf_align(a: int):
    return {0: WDAlign.LEFT, 1: WDAlign.CENTER, 2: WDAlign.RIGHT, 3: WDAlign.JUSTIFY}.get(a, WDAlign.LEFT)


def _color_to_rgb(foreground: int | None) -> RGBColor | None:
    if foreground is None:
        return None
    r = (foreground >> 16) & 0xFF
    g = (foreground >> 8) & 0xFF
    b = foreground & 0xFF
    return RGBColor(r, g, b)


def _add_run(paragraph, text: str, run: TextRun):
    """Add a formatted run to a paragraph."""
    docx_run = paragraph.add_run(text)
    docx_run.font.name = run.family or "Times New Roman"
    docx_run.font.size = Pt(run.size or 12)
    docx_run.bold = run.bold
    docx_run.italic = run.italic
    if run.underline:
        from docx.enum.text import WD_UNDERLINE
        docx_run.underline = WD_UNDERLINE.SINGLE
    if run.strikethrough:
        docx_run.font.strike = True
    if run.superscript:
        docx_run.font.superscript = True
    elif run.subscript:
        docx_run.font.subscript = True
    color = _color_to_rgb(run.foreground)
    if color:
        docx_run.font.color.rgb = color
    if run.background is not None and run.background & 0xFFFFFF != 0xFFFFFF:
        docx_run._r.get_or_add_rPr().append(_golge(run.background))
    return docx_run


def _golge(renk: int):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), f"{renk & 0xFFFFFF:06X}")
    return shading


def _set_cell_shading(cell, color_val: int | None):
    if color_val is None:
        return
    cell._tc.get_or_add_tcPr().append(_golge(color_val))


SEKME_ARALIGI, SON_SEKME = 72.0, 5.0     # editör: TabSet yoksa 72 puntoda bir durak; son duraktan sonra sekme 5 punto ilerler


def _genislik(metin: str, run: TextRun) -> float:
    """Metnin punto genişliği; reportlab kurulu değilse yaklaşık (yalnız son duraktan sonraki sekmede ve ortalı satırda gerekir)."""
    try:
        from reportlab.pdfbase import pdfmetrics

        from .render import font_adi
        return pdfmetrics.stringWidth(metin, font_adi(run.family, run.bold, run.italic), run.size or 12)
    except ImportError:
        return len(metin) * (run.size or 12) * 0.48


def _sekmeleri_yaz(p: Paragraph, parcalar: list, docx_para, genislik: float) -> None:
    """Editörün sekme davranışını Word duraklarına çevirir. Duraklar editörde sol girintiden, Word'de kenar boşluğundan ölçülür."""
    x, duraklar, satir, gizli = p.FirstLineIndent, {}, "".join(m for m, _ in parcalar), False
    akis = [(s, r) for m, r in parcalar for s in re.split("(\t)", m) if s]
    for k, (s, r) in enumerate(akis):
        if s != "\t":
            x += _genislik(s, r)
            continue
        konum, hiza = next(((a, h) for a, h in p.tabset if a > x + 0.01), (None, 0))
        if konum is None:
            konum = x + SON_SEKME if p.tabset else (x + 0.01) // SEKME_ARALIGI * SEKME_ARALIGI + SEKME_ARALIGI
        duraklar[konum] = hiza
        gizli = gizli or x < p.Hanging - 0.01 < konum - 0.02
        x = konum
        if hiza:                                         # sağ/orta/ondalık: sonraki parça durağın soluna taşar
            w = 0.0
            for s2, r2 in akis[k + 1:]:
                if s2 == "\t":
                    break
                w += _genislik(s2, r2)
            x -= w / 2 if hiza == 2 else w
    for konum, hiza in p.tabset:
        duraklar.setdefault(konum, hiza)
    kayma, bos = 0.0, genislik - p.LeftIndent - p.RightIndent - x
    if gizli and bos > 0:                                # Word asılı girintiyi gizli durak sayar; tek satırda girinti düz yazılır
        docx_para.paragraph_format.left_indent = Pt(p.LeftIndent + p.FirstLineIndent)
        docx_para.paragraph_format.first_line_indent = Pt(0)
    if p.Alignment in (1, 2) and "\t" in satir and bos > 0:
        # Word ortalı/sağa yaslı satırda sekmeyi editörden başka yere koyar: satır aynı yere girintiyle oturtulur.
        kayma = bos / 2 if p.Alignment == 1 else bos
        docx_para.alignment = WDAlign.LEFT
        docx_para.paragraph_format.left_indent = Pt(p.LeftIndent + p.FirstLineIndent + kayma)
        docx_para.paragraph_format.first_line_indent = Pt(0)
    if not p.tabset and not p.LeftIndent and not kayma and not p.Hanging:
        return                                           # belge varsayılanı (72 punto) aynı durakları verir
    for konum, hiza in sorted(duraklar.items()):
        if 0 < p.LeftIndent + kayma + konum <= 1580:     # Word'ün sınırı 22 inç
            docx_para.paragraph_format.tab_stops.add_tab_stop(
                Pt(round(p.LeftIndent + kayma + konum, 2)), {1: WDTab.RIGHT, 2: WDTab.CENTER, 3: WDTab.DECIMAL}.get(hiza, WDTab.LEFT))


def _paragrafi_doldur(p: Paragraph, content_buffer: str, docx_para, genislik: float) -> None:
    """Gövde ve hücre paragrafı aynı yoldan yazılır (hücredeki resim ve aralık da taşınsın)."""
    docx_para.alignment = _udf_align(p.Alignment)
    pf = docx_para.paragraph_format
    if p.LeftIndent or p.Hanging:                        # asılı girinti: ilk satır solda, ötekiler LeftIndent+Hanging'de
        pf.left_indent = Pt(p.LeftIndent + p.Hanging)
    if p.RightIndent:
        pf.right_indent = Pt(p.RightIndent)
    if p.FirstLineIndent - p.Hanging:
        pf.first_line_indent = Pt(p.FirstLineIndent - p.Hanging)
    # Aralıklar sıfırken de yazılır: yazılmazsa Word şablonunun varsayılanı (1,15 satır ve 10 pt) araya girer.
    pf.line_spacing = round(1 + max(p.LineSpacing, 0), 2)   # UDF değeri EK orandır: 0.15 → Word'de 1,15 satır
    pf.space_before = Pt(max(p.SpaceBefore or 0, 0))
    pf.space_after = Pt(max(p.SpaceAfter or 0, 0))

    if p.isaret:
        docx_para.add_run(p.isaret + " ")
    parcalar = [(m, r) for r in p.runs if (m := r.resolve_text(content_buffer).replace("\r", "").replace("\n", "")
                                           .replace("\u200b", "").replace("\uFFFC", ""))]
    if p.Alignment in (1, 2):                            # editör satır sonundaki boşluğu da yaslar (imza bloğu böyle ortalanır);
        for k in range(len(parcalar) - 1, -1, -1):       # Word saymaz: bölünmez boşluk aynı yeri verir
            m, r = parcalar[k]
            kok = m.rstrip(" ")
            parcalar[k] = (kok + "\u00a0" * (len(m) - len(kok)), r)
            if kok:
                break
    if p.tabset or any("\t" in m for m, _ in parcalar):
        _sekmeleri_yaz(p, parcalar, docx_para, genislik)
    for text, run in parcalar:
        _add_run(docx_para, text, run)

    for img in p.images:
        try:
            docx_para.add_run().add_picture(io.BytesIO(base64.b64decode(img.image_data)),
                                            width=Pt(img.width) if img.width else None,
                                            height=Pt(img.height) if img.height else None)
        except Exception as e:
            logger.warning(f"Resim eklenemedi: {e}")
            docx_para.add_run("[GÖRSEL]").font.color.rgb = RGBColor(255, 0, 0)


def _oranla(oranlar: list) -> list:
    """Genişlik oranları → [0..1] sütun sınırları."""
    en_az = sum(oranlar) * 1e-6
    oranlar = [max(w, en_az) for w in oranlar]
    toplam, sinir = sum(oranlar), [0.0]
    for w in oranlar:
        sinir.append(sinir[-1] + w / toplam)
    return sinir


def _tablo_yerlesimi(t: Table) -> list:
    """Her satır için [(başlangıç, bitiş, hücre | None)], sınırlar yazı alanının oranı; None = yukarıdan birleşen hücrenin devamı.

    UYAP editörüyle aynı kural: satır kendi columnSpans'ını taşıyorsa o kullanılır; oranı yoksa ve hücresi eksikse alan eldeki
    hücrelere eşit bölünür. colspan/rowspan varsa hücreler tablo sütunlarına oturur, satırdaki son hücre sağ kenara uzar."""
    birlesik = any(c.colspan > 1 or c.rowspan > 1 for r in t.rows for c in r.cells)
    ortak = [w for w in t.columnSpans if w and w > 0]
    if not birlesik:
        satirlar = []
        for r in t.rows:
            n = len(r.cells)
            kendi = [w for w in r.columnSpans if w and w > 0]
            s = _oranla(kendi if n and len(kendi) == n else ortak if n and len(ortak) == n else [1.0] * max(n, 1))
            satirlar.append([(s[k], s[k + 1], c) for k, c in enumerate(r.cells or [Cell()])])
        return satirlar

    dolu: dict = {}                 # sütun aralığı → (bitiş, kalan satır): yukarıdan inen birleşik hücreler
    ham = []
    for r in t.rows:
        satir = [(b, son, None) for b, (son, _) in dolu.items()]
        yeni, ci = {}, 0
        for c in r.cells:
            while True:             # hücre, yukarıdan inen hiçbir hücreyle çakışmayan ilk yere oturur
                carpan = [son for b, son, _ in satir if b <= ci < son]
                if not carpan:
                    break
                ci = max(carpan)
            sag = min([b for b, _, _ in satir if b > ci], default=ci + c.colspan)
            son = min(ci + c.colspan, sag)
            satir.append((ci, son, c))
            if c.rowspan > 1:
                yeni[ci] = (son, c.rowspan)
            ci = son
        ham.append(sorted(satir, key=lambda x: x[0]))
        dolu = {b: (son, k - 1) for b, (son, k) in {**dolu, **yeni}.items() if k > 1}
    n = max([t.columnCount or 1, *(x[1] for s in ham for x in s)])
    sinir = _oranla(ortak if len(ortak) == n else [1.0] * n)
    satirlar = []
    for s in ham:
        tam, ci = [], 0
        for b, son, c in s:
            if b > ci:
                tam.append((ci, b, Cell()))
            tam.append((b, son, c))
            ci = son
        if ci < n:
            if tam and tam[-1][2] is not None and tam[-1][2].rowspan == 1:
                tam[-1] = (tam[-1][0], n, tam[-1][2])
            else:
                tam.append((ci, n, Cell()))
        satirlar.append([(sinir[b], sinir[son], c) for b, son, c in tam])
    return satirlar


def _izgara(satirlar: list) -> tuple:
    """Bütün satırların sınırlarından Word sütun ızgarası: (sınırlar, sınır → ızgara sırası). Milimetreden küçük yuvarlama
    farkı yeni sütun açmaz; hiçbir hücre sıfır genişliğe inmez. Word en çok 63 sütun açar, aşılırsa yakın sınırlar birleşir."""
    en_dar = min(son - b for s in satirlar for b, son, _ in s)
    noktalar = sorted({x for s in satirlar for b, son, _ in s for x in (b, son)})
    pay = min(0.002, en_dar * 0.9)
    while True:
        izgara, sira = [], {}
        for x in noktalar:
            if not izgara or x - izgara[-1] > pay:
                izgara.append(x)
            sira[x] = len(izgara) - 1
        if len(izgara) <= 64 or pay >= en_dar * 0.9:
            return izgara, sira
        pay = min(pay * 1.5, en_dar * 0.9)


_CIZGILI = {"borderCell": ("top", "left", "bottom", "right", "insideH", "insideV"), "borderRow": ("top", "left", "bottom", "right", "insideH"),
            "borderTable": ("top", "left", "bottom", "right")}       # ötekilerde (borderNone, bilinmeyen) editör çizgi çizmez


def _cizgiler(etiket: str, cizili, adlar):
    """<w:tblBorders>/<w:tcBorders>: çizili kenarlar 0,5 punto siyah, kalanı açıkça yok."""
    e = OxmlElement(etiket)
    for ad in adlar:
        k = OxmlElement(f"w:{ad}")
        k.set(qn("w:val"), "single" if ad in cizili else "nil")
        if ad in cizili:
            for a, v in (("sz", "4"), ("space", "0"), ("color", "auto")):
                k.set(qn(f"w:{a}"), v)
        e.append(k)
    return e


def _tablo_bicimi(docx_table, kenar: str) -> None:
    """Çizgiler ve hücre iç boşluğu editördeki gibi: metin hücre kenarından başlar (Word'ün 5,4 puntoluk payı sütunları kaydırır)."""
    pr = docx_table._tbl.tblPr
    bosluk = OxmlElement("w:tblCellMar")
    for ad in ("left", "right"):
        k = OxmlElement(f"w:{ad}")
        k.set(qn("w:w"), "0")
        k.set(qn("w:type"), "dxa")
        bosluk.append(k)
    sonraki = pr.find(qn("w:tblLook"))                   # şema sırası: tblBorders, tblLayout, tblCellMar, tblLook
    duzen = pr.find(qn("w:tblLayout"))
    cizgi = _cizgiler("w:tblBorders", _CIZGILI.get(kenar, ()), _CIZGILI["borderCell"])
    if duzen is not None:
        duzen.addprevious(cizgi)
    for e in ([bosluk] if duzen is not None else [cizgi, bosluk]):
        if sonraki is not None:
            sonraki.addprevious(e)
        else:
            pr.append(e)


def _process_table_to_docx(t: Table, content_buffer: str, kap, alan: int) -> None:
    """Convert a UDF table model to a docx table (merged cells become gridSpan / vMerge)."""
    if not t.rows:
        return
    satirlar = _tablo_yerlesimi(t)
    izgara, sira = _izgara(satirlar)
    boy = {} if isinstance(kap, DocxDocument) else {"width": Emu(alan)}
    docx_table = kap.add_table(rows=len(satirlar), cols=len(izgara) - 1, **boy)
    if t.border == "borderCell":
        docx_table.style = "Table Grid"
    _tablo_bicimi(docx_table, t.border)

    # columnSpans orandır, punto değil: sayfanın yazı alanına dağıtılır (PDF çıktısıyla aynı kural).
    for k, sutun in enumerate(docx_table._tbl.tblGrid.gridCol_lst):
        sutun.w = Emu(int(alan * (izgara[k + 1] - izgara[k])))
    for docx_row, row_model, satir in zip(docx_table.rows, t.rows, satirlar, strict=True):
        if row_model.height:
            docx_row.height = Pt(row_model.height)
        tcler = docx_row._tr.tc_lst
        for tc in tcler[len(satir):]:
            docx_row._tr.remove(tc)
        for tc, (bas, son, cell_model) in zip(tcler, satir, strict=False):
            i, j = sira[bas], sira[son]
            tc.width = Emu(int(alan * (izgara[j] - izgara[i])))
            if j - i > 1:
                tc.grid_span = j - i
            if cell_model is None:
                tc.vMerge = "continue"
                continue
            if cell_model.rowspan > 1:
                tc.vMerge = "restart"
            docx_cell = DocxCell(tc, docx_table)
            if cell_model.border in ("borderCell", "borderNone") and cell_model.border != t.border:
                dort = ("top", "left", "bottom", "right")
                tc.get_or_add_tcPr().append(_cizgiler("w:tcBorders", dort if cell_model.border == "borderCell" else (), dort))
            _set_cell_shading(docx_cell, cell_model.bgColor)

            # Clear default paragraph
            if docx_cell.paragraphs:
                p_elem = docx_cell.paragraphs[0]._element
                p_elem.getparent().remove(p_elem)

            for p_model in cell_model.paragraphs:
                _paragrafi_doldur(p_model, content_buffer, docx_cell.add_paragraph(), alan * (izgara[j] - izgara[i]) / 12700)
            if not cell_model.paragraphs:
                docx_cell.add_paragraph()                # paragrafsız <w:tc> geçersizdir, Word belgeyi onarmak ister


def _alan_ekle(docx_para, komut: str, run: TextRun) -> None:
    """Word alanı (PAGE, NUMPAGES): numarayı Word her sayfada kendisi hesaplar."""
    for tur in ("begin", komut, "separate", "1", "end"):
        r = _add_run(docx_para, "1" if tur == "1" else "", run)._r
        if tur == komut:
            e = OxmlElement("w:instrText")
            e.set(qn("xml:space"), "preserve")
            e.text = f" {komut} "
        elif tur != "1":
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), tur)
        else:
            continue
        r.append(e)


def _sayfa_no_yaz(target, no: SayfaNo, son: Paragraph | None, genislik: float) -> None:
    """Editör numarayı son satırın hizasına çizer: son paragraf kısa ve sola yaslıysa aynı satıra sekmeyle, değilse ayrı satıra."""
    p = target.paragraphs[-1] if son is not None else None
    metin = "".join(r.text for r in p.runs) if p is not None else ""
    if p is not None and no.hiza and metin.strip() and "\t" not in metin and son.Alignment in (0, 3):
        p.paragraph_format.tab_stops.add_tab_stop(Pt(genislik * no.hiza / 2), WDTab.CENTER if no.hiza == 1 else WDTab.RIGHT)
        p.add_run("\t")
    else:
        if p is None or metin.strip():
            p = target.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
        p.alignment = _udf_align(no.hiza)
    if no.on_metin:
        _add_run(p, no.on_metin, no.run)
    _alan_ekle(p, "PAGE", no.run)
    if no.toplam:
        _add_run(p, no.ayrac, no.run)
        _alan_ekle(p, "NUMPAGES", no.run)


def _add_header_footer(target, hf: HeaderFooter, content_buffer: str, alan: int):
    """Üst/alt bilgi gövdeyle aynı yoldan yazılır: resim, parça biçimi, sekme, girinti ve tablo taşınır."""
    target.is_linked_to_previous = False
    for p in target.paragraphs:
        p._element.getparent().remove(p._element)
    for e in hf.elements or hf.paragraphs:
        if isinstance(e, Table):
            _process_table_to_docx(e, content_buffer, target, alan)
        else:
            _paragrafi_doldur(e, content_buffer, target.add_paragraph(), alan / 12700)
    son = hf.elements[-1] if hf.elements else None
    if hf.sayfa_no and hf.elements:                      # editör boş üst/alt bilgide numara çizmez
        _sayfa_no_yaz(target, hf.sayfa_no, son if isinstance(son, Paragraph) else None, alan / 12700)
    elif not isinstance(son, Paragraph):
        pf = target.add_paragraph().paragraph_format     # Word üst/alt bilginin paragrafla bitmesini ister
        pf.line_spacing, pf.space_before, pf.space_after = Pt(1), Pt(0), Pt(0)


def _set_page_format(doc: Document, doc_model: UDFDocument):
    """Set page margins, orientation from UDF page format."""
    pf = doc_model.page_format
    try:
        section = doc.sections[0]
        # Convert UDF points to EMUs (1pt = 12700 EMU)
        section.left_margin = Emu(int(pf.leftMargin * 12700)) if pf.leftMargin else Emu(540000)
        section.right_margin = Emu(int(pf.rightMargin * 12700)) if pf.rightMargin else Emu(360000)
        section.top_margin = Emu(int(pf.topMargin * 12700)) if pf.topMargin else Emu(180000)
        section.bottom_margin = Emu(int(pf.bottomMargin * 12700)) if pf.bottomMargin else Emu(180000)
        if pf.paperOrientation == 2:
            section.orientation = WD_ORIENT.LANDSCAPE
        section.header_distance, section.footer_distance = Pt(pf.headerFOffset or 20), Pt(pf.footerFOffset or 20)
        g, y = (Pt(841.9), Pt(595.3)) if pf.paperOrientation == 2 else (Pt(595.3), Pt(841.9))
        section.page_width, section.page_height = g, y   # A4; yön tek başına sayfayı çevirmez
    except Exception:
        pass


def udf_to_docx(udf_path: Path, docx_path: Path) -> bool:
    """Convert a .udf file to .docx format.

    Returns True on success.
    """
    udf_path, docx_path = Path(udf_path), Path(docx_path)
    doc_model, err = parse_udf(udf_path)
    if err or doc_model is None:
        logger.error(f"UDF parse hatasi ({udf_path.name}): {err}")
        return False

    try:
        document = Document()

        # Page format
        _set_page_format(document, doc_model)

        # Background image (save alongside)
        if doc_model.bg_image_data:
            try:
                bg_bytes = base64.b64decode(doc_model.bg_image_data)
                bg_path = docx_path.with_suffix(".background.png")
                with open(bg_path, "wb") as f:
                    f.write(bg_bytes)
                logger.info(f"Arkaplan resmi kaydedildi: {bg_path.name}")
            except Exception:
                pass

        section = document.sections[0]
        alan = section.page_width - section.left_margin - section.right_margin
        ara = document.settings.element.find(qn("w:defaultTabStop"))
        if ara is not None:
            ara.set(qn("w:val"), str(int(SEKME_ARALIGI * 20)))       # editörün durak aralığı; Word'ünki 36 puntodur

        # startPage="2": ilk sayfada çizilmez; Word'de karşılığı ilk sayfaya özel (boş) üst/alt bilgidir.
        ikisi = [(doc_model.header, section.header, section.first_page_header), (doc_model.footer, section.footer, section.first_page_footer)]
        ilk_ayri = any(hf and hf.start_page > 1 for hf, _, _ in ikisi)
        section.different_first_page_header_footer = ilk_ayri
        for hf, asil, ilk in ikisi:
            if hf:
                _add_header_footer(asil, hf, doc_model.content_buffer, alan)
                if ilk_ayri:
                    _add_header_footer(ilk, hf if hf.start_page <= 1 else HeaderFooter(), doc_model.content_buffer, alan)

        # Process elements in order
        for elem in doc_model.elements:
            if isinstance(elem, Paragraph):
                _paragrafi_doldur(elem, doc_model.content_buffer, document.add_paragraph(), alan / 12700)
            elif isinstance(elem, Table):
                _process_table_to_docx(elem, doc_model.content_buffer, document, alan)
            elif isinstance(elem, PageBreak):
                document.add_page_break()

        document.save(str(docx_path))
        logger.info(f"UDF to DOCX basarili: {udf_path.name} -> {docx_path.name}")
        return True

    except Exception as e:
        logger.error(f"UDF->DOCX hatasi ({udf_path.name}): {e}")
        return False
