"""UDF XML parser: reads a .udf (ZIP) file and returns a UDFDocument model.

The UDF format uses a flat content buffer with startOffset/length references
in each element, plus page properties, styles, header/footer, tables, images.
"""
from __future__ import annotations

import io
import math
import re
import zipfile
from pathlib import Path

try:
    from lxml import etree as ET
    # Configure lxml parser for maximum speed & security
    # huge_tree: 10 MB'ı aşan base64 görsel öznitelikleri (imageData) "AttValue length too long" vermesin.
    # Varlık (entity) çözümü ve ağ kapalı kaldığı için XXE açılmaz.
    _LXML_PARSER = ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True)
except ImportError:
    import xml.etree.ElementTree as ET
    _LXML_PARSER = None

import threading as _threading

from ._safety import content_oku, dtd_reddet
from .models import (
    Cell,
    HeaderFooter,
    ImageElement,
    PageBreak,
    PageFormat,
    Paragraph,
    Row,
    SayfaNo,
    StyleDef,
    Table,
    TextRun,
    UDFDocument,
)

_YEREL = _threading.local()


def _baglam() -> dict:
    """Ayrıştırma sırasında <data> alan değerleri ve stil tablosu (iş parçacığına özgü)."""
    b = getattr(_YEREL, "b", None)
    if b is None:
        b = _YEREL.b = {"data": {}, "styles": {}}
    return b


def _tabset_coz(deger: str | None) -> list:
    """TabSet="55.0:0:0,247.0:0:0" -> [(konum, hizalama), ...] (hizalama: 0 sol, 1 sağ, 2 orta, 3 ondalık)."""
    sonuc = []
    for parca in (deger or "").split(","):
        alanlar = parca.strip().split(":")
        if not alanlar or not alanlar[0]:
            continue
        try:
            sonuc.append((_parse_float(alanlar[0]), int(alanlar[1]) if len(alanlar) > 1 and alanlar[1] else 0))
        except ValueError:
            continue
    return sorted(sonuc)


def _stil_ozellik(child, ad, resolver, varsayilan):
    """Öznitelik yoksa resolver stilinden (edf_*, hvl-default), o da yoksa varsayılandan al."""
    v = child.get(ad)
    if v is not None:
        return v
    st = _baglam()["styles"].get(child.get("resolver") or resolver or "hvl-default")
    if st is not None and ad in st:
        return st[ad]
    st = _baglam()["styles"].get("hvl-default")
    if st is not None and ad in st:
        return st[ad]
    return varsayilan


def _parse_color(color_value: str | None) -> int | None:
    if color_value is None:
        return None
    try:
        return int(color_value)
    except (ValueError, TypeError):
        return None


def _parse_float(val: str | None, default: float = 0.0) -> float:
    if val is None:
        return default
    try:
        sayi = float(val)
    except (ValueError, TypeError):
        return default
    return sayi if math.isfinite(sayi) else default      # "nan"/"inf" ölçü değildir; çizicileri çökertir


# Birkaç baytlık dosya columnCount="100000000" yazıp çiziciyi kilitleyebilir; gerçek tablolar bunun çok altındadır.
EN_COK_SUTUN = 256


def _parse_adet(val: str | None, ust: int) -> int:
    """Sütun/satır sayısı ve birleşme: 1 ile ust arasına sıkıştırılır (sayı değilse ValueError, eskisi gibi)."""
    return min(max(int(val if val is not None else 1), 1), max(ust, 1))


def _parse_bool(val: str | None) -> bool:
    return val is not None and val.lower() == "true"


def _clean_cdata(text: str | None) -> str:
    if not text:
        return ""
    if text.startswith("<![CDATA[") and text.endswith("]]>"):
        return text[9:-3]
    return text


def _parse_text_runs(container_elem: ET.Element, content_buffer: str, resolver: str = "") -> list:
    """Parse <content>, <space>, <field>, <image> children into runs/images."""
    runs: list = []
    images: list = []
    spaces: int = 0

    for child in container_elem:
        tag = child.tag  # local tag (may have namespace if parsed from non-zip)

        if tag == "content":
            so = int(child.get("startOffset", "0"))
            length = int(child.get("length", "0"))
            # Clip to buffer size
            if so < 0 or so >= len(content_buffer):
                continue
            actual_length = min(length, len(content_buffer) - so)
            run = TextRun(
                start_offset=so,
                length=actual_length,
                family=_stil_ozellik(child, "family", resolver, "Times New Roman"),
                size=_parse_float(_stil_ozellik(child, "size", resolver, "12"), 12.0),
                bold=_parse_bool(_stil_ozellik(child, "bold", resolver, None)),
                italic=_parse_bool(_stil_ozellik(child, "italic", resolver, None)),
                underline=_parse_bool(child.get("underline")),
                strikethrough=_parse_bool(child.get("strikethrough")),
                superscript=_parse_bool(child.get("superscript")),
                subscript=_parse_bool(child.get("subscript")),
                foreground=_parse_color(child.get("foreground")),
                background=_parse_color(child.get("background")),
                style=child.get("style"),
            )
            runs.append(run)

        elif tag in ("space", "tab"):
            # <tab>/<space> metindeki YERİNDE yer alır (UDF-Toolkit Docs: startOffset/length ile buffer'a başvurur).
            # Eskiden yalnız sayılıp paragraf SONUNA boşluk olarak ekleniyordu ("KONU	: x" -> "KONU: x ").
            sabit = "	" if tag == "tab" else " "
            so_attr, len_attr = child.get("startOffset"), child.get("length")
            # Boşluğun puntosu komşu metinle aynı kaynaktan gelir; 12 sayılırsa 9 puntoluk satır gereksiz yükselir.
            bicim = {"family": _stil_ozellik(child, "family", resolver, "Times New Roman"),
                     "size": _parse_float(_stil_ozellik(child, "size", resolver, "12"), 12.0),
                     "underline": _parse_bool(child.get("underline"))}
            if so_attr is not None and len_attr is not None and 0 <= int(so_attr) < len(content_buffer):
                so = int(so_attr)
                runs.append(TextRun(start_offset=so, length=min(int(len_attr), len(content_buffer) - so), **bicim))
            else:
                runs.append(TextRun(start_offset=-1, length=0, literal=sabit, **bicim))

        elif tag == "image":
            img_data = child.get("imageData", "")
            if img_data:
                img = ImageElement(
                    image_data=img_data,
                    width=_parse_float(child.get("width")),
                    height=_parse_float(child.get("height")),
                    description=child.get("description", ""),
                )
                images.append(img)

        elif tag == "field":
            field_name = child.get("fieldName", "")
            so = child.get("startOffset")
            length = child.get("length")
            if so is not None and length is not None:
                soff = int(so)
                llen = int(length)
                if 0 <= soff < len(content_buffer):
                    actual_len = min(llen, len(content_buffer) - soff)
                    # Alanın değeri <data> bölümündedir (UYAP Editör onu gösterir); metin arabelleğindeki "avukatAdiSoyadi"
                    # gibi alan adı yalnız yer tutucudur. Değer yoksa yer tutucu kalır.
                    veri = _baglam()["data"]
                    deger = veri.get(field_name) if field_name else None
                    run = TextRun(
                        start_offset=soff,
                        length=actual_len,
                        family=_stil_ozellik(child, "family", resolver, "Times New Roman"),
                        size=_parse_float(_stil_ozellik(child, "size", resolver, "12"), 12.0),
                        bold=_parse_bool(_stil_ozellik(child, "bold", resolver, None)),
                        italic=_parse_bool(_stil_ozellik(child, "italic", resolver, None)),
                        underline=_parse_bool(child.get("underline")),
                        foreground=_parse_color(child.get("foreground")),
                        literal=deger if deger is not None else None,
                        field_name=field_name or None,
                        kind="field",
                    )
                    runs.append(run)


    return runs, images, spaces


def _liste_isareti(elem: ET.Element) -> str:
    """Numaralı paragrafın görünen numarası. Editör motorunda ölçüldü (22.12.2026): sayaç ListId'ye göre belge boyunca
    sürer; PARANTHESE "1)", DOT "1.", TRE "1-"; ikinci düzey "a." biçimindedir. Madde imi (Bulleted) için motor bir şey çizmiyor."""
    if not _parse_bool(elem.get("Numbered")):
        return ""
    sayac = _baglam().setdefault("liste", {})
    kimlik, duzey = elem.get("ListId", ""), max(1, int(_parse_float(elem.get("ListLevel"), 1.0)))
    n = sayac[kimlik, duzey] = sayac.get((kimlik, duzey), 0) + 1
    for k in [k for k in sayac if k[0] == kimlik and k[1] > duzey]:
        del sayac[k]
    tur = elem.get("NumberType") or ""
    son = ")" if tur.endswith("PARANTHESE") else "-" if tur.endswith("TRE") else "."
    return (chr(96 + n) if duzey == 2 and n <= 26 else str(n)) + son


def _parse_paragraph(elem: ET.Element, content_buffer: str) -> Paragraph:
    runs, images, spaces = _parse_text_runs(elem, content_buffer, elem.get("resolver") or "")
    return Paragraph(
        Alignment=int(elem.get("Alignment", "0")),
        LeftIndent=_parse_float(elem.get("LeftIndent")),
        RightIndent=_parse_float(elem.get("RightIndent")),
        FirstLineIndent=_parse_float(elem.get("FirstLineIndent")),
        LineSpacing=_parse_float(elem.get("LineSpacing"), 0.0),
        SpaceBefore=_parse_float(elem.get("SpaceAbove", elem.get("SpaceBefore"))),
        SpaceAfter=_parse_float(elem.get("SpaceBelow", elem.get("SpaceAfter"))),
        Hanging=_parse_float(elem.get("Hanging")),
        Bulleted=_parse_bool(elem.get("Bulleted")),
        Numbered=_parse_bool(elem.get("Numbered")),
        ListLevel=int(elem.get("ListLevel", "0")),
        ListId=elem.get("ListId", ""),
        isaret=_liste_isareti(elem),
        runs=runs,
        images=images,
        spaces=spaces,
        tabset=_tabset_coz(elem.get("TabSet")),
        resolver=elem.get("resolver") or "",
    )


def _parse_table(elem: ET.Element, content_buffer: str) -> Table:
    col_spans_str = elem.get("columnSpans", "")
    column_spans: list = []
    if col_spans_str:
        column_spans = [_parse_float(s) for s in col_spans_str.split(",")]

    table = Table(
        columnCount=_parse_adet(elem.get("columnCount"), EN_COK_SUTUN),
        columnSpans=column_spans,
        border=elem.get("border", "borderCell"),
        tableName=elem.get("tableName", ""),
    )

    satirlar = elem.findall("row")
    for row_elem in satirlar:
        row = Row(height=_parse_float(row_elem.get("height")),
                  columnSpans=[_parse_float(s) for s in (row_elem.get("columnSpans") or "").split(",") if s.strip()])
        for cell_elem in row_elem.findall("cell"):
            cell = Cell(
                colspan=_parse_adet(cell_elem.get("colspan"), EN_COK_SUTUN),
                rowspan=_parse_adet(cell_elem.get("rowspan"), len(satirlar)),
                bgColor=_parse_color(cell_elem.get("bgColor")),
                vAlign=cell_elem.get("vAlign", "top"),
                border=cell_elem.get("border"),
            )
            for para_elem in cell_elem.findall("paragraph"):
                cell.paragraphs.append(_parse_paragraph(para_elem, content_buffer))
            row.cells.append(cell)
        table.rows.append(row)

    return table


def _parse_sayfa_no(elem: ET.Element) -> SayfaNo | None:
    """pageNumber-spec="BSP32_<bitler>": 32 orta, 64 sağ, ikisi de yoksa sol; 2048 "/toplam". Editörde ölçüldü (26.12.2026):
    bitlerin hepsi sıfırsa numara çizilmez."""
    m = re.fullmatch(r"BSP32_(\d{1,9})", elem.get("pageNumber-spec", ""))
    bit = int(m[1]) if m else 0
    if not bit:
        return None
    return SayfaNo(hiza=2 if bit & 64 else 1 if bit & 32 else 0, toplam=bool(bit & 2048), ayrac=elem.get("pageNumber-seperator", "/"),
                   on_metin=elem.get("pageNumber-foreStr", ""),
                   run=TextRun(-1, 0, literal="", family=elem.get("pageNumber-fontFace") or "Arial",
                               size=_parse_float(elem.get("pageNumber-fontSize"), 11.0) or 11.0,
                               bold=_parse_bool(elem.get("pageNumber-fontBold")), italic=_parse_bool(elem.get("pageNumber-fontItalic")),
                               foreground=_parse_color(elem.get("pageNumber-color"))))


def _parse_header_footer(elem: ET.Element, content_buffer: str) -> HeaderFooter:
    hf = HeaderFooter(
        background=_parse_color(elem.get("background")),
        foreground=_parse_color(elem.get("foreground")),
        start_page=int(_parse_float(elem.get("startPage"), 1.0)) or 1,
        sayfa_no=_parse_sayfa_no(elem),
    )
    for oge in elem:
        if oge.tag == "paragraph":
            hf.elements.append(_parse_paragraph(oge, content_buffer))
            hf.paragraphs.append(hf.elements[-1])
        elif oge.tag == "table":
            hf.elements.append(_parse_table(oge, content_buffer))
    return hf


def parse_udf(source: Path | str | bytes | io.BytesIO) -> tuple[UDFDocument | None, str | None]:
    """Parse a .udf file or byte stream (ZIP containing content.xml) into a UDFDocument.

    Returns (UDFDocument, None) on success, or (None, error_message) on failure.
    Sözleşme: hiçbir girdi için istisna fırlatmaz (ör. startOffset="" -> ValueError artık hata dizesine çevrilir).
    """
    try:
        return _parse_udf_ic(source)
    except Exception as e:
        return None, f"UDF ayrıştırma hatası: {type(e).__name__}: {e}"


def _parse_udf_ic(source: Path | str | bytes | io.BytesIO) -> tuple[UDFDocument | None, str | None]:
    input_stream = None
    if isinstance(source, (str, Path)):
        p = Path(source)
        if not p.exists():
            return None, f"Dosya bulunamadi: {p}"
        try:
            input_stream = io.BytesIO(p.read_bytes())
        except Exception as e:
            return None, f"Dosya okuma hatasi: {e}"
    elif isinstance(source, bytes):
        input_stream = io.BytesIO(source)
    elif isinstance(source, io.BytesIO):
        input_stream = source
    else:
        return None, "Gecersiz kaynak tipi."

    root = None
    try:
        with zipfile.ZipFile(input_stream, "r") as zf:
            if "content.xml" not in zf.namelist():
                return None, "UDF icinde content.xml bulunamadi."
            content_bytes = content_oku(zf)
            if _LXML_PARSER is not None:
                root = ET.fromstring(content_bytes, parser=_LXML_PARSER)
            else:
                root = ET.fromstring(content_bytes)
    except zipfile.BadZipFile:
        try:
            input_stream.seek(0)
            raw_bytes = dtd_reddet(input_stream.read())
            if _LXML_PARSER is not None:
                root = ET.fromstring(raw_bytes, parser=_LXML_PARSER)
            else:
                root = ET.fromstring(raw_bytes)
        except ET.ParseError as e:
            return None, f"XML parse hatasi: {e}"
        except Exception as e:
            return None, f"XML parse hatasi: {e}"
    except (ET.ParseError, Exception) as e:
        return None, f"XML parse hatasi: {e}"

    if root is None or root.tag != "template":
        return None, "Gecersiz UDF: kok eleman <template> degil."

    doc = UDFDocument()
    # Eksik sürüm sessizce "1.8" sayılmaz (biçim değişikliği gizlenmesin); boş bırakılır, çağıran uyarır.
    doc.format_id = root.get("format_id") or ""

    # === CONTENT ===
    content_elem = root.find("content")
    if content_elem is not None:
        doc.content_buffer = _clean_cdata(content_elem.text)
    else:
        doc.content_buffer = ""

    # === PROPERTIES ===
    props = root.find("properties")
    if props is not None:
        pf = props.find("pageFormat")
        if pf is not None:
            doc.page_format = PageFormat(
                mediaSizeName=pf.get("mediaSizeName", "A4"),
                leftMargin=_parse_float(pf.get("leftMargin"), 42.5),
                rightMargin=_parse_float(pf.get("rightMargin"), 28.3),
                topMargin=_parse_float(pf.get("topMargin"), 14.2),
                bottomMargin=_parse_float(pf.get("bottomMargin"), 14.2),
                paperOrientation=int(pf.get("paperOrientation", "1")),
                headerFOffset=_parse_float(pf.get("headerFOffset"), 20.0),
                footerFOffset=_parse_float(pf.get("footerFOffset"), 20.0),
            )
        bg = props.find("bgImage")
        if bg is not None:
            doc.bg_image_data = bg.get("bgImageData") or bg.get("bgImageSource")

    # === STYLES ===
    styles_elem = root.find("styles")
    if styles_elem is not None:
        for s in styles_elem.findall("style"):
            doc.styles.append(StyleDef(
                name=s.get("name", ""),
                family=s.get("family", "Dialog"),
                size=_parse_float(s.get("size"), 12.0),
                bold=_parse_bool(s.get("bold")),
                italic=_parse_bool(s.get("italic")),
                foreground=_parse_color(s.get("foreground")),
                background=_parse_color(s.get("background")),
                parent=s.get("parent"),
            ))

    # <data>: alan değerleri (ör. <birimAdi>Örnek 1. Asliye Hukuk Mahkemesi</birimAdi>) — Editör alanları bunlarla doldurur.
    b = _baglam()
    b["data"] = {}
    b["styles"] = {}
    b["liste"] = {}
    veri_elem = root.find("data")
    if veri_elem is not None:
        for d in veri_elem:
            b["data"][d.tag] = "".join(d.itertext())
    doc.field_data = dict(b["data"])
    w_elem = root.find("webID")
    if w_elem is not None:
        doc.web_id = " ".join((w_elem.get("id") or "").split())
    try:
        if hasattr(input_stream, "seek"):
            input_stream.seek(0)
        with zipfile.ZipFile(input_stream, "r") as zf2:
            if "documentproperties.xml" in zf2.namelist():
                m_ = re.search(rb'key="uyapdogrulamakodu">([^<]+)<', zf2.read("documentproperties.xml"))
                if m_:
                    doc.dogrulama_kodu = m_.group(1).decode("ascii", "ignore").strip()
    except Exception:
        pass
    if styles_elem is not None:
        for s_ in styles_elem.findall("style"):
            b["styles"][s_.get("name", "")] = {k: v for k, v in s_.attrib.items() if k in ("family", "size", "bold", "italic")}

    # === ELEMENTS ===
    elements_elem = root.find("elements")
    if elements_elem is not None:
        for child in elements_elem:
            tag = child.tag
            if tag == "paragraph":
                doc.elements.append(_parse_paragraph(child, doc.content_buffer))
            elif tag == "table":
                doc.elements.append(_parse_table(child, doc.content_buffer))
            elif tag == "page-break":
                # Editör yalnız içinde uzunluğu > 0 içerik olan page-break'te sayfa keser.
                etkin = any(_parse_float(c.get("length"), 0.0) > 0 for c in child.iter("content"))
                doc.elements.append(PageBreak(etkin=etkin))
            elif tag == "header":
                doc.header = _parse_header_footer(child, doc.content_buffer)
            elif tag == "footer":
                doc.footer = _parse_header_footer(child, doc.content_buffer)
            elif tag == "image":
                img_data = child.get("imageData", "")
                if img_data:
                    p = Paragraph()
                    p.images.append(ImageElement(
                        image_data=img_data,
                        width=_parse_float(child.get("width")),
                        height=_parse_float(child.get("height")),
                    ))
                    doc.elements.append(p)

    # Fallback for simple UDFs without <elements> section:
    # wrap the entire content as a single paragraph
    if not doc.elements and doc.content_buffer.strip():
        p = Paragraph(Alignment=0)
        p.runs.append(TextRun(
            start_offset=0,
            length=len(doc.content_buffer),
            family="Times New Roman",
            size=12.0,
        ))
        doc.elements.append(p)

    return doc, None


def validate_udf_structure(doc: UDFDocument) -> tuple[list, list]:
    """Validate a parsed UDFDocument.

    Returns (errors, warnings) where errors are structural problems and
    warnings are informational notes about the document.
    """
    errors: list = []
    warnings: list = []
    buf_len = len(doc.content_buffer)

    if not doc.content_buffer:
        warnings.append("Content buffer bos.")

    if not doc.elements:
        warnings.append("Hicbir element bulunamadi.")

    # Check that all offsets are within bounds
    for idx, elem in enumerate(doc.elements):
        if isinstance(elem, Paragraph):
            for r in elem.runs:
                if r.literal is not None:
                    continue
                end = r.start_offset + r.length
                if r.start_offset < 0 or r.start_offset >= buf_len:
                    errors.append(f"Element {idx}: startOffset={r.start_offset} buffer disinda (0-{buf_len})")
                if end > buf_len:
                    errors.append(f"Element {idx}: offset+length={end} buffer boyutunu ({buf_len}) asiyor")
        elif isinstance(elem, Table):
            for row in elem.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            if r.literal is not None:
                                continue
                            end = r.start_offset + r.length
                            if r.start_offset < 0 or r.start_offset >= buf_len:
                                errors.append(f"Tablo Element {idx}: startOffset={r.start_offset} disarida")
                            if end > buf_len:
                                errors.append(f"Tablo Element {idx}: offset+length={end} > {buf_len}")

    if doc.header:
        for p in doc.header.paragraphs:
            for r in p.runs:
                if r.start_offset + r.length > buf_len:
                    errors.append(f"Header: offset+length={r.start_offset + r.length} > {buf_len}")

    if doc.footer:
        for p in doc.footer.paragraphs:
            for r in p.runs:
                if r.start_offset + r.length > buf_len:
                    errors.append(f"Footer: offset+length={r.start_offset + r.length} > {buf_len}")

    return errors, warnings


def udf_content_to_plain_text(doc: UDFDocument) -> str:
    """Extract structured plain text from a UDFDocument, preserving paragraph/table layout."""
    lines: list = []

    for elem in doc.elements:
        if isinstance(elem, Paragraph):
            text = elem.collect_text(doc.content_buffer)
            # UYAP paragrafları kendi satır sonunu (1 karakterlik run) taşır; satırlar ayrıca satır sonuyla
            # birleştirildiği için paragraf sonundaki tek satır sonu atılır (aksi halde satırlar ikiye katlanır)
            if text.endswith("\n"):
                text = text[:-1]
            lines.append(text)
        elif isinstance(elem, Table):
            lines.append("--- TABLE ---")
            for row in elem.rows:
                row_texts = []
                for cell in row.cells:
                    cell_text = " | ".join(p.collect_text(doc.content_buffer) for p in cell.paragraphs)
                    row_texts.append(cell_text.strip())
                lines.append(" | ".join(row_texts))
            lines.append("--- END TABLE ---")
        elif isinstance(elem, PageBreak):
            lines.append("--- PAGE BREAK ---")
        elif isinstance(elem, ImageElement):
            lines.append("[GÖRSEL]")

    return "\n".join(lines)
