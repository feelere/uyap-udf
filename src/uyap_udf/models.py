"""UDF document data models.

These models represent the full structure of a UYAP UDF document,
including content buffer, elements (paragraphs, tables, images, etc.),
page properties, and styles.
"""
from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class TextRun:
    """A formatted text segment referencing the content buffer."""
    start_offset: int
    length: int
    family: str = "Times New Roman"
    size: float = 12.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strikethrough: bool = False
    superscript: bool = False
    subscript: bool = False
    foreground: int | None = None
    background: int | None = None
    style: str | None = None
    # Buffer'a başvurmayan <tab>/<space> öğeleri için sabit metin ("	" / " "); None ise buffer'dan okunur.
    literal: str | None = None
    # <field fieldName=...>: alan adı. Değer belgenin <data> bölümündedir (UYAP Editör onu gösterir); literal'e konur.
    field_name: str | None = None
    kind: str = "content"   # content | field | space | tab

    def resolve_text(self, content_buffer: str) -> str:
        if self.literal is not None:
            return self.literal
        return content_buffer[self.start_offset:self.start_offset + self.length]


@dataclass
class ImageElement:
    """An embedded image within a paragraph."""
    image_data: str  # base64-encoded
    width: float | None = None
    height: float | None = None
    description: str = ""


@dataclass
class Paragraph:
    """A document paragraph with alignment, indentation, and runs."""
    Alignment: int = 0  # 0=left, 1=center, 2=right, 3=justify
    LeftIndent: float = 0.0
    RightIndent: float = 0.0
    FirstLineIndent: float = 0.0
    LineSpacing: float = 0.0   # UDF'te EK satır aralığı oranı (0.0 = tek, 0.3 = %130)
    SpaceBefore: float = 0.0   # UDF: SpaceAbove
    SpaceAfter: float = 0.0    # UDF: SpaceBelow
    Hanging: float = 0.0       # asılı girinti: 2. ve sonraki satırlar LeftIndent+Hanging'den başlar
    Bulleted: bool = False
    Numbered: bool = False
    ListLevel: int = 0
    ListId: str = ""
    isaret: str = ""           # editörün Numbered paragrafın önüne çizdiği numara ("1)", "2.", "3-"); metin tamponunda yoktur
    runs: list[TextRun] = field(default_factory=list)
    images: list[ImageElement] = field(default_factory=list)
    spaces: int = 0
    # TabSet="55.0:0:0,247.0:0:0" -> [(konum_pt, hizalama)]; Swing'de son duraktan sonra her sekme 5 birim ilerler.
    tabset: list[tuple[float, int]] = field(default_factory=list)
    resolver: str = ""

    def collect_text(self, content_buffer: str) -> str:
        parts: list[str] = [self.isaret + " "] if self.isaret else []
        for run in self.runs:
            parts.append(run.resolve_text(content_buffer))
        parts.append(" " * self.spaces)
        return "".join(parts)


@dataclass
class Cell:
    """A table cell containing paragraphs."""
    paragraphs: list[Paragraph] = field(default_factory=list)
    colspan: int = 1
    rowspan: int = 1
    bgColor: int | None = None
    vAlign: str = "top"
    border: str | None = None   # hücreye özgü: borderCell | borderNone


@dataclass
class Row:
    """A table row containing cells."""
    cells: list[Cell] = field(default_factory=list)
    height: float | None = None
    columnSpans: list[float] = field(default_factory=list)   # satıra özgü sütun oranları (birleşik hücre böyle yazılır)


@dataclass
class Table:
    """A document table."""
    columnCount: int = 1
    columnSpans: list[float] = field(default_factory=list)
    border: str = "borderCell"
    rows: list[Row] = field(default_factory=list)
    tableName: str = ""


@dataclass
class PageBreak:
    """A page break element.

    etkin (editör davranışı): UYAP Doküman Editörü <page-break>'i yalnız içinde uzunluğu > 0 bir <content>
    varsa sayfa sonu sayar (o içerik görünmez); boş <page-break/> ya da sıfır uzunluklu içerik yok sayılır.
    """
    etkin: bool = True


@dataclass
class HeaderFooter:
    """Header or footer with paragraphs."""
    paragraphs: list[Paragraph] = field(default_factory=list)
    background: int | None = None
    foreground: int | None = None
    start_page: int = 1
    elements: list = field(default_factory=list)    # Paragraph | Table, belgedeki sırasıyla (paragraphs yalnız paragraflar)
    sayfa_no: SayfaNo | None = None


@dataclass
class SayfaNo:
    """Editörün üst/alt bilgiye kendiliğinden çizdiği sayfa numarası (pageNumber-*)."""
    hiza: int = 1               # 0 sol, 1 orta, 2 sağ
    toplam: bool = False        # "2/5" biçimi
    ayrac: str = "/"
    on_metin: str = ""
    run: TextRun = field(default_factory=lambda: TextRun(-1, 0, literal="", family="Arial", size=11.0))


@dataclass
class PageFormat:
    """Page layout properties."""
    mediaSizeName: str = "A4"
    leftMargin: float = 42.5
    rightMargin: float = 28.3
    topMargin: float = 14.2
    bottomMargin: float = 14.2
    paperOrientation: int = 1  # 1=portrait, 2=landscape
    headerFOffset: float = 20.0    # üst/alt bilginin kâğıt kenarına uzaklığı
    footerFOffset: float = 20.0


@dataclass
class StyleDef:
    """A named style definition."""
    name: str
    family: str = "Dialog"
    size: float = 12.0
    bold: bool = False
    italic: bool = False
    foreground: int | None = None
    background: int | None = None
    parent: str | None = None


@dataclass
class UDFDocument:
    """Complete parsed UDF document."""
    content_buffer: str = ""
    page_format: PageFormat = field(default_factory=PageFormat)
    header: HeaderFooter | None = None
    footer: HeaderFooter | None = None
    elements: list = field(default_factory=list)  # Paragraph | Table | PageBreak
    styles: list[StyleDef] = field(default_factory=list)
    bg_image_data: str | None = None
    field_data: dict = field(default_factory=dict)   # <data> bölümü: alan adı -> değer
    web_id: str = ""            # UYAP webID (alt bilgi metni)
    dogrulama_kodu: str = ""    # documentproperties.xml uyapdogrulamakodu (QR adresi)
    format_id: str = "1.8"
