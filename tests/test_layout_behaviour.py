"""Ayrıştırıcı ve çizicinin gerçek belgelerde görülen ama az sınanmış davranışları (sentetik belgeler)."""
import base64
import io
import zipfile
from pathlib import Path

import pytest

import uyap_udf as U
from tests.test_writer_render import _png

pytest.importorskip("reportlab")
pypdf = pytest.importorskip("pypdf")
RESIM = base64.b64encode(_png()).decode()


class Belge:
    """Metni ve offset'leri kendisi biriktiren küçük UDF kurucusu."""

    def __init__(self):
        self.metin, self.ogeler = "", []

    def c(self, metin: str, ozellik: str = "", etiket: str = "content") -> str:
        so = len(self.metin)
        self.metin += metin
        return f'<{etiket} startOffset="{so}" length="{len(metin)}" {ozellik}/>'

    def p(self, metin: str, ozellik: str = "", run: str = "") -> str:
        return f"<paragraph {ozellik}>{self.c(metin + chr(10), run)}</paragraph>"

    def bayt(self, ek: str = "", ek_dosya: dict | None = None, sayfa: str = 'topMargin="42" bottomMargin="42"') -> bytes:
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w") as z:
            z.writestr("content.xml", f'<?xml version="1.0" encoding="UTF-8"?><template format_id="1.8"><content><![CDATA['
                       f'{self.metin}]]></content><properties><pageFormat mediaSizeName="1" {sayfa}/></properties>{ek}<elements '
                       f'resolver="hvl-default">{"".join(self.ogeler)}</elements><styles><style name="hvl-default" '
                       'family="Times New Roman" size="12"/><style name="kucuk" family="Arial" size="8" bold="true"/></styles>'
                       '</template>')
            for ad, veri in (ek_dosya or {}).items():
                z.writestr(ad, veri)
        return b.getvalue()


def _pdf(veri: bytes, tmp_path: Path):
    (tmp_path / "a.udf").write_bytes(veri)
    U.to_pdf(tmp_path / "a.udf", tmp_path / "a.pdf")
    return pypdf.PdfReader(str(tmp_path / "a.pdf"))


def _konumlar(sayfa) -> dict:
    """{kelime: (x, y)} — PDF'e gerçekten basılan yer."""
    s = {}
    sayfa.extract_text(visitor_text=lambda t, cm, tm, f, b: t.strip() and s.setdefault(t.strip(), (tm[4] + cm[4], tm[5] + cm[5])))
    return s


def test_numbered_paragraphs_show_editor_numbers(tmp_path):
    b = Belge()

    def oz(tur, kimlik, duzey=1):
        return f'Numbered="true" ListId="{kimlik}" ListLevel="{duzey}" NumberType="NUMBER_TYPE_NUMBER_{tur}" LeftIndent="{25 * duzey}"'
    b.ogeler = [b.p("bir", oz("PARANTHESE", 1)), b.p("ara"), b.p("iki", oz("PARANTHESE", 1)), b.p("başka", oz("TRE", 2)),
                b.p("alt", oz("DOT", 1, 2)), b.p("üç", oz("PARANTHESE", 1)), b.p("alt baştan", oz("DOT", 1, 2)),
                b.p("sayısız", 'Numbered="false"')]
    v = b.bayt()
    beklenen = ["1) bir", "ara", "2) iki", "1- başka", "a. alt", "3) üç", "a. alt baştan", "sayısız"]
    for _ in range(2):                                   # sayaç belgeler arasında taşınmaz
        assert U.udf_content_to_plain_text(U.parse(v)[0]).split("\n") == beklenen
    metin = " ".join(_pdf(v, tmp_path).pages[0].extract_text().split())
    assert all(n in metin for n in ("1)", "2)", "3)", "1-", "a."))
    docx = pytest.importorskip("docx")
    (tmp_path / "n.udf").write_bytes(v)
    assert "2) iki" in U.to_markdown(tmp_path / "n.udf")
    U.to_docx(tmp_path / "n.udf", tmp_path / "n.docx")
    assert docx.Document(str(tmp_path / "n.docx")).paragraphs[2].text == "2) iki"


def test_field_values_replace_placeholders(tmp_path):
    b = Belge()
    b.ogeler = [f'<paragraph>{b.c("mahkemeAdi", "fieldName=" + chr(34) + "mahkemeAdi" + chr(34), "field")}'
                f'{b.c(" ", "", "space")}{b.c("bosAlan", "fieldName=" + chr(34) + "bosAlan" + chr(34), "field")}<tab/>son'
                f'{b.c(chr(10))}</paragraph>']
    v = b.bayt("<data><mahkemeAdi>Örnek\nMahkemesi</mahkemeAdi></data>")
    assert U.udf_content_to_plain_text(U.parse(v)[0]) == "Örnek\nMahkemesi bosAlan\t"
    metin = _pdf(v, tmp_path).pages[0].extract_text()
    assert "Mahkemesi" in metin and "mahkemeAdi" not in metin


def test_space_and_tab_follow_paragraph_style():
    b = Belge()
    b.ogeler = [f'<paragraph resolver="kucuk">{b.c("a")}{b.c(" ", "", "space")}<tab/>{b.c("b" + chr(10))}</paragraph>']
    assert {(r.family, r.size) for r in U.parse(b.bayt())[0].elements[0].runs} == {("Arial", 8.0)}


@pytest.mark.parametrize("hiza, beklenen", [(0, lambda x, w: 200), (1, lambda x, w: 200 - w), (2, lambda x, w: 200 - w / 2)])
def test_tab_stops_left_right_center(tmp_path, hiza, beklenen):
    fitz = pytest.importorskip("fitz")
    b = Belge()
    b.ogeler = [b.p("A\tDEGER", f'TabSet="200.0:{hiza}:0,bozuk:x,,300"')]
    v = b.bayt(sayfa='leftMargin="50" topMargin="42"')
    _pdf(v, tmp_path)
    with fitz.open(tmp_path / "a.pdf") as pdf:
        kutu = pdf[0].search_for("DEGER")[0]
    x, w = kutu.x0, kutu.width
    assert x == pytest.approx(50 + beklenen(x, w), abs=1.5)


def test_uyap_verification_footer(tmp_path):
    b = Belge()
    alt = b.p("Bu Evrak e-imzalıdır")
    b.ogeler = [b.p(f"satır {i}") for i in range(80)] + [f"<footer>{alt}</footer>"]
    v = b.bayt('<webID id="AbC1  xYz"/>', {"documentproperties.xml": '<e><entry key="uyapdogrulamakodu">kod123</entry></e>'})
    doc, _ = U.parse(v)
    assert doc.web_id == "AbC1 xYz" and doc.dogrulama_kodu == "kod123"
    r = _pdf(v, tmp_path)
    assert len(r.pages) >= 2
    for i, s in enumerate(r.pages, 1):
        m = s.extract_text()
        assert f"{i}/{len(r.pages)}" in m and "AbC1 xYz" in m and "e-imzalıdır" in m
    assert min(y for k, (_, y) in _konumlar(r.pages[0]).items() if k.startswith("satır")) > 84, "gövde alt bilgiye binmez"


def test_tables_with_row_widths_spans_and_borders(tmp_path):
    b = Belge()

    def h(m, oz=""):
        return f"<cell {oz}>{b.p(m)}</cell>"
    b.ogeler = [f'<table columnCount="3" columnSpans="100,100,100" border="borderTable"><row columnSpans="250,50">{h("GENİŞ")}'
                f'{h("DAR")}</row><row>{h("s1")}{h("s2", "bgColor=" + chr(34) + "-256" + chr(34))}{h("s3")}</row></table>',
                f'<table columnCount="3" border="borderNone"><row>{h("k1", "colspan=" + chr(34) + "2" + chr(34) + " border=" + chr(34) + "borderCell" + chr(34))}'
                f'{h("k2", "rowspan=" + chr(34) + "5" + chr(34))}</row><row>{h("k3")}<cell/></row></table>',
                '<table columnCount="1"/>']
    k = _konumlar(_pdf(b.bayt(sayfa='leftMargin="42.5" rightMargin="42.5"'), tmp_path).pages[0])
    gen = 595.3 - 85
    assert k["DAR"][0] - k["GENİŞ"][0] == pytest.approx(gen * 250 / 300, abs=1), "satırın kendi sütun oranı"
    assert k["s2"][0] - k["s1"][0] == pytest.approx(gen / 3, abs=1)
    assert k["k2"][0] - k["k1"][0] == pytest.approx(gen * 2 / 3, abs=1) and "k3" in k


def test_oversized_image_and_row_do_not_abort_pdf(tmp_path):
    b = Belge()
    uzun = "".join(b.p(f"madde {i}") for i in range(90))
    b.ogeler = [f'<paragraph><image imageData="{RESIM}" width="900" height="3000"/>{b.c(chr(10))}</paragraph>',
                f'<image imageData="{RESIM}" width="20" height="20"/>', f'<paragraph><image imageData="bozuk"/>{b.c(chr(10))}</paragraph>',
                f"<table><row><cell>{uzun}</cell></row></table>"]
    r = _pdf(b.bayt(), tmp_path)
    metin = "".join(s.extract_text() for s in r.pages)
    assert len(r.pages) >= 3 and "madde 0" in metin and "madde 89" in metin and "[GÖRSEL]" in metin


def test_same_style_runs_join_and_blank_lines_keep_height(tmp_path):
    b = Belge()
    b.ogeler = [f'<paragraph>{b.c("Koyu")}{b.c("yazı")}{b.c(chr(10))}</paragraph>', f'<paragraph>{b.c(chr(10), "size=" + chr(34) + "40" + chr(34))}</paragraph>',
                "<paragraph/>", b.p("alt")]
    k = _konumlar(_pdf(b.bayt(), tmp_path).pages[0])
    assert "Koyuyazı" in k and k["Koyuyazı"][1] - k["alt"][1] == pytest.approx((12 + 40 + 12) * 1.19, abs=2)


def test_document_without_elements_and_empty_document(tmp_path):
    b = Belge()
    b.metin = "yalın metin"
    assert U.udf_content_to_plain_text(U.parse(b.bayt())[0]) == "yalın metin"
    b.metin = ""
    doc, _ = U.parse(b.bayt('<properties/>'))
    assert U.validate_udf_structure(doc)[1] and len(_pdf(b.bayt(), tmp_path).pages) == 1


def test_bad_numbers_fall_back_and_overflow_is_reported():
    b = Belge()
    b.metin = "abcdef"
    bozuk = '<paragraph LeftIndent="x" LineSpacing=""><content startOffset="0" length="3" size="y" foreground="mavi"/></paragraph>'
    disari = '<paragraph><content startOffset="99" length="3"/><content startOffset="4" length="50"/></paragraph>'
    b.ogeler = [bozuk, disari]
    doc, err = U.parse(b.bayt())
    r = doc.elements[0].runs[0]
    assert err is None and doc.elements[0].LeftIndent == 0 and r.size == 12 and r.foreground is None
    assert [x.resolve_text(doc.content_buffer) for x in doc.elements[1].runs] == ["ef"], "dışarıdaki başvuru atlanır, taşan kırpılır"
    tasan = U.Paragraph(runs=[U.TextRun(start_offset=50, length=9)])
    from uyap_udf.models import Cell, HeaderFooter, Row, Table
    doc.elements = [tasan, Table(rows=[Row(cells=[Cell(paragraphs=[tasan])])])]
    doc.header = doc.footer = HeaderFooter(paragraphs=[tasan])
    hatalar = U.validate_udf_structure(doc)[0]
    assert len(hatalar) == 6 and {h.split()[0].rstrip(":") for h in hatalar} == {"Element", "Tablo", "Header", "Footer"}
