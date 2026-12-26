"""Word belgesinde sık görülen yapılar UDF'e kayıpsız ve editörün açabileceği biçimde geçer (sentetik belgeler).

Every structure here once produced a UDF that the UYAP editor refused to open, drew blank, or lost/duplicated text.
"""
import base64
import io
from pathlib import Path

import pytest

import uyap_udf as U
from tests.test_writer_render import _png

docx = pytest.importorskip("docx")
from docx.opc.constants import RELATIONSHIP_TYPE as RT  # noqa: E402
from docx.opc.packuri import PackURI  # noqa: E402
from docx.opc.part import Part  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Inches  # noqa: E402


def _xml(govde: str):
    bas, _, son = govde.partition(">") if not govde.split(">", 1)[0].endswith("/") else (govde[:-2], "", None)
    return parse_xml(f"{bas} {nsdecls('w', 'r')}/>" if son is None else f"{bas} {nsdecls('w', 'r')}>{son}")


def _cevir(d, tmp_path: Path):
    d.save(str(tmp_path / "a.docx"))
    assert U.from_docx(tmp_path / "a.docx", tmp_path / "a.udf")
    r = U.validate(tmp_path / "a.udf", siki=True)
    assert r.gecerli, r.hatalar
    doc, err = U.parse(tmp_path / "a.udf")
    assert err is None
    return doc, U.udf_content_to_plain_text(doc)


def test_merged_cells_keep_text_once(tmp_path):
    d = docx.Document()
    t = d.add_table(3, 3)
    t.cell(0, 0).merge(t.cell(0, 1)).text = "YATAY"
    t.cell(1, 2).merge(t.cell(2, 2)).text = "DİKEY"
    doc, metin = _cevir(d, tmp_path)
    assert metin.count("YATAY") == 1 and metin.count("DİKEY") == 1
    satirlar = doc.elements[0].rows
    assert [len(r.cells) for r in satirlar] == [2, 3, 3]
    assert satirlar[0].columnSpans[0] == pytest.approx(2 * satirlar[0].columnSpans[1], rel=.02)


def test_nested_table_hyperlink_insertion_textbox(tmp_path):
    d = docx.Document()
    d.add_table(1, 1).cell(0, 0).add_table(1, 2).cell(0, 1).text = "İÇ TABLO"
    p = d.add_paragraph("önce ")
    for x in ("<w:hyperlink><w:r><w:t>KÖPRÜ</w:t></w:r></w:hyperlink>",
              '<w:ins w:id="1" w:author="x"><w:r><w:t>EKLENEN</w:t></w:r></w:ins>',
              '<w:del w:id="2" w:author="x"><w:r><w:delText>SİLİNEN</w:delText></w:r></w:del>',
              "<w:sdt><w:sdtContent><w:r><w:t>ALAN</w:t></w:r></w:sdtContent></w:sdt>",
              "<w:r><w:pict><w:txbxContent><w:p><w:r><w:t>KUTU</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>"):
        p._p.append(_xml(x))
    _, metin = _cevir(d, tmp_path)
    assert "İÇ TABLO" in metin and "önce KÖPRÜEKLENENALAN\nKUTU" in metin and "SİLİNEN" not in metin


def test_footnotes_are_moved_to_the_end(tmp_path):
    d = docx.Document()
    notlar = (f'<w:footnotes {nsdecls("w")}><w:footnote w:type="separator" w:id="-1"><w:p/></w:footnote>'
              '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Not metni</w:t></w:r></w:p></w:footnote>'
              '</w:footnotes>')
    d.part.relate_to(Part(PackURI("/word/footnotes.xml"), "application/vnd.openxmlformats-officedocument."
                          "wordprocessingml.footnotes+xml", notlar.encode(), d.part.package), RT.FOOTNOTES)
    p = d.add_paragraph("Cümle")
    p._p.append(_xml('<w:r><w:footnoteReference w:id="2"/></w:r>'))
    p._p.append(_xml('<w:r><w:footnoteReference w:id="99"/></w:r>'))       # karşılığı olmayan başvuru yazılmaz
    d.add_paragraph("son")
    assert _cevir(d, tmp_path)[1] == "Cümle¹\nson\n" + "_" * 30 + "\n¹ Not metni"


def _liste(d, numid, duzey, metin):
    p = d.add_paragraph(metin)
    p._p.get_or_add_pPr().append(_xml(f'<w:numPr><w:ilvl w:val="{duzey}"/><w:numId w:val="{numid}"/></w:numPr>'))


def test_list_numbers_are_written(tmp_path):
    d = docx.Document()
    kok = d.part.numbering_part._element
    duzeyler = "".join(f'<w:lvl w:ilvl="{i}"><w:start w:val="{b}"/><w:numFmt w:val="{f}"/><w:lvlText w:val="{t}"/>'
                       '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
                       for i, (b, f, t) in enumerate((("1", "decimal", "%1."), ("1", "lowerLetter", "%1.%2)"),
                                                      ("4", "upperRoman", "%3-"), ("1", "bullet", "\uf0b7"))))
    kok.insert(0, _xml(f'<w:abstractNum w:abstractNumId="90">{duzeyler}</w:abstractNum>'))
    kok.append(_xml('<w:num w:numId="90"><w:abstractNumId w:val="90"/></w:num>'))
    kok.append(_xml('<w:num w:numId="91"><w:abstractNumId w:val="90"/><w:lvlOverride w:ilvl="0">'
                    '<w:startOverride w:val="7"/></w:lvlOverride></w:num>'))
    for numid, duzey, m in ((90, 0, "a"), (90, 1, "b"), (90, 1, "c"), (90, 2, "ç"), (90, 0, "d"), (90, 1, "e"), (90, 3, "f"),
                            (91, 0, "g"), (0, 0, "numarasız")):
        _liste(d, numid, duzey, m)
    d.add_paragraph("stilden", style="List Number")
    doc, metin = _cevir(d, tmp_path)
    assert metin.split("\n") == ["1.\ta", "1.a)\tb", "1.b)\tc", "IV-\tç", "2.\td", "2.a)\te", "•\tf", "7.\tg", "numarasız", "1.\tstilden"]
    assert (doc.elements[0].LeftIndent, doc.elements[0].FirstLineIndent) == (36, -18), "numara 18 pt'de, metin 36 pt'de"


def test_special_characters_and_breaks(tmp_path):
    d = docx.Document()
    p = d.add_paragraph("emoji 😀 𝐀 & < > \" ₺\tsekme")
    p.add_run().add_break()
    p.add_run("ikinci satır").font.name = 'A"b&c'
    p.add_run()._r.append(_xml('<w:noBreakHyphen/>'))
    d.add_page_break()
    d.add_paragraph("yeni sayfa").paragraph_format.page_break_before = True
    doc, metin = _cevir(d, tmp_path)
    assert metin.startswith("emoji • A & < > \" TL\tsekme\nikinci satır-\n")
    assert metin.count("--- PAGE BREAK ---") == 2 and all(e.etkin for e in doc.elements if isinstance(e, U.PageBreak))
    assert 'A"b&c' in {r.family for r in doc.elements[1].runs}


def test_header_footer_and_zero_width_table(tmp_path):
    d = docx.Document()
    d.sections[0].header.paragraphs[0].text = "ÜST"
    d.sections[0].footer.paragraphs[0].text = "ALT"
    t = d.add_table(1, 3)
    for g in t._tbl.iter(qn("w:gridCol")):
        g.set(qn("w:w"), "0")
    doc, _ = _cevir(d, tmp_path)
    assert doc.header.paragraphs[0].collect_text(doc.content_buffer).strip() == "ÜST"
    assert doc.footer.paragraphs[0].collect_text(doc.content_buffer).strip() == "ALT"
    assert doc.elements[0].columnSpans == [100, 100, 100], "sıfır oranlı tabloyu editör boş çizer"


def test_images_fit_page_and_foreign_formats(tmp_path):
    Image = pytest.importorskip("PIL.Image")
    tiff = io.BytesIO()
    Image.new("RGB", (5, 5), "red").save(tiff, "TIFF")
    d = docx.Document()
    d.add_paragraph("metin").add_run().add_picture(io.BytesIO(_png()), width=Inches(9), height=Inches(14))
    d.add_paragraph().add_run().add_picture(io.BytesIO(tiff.getvalue()), width=Inches(1))
    p = d.add_paragraph()
    p.add_run().add_picture(io.BytesIO(_png(7, 7)), width=Inches(1))
    d.part.rels[p._p.find(".//" + qn("a:blip")).get(qn("r:embed"))].target_part._blob = b"\x01\x00\x00\x00 EMF"
    doc, metin = _cevir(d, tmp_path)
    r = doc.elements[0].images[0]
    assert r.height < 842 and r.width / r.height == pytest.approx(9 / 14, rel=.01)
    assert base64.b64decode(doc.elements[1].images[0].image_data).startswith(b"\x89PNG")
    assert metin.endswith("[GÖRSEL]")


@pytest.mark.parametrize("word, udf", [(None, 0.15), (1.0, 0.0), (1.5, 0.5), (0.8, 0.0)])
def test_line_spacing_is_extra_ratio_both_ways(tmp_path, word, udf):
    d = docx.Document()
    d.add_paragraph("a").paragraph_format.line_spacing = word
    doc, _ = _cevir(d, tmp_path)
    assert doc.elements[0].LineSpacing == udf
    assert U.to_docx(tmp_path / "a.udf", tmp_path / "b.docx")
    assert docx.Document(str(tmp_path / "b.docx")).paragraphs[0].paragraph_format.line_spacing == 1 + udf


def test_characters_the_editor_prints_as_question_mark(tmp_path):
    """Gerçek büro belgelerinde bulundu: editör Windows-1254 dışındaki karakteri "?" basar."""
    from uyap_udf.basilir import basilir, basilmayan
    ornekler = {"1.000 ₺": "1.000 TL", "ε ve Ω": "epsilon ve ohm", "Σ": "Sigma", "ġEHRĠ aĢağı": "ŞEHRİ aşağı", "10⁴ m² x²ⁿ": "10^4 m² x^2n",
                "a ≥ b → c": "a >= b -> c", "☐ ☑ ✓": "[ ] [x] [x]", "ﬁil Ⅳ №5": "fiil IV No5", "Čapek": "Capek",
                "g\u0306 i\u0307": "ğ i", "bir\u200b\u2009iki\u2011üç": "bir iki-üç", "\uf0b7 madde": "• madde", "şğıİöçü “’—…€": "şğıİöçü “’—…€"}
    for girdi, beklenen in ornekler.items():
        assert basilir(girdi) == beklenen
        assert not basilmayan(basilir(girdi))
    d = docx.Document()
    for g in ornekler:
        d.add_paragraph(g)
    assert _cevir(d, tmp_path)[1].split("\n") == list(ornekler.values())
    U.write([U.Paragraf.duz("Bedel 5 ₺")], tmp_path / "y.udf")
    assert U.udf_content_to_plain_text(U.parse(tmp_path / "y.udf")[0]) == "Bedel 5 TL"
    U.write([U.Paragraf.duz("Б ₺")], tmp_path / "k.udf", basilabilir=False)
    assert "Б ₺" in U.validate(tmp_path / "k.udf").uyarilar[0], "karşılığı olmayan karakter en azından bildirilir"


def test_values_word_accepts_but_python_docx_rejects(tmp_path):
    """Gerçek büro belgesinde bulundu: jc="start" bütün çevirmeyi hatayla durduruyordu."""
    d = docx.Document()
    for jc in ("start", "end", "center", "both", "numTab", "lowKashida"):
        p = d.add_paragraph(jc)
        p._p.get_or_add_pPr().append(_xml('<w:spacing w:line="276.4" w:before="6pt" w:after="bozuk"/>'))
        p._p.pPr.append(_xml('<w:ind w:start="720.0" w:end="0.5in"/>'))
        p._p.pPr.append(_xml(f'<w:jc w:val="{jc}"/>'))
    d.sections[0]._sectPr.find(qn("w:pgMar")).set(qn("w:left"), "2cm")
    doc, metin = _cevir(d, tmp_path)
    assert [p.Alignment for p in doc.elements] == [0, 2, 1, 3, 3, 3] and metin.startswith("start\nend")
    p = doc.elements[0]
    assert (p.LeftIndent, p.RightIndent, p.SpaceBefore, p.SpaceAfter, p.LineSpacing) == (36, 36, 6, 10, 0.15), "okunamayan 'after' stilden gelir"
    assert doc.page_format.leftMargin == pytest.approx(56.7, abs=.1)


@pytest.mark.parametrize("oran", ["30,70", "90,210", "600,1400"])
def test_udf_to_docx_column_widths_are_ratios(tmp_path, oran):
    """columnSpans punto değil orandır: ölçeği ne olursa olsun tablo yazı alanını 3:7 böler."""
    import zipfile
    h = '<cell><paragraph><content startOffset="0" length="2"/></paragraph></cell>'
    xml = (f'<template format_id="1.8"><content><![CDATA[A\n]]></content><elements><table columnCount="2" columnSpans="{oran}">'
           f'<row>{h}{h}</row></table></elements></template>')
    with zipfile.ZipFile(tmp_path / "t.udf", "w") as z:
        z.writestr("content.xml", xml)
    assert U.to_docx(tmp_path / "t.udf", tmp_path / "t.docx")
    d = docx.Document(str(tmp_path / "t.docx"))
    s, t = d.sections[0], d.tables[0]
    alan = s.page_width - s.left_margin - s.right_margin
    for genislik in ([c.width for c in t.rows[0].cells], [c.width for c in t.columns]):
        assert [g / alan for g in genislik] == pytest.approx([.3, .7], abs=.01)


def _tablo_docx(tmp_path, tablo):
    import zipfile
    h = '<paragraph><content startOffset="0" length="2"/></paragraph></cell>'
    xml = ('<template format_id="1.8"><content><![CDATA[A\n]]></content><elements>' + tablo.replace("</cell>", h) + "</elements></template>")
    with zipfile.ZipFile(tmp_path / "t.udf", "w") as z:
        z.writestr("content.xml", xml)
    assert U.to_docx(tmp_path / "t.udf", tmp_path / "t.docx")
    d = docx.Document(str(tmp_path / "t.docx"))
    s = d.sections[0]
    return d.tables[0], s.page_width - s.left_margin - s.right_margin


def test_udf_to_docx_rows_with_their_own_spans_fill_the_table(tmp_path):
    """Satıra özgü columnSpans birleşik hücredir; oranı olmayan eksik satırı editör eşit böler. Satır sonunda boş hücre kalmaz."""
    t, alan = _tablo_docx(tmp_path, '<table columnCount="3" columnSpans="50,150,100"><row columnSpans="300"><cell></cell></row>'
                          '<row><cell></cell><cell></cell><cell></cell></row><row columnSpans="200,100"><cell></cell><cell></cell></row>'
                          '<row><cell></cell><cell></cell></row></table>')
    for satir, beklenen in zip(t.rows, ([1], [1 / 6, .5, 1 / 3], [2 / 3, 1 / 3], [.5, .5]), strict=True):
        assert [tc.width / alan for tc in satir._tr.tc_lst] == pytest.approx(beklenen, abs=.01)
        assert sum(tc.grid_span for tc in satir._tr.tc_lst) == len(t.columns)
        assert all(c.text == "A" for c in satir.cells)


def test_udf_to_docx_colspan_and_rowspan(tmp_path):
    t, _ = _tablo_docx(tmp_path, '<table columnCount="3"><row><cell rowspan="2"></cell><cell colspan="2"></cell></row>'
                       '<row><cell></cell><cell></cell></row><row><cell></cell></row></table>')
    assert [[(tc.grid_span, tc.vMerge) for tc in r._tr.tc_lst] for r in t.rows] == [
        [(1, "restart"), (2, None)], [(1, "continue"), (1, None), (1, None)], [(3, None)]]


def test_cli_apostrophes_says_when_no_file_is_written(tmp_path, capsys):
    from uyap_udf.cli import main
    U.udf_yaz("ANKARA'NIN", tmp_path / "a.udf", kesme=False)
    assert main(["apostrophes", str(tmp_path / "a.udf"), str(tmp_path / "b.udf")]) == 0
    assert capsys.readouterr().out.startswith("1 ") and (tmp_path / "b.udf").is_file()
    assert main(["apostrophes", str(tmp_path / "b.udf"), str(tmp_path / "c.udf")]) == 0
    assert "no file written" in capsys.readouterr().out and not (tmp_path / "c.udf").exists()
