"""Stilden gelen biçim Word'ün öncelik sırasıyla çözülür: varsayılan → tablo stili → stil zinciri → karakter stili → doğrudan."""
from __future__ import annotations

import re
import zipfile

import docx
import uyap_udf as U
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn


def _xml(s: str):
    return parse_xml(s.replace(">", f" {nsdecls('w')}>", 1) if "/>" not in s.split(">")[0] + ">" else s.replace("/>", f" {nsdecls('w')}/>", 1))


def _belge():
    d = docx.Document()
    kok = d.styles.element
    kok.find(qn("w:docDefaults")).getparent().replace(kok.find(qn("w:docDefaults")), _xml(
        '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:ascii="Yok"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'))
    for s in list(kok.findall(qn("w:style"))):
        if s.get(qn("w:styleId")) == "Normal":
            kok.replace(s, _xml('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'))
    for s in (
        '<w:style w:type="paragraph" w:styleId="Ata"><w:name w:val="Ata"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="400" '
        'w:hanging="200"/><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:sz w:val="27"/></w:rPr></w:style>',
        '<w:style w:type="paragraph" w:styleId="Alt"><w:name w:val="Alt"/><w:basedOn w:val="Ata"/><w:pPr><w:contextualSpacing/>'
        '<w:spacing w:before="80"/></w:pPr><w:rPr><w:sz w:val="30"/></w:rPr></w:style>',
        '<w:style w:type="character" w:styleId="Vurgu"><w:name w:val="Vurgu"/><w:rPr><w:b/><w:i/><w:color w:val="FF0000"/></w:rPr></w:style>',
        '<w:style w:type="paragraph" w:styleId="Dongu"><w:name w:val="Dongu"/><w:basedOn w:val="Dongu"/></w:style>',
        '<w:style w:type="table" w:styleId="Tablo"><w:name w:val="Tablo"/><w:pPr><w:spacing w:after="0"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>'
        '<w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr></w:tblStylePr></w:style>'):
        kok.append(_xml(s))
    return d


def _p(d, metin, stil=None, ppr="", rpr=""):
    p = d.add_paragraph()
    p._p.append(_xml(f'<w:pPr>{f"""<w:pStyle w:val="{stil}"/>""" if stil else ""}{ppr}</w:pPr>'))
    p._p.append(_xml(f"<w:r><w:rPr>{rpr}</w:rPr><w:t>{metin}</w:t></w:r>"))
    return p


def _xml_metni(udf):
    return zipfile.ZipFile(udf).read("content.xml").decode("utf-8")


def _oz(p):
    r = p.runs[0]
    return r.family, r.size, bool(r.bold), bool(r.italic), p.Alignment


def test_style_chain_theme_table_and_direct(tmp_path):
    d = _belge()
    _p(d, "tema")
    _p(d, "zincir", "Alt")
    _p(d, "karakter", "Alt", rpr='<w:rStyle w:val="Vurgu"/>')
    _p(d, "doğrudan", "Alt", ppr='<w:jc w:val="right"/><w:ind w:firstLine="300"/>', rpr='<w:rFonts w:ascii="Courier New"/><w:b w:val="0"/><w:sz w:val="21"/>')
    _p(d, "tanımsız", "YokBöyleStil")
    _p(d, "döngü", "Dongu")
    t = d.add_table(2, 1)
    t._tbl.tblPr.append(_xml('<w:tblStyle w:val="Tablo"/>'))
    for e in t._tbl.tblPr.findall(qn("w:tblStyle"))[:-1] + t._tbl.tblPr.findall(qn("w:tblLook")):
        t._tbl.tblPr.remove(e)
    t._tbl.tblPr.append(_xml('<w:tblLook w:val="0020"/>'))
    t.cell(0, 0).paragraphs[0].add_run("baş")
    t.cell(1, 0).paragraphs[0].add_run("gövde")
    d.save(str(tmp_path / "a.docx"))
    assert U.from_docx(tmp_path / "a.docx", tmp_path / "a.udf")
    doc, hata = U.parse(tmp_path / "a.udf")
    assert hata is None
    p = doc.elements
    tema = ("Cambria", 11, False, False, 0)
    assert _oz(p[0]) == tema and (p[0].SpaceAfter, p[0].LineSpacing) == (8, 0.08)
    assert _oz(p[1]) == ("Arial", 15, True, False, 3)
    assert (p[1].LeftIndent, p[1].FirstLineIndent, p[1].SpaceBefore, p[1].SpaceAfter) == (20, -10, 4, 0), "aynı stil komşuda boşluk yok"
    assert _oz(p[2]) == ("Arial", 15, False, True, 3) and p[2].runs[0].foreground == -65536, "iki stil düzeyinde kalın birbirini götürür"
    assert _oz(p[3]) == ("Courier New", 11, False, False, 2) and p[3].FirstLineIndent == 15
    assert not re.search(r'size="\d+\.', _xml_metni(tmp_path / "a.udf")) and not U.validate(tmp_path / "a.udf").uyarilar, "editör kesirli puntoyu 12 çizer"
    assert _oz(p[4]) == _oz(p[5]) == tema
    bas, govde = (s.cells[0].paragraphs[0] for s in p[6].rows)
    assert _oz(bas) == ("Cambria", 9, True, False, 1) and _oz(govde) == ("Cambria", 9, False, False, 0)
    assert bas.runs[0].foreground is None, "dolgu taşınmadığı için beyaz yazı görünmez kalırdı"


def test_udf_araliklari_word_varsayilanina_dusmez(tmp_path):
    """UDF'te aralık yoksa DOCX'e açıkça sıfır yazılır; geri dönüşte de aralık eklenmez."""
    U.write_udf("Birinci satır\nİkinci satır", tmp_path / "a.udf")
    assert U.to_docx(tmp_path / "a.udf", tmp_path / "a.docx")
    for q in docx.Document(str(tmp_path / "a.docx")).paragraphs:
        f = q.paragraph_format
        assert (f.line_spacing, f.space_before, f.space_after) == (1.0, 0, 0)
