"""Word'ün biçim hesabı: belge varsayılanı → tablo stili → paragraf stili zinciri (basedOn) → karakter stili → doğrudan biçim.

python-docx yalnız öğenin kendi üzerindeki değeri verir; stilden gelen yazı tipi, punto ve hizalama okunmazsa belge UDF'te
hep Times New Roman 12, sola yaslı çıkar (22.12.2026).
"""
from __future__ import annotations

from docx.oxml import parse_xml
from docx.oxml.ns import qn

_KAPALI = ("false", "0", "off", "none")
_GECISLI = ("b", "i")                   # stil düzeyleri arasında birbirini tersine çeviren özellikler
_HIZA = {"left": 0, "center": 1, "right": 2}
_DURAK = {"left": 0, "start": 0, "num": 0, "right": 1, "end": 1, "center": 2, "decimal": 3}      # UDF TabSet hizası
KENARLAR = ("top", "left", "bottom", "right", "insideH", "insideV")
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _run_ozellikleri(rpr, tema: dict) -> dict:
    if rpr is None:
        return {}
    d = {}
    yt = rpr.find(qn("w:rFonts"))
    if yt is not None:                                   # aynı düzeyde tema yazı tipi açık addan önce gelir
        for ad in ("ascii", "hAnsi"):
            aile = tema.get((yt.get(qn(f"w:{ad}Theme")) or "")[:5]) or yt.get(qn(f"w:{ad}"))
            if aile:
                d["family"] = aile
                break
    sz = rpr.find(qn("w:sz"))
    if sz is not None:
        v = sz.get(qn("w:val"), "")
        try:
            d["size"] = round(float(v[:-2]) if v.endswith("pt") else float(v) / 2, 2)
        except ValueError:
            pass
    for ad in _GECISLI:
        e = rpr.find(qn(f"w:{ad}"))
        if e is not None:
            d[ad] = e.get(qn("w:val"), "true") not in _KAPALI
    u = rpr.find(qn("w:u"))
    if u is not None:
        d["u"] = u.get(qn("w:val"), "single") not in (*_KAPALI, "")
    ust = rpr.find(qn("w:vertAlign"))
    if ust is not None:
        d["ust"] = ust.get(qn("w:val")) == "superscript"
    renk = rpr.find(qn("w:color"))
    if renk is not None:
        try:
            d["renk"] = int(renk.get(qn("w:val"), ""), 16)
        except ValueError:
            d["renk"] = None                             # auto
    return d


def _par_ozellikleri(ppr) -> dict:
    if ppr is None:
        return {}
    d = {}
    jc = ppr.find(qn("w:jc"))
    if jc is not None:
        d["jc"] = _HIZA.get(jc.get(qn("w:val")), 3)
    for etiket in ("ind", "spacing"):
        e = ppr.find(qn(f"w:{etiket}"))
        if e is None:
            continue
        for k, v in e.attrib.items():
            ad = k.rsplit("}", 1)[-1]
            try:
                d[ad] = v if ad == "lineRule" else v not in _KAPALI if ad.endswith("Autospacing") else float(v)
            except ValueError:
                pass
        if etiket == "ind" and "firstLine" in d and "hanging" not in d:
            d["hanging"] = 0.0                           # alt düzeydeki "firstLine" üst düzeyin "hanging"ini kaldırır
    for ad in ("contextualSpacing", "pageBreakBefore"):
        e = ppr.find(qn(f"w:{ad}"))
        if e is not None:
            d[ad] = e.get(qn("w:val"), "true") not in _KAPALI
    duraklar = {}
    for t in ppr.findall(qn("w:tabs") + "/" + qn("w:tab")):
        try:                                             # "clear" üst düzeydeki durağı kaldırır (None)
            duraklar[float(t.get(qn("w:pos"), ""))] = _DURAK.get(t.get(qn("w:val")))
        except ValueError:
            pass
    if duraklar:
        d["tabs"] = duraklar
    return d


def _ekle(ust: dict, alt: dict) -> dict:
    """Alt düzey üst düzeyi ezer; sekme durakları ise birikir."""
    d = ust | alt
    if "tabs" in ust and "tabs" in alt:
        d["tabs"] = ust["tabs"] | alt["tabs"]
    return d


def kenarlar(oge) -> dict:
    """tblBorders/tcBorders → {kenar: çizgi var mı}; yazılmamış kenar sözlükte yoktur."""
    if oge is None:
        return {}
    d = {}
    for ad in KENARLAR:
        for x in (ad, {"left": "start", "right": "end"}.get(ad, ad)):
            k = oge.find(qn(f"w:{x}"))
            if k is not None:
                d[ad] = k.get(qn("w:val"), "") not in ("", "none", "nil", "0")
    return d


class Bicimler:
    def __init__(self, document):
        kok = document.styles.element
        self.tema = {}
        for r in document.part.rels.values():
            if r.reltype.endswith("/theme") and not r.is_external:
                for uc in ("major", "minor"):
                    e = parse_xml(r.target_part.blob).find(f".//{_A}{uc}Font/{_A}latin")
                    if e is not None and e.get("typeface"):
                        self.tema[uc] = e.get("typeface")
        self.stil = {s.get(qn("w:styleId")): s for s in kok.findall(qn("w:style"))}
        self.varsayilan = {s.get(qn("w:type")): s.get(qn("w:styleId")) for s in kok.findall(qn("w:style"))
                           if s.get(qn("w:default")) in ("1", "true", "on")}
        self.taban_r = {"family": "Times New Roman", "size": 10.0} | _run_ozellikleri(
            kok.find("/".join(qn(x) for x in ("w:docDefaults", "w:rPrDefault", "w:rPr"))), self.tema)
        self.taban_p = _par_ozellikleri(kok.find("/".join(qn(x) for x in ("w:docDefaults", "w:pPrDefault", "w:pPr"))))
        self._bellek: dict = {}
        ara = next((r.target_part.blob for r in document.part.rels.values() if r.reltype.endswith("/settings") and not r.is_external), None)
        e = parse_xml(ara).find(qn("w:defaultTabStop")) if ara else None
        try:
            self.sekme_araligi = float(e.get(qn("w:val"))) if e is not None else 720.0
        except (TypeError, ValueError):
            self.sekme_araligi = 720.0

    def _zincir(self, kimlik, tur: str) -> list:
        """Stil öğeleri, kökten yaprağa. Tanımsız stil Word'deki gibi varsayılan stile düşer."""
        s = self.stil.get(kimlik)
        if s is None or s.get(qn("w:type")) != tur:
            s = self.stil.get(self.varsayilan.get(tur))
        zincir: list = []
        while s is not None and s not in zincir:
            zincir.append(s)
            b = s.find(qn("w:basedOn"))
            s = self.stil.get(b.get(qn("w:val"))) if b is not None else None
        return zincir[::-1]

    def _stil(self, kimlik, tur: str) -> tuple[dict, dict]:
        """Stil zincirinin birleşik (run, paragraf) özellikleri."""
        if (kimlik, tur) not in self._bellek:
            r, p = {}, {}
            for s in self._zincir(kimlik, tur):
                r |= _run_ozellikleri(s.find(qn("w:rPr")), self.tema)
                p = _ekle(p, _par_ozellikleri(s.find(qn("w:pPr"))))
            self._bellek[kimlik, tur] = r, p
        return self._bellek[kimlik, tur]

    def _tablo(self, p) -> tuple[dict, dict]:
        """Paragrafı saran hücrenin tablo stili: bütün tablo, şerit, ilk/son sütun, ilk/son satır, köşe hücresi sırasıyla."""
        tc = next((a for a in p.iterancestors() if a.tag in (qn("w:tc"), qn("w:txbxContent"))), None)
        if tc is None or tc.tag != qn("w:tc"):
            return {}, {}
        if tc in self._bellek:
            return self._bellek[tc]
        tr = next(tc.iterancestors(qn("w:tr")))
        tbl = next(tr.iterancestors(qn("w:tbl")))
        pr = tbl.find(qn("w:tblPr"))
        ts = pr.find(qn("w:tblStyle")) if pr is not None else None
        kimlik = ts.get(qn("w:val")) if ts is not None else None
        rr, pp = (dict(x) for x in self._stil(kimlik, "table"))
        bak = pr.find(qn("w:tblLook")) if pr is not None else None
        bit = int(bak.get(qn("w:val")) or "0", 16) if bak is not None else 0

        def acik(ad: str, maske: int) -> bool:
            v = bak.get(qn(f"w:{ad}")) if bak is not None else None
            return bool(bit & maske) if v is None else v not in _KAPALI

        satirlar = [x for x in tbl.iter(qn("w:tr")) if next(x.iterancestors(qn("w:tbl"))) is tbl]
        hucreler = [x for x in tr.iter(qn("w:tc")) if next(x.iterancestors(qn("w:tr"))) is tr]
        s, h = satirlar.index(tr), hucreler.index(tc)
        ust, alt = acik("firstRow", 0x20) and s == 0, acik("lastRow", 0x40) and s == len(satirlar) - 1
        ilk, son = acik("firstColumn", 0x80) and h == 0, acik("lastColumn", 0x100) and h == len(hucreler) - 1
        turler = []
        if not acik("noVBand", 0x400):
            turler.append("band1Vert" if (h - acik("firstColumn", 0x80)) % 2 == 0 else "band2Vert")
        if not acik("noHBand", 0x200) and not ust:
            turler.append("band1Horz" if (s - acik("firstRow", 0x20)) % 2 == 0 else "band2Horz")
        turler += [ad for ad, var in (("firstCol", ilk), ("lastCol", son), ("firstRow", ust), ("lastRow", alt), ("neCell", ust and son),
                                      ("nwCell", ust and ilk), ("seCell", alt and son), ("swCell", alt and ilk)) if var]
        zincir = self._zincir(kimlik, "table")
        for tur in turler:
            for st in zincir:
                for k in st.findall(qn("w:tblStylePr")):
                    if k.get(qn("w:type")) == tur:
                        rr |= _run_ozellikleri(k.find(qn("w:rPr")), self.tema)
                        pp = _ekle(pp, _par_ozellikleri(k.find(qn("w:pPr"))))
        self._bellek[tc] = rr, pp
        return rr, pp

    @staticmethod
    def stil_kimligi(p):
        ppr = p.pPr
        e = ppr.find(qn("w:pStyle")) if ppr is not None else None
        return e.get(qn("w:val")) if e is not None else None

    def run(self, p, r=None) -> dict:
        """Run'ın (r=None: paragraf işaretinin) hesaplanmış biçimi: family, size, b, i, u, ust (üst simge), renk."""
        ppr = p.pPr
        rpr = r.find(qn("w:rPr")) if r is not None else ppr.find(qn("w:rPr")) if ppr is not None else None
        ks = rpr.find(qn("w:rStyle")) if rpr is not None else None
        duzeyler = [self._tablo(p)[0], self._stil(self.stil_kimligi(p), "paragraph")[0],
                    self._stil(ks.get(qn("w:val")) if ks is not None else None, "character")[0]]
        d = dict(self.taban_r)
        for x in duzeyler:
            d |= x
        for ad in _GECISLI:
            d[ad] = self.taban_r.get(ad, False) or sum(x.get(ad, False) for x in duzeyler) % 2 == 1
        return d | _run_ozellikleri(rpr, self.tema)

    def paragraf(self, p, liste_ind: dict | None = None) -> dict:
        """Paragrafın hesaplanmış özellikleri (twip). liste_ind: numaralandırma düzeyinin girintisi; stil ile doğrudan
        biçim arasında uygulanır."""
        d = self.taban_p
        for x in (self._tablo(p)[1], self._stil(self.stil_kimligi(p), "paragraph")[1], liste_ind or {}, _par_ozellikleri(p.pPr)):
            d = _ekle(d, x)
        return d

    def tablo_kenarlari(self, tbl) -> dict:
        """Tablonun altı kenarı: tablo stili zinciri, üstüne tablonun kendi çizgileri. Hiç yazılmamışsa Word çizgi çizmez."""
        pr = tbl.find(qn("w:tblPr"))
        ts = pr.find(qn("w:tblStyle")) if pr is not None else None
        d = dict.fromkeys(KENARLAR, False)
        for s in self._zincir(ts.get(qn("w:val")) if ts is not None else None, "table"):
            d |= kenarlar(s.find(qn("w:tblPr") + "/" + qn("w:tblBorders")))
        return d | kenarlar(pr.find(qn("w:tblBorders")) if pr is not None else None)
