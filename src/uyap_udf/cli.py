"""Komut satırı / command line: uyap-udf <komut> ...

  uyap-udf text   belge.udf               düz metin / plain text
  uyap-udf md     belge.udf               Markdown
  uyap-udf pdf    belge.udf belge.pdf     PDF
  uyap-udf docx   belge.udf belge.docx    DOCX
  uyap-udf from-docx belge.docx belge.udf DOCX → UDF
  uyap-udf from-text metin.txt belge.udf  düz metin → UDF (--markup: **kalın** __altı çizili__ ~~italik~~ [ORTA])
  uyap-udf apostrophes kaynak.udf hedef.udf  ek ayıran ' → ’ (yeni dosyaya; e-imzalı dosya reddedilir;
                                          değişecek yer yoksa dosya yazılmaz / no file if nothing to change)
  uyap-udf check  a.udf [b.udf ...] [--strict]  yapı doğrulama / validation (exit 1 on error)
"""
import argparse
import sys
from pathlib import Path

from . import (
    from_docx,
    isaretli_paragraflar,
    parse_udf,
    to_docx,
    to_markdown,
    to_pdf,
    udf_content_to_plain_text,
    udf_dogrula,
    udf_kesme_duzelt,
    udf_yaz,
)


def main(argv=None) -> int:
    for akis in (sys.stdout, sys.stderr):      # Windows konsolunda Türkçe harfler UnicodeEncodeError vermesin
        try:
            akis.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="uyap-udf", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    alt = ap.add_subparsers(dest="komut", required=True)
    for ad in ("text", "md"):
        alt.add_parser(ad).add_argument("udf", type=Path)
    for ad in ("pdf", "docx", "from-docx", "from-text", "apostrophes"):
        p = alt.add_parser(ad)
        p.add_argument("kaynak", type=Path)
        p.add_argument("hedef", type=Path)
        if ad == "from-text":
            p.add_argument("--markup", action="store_true", help="**kalın** __altı çizili__ ~~italik~~ [ORTA] [SAĞ]")
            p.add_argument("--force", action="store_true", help="overwrite target")
    c = alt.add_parser("check")
    c.add_argument("udf", type=Path, nargs="+")
    c.add_argument("--strict", action="store_true")
    x = ap.parse_args(argv)
    try:
        kod = _calistir(x)
    except ImportError as e:
        print(f"HATA/ERROR: eksik paket / missing package: {e.name}. python -m pip install python-docx reportlab", file=sys.stderr)
        return 1
    except (OSError, ValueError) as e:
        print(f"HATA/ERROR: {e}", file=sys.stderr)
        return 1
    if kod == 0 and x.komut in ("pdf", "docx", "from-docx", "from-text"):
        print(f"yazıldı / written: {x.hedef}")
    return kod


def _calistir(x) -> int:
    if x.komut == "text":
        doc, err = parse_udf(x.udf)
        if err:
            print(err, file=sys.stderr)
            return 1
        print(udf_content_to_plain_text(doc))
    elif x.komut == "md":
        print(to_markdown(x.udf))
    elif x.komut == "pdf":
        to_pdf(x.kaynak, x.hedef)
    elif x.komut == "docx":
        return 0 if to_docx(x.kaynak, x.hedef) else 1
    elif x.komut == "from-docx":
        return 0 if from_docx(x.kaynak, x.hedef) else 1
    elif x.komut == "from-text":
        metin = x.kaynak.read_text(encoding="utf-8-sig")
        udf_yaz(isaretli_paragraflar(metin) if x.markup else metin, x.hedef, uzerine_yaz=x.force)
    elif x.komut == "apostrophes":
        n = udf_kesme_duzelt(x.kaynak, x.hedef)
        print(f"{n} yer değişti / replaced; yazıldı / written: {x.hedef}" if n else
              "0: değişecek yer yok, dosya yazılmadı / nothing to change, no file written")
    elif x.komut == "check":
        kod = 0
        for yol in x.udf:
            r = udf_dogrula(yol, siki=x.strict)
            print(f"{yol}: " + ("geçerli / valid" if r.gecerli else "geçersiz / invalid"))
            for h in r.hatalar:
                print("  HATA/ERROR:", h)
            for u in r.uyarilar:
                print("  UYARI/WARNING:", u)
            kod = kod or (0 if r.gecerli else 1)
        return kod
    return 0


if __name__ == "__main__":
    sys.exit(main())
