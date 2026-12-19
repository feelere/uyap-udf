"""Komut satırı / command line: uyap-udf <komut> ...

  uyap-udf text   belge.udf               düz metin / plain text
  uyap-udf md     belge.udf               Markdown
  uyap-udf pdf    belge.udf belge.pdf     PDF
  uyap-udf docx   belge.udf belge.docx    DOCX
  uyap-udf from-docx belge.docx belge.udf DOCX → UDF
  uyap-udf from-text metin.txt belge.udf  düz metin → UDF
  uyap-udf check  belge.udf [--strict]    yapı doğrulama / structural validation (exit 1 on error)
"""
import argparse
import sys
from pathlib import Path

from . import from_docx, parse_udf, to_docx, to_markdown, to_pdf, udf_content_to_plain_text, udf_dogrula, udf_yaz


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
    for ad in ("pdf", "docx", "from-docx", "from-text"):
        p = alt.add_parser(ad)
        p.add_argument("kaynak", type=Path)
        p.add_argument("hedef", type=Path)
    c = alt.add_parser("check")
    c.add_argument("udf", type=Path)
    c.add_argument("--strict", action="store_true")
    x = ap.parse_args(argv)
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
        udf_yaz(x.kaynak.read_text(encoding="utf-8"), x.hedef)
    elif x.komut == "check":
        r = udf_dogrula(x.udf, siki=x.strict)
        for h in r.hatalar:
            print("HATA/ERROR:", h)
        for u in r.uyarilar:
            print("UYARI/WARNING:", u)
        print("geçerli / valid" if r.gecerli else "geçersiz / invalid")
        return 0 if r.gecerli else 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
