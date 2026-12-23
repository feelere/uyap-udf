"""Depoya kişisel veri girmesin diye basit tarayıcı (CI'da her push'ta koşar).
Simple personal-data guard run in CI: Turkish national ID numbers (with checksum), TR IBANs, e-mail addresses,
Turkish mobile numbers, absolute drive paths, common API-token shapes, and real case-number patterns inside .udf files.

    python tools/pii_scan.py [path ...]     # exit 1 if anything is found

Bilinçli sentetik örnekler için satıra `pii-ok` yazın / mark intentional synthetic samples with `pii-ok`.
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

ATLA = {".git", "__pycache__", ".pytest_cache", ".venv", "venv", "build", "dist", ".yerel", ".ruff_cache"}
IZINLI_EPOSTA = re.compile(r"(?i)(noreply@anthropic\.com|users\.noreply\.github\.com|example\.(com|org))")
DESENLER = {
    "tc_kimlik": re.compile(r"(?<!\d)[1-9]\d{10}(?!\d)"),
    "iban": re.compile(r"\bTR\s?\d{2}(?:\s?\d{4}){5}\s?\d{2}\b"),
    "eposta": re.compile(r"[\w.+-]+@[\w-]+\.[A-Za-z][\w.]*"),
    "telefon": re.compile(r"(?<![\d.])(?:\+90\s?|0)5\d{2}[\s-]?\d{3}[\s-]?\d{2}[\s-]?\d{2}(?!\d)"),
    "surucu_yolu": re.compile(r"(?<![\w])[A-BD-Z]:[\\/]|[Cc]:[\\/]Users[\\/]"),
    # Yalnız .udf/.docx içinde aranır: gerçek belgenin en belirgin izi. Uydurma örnekte "2099/..." ya da "…/…" kullanın.
    "dosya_no": re.compile(r"(?<![\d/.])(?:19|20)\d{2}\s?/\s?\d{1,6}\s?(?:E|K|Esas|Karar|D\.\s?İş|Soruşturma|Sor)\b"),
    "jeton": re.compile(r"ghp_[A-Za-z0-9]{20,}|github_pat_\w{20,}|sk-[A-Za-z0-9_-]{20,}|AKIA[0-9A-Z]{16}"  # pii-ok
                        r"|AIza[0-9A-Za-z_-]{30,}|xox[bp]-[\w-]{10,}|-----BEGIN [A-Z ]*PRIVATE KEY"),
}


def tc_gecerli(s: str) -> bool:
    d = [int(c) for c in s]
    return d[9] == ((sum(d[0:9:2]) * 7 - sum(d[1:8:2])) % 10) and d[10] == sum(d[:10]) % 10


def metinler(kok: Path):
    for f in sorted(kok.rglob("*") if kok.is_dir() else [kok]):
        if not f.is_file() or ATLA & set(f.parts):
            continue
        if f.suffix.lower() in (".udf", ".docx", ".zip"):
            try:
                with zipfile.ZipFile(f) as z:
                    for n in z.namelist():
                        if n.endswith(".xml"):
                            yield f"{f}!{n}", z.read(n).decode("utf-8", "replace")
            except zipfile.BadZipFile:
                yield str(f), f.read_bytes().decode("utf-8", "replace")
            continue
        try:
            yield str(f), f.read_text(encoding="utf-8")
        except (UnicodeDecodeError, OSError):
            continue


def tara(yollar: list[Path]) -> list[str]:
    bulgular = []
    for kok in yollar:
        for ad, metin in metinler(kok):
            for no, satir in enumerate(metin.splitlines(), 1):
                if "pii-ok" in satir:
                    continue
                for tur, d in DESENLER.items():
                    for m in d.finditer(satir):
                        if tur == "tc_kimlik" and not tc_gecerli(m.group(0)):
                            continue
                        if tur == "dosya_no" and ("!" not in ad or m.group(0).startswith("2099")):
                            continue
                        if tur == "eposta" and IZINLI_EPOSTA.search(m.group(0)):
                            continue
                        bulgular.append(f"{ad}:{no}: {tur}")
    return bulgular


def main(argv: list[str] | None = None) -> int:
    yollar = [Path(a) for a in (argv if argv is not None else sys.argv[1:])] or [Path(".")]
    b = tara(yollar)
    for x in b:
        print(x)
    print(f"pii_scan: {len(b)} bulgu / findings")
    return 1 if b else 0


if __name__ == "__main__":
    raise SystemExit(main())
