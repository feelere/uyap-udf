"""Kişisel veri tarayıcısı hem yakalamalı hem de depoyu temiz bulmalı."""
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
import pii_scan  # noqa: E402

KOK = Path(__file__).resolve().parents[1]


def test_repository_is_clean():
    assert pii_scan.tara([KOK]) == []


def test_scanner_catches_planted_samples(tmp_path: Path):
    # Sentetik, rastgele üretilmiş değerler; gerçek kişiye ait değildir.
    tc = "10000000146"                      # sağlama toplamı geçerli sentetik numara  # pii-ok
    assert pii_scan.tc_gecerli(tc)
    (tmp_path / "a.txt").write_text(  # pii-ok
        "\n".join([f"no {tc}", "TR33 0006 1005 1978 6457 8413 26", "kisi@ornek-alan.net", "0532 111 22 33",  # pii-ok
                   r"D:\Dosyalar\x", "ghp_" + "a" * 30, "12345678901 (geçersiz sağlama: atlanır)",  # pii-ok
                   "kisi@example.com izinli", f"{tc} pii-ok"]), encoding="utf-8")  # pii-ok
    with zipfile.ZipFile(tmp_path / "b.udf", "w") as z:
        z.writestr("content.xml", f"<x>{tc} 2019/123 E. 2099/1 E.</x>")  # uydurma numaralar  # pii-ok
    turler = sorted(b.rsplit(": ", 1)[1] for b in pii_scan.tara([tmp_path]))
    assert turler == sorted(["tc_kimlik", "iban", "eposta", "telefon", "surucu_yolu", "jeton", "tc_kimlik", "dosya_no"])
    assert pii_scan.main([str(tmp_path)]) == 1
