"""Sentetik örnek dilekçe üretir (tüm ad ve numaralar UYDURMADIR).
Builds a synthetic sample petition (all names and numbers are FICTITIOUS).

    python examples/make_sample.py            # -> examples/ornek_dilekce.udf
"""
from pathlib import Path

from uyap_udf import IKI_YANA, ORTA, SAG, Paragraf, Parca, udf_yaz

HEDEF = Path(__file__).with_name("ornek_dilekce.udf")


def _satir(etiket: str, deger: str) -> Paragraf:
    return Paragraf([Parca(etiket, kalin=True, alti_cizili=True), Parca("\t\t: " + deger)])


ICERIK = [
    Paragraf.duz("ÖRNEK 1. ASLİYE HUKUK MAHKEMESİ'NE", ORTA, kalin=True),
    Paragraf.duz(""),
    _satir("DOSYA NO", "2099/0 Esas (örnek)"),
    _satir("DAVACI", "Deneme Örnekoğlu"),
    _satir("VEKİLİ", "Av. Örnek Avukat"),
    _satir("DAVALI", "Sahte Şirket A.Ş."),
    _satir("KONU", "Cevaba cevap dilekçemizin sunulmasıdır."),
    Paragraf.duz(""),
    Paragraf.duz("AÇIKLAMALAR", ORTA, kalin=True),
    Paragraf.duz("\t1- Bu belge uyap-udf kitaplığının çıktısını göstermek için üretilmiş, tamamen uydurma bir "
                 "örnektir; içindeki kişi, kurum ve numaraların gerçekle ilgisi yoktur.", IKI_YANA),
    Paragraf.duz("\t2- Türkçe karakterler korunur: ğüşıöç İĞÜŞÖÇ, “tırnak” ve ’kesme’ işaretleri.", IKI_YANA),
    Paragraf.duz(""),
    Paragraf.duz("SONUÇ VE İSTEM", ORTA, kalin=True),
    Paragraf.duz("\tYukarıda açıklanan nedenlerle davanın kabulüne karar verilmesini saygılarımla arz ve talep "
                 "ederim.", IKI_YANA),
    Paragraf.duz(""),
    Paragraf.duz("Av. Örnek Avukat", SAG, kalin=True),
]

if __name__ == "__main__":
    print(udf_yaz(ICERIK, HEDEF, uzerine_yaz=True))
