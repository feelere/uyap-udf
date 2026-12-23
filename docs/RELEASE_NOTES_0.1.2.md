# uyap-udf 0.1.2 — sürüm notu / release note

**Türkçe.** UDF → DOCX'te tablo sütunları artık sayfaya oranlı dağılıyor; eskiden oranlar punto sayıldığı için tablo dar kalıyor ya da
sayfadan taşıyordu. `to_docx` düz metin dosya yolunu kabul ediyor. Aşırı sütun sayısı, sonsuz ya da geçersiz ölçü yazan bozuk UDF'ler
PDF'e çevirmeyi kilitlemiyor. İçinde DOCTYPE bulunan ya da açılınca sınırı aşan DOCX dosyaları metin kaybetmek yerine açık bir
iletiyle reddediliyor. README ve `docs` içindeki her örnek artık her değişiklikte otomatik çalıştırılıyor.
Üretilen dosyayı kullanmadan önce UYAP Doküman Editörü'nde açıp bakın. Bu proje UYAP'ın ya da Adalet Bakanlığı'nın resmî ürünü değildir.

**English.** UDF → DOCX now spreads table columns over the page in proportion; the ratios used to be read as points, which left tables
too narrow or running off the page. `to_docx` accepts plain string paths. Broken UDFs with huge column counts or non-finite measurements
no longer freeze or abort PDF output. DOCX files with a DOCTYPE or an oversized payload are rejected with a clear message instead of
losing text. Every example in the README and `docs` is now executed on each change. Open generated files in the UYAP editor before
relying on them. This is not an official product of UYAP or the Ministry of Justice.

Ayrıntı / Details: [CHANGELOG.md](../CHANGELOG.md)
