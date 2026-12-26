# uyap-udf

[![tests](https://github.com/feelere/uyap-udf/actions/workflows/ci.yml/badge.svg)](https://github.com/feelere/uyap-udf/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

**UYAP UDF belgelerini okuma, yazma, doğrulama ve dönüştürme için Python kitaplığı ve komut satırı aracı.**
*A Python library and CLI to read, write, validate and convert UYAP UDF documents.* — [English below](#english)

---

## Türkçe

UDF, Türkiye'de Ulusal Yargı Ağı Projesi'nin (UYAP) Doküman Editörü'nün kullandığı belge biçimidir: mahkemeye sunulan
dilekçeler ve UYAP'tan indirilen evrakın çoğu bu biçimdedir. Biçimin açık bir belgesi yoktur ve editör yalnız Java
masaüstü programı olarak dağıtılır. `uyap-udf` biçimi saf Python ile okur ve yazar; Java ya da UYAP editörü gerekmez.

### Ne yapar

| İş | İşlev | Komut |
|---|---|---|
| UDF → düz metin | `parse_udf` + `udf_content_to_plain_text` | `uyap-udf text belge.udf` |
| UDF → Markdown (tablo, kalın/italik, hizalama) | `to_markdown` | `uyap-udf md belge.udf` |
| UDF → PDF (yazı tipi, sekme durakları, tablo, resim, form alanları) | `to_pdf` | `uyap-udf pdf belge.udf belge.pdf` |
| UDF → DOCX | `to_docx` | `uyap-udf docx belge.udf belge.docx` |
| DOCX → UDF (Word stilleri, listeler, dipnotlar, tablolar, resimler) | `from_docx` | `uyap-udf from-docx belge.docx belge.udf` |
| Metin / paragraflar → editörde açılan UDF | `udf_yaz` | `uyap-udf from-text metin.txt belge.udf` |
| İşaretli metin (`**kalın**`, `__altı çizili__`, `~~italik~~`, `[ORTA]`) → UDF | `isaretli_paragraflar` | `uyap-udf from-text --markup metin.txt belge.udf` |
| Var olan UDF'de düz kesmeyi (') tipografik kesmeye (’) çevirme (değişecek yer yoksa dosya yazılmaz) | `udf_kesme_duzelt` | `uyap-udf apostrophes eski.udf yeni.udf` |
| Yapı doğrulama (olağan / sıkı, birden çok dosya) | `udf_dogrula` | `uyap-udf check *.udf --strict` |

### Kurulum

**İlk kez mi kullanıyorsunuz?** Kurulumdan ilk UDF'nize tek sayfa: [docs/ILK_ADIM.md](docs/ILK_ADIM.md).

```bash
pip install "uyap-udf[all] @ git+https://github.com/feelere/uyap-udf"
# ya da geliştirme için
git clone https://github.com/feelere/uyap-udf && cd uyap-udf && pip install -e ".[dev]"
```

Python 3.10+. Ek bağımlılıklar isteğe bağlıdır: `[pdf]` → reportlab, `[docx]` → python-docx ve Pillow, `[all]` → hepsi.
Linux'ta PDF'te Türkçe harflerin doğru çıkması için TrueType yazı tipi gerekir:
`sudo apt install fonts-liberation` (Times New Roman/Arial ile aynı ölçüde). Başka bir dizin için
`UYAP_UDF_FONT_DIR` ortam değişkeni kullanılabilir.

### Kullanım

```python
from uyap_udf import Paragraf, Parca, ORTA, IKI_YANA, udf_yaz, udf_dogrula, parse_udf, to_pdf

ps = [
    Paragraf.duz("ÖRNEK 1. ASLİYE HUKUK MAHKEMESİ'NE", ORTA, kalin=True),
    Paragraf([Parca("DAVACI", kalin=True, alti_cizili=True), Parca("\t\t: Deneme Örnekoğlu")]),
    Paragraf.duz("\tAçıklamalar…", IKI_YANA),
]
udf_yaz(ps, "dilekce.udf")                       # yazılan dosya kendiliğinden doğrulanır
print(udf_dogrula("dilekce.udf", siki=True).gecerli)
to_pdf("dilekce.udf", "dilekce.pdf")
```

Örnek dosya: `python examples/make_sample.py` → `examples/ornek_dilekce.udf`. Denemek için `examples/ilk_dilekce.txt` ve
`examples/ilk_dilekce.docx` de vardır. Bütün örnekler tamamen uydurma metindir.

`python -m uyap_udf …` de aynı komutları çalıştırır. Kitaplık tür ipuçlarıyla gelir (`py.typed`).

### Güvenilmeyen dosyalar

UYAP'tan ya da başkasından gelen dosyalar için: `content.xml` boyut sınırıyla okunur (zip bombası; varsayılan
256 MiB, `UYAP_UDF_MAX_XML_BYTES` ile değişir), `<!DOCTYPE>`/`<!ENTITY>` içeren XML reddedilir (XXE, varlık
genişletme), `parse_udf` hiçbir girdide istisna fırlatmaz, `(None, "hata")` döner. Testlerde 250 rastgele Türkçe belge
gidiş-dönüş ve bozuk girdi örnekleri koşar. Açık bildirmek için: [SECURITY.md](SECURITY.md).

### UDF biçimi notları

Ayrıntılı not: [docs/FORMAT.md](docs/FORMAT.md).


- UDF bir ZIP arşividir; içinde `content.xml` (e-imzalı belgede ayrıca `sign.sgn`) bulunur.
- `<template format_id="1.8">` altında belgenin **tüm metni** tek bir `<content><![CDATA[…]]></content>` içindedir.
  `<elements>` altındaki `<paragraph>`, `<table>`, `<page-break>` düğümleri metni `startOffset`/`length` ile gösteren
  biçim run'larından (`<content family=… size=… bold=…>`) oluşur. Ofsetler UTF-16 kod birimi sayar; bu yüzden yazıcı
  BMP dışı karakterleri (emoji gibi) reddeder.
- Editörün açtığı belgelerde her paragraf 1 karakterlik satır sonu run'ıyla biter, sekmeler metnin içindedir (ayrı
  `<tab>` düğümü yok) ve `<styles>` altında `default` ile `hvl-default` stilleri bulunur. Sıkı doğrulama bu kuralları denetler.
- Form alanlarının değerleri `<data>` bölümündedir; ayrıştırıcı bunları okur ve PDF'te alan adı yerine değeri basar.
- E-imzalı bir UDF'nin içeriği değiştirilirse imza geçersiz olur; `udf_kesme_duzelt` gibi araçlar imzalı dosyayı reddeder.

### Sınırlar

- Bu proje UYAP'la ya da Adalet Bakanlığı'yla ilişkili değildir; biçim gözlemle çıkarılmıştır.
- PDF çıktısı editör görünümüne yakındır ama piksel eşliği iddia etmez. E-imza paneli ve editör filigranı çizilmez.
- UYAP editörü gri tonlu ve az renkli resmi soluk basar. DOCX → UDF bu resimleri doğru basılan kipe çevirir; hazır bir UDF için
  `uyap_udf.resim.basilir_kopya` yalnız PDF basmaya yarayan düzeltilmiş bir kopya üretir.
- E-imza (`sign.sgn`) doğrulanmaz ve üretilmez; imzalama UYAP/e-imza araçlarıyla yapılır.
- Sıkı doğrulama "editörde açılır" garantisi değildir; bilinen yapısal hataları yakalar.
- DOCX → UDF: yazı tipi, punto, renk, hizalama, girinti ve satır aralığı Word stillerinden çözülür. UDF'de karşılığı olmayan
  yapılar metin olarak korunur: liste numarası paragrafın başına, dipnot numarasıyla belgenin sonuna, metin kutusu bulunduğu
  paragrafın ardına yazılır. Word başlığı, görünümü korunan olağan bir paragraf olur. Hücre dolgu rengi taşınmaz.
- Editör Windows-1254 dışındaki karakterleri (₺, ≥, → gibi) `?` basar; yazıcı bunların yerine okunur karşılık yazar (₺ → TL).

### Yol haritası

`uyap-udf`, Türk hukuku için planlanan bir dizi açık kaynak projenin ilkidir. Sıradaki projeler henüz plan aşamasındadır;
yayımlanmış bir şey yoktur. Öneriler için konu (issue) açabilirsiniz.

Katkı için: [CONTRIBUTING.md](CONTRIBUTING.md). Lisans: [MIT](LICENSE).

---

## English

UDF is the document format of UYAP Doküman Editörü, the editor of Turkey's National Judiciary Informatics System
(UYAP). Most petitions filed with Turkish courts and most documents downloaded from UYAP are `.udf` files. The format
has no public specification and the editor ships only as a Java desktop application. `uyap-udf` reads and writes it in
pure Python — no Java, no UYAP editor required.

### Features

- **Read** any UDF into a typed document model (paragraphs, runs, tables, images, page breaks, header/footer, form fields).
- **Convert** UDF → plain text, Markdown, PDF (ReportLab, honours fonts, tab stops, tables, images) and DOCX.
- **Import** DOCX → UDF (Word styles, lists, footnotes, tables, images).
- **Write** UDF files that open in the official editor, from plain text or from styled paragraphs.
- **Validate** structure in normal mode (what real UYAP files satisfy) or strict mode (what the editor is known to open).

### Install

**New here?** One page from install to your first UDF: [docs/QUICKSTART.md](docs/QUICKSTART.md).

```bash
pip install "uyap-udf[all] @ git+https://github.com/feelere/uyap-udf"
```

Python 3.10+. Extras: `[pdf]` (reportlab), `[docx]` (python-docx, Pillow), `[all]`. On Linux install a TrueType font with
Turkish glyphs for PDF output: `sudo apt install fonts-liberation` (metric-compatible with Times New Roman / Arial),
or point `UYAP_UDF_FONT_DIR` at your font directory.

### Usage

```bash
uyap-udf text  petition.udf
uyap-udf md    petition.udf > petition.md
uyap-udf pdf   petition.udf petition.pdf
uyap-udf docx  petition.udf petition.docx
uyap-udf from-docx draft.docx draft.udf
uyap-udf from-text draft.txt  draft.udf
uyap-udf from-text --markup draft.txt draft.udf   # **bold** __underline__ ~~italic~~ [ORTA]
uyap-udf apostrophes old.udf new.udf      # ANKARA'NIN -> ANKARA’NIN (refuses e-signed files; writes nothing if there is nothing to change)
uyap-udf check *.udf --strict             # exit code 1 if any file is invalid
python -m uyap_udf text petition.udf
```

```python
import uyap_udf as U

doc, err = U.parse("petition.udf")
print(U.to_plain_text(doc))
U.to_pdf("petition.udf", "petition.pdf")
U.write("BAŞLIK\n\n\tGövde metni", "letter.udf")    # validated on write
print(U.validate("letter.udf", siki=True).gecerli)    # strict structural check
```

The public API keeps its original Turkish names (`udf_yaz`, `udf_dogrula`, `Paragraf`, `Parca`, …) with English
aliases (`write`, `validate`, `Para`, `Run`, `parse`, `to_plain_text`, `to_pdf`, `to_docx`, `from_docx`, `to_markdown`).

### Untrusted input

`content.xml` is read with a size cap (ZIP bombs; 256 MiB by default, `UYAP_UDF_MAX_XML_BYTES`), XML containing
`<!DOCTYPE>`/`<!ENTITY>` is rejected (XXE, entity expansion), and `parse_udf` never raises — it returns
`(None, "error")`. The test-suite includes 250 random Turkish round-trips and hostile inputs. Report issues privately:
[SECURITY.md](SECURITY.md).

### Format notes

Full notes: [docs/FORMAT.md](docs/FORMAT.md).


A UDF is a ZIP holding `content.xml` (plus `sign.sgn` when e-signed). The whole text lives in a single CDATA block;
`<paragraph>`/`<table>` elements reference it through `startOffset`/`length` runs counted in UTF-16 code units (so the
writer rejects non-BMP characters such as emoji). Files the editor opens end each paragraph with a one-character
line-break run, keep tabs inline, and declare `default` and `hvl-default` under `<styles>` — strict validation checks
exactly this.

### Limitations

Not affiliated with UYAP or the Turkish Ministry of Justice; the format was inferred by observation. PDF output is
close to, not pixel-identical with, the editor. E-signatures are neither verified nor produced. Strict validation is
not a guarantee that the editor will open a file.

DOCX → UDF resolves fonts, sizes, colours, alignment, indents and spacing from Word styles. Structures UDF has no equivalent
for are kept as text: list numbers go in front of the paragraph, footnotes to the end of the document with their number, and
text boxes after the paragraph that holds them. Word headings become ordinary paragraphs that keep their look. Cell shading
is not carried over. The editor prints characters outside Windows-1254 (₺, ≥, →) as `?`, so the writer replaces them with a
readable equivalent (₺ → TL).

### Roadmap

`uyap-udf` is the first of a planned series of open-source projects for Turkish law. The next ones are still plans; nothing
else has been released yet. Suggestions are welcome as issues.

Contributions: see [CONTRIBUTING.md](CONTRIBUTING.md) (synthetic data only; CI runs a personal-data guard,
`tools/pii_scan.py`). Changes: [CHANGELOG.md](CHANGELOG.md). License: [MIT](LICENSE).
