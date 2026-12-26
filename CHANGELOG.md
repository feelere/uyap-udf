# Changelog

## Unreleased

- Fixed: tab-aligned columns, signature blocks and hanging numbers moved in both DOCX directions. Tab stops, hanging indents and
  the different default stops (72 pt in the UYAP editor, 36 pt in Word) are now carried over. Trailing spaces that centre a
  right-aligned signature block keep their width in Word.
- Fixed: borderless tables got lines in both directions. All four line types and per-cell lines are kept.
- Fixed: headers and footers lost images, mixed formatting, tables, page numbers, "not on the first page" and their distance from the
  paper edge.
- Fixed: UDF → PDF measured tab stops from the margin instead of the left indent and used 5 pt steps in paragraphs without stops; page
  numbers are drawn and a tall header no longer overlaps the text.
- Fixed: greyscale scans came out pale and pictures with 16 or fewer colours lost light text in UDFs made from DOCX. Such pictures and
  CMYK JPEGs are re-encoded so the UYAP editor prints them as dark as the original. `uyap_udf.resim.basilir_kopya` makes the same
  corrected copy of an existing UDF for printing.
- UDF → PDF writes picture data in binary instead of ASCII85: documents with photos or scans are several times faster and a fifth
  smaller.
- UDF → DOCX keeps strikethrough, text background, superscript and subscript.
- Fixed: DOCX → UDF put a space instead of a tab after list numbers, left large gaps above and below pictures and shifted right-aligned
  lines that end with spaces. Footnotes (the UYAP editor has none) now follow the text under a separator line, with raised marks.
- Fixed: UDF → DOCX ignored merged table cells, so shorter rows ended with empty boxes. A row's own `columnSpans`,
  `colspan` and `rowspan` now become real Word merges, and every row fills the table width.
- `uyap-udf apostrophes` says in words when there was nothing to change and no file was written.

## 0.1.2 — 2026-12-24

- Fixed: UDF → DOCX read `columnSpans` as points although they are ratios, so tables came out narrower than the page or
  ran off it. Column widths now share the text area in the same proportions as in the PDF output.

- Fixed: `to_docx("a.udf", "b.docx")` with plain string paths raised `AttributeError`; only `Path` objects worked.
- Fixed: a tiny UDF declaring a huge `columnCount` or span froze UDF → PDF. Counts are capped at 256.
- Fixed: `nan`/`inf` measurements and very narrow table columns aborted UDF → PDF; measurements that cannot fit the page
  now give a one-line `ValueError`.
- DOCX → UDF rejects files with a DOCTYPE (text after the entity was silently lost) and applies the unpacked-size cap.
- The personal-data guard also looks for case numbers inside sample `.udf`/`.docx` files.
- CI runs every command and Python example in the README and docs (`tools/doc_examples.py`).
- CI installs the built wheel into a clean environment and runs the command line from it.

## 0.1.1 — 2026-12-22

- One-page getting-started guides: `docs/ILK_ADIM.md` (Turkish) and `docs/QUICKSTART.md` (English).
- Fictitious sample files to try the tool with: `examples/ilk_dilekce.txt` and `examples/ilk_dilekce.docx`
  (`examples/make_word_sample.py` rebuilds the latter).
- CLI: file conversions print the path they wrote; a missing file, an existing target or a missing optional package gives a
  one-line message and exit code 1 instead of a traceback.
- CLI: `from-text` accepts UTF-8 files with a byte order mark (Windows Notepad and PowerShell 5).

## 0.1.0 — 2026-12-22

First release.

- DOCX to UDF writes text colour as opaque ARGB. Without the alpha byte UYAP Doküman Editörü drew coloured text (for
  example Word's blue headings) fully transparent.
- UDF to DOCX writes zero paragraph spacing explicitly, so Word's template defaults no longer widen the text.
- PDF: when no system font has Turkish glyphs, ReportLab's bundled Vera is embedded before falling back to Helvetica.
- Fixed: DOCX → UDF wrote `mediaSizeName="A4"`; the UYAP editor expects a number (`1` = A4) and refused to open the
  file (NullPointerException). The validator now rejects a non-numeric `mediaSizeName`.
- Fixed: two more DOCX → UDF outputs the editor refused to open — text with non-BMP characters (emoji) and font names
  containing a quote.
- Fixed: DOCX → UDF silently dropped text in hyperlinks, tracked insertions, footnotes/endnotes, text boxes, nested
  tables and headers/footers, and list numbers; merged cells repeated their text; tables without grid widths and
  oversized pictures came out blank in the editor; page breaks were lost; TIFF/WEBP pictures are converted to PNG.
- Fixed: `LineSpacing` is an *extra* ratio in UDF (0.5 = one and a half lines). DOCX → UDF wrote Word's multiplier
  (single spacing became 2.2 lines) and UDF → DOCX wrote the extra ratio as the multiplier.
- Fixed: the editor prints every character outside Windows-1254 as `?` (₺, ≥, →, ☐, Greek, U+2011…). DOCX → UDF and
  `udf_yaz` now write a readable equivalent (₺ → TL; `basilabilir=False` turns it off) and the validator warns.
- Fixed: DOCX files with `start`/`end` alignment or decimal/unit measures (accepted by Word) aborted the conversion.
- DOCX → UDF: font, size, alignment, indents and spacing are resolved the way Word does (document defaults, theme fonts, table
  style, `basedOn` chain, character style, direct formatting); before, anything coming from a style was lost.
- Fixed: font sizes are written as whole numbers; the editor silently draws `14.0` or `10.5` at 12 pt. The validator warns.
- Fixed: a style based on itself froze DOCX → UDF when the document had lists.
- UDF → DOCX: pictures keep their size and are also exported from table cells; landscape pages are really landscape.
- PDF: rows with their own `columnSpans` are drawn with those widths; pictures and rows taller than a page no longer
  abort the conversion. Numbered paragraphs show their number in PDF, DOCX, Markdown and plain text, as in the editor.

### Initial feature set (2026-12-20)

- UDF parser and typed model (paragraphs, runs, tables, images, page breaks, header/footer, form fields).
- Conversions: UDF → text, Markdown, PDF (ReportLab), DOCX; DOCX → UDF (headings, tables, images, content controls).
- Editor-compatible writer (`udf_yaz`), simple markup (`isaretli_paragraflar`: `**bold**`, `__underline__`,
  `~~italic~~`, `[ORTA]`), typographic apostrophe fixer for existing files (`udf_kesme_duzelt`).
- Structural validator with normal and strict modes; `uyap-udf` CLI and `python -m uyap_udf`.
- Safety: ZIP-bomb size cap, DOCTYPE/ENTITY rejection, `parse_udf` never raises.
- Fixed while preparing the release: DOCX → UDF paragraphs lacked the line-break run (strict validation failed);
  DOCX indents were 635× too large (EMU read as twips); exact line spacing leaked as a huge multiplier; Word headings
  lost emphasis; UDF → DOCX leaked `\n` into every paragraph; Markdown tables had an empty header row and bold
  markers wrapped line breaks; uppercase suffixes (`ANKARA'NIN`) were not given a typographic apostrophe; PDF fell
  back to Helvetica (dropping ğ ş ı İ) on Linux — now uses metric-compatible Liberation/DejaVu fonts.
