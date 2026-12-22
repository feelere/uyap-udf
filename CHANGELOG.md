# Changelog

## Unreleased

- PDF: when no system font has Turkish glyphs, ReportLab's bundled Vera is embedded before falling back to Helvetica.
- Fixed: DOCX → UDF wrote `mediaSizeName="A4"`; the UYAP editor expects a number (`1` = A4) and refused to open the
  file (NullPointerException). The validator now rejects a non-numeric `mediaSizeName`.

## 0.1.0 — 2026-12-20

First public release.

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
