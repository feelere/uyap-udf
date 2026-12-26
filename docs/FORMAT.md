# UYAP UDF format notes

These notes describe the UDF format as observed in files produced and opened by UYAP Doküman Editörü
(the editor of Turkey's National Judiciary Informatics System). There is no public specification; everything here was
inferred by observation and is exercised by this repository's test-suite. Corrections are welcome.

## Container

A `.udf` file is a ZIP archive (deflate).

| Entry | Meaning |
|---|---|
| `content.xml` | the document (always present) |
| `sign.sgn` | e-signature (present when the document was signed; any content change invalidates it) |
| `documentproperties.xml` | occasionally present in editor output |

## `content.xml` skeleton

```xml
<?xml version="1.0" encoding="UTF-8" ?>
<template format_id="1.8">
  <content><![CDATA[ÖRNEK MAHKEMESİ'NE
DAVACI		: Deneme Örnekoğlu
]]></content>
  <properties>
    <pageFormat mediaSizeName="1" leftMargin="42.5" rightMargin="28.3" topMargin="14.2" bottomMargin="14.2"
                paperOrientation="1" headerFOffset="20.0" footerFOffset="20.0" />
  </properties>
  <elements resolver="hvl-default">
    <paragraph Alignment="1" resolver="hvl-default">
      <content startOffset="0" length="18" bold="true" family="Times New Roman" size="12" />
      <content startOffset="18" length="1" />                      <!-- the paragraph's line break -->
    </paragraph>
    <paragraph resolver="hvl-default">
      <content startOffset="19" length="6" bold="true" underline="true" />
      <content startOffset="25" length="21" />                     <!-- "\t\t: Deneme Örnekoğlu" -->
      <content startOffset="46" length="1" />
    </paragraph>
  </elements>
  <styles>
    <style name="default" family="Dialog" size="12" />
    <style name="hvl-default" family="Times New Roman" size="12" />
  </styles>
</template>
```

### The text buffer

The **entire** document text lives in one CDATA block. Every visible element points into it with
`startOffset` / `length`. Offsets are counted in **UTF-16 code units** (the editor is Java), so a character outside the
Basic Multilingual Plane (emoji, some symbols) shifts every following offset. The writer rejects such characters.
`]]>` cannot appear in the text (it would end the CDATA section).

### Paragraphs and runs

- `<paragraph>` attributes: `Alignment` (0 left, 1 centre, 2 right, 3 justified), `LeftIndent`, `RightIndent`,
  `FirstLineIndent`, `LineSpacing` (extra ratio: 0 = single, 0.5 = one and a half lines), `SpaceAbove`/`SpaceBelow`, `TabSet` (`pos:align:leader,...`).
- Each `<content>` run may carry `family`, `size`, `bold`, `italic`, `underline`, `strikethrough`, `superscript`, `subscript`,
  `foreground` / `background` (signed 32-bit ARGB integers, e.g. `-65536` = red) and `resolver` (style name).
- Tabs are ordinary `\t` characters inside the text; there is no separate tab node.
- `<image startOffset length="1" width height imageData="base64…">` occupies one placeholder character (U+FFFC).
- `<field>` nodes and the document's `<data>` section carry form-field values (court name, lawyer name…). The
  editor shows the value, not the field name; this library does the same when rendering.

### Tables, page breaks, header/footer

- `<table columnCount columnSpans="w1,w2,…" border="borderCell|borderNone">` → `<row>` → `<cell>` → `<paragraph>`.
  `columnSpans` values are ratios (`30,70` = `90,210`), not points; the editor spreads them over the text area.
- `<page-break>` only breaks the page in the editor when it contains a `<content>` of length > 0
  (an empty `<page-break/>` is ignored); the model exposes this as `PageBreak.etkin`.
- `<header>` / `<footer>` hold paragraphs and tables like the body. `startPage="2"` leaves the first page without it.
- `pageNumber-spec="BSP32_<bits>"` draws the page number: 32 centre, 64 right, otherwise left; 2048 adds the total (`2/5`); 0 draws
  nothing. The editor draws it only when the header/footer has a paragraph.
- Table `border`: `borderCell` (all lines), `borderRow` (frame and row lines), `borderTable` (frame only); any other value draws nothing.
  A cell's own `border` overrides it. The editor does not draw cell background colours.
- Tab stops are measured from the paragraph's left indent. Without `TabSet` they repeat every 72 pt; after the last stop a tab
  advances 5 pt.
- The editor prints RGB, 256-colour palette and 1-bit pictures correctly. It prints greyscale (`L`, `LA`, 16-bit) and CMYK pictures too
  light, and reduces palettes of 16 or fewer colours to pure black and white.
- There are no footnotes: the editor drops a `<footnote>` node and its text. Its PDF export raises `superscript` text only
  at sizes other than 11 and 12 (write 13 inside 12 pt text) and also raises `subscript` text.

## Strict mode (`udf_dogrula(..., siki=True)`)

Strict mode encodes the structure the editor is known to open, which is exactly what `udf_yaz` produces:

1. ZIP contains only `content.xml` (and optionally `sign.sgn`); `format_id="1.8"`; text in CDATA.
2. Runs of every paragraph cover the text contiguously, without gaps or overlaps, from offset 0 to the end
   (the editor may leave the very last `\n` uncovered; that single character is tolerated).
3. Every paragraph ends with a line break: a separate one-character run (writer default) or inside the last run
   (`": value⏎"`, as the editor itself writes label lines). No line break inside a paragraph.
4. `<styles>` (not `<style>`) wraps the style list and defines `hvl-default`.

Normal mode checks what real UYAP files satisfy (container, XML, offsets in range, known styles) and reports the rest
as warnings. Neither mode guarantees that the editor will open a file.

## Safety limits for untrusted input

- `content.xml` is read with a size cap (`UYAP_UDF_MAX_XML_BYTES`, default 256 MiB) to stop ZIP bombs.
- XML with `<!DOCTYPE` or `<!ENTITY` is rejected (UDF never uses them): no XXE, no entity expansion.
- The same cap (over all XML parts) and the same DOCTYPE rule apply to DOCX files given to `from_docx`.
- Table column counts and spans are capped at 256, and `nan`/`inf` measurements fall back to the default.
- `to_pdf` raises `ValueError` when the measurements in the file cannot fit a page.
- `parse_udf` never raises; it returns `(None, "error message")`.
