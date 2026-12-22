# Your first UDF in five minutes

[Türkçe](ILK_ADIM.md)

All you need is Python 3.10 or later. Java and the UYAP editor are not required; the editor is only useful for a final look.

**1. Download and install.** On the [repository page](https://github.com/feelere/uyap-udf) choose **Code → Download ZIP** and unpack it, or:

```bash
git clone https://github.com/feelere/uyap-udf
```

Open a terminal inside the folder:

```bash
python -m pip install ".[all]"
```

**2. Create a UDF from plain text.** The sample text is fictitious; open the file and replace it with your own.

```bash
python -m uyap_udf from-text --markup examples/ilk_dilekce.txt first.udf
```

| Markup | Result |
|---|---|
| `[ORTA]`, `[SAĞ]`, `[YASLA]` (at line start) | centred, right-aligned, justified |
| `**text**` | bold |
| `__text__` | underlined |

**3. Convert a Word file to UDF.**

```bash
python -m uyap_udf from-docx examples/ilk_dilekce.docx word.udf
```

**4. Validate and get a PDF.**

```bash
python -m uyap_udf check --strict first.udf word.udf
python -m uyap_udf pdf first.udf first.pdf
```

**5. Look at it.** Open the file in UYAP Doküman Editörü and review it before you use it. The tool neither signs documents nor files them with UYAP.

## If you get stuck

- **`python` not found:** use `py` on Windows, `python3` on Linux and macOS.
- **Target file exists:** `from-text` never overwrites a file; pick another name or add `--force`.
- **Turkish letters missing in the PDF on Linux:** `sudo apt install fonts-liberation`.
- **Anything else:** [open an issue](https://github.com/feelere/uyap-udf/issues/new/choose). Never attach real court documents; show the problem with made-up text.
