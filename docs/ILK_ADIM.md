# İlk UDF'niz: beş dakikada

[English](QUICKSTART.md)

Gereken tek şey Python 3.10 ya da üstü. Java ve UYAP editörü gerekmez; editör yalnız son kontrol için iyidir.

**1. İndirin ve kurun.** [Depo sayfasında](https://github.com/feelere/uyap-udf) **Code → Download ZIP** deyip arşivi açın ya da:

```bash
git clone https://github.com/feelere/uyap-udf
```

Klasörün içinde bir terminal açın:

```bash
python -m pip install ".[all]"
```

**2. Düz metinden UDF üretin.** Örnek metin uydurmadır; dosyayı açıp kendi metninizle değiştirebilirsiniz.

```bash
python -m uyap_udf from-text --markup examples/ilk_dilekce.txt ilk.udf
```

| İşaret | Sonuç |
|---|---|
| `[ORTA]`, `[SAĞ]`, `[YASLA]` (satır başında) | ortalı, sağa yaslı, iki yana yaslı |
| `**metin**` | kalın |
| `__metin__` | altı çizili |

**3. Word dosyasını UDF'e çevirin.**

```bash
python -m uyap_udf from-docx examples/ilk_dilekce.docx word.udf
```

**4. Denetleyin ve PDF alın.**

```bash
python -m uyap_udf check --strict ilk.udf word.udf
python -m uyap_udf pdf ilk.udf ilk.pdf
```

**5. Bakın.** Kullanmadan önce dosyayı UYAP Doküman Editörü'nde açıp gözden geçirin. Araç imza atmaz ve UYAP'a göndermez.

## Takılırsanız

- **`python` bulunamadı:** Windows'ta `py`, Linux ve macOS'ta `python3` yazın.
- **Hedef dosya var:** `from-text` var olan dosyanın üstüne yazmaz; başka ad verin ya da `--force` ekleyin.
- **Linux'ta PDF'te Türkçe harf eksik:** `sudo apt install fonts-liberation`.
- **Başka bir hata:** [konu açın](https://github.com/feelere/uyap-udf/issues/new/choose). Gerçek dava evrakı eklemeyin, sorunu uydurma metinle gösterin.
