"""Editörün basabildiği karakterler.

UYAP Doküman Editörü'nün PDF motoru yazı tipinden bağımsız olarak Windows-1254 dışındaki HER karakteri "?" basar (22.12.2026,
775 karakter × 5 yazı tipi ölçüldü): "1.000 ₺" → "1.000 ?", "≥" → "?". `basilir` bunları okunur karşılığına çevirir; karşılığı
bilinmeyen karakter olduğu gibi kalır ve günlüğe düşer.
"""
from __future__ import annotations

import re
import unicodedata

from ._log import logger

_ESLER = {
    "₺": "TL", "₽": "RUB", "₹": "INR", "₿": "BTC", "₤": "£", "−": "-", "‐": "-", "‑": "-", "‒": "–", "―": "—", "⁃": "-", "∕": "/", "⁄": "/", "∶": ":",
    "′": "'", "″": '"', "‵": "'", "‛": "‘", "‟": "“", "‣": "•", "∙": "·", "⋅": "·", "∗": "*", "∼": "~", "≅": "~",
    "→": "->", "←": "<-", "↔": "<->", "⇒": "=>", "⇐": "<=", "⇔": "<=>", "↑": "(yukarı)", "↓": "(aşağı)", "➔": "->", "➜": "->", "➤": "•",
    "≥": ">=", "≤": "<=", "≠": "!=", "≈": "~", "≡": "=", "∞": "sonsuz", "√": "karekök", "∑": "toplam", "∏": "çarpım", "∆": "Delta",
    "∂": "d", "∫": "integral", "∈": "elemanı", "∅": "boş küme", "∩": "kesişim", "∪": "birleşim", "∴": "o halde",
    "☐": "[ ]", "□": "[ ]", "▢": "[ ]", "⬜": "[ ]", "☑": "[x]", "☒": "[x]", "✓": "[x]", "✔": "[x]", "✅": "[x]", "✗": "[-]", "✘": "[-]", "✕": "[-]",
    "✖": "[-]", "❌": "[-]", "℃": "°C", "℉": "°F", "Ω": "ohm", "ℓ": "l", "ẞ": "SS", "ĸ": "k", "Đ": "D", "đ": "d", "Ł": "L", "ł": "l", "Ħ": "H", "ħ": "h",
    "Ŧ": "T", "ŧ": "t", "Ŋ": "N", "ŋ": "n",
    # Eski Türkçe yazı tiplerinden bozuk aktarılmış metin (ġEHRĠ = ŞEHRİ); Türkçede bu harflerin başka kullanımı yok.
    "Ġ": "İ", "ġ": "Ş", "Ģ": "ş",
}
_YUNAN = dict(zip("αβγδεζηθικλμνξοπρςστυφχψω", (
    "alfa beta gama delta epsilon zeta eta teta iyota kappa lamda µ nü ksi omikron pi ro sigma sigma tau ipsilon fi ki psi omega").split(), strict=True))
_UST = {c: str(i) for i, c in enumerate("⁰¹²³⁴⁵⁶⁷⁸⁹")} | {"⁺": "+", "⁻": "-", "ⁿ": "n"}
_USTLER = re.compile(f"[{''.join(_UST)}]+")
_GORUNMEZ = re.compile("[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\ufe00-\ufe0f]")


def tam_punto(boyut: float) -> int:
    """Editör yalnız tamsayı puntoyu okur: size="14.0" ya da "10.5" yazılan metin sessizce 12 punto çizilir (22.12.2026)."""
    return max(1, int(boyut + 0.5))


_SERBEST = "\ufffc"                 # resim yer tutucusu


def _cp1254(s: str) -> bool:
    try:
        s.encode("cp1254")
        return True
    except UnicodeEncodeError:
        return False


def basilmayan(metin: str) -> list[str]:
    """Editörün "?" basacağı farklı karakterler."""
    return [] if _cp1254(metin) else sorted({c for c in metin if c != _SERBEST and not _cp1254(c)})


def _ustu(m: re.Match) -> str:
    # "10⁴" düz 4'e çevrilse 104 okunurdu; ¹²³ basılabildiği için yalnız onlardan oluşan üs aynen kalır.
    return m[0] if _cp1254(m[0]) else "^" + "".join(_UST[c] for c in m[0])


def _karsilik(c: str) -> str:
    if unicodedata.combining(c):                         # harfle birleşmemiş aksan (i + U+0307)
        return ""
    if c in _ESLER:
        return _ESLER[c]
    kucuk = unicodedata.normalize("NFD", c)[0].lower()
    if kucuk in _YUNAN:
        ad = _YUNAN[kucuk]
        return ad[0].upper() + ad[1:] if c.isupper() and ad != "µ" else ad
    duz = unicodedata.normalize("NFKC", c)
    duz = "".join(_ESLER.get(x, x) for x in duz)
    if _cp1254(duz):                                     # ﬁ → fi, Ⅳ → IV, № → No, 𝐀 → A, ince boşluk → boşluk
        return duz
    harf = "".join(x for x in unicodedata.normalize("NFD", duz) if not unicodedata.combining(x))
    if harf and _cp1254(harf):                           # č → c, ō → o
        return harf
    kod = ord(c)
    if kod >= 0x10000 or 0x2190 <= kod <= 0x2BFF or 0xE000 <= kod <= 0xF8FF:    # emoji, şekil, simge yazı tipi kodu
        logger.warning(f"Editörün basamadığı simge • yapıldı: U+{kod:X}")
        return "•"
    logger.warning(f"Editör bu karakteri '?' basar: U+{kod:X}")
    return c


def basilir(metin: str) -> str:
    """Metnin editörde kayıpsız basılan karşılığı; yalnız Windows-1254 karakterleri içeriyorsa aynen döner."""
    if _cp1254(metin):
        return metin
    metin = _USTLER.sub(_ustu, _GORUNMEZ.sub("", unicodedata.normalize("NFC", metin)))
    return "".join(c if c == _SERBEST or _cp1254(c) else _karsilik(c) for c in metin)
