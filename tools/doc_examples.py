"""Belgelerdeki her komut ve Python örneğini gerçekten çalıştırır (CI'da her push'ta koşar).
Runs every command and Python example found in the Markdown docs, so the docs cannot promise what the code does not do.

    python tools/doc_examples.py            # exit 1 if any example fails

- `uyap-udf …`, `python -m uyap_udf …`, `python examples/…`, `python tools/…` ve ```python blokları geçici klasörde çalışır.
- Kurulum komutları (pip, git, apt) çalıştırılmaz; adı geçen ek paket kümesi pyproject.toml'da var mı diye bakılır.
- Tanınmayan komut hatadır: sessizce atlanan örnek kalmaz.
- Tablodaki işlev adları, UYAP_UDF_* değişkenleri ve depo içi bağlantılar da denetlenir.
"""
from __future__ import annotations

import os
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

KOK = Path(__file__).resolve().parents[1]
BELGELER = ["README.md", "CONTRIBUTING.md", "SECURITY.md", *sorted(f"docs/{p.name}" for p in (KOK / "docs").glob("*.md"))]
BLOK = re.compile(r"^```(\w*)\n(.*?)^```", re.M | re.S)
SATIR_ICI = re.compile(r"(?<!`)`((?:uyap-udf|python|pip|git|sudo) [^`\n]+)`")
TEK_GIRDI = {"pdf", "docx", "from-docx", "from-text", "apostrophes"}
ORNEK = {".udf": "ornek_dilekce.udf", ".docx": "ilk_dilekce.docx", ".txt": "ilk_dilekce.txt"}


def _ornek_koy(alan: Path, ad: str) -> None:
    """Belgede adı geçen ama kullanıcının getireceği girdi dosyasının yerine uydurma örneği koyar."""
    yol = alan / ad
    if not yol.exists() and yol.suffix in ORNEK:
        yol.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy(KOK / "examples" / ORNEK[yol.suffix], yol)


def _kos(komut: list[str], alan: Path) -> str:
    ortam = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONPATH": str(KOK / "src")}
    s = subprocess.run([sys.executable, *komut], cwd=alan, env=ortam, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", timeout=300)
    return "" if s.returncode == 0 else (s.stderr or s.stdout).strip()[-400:] or f"exit {s.returncode}"


def komut_dene(satir: str, alan: Path) -> str | None:
    """'' = geçti, metin = hata, None = yer tutucu (… içerir)."""
    if "…" in satir or "..." in satir:
        return None
    p = shlex.split(satir, comments=True)
    if ">" in p:                                       # kabuğun işi: çıktıyı dosyaya yönlendirme
        p = p[:p.index(">")]
    if p[0] in ("python", "python3", "py"):
        p = p[1:]
        if p[:2] == ["-m", "pip"]:
            p = p[1:]
            p[0] = "pip"
        elif p[:2] == ["-m", "uyap_udf"]:
            p = ["uyap-udf", *p[2:]]
        elif p[:2] == ["-m", "pytest"]:
            return ""                                  # CI'da ayrı adım
        elif p and re.match(r"(examples|tools)/\w+\.py$", p[0]):
            if not (alan / p[0]).is_file():
                return "dosya yok / no such file"
            return "" if Path(p[0]).name == Path(__file__).name else _kos(p, alan)
        else:
            return "tanınmayan komut / unknown command"
    if p[0] == "uyap-udf":
        adlar = [a for a in p[2:] if not a.startswith("-")]
        if p[1] == "apostrophes" and adlar and not (alan / adlar[0]).exists():
            from uyap_udf import udf_yaz
            udf_yaz("ÖRNEK'IN", alan / adlar[0], kesme=False)      # değişecek yer yoksa komut dosya yazmaz
        for ad in adlar[:1] if p[1] in TEK_GIRDI else adlar:
            _ornek_koy(alan, ad.replace("*", "ornek"))
        if p[1] in TEK_GIRDI and len(adlar) == 2:
            (alan / adlar[1]).unlink(missing_ok=True)  # belgedeki satırlar birbirinin seçeneğidir, aynı hedefi kullanabilir
        acik = [y for a in p[1:] for y in (sorted(x.name for x in alan.glob(a)) if "*" in a else [a])]
        hata = _kos(["-m", "uyap_udf", *acik], alan)
        if not hata and p[1] in TEK_GIRDI and not (alan / adlar[1]).is_file():
            hata = "hedef dosya oluşmadı / target was not written"
        if not hata and p[1] == "apostrophes":         # belgedeki söz: değişecek yer yoksa dosya yazılmaz
            ikinci = alan / "degisecek-yer-yok.udf"
            ikinci.unlink(missing_ok=True)
            hata = _kos(["-m", "uyap_udf", "apostrophes", adlar[1], ikinci.name], alan)
            if not hata and ikinci.exists():
                hata = "değişecek yer yokken dosya yazıldı / wrote a file with nothing to change"
        return hata
    if p[0] == "pip":
        tanimli = re.findall(r"^(\w+) = \[\"", (KOK / "pyproject.toml").read_text(encoding="utf-8")
                             .split("[project.optional-dependencies]")[1].split("\n[")[0], re.M)
        istenen = {x.strip() for k in re.findall(r"\[([\w, ]+)\]", satir) for x in k.split(",")}
        return "" if istenen <= set(tanimli) else f"tanımsız ek / undefined extra: {istenen - set(tanimli)}"
    if p[0] == "cd" or p[:2] in (["git", "clone"], ["sudo", "apt"]):
        return ""
    return "tanınmayan komut / unknown command"


def ornekler(metin: str):
    """(satır no, tür, içerik)"""
    for m in BLOK.finditer(metin):
        no = metin.count("\n", 0, m.start()) + 2
        if m[1] == "python":
            yield no, "python", m[2]
        elif m[1] in ("bash", "sh", "powershell", "console"):
            for i, s in enumerate(m[2].splitlines()):
                for parca in s.split("&&"):
                    if parca.strip() and not parca.strip().startswith("#"):
                        yield no + i, "komut", parca.strip()
    bloksuz = BLOK.sub(lambda m: "\n" * m[0].count("\n"), metin)
    for m in SATIR_ICI.finditer(bloksuz):
        yield bloksuz.count("\n", 0, m.start()) + 1, "komut", m[1]


def adlari_denetle(belge: str, metin: str) -> list[str]:
    import uyap_udf
    kaynak = "".join(p.read_text(encoding="utf-8") for p in (KOK / "src").rglob("*.py"))
    hata = [f"{belge}: {d} kodda yok / not in the code" for d in set(re.findall(r"UYAP_UDF_\w+", metin)) if d not in kaynak]
    for satir in re.findall(r"^\|.*`uyap-udf .*$", metin, re.M):
        hata += [f"{belge}: işlev yok / no such function: {a}" for a in re.findall(r"`([a-z_]+)`", satir)
                 if not hasattr(uyap_udf, a)]
    for b in re.findall(r"\]\((?!https?:|#|mailto:)([^)#\s]+)", metin):
        if not ((KOK / belge).parent / b).exists():
            hata.append(f"{belge}: bağlantı kırık / broken link: {b}")
    return hata


def main() -> int:
    sys.path.insert(0, str(KOK / "src"))
    hatalar, say, yer_tutucu = [], 0, 0
    for belge in BELGELER:
        metin = (KOK / belge).read_text(encoding="utf-8")
        hatalar += adlari_denetle(belge, metin)
        with tempfile.TemporaryDirectory() as g:       # belge başına bir klasör: sonraki adım öncekinin dosyasını kullanır
            alan = Path(g)
            for d in ("examples", "tools"):
                shutil.copytree(KOK / d, alan / d, ignore=shutil.ignore_patterns("__pycache__"))
            for no, tur, icerik in ornekler(metin):
                if tur == "python":
                    for ad in re.findall(r"\bparse(?:_udf)?\(\"([^\"]+)\"", icerik):
                        _ornek_koy(alan, ad)
                    sonuc = _kos(["-c", icerik], alan)
                else:
                    sonuc = komut_dene(icerik, alan)
                if sonuc is None:
                    yer_tutucu += 1
                    continue
                say += 1
                if sonuc:
                    hatalar.append(f"{belge}:{no}: {icerik.splitlines()[0]}\n    {sonuc}")
    print("\n".join(hatalar))
    print(f"doc_examples: {say} örnek / examples, {yer_tutucu} yer tutucu / placeholders, {len(hatalar)} hata / failures")
    return 1 if hatalar or not say else 0


if __name__ == "__main__":
    for akis in (sys.stdout, sys.stderr):
        akis.reconfigure(encoding="utf-8")
    sys.exit(main())
