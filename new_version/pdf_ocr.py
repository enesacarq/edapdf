"""OCR modülü (arayüzden bağımsız).
 Tesseract OCR programı ve Türkçe dil paketi kurulu olmalıdır
(Windows: github.com/UB-Mannheim/tesseract/wiki  -> kurulumda "Turkish" seçin).

Lisanslar: Tesseract (Apache-2.0, ayrı süreç olarak çalışır), pypdfium2
(Apache-2.0 / BSD-3), Pillow (MIT-CMU), pypdf (BSD-3), python-docx (MIT).
"""
import os
import re
import shutil
import subprocess
import tempfile
import urllib.request
from functools import lru_cache
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageFilter, ImageOps
from pypdf import PdfReader, PdfWriter

from pdf_conversion import free_path
from pdf_tools import parse_pages

QUALITY = {"Hızlı": 150, "Dengeli": 200, "Hassas": 300}  # render DPI
# Tesseract dil kodu -> Türkçe ad (listede olmayan kodlar kodun kendisiyle gösterilir)
LANG_NAMES = {
    "tur": "Türkçe", "eng": "İngilizce", "deu": "Almanca", "fra": "Fransızca",
    "spa": "İspanyolca", "ita": "İtalyanca", "por": "Portekizce", "nld": "Felemenkçe",
    "rus": "Rusça", "ukr": "Ukraynaca", "bel": "Belarusça", "pol": "Lehçe",
    "ces": "Çekçe", "slk": "Slovakça", "hun": "Macarca", "ron": "Rumence",
    "bul": "Bulgarca", "srp": "Sırpça", "hrv": "Hırvatça", "ell": "Yunanca",
    "ara": "Arapça", "fas": "Farsça", "heb": "İbranice", "hin": "Hintçe",
    "jpn": "Japonca", "kor": "Korece", "chi_sim": "Çince (Basit)",
    "chi_tra": "Çince (Geleneksel)", "vie": "Vietnamca", "tha": "Tayca",
    "ind": "Endonezce", "swe": "İsveççe", "dan": "Danca", "nor": "Norveççe",
    "fin": "Fince", "aze": "Azerice", "kaz": "Kazakça", "uzb": "Özbekçe",
    "kat": "Gürcüce", "hye": "Ermenice", "cat": "Katalanca", "lat": "Latince",
}
TESSDATA_URL = "https://github.com/tesseract-ocr/tessdata_fast/raw/main/{}.traineddata"
IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".webp")
MIN_TEXT_CHARS = 20  # bu kadar karakter varsa sayfada "metin var" sayılır
_NOWINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


# ---------------------------------------------------------------- Motor
def find_tesseract():
    found = shutil.which("tesseract")
    if found:
        return found
    for candidate in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                      r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
                      "/opt/homebrew/bin/tesseract", "/usr/local/bin/tesseract"):
        if Path(candidate).exists():
            return candidate
    return None


@lru_cache(maxsize=1)
def _langs_output():
    exe = find_tesseract()
    if not exe:
        return ""
    return subprocess.run([exe, "--list-langs"], stdout=subprocess.PIPE,
                          stderr=subprocess.STDOUT, text=True,
                          creationflags=_NOWINDOW).stdout


def available_languages():
    """Kurulu dil kodları (osd ve script/* paketleri hariç)."""
    return [x.strip() for x in _langs_output().splitlines()[1:]
            if x.strip() and x.strip() != "osd" and "/" not in x]


def lang_label(code):
    return LANG_NAMES.get(code, code)


@lru_cache(maxsize=1)
def tessdata_dir():
    exe = find_tesseract()
    if not exe:
        return None
    match = re.search(r'in "(.+?)"', _langs_output().splitlines()[0]) if _langs_output() else None
    if match:
        return Path(match.group(1))
    prefix = os.environ.get("TESSDATA_PREFIX")
    return Path(prefix) if prefix else Path(exe).parent / "tessdata"


def install_language(code):
    """Dil paketini (tessdata_fast) indirip Tesseract'ın tessdata klasörüne koyar."""
    if not re.fullmatch(r"[a-z]{3}(_[a-z]{3})?", code):
        raise ValueError(f"Geçersiz dil kodu: {code}")
    folder = tessdata_dir()
    if folder is None:
        raise RuntimeError("Tesseract bulunamadı.")
    try:
        with urllib.request.urlopen(TESSDATA_URL.format(code), timeout=120) as response:
            data = response.read()
    except OSError as e:
        raise RuntimeError(f"{lang_label(code)} indirilemedi: {e}") from None
    if len(data) < 50_000:
        raise RuntimeError(f"{lang_label(code)} dosyası geçersiz geldi.")
    try:
        (folder / f"{code}.traineddata").write_bytes(data)
    except PermissionError:
        raise RuntimeError(f"{folder} klasörüne yazma izni yok. Uygulamayı yönetici olarak "
                           "çalıştırın veya dosyayı elle bu klasöre kopyalayın.") from None
    _langs_output.cache_clear()


def _engine(lang):
    exe = find_tesseract()
    if not exe:
        raise RuntimeError("Tesseract bulunamadı. Kurulum: github.com/UB-Mannheim/tesseract/wiki")
    missing = [x for x in lang.split("+") if x not in available_languages()]
    if missing:
        raise RuntimeError(f"Tesseract dil paketi eksik: {', '.join(missing)}. "
                           "Kurulumu yenileyip dili seçin veya tessdata klasörüne ekleyin.")
    return exe


def _tesseract(image, lang, psm, formats, dpi, workdir, name):
    """Görseli Tesseract'a verir. formats: ('pdf', 'txt') gibi. Çıktı yolunun
    uzantısız halini döndürür."""
    exe = _engine(lang)
    img_path, base = Path(workdir) / f"{name}.png", Path(workdir) / name
    image.save(img_path, dpi=(dpi, dpi))  # dpi, PDF sayfa boyutunu doğru tutar
    proc = subprocess.run([exe, str(img_path), str(base), "-l", lang, "--psm", str(psm),
                           *formats], capture_output=True, text=True, timeout=300,
                          creationflags=_NOWINDOW)
    if proc.returncode:
        raise RuntimeError(f"Tesseract hatası: {proc.stderr.strip()[:300]}")
    return base


# ---------------------------------------------------------------- Kaynak (PDF / görsel)
class _Source:
    def __init__(self, path):
        self.is_pdf = Path(path).suffix.lower() == ".pdf"
        self.path = str(path)
        if self.is_pdf:
            self.pdf = pdfium.PdfDocument(self.path)
            self.count = len(self.pdf)
        elif Path(path).suffix.lower() in IMAGE_EXTS:
            self.count = 1
        else:
            raise ValueError("PDF, JPG, PNG veya WEBP seçin.")

    def render(self, index, dpi):
        """(PIL görseli, etkin dpi). Görsellerde sayfa A4 uzunluğuna oturtulur."""
        if self.is_pdf:
            return self.pdf[index].render(scale=dpi / 72).to_pil().convert("RGB"), dpi
        with Image.open(self.path) as im:
            im = ImageOps.exif_transpose(im).convert("RGBA")
        flat = Image.new("RGB", im.size, "white")
        flat.paste(im, mask=im.getchannel("A"))
        return flat, max(flat.size) / 11.69

    def page_text(self, index):
        textpage = self.pdf[index].get_textpage()
        try:
            return textpage.get_text_range().strip()
        finally:
            textpage.close()

    def close(self):
        if self.is_pdf:
            self.pdf.close()


def page_count(path):
    src = _Source(path)
    try:
        return src.count
    finally:
        src.close()


# ---------------------------------------------------------------- Ön işleme
def _skew_angle(im):
    """Eğrilik açısını (derece) yatay izdüşüm yöntemiyle bulur. Sadece Pillow."""
    small = ImageOps.contain(im, (700, 700))
    ink = small.point(lambda p: 255 if p < 160 else 0)
    if ink.getbbox() is None:
        return 0.0

    def score(angle):
        rows = list(ink.rotate(angle, fillcolor=0).resize((1, ink.height), Image.BOX).getdata())
        mean = sum(rows) / len(rows)
        return sum((v - mean) ** 2 for v in rows)

    coarse = max(range(-8, 9, 2), key=score)
    return max((coarse + d / 4 for d in range(-8, 9)), key=score)


def preprocess_image(im, deskew=False, contrast=False, denoise=False):
    if not (deskew or contrast or denoise):
        return im
    im = im.convert("L")
    if denoise:
        im = im.filter(ImageFilter.MedianFilter(3))
    if contrast:
        im = ImageOps.autocontrast(im, cutoff=1)
    if deskew:
        angle = _skew_angle(im)
        if abs(angle) >= 0.2:
            im = im.rotate(angle, resample=Image.Resampling.BICUBIC, fillcolor=255)
    return im


def render_preview(path, page=1, max_side=900, preprocess=None):
    """Önizleme için sayfa görseli (1 tabanlı sayfa no)."""
    src = _Source(path)
    try:
        im, _ = src.render(page - 1, 100)
    finally:
        src.close()
    return ImageOps.contain(preprocess_image(im, **(preprocess or {})), (max_side, max_side))


# ---------------------------------------------------------------- OCR
class OcrDocument:
    """OCR sonucu. pages: {number, text, pdf, skipped} kayıtları."""

    def __init__(self, path, is_pdf):
        self.path, self.is_pdf, self.pages, self.cancelled = str(path), is_pdf, [], False
        self.tmp = tempfile.TemporaryDirectory()

    def texts(self):
        return [(f"Sayfa {p['number']}", p["text"]) for p in self.pages]

    def cleanup(self):
        self.tmp.cleanup()


def ocr_document(path, lang="tur+eng", pages="", dpi=200, preprocess=None,
                 skip_text_pages=False, progress=None, cancel=None):
    """Seçili sayfalara OCR uygular (metin + aranabilir PDF sayfası).
    progress(yapılan, toplam, mesaj); cancel: threading.Event."""
    _engine(lang)
    src = _Source(path)
    doc = OcrDocument(path, src.is_pdf)
    try:
        todo = parse_pages(pages, src.count)
        for n, i in enumerate(todo):
            if cancel and cancel.is_set():
                doc.cancelled = True
                break
            if progress:
                progress(n, len(todo), f"Sayfa {i + 1} okunuyor…")
            existing = src.page_text(i) if src.is_pdf and skip_text_pages else ""
            if len(existing) >= MIN_TEXT_CHARS:  # zaten metni var: atla
                doc.pages.append({"number": i + 1, "text": existing, "pdf": None, "skipped": True})
                continue
            image, eff_dpi = src.render(i, dpi)
            image = preprocess_image(image, **(preprocess or {}))
            base = _tesseract(image, lang, 3, ("pdf", "txt"), eff_dpi, doc.tmp.name, f"p{i + 1}")
            doc.pages.append({"number": i + 1, "pdf": Path(f"{base}.pdf"), "skipped": False,
                              "text": Path(f"{base}.txt").read_text(encoding="utf-8").strip()})
        if progress:
            progress(len(todo), len(todo), "Bitti")
        return doc
    except Exception:
        doc.cleanup()
        raise
    finally:
        src.close()


def ocr_region(path, page, box, lang="tur+eng", dpi=300, preprocess=None):
    """Sayfanın bir bölgesini okur. box=(x0, y0, x1, y1), sayfa oranları (0-1)."""
    src = _Source(path)
    try:
        image, eff_dpi = src.render(page - 1, dpi)
    finally:
        src.close()
    w, h = image.size
    x0, y0, x1, y1 = box
    crop = image.crop((int(x0 * w), int(y0 * h), max(int(x1 * w), int(x0 * w) + 1),
                       max(int(y1 * h), int(y0 * h) + 1)))
    prep = {k: v for k, v in (preprocess or {}).items() if k != "deskew"}
    with tempfile.TemporaryDirectory() as tmp:
        base = _tesseract(preprocess_image(crop, **prep), lang, 6, ("txt",), eff_dpi, tmp, "r")
        return Path(f"{base}.txt").read_text(encoding="utf-8").strip()


# ---------------------------------------------------------------- Çıktılar
def save_searchable_pdf(doc, output, only_ocr_pages=False):
    """OCR'lanan sayfalara görünmez metin katmanı ekler. Diğer sayfalar aynen kalır."""
    done = {p["number"]: p["pdf"] for p in doc.pages if p["pdf"]}
    if not done:
        raise ValueError("Aranabilir PDF için en az bir sayfaya OCR uygulanmalı.")
    writer = PdfWriter()
    if doc.is_pdf and not only_ocr_pages:
        for number, page in enumerate(PdfReader(doc.path).pages, 1):
            writer.add_page(PdfReader(done[number]).pages[0] if number in done else page)
    else:
        for number in sorted(done):
            writer.add_page(PdfReader(done[number]).pages[0])
    Path(output).parent.mkdir(parents=True, exist_ok=True)
    with open(output, "wb") as f:
        writer.write(f)
    return str(output)


def export_text(items, output):
    """items: [(başlık, metin)]. Biçim uzantıdan gelir: .txt, .md veya .docx."""
    ext, many = Path(output).suffix.lower(), len(items) > 1
    Path(output).parent.mkdir(parents=True, exist_ok=True)
    if ext == ".docx":
        from docx import Document  # python-docx (MIT)
        document = Document()
        for n, (title, text) in enumerate(items):
            if many:
                document.add_heading(title, level=2)
            for block in text.split("\n\n"):
                document.add_paragraph(block)
            if many and n < len(items) - 1:
                document.add_page_break()
        document.save(output)
    elif ext in (".txt", ".md"):
        head = (lambda t: f"## {t}\n\n") if ext == ".md" else (lambda t: f"--- {t} ---\n\n")
        body = "\n\n".join((head(t) if many else "") + x for t, x in items)
        Path(output).write_text(body + "\n", encoding="utf-8")
    else:
        raise ValueError("Biçim .txt, .md veya .docx olmalı.")
    return str(output)
