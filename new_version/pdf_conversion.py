"""
Lisanslar: Pillow (MIT-CMU), openpyxl (MIT), LibreOffice (MPL-2.0, ayrı süreç
olarak çalıştırılır, kodunuza bağlanmaz).
"""
import csv
import io
import re
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps

IMAGE_FORMATS = ("jpg", "png", "webp")
IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".webp")
A4_PORTRAIT = (1240, 1754)  # 150 dpi


def free_path(path):
    """Aynı ad varsa üzerine yazmaz: ad (2), ad (3)..."""
    path = Path(path)
    new, n = path, 2
    while new.exists():
        new = path.with_name(f"{path.stem} ({n}){path.suffix}")
        n += 1
    return new


def _prepare(output):
    Path(output).parent.mkdir(parents=True, exist_ok=True)
    return str(output)


# ---------------------------------------------------------------- Görseller
def _open_image(path):
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im)
        im.load()
    return im


def _has_alpha(im):
    return "A" in im.getbands() or "transparency" in im.info


def _flatten(im):
    """Saydamlığı beyaz zemine oturtup RGB yapar."""
    if _has_alpha(im):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, "white")
        bg.paste(im, mask=im.getchannel("A"))
        return bg
    return im.convert("RGB")


def convert_image(input_path, output, quality=90):
    """JPG / PNG / WEBP arasında dönüştürür. Hedef biçim çıktı uzantısından gelir."""
    target = Path(output).suffix.lower().lstrip(".").replace("jpeg", "jpg")
    if target not in IMAGE_FORMATS:
        raise ValueError("Hedef biçim jpg, png veya webp olmalı.")
    quality = max(1, min(100, int(quality)))
    im = _open_image(input_path)
    if target == "jpg":
        _flatten(im).save(_prepare(output), "JPEG", quality=quality, optimize=True)
        return str(output)
    if im.mode not in ("RGB", "RGBA", "L", "LA"):
        im = im.convert("RGBA" if _has_alpha(im) else "RGB")
    if target == "png":
        im.save(_prepare(output), "PNG", optimize=True)
    else:
        im.save(_prepare(output), "WEBP", quality=quality)
    return str(output)


def _fit_a4(im, margin=60):
    size = A4_PORTRAIT if im.height >= im.width else A4_PORTRAIT[::-1]
    canvas = Image.new("RGB", size, "white")
    fitted = ImageOps.contain(im, (size[0] - 2 * margin, size[1] - 2 * margin))
    canvas.paste(fitted, ((size[0] - fitted.width) // 2, (size[1] - fitted.height) // 2))
    return canvas


def images_to_pdf(inputs, output, page="a4"):
    """Görselleri (OCR'sız) tek PDF yapar. page: 'a4' veya 'original'."""
    if not inputs:
        raise ValueError("En az bir görsel seçin.")
    pages = []
    for path in inputs:
        im = _flatten(_open_image(path))
        pages.append(_fit_a4(im) if page == "a4" else im)
    pages[0].save(_prepare(output), "PDF", save_all=True, append_images=pages[1:],
                  resolution=150.0)
    return str(output)


# ---------------------------------------------------------------- CSV <-> Excel
_NUMBER = re.compile(r"^-?(0|[1-9]\d*)(\.\d+)?$")


def _read_text(path):
    raw = Path(path).read_bytes()
    for encoding in ("utf-8-sig", "cp1254"):  # cp1254: Türkçe Windows
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


def csv_to_excel(input_path, output, delimiter=None, convert_numbers=True):
    """delimiter=None ise ayraç otomatik bulunur. 007 gibi başı sıfırlı değerler
    metin kalır."""
    text = _read_text(input_path)
    if not delimiter:
        try:
            delimiter = csv.Sniffer().sniff(text[:20000], delimiters=",;\t|").delimiter
        except csv.Error:
            delimiter = ","
    sheet_rows = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    wb = Workbook()
    ws = wb.active
    widths = {}
    for r, row in enumerate(sheet_rows, 1):
        for c, value in enumerate(row, 1):
            value = ILLEGAL_CHARACTERS_RE.sub("", value)
            if convert_numbers and _NUMBER.match(value):
                value = float(value) if "." in value else int(value)
            cell = ws.cell(r, c, value)
            if isinstance(value, str) and value.startswith("="):
                cell.data_type = "s"  # formül olarak çalışmasın, metin kalsın
            if r <= 200:
                widths[c] = max(widths.get(c, 0), len(str(value)))
    for c, width in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = min(width + 2, 50)
    wb.save(_prepare(output))
    return str(output)


def excel_to_csv(input_path, output_dir, sheet=None, delimiter=","):
    """Sadece .xlsx / .xlsm. sheet boşsa tüm sayfalar ayrı CSV olur.
    Türkçe Excel'de çift tıkla açılması için delimiter=';' kullanın."""
    wb = load_workbook(input_path, read_only=True, data_only=True)
    try:
        names = [sheet] if sheet else wb.sheetnames
        for name in names:
            if name not in wb.sheetnames:
                raise ValueError(f"Sayfa bulunamadı: {name}. Mevcut: {', '.join(wb.sheetnames)}")
        stem, outputs = Path(input_path).stem, []
        for name in names:
            suffix = "" if len(names) == 1 else "_" + re.sub(r'[\\/:*?"<>|]', "_", name)
            target = free_path(Path(output_dir) / f"{stem}{suffix}.csv")
            _prepare(target)
            with open(target, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=delimiter)
                for row in wb[name].iter_rows(values_only=True):
                    writer.writerow(_cell_text(v) for v in row)
            outputs.append(str(target))
        return outputs
    finally:
        wb.close()


def _cell_text(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d" if value.time() == datetime.min.time()
                              else "%Y-%m-%d %H:%M:%S")
    return str(value)


# ---------------------------------------------------------------- Word / PPTX -> PDF
def find_libreoffice():
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for candidate in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                      r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                      "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if Path(candidate).exists():
            return candidate
    return None


def _office_to_pdf(input_path, output, allowed):
    source = Path(input_path)
    if source.suffix.lower() not in allowed:
        raise ValueError(f"Desteklenen uzantılar: {', '.join(allowed)}")
    soffice = find_libreoffice()
    if not soffice:
        raise RuntimeError("LibreOffice bulunamadı. libreoffice.org adresinden kurun.")
    with tempfile.TemporaryDirectory() as tmp:
        out_dir = Path(tmp) / "out"
        command = [soffice, f"-env:UserInstallation={(Path(tmp) / 'profile').as_uri()}",
                   "--headless", "--convert-to", "pdf", "--outdir", str(out_dir),
                   str(source)]
        try:
            subprocess.run(command, capture_output=True, timeout=300, check=False)
        except subprocess.TimeoutExpired:
            raise RuntimeError("Dönüştürme 5 dakikada bitmedi.") from None
        produced = out_dir / f"{source.stem}.pdf"
        if not produced.exists():
            raise RuntimeError("Dönüştürme başarısız. Dosya bozuk veya parola korumalı olabilir.")
        shutil.move(str(produced), _prepare(output))
    return str(output)


def word_to_pdf(input_path, output):
    return _office_to_pdf(input_path, output, (".docx", ".doc", ".odt", ".rtf"))


def pptx_to_pdf(input_path, output):
    return _office_to_pdf(input_path, output, (".pptx", ".ppt", ".odp"))
