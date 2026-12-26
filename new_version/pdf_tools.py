"""PDF, görsel filigran ve QR araçları (arayüzden bağımsız).

Kurulum:  pip install "pypdf>=5" "Pillow>=10.1" qrcode
Lisanslar: pypdf (BSD-3), Pillow (MIT-CMU), qrcode (BSD)

Sayfa numaraları 1'den başlar. Örnek: "1-3,5,8-" veya ters sıra "5-1".
"""
import io
import zlib
from pathlib import Path

import qrcode
from PIL import Image, ImageDraw, ImageFont, ImageOps
from pypdf import PdfReader, PdfWriter, Transformation

POSITIONS = ("center", "top-left", "top-right", "bottom-left", "bottom-right", "tile")


# ---------------------------------------------------------------- Yardımcılar
def _read(path, password=""):
    reader = PdfReader(path)
    if reader.is_encrypted and not reader.decrypt(password):
        raise ValueError(f"PDF şifreli, parola gerekli: {path}")
    return reader


def _save(writer, output):
    Path(output).parent.mkdir(parents=True, exist_ok=True)
    with open(output, "wb") as f:
        writer.write(f)
    return str(output)


def parse_pages(spec, total):
    """'1-3,5,8-' -> [0, 1, 2, 4, 7, ...]. Boş ifade tüm sayfalardır."""
    if not spec or not spec.strip():
        return list(range(total))
    result = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        start, dash, end = part.partition("-")
        first = int(start) if start.strip() else 1
        last = (int(end) if end.strip() else total) if dash else first
        if not (1 <= first <= total and 1 <= last <= total):
            raise ValueError(f"Geçersiz sayfa: '{part}' (toplam {total} sayfa)")
        step = 1 if last >= first else -1
        result.extend(range(first - 1, last - 1 + step, step))
    return result


def _write_pages(reader, indices, output):
    writer = PdfWriter()
    for i in indices:
        writer.add_page(reader.pages[i])
    return _save(writer, output)


# ---------------------------------------------------------------- PDF araçları
def merge_pdfs(inputs, output):
    if len(inputs) < 2:
        raise ValueError("Birleştirmek için en az 2 PDF seçin.")
    writer = PdfWriter()
    for path in inputs:
        writer.append(_read(path))
    return _save(writer, output)


def split_pdf(input_path, output_dir, groups=""):
    """groups='1-3;4-6' her grubu ayrı dosya yapar. Boşsa her sayfa ayrı olur."""
    reader = _read(input_path)
    total = len(reader.pages)
    if groups.strip():
        parts = [parse_pages(g, total) for g in groups.split(";") if g.strip()]
    else:
        parts = [[i] for i in range(total)]
    stem = Path(input_path).stem
    return [
        _write_pages(reader, part, Path(output_dir) / f"{stem}_{n:03}.pdf")
        for n, part in enumerate(parts, 1)
    ]


def rotate_pdf(input_path, output, angle=90, pages=""):
    """Saat yönünde döndürür. angle 90'ın katı olmalıdır."""
    writer = PdfWriter(clone_from=_read(input_path))
    for i in set(parse_pages(pages, len(writer.pages))):
        writer.pages[i].rotate(int(angle))
    return _save(writer, output)


def delete_pages(input_path, output, pages):
    if not pages.strip():
        raise ValueError("Silinecek sayfaları yazın.")
    reader = _read(input_path)
    total = len(reader.pages)
    removed = set(parse_pages(pages, total))
    keep = [i for i in range(total) if i not in removed]
    if not keep:
        raise ValueError("Tüm sayfalar silinemez.")
    return _write_pages(reader, keep, output)


def organize_pdf(input_path, output, order):
    """Sayfaları verilen sıraya dizer. Örnek: '3,1,2' veya '10-1'."""
    if not order.strip():
        raise ValueError("Yeni sayfa sırasını yazın.")
    reader = _read(input_path)
    return _write_pages(reader, parse_pages(order, len(reader.pages)), output)


def crop_pdf(input_path, output, left=0, top=0, right=0, bottom=0, pages=""):
    """Kenar boşlukları mm cinsindendir ve sayfanın görünen haline göredir."""
    writer = PdfWriter(clone_from=_read(input_path))
    visual = [float(v) * 72 / 25.4 for v in (top, right, bottom, left)]
    if min(visual) < 0:
        raise ValueError("Kırpma değerleri negatif olamaz.")
    for i in set(parse_pages(pages, len(writer.pages))):
        page = writer.pages[i]
        k = (page.rotation // 90) % 4
        t, r, b, l = (visual[(n + k) % 4] for n in range(4))
        box = page.cropbox
        x0, y0 = float(box.left) + l, float(box.bottom) + b
        x1, y1 = float(box.right) - r, float(box.top) - t
        if x0 >= x1 or y0 >= y1:
            raise ValueError(f"{i + 1}. sayfa için kırpma değeri çok büyük.")
        page.cropbox.lower_left = (x0, y0)
        page.cropbox.upper_right = (x1, y1)
    return _save(writer, output)


# ---------------------------------------------------------------- Filigran
def _load_font(size, font_path=None):
    if font_path:
        return ImageFont.truetype(font_path, size)
    for name in ("arial.ttf", "DejaVuSans.ttf",
                 "/System/Library/Fonts/Supplemental/Arial.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            pass
    return ImageFont.load_default(size)


def _make_stamp(text="", logo=None, opacity=0.3, angle=45,
                color=(128, 128, 128), font_path=None):
    """Metinden veya logodan şeffaf filigran görseli üretir."""
    if logo:
        with Image.open(logo) as im:
            stamp = im.convert("RGBA")
    elif text:
        font = _load_font(200, font_path)
        x0, y0, x1, y1 = ImageDraw.Draw(Image.new("RGBA", (1, 1))).textbbox(
            (0, 0), text, font=font)
        stamp = Image.new("RGBA", (int(x1 - x0) + 20, int(y1 - y0) + 20), (*color, 0))
        ImageDraw.Draw(stamp).text((10 - x0, 10 - y0), text, font=font,
                                   fill=(*color, 255))
    else:
        raise ValueError("Filigran için metin veya logo verin.")
    stamp = stamp.rotate(float(angle), expand=True, resample=Image.Resampling.BICUBIC)
    opacity = max(0.0, min(1.0, float(opacity)))
    stamp.putalpha(stamp.getchannel("A").point(lambda a: int(a * opacity)))
    return stamp


def _layout(page_w, page_h, stamp, position, scale):
    """Filigranın boyutunu ve sol-üst köşe koordinatlarını hesaplar."""
    if position not in POSITIONS:
        raise ValueError(f"Konum şunlardan biri olmalı: {', '.join(POSITIONS)}")
    ratio = stamp.height / stamp.width
    w = page_w * float(scale)
    if w <= 0:
        raise ValueError("Ölçek 0'dan büyük olmalı.")
    w = min(w, page_w, page_h / ratio)
    h = w * ratio
    m = min(page_w, page_h) * 0.03
    spots = {
        "center": ((page_w - w) / 2, (page_h - h) / 2),
        "top-left": (m, m),
        "top-right": (page_w - w - m, m),
        "bottom-left": (m, page_h - h - m),
        "bottom-right": (page_w - w - m, page_h - h - m),
    }
    if position != "tile":
        return w, h, [spots[position]]
    step_x, step_y = max(w * 1.3, 20), max(h * 1.3, 20)
    return w, h, [(col * step_x, row * step_y)
                  for row in range(int(page_h / step_y) + 1)
                  for col in range(int(page_w / step_x) + 1)]


def _overlay_page(page_w, page_h, stamp, position, scale):
    """Şeffaf görseli içeren tek sayfalık PDF'i bellekte oluşturur."""
    w, h, spots = _layout(page_w, page_h, stamp, position, scale)
    draw = "".join(
        f"q {w:.3f} 0 0 {h:.3f} {x:.3f} {page_h - y - h:.3f} cm /Im Do Q\n"
        for x, y in spots).encode()

    def stream(data, extra=b""):
        return b"<<%s /Length %d>>\nstream\n%s\nendstream" % (extra, len(data), data)

    def image(data, space, extra=b""):
        head = (b"/Type /XObject /Subtype /Image /Width %d /Height %d "
                b"/BitsPerComponent 8 /ColorSpace /%s /Filter /FlateDecode %s"
                % (stamp.width, stamp.height, space, extra))
        return stream(zlib.compress(data), head)

    objects = [
        b"<</Type /Catalog /Pages 2 0 R>>",
        b"<</Type /Pages /Kids [3 0 R] /Count 1>>",
        b"<</Type /Page /Parent 2 0 R /MediaBox [0 0 %.3f %.3f] /Contents 4 0 R "
        b"/Resources <</XObject <</Im 5 0 R>>>>>>" % (page_w, page_h),
        stream(draw),
        image(stamp.convert("RGB").tobytes(), b"DeviceRGB", b"/SMask 6 0 R"),
        image(stamp.getchannel("A").tobytes(), b"DeviceGray"),
    ]
    pdf = bytearray(b"%PDF-1.7\n")
    offsets = []
    for number, body in enumerate(objects, 1):
        offsets.append(len(pdf))
        pdf += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    xref = len(pdf)
    pdf += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1)
    pdf += b"".join(b"%010d 00000 n \n" % o for o in offsets)
    pdf += b"trailer\n<</Size %d /Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % (
        len(objects) + 1, xref)
    return PdfReader(io.BytesIO(bytes(pdf))).pages[0]


def watermark_pdf(input_path, output, text="", logo=None, pages="",
                  position="center", scale=0.6, **style):
    """style: opacity, angle, color=(r,g,b), font_path"""
    stamp = _make_stamp(text, logo, **style)
    writer = PdfWriter(clone_from=_read(input_path))
    for i in set(parse_pages(pages, len(writer.pages))):
        page = writer.pages[i]
        if page.rotation:
            page.transfer_rotation_to_content()
        box = page.cropbox
        overlay = _overlay_page(float(box.width), float(box.height),
                                stamp, position, scale)
        page.merge_transformed_page(
            overlay, Transformation().translate(float(box.left), float(box.bottom)))
        page.compress_content_streams()
    writer.compress_identical_objects()
    return _save(writer, output)


def watermark_image(input_path, output, text="", logo=None,
                    position="bottom-right", scale=0.3, **style):
    """Görsel dosyasına (JPG, PNG, WEBP...) filigran ekler."""
    stamp = _make_stamp(text, logo, **style)
    with Image.open(input_path) as im:
        base = ImageOps.exif_transpose(im).convert("RGBA")
    w, h, spots = _layout(base.width, base.height, stamp, position, scale)
    small = stamp.resize((max(1, round(w)), max(1, round(h))),
                         Image.Resampling.LANCZOS)
    layer = Image.new("RGBA", base.size)
    for x, y in spots:
        layer.paste(small, (round(x), round(y)))
    result = Image.alpha_composite(base, layer)
    if Path(output).suffix.lower() in (".jpg", ".jpeg"):
        result = result.convert("RGB")
    result.save(output, quality=95)
    return str(output)


# ---------------------------------------------------------------- QR
def create_qr(data, output, box_size=10, border=4, fill="black", back="white"):
    if not data:
        raise ValueError("QR içeriği boş olamaz.")
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M,
                       box_size=int(box_size), border=int(border))
    qr.add_data(data)
    qr.make(fit=True)
    qr.make_image(fill_color=fill, back_color=back).get_image().save(output)
    return str(output)
