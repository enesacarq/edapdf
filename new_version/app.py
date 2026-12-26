"""PDF araçları, dönüşümler ve (ileride) OCR / yapay zeka için Streamlit arayüzü.
Çalıştırma: streamlit run app.py"""
import io
import os
import subprocess
import sys
import tempfile
from pathlib import Path

import streamlit as st
from pypdf import PdfReader

import ocr_ui
import pdf_conversion as pc
import pdf_tools as pt
import summary_ui

IMG = ["png", "jpg", "jpeg", "webp"]

# bölüm: (ad, ikon, açıklama, {araç: (ad, ikon, açıklama, buton yazısı)})
SECTIONS = {
    "pdf": ("PDF Araçları", "picture_as_pdf", "Birleştir, böl, kırp, filigran ve daha fazlası", {
        "merge": ("PDF Birleştir", "call_merge", "Dosyaları sırayla tek PDF yap", "Birleştir"),
        "split": ("PDF Böl", "call_split", "Sayfaları ayrı dosyalara ayır", "Böl"),
        "rotate": ("PDF Döndür", "rotate_right", "Sayfaları 90° katlarıyla çevir", "Döndür"),
        "delete": ("Sayfa Sil", "delete", "İstemediğin sayfaları çıkar", "Sayfaları sil"),
        "organize": ("Sayfa Sırala", "swap_vert", "Sayfaların yerini değiştir", "Sırala"),
        "crop": ("PDF Kırp", "crop", "Kenar boşluklarını kes", "Kırp"),
        "watermark": ("PDF Filigran", "branding_watermark", "Metin veya logo ekle", "Filigran ekle"),
        "image": ("Görsel Filigran", "image", "Fotoğrafa metin veya logo ekle", "Filigran ekle"),
        "qr": ("QR Oluştur", "qr_code_2", "Metin veya bağlantıdan QR üret", "QR oluştur"),
    }),
    "convert": ("Dönüşümler", "sync_alt", "Belgeleri ve görselleri başka biçime çevir", {
        "img2img": ("Görsel Dönüştür", "transform", "JPG, PNG ve WEBP arasında çevir", "Dönüştür"),
        "img2pdf": ("Görsel → PDF", "photo_library", "Görselleri tek PDF yap (OCR'sız)", "PDF oluştur"),
        "pptx2pdf": ("PowerPoint → PDF", "slideshow", "Sunumları PDF'e çevir", "PDF'e çevir"),
        "word2pdf": ("Word → PDF", "description", "Word belgelerini PDF'e çevir", "PDF'e çevir"),
        "csv2xlsx": ("CSV → Excel", "table_view", "CSV dosyalarını xlsx yap", "Excel'e çevir"),
        "xlsx2csv": ("Excel → CSV", "table_chart", "Excel sayfalarını CSV yap", "CSV'ye çevir"),
    }),
    "ai": ("OCR ve Yapay Zeka", "auto_awesome", "OCR ve özetleme hazır, belgeyle sohbet yakında", {
        "ocr": ("OCR", "document_scanner", "Taranmış belgeyi aranabilir PDF veya metne çevir",
                "OCR Uygula"),
        "summary": ("PDF Özetle", "summarize", "Uzun belgeleri yapay zekayla kısalt", "Özetle"),
        "chat": ("PDF ile Sohbet", "chat", "Belgene soru sor", ""),
    }),
}
ALL_TOOLS = {k: v for sec in SECTIONS.values() for k, v in sec[3].items()}
SECTION_OF = {k: s for s, sec in SECTIONS.items() for k in sec[3]}
SOON = {"chat"}
CONVERSIONS = set(SECTIONS["convert"][3])

FILE_TYPES = {"image": IMG + ["bmp"], "img2img": IMG, "img2pdf": IMG,
              "pptx2pdf": ["pptx", "ppt", "odp"], "word2pdf": ["docx", "doc", "odt", "rtf"],
              "csv2xlsx": ["csv", "txt"], "xlsx2csv": ["xlsx", "xlsm"]}  # diğerleri: pdf
MULTI = {"merge"} | CONVERSIONS  # birden fazla dosya kabul edenler
ORDERED = {"merge", "img2pdf"}  # sırası değiştirilebilenler
DELIMS = {"Otomatik": None, "Virgül ,": ",", "Noktalı virgül ;": ";",
          "Sekme": "\t", "Dikey çizgi |": "|"}
POSITIONS = {"center": "Orta", "top-left": "Sol üst", "top-right": "Sağ üst",
             "bottom-left": "Sol alt", "bottom-right": "Sağ alt", "tile": "Döşeme"}
EXAMPLE = "Örn: 1-5   veya   1,2,3,4,5   veya   1-3,8"

CSS = """<style>
.block-container {max-width: 1050px; padding-top: 3.5rem;}
[class*="st-key-card_"] button {
  height: 5.5rem;
  border-radius: 14px;
  font-size: 1.1rem;
  background: #5BA9ED;
  border-color: #5BA9ED;
  color: black;
}
[class*="st-key-card_"] button:hover:not(:disabled) {
  border-color: #3d8fd4;
  background: #3d8fd4;
}
[class*="st-key-card_"] button:disabled {opacity: 0.5;}
button[kind="primary"] {
  background: #5BA9ED;
  border-color: #5BA9ED;
}
[data-testid="stFileUploaderDropzone"] {
  min-height: 9rem;
  border: 2px dashed #5BA9ED;
  border-radius: 14px;
}
</style>"""


def go(tool):
    st.session_state.tool = tool
    st.session_state.section = SECTION_OF.get(tool)


def go_section(section):
    st.session_state.tool = None
    st.session_state.section = section


def open_path(path):
    """Dosyayı veya klasörü bilgisayarın varsayılan programıyla açar."""
    try:
        if sys.platform == "win32":
            os.startfile(path)
        else:
            subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path])
    except OSError as e:
        st.toast(f"Açılamadı: {e}")


def free_path(path):
    new, n = path, 2
    while new.exists():
        new = path.with_name(f"{path.stem} ({n}){path.suffix}")
        n += 1
    return new


def move(order, index, step):
    order[index], order[index + step] = order[index + step], order[index]


def merge_order(files):
    by_id = {f.file_id: f for f in files}
    old = st.session_state.get("order", [])
    order = [i for i in old if i in by_id] + [i for i in by_id if i not in old]
    st.session_state.order = order
    st.caption("Sıra (oklarla değiştir)")
    for n, file_id in enumerate(order):
        with st.container(border=True):
            name, up, down = st.columns([8, 1, 1], vertical_alignment="center")
            name.text(f"{n + 1}.  {by_id[file_id].name}")
            up.button("↑", key=f"up{file_id}", disabled=n == 0,
                      on_click=move, args=(order, n, -1))
            down.button("↓", key=f"down{file_id}", disabled=n == len(order) - 1,
                        on_click=move, args=(order, n, 1))
    return [by_id[i] for i in order]


def page_input(label, total, placeholder=EXAMPLE, grouped=False, key="pages"):
    value = st.text_input(label, placeholder=placeholder, key=key,
                          help="Aralık için tire, tek tek için virgül kullan.")
    value = value.replace("–", "-")
    if value and total:
        try:
            groups = value.split(";") if grouped else [value]
            shown = [", ".join(str(i + 1) for i in pt.parse_pages(g, total))
                     for g in groups if g.strip()]
            st.caption("Seçilen sayfalar: " + "  |  ".join(shown))
        except ValueError:
            st.warning(f"Sayfa ifadesi geçersiz. Belge {total} sayfa. {EXAMPLE}")
    return value


def number(column, label, example, default):
    text = column.text_input(label, placeholder=f"Örn: {example}")
    return text.strip().replace(",", ".") or default


def options(tool, total):
    """Araca özel ayarları çizer ve fonksiyon parametrelerini döndürür."""
    if tool == "split":
        return {"groups": page_input("Gruplar (boş = her sayfa ayrı)", total,
                                     "Örn: 1-3; 4-6; 7,9", True)}
    if tool == "rotate":
        angle = st.segmented_control("Açı (saat yönü)", [90, 180, 270], default=90)
        return {"angle": angle or 90, "pages": page_input("Sayfalar (boş = tümü)", total)}
    if tool == "delete":
        return {"pages": page_input("Silinecek sayfalar", total)}
    if tool == "organize":
        return {"order": page_input("Yeni sayfa sırası", total,
                                    "Örn: 3,1,2   veya   5-1 (ters çevirir)")}
    if tool == "crop":
        sides = zip(st.columns(4), ("left", "top", "right", "bottom"),
                    ("Sol", "Üst", "Sağ", "Alt"))
        args = {k: number(c, f"{label} (mm)", "10", 0) for c, k, label in sides}
        args["pages"] = page_input("Sayfalar (boş = tümü)", total)
        return args
    if tool in ("watermark", "image"):
        args = {"text": st.text_input("Filigran metni", placeholder="Örn: GİZLİ")}
        args["logo"] = st.file_uploader("veya logo sürükle / seç", type=IMG)
        a, b = st.columns(2)
        keys = list(POSITIONS)
        args["position"] = a.selectbox("Konum", keys, format_func=POSITIONS.get,
                                       index=0 if tool == "watermark" else 4)
        color = b.color_picker("Metin rengi", "#808080")
        args["color"] = tuple(int(color[i:i + 2], 16) for i in (1, 3, 5))
        a, b, c = st.columns(3)
        args["scale"] = number(a, "Ölçek (0-1)", "0.5", 0.6 if tool == "watermark" else 0.3)
        args["opacity"] = number(b, "Saydamlık (0-1)", "0.3", 0.3)
        args["angle"] = number(c, "Açı (derece)", "45", 45)
        if tool == "watermark":
            args["pages"] = page_input("Sayfalar (boş = tümü)", total)
        return args
    if tool == "qr":
        return {"data": st.text_input("Metin veya bağlantı",
                                      placeholder="Örn: https://ornek.com")}
    if tool == "img2img":
        a, b = st.columns(2)
        target = a.segmented_control("Hedef biçim", pc.IMAGE_FORMATS, default="webp")
        return {"target": target or "webp", "quality": number(b, "Kalite (1-100)", "90", 90)}
    if tool == "img2pdf":
        page = st.segmented_control("Sayfa boyutu", ["a4", "original"], default="a4",
                                    format_func={"a4": "A4", "original": "Görsel boyutu"}.get)
        return {"page": page or "a4"}
    if tool == "csv2xlsx":
        return {"delimiter": st.selectbox("Ayraç", list(DELIMS))}
    if tool == "xlsx2csv":
        return {"delimiter": st.selectbox("Ayraç", list(DELIMS)[1:], index=1),
                "sheet": st.text_input("Sayfa adı (boş = tüm sayfalar)",
                                       placeholder="Örn: Sayfa1").strip()}
    return {}


def convert(tool, paths, args, folder):
    """Dönüşüm araçları: yüklenen dosyaları kayıt klasörüne çevirir."""
    if tool == "img2pdf":
        return [pc.images_to_pdf(paths, free_path(folder / "gorseller.pdf"), args["page"])]
    outputs = []
    for p in map(Path, paths):
        if tool == "img2img":
            try:
                quality = int(args["quality"])
            except ValueError:
                raise ValueError("Kalite 1-100 arası bir sayı olmalı.") from None
            target = free_path(folder / f"{p.stem}.{args['target']}")
            outputs.append(pc.convert_image(p, target, quality))
        elif tool in ("pptx2pdf", "word2pdf"):
            func = pc.pptx_to_pdf if tool == "pptx2pdf" else pc.word_to_pdf
            outputs.append(func(p, free_path(folder / f"{p.stem}.pdf")))
        elif tool == "csv2xlsx":
            outputs.append(pc.csv_to_excel(p, free_path(folder / f"{p.stem}.xlsx"),
                                           DELIMS[args["delimiter"]]))
        else:
            outputs += pc.excel_to_csv(p, folder, args["sheet"] or None,
                                       DELIMS[args["delimiter"]])
    return outputs


def process(tool, files, args, folder):
    folder.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        def temp(upload, index):
            path = Path(tmp) / str(index) / Path(upload.name).name
            path.parent.mkdir()
            path.write_bytes(upload.getvalue())
            return str(path)

        paths = [temp(f, i) for i, f in enumerate(files)]
        if args.get("logo"):
            args["logo"] = temp(args["logo"], "logo")
        if tool == "qr":
            return [pt.create_qr(output=str(free_path(folder / "qr.png")), **args)]
        if tool in CONVERSIONS:
            return convert(tool, paths, args, folder)
        source = Path(paths[0])
        if tool == "merge":
            return [pt.merge_pdfs(paths, free_path(folder / "birlestirilmis.pdf"))]
        if tool == "split":
            target = free_path(folder / f"{source.stem}_bolunmus")
            return pt.split_pdf(str(source), target, **args)
        func = {"rotate": pt.rotate_pdf, "delete": pt.delete_pages,
                "organize": pt.organize_pdf, "crop": pt.crop_pdf,
                "watermark": pt.watermark_pdf, "image": pt.watermark_image}[tool]
        output = free_path(folder / f"{source.stem}_duzenlendi{source.suffix}")
        return [func(str(source), str(output), **args)]


def show_results(paths):
    paths = [Path(p) for p in paths if Path(p).exists()]
    if not paths:
        return
    st.success(f"{len(paths)} dosya oluşturuldu: {paths[0].parent}", icon="✅")
    with st.container(height=320 if len(paths) > 4 else "content"):
        for p in paths:
            a, b = st.columns([5, 1])
            a.button(f"✅ {p.name}", key=f"open{p}", on_click=open_path,
                     args=(str(p),), width="stretch", help="Açmak için tıkla")
            b.download_button("İndir", p.read_bytes(), p.name, key=f"dl{p}")
    st.button("Klasörü aç", icon=":material/folder_open:", on_click=open_path,
              args=(str(paths[0].parent),))
    if len(paths) == 1 and paths[0].suffix.lower() in (".png", ".jpg", ".jpeg", ".webp"):
        st.image(str(paths[0]), width=360)


def tool_grid(tools):
    columns = st.columns(3)
    for n, (key, (name, icon, description, _)) in enumerate(tools.items()):
        with columns[n % 3]:
            st.button(name, key=f"card_{key}", icon=f":material/{icon}:",
                      on_click=go, args=(key,), width="stretch", disabled=key in SOON)
            st.caption("Yakında" if key in SOON else description)


def home():
    st.title("PDF Araçları")
    for name, icon, description, tools in SECTIONS.values():
        st.subheader(f":material/{icon}: {name}")
        st.caption(description)
        tool_grid(tools)


def section_page(section):
    name, icon, description, tools = SECTIONS[section]
    st.button("Ana sayfa", icon=":material/arrow_back:", on_click=go_section, args=(None,))
    st.header(f":material/{icon}: {name}")
    st.caption(description)
    tool_grid(tools)


def tool_page(tool, folder):
    name, icon, description, action = ALL_TOOLS[tool]
    section = SECTION_OF[tool]
    st.button(SECTIONS[section][0], icon=":material/arrow_back:",
              on_click=go_section, args=(section,))
    st.header(f":material/{icon}: {name}")
    st.caption(description)
    if tool == "ocr":
        ocr_ui.render(folder, page_input, show_results, free_path)
        return
    if tool == "summary":
        summary_ui.render(folder, show_results, free_path)
        return
    if tool in ("pptx2pdf", "word2pdf") and not pc.find_libreoffice():
        st.warning("Bu dönüşüm için LibreOffice gerekli. libreoffice.org adresinden "
                   "kurup uygulamayı yeniden başlatın.")
    files, total = [], 0
    if tool != "qr":
        types = FILE_TYPES.get(tool, ["pdf"])
        multi = tool in MULTI
        picked = st.file_uploader("Dosyayı buraya sürükle veya seçmek için tıkla",
                                  type=types, key=f"files_{tool}",
                                  accept_multiple_files=multi)
        files = picked if multi else [picked] if picked else []
        if not files:
            return
        if tool in ORDERED:
            files = merge_order(files)
        elif types == ["pdf"]:
            try:
                total = len(PdfReader(io.BytesIO(files[0].getvalue())).pages)
                st.caption(f"Belge {total} sayfa")
            except Exception:
                st.error("PDF okunamadı. Dosya bozuk veya parola korumalı olabilir.")
                return
    args = options(tool, total)
    if st.button(action, type="primary", width="stretch"):
        st.session_state.pop(f"result_{tool}", None)
        try:
            with st.spinner("İşleniyor…"):
                st.session_state[f"result_{tool}"] = process(tool, files, args, folder)
        except Exception as e:
            st.error(f"İşlem yapılamadı: {e}")
    show_results(st.session_state.get(f"result_{tool}", []))


def sidebar():
    tool = st.session_state.get("tool")
    st.subheader("PDF Araçları")
    st.button("Ana sayfa", icon=":material/home:", on_click=go_section, args=(None,),
              width="stretch")
    for section, (name, icon, _, tools) in SECTIONS.items():
        active = st.session_state.get("section") == section
        st.button(name, key=f"sec_{section}", icon=f":material/{icon}:",
                  on_click=go_section, args=(section,), width="stretch",
                  type="primary" if active and not tool else "secondary")
        if active:
            for key, (tool_name, tool_icon, *_) in tools.items():
                _, column = st.columns([1, 9])
                column.button(tool_name, key=f"side_{key}", icon=f":material/{tool_icon}:",
                              on_click=go, args=(key,), width="stretch",
                              disabled=key in SOON,
                              type="primary" if tool == key else "tertiary")
    return st.text_input("Kayıt klasörü", str(Path.home() / "Downloads"))


def main():
    st.set_page_config(page_title="PDF Araçları", page_icon="📄", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    with st.sidebar:
        folder = sidebar()
    tool, section = st.session_state.get("tool"), st.session_state.get("section")
    if tool:
        tool_page(tool, Path(folder).expanduser())
    elif section:
        section_page(section)
    else:
        home()


main()