"""OCR sayfasının Streamlit arayüzü. app.py içinden çağrılır:
ocr_ui.render(folder, page_input, show_results, free_path)"""
import shutil
import tempfile
from pathlib import Path

import streamlit as st
from PIL import ImageDraw

import pdf_ocr as po

TYPES = ["pdf", "png", "jpg", "jpeg", "webp"]


@st.cache_data(show_spinner=False, max_entries=20)
def _preview(path, page, max_side, prep=()):
    return po.render_preview(path, page, max_side, dict(prep))


def _reset():
    doc = st.session_state.pop("ocr_doc", None)
    if doc:
        doc.cleanup()
    for key in ("ocr_texts", "result_ocr", "ocr_label"):
        st.session_state.pop(key, None)
    for key in [k for k in st.session_state if k.startswith("edit::")]:
        del st.session_state[key]
    st.session_state.ocr_regions = 0


def _source(upload):
    """Yüklenen dosyayı, oturum boyunca durması için geçici klasöre yazar."""
    current = st.session_state.get("ocr_src")
    if not current or current["id"] != upload.file_id:
        if current:
            shutil.rmtree(current["dir"], ignore_errors=True)
        _reset()
        folder = tempfile.mkdtemp(prefix="ocr_")
        path = Path(folder) / Path(upload.name).name
        path.write_bytes(upload.getvalue())
        current = st.session_state.ocr_src = {"id": upload.file_id, "dir": folder,
                                              "path": str(path)}
    return current["path"]


def _set_text(label, text):
    """Yeni OCR metnini kaydeder ve eski düzeltme kutusunu sıfırlar."""
    st.session_state.setdefault("ocr_texts", {})[label] = text
    st.session_state.pop(f"edit::{label}", None)


def _save_edit(label):
    st.session_state.ocr_texts[label] = st.session_state[f"edit::{label}"]


def _language_installer():
    with st.expander("Daha fazla dil ekle"):
        for kind, message in st.session_state.pop("lang_messages", []):
            getattr(st, kind)(message)
        missing = [c for c in po.LANG_NAMES if c not in po.available_languages()]
        picks = st.multiselect("Kurulacak diller", missing, format_func=po.lang_label,
                               placeholder="Örn: Almanca, Arapça, Rusça")
        st.caption(f"Dosyalar şu klasöre kaydedilir: {po.tessdata_dir()}  "
                   "(İnternet gerekir. Yazma izni yoksa uygulamayı yönetici olarak çalıştırın.)")
        if st.button("İndir ve kur", disabled=not picks):
            messages = []
            with st.spinner("İndiriliyor…"):
                for code in picks:
                    try:
                        po.install_language(code)
                        messages.append(("success", f"{po.lang_label(code)} kuruldu."))
                    except Exception as e:
                        messages.append(("error", str(e)))
            st.session_state.lang_messages = messages
            st.rerun()


def _region_ocr(path, total, lang, prep):
    with st.expander("Seçili Bölgeye OCR (bölgesel tarama)"):
        page = st.number_input("Sayfa", 1, total, 1)
        a, b = st.columns(2)
        xs = a.slider("Yatay aralık (%)", 0, 100, (10, 90))
        ys = b.slider("Dikey aralık (%)", 0, 100, (10, 40))
        image = _preview(path, page, 800).convert("RGB")
        w, h = image.size
        ImageDraw.Draw(image).rectangle((xs[0] * w / 100, ys[0] * h / 100,
                                         xs[1] * w / 100, ys[1] * h / 100),
                                        outline="red", width=3)
        st.image(image)
        valid = xs[1] > xs[0] and ys[1] > ys[0] and bool(lang)
        if st.button("Bölgeyi oku", disabled=not valid):
            box = (xs[0] / 100, ys[0] / 100, xs[1] / 100, ys[1] / 100)
            try:
                with st.spinner("Okunuyor…"):
                    text = po.ocr_region(path, page, box, lang, 300, prep)
            except Exception as e:
                st.error(f"Okunamadı: {e}")
            else:
                st.session_state.ocr_regions += 1
                label = f"Bölge s.{page} #{st.session_state.ocr_regions}"
                _set_text(label, text)
                st.session_state.ocr_label = label


def render(folder, page_input, show_results, free_path):
    if not po.find_tesseract():
        st.error("Tesseract bulunamadı. Windows için: github.com/UB-Mannheim/tesseract/wiki")
        return
    _language_installer()
    upload = st.file_uploader("PDF veya görseli buraya sürükle ya da seçmek için tıkla",
                              type=TYPES, key="files_ocr")
    if not upload:
        return
    path = _source(upload)
    try:
        total = po.page_count(path)
    except Exception:
        st.error("Dosya okunamadı. Bozuk veya parola korumalı olabilir.")
        return
    st.caption(f"Belge {total} sayfa")

    # ---- ayarlar
    installed = po.available_languages()
    default = [c for c in ("tur", "eng") if c in installed] or installed[:1]
    codes = st.multiselect("OCR dili (birden fazla seçilebilir)", installed, default=default,
                           format_func=po.lang_label)
    lang = "+".join(codes)
    quality = st.segmented_control("Kalite", list(po.QUALITY), default="Dengeli") or "Dengeli"
    pages = page_input("Sayfalar (boş = tümü)", total, key="pages_ocr")
    skip = st.checkbox("Zaten metni olan sayfaları atla")
    st.caption("Görüntü iyileştirme / ön işleme")
    c1, c2, c3, c4 = st.columns(4)
    prep = {"deskew": c1.checkbox("Eğriliği düzelt"),
            "contrast": c2.checkbox("Kontrastı artır"),
            "denoise": c3.checkbox("Gürültüyü temizle")}
    if c4.button("Önizle", width="stretch"):
        try:
            first = po.parse_pages(pages, total)[0] + 1
            before, after = st.columns(2)
            before.image(_preview(path, first, 600), caption=f"Önce (sayfa {first})")
            after.image(_preview(path, first, 600, tuple(prep.items())), caption="Sonra")
        except ValueError:
            st.warning("Sayfa ifadesi geçersiz.")

    # ---- OCR çalıştır
    if st.button("OCR Uygula / Metne Dönüştür", type="primary", width="stretch",
                 disabled=not codes):
        bar = st.progress(0.0, text="Başlıyor…")
        try:
            doc = po.ocr_document(path, lang, pages, po.QUALITY[quality], prep, skip,
                                  lambda done, count, msg: bar.progress(
                                      done / max(count, 1), text=msg))
        except Exception as e:
            st.error(f"OCR yapılamadı: {e}")
        else:
            _reset()
            st.session_state.ocr_doc = doc
            for label, text in doc.texts():
                _set_text(label, text)
        bar.empty()

    _region_ocr(path, total, lang, prep)

    # ---- sonuç: inceleme, düzeltme, çıktı
    texts = st.session_state.get("ocr_texts")
    if not texts:
        return
    doc, stem = st.session_state.get("ocr_doc"), Path(upload.name).stem
    st.subheader("OCR metnini incele / düzelt")
    label = st.selectbox("Sayfa / bölge", list(texts), key="ocr_label")
    st.text_area("Metin", texts[label], height=300, key=f"edit::{label}",
                 on_change=_save_edit, args=(label,),
                 help="Düzeltmeler yalnızca metin çıktılarına işler, PDF'teki gizli katmana değil.")
    with st.expander("Tüm metni kopyala"):
        with st.container(height=300):
            st.code("\n\n".join(texts.values()), language=None, wrap_lines=True)

    a, b, c = st.columns([2, 1, 1], vertical_alignment="bottom")
    results = st.session_state.setdefault("result_ocr", [])
    if a.button("Aranabilir PDF Kaydet", width="stretch", disabled=doc is None,
                help=None if doc else "Önce tüm belgeye OCR uygulayın."):
        try:
            results.append(po.save_searchable_pdf(
                doc, free_path(folder / f"{stem}_ocr.pdf")))
        except Exception as e:
            st.error(f"Kaydedilemedi: {e}")
    fmt = b.selectbox("Biçim", ["txt", "md", "docx"], label_visibility="collapsed")
    if c.button("Dışa Aktar", width="stretch"):
        try:
            results.append(po.export_text(list(texts.items()),
                                          free_path(folder / f"{stem}_ocr.{fmt}")))
        except Exception as e:
            st.error(f"Dışa aktarılamadı: {e}")
    show_results(results)
