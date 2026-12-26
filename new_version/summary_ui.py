"""PDF özetleme sayfasının Streamlit arayüzü. app.py içinden çağrılır:
summary_ui.render(folder, show_results, free_path)"""
import os
import shutil
import tempfile
from pathlib import Path

import streamlit as st

import pdf_ocr as po
import pdf_summary as ps


@st.cache_data(show_spinner=False, max_entries=10)
def _pages(path):
    return ps.extract_pages(path)


def _source(upload):
    """Yüklenen dosyayı oturum boyunca durması için geçici klasöre yazar."""
    current = st.session_state.get("sum_src")
    if not current or current["id"] != upload.file_id:
        if current:
            shutil.rmtree(current["dir"], ignore_errors=True)
        for key in ("sum_result", "result_summary"):
            st.session_state.pop(key, None)
        folder = tempfile.mkdtemp(prefix="sum_")
        path = Path(folder) / Path(upload.name).name
        path.write_bytes(upload.getvalue())
        current = st.session_state.sum_src = {"id": upload.file_id, "dir": folder,
                                              "path": str(path)}
    return current["path"]


def _settings():
    """Bağlantı ayarlarını çizer; (LLMConfig, EmbedConfig) döndürür."""
    with st.expander("Bağlantı ayarları (API ve Ollama)"):
        a, b = st.columns(2)
        base = a.text_input("API adresi (OpenAI uyumlu)", key="sum_base",
                            value=os.environ.get("OPENAI_BASE_URL", "https://api.openai.com/v1"))
        key = b.text_input("API anahtarı", key="sum_key", type="password",
                           value=os.environ.get("OPENAI_API_KEY", ""))
        model = a.text_input("Özet modeli", key="sum_model", placeholder="Örn: gpt-4o-mini",
                             value=os.environ.get("OPENAI_MODEL", ""))
        ollama = b.text_input("Ollama adresi", key="sum_ollama", value="http://localhost:11434")
        embed_model = a.text_input("Vektör modeli", key="sum_embed", value="bge-m3")
        llm = ps.LLMConfig(base.strip(), key.strip(), model.strip())
        emb = ps.EmbedConfig(ollama.strip(), embed_model.strip())
        c1, c2 = st.columns(2)
        if c1.button("API bağlantısını test et", width="stretch"):
            try:
                with st.spinner("Deneniyor…"):
                    reply = ps.chat([{"role": "user", "content": "Sadece 'tamam' yaz."}], llm)
                st.success(f"API çalışıyor. Yanıt: {reply[:60]}")
            except Exception as e:
                st.error(str(e))
        if c2.button("Ollama / bge-m3 test et", width="stretch"):
            try:
                names = ps.ollama_models(emb)
                if any(n == emb.model or n.startswith(emb.model + ":") for n in names):
                    st.success(f"Ollama çalışıyor, {emb.model} kurulu.")
                else:
                    st.warning(f"Ollama çalışıyor ama {emb.model} yok. "
                               f"Kurmak için: ollama pull {emb.model}")
            except Exception as e:
                st.error(str(e))
        st.caption("Anahtarı her seferinde girmemek için OPENAI_API_KEY, OPENAI_BASE_URL ve "
                   "OPENAI_MODEL ortam değişkenlerini tanımlayabilirsiniz.")
    return llm, emb


def _show_result(result, stem, folder, show_results, free_path):
    st.subheader("Özet")
    st.markdown(result["text"])
    notes = [f"{result['pages']} sayfa", f"{result['chunks_used']}/{result['chunks_total']} "
             f"bölüm kullanıldı", f"{result['calls']} API çağrısı"]
    if result["cached"]:
        notes.append("vektör indeksi önbellekten")
    st.caption(" · ".join(notes))
    if result["ocr_pages"]:
        st.info(f"{len(result['ocr_pages'])} taranmış sayfa OCR ile okundu "
                f"(sayfa: {', '.join(map(str, result['ocr_pages'][:15]))}"
                f"{'…' if len(result['ocr_pages']) > 15 else ''}). "
                "Tarama kalitesine göre okuma hataları özete yansıyabilir.", icon="🔎")
    with st.expander("Özeti kopyala"):
        st.code(result["text"], language=None, wrap_lines=True)
    a, b = st.columns([1, 2], vertical_alignment="bottom")
    fmt = a.selectbox("Biçim", ["md", "txt", "docx"], label_visibility="collapsed")
    results = st.session_state.setdefault("result_summary", [])
    if b.button("Özeti Kaydet", width="stretch"):
        try:
            results.append(po.export_text([("Özet", result["text"])],
                                          free_path(folder / f"{stem}_ozet.{fmt}")))
        except Exception as e:
            st.error(f"Kaydedilemedi: {e}")
    show_results(results)


def render(folder, show_results, free_path):
    st.caption("Vektörleştirme (Ollama) ve OCR bilgisayarınızda kalır. Özetlemek için "
               "belge metni, girdiğiniz API sağlayıcısına gönderilir.")
    llm, emb = _settings()
    upload = st.file_uploader("PDF'i buraya sürükle veya seçmek için tıkla", type=["pdf"],
                              key="files_summary")
    if not upload:
        return
    path = _source(upload)
    try:
        texts = _pages(path)
    except Exception:
        st.error("PDF okunamadı. Dosya bozuk veya parola korumalı olabilir.")
        return
    scanned = ps.scanned_pages(texts)
    st.caption(f"Belge {len(texts)} sayfa"
               + (f" · {len(scanned)} sayfada metin katmanı yok (taranmış)" if scanned else ""))

    # ---- taranmış sayfalar: sadece o sayfalara otomatik OCR
    ocr, ocr_lang = False, "tur+eng"
    if scanned:
        available = bool(po.find_tesseract())
        ocr = st.checkbox("Taranmış sayfalara otomatik OCR uygula", value=available,
                          disabled=not available,
                          help="Yalnızca metni olmayan sayfalar okunur. Sonuç belleğe alınır, "
                               "ayrı dosya üretilmez.")
        if not available:
            st.warning("Tesseract bulunamadı, taranmış sayfalar özete dahil edilmeyecek.")
        elif ocr:
            installed = po.available_languages()
            default = [c for c in ("tur", "eng") if c in installed] or installed[:1]
            codes = st.multiselect("OCR dili", installed, default=default,
                                   format_func=po.lang_label)
            ocr_lang = "+".join(codes) or "eng"

    # ---- özet ayarları
    a, b = st.columns(2)
    style = a.selectbox("Özet türü", list(ps.STYLES))
    language = b.selectbox("Çıktı dili", list(ps.LANGUAGES))
    mode = st.segmented_control("Kapsam", ps.MODES, default=ps.MODES[0]) or ps.MODES[0]
    focus = st.text_input("Odak konusu (isteğe bağlı)",
                          placeholder="Örn: ödeme koşulları ve cezalar")
    needs_vectors = bool(focus.strip()) or mode == ps.MODES[1]
    top_k = 16
    if needs_vectors:
        top_k = st.slider("Kullanılacak bölüm sayısı", 4, 60, 16,
                          help="Odak veya hızlı modda belgenin yalnızca en uygun bölümleri "
                               "özetlenir.")
    use_vectors = needs_vectors or st.checkbox(
        "Vektör indeksi de oluştur (Ollama + bge-m3)", value=True,
        help="İndeks diske kaydedilir; aynı belge tekrar açıldığında hazır gelir.")

    # ---- çalıştır
    if st.button("Özetle", type="primary", width="stretch"):
        if not llm.model:
            st.warning("Önce 'Bağlantı ayarları' bölümünden özet modelini girin.")
        else:
            bar = st.progress(0.0, text="Başlıyor…")

            def progress(done, total, message):
                bar.progress(min(done / max(total, 1), 1.0), text=message)

            try:
                index = ps.prepare_document(path, emb if use_vectors else None, ocr, ocr_lang,
                                            progress=progress)
                st.session_state.sum_result = ps.summarize(
                    index, llm, style, language, focus, mode, top_k, emb, progress=progress)
                st.session_state.pop("result_summary", None)
            except Exception as e:
                st.error(f"Özetlenemedi: {e}")
            bar.empty()

    result = st.session_state.get("sum_result")
    if result:
        _show_result(result, Path(upload.name).stem, folder, show_results, free_path)
