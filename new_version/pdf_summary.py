"""PDF özetleme modülü (arayüzden bağımsız).

Akış:  PDF -> metin (metin katmanı olmayan sayfalara otomatik OCR) -> parçalama
       -> vektörleştirme (Ollama + bge-m3, diske önbelleklenir)
       -> bölüm seçimi (tümü / temsilci / odak konusuna yakın)
       -> özetleme (OpenAI uyumlu API, gerekirse map-reduce).

Kurulum:  pip install "pypdfium2>=4" numpy requests
Ollama:   ollama pull bge-m3
Lisanslar: pypdfium2 (Apache-2.0/BSD-3), numpy (BSD), requests (Apache-2.0).
"""
import hashlib
import json
import re
import time
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pypdfium2 as pdfium
import requests

MIN_TEXT_CHARS = 20  # bu kadar karakterden azsa sayfa "taranmış" sayılır
CACHE_DIR = Path.home() / ".pdf_tools" / "index"

STYLES = {
    "Kısa özet": "5-8 cümlelik akıcı bir özet yaz.",
    "Madde madde": "Ana noktaları 8-12 maddelik bir listeyle özetle.",
    "Ayrıntılı": "Başlıklara ayrılmış ayrıntılı bir özet yaz. Önemli bilgilerin yanına "
                 "sayfa numarasını (s. X) ekle.",
    "Yönetici özeti": "Amaç, ana bulgular, riskler ve önerilen aksiyonlar başlıklarıyla "
                      "bir yönetici özeti yaz.",
}
LANGUAGES = {"Belgenin dili": "Cevabı belgenin yazıldığı dilde yaz.",
             "Türkçe": "Cevabı Türkçe yaz.", "İngilizce": "Cevabı İngilizce yaz."}
MODES = ("Tüm belge", "Hızlı (temsilci bölümler)")
SYSTEM = ("Sen dikkatli bir özetleme asistanısın. Yalnızca verilen metne dayan, bilgi "
          "uydurma, metinde olmayanı ekleme.")


@dataclass
class LLMConfig:
    """OpenAI uyumlu sohbet API'si (OpenAI, OpenRouter, Groq, vLLM, Ollama /v1 ...)."""
    base_url: str = "https://api.openai.com/v1"
    api_key: str = ""
    model: str = ""
    temperature: float = 0.2
    timeout: int = 180


@dataclass
class EmbedConfig:
    url: str = "http://localhost:11434"
    model: str = "bge-m3"
    timeout: int = 120


@dataclass
class Index:
    chunks: list  # [{"p0": ilk sayfa, "p1": son sayfa, "text": ...}]
    emb: object  # (n, d) float32 numpy dizisi veya None
    pages: int
    ocr_pages: list = field(default_factory=list)  # OCR ile okunan sayfalar (1 tabanlı)
    cached: bool = False


# ---------------------------------------------------------------- Ollama (vektör)
def ollama_models(cfg):
    try:
        r = requests.get(cfg.url.rstrip("/") + "/api/tags", timeout=5)
        r.raise_for_status()
    except requests.RequestException as e:
        raise RuntimeError(f"Ollama'ya ulaşılamadı ({cfg.url}). Çalışıyor mu? {e}") from None
    return [m["name"] for m in r.json().get("models", [])]


def embed_texts(texts, cfg, batch=16, progress=None):
    """Metinleri vektörleştirir. Satırları birim uzunluğa getirir (dot = cosine)."""
    out = []
    for i in range(0, len(texts), batch):
        try:
            r = requests.post(cfg.url.rstrip("/") + "/api/embed", timeout=cfg.timeout,
                              json={"model": cfg.model, "input": texts[i:i + batch]})
        except requests.RequestException as e:
            raise RuntimeError(f"Ollama'ya ulaşılamadı ({cfg.url}): {e}") from None
        if r.status_code == 404:
            raise RuntimeError(f"'{cfg.model}' modeli kurulu değil. Kurmak için: "
                               f"ollama pull {cfg.model}")
        if r.status_code >= 400:
            raise RuntimeError(f"Ollama hatası {r.status_code}: {r.text[:200]}")
        out += r.json()["embeddings"]
        if progress:
            progress(min(i + batch, len(texts)), len(texts), "Vektörleştiriliyor…")
    arr = np.asarray(out, dtype=np.float32)
    return arr / np.maximum(np.linalg.norm(arr, axis=1, keepdims=True), 1e-9)


# ---------------------------------------------------------------- Sohbet API (özet)
def chat(messages, cfg):
    if not cfg.model:
        raise ValueError("Model adı boş. Ayarlardan bir model adı girin.")
    headers = {"Authorization": f"Bearer {cfg.api_key}"} if cfg.api_key else {}
    last = None
    for attempt in range(3):
        try:
            r = requests.post(cfg.base_url.rstrip("/") + "/chat/completions", headers=headers,
                              timeout=cfg.timeout, json={"model": cfg.model, "messages": messages,
                                                         "temperature": cfg.temperature})
        except requests.RequestException as e:
            last = e
        else:
            if r.status_code in (429, 500, 502, 503, 504):
                last = RuntimeError(f"API {r.status_code}: {r.text[:200]}")
            elif r.status_code >= 400:
                raise RuntimeError(f"API hatası {r.status_code}: {r.text[:300]}")
            else:
                text = r.json()["choices"][0]["message"]["content"] or ""
                return re.sub(r"<think>.*?</think>", "", text, flags=re.DOTALL).strip()
        time.sleep(2 * 2 ** attempt)
    raise RuntimeError(f"API'ye ulaşılamadı: {last}")


# ---------------------------------------------------------------- Belgeyi okuma
def extract_pages(path):
    """Her sayfanın metin katmanı (taranmış sayfalar boş gelir)."""
    pdf = pdfium.PdfDocument(str(path))
    try:
        texts = []
        for page in pdf:
            textpage = page.get_textpage()
            try:
                texts.append(textpage.get_text_range().replace("\r\n", "\n").strip())
            finally:
                textpage.close()
        return texts
    finally:
        pdf.close()


def scanned_pages(texts):
    """Metni olmayan sayfaların indeksleri (0 tabanlı)."""
    return [i for i, t in enumerate(texts) if len(t) < MIN_TEXT_CHARS]


def read_document(path, ocr=True, ocr_lang="tur+eng", progress=None):
    """(sayfa metinleri, OCR ile okunan sayfa numaraları). Sadece metni olmayan
    sayfalara OCR uygulanır; sonuç belleğe alınır, dosya üretilmez."""
    texts = extract_pages(path)
    missing, done = scanned_pages(texts), []
    if ocr and missing:
        import pdf_ocr  # Tesseract gerektirir, sadece burada kullanılır
        spec = ",".join(str(i + 1) for i in missing)
        doc = pdf_ocr.ocr_document(path, ocr_lang, spec, 200,
                                   {"deskew": True, "contrast": True}, False, progress)
        try:
            for record in doc.pages:
                texts[record["number"] - 1] = record["text"]
                done.append(record["number"])
        finally:
            doc.cleanup()
    return texts, done


def chunk_pages(texts, max_chars=2000):
    """Satır sınırlarında ~max_chars'lık parçalar. Her parça sayfa aralığını bilir."""
    chunks, buf, state = [], [], {"start": None, "last": None, "size": 0}

    def flush():
        if buf:
            chunks.append({"p0": state["start"], "p1": state["last"], "text": "\n".join(buf)})
        buf.clear()
        state.update(start=None, size=0)

    for number, text in enumerate(texts, 1):
        for line in (x.strip() for x in text.splitlines()):
            for i in range(0, len(line), max_chars):  # çok uzun satırı böler
                piece = line[i:i + max_chars]
                if buf and state["size"] + len(piece) + 1 > max_chars:
                    flush()
                if state["start"] is None:
                    state["start"] = number
                buf.append(piece)
                state["size"] += len(piece) + 1
                state["last"] = number
    flush()
    return chunks


# ---------------------------------------------------------------- İndeks (önbellekli)
def _cache_path(sha, model, max_chars, ocr):
    safe = re.sub(r"[^A-Za-z0-9._-]", "_", model)
    return CACHE_DIR / f"{sha[:16]}_{safe}_{max_chars}_{int(ocr)}.npz"


def prepare_document(path, embed_cfg=None, ocr=True, ocr_lang="tur+eng", max_chars=2000,
                     progress=None):
    """Belgeyi okur (gerekirse OCR), parçalar ve vektörleştirir. embed_cfg=None ise
    vektör üretilmez. Vektörlü indeks diske kaydedilir, aynı belge tekrar hızlı açılır
    (ileride 'PDF ile Sohbet' de aynı indeksi kullanabilir)."""
    sha = hashlib.sha256(Path(path).read_bytes()).hexdigest()
    cache = _cache_path(sha, embed_cfg.model if embed_cfg else "none", max_chars, ocr)
    if embed_cfg and cache.exists():
        data = np.load(cache, allow_pickle=False)
        meta = json.loads(str(data["meta"]))
        return Index(meta["chunks"], data["emb"], meta["pages"], meta["ocr_pages"], True)
    texts, ocr_pages = read_document(path, ocr, ocr_lang, progress)
    chunks = chunk_pages(texts, max_chars)
    if not chunks:
        raise ValueError("Belgede okunabilir metin yok. Taranmış olabilir: "
                         "otomatik OCR seçeneğini açın.")
    emb = embed_texts([c["text"] for c in chunks], embed_cfg, progress=progress) \
        if embed_cfg else None
    if emb is not None:
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        meta = {"chunks": chunks, "pages": len(texts), "ocr_pages": ocr_pages}
        np.savez_compressed(cache, emb=emb, meta=np.array(json.dumps(meta)))
    return Index(chunks, emb, len(texts), ocr_pages)


# ---------------------------------------------------------------- Bölüm seçimi
def select_chunks(index, embed_cfg, focus="", top_k=16):
    """Odak varsa ona en yakın top_k parça; yoksa MMR ile çeşitli temsilci parçalar.
    Belge sırasına göre döner."""
    n = len(index.chunks)
    if index.emb is None:
        raise ValueError("Bu mod için vektör indeksi gerekli.")
    if focus:
        relevance = index.emb @ embed_texts([focus], embed_cfg)[0]
        picked = [int(i) for i in np.argsort(-relevance)[:top_k]]
    else:
        centroid = index.emb.mean(axis=0)
        relevance = index.emb @ (centroid / max(np.linalg.norm(centroid), 1e-9))
        similarity, picked = index.emb @ index.emb.T, []
        for _ in range(min(top_k, n)):
            score = relevance.copy() if not picked else \
                0.7 * relevance - 0.3 * similarity[:, picked].max(axis=1)
            score[picked] = -np.inf
            picked.append(int(np.argmax(score)))
    return sorted(picked)


def _group(pieces, limit):
    """Parçaları sırayla, her grup ~limit karakteri geçmeyecek şekilde birleştirir."""
    groups, buf, size = [], [], 0
    for piece in pieces:
        if buf and size + len(piece) > limit:
            groups.append("\n\n".join(buf))
            buf, size = [], 0
        buf.append(piece)
        size += len(piece)
    if buf:
        groups.append("\n\n".join(buf))
    return groups


def _sections(chunks, limit):
    labels = (f"{c['p0']}" if c["p0"] == c["p1"] else f"{c['p0']}-{c['p1']}" for c in chunks)
    return _group([f"[s.{p}] {c['text']}" for p, c in zip(labels, chunks)], limit)


# ---------------------------------------------------------------- Özetleme
def summarize(index, llm, style="Kısa özet", language="Belgenin dili", focus="",
              mode=MODES[0], top_k=16, embed_cfg=None, section_chars=12000, progress=None):
    """Küçük belgede tek çağrı, büyükte map-reduce. Dönen sözlük: text + istatistikler."""
    focus = focus.strip()
    if focus or mode == MODES[1]:
        ids = select_chunks(index, embed_cfg, focus, top_k)
    else:
        ids = list(range(len(index.chunks)))
    sections = _sections([index.chunks[i] for i in ids], section_chars)
    rules = f"{STYLES[style]} {LANGUAGES[language]}"
    on_focus = f" Özellikle şu konuya odaklan: {focus}." if focus else ""
    steps, calls = len(sections) + (len(sections) > 1), 0

    def ask(prompt, message):
        nonlocal calls
        if progress:
            progress(calls, steps, message)
        calls += 1
        return chat([{"role": "system", "content": SYSTEM},
                     {"role": "user", "content": prompt}], llm)

    if len(sections) == 1:
        text = ask(f"Aşağıdaki belge metnini özetle. {rules}{on_focus}\n\n{sections[0]}",
                   "Özetleniyor…")
    else:
        notes = [ask("Aşağıdaki belge bölümünden önemli bilgileri; sayı, tarih ve isimleri "
                     "koruyarak ve sayfa referanslarını (s. X) belirterek kısa notlar halinde "
                     f"çıkar.{on_focus}\n\n{section}", f"Bölüm {n}/{len(sections)} okunuyor…")
                 for n, section in enumerate(sections, 1)]
        while len("\n\n".join(notes)) > section_chars and len(notes) > 1:  # notlar da uzunsa
            groups = _group(notes, section_chars)
            if len(groups) >= len(notes):
                break
            notes = [ask(f"Bu notları tek bir not listesinde birleştir.\n\n{g}",
                         "Notlar birleştiriliyor…") for g in groups]
        text = ask("Aşağıda bir belgenin bölüm notları var. Bunları tek, tutarlı bir özete "
                   f"dönüştür. {rules}{on_focus}\n\n" + "\n\n".join(notes), "Özet yazılıyor…")
    if progress:
        progress(steps, steps, "Bitti")
    return {"text": text, "calls": calls, "sections": len(sections),
            "chunks_used": len(ids), "chunks_total": len(index.chunks),
            "pages": index.pages, "ocr_pages": index.ocr_pages, "cached": index.cached}
