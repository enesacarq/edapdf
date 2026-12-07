# EDA PDF

PDF düzenleme uygulaması. Repository iki ana klasöre ayrılmıştır:

- `backend/`: FastAPI API ve dosya işleme uçları
- `frontend/`: React + TypeScript arayüzü

## Backend

```powershell
python -m pip install -r backend\requirements.txt
python -m pip install -r ocr_processes\requirements-ocr.txt
python -m uvicorn app:app --app-dir backend --reload --port 8000
```

API adresi: `http://localhost:8000`

API belgesi: `http://localhost:8000/docs`

## Frontend

```powershell
cd frontend
npm install
npm run dev
```

Frontend adresi: `http://localhost:5173`

## MVP Özellikleri

- PDF yükleme
- PDF birleştirme
- Sayfa aralığına göre PDF bölme
- Sayfa silme
- Metin filigranı
- PDF sayfalarını PNG/JPG olarak dışa aktarma
- Görsellerden PDF oluşturma
- PDF → Word, PowerPoint ve Excel
- Office → PDF
- PDF/görsel OCR metin tanıma ve aranabilir PDF
- Excel ↔ CSV
- QR kod oluşturma

### OCR ve Office sistem gereksinimleri

OCR için Python paketlerinin yanında **Tesseract OCR** ve **Ghostscript** sistemde kurulu olmalı; Türkçe OCR için Tesseract `tur` dil verisi de gerekir. OCR uçları bu programlar bulunamadığında anlaşılır bir servis hatası döndürür.

Windows'ta Tesseract motorunu kurup Türkçe ve İngilizce dil verilerini hazırlamak için:

```powershell
winget install --id UB-Mannheim.TesseractOCR
.\setup_ocr.ps1
```

Kurulum, Tesseract'ın yolunu otomatik bulur; dil verilerini `ocr_processes\tessdata` içine indirir. Bu klasör Git'e eklenmez.

Office → PDF dönüşümü Windows'ta kurulu Microsoft Word, Excel veya PowerPoint'i kullanır; `pywin32` Office otomasyonunu sağlar. Microsoft Office bulunmuyorsa LibreOffice yedek motor olarak kullanılabilir. Windows dışı sistemlerde LibreOffice gerekir.
