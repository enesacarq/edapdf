from pathlib import Path
import re
import shutil
import sys
import uuid

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

ROOT_DIR = Path(__file__).resolve().parent.parent
OCR_DIR = ROOT_DIR / "ocr_processes"
for import_dir in (ROOT_DIR, OCR_DIR):
    if str(import_dir) not in sys.path:
        sys.path.insert(0, str(import_dir))

from pdf_processing import (
    add_watermark,
    delete_pdf_pages,
    images_to_pdf,
    merge_pdfs,
    office_to_pdf,
    pdf_to_excel,
    pdf_to_images,
    pdf_to_powerpoint,
    pdf_to_word,
    split_pdf,
)

UPLOAD_ROOT = Path(__file__).resolve().parent / "storage"
UPLOAD_ROOT.mkdir(parents=True, exist_ok=True)
MAX_FILE_SIZE = 50 * 1024 * 1024
ALLOWED_EXTENSIONS = {
    ".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp",
    ".docx", ".xlsx", ".xlsm", ".pptx", ".csv",
}

app = FastAPI(title="EDA PDF API", version="0.2.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173", "http://127.0.0.1:5173"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def create_session() -> tuple[str, Path]:
    session_id = uuid.uuid4().hex
    session_dir = UPLOAD_ROOT / session_id
    session_dir.mkdir(parents=True)
    return session_id, session_dir


def validate_session(session_id: str) -> Path:
    if not re.fullmatch(r"[a-f0-9]{32}", session_id):
        raise HTTPException(status_code=400, detail="Geçersiz işlem oturumu")
    session_dir = UPLOAD_ROOT / session_id
    if not session_dir.is_dir():
        raise HTTPException(status_code=404, detail="İşlem oturumu bulunamadı")
    return session_dir


def input_file(session_dir: Path, file_id: str, extensions: set[str] | None = None) -> Path:
    if not re.fullmatch(r"[a-f0-9]{32}\.[a-z0-9]{1,8}", file_id):
        raise HTTPException(status_code=400, detail="Geçersiz dosya kimliği")
    path = session_dir / file_id
    if not path.is_file():
        raise HTTPException(status_code=404, detail="Dosya bulunamadı")
    if extensions and path.suffix.lower() not in extensions:
        raise HTTPException(status_code=400, detail="Bu işlem için desteklenmeyen dosya türü")
    return path


def download_result(session_id: str, relative_path: str, name: str | None = None) -> dict:
    return {
        "name": name or Path(relative_path).name,
        "download_url": f"/api/files/{session_id}/download/{relative_path}",
    }


def require_ocr_tools():
    try:
        from ocr_tools import (
            create_qr_code,
            create_searchable_pdf,
            csv_to_excel,
            excel_to_csv,
            extract_text_from_image,
            extract_text_from_pdf,
        )
    except ModuleNotFoundError as exc:
        raise HTTPException(
            status_code=503,
            detail="OCR paketleri kurulu değil. backend/requirements-ocr.txt dosyasını kurun.",
        ) from exc
    return (
        create_qr_code,
        create_searchable_pdf,
        csv_to_excel,
        excel_to_csv,
        extract_text_from_image,
        extract_text_from_pdf,
    )


def value_error_as_bad_request(operation, *args, **kwargs):
    try:
        return operation(*args, **kwargs)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except FileNotFoundError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
    except RuntimeError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.get("/api/health")
def health():
    return {"status": "ok"}


@app.post("/api/files/upload")
async def upload_files(
    files: list[UploadFile] = File(...),
    session_id: str | None = Form(None),
):
    if not files:
        raise HTTPException(status_code=400, detail="En az bir dosya seçin")

    is_new_session = session_id is None
    if is_new_session:
        session_id, session_dir = create_session()
    else:
        session_dir = validate_session(session_id)

    uploaded = []
    saved_paths = []
    try:
        for upload in files:
            if not upload.filename:
                raise HTTPException(status_code=400, detail="Dosya adı bulunamadı")
            extension = Path(upload.filename).suffix.lower()
            if extension not in ALLOWED_EXTENSIONS:
                raise HTTPException(
                    status_code=400,
                    detail=f"Desteklenmeyen dosya türü: {extension or 'uzantısız dosya'}",
                )

            file_id = f"{uuid.uuid4().hex}{extension}"
            destination = session_dir / file_id
            saved_paths.append(destination)
            size = 0
            with destination.open("wb") as output:
                while chunk := await upload.read(1024 * 1024):
                    size += len(chunk)
                    if size > MAX_FILE_SIZE:
                        raise HTTPException(
                            status_code=413,
                            detail="Dosya boyutu 50 MB sınırını aşıyor",
                        )
                    output.write(chunk)
            if size == 0:
                raise HTTPException(status_code=400, detail="Dosya boş")
            uploaded.append({"id": file_id, "name": Path(upload.filename).name, "size": size})
    except Exception:
        if is_new_session:
            shutil.rmtree(session_dir, ignore_errors=True)
        else:
            for path in saved_paths:
                path.unlink(missing_ok=True)
        raise

    return {"session_id": session_id, "files": uploaded}


@app.post("/api/pdf/merge")
async def merge_uploaded_pdfs(session_id: str = Form(...), file_names: str = Form(...)):
    session_dir = validate_session(session_id)
    names = [name for name in file_names.split(",") if name]
    inputs = [input_file(session_dir, name, {".pdf"}) for name in names]
    if not inputs:
        raise HTTPException(status_code=400, detail="Birleştirilecek dosya seçilmedi")
    output = session_dir / "merged.pdf"
    value_error_as_bad_request(merge_pdfs, [str(path) for path in inputs], str(output))
    return download_result(session_id, "merged.pdf")


@app.post("/api/pdf/split")
async def split_uploaded_pdf(
    session_id: str = Form(...), file_name: str = Form(...), ranges: str = Form(...)
):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf"})
    try:
        page_ranges = [
            tuple(int(number.strip()) for number in item.split("-", maxsplit=1))
            for item in ranges.split(",")
        ]
        if any(len(page_range) != 2 for page_range in page_ranges):
            raise ValueError
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="Geçersiz sayfa aralığı") from exc
    outputs = value_error_as_bad_request(split_pdf, str(source), page_ranges, str(session_dir / "split"))
    return {"files": [download_result(session_id, f"split/{Path(path).name}") for path in outputs]}


@app.post("/api/pdf/delete-pages")
async def delete_uploaded_pdf_pages(
    session_id: str = Form(...), file_name: str = Form(...), pages: str = Form(...)
):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf"})
    try:
        page_numbers = [int(page.strip()) for page in pages.split(",") if page.strip()]
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="Geçersiz sayfa numarası") from exc
    output = session_dir / "pages_deleted.pdf"
    value_error_as_bad_request(delete_pdf_pages, str(source), page_numbers, str(output))
    return download_result(session_id, output.name)


@app.post("/api/pdf/watermark")
async def watermark_uploaded_pdf(
    session_id: str = Form(...), file_name: str = Form(...), text: str = Form(...)
):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf"})
    output = session_dir / "watermarked.pdf"
    value_error_as_bad_request(add_watermark, str(source), str(output), text)
    return download_result(session_id, output.name)


@app.post("/api/pdf/to-images")
async def convert_pdf_to_images(
    session_id: str = Form(...), file_name: str = Form(...), image_format: str = Form("png")
):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf"})
    if image_format.lower() not in {"png", "jpg"}:
        raise HTTPException(status_code=400, detail="Görsel biçimi PNG veya JPG olmalı")
    outputs = value_error_as_bad_request(
        pdf_to_images, str(source), str(session_dir / "images"), image_format
    )
    return {"files": [download_result(session_id, f"images/{Path(path).name}") for path in outputs]}


@app.post("/api/pdf/from-images")
async def convert_images_to_pdf(session_id: str = Form(...), file_names: str = Form(...)):
    session_dir = validate_session(session_id)
    names = [name for name in file_names.split(",") if name]
    images = [input_file(session_dir, name, {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}) for name in names]
    if not images:
        raise HTTPException(status_code=400, detail="PDF oluşturmak için görsel seçin")
    output = session_dir / "images.pdf"
    value_error_as_bad_request(images_to_pdf, [str(path) for path in images], str(output))
    return download_result(session_id, output.name)


@app.post("/api/pdf/to-word")
async def convert_pdf_to_word(session_id: str = Form(...), file_name: str = Form(...)):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf"})
    output = session_dir / "converted.docx"
    value_error_as_bad_request(pdf_to_word, str(source), str(output))
    return download_result(session_id, output.name)


@app.post("/api/pdf/to-powerpoint")
async def convert_pdf_to_powerpoint(session_id: str = Form(...), file_name: str = Form(...)):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf"})
    output = session_dir / "converted.pptx"
    value_error_as_bad_request(pdf_to_powerpoint, str(source), str(output))
    return download_result(session_id, output.name)


@app.post("/api/pdf/to-excel")
async def convert_pdf_to_excel(session_id: str = Form(...), file_name: str = Form(...)):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf"})
    output = session_dir / "converted.xlsx"
    value_error_as_bad_request(pdf_to_excel, str(source), str(output))
    return download_result(session_id, output.name)


@app.post("/api/office/to-pdf")
async def convert_office_to_pdf(session_id: str = Form(...), file_name: str = Form(...)):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".docx", ".xlsx", ".pptx"})
    output = session_dir / "office_converted.pdf"
    value_error_as_bad_request(office_to_pdf, str(source), str(output))
    return download_result(session_id, output.name)


@app.post("/api/ocr/text")
async def extract_ocr_text(
    session_id: str = Form(...),
    file_name: str = Form(...),
    language: str = Form("tur+eng"),
    page_based: bool = Form(False),
):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"})
    _, _, _, _, extract_text_from_image, extract_text_from_pdf = require_ocr_tools()
    from pytesseract.pytesseract import TesseractNotFoundError

    try:
        if source.suffix.lower() == ".pdf":
            text = extract_text_from_pdf(str(source), language=language, page_based=page_based)
        else:
            text = extract_text_from_image(str(source), language=language)
    except (RuntimeError, FileNotFoundError, TesseractNotFoundError) as exc:
        raise HTTPException(status_code=503, detail=f"OCR çalıştırılamadı: {exc}") from exc
    return {"text": text}


@app.post("/api/ocr/searchable-pdf")
async def create_ocr_searchable_pdf(
    session_id: str = Form(...), file_name: str = Form(...), language: str = Form("tur+eng")
):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"})
    _, create_searchable_pdf, _, _, _, _ = require_ocr_tools()
    output = session_dir / "searchable.pdf"
    try:
        create_searchable_pdf(str(source), str(output), language=language)
    except (RuntimeError, FileNotFoundError) as exc:
        raise HTTPException(status_code=503, detail=f"Aranabilir PDF oluşturulamadı: {exc}") from exc
    return download_result(session_id, output.name)


@app.post("/api/office/excel-to-csv")
async def convert_excel_to_csv(
    session_id: str = Form(...), file_name: str = Form(...), sheet_name: str = Form("")
):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".xlsx", ".xlsm"})
    _, _, _, excel_to_csv, _, _ = require_ocr_tools()
    output = session_dir / "converted.csv"
    value_error_as_bad_request(excel_to_csv, str(source), str(output), sheet_name or None)
    return download_result(session_id, output.name)


@app.post("/api/office/csv-to-excel")
async def convert_csv_to_excel(session_id: str = Form(...), file_name: str = Form(...)):
    session_dir = validate_session(session_id)
    source = input_file(session_dir, file_name, {".csv"})
    _, _, csv_to_excel, _, _, _ = require_ocr_tools()
    output = session_dir / "converted.xlsx"
    value_error_as_bad_request(csv_to_excel, str(source), str(output))
    return download_result(session_id, output.name)


@app.post("/api/qr")
async def create_qr(data: str = Form(...)):
    session_id, session_dir = create_session()
    create_qr_code, _, _, _, _, _ = require_ocr_tools()
    output = session_dir / "qr.png"
    value_error_as_bad_request(create_qr_code, data, str(output))
    return {"session_id": session_id, **download_result(session_id, output.name)}


@app.get("/api/files/{session_id}/download/{relative_path:path}")
async def download_file(session_id: str, relative_path: str):
    session_dir = validate_session(session_id)
    path = (session_dir / relative_path).resolve()
    if not path.is_relative_to(session_dir.resolve()) or not path.is_file():
        raise HTTPException(status_code=404, detail="Dosya bulunamadı")
    return FileResponse(path, filename=path.name)
