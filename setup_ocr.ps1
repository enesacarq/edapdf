$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$tesseract = Get-Command tesseract -ErrorAction SilentlyContinue
if ($tesseract) {
    $tesseractExe = $tesseract.Source
} else {
    $tesseractExe = Join-Path $env:ProgramFiles "Tesseract-OCR\tesseract.exe"
}

if (-not (Test-Path -LiteralPath $tesseractExe -PathType Leaf)) {
    throw "Tesseract bulunamadı. Önce 'winget install --id UB-Mannheim.TesseractOCR' komutunu çalıştırın."
}

$sourceData = Join-Path (Split-Path -Parent $tesseractExe) "tessdata"
$targetData = Join-Path $projectRoot "ocr_processes\tessdata"
New-Item -ItemType Directory -Path $targetData -Force | Out-Null

foreach ($language in @("eng", "osd")) {
    $source = Join-Path $sourceData "$language.traineddata"
    if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
        throw "Tesseract '$language' dil verisi bulunamadı: $source"
    }
    Copy-Item -LiteralPath $source -Destination $targetData -Force
}

$turkishData = Join-Path $targetData "tur.traineddata"
Invoke-WebRequest `
    -Uri "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/tur.traineddata" `
    -OutFile $turkishData

$languages = (& $tesseractExe --tessdata-dir $targetData --list-langs) -join "`n"
if ($LASTEXITCODE -ne 0 -or $languages -notmatch "(?m)^\s*tur\s*$") {
    throw "Türkçe Tesseract dil verisi doğrulanamadı."
}

Write-Output "OCR dil verileri hazır: $targetData"
Write-Output $languages
