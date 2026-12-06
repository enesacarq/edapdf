import { useRef, useState } from 'react'
import './App.css'

type Tool =
  | 'merge' | 'split' | 'delete' | 'watermark'
  | 'pdf-images' | 'images-pdf' | 'pdf-word' | 'pdf-powerpoint' | 'pdf-excel'
  | 'office-pdf' | 'ocr-text' | 'searchable' | 'excel-csv' | 'csv-excel' | 'qr'
type UploadedFile = { id: string; name: string; size: number }
type UploadResponse = { session_id: string; files: UploadedFile[] }
type ToolInfo = {
  id: Tool
  title: string
  description: string
  icon: string
  accept?: string
  multiple?: boolean
}

const API_URL = 'http://localhost:8000'
const IMAGE_ACCEPT = '.png,.jpg,.jpeg,.tif,.tiff,.bmp,.webp,image/png,image/jpeg,image/tiff,image/bmp,image/webp'
const tools: ToolInfo[] = [
  { id: 'merge', title: 'PDF Birleştir', description: 'Birden fazla PDF dosyasını tek PDF yap.', icon: 'M', accept: '.pdf,application/pdf', multiple: true },
  { id: 'split', title: 'PDF Böl', description: 'Sayfa aralıklarına göre dosyaları ayır.', icon: 'S', accept: '.pdf,application/pdf' },
  { id: 'delete', title: 'Sayfa Sil', description: 'PDF içinden istediğin sayfaları kaldır.', icon: 'D', accept: '.pdf,application/pdf' },
  { id: 'watermark', title: 'Filigran Ekle', description: 'PDF sayfalarına metin filigranı ekle.', icon: 'W', accept: '.pdf,application/pdf' },
  { id: 'pdf-images', title: 'PDF → Görsel', description: 'PDF sayfalarını PNG veya JPG yap.', icon: 'I', accept: '.pdf,application/pdf' },
  { id: 'images-pdf', title: 'Görsel → PDF', description: 'Birden fazla görselden PDF oluştur.', icon: 'P', accept: IMAGE_ACCEPT, multiple: true },
  { id: 'pdf-word', title: 'PDF → Word', description: 'PDF dosyasını DOCX biçimine dönüştür.', icon: 'W', accept: '.pdf,application/pdf' },
  { id: 'pdf-powerpoint', title: 'PDF → PowerPoint', description: 'PDF sayfalarından sunum oluştur.', icon: 'P', accept: '.pdf,application/pdf' },
  { id: 'pdf-excel', title: 'PDF → Excel', description: 'PDF tablolarını Excel dosyasına aktar.', icon: 'X', accept: '.pdf,application/pdf' },
  { id: 'office-pdf', title: 'Office → PDF', description: 'Word, Excel veya PowerPoint’i PDF yap.', icon: 'O', accept: '.docx,.xlsx,.pptx' },
  { id: 'ocr-text', title: 'OCR Metin Çıkar', description: 'PDF veya görselden metni tanı.', icon: 'T', accept: `.pdf,application/pdf,${IMAGE_ACCEPT}` },
  { id: 'searchable', title: 'Aranabilir PDF', description: 'Taranmış PDF’e OCR metin katmanı ekle.', icon: '⌕', accept: `.pdf,application/pdf,${IMAGE_ACCEPT}` },
  { id: 'excel-csv', title: 'Excel → CSV', description: 'Excel sayfasını CSV dosyasına dönüştür.', icon: 'C', accept: '.xlsx,.xlsm' },
  { id: 'csv-excel', title: 'CSV → Excel', description: 'CSV verisini Excel dosyasına dönüştür.', icon: 'X', accept: '.csv,text/csv' },
  { id: 'qr', title: 'QR Kod Oluştur', description: 'Metin veya bağlantı için QR kod üret.', icon: 'Q' },
]

function formatBytes(bytes: number) {
  if (bytes < 1024 * 1024) return `${Math.ceil(bytes / 1024)} KB`
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`
}

function App() {
  const [activeTool, setActiveTool] = useState<Tool>('merge')
  const [files, setFiles] = useState<UploadedFile[]>([])
  const [sessionId, setSessionId] = useState('')
  const [selectedFiles, setSelectedFiles] = useState<string[]>([])
  const [ranges, setRanges] = useState('1-3')
  const [pages, setPages] = useState('')
  const [watermark, setWatermark] = useState('DRAFT')
  const [imageFormat, setImageFormat] = useState('png')
  const [language, setLanguage] = useState('tur+eng')
  const [pageBased, setPageBased] = useState(false)
  const [sheetName, setSheetName] = useState('')
  const [qrData, setQrData] = useState('')
  const [textOutput, setTextOutput] = useState('')
  const [downloads, setDownloads] = useState<Array<{ name: string; url: string }>>([])
  const [status, setStatus] = useState('')
  const [error, setError] = useState('')
  const [isDragging, setIsDragging] = useState(false)
  const [isProcessing, setIsProcessing] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)
  const tool = tools.find((item) => item.id === activeTool)!
  const isQr = activeTool === 'qr'
  const multiple = activeTool === 'merge' || activeTool === 'images-pdf'

  const uploadFiles = async (incoming: FileList | null) => {
    if (!incoming?.length) return
    setError('')
    setStatus('Dosyalar yükleniyor...')
    setDownloads([])
    setTextOutput('')
    const form = new FormData()
    Array.from(incoming).forEach((file) => form.append('files', file))
    if (sessionId) form.append('session_id', sessionId)

    try {
      const response = await fetch(`${API_URL}/api/files/upload`, { method: 'POST', body: form })
      if (!response.ok) {
        const body = await response.json()
        throw new Error(body.detail || 'Dosya yüklenemedi')
      }
      const data: UploadResponse = await response.json()
      setSessionId(data.session_id)
      setFiles((current) => sessionId === data.session_id ? [...current, ...data.files] : data.files)
      setSelectedFiles((current) => multiple
        ? [...current, ...data.files.map((file) => file.id)]
        : [data.files[data.files.length - 1].id])
      setStatus(`${(sessionId ? files.length : 0) + data.files.length} dosya hazır`)
    } catch (uploadError) {
      setError(uploadError instanceof Error ? uploadError.message : 'Dosya yüklenemedi')
      setStatus('')
    }
  }

  const processFiles = async () => {
    if (!isQr && (!sessionId || !selectedFiles.length)) {
      setError('Önce dosya yükleyin.')
      return
    }
    if (isQr && !qrData.trim()) {
      setError('QR kodu için metin veya bağlantı girin.')
      return
    }

    setError('')
    setIsProcessing(true)
    setDownloads([])
    setTextOutput('')
    const form = new FormData()
    if (!isQr) form.append('session_id', sessionId)
    let endpoint = ''

    if (activeTool === 'merge' || activeTool === 'images-pdf') {
      endpoint = activeTool === 'merge' ? '/api/pdf/merge' : '/api/pdf/from-images'
      const selectedNames = files.filter((file) => selectedFiles.includes(file.id)).map((file) => file.id)
      form.append('file_names', selectedNames.join(','))
    } else if (activeTool === 'qr') {
      endpoint = '/api/qr'
      form.append('data', qrData)
    } else {
      form.append('file_name', selectedFiles[0])
      const endpoints: Partial<Record<Tool, string>> = {
        split: '/api/pdf/split',
        delete: '/api/pdf/delete-pages',
        watermark: '/api/pdf/watermark',
        'pdf-images': '/api/pdf/to-images',
        'pdf-word': '/api/pdf/to-word',
        'pdf-powerpoint': '/api/pdf/to-powerpoint',
        'pdf-excel': '/api/pdf/to-excel',
        'office-pdf': '/api/office/to-pdf',
        'ocr-text': '/api/ocr/text',
        searchable: '/api/ocr/searchable-pdf',
        'excel-csv': '/api/office/excel-to-csv',
        'csv-excel': '/api/office/csv-to-excel',
      }
      endpoint = endpoints[activeTool] || ''
      if (activeTool === 'split') form.append('ranges', ranges)
      if (activeTool === 'delete') form.append('pages', pages)
      if (activeTool === 'watermark') form.append('text', watermark)
      if (activeTool === 'pdf-images') form.append('image_format', imageFormat)
      if (activeTool === 'ocr-text' || activeTool === 'searchable') form.append('language', language)
      if (activeTool === 'ocr-text') form.append('page_based', String(pageBased))
      if (activeTool === 'excel-csv') form.append('sheet_name', sheetName)
    }

    try {
      setStatus('İşlem yapılıyor...')
      const response = await fetch(`${API_URL}${endpoint}`, { method: 'POST', body: form })
      if (!response.ok) {
        const body = await response.json()
        throw new Error(body.detail || 'İşlem tamamlanamadı')
      }
      const data = await response.json()
      if (activeTool === 'ocr-text') {
        setTextOutput(Array.isArray(data.text) ? data.text.join('\n\n') : data.text)
      } else {
        if (data.session_id) setSessionId(data.session_id)
        const results = data.files
          ? data.files.map((file: { name: string; download_url: string }) => ({ name: file.name, url: `${API_URL}${file.download_url}` }))
          : [{ name: data.name, url: `${API_URL}${data.download_url}` }]
        setDownloads(results)
      }
      setStatus('İşlem tamamlandı')
    } catch (processError) {
      setError(processError instanceof Error ? processError.message : 'İşlem tamamlanamadı')
      setStatus('')
    } finally {
      setIsProcessing(false)
    }
  }

  const resetFiles = () => {
    setFiles([])
    setSelectedFiles([])
    setSessionId('')
    setDownloads([])
    setTextOutput('')
    setStatus('')
    setError('')
    if (inputRef.current) inputRef.current.value = ''
  }

  const selectTool = (id: Tool) => {
    setActiveTool(id)
    setDownloads([])
    setTextOutput('')
    setError('')
    if (id === 'qr') resetFiles()
  }

  const toggleFile = (id: string) => {
    setSelectedFiles((current) => current.includes(id) ? current.filter((item) => item !== id) : [...current, id])
  }

  return (
    <div className="app-shell">
      <header className="topbar">
        <button className="brand" type="button" onClick={() => window.scrollTo({ top: 0 })}>
          <span className="brand-mark">E</span><span>EDAPDF</span>
        </button>
        <div className="header-actions">
          <span className="product-label">PDF WORKSPACE</span>
          <button className="avatar" type="button" aria-label="Kullanıcı">D</button>
        </div>
      </header>

      <main>
        <section className="hero-section">
          <p className="eyebrow">Tüm PDF araçları tek yerde</p>
          <h1>Belgelerin, daha akıllı.</h1>
          <p className="hero-copy">PDF dönüştür, düzenle ve OCR ile metne çevir.</p>
        </section>

        <section className="workspace">
          <aside className="tool-panel">
            <div className="panel-heading"><span>ARAÇLAR</span><span className="panel-count">{tools.length}</span></div>
            <div className="tool-list">
              {tools.map((item) => (
                <button key={item.id} type="button" className={`tool-item ${activeTool === item.id ? 'active' : ''}`} onClick={() => selectTool(item.id)}>
                  <span className="tool-icon">{item.icon}</span>
                  <span><strong>{item.title}</strong><small>{item.description}</small></span>
                </button>
              ))}
            </div>
          </aside>

          <section className="editor-panel">
            <div className="editor-heading">
              <div><p className="section-kicker">ÇALIŞMA ALANI</p><h2>{tool.title}</h2></div>
              <div className="heading-actions">
                {status && <span className="status-pill">{status}</span>}
                {files.length > 0 && <button className="reset-button" type="button" onClick={resetFiles}>Dosyaları temizle</button>}
              </div>
            </div>

            {isQr ? (
              <div className="qr-workspace">
                <div className="option-card">
                  <h3>QR kod içeriği</h3>
                  <label>Metin veya bağlantı<textarea value={qrData} onChange={(event) => setQrData(event.target.value)} placeholder="https://ornek.com" rows={4} /></label>
                  <button type="button" className="process-button" disabled={isProcessing} onClick={processFiles}>{isProcessing ? 'Oluşturuluyor...' : 'QR Kod Oluştur'}</button>
                </div>
                {downloads.length > 0 && <div className="download-card"><h3>QR kodun hazır</h3>{downloads.map((item) => <a key={item.url} href={item.url} download={item.name}><span>{item.name}</span><span>İndir ↓</span></a>)}</div>}
              </div>
            ) : !files.length ? (
              <div className={`dropzone ${isDragging ? 'dragging' : ''}`}
                onDragEnter={(event) => { event.preventDefault(); setIsDragging(true) }}
                onDragOver={(event) => event.preventDefault()}
                onDragLeave={() => setIsDragging(false)}
                onDrop={(event) => { event.preventDefault(); setIsDragging(false); uploadFiles(event.dataTransfer.files) }}
                onClick={() => inputRef.current?.click()}>
                <input ref={inputRef} type="file" accept={tool.accept} multiple={multiple} onClick={(event) => event.stopPropagation()} onChange={(event) => { uploadFiles(event.target.files); event.currentTarget.value = '' }} hidden />
                <div className="upload-icon">↑</div>
                <h3>Dosyanı buraya bırak</h3><p>veya bilgisayarından seç</p>
                <button type="button" className="primary-button" onClick={(event) => { event.stopPropagation(); inputRef.current?.click() }}>Dosya Seç</button>
                <small>Dosya başına en fazla 50 MB</small>
              </div>
            ) : (
              <div className="files-layout">
                <div className="file-column">
                  <div className="column-heading">
                    <span>Dosyalar</span>
                    <button type="button" onClick={() => inputRef.current?.click()}>+ Dosya ekle</button>
                    <input ref={inputRef} type="file" accept={tool.accept} multiple={multiple} onClick={(event) => event.stopPropagation()} onChange={(event) => { uploadFiles(event.target.files); event.currentTarget.value = '' }} hidden />
                  </div>
                  <div className="file-list">
                    {files.map((file) => (
                      <label className="file-row" key={file.id}>
                        {multiple
                          ? <input type="checkbox" checked={selectedFiles.includes(file.id)} onChange={() => toggleFile(file.id)} />
                          : <input type="radio" name="selected-file" checked={selectedFiles[0] === file.id} onChange={() => setSelectedFiles([file.id])} />}
                        <span className="pdf-badge">{file.name.split('.').pop()?.toUpperCase()}</span>
                        <span className="file-meta"><strong>{file.name}</strong><small>{formatBytes(file.size)}</small></span>
                      </label>
                    ))}
                  </div>
                </div>

                <div className="options-column">
                  <div className="option-card">
                    <h3>İşlem ayarları</h3>
                    {activeTool === 'split' && <label>Sayfa aralığı<input value={ranges} onChange={(event) => setRanges(event.target.value)} placeholder="1-3, 5-8" /><small>Örnek: 1-3, 5-8</small></label>}
                    {activeTool === 'delete' && <label>Silinecek sayfalar<input value={pages} onChange={(event) => setPages(event.target.value)} placeholder="2, 4, 7" /><small>Örnek: 2, 4, 7</small></label>}
                    {activeTool === 'watermark' && <label>Filigran metni<input value={watermark} onChange={(event) => setWatermark(event.target.value)} placeholder="DRAFT" /></label>}
                    {activeTool === 'pdf-images' && <label>Görsel biçimi<select value={imageFormat} onChange={(event) => setImageFormat(event.target.value)}><option value="png">PNG</option><option value="jpg">JPG</option></select></label>}
                    {(activeTool === 'ocr-text' || activeTool === 'searchable') && <label>OCR dili<select value={language} onChange={(event) => setLanguage(event.target.value)}><option value="tur+eng">Türkçe + İngilizce</option><option value="tur">Türkçe</option><option value="eng">İngilizce</option></select></label>}
                    {activeTool === 'ocr-text' && <label className="check-option"><input type="checkbox" checked={pageBased} onChange={(event) => setPageBased(event.target.checked)} />Sayfa metinlerini ayrı göster</label>}
                    {activeTool === 'excel-csv' && <label>Sayfa adı (isteğe bağlı)<input value={sheetName} onChange={(event) => setSheetName(event.target.value)} placeholder="İlk sayfa" /></label>}
                    {activeTool === 'merge' && <p className="option-note">Seçili dosyalar, yükleme sırasıyla birleştirilir.</p>}
                    {activeTool === 'images-pdf' && <p className="option-note">Seçili görseller, yükleme sırasıyla PDF sayfaları olur.</p>}
                    <button type="button" className="process-button" disabled={isProcessing} onClick={processFiles}>{isProcessing ? 'İşleniyor...' : 'İşlemi başlat'}</button>
                  </div>
                  {downloads.length > 0 && <div className="download-card"><h3>Hazır dosyalar</h3>{downloads.map((item) => <a key={item.url} href={item.url} download={item.name}><span>{item.name}</span><span>İndir ↓</span></a>)}</div>}
                </div>
              </div>
            )}
            {textOutput && <div className="text-result"><h3>Tanımlanan metin</h3><textarea readOnly value={textOutput} rows={12} /><button type="button" className="copy-button" onClick={() => navigator.clipboard.writeText(textOutput)}>Metni kopyala</button></div>}
            {error && <div className="error-banner">{error}</div>}
          </section>
        </section>
      </main>
    </div>
  )
}

export default App
