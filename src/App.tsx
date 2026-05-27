import { useState, useRef, useCallback, useEffect } from 'react'
import { renderAsync } from 'docx-preview'
import XlsxViewer from './XlsxViewer'
import './App.css'

type ViewState = 'empty' | 'loading' | 'viewing' | 'error'
type FileType = 'docx' | 'xlsx' | null

interface FileData {
  name: string
  size: number
  type: FileType
}

const SUPPORTED_EXTENSIONS = ['.docx', '.xlsx', '.xls']
const ACCEPT_STRING = '.docx,.xlsx,.xls,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel'

function getFileType(filename: string): FileType {
  const lower = filename.toLowerCase()
  if (lower.endsWith('.docx')) return 'docx'
  if (lower.endsWith('.xlsx') || lower.endsWith('.xls')) return 'xlsx'
  return null
}

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} Б`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} КБ`
  return `${(bytes / (1024 * 1024)).toFixed(1)} МБ`
}

function App() {
  const [viewState, setViewState] = useState<ViewState>('empty')
  const [fileData, setFileData] = useState<FileData | null>(null)
  const [errorMessage, setErrorMessage] = useState('')
  const [zoom, setZoom] = useState(100)
  const [isDragOver, setIsDragOver] = useState(false)
  const [pendingBuffer, setPendingBuffer] = useState<ArrayBuffer | null>(null)
  const [xlsxBuffer, setXlsxBuffer] = useState<ArrayBuffer | null>(null)

  const fileInputRef = useRef<HTMLInputElement>(null)
  const documentRef = useRef<HTMLDivElement>(null)

  // Render DOCX document when buffer and ref are ready
  useEffect(() => {
    if (!pendingBuffer || !documentRef.current || fileData?.type !== 'docx') return

    const container = documentRef.current
    container.innerHTML = ''

    renderAsync(pendingBuffer, container, undefined, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      ignoreLastRenderedPageBreak: false,
      experimental: false,
      trimXmlDeclaration: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
    })
      .then(() => {
        setViewState('viewing')
        setPendingBuffer(null)
      })
      .catch((err) => {
        console.error('Error rendering DOCX:', err)
        setViewState('error')
        setErrorMessage(
          err instanceof Error
            ? `Ошибка обработки файла: ${err.message}`
            : 'Не удалось отобразить документ. Убедитесь, что файл не повреждён.'
        )
        setPendingBuffer(null)
      })
  }, [pendingBuffer, fileData?.type])

  const processFile = useCallback(async (file: File) => {
    const type = getFileType(file.name)
    if (!type) {
      setViewState('error')
      setErrorMessage(`Неподдерживаемый формат файла. Поддерживаются: ${SUPPORTED_EXTENSIONS.join(', ')}`)
      return
    }

    setViewState('loading')
    setFileData({ name: file.name, size: file.size, type })
    setXlsxBuffer(null)

    try {
      const buffer = await file.arrayBuffer()
      if (type === 'docx') {
        setPendingBuffer(buffer)
      } else {
        setXlsxBuffer(buffer)
      }
    } catch (err) {
      console.error('Error reading file:', err)
      setViewState('error')
      setErrorMessage('Не удалось прочитать файл.')
    }
  }, [])

  const handleFileSelect = () => {
    fileInputRef.current?.click()
  }

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    if (file) processFile(file)
    e.target.value = ''
  }

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault()
    e.stopPropagation()
    setIsDragOver(true)
  }

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault()
    e.stopPropagation()
    setIsDragOver(false)
  }

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault()
    e.stopPropagation()
    setIsDragOver(false)

    const file = e.dataTransfer.files[0]
    if (file) processFile(file)
  }

  const handleZoomIn = () => setZoom((z) => Math.min(z + 10, 200))
  const handleZoomOut = () => setZoom((z) => Math.max(z - 10, 50))
  const handleZoomReset = () => setZoom(100)

  const handleClose = () => {
    setViewState('empty')
    setFileData(null)
    setErrorMessage('')
    setZoom(100)
    setPendingBuffer(null)
    setXlsxBuffer(null)
    if (documentRef.current) documentRef.current.innerHTML = ''
  }

  const handleXlsxReady = useCallback(() => {
    setViewState('viewing')
  }, [])

  const handleXlsxError = useCallback((message: string) => {
    setViewState('error')
    setErrorMessage(message)
    setXlsxBuffer(null)
  }, [])

  const showDocumentArea = viewState === 'viewing' || viewState === 'loading'
  const isXlsx = fileData?.type === 'xlsx'
  const isDocx = fileData?.type === 'docx'

  // File icon based on type
  const fileIconColor = isXlsx
    ? { bg: 'rgba(52, 211, 153, 0.15)', color: '#34d399' }
    : { bg: 'rgba(59, 130, 246, 0.15)', color: '#60a5fa' }

  return (
    <div className="app">
      {/* Hidden file input */}
      <input
        ref={fileInputRef}
        type="file"
        accept={ACCEPT_STRING}
        onChange={handleFileChange}
        style={{ display: 'none' }}
        id="file-input"
      />

      {/* Header */}
      <header className="header">
        <div className="header-brand">
          <div className="header-logo">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z" />
              <polyline points="14 2 14 8 20 8" />
              <line x1="16" y1="13" x2="8" y2="13" />
              <line x1="16" y1="17" x2="8" y2="17" />
              <polyline points="10 9 9 9 8 9" />
            </svg>
          </div>
          <div>
            <div className="header-title">Doc Viewer</div>
            <div className="header-subtitle">Просмотр документов</div>
          </div>
        </div>

        <div className="header-actions">
          <button
            id="open-file-btn"
            className="btn btn-primary"
            onClick={handleFileSelect}
          >
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
              <polyline points="17 8 12 3 7 8" />
              <line x1="12" y1="3" x2="12" y2="15" />
            </svg>
            Открыть файл
          </button>
        </div>
      </header>

      {/* Main Content */}
      <main className="main">
        {/* Empty State */}
        {viewState === 'empty' && (
          <div className="empty-state">
            <div className="empty-state-icon">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z" />
                <polyline points="14 2 14 8 20 8" />
                <line x1="16" y1="13" x2="8" y2="13" />
                <line x1="16" y1="17" x2="8" y2="17" />
                <polyline points="10 9 9 9 8 9" />
              </svg>
            </div>
            <h1 className="empty-state-title">Просмотр документов</h1>
            <p className="empty-state-description">
              Откройте файл Word (.docx) или Excel (.xlsx), чтобы просмотреть его содержимое прямо в браузере.
              Перетащите файл в зону ниже или нажмите кнопку.
            </p>

            <div
              className={`drop-zone ${isDragOver ? 'drag-over' : ''}`}
              onClick={handleFileSelect}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
              id="drop-zone"
            >
              <svg className="drop-zone-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
                <polyline points="17 8 12 3 7 8" />
                <line x1="12" y1="3" x2="12" y2="15" />
              </svg>
              <p className="drop-zone-text">
                Перетащите файл сюда или <strong>нажмите для выбора</strong>
              </p>
              <p className="drop-zone-hint">Поддерживаются форматы .docx и .xlsx</p>
            </div>
          </div>
        )}

        {/* Error State */}
        {viewState === 'error' && (
          <div className="error-container">
            <div className="error-icon">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <circle cx="12" cy="12" r="10" />
                <line x1="12" y1="8" x2="12" y2="12" />
                <line x1="12" y1="16" x2="12.01" y2="16" />
              </svg>
            </div>
            <h2 className="error-title">Не удалось открыть файл</h2>
            <p className="error-message">{errorMessage}</p>
            <div style={{ display: 'flex', gap: 'var(--space-3)', marginTop: 'var(--space-4)' }}>
              <button className="btn btn-primary" onClick={handleFileSelect}>
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                  <polyline points="23 4 23 10 17 10" />
                  <path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10" />
                </svg>
                Попробовать другой файл
              </button>
              <button className="btn btn-secondary" onClick={handleClose}>
                Назад
              </button>
            </div>
          </div>
        )}

        {/* Document Viewer Area */}
        {showDocumentArea && (
          <div className="viewer-container">
            {/* Toolbar */}
            <div className="toolbar">
              <div className="toolbar-left">
                <div className="file-info">
                  <div className="file-icon" style={{ background: fileIconColor.bg, color: fileIconColor.color }}>
                    {isXlsx ? (
                      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                        <rect x="3" y="3" width="18" height="18" rx="2" />
                        <line x1="3" y1="9" x2="21" y2="9" />
                        <line x1="3" y1="15" x2="21" y2="15" />
                        <line x1="9" y1="3" x2="9" y2="21" />
                        <line x1="15" y1="3" x2="15" y2="21" />
                      </svg>
                    ) : (
                      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                        <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z" />
                        <polyline points="14 2 14 8 20 8" />
                      </svg>
                    )}
                  </div>
                  <div>
                    <div className="file-name" title={fileData?.name}>
                      {fileData?.name}
                    </div>
                    <div className="file-size">
                      {fileData ? formatFileSize(fileData.size) : ''}
                    </div>
                  </div>
                </div>
              </div>

              <div className="toolbar-right">
                {isDocx && (
                  <div className="zoom-controls">
                    <button
                      className="zoom-btn"
                      onClick={handleZoomOut}
                      title="Уменьшить"
                      id="zoom-out-btn"
                    >
                      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <line x1="5" y1="12" x2="19" y2="12" />
                      </svg>
                    </button>
                    <button
                      className="zoom-level"
                      onClick={handleZoomReset}
                      title="Сбросить масштаб"
                      style={{ background: 'none', border: 'none', cursor: 'pointer', fontFamily: 'inherit' }}
                    >
                      {zoom}%
                    </button>
                    <button
                      className="zoom-btn"
                      onClick={handleZoomIn}
                      title="Увеличить"
                      id="zoom-in-btn"
                    >
                      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <line x1="12" y1="5" x2="12" y2="19" />
                        <line x1="5" y1="12" x2="19" y2="12" />
                      </svg>
                    </button>
                  </div>
                )}

                <button
                  className="btn btn-ghost"
                  onClick={handleClose}
                  title="Закрыть документ"
                  id="close-btn"
                >
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" style={{ width: 20, height: 20 }}>
                    <line x1="18" y1="6" x2="6" y2="18" />
                    <line x1="6" y1="6" x2="18" y2="18" />
                  </svg>
                </button>
              </div>
            </div>

            {/* Content area */}
            <div className={`document-wrapper ${isXlsx ? 'xlsx-mode' : ''}`}>
              {viewState === 'loading' && (
                <div className="loading-overlay">
                  <div className="loading-spinner" />
                  <span className="loading-text">Загрузка документа...</span>
                </div>
              )}

              {/* DOCX content */}
              {isDocx && (
                <div
                  className="document-content"
                  ref={documentRef}
                  style={{
                    transform: `scale(${zoom / 100})`,
                    opacity: viewState === 'loading' ? 0 : 1,
                  }}
                />
              )}

              {/* XLSX content */}
              {isXlsx && xlsxBuffer && (
                <XlsxViewer
                  buffer={xlsxBuffer}
                  onReady={handleXlsxReady}
                  onError={handleXlsxError}
                />
              )}
            </div>
          </div>
        )}
      </main>
    </div>
  )
}

export default App
