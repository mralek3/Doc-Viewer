import { useState, useEffect } from 'react'
import * as XLSX from 'xlsx'

interface XlsxViewerProps {
  buffer: ArrayBuffer
  onError: (message: string) => void
  onReady: () => void
}

interface SheetData {
  name: string
  headers: string[]
  rows: string[][]
  merges: XLSX.Range[]
}

function XlsxViewer({ buffer, onError, onReady }: XlsxViewerProps) {
  const [sheets, setSheets] = useState<SheetData[]>([])
  const [activeSheet, setActiveSheet] = useState(0)

  useEffect(() => {
    try {
      const workbook = XLSX.read(buffer, { type: 'array' })

      const parsed: SheetData[] = workbook.SheetNames.map((name) => {
        const sheet = workbook.Sheets[name]
        const json = XLSX.utils.sheet_to_json<string[]>(sheet, {
          header: 1,
          defval: '',
          blankrows: false,
        })

        const merges = sheet['!merges'] || []

        if (json.length === 0) {
          return { name, headers: [], rows: [], merges }
        }

        const headers = (json[0] || []).map((h) => String(h))
        const rows = json.slice(1).map((row) =>
          row.map((cell) => String(cell ?? ''))
        )

        // Pad rows to match header length
        const maxCols = Math.max(headers.length, ...rows.map((r) => r.length))
        while (headers.length < maxCols) headers.push('')
        rows.forEach((row) => {
          while (row.length < maxCols) row.push('')
        })

        return { name, headers, rows, merges }
      })

      setSheets(parsed)
      setActiveSheet(0)
      onReady()
    } catch (err) {
      console.error('Error parsing XLSX:', err)
      onError(
        err instanceof Error
          ? `Ошибка обработки файла: ${err.message}`
          : 'Не удалось обработать файл Excel.'
      )
    }
  }, [buffer, onError, onReady])

  if (sheets.length === 0) return null

  const current = sheets[activeSheet]

  return (
    <div className="xlsx-viewer">
      {/* Sheet tabs */}
      {sheets.length > 1 && (
        <div className="sheet-tabs">
          {sheets.map((sheet, idx) => (
            <button
              key={sheet.name}
              className={`sheet-tab ${idx === activeSheet ? 'active' : ''}`}
              onClick={() => setActiveSheet(idx)}
            >
              {sheet.name}
            </button>
          ))}
        </div>
      )}

      {/* Table */}
      <div className="xlsx-table-wrapper">
        {current.headers.length === 0 ? (
          <div className="xlsx-empty-sheet">
            <p>Лист пуст</p>
          </div>
        ) : (
          <table className="xlsx-table">
            <thead>
              <tr>
                <th className="xlsx-row-number">#</th>
                {current.headers.map((header, i) => (
                  <th key={i}>{header}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {current.rows.map((row, rowIdx) => (
                <tr key={rowIdx}>
                  <td className="xlsx-row-number">{rowIdx + 2}</td>
                  {row.map((cell, cellIdx) => (
                    <td key={cellIdx}>{cell}</td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  )
}

export default XlsxViewer
