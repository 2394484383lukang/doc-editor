import ExcelJS from 'exceljs'
import * as XLSX from 'xlsx'
import type {
  ExcelCellData,
  ExcelCellStyle,
  ExcelSheetData,
  ExcelWorkbookData,
  ExportPermissions,
} from '../types'
import { generateId } from '../storage/db'
import {
  applyXlsxWorkbookProtection,
  encryptOoxmlAgile,
  generateRandomLockPassword,
} from './ooxmlCrypto'

export const MIN_ROWS = 40
export const MIN_COLS = 16
export const DEFAULT_COL_WIDTH = 120

export function cellKey(row: number, col: number): string {
  return `${row}:${col}`
}

export function colIndexToLetter(index: number): string {
  let n = index
  let result = ''
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result
    n = Math.floor(n / 26) - 1
  }
  return result
}

export function letterToColIndex(letters: string): number {
  let result = 0
  const upper = letters.toUpperCase()
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64)
  }
  return result - 1
}

export function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = ref.trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/)
  if (!m) return null
  return {
    col: letterToColIndex(m[1]),
    row: Number(m[2]) - 1,
  }
}

function expandRange(
  startRef: string,
  endRef: string,
  cells: Record<string, ExcelCellData>,
  visited: Set<string>,
): number[] {
  const start = parseCellRef(startRef)
  const end = parseCellRef(endRef)
  if (!start || !end) return []
  const r1 = Math.min(start.row, end.row)
  const r2 = Math.max(start.row, end.row)
  const c1 = Math.min(start.col, end.col)
  const c2 = Math.max(start.col, end.col)
  const nums: number[] = []
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const k = cellKey(r, c)
      const val = evaluateCellDisplayValue(r, c, cells, visited)
      if (val !== '' && !Number.isNaN(Number(val))) {
        nums.push(Number(val))
      }
    }
  }
  return nums
}

export function evaluateCellDisplayValue(
  row: number,
  col: number,
  cells: Record<string, ExcelCellData>,
  visited: Set<string> = new Set(),
): string {
  const k = cellKey(row, col)
  const raw = cells[k]?.value ?? ''
  if (!raw.startsWith('=')) return raw

  if (visited.has(k)) return '#CYCLE!'
  const nextVisited = new Set(visited)
  nextVisited.add(k)

  try {
    let expr = raw.slice(1).trim()
    if (!expr) return ''

    // Resolve common spreadsheet functions: SUM, AVERAGE/AVG, COUNT, MIN, MAX
    expr = expr.replace(
      /\b(SUM|AVERAGE|AVG|COUNT|MIN|MAX)\s*\(([^()]*)\)/gi,
      (_match, fnName: string, argStr: string) => {
        const fn = fnName.toUpperCase()
        const values: number[] = []
        const parts = argStr.split(',').map((s) => s.trim()).filter(Boolean)
        for (const p of parts) {
          if (p.includes(':')) {
            const [s, e] = p.split(':')
            values.push(...expandRange(s, e, cells, nextVisited))
          } else {
            const ref = parseCellRef(p)
            if (ref) {
              const v = evaluateCellDisplayValue(ref.row, ref.col, cells, nextVisited)
              if (v !== '' && !Number.isNaN(Number(v))) values.push(Number(v))
            } else if (!Number.isNaN(Number(p))) {
              values.push(Number(p))
            }
          }
        }
        if (fn === 'COUNT') return String(values.length)
        if (values.length === 0) return '0'
        if (fn === 'SUM') return String(values.reduce((a, b) => a + b, 0))
        if (fn === 'AVERAGE' || fn === 'AVG') {
          return String(values.reduce((a, b) => a + b, 0) / values.length)
        }
        if (fn === 'MIN') return String(Math.min(...values))
        if (fn === 'MAX') return String(Math.max(...values))
        return '0'
      },
    )

    // Replace standalone cell references like A1, B12
    expr = expr.replace(/\$?[A-Za-z]+\$?\d+/g, (ref) => {
      const parsed = parseCellRef(ref)
      if (!parsed) return '0'
      const v = evaluateCellDisplayValue(parsed.row, parsed.col, cells, nextVisited)
      if (v === '') return '0'
      return Number.isNaN(Number(v)) ? '0' : String(Number(v))
    })

    // Only allow safe arithmetic tokens
    if (!/^[\d+\-*/().\s%]+$/.test(expr)) {
      return '#ERR!'
    }

    const result = Function(`"use strict"; return (${expr})`)() as number
    if (typeof result !== 'number' || !Number.isFinite(result)) return '#ERR!'
    return Number.isInteger(result) ? String(result) : String(Number(result.toFixed(4)))
  } catch {
    return '#ERR!'
  }
}

function argbToHex(argb?: string): string | undefined {
  if (!argb || typeof argb !== 'string') return undefined
  const clean = argb.replace(/^#/, '')
  if (clean.length === 8) return `#${clean.slice(2).toUpperCase()}`
  if (clean.length === 6) return `#${clean.toUpperCase()}`
  return undefined
}

function hexToArgb(hex?: string): string | undefined {
  if (!hex) return undefined
  const clean = hex.replace(/^#/, '').toUpperCase()
  if (clean.length === 6) return `FF${clean}`
  return undefined
}

function extractExcelJsCellText(cell: ExcelJS.Cell): string {
  const val = cell.value
  if (val === null || val === undefined) return ''
  if (typeof val === 'object') {
    if ('formula' in val && val.formula) {
      return `=${val.formula}`
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text).join('')
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text
    }
    if (val instanceof Date) {
      return val.toISOString().slice(0, 10)
    }
    if ('result' in val && val.result !== undefined) {
      return String(val.result)
    }
  }
  return String(val)
}

export async function parseExcelFile(
  arrayBuffer: ArrayBuffer,
  filename: string,
): Promise<ExcelWorkbookData> {
  const lower = filename.toLowerCase()

  // Prefer ExcelJS for .xlsx so styles & formulas are preserved
  if (lower.endsWith('.xlsx')) {
    try {
      const wb = new ExcelJS.Workbook()
      await wb.xlsx.load(arrayBuffer)
      const sheets: ExcelSheetData[] = []

      wb.eachSheet((ws) => {
        const cells: Record<string, ExcelCellData> = {}
        const colWidths: Record<number, number> = {}
        let maxRow = MIN_ROWS
        let maxCol = MIN_COLS

        ws.columns?.forEach((col, idx) => {
          if (col?.width) {
            colWidths[idx] = Math.max(60, Math.min(360, Math.round(col.width * 8.5)))
          }
        })

        ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
          const r = rowNumber - 1
          if (r + 10 > maxRow) maxRow = r + 10
          row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
            const c = colNumber - 1
            if (c + 5 > maxCol) maxCol = c + 5

            const value = extractExcelJsCellText(cell)
            const style: ExcelCellStyle = {}

            if (cell.font?.bold) style.bold = true
            if (cell.font?.italic) style.italic = true
            if (cell.font?.underline) style.underline = true
            if (cell.font?.size) style.fontSize = cell.font.size
            const fontColor = argbToHex(cell.font?.color?.argb)
            if (fontColor && fontColor !== '#000000') style.color = fontColor

            if (cell.fill && cell.fill.type === 'pattern' && cell.fill.pattern === 'solid') {
              const bg = argbToHex(cell.fill.fgColor?.argb)
              if (bg && bg !== '#FFFFFF' && bg !== '#000000') {
                style.bgColor = bg
              }
            }

            if (cell.alignment?.horizontal === 'center') style.align = 'center'
            else if (cell.alignment?.horizontal === 'right') style.align = 'right'
            else if (cell.alignment?.horizontal === 'left') style.align = 'left'

            cells[cellKey(r, c)] = {
              value,
              style: Object.keys(style).length > 0 ? style : undefined,
            }
          })
        })

        sheets.push({
          id: generateId('sheet'),
          name: ws.name || `Sheet${sheets.length + 1}`,
          rows: maxRow,
          cols: maxCol,
          colWidths,
          cells,
        })
      })

      if (sheets.length > 0) {
        return { activeSheetIndex: 0, sheets }
      }
    } catch {
      // Fallback to SheetJS below
    }
  }

  // Fallback for .xls, .csv, or unusual .xlsx
  const wb = XLSX.read(arrayBuffer, { type: 'array' })
  const sheets: ExcelSheetData[] = wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName]
    const cells: Record<string, ExcelCellData> = {}
    const colWidths: Record<number, number> = {}
    const ref = ws['!ref']
    let maxRow = MIN_ROWS
    let maxCol = MIN_COLS

    if (ws['!cols']) {
      ws['!cols'].forEach((col, idx) => {
        if (col?.wpx) colWidths[idx] = Math.max(60, Math.min(360, col.wpx))
        else if (col?.wch) colWidths[idx] = Math.max(60, Math.min(360, Math.round(col.wch * 8.5)))
      })
    }

    if (ref) {
      const range = XLSX.utils.decode_range(ref)
      maxRow = Math.max(MIN_ROWS, range.e.r + 12)
      maxCol = Math.max(MIN_COLS, range.e.c + 6)
      for (let r = range.s.r; r <= range.e.r; r++) {
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = XLSX.utils.encode_cell({ r, c })
          const cell = ws[addr]
          if (!cell) continue
          const value = cell.f ? `=${cell.f}` : cell.v !== undefined ? String(cell.v) : ''
          if (value !== '') {
            cells[cellKey(r, c)] = { value }
          }
        }
      }
    }

    return {
      id: generateId('sheet'),
      name: sheetName,
      rows: maxRow,
      cols: maxCol,
      colWidths,
      cells,
    }
  })

  return {
    activeSheetIndex: 0,
    sheets: sheets.length > 0 ? sheets : [createEmptySheet('Sheet1')],
  }
}

export function createEmptySheet(name = 'Sheet1'): ExcelSheetData {
  return {
    id: generateId('sheet'),
    name,
    rows: MIN_ROWS,
    cols: MIN_COLS,
    colWidths: {},
    cells: {},
  }
}

export async function exportExcelToXlsxBlob(
  workbook: ExcelWorkbookData,
  permissions?: ExportPermissions,
): Promise<Blob> {
  const wb = new ExcelJS.Workbook()
  wb.created = new Date()
  wb.modified = new Date()

  const isReadOnly = permissions?.writeMode === 'readonly'
  const effectiveWritePwd = isReadOnly
    ? permissions.writePassword.trim() || generateRandomLockPassword()
    : ''

  for (const sheet of workbook.sheets) {
    const ws = wb.addWorksheet(sheet.name.slice(0, 31) || 'Sheet')

    // Apply column widths
    for (let c = 0; c < sheet.cols; c++) {
      const px = sheet.colWidths[c]
      if (px) {
        ws.getColumn(c + 1).width = Math.max(8, Math.round(px / 8))
      }
    }

    // Write populated cells
    for (const [k, cellData] of Object.entries(sheet.cells)) {
      if (!cellData.value && !cellData.style) continue
      const [rStr, cStr] = k.split(':')
      const r = Number(rStr)
      const c = Number(cStr)
      const cell = ws.getCell(r + 1, c + 1)

      if (cellData.value.startsWith('=')) {
        const evalStr = evaluateCellDisplayValue(r, c, sheet.cells)
        const numVal = Number(evalStr)
        cell.value = {
          formula: cellData.value.slice(1),
          result: evalStr !== '' && !Number.isNaN(numVal) ? numVal : evalStr,
        }
      } else if (
        cellData.value !== '' &&
        !Number.isNaN(Number(cellData.value)) &&
        cellData.value.trim() !== ''
      ) {
        cell.value = Number(cellData.value)
      } else {
        cell.value = cellData.value
      }

      if (cellData.style) {
        const st = cellData.style
        cell.font = {
          bold: st.bold,
          italic: st.italic,
          underline: st.underline,
          size: st.fontSize || 11,
          color: st.color ? { argb: hexToArgb(st.color) } : undefined,
        }
        if (st.bgColor) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: hexToArgb(st.bgColor) },
          }
        }
        if (st.align) {
          cell.alignment = { horizontal: st.align, vertical: 'middle' }
        }
      }
    }

    // Protect every worksheet against edits when read-only write mode is enabled
    if (isReadOnly) {
      await ws.protect(effectiveWritePwd, {
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: false,
        formatColumns: false,
        formatRows: false,
        insertColumns: false,
        insertRows: false,
        deleteColumns: false,
        deleteRows: false,
        sort: false,
        autoFilter: false,
        pivotTables: false,
      })
    }
  }

  const rawBuffer = await wb.xlsx.writeBuffer()
  let buffer: ArrayBuffer =
    rawBuffer instanceof ArrayBuffer
      ? rawBuffer
      : (rawBuffer as Uint8Array).buffer.slice(
          (rawBuffer as Uint8Array).byteOffset,
          (rawBuffer as Uint8Array).byteOffset + (rawBuffer as Uint8Array).byteLength,
        ) as ArrayBuffer

  if (isReadOnly) {
    buffer = await applyXlsxWorkbookProtection(buffer, effectiveWritePwd)
  }
  if (permissions?.readMode === 'password' && permissions.readPassword.trim()) {
    buffer = await encryptOoxmlAgile(buffer, permissions.readPassword.trim())
  }

  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}

export function exportSheetToCsvBlob(sheet: ExcelSheetData): Blob {
  let maxR = 0
  let maxC = 0
  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (!cell.value) continue
    const [r, c] = k.split(':').map(Number)
    if (r > maxR) maxR = r
    if (c > maxC) maxC = c
  }

  const lines: string[] = []
  for (let r = 0; r <= maxR; r++) {
    const rowVals: string[] = []
    for (let c = 0; c <= maxC; c++) {
      const val = evaluateCellDisplayValue(r, c, sheet.cells)
      const escaped = /[",\n\r]/.test(val) ? `"${val.replace(/"/g, '""')}"` : val
      rowVals.push(escaped)
    }
    lines.push(rowVals.join(','))
  }

  return new Blob(['\uFEFF' + lines.join('\r\n')], {
    type: 'text/csv;charset=utf-8',
  })
}
