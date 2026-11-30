import ExcelJS from 'exceljs'
import * as XLSX from 'xlsx'
import {
  BorderStyleTypes,
  CellValueType,
  HorizontalAlign,
  LocaleType,
  VerticalAlign,
  WrapStrategy,
  type IBorderData,
  type IBorderStyleData,
  type ICellData,
  type IColumnData,
  type IRange,
  type IRowData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
} from '@univerjs/presets'
import type { ExcelWorkbookData, ExportPermissions } from '../types'
import { generateId } from '../storage/db'
import {
  applyXlsxWorkbookProtection,
  encryptOoxmlAgile,
  generateRandomLockPassword,
} from './ooxmlCrypto'

const MIN_UNIVER_ROWS = 100
const MIN_UNIVER_COLS = 26

function argbToHex(argb?: string): string | undefined {
  if (!argb || typeof argb !== 'string') return undefined
  const clean = argb.replace(/^#/, '').trim()
  if (clean.length === 8) return `#${clean.slice(2).toUpperCase()}`
  if (clean.length === 6) return `#${clean.toUpperCase()}`
  return undefined
}

function hexToArgb(hex?: string | null | void): string | undefined {
  if (!hex || typeof hex !== 'string') return undefined
  const clean = hex.replace(/^#/, '').trim().toUpperCase()
  if (clean.length === 6) return `FF${clean}`
  if (clean.length === 3) {
    const full = clean
      .split('')
      .map((c) => c + c)
      .join('')
    return `FF${full}`
  }
  return undefined
}

function parseA1Range(rangeStr: string): IRange | null {
  try {
    const decoded = XLSX.utils.decode_range(rangeStr)
    return {
      startRow: decoded.s.r,
      startColumn: decoded.s.c,
      endRow: decoded.e.r,
      endColumn: decoded.e.c,
    }
  } catch {
    return null
  }
}

function excelJsBorderToUniver(
  edge?: Partial<ExcelJS.Border>,
): IBorderStyleData | undefined {
  if (!edge || !edge.style) return undefined
  const map: Record<string, BorderStyleTypes> = {
    thin: BorderStyleTypes.THIN,
    hair: BorderStyleTypes.HAIR,
    dotted: BorderStyleTypes.DOTTED,
    dashed: BorderStyleTypes.DASHED,
    dashDot: BorderStyleTypes.DASH_DOT,
    dashDotDot: BorderStyleTypes.DASH_DOT_DOT,
    double: BorderStyleTypes.DOUBLE,
    medium: BorderStyleTypes.MEDIUM,
    mediumDashed: BorderStyleTypes.MEDIUM_DASHED,
    mediumDashDot: BorderStyleTypes.MEDIUM_DASH_DOT,
    mediumDashDotDot: BorderStyleTypes.MEDIUM_DASH_DOT_DOT,
    slantDashDot: BorderStyleTypes.SLANT_DASH_DOT,
    thick: BorderStyleTypes.THICK,
  }
  const s = map[edge.style] ?? BorderStyleTypes.THIN
  const rgb = argbToHex(edge.color?.argb) || '#000000'
  return { s, cl: { rgb } }
}

function univerBorderToExcelJs(
  edge?: IBorderStyleData | null | void,
): Partial<ExcelJS.Border> | undefined {
  if (!edge || !edge.s) return undefined
  const map: Partial<Record<BorderStyleTypes, ExcelJS.BorderStyle>> = {
    [BorderStyleTypes.THIN]: 'thin',
    [BorderStyleTypes.HAIR]: 'hair',
    [BorderStyleTypes.DOTTED]: 'dotted',
    [BorderStyleTypes.DASHED]: 'dashed',
    [BorderStyleTypes.DASH_DOT]: 'dashDot',
    [BorderStyleTypes.DASH_DOT_DOT]: 'dashDotDot',
    [BorderStyleTypes.DOUBLE]: 'double',
    [BorderStyleTypes.MEDIUM]: 'medium',
    [BorderStyleTypes.MEDIUM_DASHED]: 'mediumDashed',
    [BorderStyleTypes.MEDIUM_DASH_DOT]: 'mediumDashDot',
    [BorderStyleTypes.MEDIUM_DASH_DOT_DOT]: 'mediumDashDotDot',
    [BorderStyleTypes.SLANT_DASH_DOT]: 'slantDashDot',
    [BorderStyleTypes.THICK]: 'thick',
  }
  const style = map[edge.s] || 'thin'
  const argb = hexToArgb(edge.cl?.rgb) || 'FF000000'
  return { style, color: { argb } }
}

function excelJsCellToUniverCell(cell: ExcelJS.Cell): ICellData | null {
  const val = cell.value
  const cellData: ICellData = {}

  if (val !== null && val !== undefined) {
    if (typeof val === 'object') {
      if ('formula' in val && val.formula) {
        cellData.f = val.formula.startsWith('=') ? val.formula : `=${val.formula}`
        if ('result' in val && val.result !== undefined && val.result !== null) {
          if (typeof val.result === 'number') {
            cellData.v = val.result
            cellData.t = CellValueType.NUMBER
          } else if (typeof val.result === 'boolean') {
            cellData.v = val.result ? 1 : 0
            cellData.t = CellValueType.BOOLEAN
          } else if (typeof val.result === 'string') {
            cellData.v = val.result
            cellData.t = CellValueType.STRING
          }
        }
      } else if ('richText' in val && Array.isArray(val.richText)) {
        cellData.v = val.richText.map((r) => r.text).join('')
        cellData.t = CellValueType.STRING
      } else if ('text' in val && typeof val.text === 'string') {
        cellData.v = val.text
        cellData.t = CellValueType.STRING
      } else if (val instanceof Date) {
        cellData.v = val.toISOString().slice(0, 10)
        cellData.t = CellValueType.STRING
      } else if ('result' in val && val.result !== undefined && val.result !== null) {
        cellData.v = String(val.result)
        cellData.t = CellValueType.STRING
      }
    } else if (typeof val === 'number') {
      cellData.v = val
      cellData.t = CellValueType.NUMBER
    } else if (typeof val === 'boolean') {
      cellData.v = val ? 1 : 0
      cellData.t = CellValueType.BOOLEAN
    } else {
      cellData.v = String(val)
      cellData.t = CellValueType.STRING
    }
  }

  // Extract full visual style
  const s: IStyleData = {}
  if (cell.font) {
    if (cell.font.bold) s.bl = 1
    if (cell.font.italic) s.it = 1
    if (cell.font.underline) s.ul = { s: 1 }
    if (cell.font.strike) s.st = { s: 1 }
    if (cell.font.size) s.fs = cell.font.size
    if (cell.font.name) s.ff = cell.font.name
    const fc = argbToHex(cell.font.color?.argb)
    if (fc) s.cl = { rgb: fc }
  }

  if (cell.fill && cell.fill.type === 'pattern' && cell.fill.pattern === 'solid') {
    const bg = argbToHex(cell.fill.fgColor?.argb)
    if (bg && bg !== '#000000') {
      s.bg = { rgb: bg }
    }
  }

  if (cell.alignment) {
    if (cell.alignment.horizontal === 'left') s.ht = HorizontalAlign.LEFT
    else if (cell.alignment.horizontal === 'center') s.ht = HorizontalAlign.CENTER
    else if (cell.alignment.horizontal === 'right') s.ht = HorizontalAlign.RIGHT
    else if (cell.alignment.horizontal === 'justify') s.ht = HorizontalAlign.JUSTIFIED

    if (cell.alignment.vertical === 'top') s.vt = VerticalAlign.TOP
    else if (cell.alignment.vertical === 'middle') s.vt = VerticalAlign.MIDDLE
    else if (cell.alignment.vertical === 'bottom') s.vt = VerticalAlign.BOTTOM

    if (cell.alignment.wrapText) s.tb = WrapStrategy.WRAP
  }

  if (cell.border) {
    const bd: IBorderData = {}
    const t = excelJsBorderToUniver(cell.border.top)
    const b = excelJsBorderToUniver(cell.border.bottom)
    const l = excelJsBorderToUniver(cell.border.left)
    const r = excelJsBorderToUniver(cell.border.right)
    if (t) bd.t = t
    if (b) bd.b = b
    if (l) bd.l = l
    if (r) bd.r = r
    if (Object.keys(bd).length > 0) s.bd = bd
  }

  if (cell.numFmt && cell.numFmt !== 'General') {
    s.n = { pattern: cell.numFmt }
  }

  if (Object.keys(s).length > 0) {
    cellData.s = s
  }

  if (cellData.v === undefined && !cellData.f && !cellData.s) {
    return null
  }
  return cellData
}

export function createEmptyUniverWorkbook(name = '未命名表格.xlsx'): Partial<IWorkbookData> {
  const sheetId = generateId('sheet')
  return {
    id: generateId('wb'),
    name,
    appVersion: '3.0.0-alpha',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: [sheetId],
    sheets: {
      [sheetId]: {
        id: sheetId,
        name: 'Sheet1',
        rowCount: MIN_UNIVER_ROWS,
        columnCount: MIN_UNIVER_COLS,
        defaultColumnWidth: 100,
        defaultRowHeight: 26,
        cellData: {},
        rowData: {},
        columnData: {},
        mergeData: [],
      },
    },
  }
}

/**
 * Parses `.xlsx`, `.xls`, or `.csv` into full Univer `IWorkbookData`,
 * preserving formulas, rich cell styles, borders, number formats, merged cells,
 * column widths, row heights, and frozen panes.
 */
export async function parseExcelFileToUniver(
  arrayBuffer: ArrayBuffer,
  filename: string,
): Promise<Partial<IWorkbookData>> {
  const lower = filename.toLowerCase()

  if (lower.endsWith('.xlsx')) {
    try {
      const wb = new ExcelJS.Workbook()
      await wb.xlsx.load(arrayBuffer)

      const sheetOrder: string[] = []
      const sheets: Record<string, Partial<IWorksheetData>> = {}

      wb.eachSheet((ws) => {
        const sheetId = generateId('sheet')
        sheetOrder.push(sheetId)

        const cellData: Record<number, Record<number, ICellData>> = {}
        const columnData: Record<number, Partial<IColumnData>> = {}
        const rowData: Record<number, Partial<IRowData>> = {}
        const mergeData: IRange[] = []

        let maxRow = MIN_UNIVER_ROWS
        let maxCol = MIN_UNIVER_COLS

        ws.columns?.forEach((col, idx) => {
          if (col?.width) {
            columnData[idx] = {
              w: Math.max(48, Math.min(480, Math.round(col.width * 8.2))),
            }
          }
        })

        // Extract merged ranges
        const merges = (ws.model as { merges?: string[] } | undefined)?.merges || []
        for (const m of merges) {
          const parsed = parseA1Range(m)
          if (parsed) mergeData.push(parsed)
        }

        // Extract frozen panes
        let freeze: IWorksheetData['freeze'] | undefined
        const firstView = ws.views?.[0]
        if (firstView && firstView.state === 'frozen') {
          const xSplit = firstView.xSplit || 0
          const ySplit = firstView.ySplit || 0
          if (xSplit > 0 || ySplit > 0) {
            freeze = {
              xSplit,
              ySplit,
              startRow: ySplit,
              startColumn: xSplit,
            }
          }
        }

        ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
          const r = rowNumber - 1
          if (r + 30 > maxRow) maxRow = r + 30
          if (row.height) {
            rowData[r] = { h: Math.max(20, Math.min(300, Math.round(row.height * 1.333))) }
          }

          row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
            const c = colNumber - 1
            if (c + 10 > maxCol) maxCol = c + 10
            const uCell = excelJsCellToUniverCell(cell)
            if (uCell) {
              if (!cellData[r]) cellData[r] = {}
              cellData[r][c] = uCell
            }
          })
        })

        sheets[sheetId] = {
          id: sheetId,
          name: ws.name || `Sheet${sheetOrder.length}`,
          rowCount: maxRow,
          columnCount: maxCol,
          defaultColumnWidth: 100,
          defaultRowHeight: 26,
          cellData,
          columnData,
          rowData,
          mergeData,
          ...(freeze ? { freeze } : {}),
        }
      })

      if (sheetOrder.length > 0) {
        return {
          id: generateId('wb'),
          name: filename,
          appVersion: '3.0.0-alpha',
          locale: LocaleType.ZH_CN,
          styles: {},
          sheetOrder,
          sheets,
        }
      }
    } catch {
      // Fall back to SheetJS below for non-standard .xlsx
    }
  }

  // SheetJS fallback for `.xls`, `.csv`, and unusual `.xlsx`
  const wb = XLSX.read(arrayBuffer, { type: 'array' })
  const sheetOrder: string[] = []
  const sheets: Record<string, Partial<IWorksheetData>> = {}

  wb.SheetNames.forEach((sheetName) => {
    const ws = wb.Sheets[sheetName]
    const sheetId = generateId('sheet')
    sheetOrder.push(sheetId)

    const cellData: Record<number, Record<number, ICellData>> = {}
    const columnData: Record<number, Partial<IColumnData>> = {}
    const mergeData: IRange[] = []

    if (ws['!cols']) {
      ws['!cols'].forEach((col, idx) => {
        if (col?.wpx) columnData[idx] = { w: Math.max(48, Math.min(480, col.wpx)) }
        else if (col?.wch) columnData[idx] = { w: Math.max(48, Math.min(480, Math.round(col.wch * 8.2))) }
      })
    }

    if (ws['!merges']) {
      for (const m of ws['!merges']) {
        mergeData.push({
          startRow: m.s.r,
          startColumn: m.s.c,
          endRow: m.e.r,
          endColumn: m.e.c,
        })
      }
    }

    let maxRow = MIN_UNIVER_ROWS
    let maxCol = MIN_UNIVER_COLS
    const ref = ws['!ref']
    if (ref) {
      const range = XLSX.utils.decode_range(ref)
      maxRow = Math.max(MIN_UNIVER_ROWS, range.e.r + 30)
      maxCol = Math.max(MIN_UNIVER_COLS, range.e.c + 10)
      for (let r = range.s.r; r <= range.e.r; r++) {
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = XLSX.utils.encode_cell({ r, c })
          const cell = ws[addr]
          if (!cell) continue
          const uCell: ICellData = {}
          if (cell.f) {
            uCell.f = cell.f.startsWith('=') ? cell.f : `=${cell.f}`
          }
          if (cell.v !== undefined && cell.v !== null) {
            if (typeof cell.v === 'number') {
              uCell.v = cell.v
              uCell.t = CellValueType.NUMBER
            } else if (typeof cell.v === 'boolean') {
              uCell.v = cell.v ? 1 : 0
              uCell.t = CellValueType.BOOLEAN
            } else {
              uCell.v = String(cell.v)
              uCell.t = CellValueType.STRING
            }
          }
          if (uCell.v !== undefined || uCell.f) {
            if (!cellData[r]) cellData[r] = {}
            cellData[r][c] = uCell
          }
        }
      }
    }

    sheets[sheetId] = {
      id: sheetId,
      name: sheetName,
      rowCount: maxRow,
      columnCount: maxCol,
      defaultColumnWidth: 100,
      defaultRowHeight: 26,
      cellData,
      columnData,
      rowData: {},
      mergeData,
    }
  })

  if (sheetOrder.length === 0) {
    return createEmptyUniverWorkbook(filename)
  }

  return {
    id: generateId('wb'),
    name: filename,
    appVersion: '3.0.0-alpha',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder,
    sheets,
  }
}

/**
 * Seamlessly migrates any legacy IndexedDB `ExcelWorkbookData` draft into Univer `IWorkbookData`.
 */
export function legacyExcelToUniver(
  legacy: ExcelWorkbookData,
  name = '未命名表格.xlsx',
): Partial<IWorkbookData> {
  const sheetOrder: string[] = []
  const sheets: Record<string, Partial<IWorksheetData>> = {}

  for (const s of legacy.sheets) {
    const sheetId = s.id || generateId('sheet')
    sheetOrder.push(sheetId)

    const cellData: Record<number, Record<number, ICellData>> = {}
    const columnData: Record<number, Partial<IColumnData>> = {}

    for (const [cStr, w] of Object.entries(s.colWidths || {})) {
      columnData[Number(cStr)] = { w }
    }

    for (const [k, cell] of Object.entries(s.cells || {})) {
      const [r, c] = k.split(':').map(Number)
      const uCell: ICellData = {}

      if (cell.value.startsWith('=')) {
        uCell.f = cell.value
      } else if (cell.value !== '' && !Number.isNaN(Number(cell.value)) && cell.value.trim() !== '') {
        uCell.v = Number(cell.value)
        uCell.t = CellValueType.NUMBER
      } else if (cell.value !== '') {
        uCell.v = cell.value
        uCell.t = CellValueType.STRING
      }

      if (cell.style) {
        const st: IStyleData = {}
        if (cell.style.bold) st.bl = 1
        if (cell.style.italic) st.it = 1
        if (cell.style.underline) st.ul = { s: 1 }
        if (cell.style.fontSize) st.fs = cell.style.fontSize
        if (cell.style.color) st.cl = { rgb: cell.style.color }
        if (cell.style.bgColor) st.bg = { rgb: cell.style.bgColor }
        if (cell.style.align === 'left') st.ht = HorizontalAlign.LEFT
        else if (cell.style.align === 'center') st.ht = HorizontalAlign.CENTER
        else if (cell.style.align === 'right') st.ht = HorizontalAlign.RIGHT
        if (Object.keys(st).length > 0) uCell.s = st
      }

      if (uCell.v !== undefined || uCell.f || uCell.s) {
        if (!cellData[r]) cellData[r] = {}
        cellData[r][c] = uCell
      }
    }

    sheets[sheetId] = {
      id: sheetId,
      name: s.name,
      rowCount: Math.max(MIN_UNIVER_ROWS, s.rows),
      columnCount: Math.max(MIN_UNIVER_COLS, s.cols),
      defaultColumnWidth: 100,
      defaultRowHeight: 26,
      cellData,
      columnData,
      rowData: {},
      mergeData: [],
    }
  }

  return {
    id: generateId('wb'),
    name,
    appVersion: '3.0.0-alpha',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder,
    sheets,
  }
}

function resolveUniverStyle(
  styleRef: IStyleData | string | null | undefined | void,
  stylesMap: Record<string, IStyleData | null | undefined | void> | undefined,
): IStyleData | null {
  if (!styleRef) return null
  if (typeof styleRef === 'string') {
    return (stylesMap?.[styleRef] as IStyleData | null | undefined) ?? null
  }
  return styleRef
}

function extractUniverPlainValue(cell: ICellData): string | number | boolean | null {
  if (cell.p?.body?.dataStream) {
    return cell.p.body.dataStream.replace(/\r\n$|\r$|\n$/, '')
  }
  if (cell.v === undefined || cell.v === null) return null
  if (cell.t === CellValueType.BOOLEAN) {
    return Boolean(cell.v)
  }
  return cell.v
}

/**
 * Exports Univer `IWorkbookData` into a full-fidelity `.xlsx` Blob
 * with styles, borders, merges, frozen panes, column widths, row heights,
 * formulas, number formats, AND optional Read/Write permissions + AES-256 encryption.
 */
export async function exportUniverToXlsxBlob(
  workbookData: Partial<IWorkbookData>,
  permissions?: ExportPermissions,
): Promise<Blob> {
  const wb = new ExcelJS.Workbook()
  wb.created = new Date()
  wb.modified = new Date()

  const isReadOnly = permissions?.writeMode === 'readonly'
  const effectiveWritePwd = isReadOnly
    ? permissions.writePassword.trim() || generateRandomLockPassword()
    : ''

  const sheetsRecord = workbookData.sheets || {}
  const orderedIds =
    workbookData.sheetOrder && workbookData.sheetOrder.length > 0
      ? workbookData.sheetOrder
      : Object.keys(sheetsRecord)

  const usedNames = new Set<string>()

  for (const sheetId of orderedIds) {
    const uSheet = sheetsRecord[sheetId]
    if (!uSheet) continue

    let wsName = (uSheet.name || 'Sheet').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet'
    let suffix = 1
    while (usedNames.has(wsName)) {
      wsName = `${wsName.slice(0, 27)}_${suffix++}`
    }
    usedNames.add(wsName)

    const ws = wb.addWorksheet(wsName)

    // Freeze panes
    if (uSheet.freeze && (uSheet.freeze.xSplit > 0 || uSheet.freeze.ySplit > 0)) {
      ws.views = [
        {
          state: 'frozen',
          xSplit: uSheet.freeze.xSplit || 0,
          ySplit: uSheet.freeze.ySplit || 0,
        },
      ]
    }

    // Column widths
    if (uSheet.columnData) {
      for (const [cStr, colCfg] of Object.entries(uSheet.columnData)) {
        const c = Number(cStr)
        if (colCfg?.w) {
          ws.getColumn(c + 1).width = Math.max(6, Math.round(colCfg.w / 8))
        }
        if (colCfg?.hd) {
          ws.getColumn(c + 1).hidden = true
        }
      }
    }

    // Row heights
    if (uSheet.rowData) {
      for (const [rStr, rowCfg] of Object.entries(uSheet.rowData)) {
        const r = Number(rStr)
        if (rowCfg?.h) {
          ws.getRow(r + 1).height = Math.max(14, Math.round(rowCfg.h / 1.333))
        }
        if (rowCfg?.hd) {
          ws.getRow(r + 1).hidden = true
        }
      }
    }

    // Cells & Styles
    const cellMatrix = (uSheet.cellData || {}) as Record<
      number,
      Record<number, ICellData | null | undefined>
    >
    for (const [rStr, rowObj] of Object.entries(cellMatrix)) {
      const r = Number(rStr)
      if (!rowObj) continue

      for (const [cStr, rawCell] of Object.entries(rowObj)) {
        const c = Number(cStr)
        const uCell = rawCell as ICellData | null | undefined
        if (!uCell) continue

        const cell = ws.getCell(r + 1, c + 1)
        const plainVal = extractUniverPlainValue(uCell)

        if (uCell.f) {
          const formula = uCell.f.startsWith('=') ? uCell.f.slice(1) : uCell.f
          cell.value = {
            formula,
            result: plainVal !== null ? plainVal : undefined,
          }
        } else if (plainVal !== null) {
          cell.value = plainVal
        }

        const st = resolveUniverStyle(uCell.s, workbookData.styles)
        if (st) {
          const font: Partial<ExcelJS.Font> = {}
          if (st.bl === 1) font.bold = true
          if (st.it === 1) font.italic = true
          if (st.ul?.s === 1) font.underline = true
          if (st.st?.s === 1) font.strike = true
          if (st.fs) font.size = st.fs
          if (st.ff) font.name = st.ff
          const fc = hexToArgb(st.cl?.rgb)
          if (fc) font.color = { argb: fc }
          if (Object.keys(font).length > 0) cell.font = font

          const bg = hexToArgb(st.bg?.rgb)
          if (bg) {
            cell.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: bg },
            }
          }

          const alignment: Partial<ExcelJS.Alignment> = {}
          if (st.ht === HorizontalAlign.LEFT) alignment.horizontal = 'left'
          else if (st.ht === HorizontalAlign.CENTER) alignment.horizontal = 'center'
          else if (st.ht === HorizontalAlign.RIGHT) alignment.horizontal = 'right'
          else if (st.ht === HorizontalAlign.JUSTIFIED) alignment.horizontal = 'justify'

          if (st.vt === VerticalAlign.TOP) alignment.vertical = 'top'
          else if (st.vt === VerticalAlign.MIDDLE) alignment.vertical = 'middle'
          else if (st.vt === VerticalAlign.BOTTOM) alignment.vertical = 'bottom'

          if (st.tb === WrapStrategy.WRAP) alignment.wrapText = true
          if (Object.keys(alignment).length > 0) cell.alignment = alignment

          if (st.bd) {
            const border: Partial<ExcelJS.Borders> = {}
            const t = univerBorderToExcelJs(st.bd.t)
            const b = univerBorderToExcelJs(st.bd.b)
            const l = univerBorderToExcelJs(st.bd.l)
            const ri = univerBorderToExcelJs(st.bd.r)
            if (t) border.top = t
            if (b) border.bottom = b
            if (l) border.left = l
            if (ri) border.right = ri
            if (Object.keys(border).length > 0) cell.border = border
          }

          if (st.n?.pattern) {
            cell.numFmt = st.n.pattern
          }
        }
      }
    }

    // Merged cells
    if (uSheet.mergeData && uSheet.mergeData.length > 0) {
      for (const m of uSheet.mergeData) {
        try {
          ws.mergeCells(m.startRow + 1, m.startColumn + 1, m.endRow + 1, m.endColumn + 1)
        } catch {
          // Ignore overlapping invalid merges
        }
      }
    }

    // Read-only protection per worksheet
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

  if (wb.worksheets.length === 0) {
    wb.addWorksheet('Sheet1')
  }

  const rawBuffer = await wb.xlsx.writeBuffer()
  let buffer: ArrayBuffer =
    rawBuffer instanceof ArrayBuffer
      ? rawBuffer
      : ((rawBuffer as Uint8Array).buffer.slice(
          (rawBuffer as Uint8Array).byteOffset,
          (rawBuffer as Uint8Array).byteOffset + (rawBuffer as Uint8Array).byteLength,
        ) as ArrayBuffer)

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

export function exportUniverToCsvBlob(workbookData: Partial<IWorkbookData>): Blob {
  const sheetsRecord = workbookData.sheets || {}
  const firstId = workbookData.sheetOrder?.[0] || Object.keys(sheetsRecord)[0]
  const uSheet = firstId ? sheetsRecord[firstId] : undefined
  const matrix = (uSheet?.cellData || {}) as Record<
    number,
    Record<number, ICellData | null | undefined>
  >

  let maxR = 0
  let maxC = 0
  for (const [rStr, rowObj] of Object.entries(matrix)) {
    const r = Number(rStr)
    if (!rowObj) continue
    for (const [cStr, cell] of Object.entries(rowObj)) {
      if (!cell || (cell.v === undefined && !cell.p)) continue
      const c = Number(cStr)
      if (r > maxR) maxR = r
      if (c > maxC) maxC = c
    }
  }

  const lines: string[] = []
  for (let r = 0; r <= maxR; r++) {
    const rowVals: string[] = []
    for (let c = 0; c <= maxC; c++) {
      const cell = matrix[r]?.[c]
      const raw = cell ? extractUniverPlainValue(cell) : ''
      const str = raw === null || raw === undefined ? '' : String(raw)
      const escaped = /[",\n\r]/.test(str) ? `"${str.replace(/"/g, '""')}"` : str
      rowVals.push(escaped)
    }
    lines.push(rowVals.join(','))
  }

  return new Blob(['\uFEFF' + lines.join('\r\n')], {
    type: 'text/csv;charset=utf-8',
  })
}
